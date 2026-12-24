import { cellValue, columnWidths, FONT, headerMerges, MARK_ARGB, type Mark, onlyTable, type Sheet } from '../excel/xlsx'

const CLIENT_ID = import.meta.env.VITE_GOOGLE_CLIENT_ID as string | undefined
// drive.file: app can only see files it created itself (non-sensitive scope)
const SCOPE = 'https://www.googleapis.com/auth/drive.file'

/* eslint-disable @typescript-eslint/no-explicit-any */
declare const google: any

export const googleConfigured = () => Boolean(CLIENT_ID)

let gisLoaded: Promise<void> | null = null
function loadGis(): Promise<void> {
  gisLoaded ??= new Promise((resolve, reject) => {
    const s = document.createElement('script')
    s.src = 'https://accounts.google.com/gsi/client'
    s.onload = () => resolve()
    s.onerror = () => {
      gisLoaded = null
      reject(new Error('Không tải được thư viện đăng nhập Google'))
    }
    document.head.appendChild(s)
  })
  return gisLoaded
}

// load early: the sign-in popup must open right on the click, not after a script download (popup blockers)
if (CLIENT_ID && typeof document !== 'undefined') loadGis().catch(() => {})

let token: { value: string; expires: number } | null = null
async function getToken(): Promise<string> {
  if (token && Date.now() < token.expires) return token.value
  if (!CLIENT_ID) throw new Error('Chưa cấu hình VITE_GOOGLE_CLIENT_ID (xem README)')
  await loadGis()
  return new Promise((resolve, reject) => {
    const client = google.accounts.oauth2.initTokenClient({
      client_id: CLIENT_ID,
      scope: SCOPE,
      callback: (r: any) => {
        if (r.error || !r.access_token) return reject(new Error('Google từ chối: ' + (r.error ?? 'không có token')))
        token = { value: r.access_token, expires: Date.now() + (Number(r.expires_in) - 60) * 1000 }
        resolve(r.access_token)
      },
      error_callback: (e: any) => {
        if (e?.type === 'popup_closed') {
          // GIS can report popup_closed early (Cross-Origin-Opener-Policy hides window.closed) while the
          // token still arrives: give it a moment; a late token is kept in `token` for the next click anyway
          setTimeout(
            () => reject(new Error('Cửa sổ đăng nhập Google đã đóng trước khi xong. Nếu bạn đã chọn tài khoản và bấm Continue, hãy bấm lại nút.')),
            5000,
          )
          return
        }
        reject(new Error('Đăng nhập Google lỗi: ' + (e?.type ?? 'không rõ')))
      },
    })
    // a blocked/closed popup does not always call back: free the button after 3 minutes
    setTimeout(() => reject(new Error('Hết thời gian chờ đăng nhập Google — bấm lại nút')), 180_000)
    client.requestAccessToken()
  })
}

async function api(path: string, body: unknown, accessToken: string) {
  const res = await fetch('https://sheets.googleapis.com/v4/spreadsheets' + path, {
    method: 'POST',
    headers: { Authorization: 'Bearer ' + accessToken, 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  })
  const json = await res.json().catch(() => ({}))
  if (!res.ok) {
    if (res.status === 401) token = null
    throw new Error(`Google Sheets lỗi ${res.status}: ${json?.error?.message ?? res.statusText}`)
  }
  return json
}

/**
 * Create a new spreadsheet (one tab per sheet), fill values, then format.
 * Formatting is best-effort: if Google rejects it, the data is still there, so return the URL plus a warning.
 */
export async function pushToGoogleSheet(title: string, sheets: Sheet[]): Promise<{ url: string; warning?: string }> {
  const t = await getToken()
  const created = await api(
    '',
    {
      properties: { title, locale: 'vi_VN' },
      sheets: sheets.map((s) => ({
        properties: {
          title: s.longName ?? s.name,
          // at least the default 1000 × 26, larger when the list needs it: values must not fall outside the grid
          gridProperties: { rowCount: Math.max(1000, s.rows.length), columnCount: Math.max(26, ...s.rows.map((r) => r.length)) },
        },
      })),
    },
    t,
  )
  const id: string = created.spreadsheetId
  const q = (n: string) => `'${n.replace(/'/g, "''")}'`
  await api(
    `/${id}/values:batchUpdate`,
    {
      valueInputOption: 'RAW', // keep "01/02/1990", leading zeros etc. as typed in Word
      data: sheets.filter((s) => s.rows.length).map((s) => ({ range: `${q(s.longName ?? s.name)}!A1`, values: s.rows.map((r) => r.map((v) => cellValue(s, v))) })),
    },
    t,
  )
  const font = { fontFamily: FONT.name, fontSize: FONT.size }
  const requests = created.sheets.flatMap((cs: any, i: number) => {
    const sheetId = cs.properties.sheetId
    const s = sheets[i]
    const table = onlyTable(s)
    const width = Math.max(0, ...s.rows.slice(s.hasTitle ? 1 : 0).map((r) => r.length))
    const filtered = table && s.rows.length > table.last + 1
    // one note per cell even when several checks flag it
    const notes = new Map<string, Mark[]>()
    for (const m of s.marks ?? []) notes.set(`${m.row},${m.col}`, [...(notes.get(`${m.row},${m.col}`) ?? []), m])
    return [
      // same widths as the Excel file (7 px per unit), plus room for the filter button over a heading
      ...columnWidths(s, width).map((w, c) => ({
        updateDimensionProperties: {
          range: { sheetId, dimension: 'COLUMNS', startIndex: c, endIndex: c + 1 },
          properties: { pixelSize: w * 7 + (filtered ? 24 : 5) },
          fields: 'pixelSize',
        },
      })),
      // whole sheet: Times New Roman 13, wrap, top
      {
        repeatCell: {
          range: { sheetId },
          cell: { userEnteredFormat: { textFormat: font, wrapStrategy: 'WRAP', verticalAlignment: 'TOP' } },
          fields: 'userEnteredFormat(textFormat,wrapStrategy,verticalAlignment)',
        },
      },
      ...(s.hasTitle
        ? [
            {
              repeatCell: {
                range: { sheetId, startRowIndex: 0, endRowIndex: 1 },
                cell: { userEnteredFormat: { textFormat: { ...font, bold: true }, wrapStrategy: 'OVERFLOW_CELL' } },
                fields: 'userEnteredFormat(textFormat,wrapStrategy)',
              },
            },
          ]
        : []),
      // column headers: bold, centered both ways
      ...s.headerRows.map((r) => ({
        repeatCell: {
          range: { sheetId, startRowIndex: r, endRowIndex: r + 1 },
          cell: {
            userEnteredFormat: {
              textFormat: { ...font, bold: true },
              horizontalAlignment: 'CENTER',
              verticalAlignment: 'MIDDLE',
              backgroundColor: { red: 0.91, green: 0.93, blue: 0.97 },
            },
          },
          fields: 'userEnteredFormat(textFormat,horizontalAlignment,verticalAlignment,backgroundColor)',
        },
      })),
      // Google Sheets is reported to refuse a filter over vertical merges, and one bad request cancels all formatting
      ...headerMerges(s)
        .filter((m) => !filtered || m.r1 < table.last)
        .map((m) => ({
          mergeCells: {
            range: { sheetId, startRowIndex: m.r0, endRowIndex: m.r1 + 1, startColumnIndex: m.c0, endColumnIndex: m.c1 + 1 },
            mergeType: 'MERGE_ALL',
          },
        })),
      ...(table
        ? [
            {
              updateSheetProperties: {
                properties: { sheetId, gridProperties: { frozenRowCount: table.last + 1 } },
                fields: 'gridProperties.frozenRowCount',
              },
            },
          ]
        : []),
      ...(filtered
        ? [
            {
              setBasicFilter: {
                filter: { range: { sheetId, startRowIndex: table.last, endRowIndex: s.rows.length, startColumnIndex: 0, endColumnIndex: width } },
              },
            },
          ]
        : []),
      // data-check flags: colour + note
      ...[...notes.values()].map((ms) => {
        const [m] = ms
        const hex = MARK_ARGB[ms.some((x) => x.level === 'error') ? 'error' : 'warn'].slice(2) // "FFF8CBCB" → "F8CBCB"
        const ch = (i: number) => parseInt(hex.slice(i, i + 2), 16) / 255
        return {
          repeatCell: {
            range: { sheetId, startRowIndex: m.row, endRowIndex: m.row + 1, startColumnIndex: m.col, endColumnIndex: m.col + 1 },
            cell: { note: ms.map((x) => x.msg).join('\n'), userEnteredFormat: { backgroundColor: { red: ch(0), green: ch(2), blue: ch(4) } } },
            fields: 'note,userEnteredFormat.backgroundColor',
          },
        }
      }),
    ]
  })
  try {
    if (requests.length) await api(`/${id}:batchUpdate`, { requests }, t)
  } catch (e) {
    return { url: created.spreadsheetUrl, warning: 'Dữ liệu đã lên nhưng chưa định dạng được — ' + (e as Error).message }
  }
  return { url: created.spreadsheetUrl }
}
