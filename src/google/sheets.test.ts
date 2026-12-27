import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import type { Sheet } from '../excel/xlsx'
import { statsSheet } from '../report/report'

/* eslint-disable @typescript-eslint/no-explicit-any */
let calls: { path: string; auth: string; body: any }[]
let fail: { path: string; status: number; times?: number } | undefined
let tokenRequests: number
let push: (title: string, sheets: Sheet[]) => Promise<{ url: string; warning?: string; partial?: boolean }>

beforeEach(async () => {
  calls = []
  fail = undefined
  tokenRequests = 0
  vi.resetModules() // the module keeps the token between calls
  vi.stubEnv('VITE_GOOGLE_CLIENT_ID', 'test-client')
  vi.stubGlobal('document', { createElement: () => ({}), head: { appendChild: (s: { onload: () => void }) => s.onload() } })
  vi.stubGlobal('google', {
    accounts: {
      oauth2: {
        initTokenClient: ({ callback }: any) => ({
          requestAccessToken: () => callback({ access_token: `token-${++tokenRequests}`, expires_in: 3600 }),
        }),
      },
    },
  })
  vi.stubGlobal('fetch', async (url: string, init: any) => {
    const path = url.replace('https://sheets.googleapis.com/v4/spreadsheets', '')
    const body = JSON.parse(init.body)
    calls.push({ path, auth: init.headers.Authorization, body })
    if (fail?.path === path && !fail.status) throw new TypeError('Failed to fetch')
    if (fail?.path === path && (fail.times === undefined || fail.times-- > 0)) return new Response(JSON.stringify({ error: { message: 'hỏng' } }), { status: fail.status })
    const sheets = path ? undefined : body.sheets.map((_: unknown, i: number) => ({ properties: { sheetId: 100 + i } }))
    return new Response(JSON.stringify({ spreadsheetId: 'id1', spreadsheetUrl: 'https://sheet.test/id1', sheets }))
  })
  push = (await import('./sheets')).pushToGoogleSheet
})

afterEach(() => {
  vi.unstubAllEnvs()
  vi.unstubAllGlobals()
})

const list = (cases: number, extra: Partial<Sheet> = {}): Sheet => ({
  name: 'Nhóm A',
  rows: [['Nhóm A có tên đầy đủ'], [], ['STT', 'Đương sự'], ...Array.from({ length: cases }, (_, i) => [String(i + 1), 'Nguyễn Văn Thử'])],
  headerRows: [2],
  hasTitle: true,
  ...extra,
})
const format = (name: string, sheetId = 100): any[] =>
  calls[2].body.requests
    .map((r: any) => r[name])
    .filter((r: any) => r && (r.range ?? r.properties ?? r.filter.range).sheetId === sheetId)

it('creates, writes, then formats, with a grid that fits the data', async () => {
  const wide: Sheet = { name: 'Rộng', rows: [Array(30).fill('x')], headerRows: [] }
  expect(await push('Báo cáo', [list(1500), wide])).toEqual({ url: 'https://sheet.test/id1' })
  expect(calls.map((c) => c.path)).toEqual(['', '/id1/values:batchUpdate', '/id1:batchUpdate'])
  expect(calls[0].body.sheets.map((s: any) => s.properties.gridProperties)).toEqual([
    { rowCount: 1503, columnCount: 26 },
    { rowCount: 1000, columnCount: 30 },
  ])
  expect(calls[1].body.valueInputOption).toBe('RAW')
  expect(calls[1].body.data[0].values).toHaveLength(1503)
})

it('freezes and filters a single table only', async () => {
  const facts = [{ judge: 'Trần Thị Mẫu', caseType: 'Dân sự', year: '2020' }] as Parameters<typeof statsSheet>[1][number]
  const two = list(1)
  two.rows.push([], ['STT', 'Đương sự'], ['1', 'Lê Văn Ví Dụ'])
  two.headerRows.push(5)
  await push('Báo cáo', [list(3), statsSheet(['Nhóm A'], [facts]), two, list(0)])
  expect(format('updateSheetProperties')).toEqual([
    { properties: { sheetId: 100, gridProperties: { frozenRowCount: 3 } }, fields: 'gridProperties.frozenRowCount' },
  ])
  expect(format('setBasicFilter')).toEqual([
    { filter: { range: { sheetId: 100, startRowIndex: 2, endRowIndex: 6, startColumnIndex: 0, endColumnIndex: 2 } } },
  ])
  for (const id of [101, 102]) expect([...format('updateSheetProperties', id), ...format('setBasicFilter', id)]).toEqual([])
  // header without cases: nothing to filter
  expect(format('updateSheetProperties', 103)).toHaveLength(1)
  expect(format('setBasicFilter', 103)).toEqual([])
})

it('keeps vertical header merges out of the filter range', async () => {
  const header = [['STT', 'Đương sự', ''], ['', 'Nguyên đơn', 'Bị đơn']]
  await push('Báo cáo', [
    { name: 'A', rows: [...header, ['1', 'Nguyễn Văn Thử', 'Trần Thị Mẫu']], headerRows: [0, 1] },
    { name: 'B', rows: header, headerRows: [0, 1] },
  ])
  expect(format('setBasicFilter')[0].filter.range).toMatchObject({ startRowIndex: 1, endRowIndex: 3, endColumnIndex: 3 })
  const across = { startRowIndex: 0, endRowIndex: 1, startColumnIndex: 1, endColumnIndex: 3 }
  expect(format('mergeCells').map((m) => m.range)).toEqual([{ sheetId: 100, ...across }])
  expect(format('mergeCells', 101)).toHaveLength(2) // no filter: "STT" is still merged down
})

it('gives long text more width than the row numbers', async () => {
  const s = list(2)
  s.rows[3][1] = 'Tranh chấp hợp đồng thử nghiệm '.repeat(6)
  await push('Báo cáo', [s, { name: 'Trống', rows: [], headerRows: [] }])
  const [stt, text, ...rest] = format('updateDimensionProperties')
  expect(rest).toEqual([])
  expect(stt.range).toEqual({ sheetId: 100, dimension: 'COLUMNS', startIndex: 0, endIndex: 1 })
  expect(stt.properties.pixelSize).toBeLessThan(100) // 100 = Google's default
  expect(text.properties.pixelSize).toBeGreaterThan(300)
  expect(format('updateDimensionProperties', 101)).toEqual([])
})

it('joins the notes of one cell and lets the error colour win', async () => {
  const marks: Sheet['marks'] = [
    { row: 3, col: 0, level: 'error', msg: 'Trùng số' },
    { row: 3, col: 1, level: 'warn', msg: 'Thiếu ngày' },
    { row: 3, col: 0, level: 'warn', msg: 'Sắp hết hạn' },
  ]
  await push('Báo cáo', [list(1, { marks })])
  const noted = format('repeatCell').filter((r) => r.cell.note)
  expect(noted.map((r) => r.cell.note)).toEqual(['Trùng số\nSắp hết hạn', 'Thiếu ngày'])
  expect(noted.map((r) => Math.round(r.cell.userEnteredFormat.backgroundColor.green * 255))).toEqual([0xcb, 0xe3])
})

it('returns the URL with a warning when only formatting fails', async () => {
  fail = { path: '/id1:batchUpdate', status: 400 }
  const r = await push('Báo cáo', [list(1)])
  expect(r.url).toBe('https://sheet.test/id1')
  expect(r.warning).toContain('chưa định dạng được')
})

it('reuses the token until a 401, then asks for a new one', async () => {
  await push('Báo cáo', [list(1)])
  await push('Báo cáo', [list(1)])
  expect(tokenRequests).toBe(1)
  fail = { path: '', status: 401 }
  await expect(push('Báo cáo', [list(1)])).rejects.toThrow('Google Sheets lỗi 401: hỏng')
  fail = undefined
  await push('Báo cáo', [list(1)])
  expect(tokenRequests).toBe(2)
  expect(calls.at(-1)?.auth).toBe('Bearer token-2')
})

it('writes STT as numbers so that Google sorts 1, 2, 10, and other digits as text', async () => {
  await push('Báo cáo', [{ ...list(0), rows: [['Mục'], [], ['STT', 'Số CCCD'], ['10', '001200000000'], ['A', '5']] }])
  expect(calls[1].body.data[0].values.slice(3)).toEqual([[10, '001200000000'], ['A', '5']])
})

it('gives the link of the unfinished file when the data does not go through', async () => {
  fail = { path: '/id1/values:batchUpdate', status: 0 }
  const r = await push('Báo cáo', [list(1)])
  expect(r).toMatchObject({ url: 'https://sheet.test/id1', partial: true })
  expect(r.warning).toMatch(/chưa đủ dữ liệu.*Mất kết nối/)
  expect(calls).toHaveLength(2) // no formatting of an unfinished file
})

it('waits and sends again when Google is busy, but never creates a second file', async () => {
  vi.useFakeTimers()
  try {
    fail = { path: '/id1/values:batchUpdate', status: 429, times: 2 }
    const pushed = push('Báo cáo', [list(1)])
    await vi.runAllTimersAsync()
    expect(await pushed).toEqual({ url: 'https://sheet.test/id1' })
    expect(calls.map((c) => c.path)).toEqual(['', ...Array(3).fill('/id1/values:batchUpdate'), '/id1:batchUpdate'])

    calls = []
    fail = { path: '', status: 503 }
    await expect(push('Báo cáo', [list(1)])).rejects.toThrow('Máy chủ Google đang lỗi')
    expect(calls).toHaveLength(1)
  } finally {
    vi.useRealTimers()
  }
})

it('asks for access again after a refused permission', async () => {
  fail = { path: '', status: 403 }
  await expect(push('Báo cáo', [list(1)])).rejects.toThrow('đồng ý cấp quyền')
  fail = undefined
  await push('Báo cáo', [list(1)])
  expect(tokenRequests).toBe(2)
})

it('sends a large list in parts that keep every row in place', async () => {
  const big = list(3000)
  big.rows.slice(3).forEach((r, i) => (r[1] = `Người thử ${i} `.repeat(40)))
  await push('Báo cáo', [big, list(2, { name: "Nhóm 'B'" })])
  const parts = calls.filter((c) => c.path.includes('values')).flatMap((c) => c.body.data)
  expect(parts.length).toBeGreaterThan(2)
  const got: unknown[][] = []
  for (const p of parts.filter((x: any) => x.range.startsWith("'Nhóm A'"))) {
    expect(p.range).toBe(`'Nhóm A'!A${got.length + 1}`)
    got.push(...p.values)
  }
  expect(got.map((r) => r.map(String))).toEqual(big.rows)
  expect(parts.at(-1)).toMatchObject({ range: "'Nhóm ''B'''!A1" })
})

it('names a cell or a list too large for Google before it creates anything', async () => {
  const long = list(1)
  long.rows[3][1] = 'x'.repeat(50_001)
  await expect(push('Báo cáo', [long])).rejects.toThrow(/dòng 4, cột 2 của sheet "Nhóm A" dài hơn 50.000/)
  await expect(push('Báo cáo', [{ ...list(0), rows: Array.from({ length: 400_000 }, () => ['x']) }])).rejects.toThrow('10 triệu ô')
  expect([calls.length, tokenRequests]).toEqual([0, 0])
})
