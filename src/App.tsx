import { useMemo, useState } from 'react'
import './App.css'
import type { ReportInfo, Section, Table } from './docx/parseDocx'
import { sectionsToSheets, sheetsToXlsx, type Mark, type Sheet } from './excel/xlsx'
import { compare, guessHeaderRow, type CompareResult } from './compare/compare'
import { googleConfigured, pushToGoogleSheet } from './google/sheets'
import { groupFiles } from './merge/merge'
import { acceptOf, readDocument, type OcrSummary, type ReadOptions } from './extract'
import { buildReport, type SortKey, type View } from './report/report'

const baseName = (f: string) => f.replace(/\.[^.]+$/, '')

function download(blob: Blob, name: string) {
  const a = document.createElement('a')
  a.href = URL.createObjectURL(blob)
  a.download = name
  a.click()
  setTimeout(() => URL.revokeObjectURL(a.href), 1000)
}

const readAny = async (f: File, opts?: ReadOptions) => (await readDocument(f, undefined, opts)).sections

/** Shared export buttons: download .xlsx / push to a new Google Sheet. */
function ExportButtons({ title, sheets }: { title: string; sheets: Sheet[] }) {
  const [busy, setBusy] = useState(false)
  const [link, setLink] = useState('')
  const [err, setErr] = useState('')
  const push = async () => {
    setBusy(true)
    setErr('')
    try {
      const r = await pushToGoogleSheet(title, sheets)
      setLink(r.url)
      if (r.warning) setErr(r.warning)
    } catch (e) {
      setErr((e as Error).message)
    } finally {
      setBusy(false)
    }
  }
  return (
    <div className="actions">
      <button onClick={async () => download(await sheetsToXlsx(sheets), title + '.xlsx')}>Tải Excel</button>
      <button
        onClick={push}
        disabled={busy || !googleConfigured()}
        title={googleConfigured() ? '' : 'Chưa cấu hình Google Client ID'}
      >
        {busy ? 'Đang đẩy…' : 'Đẩy lên Google Sheet'}
      </button>
      {link && (
        <a href={link} target="_blank" rel="noreferrer">
          Mở Google Sheet ↗
        </a>
      )}
      {err && <span className="error">{err}</span>}
    </div>
  )
}

function Preview({ rows, max = 8, bold = [0], marks = [] }: { rows: string[][]; max?: number; bold?: number[]; marks?: Mark[] }) {
  if (!rows.length) return <p className="muted">(trống)</p>
  const width = Math.max(...rows.map((r) => r.length))
  const markAt = (r: number, c: number) => marks.filter((m) => m.row === r && m.col === c)
  return (
    <div className="scroll">
      <table>
        <tbody>
          {rows.slice(0, max).map((r, i) => (
            <tr key={i} className={bold.includes(i) ? 'head' : ''}>
              {r.length === 1 ? (
                <td colSpan={width} className="title">{r[0]}</td>
              ) : (
                r.map((c, j) => {
                  const ms = markAt(i, j)
                  const cls = ms.length ? (ms.some((m) => m.level === 'error') ? 'mark-error' : 'mark-warn') : undefined
                  return (
                    <td key={j} className={cls} title={ms.map((m) => m.msg).join('\n') || undefined}>
                      {c}
                    </td>
                  )
                })
              )}
            </tr>
          ))}
        </tbody>
      </table>
      {rows.length > max && <p className="muted">… và {rows.length - max} dòng nữa</p>}
    </div>
  )
}

function DropZone({ accept, multiple, onFiles, label }: { accept: string; multiple?: boolean; onFiles: (f: File[]) => void; label: string }) {
  const [over, setOver] = useState(false)
  return (
    <label
      className={'drop' + (over ? ' over' : '')}
      onDragOver={(e) => {
        e.preventDefault()
        setOver(true)
      }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault()
        setOver(false)
        onFiles(Array.from(e.dataTransfer.files))
      }}
    >
      <input
        type="file"
        accept={accept}
        multiple={multiple}
        onChange={(e) => {
          onFiles(Array.from(e.target.files ?? []))
          e.target.value = ''
        }}
      />
      {label}
    </label>
  )
}

/* ---------------- Tab 1: Word → Excel ---------------- */

interface Converted {
  name: string
  sections: Section[]
  info: ReportInfo
  sheets: Sheet[]
  ocr?: OcrSummary
  error?: string
}

function SheetList({ sheets, max }: { sheets: Sheet[]; max?: number }) {
  return (
    <>
      {sheets.map((s) => (
        <details key={s.name}>
          <summary>
            Sheet <b>{s.name}</b> — {s.rows.length} dòng
            {!!s.marks?.length && <span className="error"> · {s.marks.length} ô cần xem</span>}
          </summary>
          <Preview rows={s.rows} bold={s.headerRows} marks={s.marks} max={max} />
        </details>
      ))}
    </>
  )
}

/** Checkbox list in a dropdown; nothing ticked = all. */
function MultiPick({ label, options, value, onChange }: { label: string; options: string[]; value: string[]; onChange: (v: string[]) => void }) {
  return (
    <details className="pick">
      <summary>
        {label}: {value.length ? `${value.length} đã chọn` : 'Tất cả'}
      </summary>
      <div className="pick-list">
        {options.map((o) => (
          <label key={o} className="check">
            <input
              type="checkbox"
              checked={value.includes(o)}
              onChange={(e) => onChange(e.target.checked ? [...value, o] : value.filter((x) => x !== o))}
            />
            {o}
          </label>
        ))}
      </div>
    </details>
  )
}

const ALL: View = { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: true }

/** Merged report of every loaded file: filter / sort, data check, statistics, export. */
function ReportPanel({ files, onClear }: { files: Converted[]; onClear: () => void }) {
  const [view, setView] = useState<View>(ALL)
  const { groups, warnings } = useMemo(() => groupFiles(files), [files])
  const report = useMemo(() => buildReport(groups, view), [groups, view])
  const errors = report.issues.filter((i) => i.level === 'error').length
  const warns = report.issues.length - errors
  const filtered = view.judges.length + view.caseTypes.length + view.years.length > 0
  const title = files.length > 1 ? `Tổng hợp ${files.length} file` : baseName(files[0].name)
  const ocrFiles = files.filter((f) => f.ocr?.pagesOcred)
  const totalOcrPages = ocrFiles.reduce((s, f) => s + (f.ocr?.pagesOcred ?? 0), 0)
  const avgOcrConf = ocrFiles.length
    ? Math.round(
        ocrFiles.reduce((s, f) => s + (f.ocr?.avgConfidence ?? 0) * (f.ocr?.pagesOcred ?? 0), 0) /
          Math.max(1, totalOcrPages),
      )
    : 0
  return (
    <section className="card merged">
      <header>
        <h3>{files.length > 1 ? `Tổng hợp ${files.length} file` : `Báo cáo: ${files[0].name}`}</h3>
        <button className="link" onClick={onClear}>
          Xóa tất cả
        </button>
      </header>
      <p className="muted">Gộp các mục cùng tên vào một sheet, đánh lại STT, thêm sheet "Thống kê".</p>
      {totalOcrPages > 0 && (
        <p className="ocr-note">
          Đã nhận dạng chữ (OCR cục bộ) {totalOcrPages} trang scan (độ tin cậy trung bình ~{avgOcrConf}%). Nên rà soát lại số thụ lý, ngày tháng và dấu tiếng Việt trong bảng hoặc mục Kiểm tra dữ liệu bên dưới.
        </p>
      )}
      {warnings.map((w) => (
        <p key={w} className="error">
          ⚠ {w}
        </p>
      ))}

      <div className="filters">
        <MultiPick label="Thẩm phán" options={report.options.judges} value={view.judges} onChange={(judges) => setView({ ...view, judges })} />
        <MultiPick label="Loại án" options={report.options.caseTypes} value={view.caseTypes} onChange={(caseTypes) => setView({ ...view, caseTypes })} />
        <MultiPick label="Năm thụ lý" options={report.options.years} value={view.years} onChange={(years) => setView({ ...view, years })} />
        <label className="check">
          Sắp xếp
          <select value={view.sort} onChange={(e) => setView({ ...view, sort: e.target.value as SortKey })}>
            <option value="original">Thứ tự gốc</option>
            <option value="year">Năm thụ lý (cũ → mới)</option>
            <option value="judge">Thẩm phán</option>
            <option value="type">Loại án</option>
          </select>
        </label>
        <label className="check">
          <input type="checkbox" checked={view.infoCols} onChange={(e) => setView({ ...view, infoCols: e.target.checked })} />
          Thêm cột Thẩm phán / Đơn vị (theo báo cáo)
        </label>
      </div>
      <p>
        Hiển thị <b>{report.shown}</b> / {report.total} hồ sơ
        {filtered && (
          <button className="link" onClick={() => setView({ ...ALL, sort: view.sort, infoCols: view.infoCols })}>
            {' '}
            · Bỏ lọc
          </button>
        )}
      </p>

      {report.issues.length ? (
        <details className="issues">
          <summary>
            Kiểm tra dữ liệu: <b className="error">{errors} lỗi</b>, <b className="warn">{warns} cảnh báo</b> (ô được tô màu trong Excel/Google Sheet)
          </summary>
          <div className="scroll">
            <table>
              <tbody>
                <tr className="head">
                  <td>Sheet</td>
                  <td>STT</td>
                  <td>Cột</td>
                  <td>Nội dung</td>
                </tr>
                {report.issues.map((i, k) => (
                  <tr key={k} className={i.level === 'error' ? 'mark-error' : 'mark-warn'}>
                    <td>{i.sheet}</td>
                    <td>{i.stt}</td>
                    <td>{i.column}</td>
                    <td>{i.msg}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </details>
      ) : (
        <p className="ok">✓ Không phát hiện lỗi dữ liệu</p>
      )}

      <ExportButtons title={title + (filtered ? ' (đã lọc)' : '')} sheets={report.sheets} />
      <SheetList sheets={report.sheets} max={200} />
    </section>
  )
}

function ConvertTab() {
  const [files, setFiles] = useState<Converted[]>([])
  const [progress, setProgress] = useState<Record<string, string>>({})
  const add = async (list: File[]) => {
    const out = await Promise.all(
      list.map(async (f, idx): Promise<Converted> => {
        const key = `${f.name}-${idx}`
        try {
          const { sections, info, ocr } = await readDocument(f, ['docx', 'pdf'], {
            onProgress: (p) => setProgress((prev) => ({ ...prev, [key]: `${f.name}: ${p.detail}` })),
          })
          if (!sections.length) return { name: f.name, sections, info, sheets: [], ocr, error: 'Không tìm thấy bảng nào' }
          return { name: f.name, sections, info, sheets: sectionsToSheets(sections), ocr }
        } catch (e) {
          return { name: f.name, sections: [], info: {}, sheets: [], error: (e as Error).message }
        } finally {
          setProgress((prev) => {
            const next = { ...prev }
            delete next[key]
            return next
          })
        }
      }),
    )
    setFiles((prev) => [...prev, ...out])
  }
  const ok = useMemo(() => files.filter((f) => !f.error), [files])
  const progressList = Object.values(progress)
  return (
    <>
      <DropZone
        accept={acceptOf(['docx', 'pdf'])}
        multiple
        onFiles={add}
        label="Kéo thả file Word (.docx) hoặc PDF (kể cả PDF ảnh scan) vào đây hoặc bấm để chọn — có thể chọn nhiều file"
      />
      {progressList.length > 0 && (
        <div className="progress">
          {progressList.map((msg, i) => (
            <p key={i} className="muted">
              ⏳ {msg}
            </p>
          ))}
        </div>
      )}
      {ok.length > 0 && <ReportPanel files={ok} onClear={() => setFiles([])} />}
      {files.length > 1 && <h3 className="subhead">Từng file riêng</h3>}
      {files.map((f, i) =>
        files.length > 1 || f.error ? (
          <section key={i} className="card">
            <header>
              <h3>
                {f.name}
                {f.info.judge && <small className="muted"> — {f.info.judge}</small>}
                {f.ocr && <small className="muted"> (OCR · {f.ocr.avgConfidence}%)</small>}
              </h3>
              <button className="link" onClick={() => setFiles(files.filter((_, k) => k !== i))}>
                Xóa
              </button>
            </header>
            {f.error ? (
              <p className="error">{f.error}</p>
            ) : (
              <>
                <ExportButtons title={baseName(f.name)} sheets={f.sheets} />
                <SheetList sheets={f.sheets} />
              </>
            )}
          </section>
        ) : null,
      )}
    </>
  )
}

/* ---------------- Tab 2: So sánh ---------------- */

interface SideState {
  fileName: string
  tables: { label: string; table: Table }[]
  tableIdx: number
  headerRow: number // 1-based for the user
  keyCols: number[]
  error?: string
}
const emptySide: SideState = { fileName: '', tables: [], tableIdx: 0, headerRow: 1, keyCols: [] }

function SidePicker({ label, side, setSide }: { label: string; side: SideState; setSide: (s: SideState) => void }) {
  const [loading, setLoading] = useState('')
  const load = async ([f]: File[]) => {
    if (!f) return
    setLoading(`${f.name}: Đang đọc…`)
    try {
      const sections = await readAny(f, {
        onProgress: (p) => setLoading(`${f.name}: ${p.detail}`),
      })
      const tables = sections.flatMap((s) =>
        s.tables.map((t, k) => ({ label: s.tables.length > 1 ? `${s.title} — bảng ${k + 1}` : s.title, table: t })),
      )
      if (!tables.length) throw new Error('Không tìm thấy bảng nào')
      setSide({ ...emptySide, fileName: f.name, tables, headerRow: guessHeaderRow(tables[0].table) + 1 })
    } catch (e) {
      setSide({ ...emptySide, fileName: f.name, error: (e as Error).message })
    } finally {
      setLoading('')
    }
  }
  const table = side.tables[side.tableIdx]?.table ?? []
  const header = table[side.headerRow - 1] ?? []
  return (
    <div className="side">
      <h3>{label}</h3>
      <DropZone accept=".docx,.pdf,.xlsx" onFiles={load} label={side.fileName || 'Chọn file .docx, .pdf hoặc .xlsx'} />
      {loading && <p className="muted progress">⏳ {loading}</p>}
      {side.error && <p className="error">{side.error}</p>}
      {side.tables.length > 0 && (
        <>
          <label>
            Mục / sheet
            <select value={side.tableIdx} onChange={(e) => {
              const tableIdx = +e.target.value
              setSide({ ...side, tableIdx, headerRow: guessHeaderRow(side.tables[tableIdx].table) + 1, keyCols: [] })
            }}>
              {side.tables.map((t, i) => (
                <option key={i} value={i}>
                  {t.label} ({t.table.length} dòng)
                </option>
              ))}
            </select>
          </label>
          <label>
            Dòng tiêu đề cột
            <input
              type="number"
              min={1}
              max={Math.max(1, table.length)}
              value={side.headerRow}
              onChange={(e) => setSide({ ...side, headerRow: Math.max(1, +e.target.value || 1), keyCols: [] })}
            />
          </label>
          <fieldset>
            <legend>Cột khóa (chọn theo thứ tự, vd Họ tên rồi Ngày sinh)</legend>
            {header.map((h, c) => (
              <label key={c} className="check">
                <input
                  type="checkbox"
                  checked={side.keyCols.includes(c)}
                  onChange={(e) =>
                    setSide({
                      ...side,
                      keyCols: e.target.checked ? [...side.keyCols, c] : side.keyCols.filter((x) => x !== c),
                    })
                  }
                />
                {h || `(Cột ${c + 1})`}
                {side.keyCols.includes(c) && <small> #{side.keyCols.indexOf(c) + 1}</small>}
              </label>
            ))}
          </fieldset>
          <details>
            <summary>Xem trước</summary>
            <Preview rows={table} bold={[side.headerRow - 1]} />
          </details>
        </>
      )}
    </div>
  )
}

function CompareTab() {
  const [a, setA] = useState(emptySide)
  const [b, setB] = useState(emptySide)
  const [strip, setStrip] = useState(false)
  const [ran, setRan] = useState<{ result: CompareResult; keyA: number[]; keyB: number[] } | null>(null)
  const [fullRows, setFullRows] = useState(false)
  const [err, setErr] = useState('')
  const result = ran?.result

  const run = () => {
    setErr('')
    try {
      const side = (s: SideState) => ({ table: s.tables[s.tableIdx].table, headerRow: s.headerRow - 1, keyCols: s.keyCols })
      setRan({ result: compare(side(a), side(b), strip), keyA: a.keyCols, keyB: b.keyCols })
    } catch (e) {
      setRan(null)
      setErr((e as Error).message)
    }
  }
  const ready = a.tables.length && b.tables.length && a.keyCols.length && a.keyCols.length === b.keyCols.length

  const nameA = baseName(a.fileName) || 'A'
  const nameB = baseName(b.fileName) || 'B'
  // by default only the key columns (e.g. Họ tên); "#" numbers the list
  const list = (name: string, h: string[], rows: string[][], cols: number[]): Sheet => {
    const pick = (r: string[]) => (fullRows ? r : cols.map((c) => r[c] ?? ''))
    return { name, rows: [['#', ...pick(h)], ...rows.map((r, i) => [String(i + 1), ...pick(r)])], headerRows: [0] }
  }
  const resultSheets: Sheet[] = ran
    ? [
        list('Khớp (có ở cả hai)', ran.result.header.a, ran.result.matchedA, ran.keyA),
        list('Có ở A, thiếu ở B', ran.result.header.a, ran.result.onlyA, ran.keyA),
        list('Có ở B, thiếu ở A', ran.result.header.b, ran.result.onlyB, ran.keyB),
        list('Trùng trong A', ran.result.header.a, ran.result.dupA, ran.keyA),
        list('Trùng trong B', ran.result.header.b, ran.result.dupB, ran.keyB),
      ]
    : []

  return (
    <>
      <div className="sides">
        <SidePicker label="File A" side={a} setSide={(s) => (setA(s), setRan(null))} />
        <SidePicker label="File B" side={b} setSide={(s) => (setB(s), setRan(null))} />
      </div>
      <div className="actions">
        <label className="check">
          <input type="checkbox" checked={strip} onChange={(e) => setStrip(e.target.checked)} />
          Bỏ qua dấu tiếng Việt khi so (vd "Nguyen Van An" = "Nguyễn Văn An")
        </label>
        <button className="primary" disabled={!ready} onClick={run}>
          So sánh
        </button>
        {!ready && a.tables.length > 0 && b.tables.length > 0 && (
          <span className="muted">Chọn cùng số cột khóa ở hai bên</span>
        )}
        {err && <span className="error">{err}</span>}
      </div>
      {result && (
        <section className="card">
          <p>
            Khớp <b>{result.matched}</b> người · Có ở A thiếu ở B: <b>{result.onlyA.length}</b> · Có ở B thiếu ở A:{' '}
            <b>{result.onlyB.length}</b> · Trùng trong A: <b>{result.dupA.length}</b> · Trùng trong B:{' '}
            <b>{result.dupB.length}</b>
          </p>
          <p className="muted">A = {a.fileName}, B = {b.fileName}</p>
          <label className="check">
            <input type="checkbox" checked={fullRows} onChange={(e) => setFullRows(e.target.checked)} />
            Hiện đầy đủ các cột (mặc định chỉ hiện cột khóa đã chọn)
          </label>
          <ExportButtons title={`So sánh ${nameA} - ${nameB}`} sheets={resultSheets} />
          {resultSheets.map((s) => (
            <details key={s.name} open={s.rows.length > 1}>
              <summary>
                {s.name} ({s.rows.length - 1})
              </summary>
              <Preview rows={s.rows} max={200} bold={s.headerRows} />
            </details>
          ))}
        </section>
      )}
    </>
  )
}

export default function App() {
  const [tab, setTab] = useState<'convert' | 'compare'>('convert')
  return (
    <main>
      <h1>DocSheet</h1>
      <p>Gom bảng từ file Word (.docx) hoặc PDF (kể cả PDF ảnh scan) sang Excel / Google Sheet, gộp nhiều báo cáo, so sánh danh sách.</p>
      <p className="muted">File được xử lý ngay trong trình duyệt, không tải lên máy chủ. Chỉ khi bấm "Đẩy lên Google Sheet" dữ liệu mới gửi tới Google Drive của bạn.</p>
      <nav>
        <button className={tab === 'convert' ? 'active' : ''} onClick={() => setTab('convert')}>
          Chuyển Word → Excel
        </button>
        <button className={tab === 'compare' ? 'active' : ''} onClick={() => setTab('compare')}>
          So sánh danh sách
        </button>
      </nav>
      <div hidden={tab !== 'convert'}>
        <ConvertTab />
      </div>
      <div hidden={tab !== 'compare'}>
        <CompareTab />
      </div>
      <footer className="muted">
        <a href="/privacy.html">Chính sách bảo mật</a>
      </footer>
    </main>
  )
}
