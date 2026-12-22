import { useMemo, useRef, useState, type CSSProperties } from 'react'
import './App.css'
import type { Table } from './docx/parseDocx'
import { readReportXlsx } from './excel/reportXlsx'
import { sectionsToSheets, type Sheet } from './excel/xlsx'
import { compare, guessHeaderRow, type CompareResult } from './compare/compare'
import { acceptOf, readDocument, type ReadOptions } from './extract'
import { baseName } from './download'
import { DropZone, ExportButtons, MarkdownButton, Preview, SheetList, Spinner } from './ui'
import { ReportPanel, type Converted } from './report/ReportPanel'
import { TemplateProvider } from './report/templateStore'
import { useTemplate } from './report/useTemplate'
import { PeriodCompare } from './PeriodCompare'
import { ImageTab } from './image/ImageTab'
import { PdfTab } from './pdftools/PdfTab'

const readAny = async (f: File, opts?: ReadOptions) => (await readDocument(f, undefined, opts)).sections

type TabId = 'convert' | 'compare' | 'images' | 'pdftools'

const TABS: { id: TabId; label: string }[] = [
  { id: 'convert', label: 'Bảng' },
  { id: 'compare', label: 'So sánh' },
  { id: 'images', label: 'Ảnh' },
  { id: 'pdftools', label: 'PDF' },
]

/* ---------------- Tab 1: Bảng ---------------- */

function ConvertTab() {
  const { template } = useTemplate()
  const [files, setFiles] = useState<Converted[]>([])
  const [progress, setProgress] = useState<Record<string, string>>({})
  const nextIdRef = useRef(1)

  const add = async (list: File[]) => {
    const out = await Promise.all(
      list.map(async (f): Promise<Converted> => {
        const id = nextIdRef.current++
        const key = String(id)
        const ext = f.name.toLowerCase().split('.').pop() ?? ''
        const source = ext === 'pdf' ? ({ kind: 'pdf', file: f } as const) : ({ kind: 'file', file: f } as const)
        try {
          if (ext === 'xlsx') {
            setProgress((prev) => ({ ...prev, [key]: `${f.name}: Đang đọc…` }))
            const { sections, info } = await readReportXlsx(await f.arrayBuffer(), template)
            if (!sections.length) {
              return { id, name: f.name, sections, info, sheets: [], file: f, source, error: 'Không tìm thấy bảng nào' }
            }
            return { id, name: f.name, sections, info, sheets: sectionsToSheets(sections), file: f, source }
          }
          const { sections, info, ocr } = await readDocument(f, ['docx', 'pdf'], {
            onProgress: (p) => setProgress((prev) => ({ ...prev, [key]: `${f.name}: ${p.detail}` })),
          })
          if (!sections.length) {
            return { id, name: f.name, sections, info, sheets: [], ocr, file: f, source, error: 'Không tìm thấy bảng nào' }
          }
          return { id, name: f.name, sections, info, sheets: sectionsToSheets(sections), ocr, file: f, source }
        } catch (e) {
          return { id, name: f.name, sections: [], info: {}, sheets: [], file: f, source, error: (e as Error).message }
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
  const hasFiles = files.length > 0

  const handleFilesChange = (updatedOk: Converted[]) => {
    const byId = new Map(updatedOk.map((f) => [f.id, f]))
    setFiles((prev) =>
      prev.map((f) => {
        const next = byId.get(f.id)
        if (!next || next === f) return f
        return { ...next, sheets: sectionsToSheets(next.sections) }
      }),
    )
  }

  return (
    <>
      <h2 className={hasFiles ? 'sr-only' : 'tab-title'}>Chuyển bảng Word, PDF sang Excel</h2>
      <div className="content-narrow">
        <DropZone
          accept={acceptOf(['docx', 'pdf', 'xlsx'])}
          multiple
          compact={hasFiles}
          primary={!hasFiles}
          onFiles={(list) => void add(list)}
          label={hasFiles ? 'Thêm file' : 'Kéo file vào đây'}
          hint="Word, PDF hoặc Excel"
          cta="Chọn file"
        />
        {!hasFiles && <p className="foot-note">File được xử lý ngay trên máy bạn.</p>}
        {progressList.length > 0 && (
          <div className="progress">
            {progressList.map((msg, i) => (
              <p key={i} className="progress-row">
                <Spinner />
                <span>{msg}</span>
              </p>
            ))}
          </div>
        )}
      </div>

      {ok.length > 0 && (
        <ReportPanel
          files={ok}
          extraActions={files.length === 1 && ok.length === 1 && ok[0].file ? <MarkdownButton file={ok[0].file} /> : undefined}
          onClear={() => setFiles([])}
          onFilesChange={handleFilesChange}
        />
      )}

      {files.length > 1 && <h3 className="subhead">Từng file riêng</h3>}
      {files.map((f) =>
        files.length > 1 || f.error ? (
          <section key={f.id} className="card">
            <header className="card-head">
              <div>
                <h3>
                  {f.name}
                  {f.info.judge && <span className="muted"> · {f.info.judge}</span>}
                  {f.ocr && <span className="muted"> · OCR {f.ocr.avgConfidence}%</span>}
                </h3>
              </div>
              <button
                type="button"
                className="link danger"
                onClick={() => setFiles(files.filter((x) => x.id !== f.id))}
              >
                Xóa
              </button>
            </header>
            {f.error ? (
              <>
                <p className="error">{f.error}</p>
                {f.file && (
                  <div className="actions">
                    <MarkdownButton file={f.file} />
                  </div>
                )}
              </>
            ) : (
              <>
                <div className="actions report-export-bar">
                  <ExportButtons title={baseName(f.name)} sheets={f.sheets} primary={false} />
                  {f.file && <MarkdownButton file={f.file} />}
                </div>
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
  const hasFile = Boolean(side.fileName)
  return (
    <div className="side">
      <div className="side-head">
        <h3>{label}</h3>
      </div>
      <DropZone
        accept=".docx,.pdf,.xlsx"
        compact={hasFile}
        onFiles={(f) => void load(f)}
        label={side.fileName || 'Kéo file vào đây'}
        hint="Word, PDF hoặc Excel"
        cta={hasFile ? 'Đổi file' : 'Chọn file'}
      />
      {loading && (
        <p className="progress-row">
          <Spinner />
          <span>{loading}</span>
        </p>
      )}
      {side.error && <p className="error">{side.error}</p>}
      {side.tables.length > 0 && (
        <>
          <label>
            Mục / sheet
            <select
              value={side.tableIdx}
              onChange={(e) => {
                const tableIdx = +e.target.value
                setSide({ ...side, tableIdx, headerRow: guessHeaderRow(side.tables[tableIdx].table) + 1, keyCols: [] })
              }}
            >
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
          <details className="settings-row">
            <summary>Xem trước</summary>
            <Preview rows={table} bold={[side.headerRow - 1]} />
          </details>
        </>
      )}
    </div>
  )
}

function CompareTab() {
  const [mode, setMode] = useState<'lists' | 'periods'>('lists')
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
  const hasBothTables = a.tables.length > 0 && b.tables.length > 0
  const ready = hasBothTables && a.keyCols.length > 0 && a.keyCols.length === b.keyCols.length
  const anyFile = Boolean(a.fileName || b.fileName)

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

  const modeStyle = { '--seg-index': mode === 'lists' ? 0 : 1 } as CSSProperties

  return (
    <>
      <h2 className={mode === 'lists' && result ? 'sr-only' : 'tab-title'}>
        {mode === 'lists' ? 'So sánh hai danh sách' : 'So sánh hai kỳ báo cáo'}
      </h2>
      <div className="content-narrow">
        <div className="segmented segmented-2" role="group" aria-label="Chế độ so sánh" style={modeStyle}>
          <span className="segmented-thumb" aria-hidden="true" />
          <button
            type="button"
            className={mode === 'lists' ? 'active' : undefined}
            aria-pressed={mode === 'lists'}
            onClick={() => setMode('lists')}
          >
            Hai danh sách
          </button>
          <button
            type="button"
            className={mode === 'periods' ? 'active' : undefined}
            aria-pressed={mode === 'periods'}
            onClick={() => setMode('periods')}
          >
            Hai kỳ báo cáo
          </button>
        </div>
      </div>

      {mode === 'periods' ? (
        <PeriodCompare />
      ) : (
        <>
          <div className="content-narrow">
            <div className="sides">
              <SidePicker label="File A" side={a} setSide={(s) => (setA(s), setRan(null))} />
              <SidePicker label="File B" side={b} setSide={(s) => (setB(s), setRan(null))} />
            </div>
            {!anyFile && <p className="foot-note">File được xử lý ngay trên máy bạn.</p>}
            {hasBothTables && (
              <div className="compare-options">
                <label className="check">
                  <input type="checkbox" checked={strip} onChange={(e) => setStrip(e.target.checked)} />
                  Bỏ qua dấu tiếng Việt khi so (vd &quot;Nguyen Van An&quot; = &quot;Nguyễn Văn An&quot;)
                </label>
                <div className="actions">
                  <button
                    type="button"
                    className={!result ? 'primary' : undefined}
                    disabled={!ready}
                    onClick={run}
                  >
                    So sánh
                  </button>
                  {!ready && <span className="muted">Chọn cùng số cột khóa ở hai bên</span>}
                  {err && <span className="error">{err}</span>}
                </div>
              </div>
            )}
          </div>
          {result && (
            <section className="card">
              <header className="report-head">
                <div className="report-meta">
                  <h3 className="report-title">Kết quả so sánh</h3>
                  <p className="report-count">
                    Khớp <b>{result.matched}</b> · Có ở A thiếu ở B: <b>{result.onlyA.length}</b> · Có ở B thiếu ở A:{' '}
                    <b>{result.onlyB.length}</b> · Trùng trong A: <b>{result.dupA.length}</b> · Trùng trong B:{' '}
                    <b>{result.dupB.length}</b>
                  </p>
                  <p className="muted">
                    A = {a.fileName}, B = {b.fileName}
                  </p>
                </div>
                <div className="report-export-bar">
                  <ExportButtons title={`So sánh ${nameA} - ${nameB}`} sheets={resultSheets} />
                </div>
              </header>
              <div className="filters">
                <label className="check">
                  <input type="checkbox" checked={fullRows} onChange={(e) => setFullRows(e.target.checked)} />
                  Hiện đầy đủ các cột (mặc định chỉ hiện cột khóa đã chọn)
                </label>
              </div>
              {resultSheets.map((s) => (
                <details key={s.name} className="sheet-details" open={s.rows.length > 1}>
                  <summary>
                    <span className="summary-main">
                      <span>{s.name}</span>
                      <span className="muted">{s.rows.length - 1}</span>
                    </span>
                  </summary>
                  <Preview rows={s.rows} max={200} bold={s.headerRows} />
                </details>
              ))}
            </section>
          )}
        </>
      )}
    </>
  )
}

export default function App() {
  const [tab, setTab] = useState<TabId>('convert')
  const tabIndex = TABS.findIndex((t) => t.id === tab)
  const navStyle = { '--seg-index': tabIndex } as CSSProperties

  return (
    <TemplateProvider>
      <main>
        <header className="top-bar content-narrow">
          <h1 className="brand">DocSheet</h1>
          <nav className="segmented" aria-label="Chức năng chính" style={navStyle}>
            <span className="segmented-thumb" aria-hidden="true" />
            {TABS.map((t) => (
              <button
                key={t.id}
                type="button"
                className={tab === t.id ? 'active' : undefined}
                aria-current={tab === t.id ? 'page' : undefined}
                onClick={() => setTab(t.id)}
              >
                {t.label}
              </button>
            ))}
          </nav>
        </header>
        <div hidden={tab !== 'convert'}>
          <ConvertTab />
        </div>
        <div hidden={tab !== 'compare'}>
          <CompareTab />
        </div>
        <div hidden={tab !== 'images'}>
          <ImageTab />
        </div>
        <div hidden={tab !== 'pdftools'}>
          <PdfTab />
        </div>
        <footer>
          <a href="/privacy.html">Chính sách bảo mật</a>
        </footer>
      </main>
    </TemplateProvider>
  )
}
