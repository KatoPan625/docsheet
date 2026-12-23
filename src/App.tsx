import { useCallback, useEffect, useMemo, useRef, useState, type CSSProperties } from 'react'
import './App.css'
import type { Table } from './docx/parseDocx'
import { readReportXlsx } from './excel/reportXlsx'
import { sectionsToSheets, type Sheet } from './excel/xlsx'
import { compare, guessHeaderRow, type CompareResult } from './compare/compare'
import { acceptOf, readDocument, type ReadOptions } from './extract'
import { baseName } from './download'
import { DropZone, ExportButtons, MarkdownButton, Preview, SheetList, Spinner } from './ui'
import { ReportPanel, type Converted } from './report/ReportPanel'
import {
  createSessionStore,
  createSessionToken,
  formatSessionDateTime,
  formatSessionTime,
  loadSessionEnabled,
  restoreFiles,
  saveSessionEnabled,
  type StoredSession,
} from './report/sessionStore'
import { TemplateProvider } from './report/templateStore'
import { useTemplate } from './report/useTemplate'
import { PeriodCompare } from './PeriodCompare'
import { ImageTab } from './image/ImageTab'
import { PdfTab } from './pdftools/PdfTab'
import { SearchTab } from './search/SearchTab'

const readAny = async (f: File, opts?: ReadOptions) => (await readDocument(f, undefined, opts)).sections

type TabId = 'convert' | 'compare' | 'images' | 'pdftools' | 'search'

// Named after the user's task, not the file type. icon = path data on a 24 px grid.
const TABS: { id: TabId; label: string; detail: string; icon: string }[] = [
  {
    id: 'convert', label: 'Chuyển sang Excel', detail: 'Từ Word, PDF, bản scan. Gộp được nhiều file',
    icon: 'M4 5h16v14H4zM4 10h16M4 14.5h16M10 5v14',
  },
  {
    id: 'compare', label: 'So sánh', detail: 'Hai danh sách hoặc hai kỳ báo cáo',
    icon: 'M4 5h6v14H4zM14 5h6v14h-6M6 9h2M6 12h2M16 9h2M16 12h2',
  },
  {
    id: 'images', label: 'Đọc ảnh chụp', detail: 'Lấy chữ, lấy bảng hoặc ghép thành PDF',
    icon: 'M4 8h4l1.5-2.5h5L16 8h4v11H4zM15 13a3 3 0 1 1-6 0 3 3 0 0 1 6 0',
  },
  {
    id: 'pdftools', label: 'Tạo, sửa PDF', detail: 'Từ Word, Excel. Tách, gộp, xoay trang',
    icon: 'M6 3h8l4 4v14H6zM14 3v4h4M9 12h6M9 16h6',
  },
  {
    id: 'search', label: 'Tìm hồ sơ', detail: 'Tìm tên, số thụ lý trong nhiều file',
    icon: 'M16.5 10.5a6 6 0 1 1-12 0 6 6 0 0 1 12 0M15 15l5 5',
  },
]

/* ---------------- Tab 1: Bảng ---------------- */

type SaveState =
  | { kind: 'idle' }
  | { kind: 'pending' }
  | { kind: 'saved'; savedAt: number; version: number }
  | { kind: 'error'; message: string }
  | { kind: 'conflict'; message: string }

const SESSION_CONFLICT_MSG = 'Phát hiện tab khác đang lưu phiên làm việc. Đã ngừng tự lưu ở tab này để tránh ghi đè.'

function ConvertTab() {
  const { template } = useTemplate()
  const sessionStore = useMemo(() => createSessionStore(), [])
  const tabTokenRef = useRef<string>(createSessionToken())
  const [files, setFiles] = useState<Converted[]>([])
  const [filesVersion, setFilesVersion] = useState(0)
  const filesVersionRef = useRef(0)
  const [progress, setProgress] = useState<Record<string, string>>({})
  const [saveEnabled, setSaveEnabled] = useState(() => loadSessionEnabled())
  const [sessionLoaded, setSessionLoaded] = useState(false)
  const [pendingSession, setPendingSession] = useState<StoredSession | null>(null)
  const [preserveOldSession, setPreserveOldSession] = useState(false)
  const [sessionNotice, setSessionNotice] = useState('')
  const [saveState, setSaveState] = useState<SaveState>({ kind: 'idle' })
  const saveStateRef = useRef<SaveState>(saveState)
  const debounceRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const saveSeqRef = useRef(0)
  const mountedRef = useRef(true)
  const nextIdRef = useRef(1)

  useEffect(() => {
    saveStateRef.current = saveState
  }, [saveState])

  const cancelDebounce = () => {
    if (debounceRef.current) {
      clearTimeout(debounceRef.current)
      debounceRef.current = null
    }
  }

  const bumpVersion = () => {
    const next = filesVersionRef.current + 1
    filesVersionRef.current = next
    setFilesVersion(next)
    return next
  }

  const persistNow = useCallback(async (targetFiles: Converted[], version: number, force: boolean) => {
    const seq = ++saveSeqRef.current
    const res = await sessionStore.save(targetFiles, tabTokenRef.current, { force })
    if (!mountedRef.current || seq !== saveSeqRef.current) return
    if (res.status === 'saved') {
      setSaveState({ kind: 'saved', savedAt: res.savedAt, version })
    } else if (res.status === 'conflict') {
      setSaveState({ kind: 'conflict', message: SESSION_CONFLICT_MSG })
    } else {
      setSaveState({ kind: 'error', message: res.message })
    }
  }, [sessionStore])

  useEffect(() => {
    mountedRef.current = true
    void sessionStore.load().then((res) => {
      if (!mountedRef.current) return
      if (res.status === 'ok') {
        setPendingSession(res.session)
      } else if (res.status === 'corrupt') {
        setSessionNotice(res.message)
      } else if (res.status === 'error' && loadSessionEnabled()) {
        setSaveState({ kind: 'error', message: res.message })
      }
      setSessionLoaded(true)
    })
    return () => {
      mountedRef.current = false
      if (debounceRef.current) {
        clearTimeout(debounceRef.current)
        debounceRef.current = null
      }
    }
  }, [sessionStore])

  const isConflict = saveState.kind === 'conflict'
  useEffect(() => {
    cancelDebounce()
    if (!sessionLoaded || !saveEnabled || pendingSession || preserveOldSession || isConflict) return
    if (!files.length) return
    const cur = saveStateRef.current
    if (cur.kind === 'saved' && cur.version === filesVersion) return
    setSaveState({ kind: 'pending' })
    debounceRef.current = setTimeout(() => {
      debounceRef.current = null
      void persistNow(files, filesVersion, false)
    }, 800)
    return cancelDebounce
  }, [files, filesVersion, saveEnabled, sessionLoaded, pendingSession, preserveOldSession, isConflict, persistNow])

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
    if (!out.length) return
    bumpVersion()
    setFiles((prev) => [...prev, ...out])
  }

  const ok = useMemo(() => files.filter((f) => !f.error), [files])
  const progressList = Object.values(progress)
  const hasFiles = files.length > 0

  const handleToggleSave = (checked: boolean) => {
    saveSessionEnabled(checked)
    setSaveEnabled(checked)
    if (!checked) {
      cancelDebounce()
      saveSeqRef.current++
      setSaveState({ kind: 'idle' })
      if (!pendingSession && !preserveOldSession && saveStateRef.current.kind !== 'conflict') {
        void sessionStore.clear()
      }
    } else {
      setSessionNotice('')
      setSaveState({ kind: 'idle' })
    }
  }

  const handleReopenSession = async () => {
    if (!pendingSession) return
    const target = pendingSession
    const restored = restoreFiles(target.files)
    nextIdRef.current = Math.max(nextIdRef.current, ...restored.map((f) => f.id + 1), 1)
    if (saveEnabled) {
      const claimRes = await sessionStore.claim(target.token, tabTokenRef.current)
      if (!mountedRef.current) return
      const nextVer = bumpVersion()
      setFiles(restored)
      setPendingSession(null)
      setPreserveOldSession(false)
      setSessionNotice('')
      if (claimRes.status === 'claimed') {
        setSaveState({ kind: 'saved', savedAt: target.savedAt, version: nextVer })
      } else if (claimRes.status === 'conflict') {
        setSaveState({ kind: 'conflict', message: SESSION_CONFLICT_MSG })
      } else if (claimRes.status === 'error') {
        setSaveState({ kind: 'error', message: claimRes.message })
      } else {
        setSaveState({ kind: 'idle' })
      }
      return
    }
    bumpVersion()
    setFiles(restored)
    setPendingSession(null)
    setPreserveOldSession(false)
    setSessionNotice('')
    setSaveState({ kind: 'idle' })
  }

  const handleDeletePendingSession = () => {
    setPendingSession(null)
    setPreserveOldSession(false)
    setSessionNotice('')
    void sessionStore.clear()
  }

  const handleKeepOldSession = () => {
    setPendingSession(null)
    setPreserveOldSession(true)
  }

  const handleReplaceWithNewSession = () => {
    setPendingSession(null)
    setPreserveOldSession(false)
    setSessionNotice('')
    saveSessionEnabled(true)
    setSaveEnabled(true)
    setSaveState({ kind: 'pending' })
    cancelDebounce()
    void persistNow(files, filesVersionRef.current, true)
  }

  const clearAllFiles = () => {
    cancelDebounce()
    saveSeqRef.current++
    bumpVersion()
    setFiles([])
    setSaveState({ kind: 'idle' })
    if (!pendingSession && !preserveOldSession && saveStateRef.current.kind !== 'conflict') {
      void sessionStore.clear()
    }
  }

  const removeFile = (id: number) => {
    const next = files.filter((x) => x.id !== id)
    if (!next.length) {
      clearAllFiles()
      return
    }
    bumpVersion()
    setFiles(next)
  }

  const handleFilesChange = (updatedOk: Converted[]) => {
    const byId = new Map(updatedOk.map((f) => [f.id, f]))
    bumpVersion()
    setFiles((prev) =>
      prev.map((f) => {
        const next = byId.get(f.id)
        if (!next || next === f) return f
        return { ...next, sheets: sectionsToSheets(next.sections) }
      }),
    )
  }

  const sessionSaved =
    saveEnabled &&
    !pendingSession &&
    !preserveOldSession &&
    saveState.kind === 'saved' &&
    saveState.version === filesVersion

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
        {sessionNotice && (
          <p className="error" role="status">
            {sessionNotice}
          </p>
        )}
        {pendingSession && !hasFiles && (
          <div className="session-banner" role="status">
            <span>
              Phiên làm việc lúc {formatSessionDateTime(pendingSession.savedAt)}, {pendingSession.files.length} file
            </span>
            <div className="session-banner-actions">
              <button type="button" onClick={() => void handleReopenSession()}>
                Mở lại
              </button>
              <button type="button" className="link danger" onClick={handleDeletePendingSession}>
                Xóa
              </button>
            </div>
          </div>
        )}
        {pendingSession && hasFiles && (
          <div className="session-banner" role="alert">
            <span>
              Đang có phiên làm việc lúc {formatSessionDateTime(pendingSession.savedAt)}, {pendingSession.files.length} file. Giữ phiên cũ hay thay bằng phiên mới?
            </span>
            <div className="session-banner-actions">
              <button type="button" onClick={handleKeepOldSession}>
                Giữ phiên cũ
              </button>
              <button type="button" onClick={handleReplaceWithNewSession}>
                Thay bằng phiên mới
              </button>
            </div>
          </div>
        )}
        {hasFiles && (
          <div className="session-bar">
            <div className="session-bar-head">
              <label className="check">
                <input
                  type="checkbox"
                  checked={saveEnabled}
                  onChange={(e) => handleToggleSave(e.target.checked)}
                />
                Lưu phiên trên máy này
              </label>
              {saveEnabled && saveState.kind === 'saved' && saveState.version === filesVersion && (
                <span className="muted">Đã lưu lúc {formatSessionTime(saveState.savedAt)}</span>
              )}
              {saveEnabled && saveState.kind === 'pending' && <span className="muted">Đang lưu…</span>}
            </div>
            <p className="muted">Dữ liệu chỉ nằm trong trình duyệt này, tự xóa sau 7 ngày. Đừng bật trên máy dùng chung.</p>
            {preserveOldSession && (
              <p className="muted">Đang giữ phiên cũ nên phiên này không tự lưu.</p>
            )}
            {(saveState.kind === 'error' || saveState.kind === 'conflict') && (
              <p className="error" role="alert">
                {saveState.message}
              </p>
            )}
          </div>
        )}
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
          onClear={clearAllFiles}
          onFilesChange={handleFilesChange}
          sessionSaved={sessionSaved}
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
                onClick={() => removeFile(f.id)}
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

  return (
    <TemplateProvider>
      <main>
        <header className="top-bar content-narrow">
          <h1 className="brand">DocSheet</h1>
          <nav className="task-nav" aria-label="Chọn việc cần làm">
            {TABS.map((t) => (
              <button
                key={t.id}
                type="button"
                className={tab === t.id ? 'active' : undefined}
                aria-current={tab === t.id ? 'page' : undefined}
                onClick={() => setTab(t.id)}
              >
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <path d={t.icon} />
                </svg>
                <span className="task-label">{t.label}</span>
                <span className="task-detail">{t.detail}</span>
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
        <div hidden={tab !== 'search'}>
          <SearchTab />
        </div>
        <footer>
          <a href="/privacy.html">Chính sách bảo mật</a>
        </footer>
      </main>
    </TemplateProvider>
  )
}
