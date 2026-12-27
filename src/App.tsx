import { useCallback, useEffect, useEffectEvent, useMemo, useRef, useState, type ReactNode } from 'react'
import { createPortal } from 'react-dom'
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
import type { CollectedFile } from './search/searchFiles'
import { WordTab } from './pdftools/WordTab'
import { SearchablePdfTab } from './pdftools/SearchablePdfTab'
import { Home } from './Home'
import { NewVersion } from './NewVersion'
import { type TaskId } from './tasks'
import { useInitialFiles } from './useInitialFiles'

/** The same name, size and time can still be two lists from two folders. */
async function isSameFile(a: File, b: File) {
  if (a === b) return true
  if (a.name !== b.name || a.size !== b.size || a.lastModified !== b.lastModified) return false
  try {
    const [x, y] = (await Promise.all([a.arrayBuffer(), b.arrayBuffer()])).map((buf) => new Uint8Array(buf))
    return x.every((v, i) => v === y[i])
  } catch {
    return false // the first copy has changed on disk since
  }
}

const readAny = async (f: File, opts?: ReadOptions) => (await readDocument(f, undefined, opts)).sections

/* ---------------- Chuyển sang Excel ---------------- */

type SaveState =
  | { kind: 'idle' }
  | { kind: 'pending' }
  | { kind: 'saved'; savedAt: number; version: number }
  | { kind: 'error'; message: string }
  | { kind: 'conflict'; message: string }

const SESSION_CONFLICT_MSG = 'Phát hiện tab khác đang lưu phiên làm việc. Đã ngừng tự lưu ở tab này để tránh ghi đè.'

function ConvertTab({
  initialFiles,
  shown,
  offerSlot,
  onOpen,
  onClear,
  onUnsaved,
}: {
  initialFiles?: File[]
  shown: boolean
  offerSlot: HTMLElement | null // place on the home screen, while it is open, to offer the saved session
  onOpen: () => void
  onClear: () => void
  onUnsaved: (unsaved: boolean) => void
}) {
  const { template } = useTemplate()
  const sessionStore = useMemo(() => createSessionStore(), [])
  const tabTokenRef = useRef<string>(createSessionToken())
  const [files, setFiles] = useState<Converted[]>([])
  const [edited, setEdited] = useState(false)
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
    const known = await Promise.all(list.map(async (f) => {
      for (const x of files) if (!x.error && x.file && (await isSameFile(x.file, f))) return true
      return false
    }))
    const twice = list.filter((_, i) => known[i]).map((f) => f.name)
    setSessionNotice(twice.length ? `Đã có trong danh sách, không thêm lần nữa: ${twice.join(', ')}` : '')
    const out = await Promise.all(
      list.filter((_, i) => !known[i]).map(async (f): Promise<Converted> => {
        const id = nextIdRef.current++
        const key = String(id)
        const ext = f.name.toLowerCase().split('.').pop() ?? ''
        const source = ext === 'pdf' ? ({ kind: 'pdf', file: f } as const) : ({ kind: 'file', file: f } as const)
        setProgress((prev) => ({ ...prev, [key]: `${f.name}: Đang đọc…` }))
        try {
          if (ext === 'xlsx') {
            const { sections, info } = await readReportXlsx(await f.arrayBuffer(), template)
            if (!sections.some((s) => s.tables.length)) {
              return { id, name: f.name, sections, info, sheets: [], file: f, source, error: 'Không tìm thấy bảng nào' }
            }
            return { id, name: f.name, sections, info, sheets: sectionsToSheets(sections), file: f, source }
          }
          const { sections, info, ocr, pictures, note } = await readDocument(f, ['docx', 'pdf'], {
            onProgress: (p) => setProgress((prev) => ({ ...prev, [key]: `${f.name}: ${p.detail}` })),
          })
          if (!sections.some((s) => s.tables.length)) {
            return { id, name: f.name, sections, info, sheets: [], ocr, file: f, source, error: 'Không tìm thấy bảng nào' }
          }
          return { id, name: f.name, sections, info, sheets: sectionsToSheets(sections), ocr, file: f, source: pictures ? { kind: 'images', ...pictures } : source, note }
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

  useInitialFiles(initialFiles, (list) => void add(list))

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
        void sessionStore.clear(tabTokenRef.current)
      }
    } else {
      setSessionNotice('')
      setSaveState({ kind: 'idle' })
    }
  }

  const handleReopenSession = async () => {
    if (!pendingSession) return
    // claimed also when saving is off, so that "Xóa" in this tab deletes it
    const claim = await sessionStore.claim(pendingSession.token, tabTokenRef.current)
    const latest = claim.status === 'claimed' ? claim : await sessionStore.load()
    if (!mountedRef.current) return
    if (latest.status !== 'claimed' && latest.status !== 'ok') {
      if (latest.status !== 'error') setPendingSession(null)
      setSessionNotice('message' in latest ? latest.message : 'Phiên làm việc không còn trên máy này.')
      onOpen()
      return
    }
    if (latest.session.token !== pendingSession.token && latest.status === 'ok') {
      // another tab has saved other files since: show which ones before opening them
      setPendingSession(latest.session)
      setSessionNotice('Phiên đã lưu vừa được tab khác thay đổi. Xem lại giờ và số file rồi bấm Mở lại.')
      return
    }
    onOpen()
    const restored = restoreFiles(latest.session.files)
    nextIdRef.current = Math.max(nextIdRef.current, ...restored.map((f) => f.id + 1), 1)
    const version = bumpVersion()
    setFiles(restored)
    setPendingSession(null)
    setPreserveOldSession(false)
    setSessionNotice('')
    if (!saveEnabled) {
      setSaveState({ kind: 'idle' })
    } else if (latest.status === 'claimed') {
      setSaveState({ kind: 'saved', savedAt: latest.session.savedAt, version })
    } else if (claim.status === 'error') {
      setSaveState({ kind: 'error', message: claim.message })
    } else {
      setSaveState({ kind: 'conflict', message: SESSION_CONFLICT_MSG })
    }
  }

  const handleDeletePendingSession = () => {
    setPendingSession(null)
    setPreserveOldSession(false)
    setSessionNotice('')
    if (pendingSession) void sessionStore.clear(pendingSession.token)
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
      void sessionStore.clear(tabTokenRef.current)
    }
    onClear()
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

  const unsaved = ok.length > 0 && edited && !sessionSaved
  const reportUnsaved = useEffectEvent(onUnsaved)
  useEffect(() => reportUnsaved(unsaved), [unsaved])

  const sessionOffer = pendingSession && !hasFiles && !progressList.length && (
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
  )

  return (
    <>
      {offerSlot && createPortal(sessionOffer && <>{sessionNotice && <p className="error" role="status">{sessionNotice}</p>}{sessionOffer}</>, offerSlot)}
      <div hidden={!shown}>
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
          {shown && sessionOffer}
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
            onUnsavedChange={setEdited}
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
      </div>
    </>
  )
}

/* ---------------- So sánh hai danh sách ---------------- */

interface SideState {
  fileName: string
  tables: { label: string; table: Table }[]
  tableIdx: number
  headerRow: number // 1-based for the user
  keyCols: number[]
  error?: string
}
const emptySide: SideState = { fileName: '', tables: [], tableIdx: 0, headerRow: 1, keyCols: [] }

function SidePicker({
  label,
  side,
  setSide,
  initialFile,
  onReplace,
}: {
  label: string
  side: SideState
  setSide: (s: SideState) => void
  initialFile?: File
  onReplace: () => void
}) {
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
  useInitialFiles(initialFile && [initialFile], (list) => void load(list))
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
        onFiles={(f) => {
          if (!f.length) return
          onReplace()
          void load(f)
        }}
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

function CompareTab({ initialFiles, onReplace }: { initialFiles?: File[]; onReplace: () => void }) {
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
  const resultSheets = useMemo<Sheet[]>(() => {
    if (!ran) return []
    // by default only the key columns (e.g. Họ tên); "#" numbers the list
    const list = (name: string, h: string[], rows: string[][], cols: number[]): Sheet => {
      const pick = (r: string[]) => (fullRows ? r : cols.map((c) => r[c] ?? ''))
      return { name, rows: [['#', ...pick(h)], ...rows.map((r, i) => [String(i + 1), ...pick(r)])], headerRows: [0] }
    }
    return [
      list('Khớp (có ở cả hai)', ran.result.header.a, ran.result.matchedA, ran.keyA),
      list('Có ở A, thiếu ở B', ran.result.header.a, ran.result.onlyA, ran.keyA),
      list('Có ở B, thiếu ở A', ran.result.header.b, ran.result.onlyB, ran.keyB),
      list('Trùng trong A', ran.result.header.a, ran.result.dupA, ran.keyA),
      list('Trùng trong B', ran.result.header.b, ran.result.dupB, ran.keyB),
    ]
  }, [ran, fullRows])

  return (
    <>
      <h2 className={anyFile || initialFiles?.length ? 'sr-only' : 'tab-title'}>So sánh hai danh sách</h2>
      <div className="content-narrow">
        <div className="sides">
          <SidePicker label="File A" side={a} setSide={(s) => (setA(s), setRan(null))} initialFile={initialFiles?.[0]} onReplace={onReplace} />
          <SidePicker label="File B" side={b} setSide={(s) => (setB(s), setRan(null))} initialFile={initialFiles?.[1]} onReplace={onReplace} />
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
              <button type="button" onClick={() => (setA(b), setB(a), setRan(null))}>
                Đổi chỗ A và B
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
  )
}

/* ---------------- Word, Markdown ---------------- */

function DocumentsTab({ files }: { files: File[] }) {
  return (
    <div className="content-narrow">
      <h2 className="tab-title">Chuyển sang {files.some((f) => /\.pdf$/i.test(f.name)) && 'Word, '}Markdown</h2>
      {files.map((f, i) => (
        <section key={i} className="card">
          <h3>{f.name}</h3>
          <div className="actions">
            <MarkdownButton file={f} />
          </div>
        </section>
      ))}
    </div>
  )
}

interface Run {
  key: number // a new key starts the tool afresh
  label: string
  open: boolean // offered on the home screen to go back to
  files: CollectedFile[]
}

const sameFiles = (a: CollectedFile[], b: CollectedFile[]) => a.length === b.length && a.every((f, i) => f.file === b[i].file)

export default function App() {
  const [files, setFiles] = useState<CollectedFile[]>([])
  const [task, setTask] = useState<TaskId | null>(null)
  const [offerSlot, setOfferSlot] = useState<HTMLElement | null>(null)
  // Tools stay mounted, so coming back to one keeps its work as long as the files are the same.
  const [runs, setRuns] = useState<Partial<Record<TaskId, Run>>>({})

  const unsaved = useRef(new Set<TaskId>())
  const markUnsaved = (id: TaskId) => (yes: boolean) => {
    if (yes) unsaved.current.add(id)
    else unsaved.current.delete(id)
  }

  const patchRun = (id: TaskId, change: Partial<Run>) =>
    setRuns((prev) => ({ ...prev, [id]: { key: 0, label: '', open: true, files: [], ...prev[id], ...change } }))
  const show = (id: TaskId) => {
    setTask(id)
    window.scrollTo(0, 0)
  }
  const pick = (id: TaskId, label: string, next: CollectedFile[]) => {
    const run = runs[id]
    if (!run || !sameFiles(run.files, next)) {
      if (unsaved.current.has(id) && !window.confirm('Bạn có thay đổi chưa tải về. Vẫn muốn bỏ và làm với các file mới?')) return
      unsaved.current.delete(id)
      patchRun(id, { key: (run?.key ?? 0) + 1, label, open: true, files: next })
    }
    show(id)
  }
  const cleared = (id: TaskId) => {
    patchRun(id, { open: false, files: [] })
    setTask(null)
  }
  // The tool now holds another file, so choosing this job on the home screen must start it afresh.
  const replaced = (id: TaskId) => () => patchRun(id, { files: [] })
  const tool = (id: TaskId, render: (files: File[], run: Run) => ReactNode) => {
    const run = runs[id]
    return run && <div key={`${id}${run.key}`} hidden={task !== id}>{render(run.files.map((f) => f.file), run)}</div>
  }

  const openRuns = (Object.entries(runs) as [TaskId, Run][]).filter(([, run]) => run.open)

  return (
    <TemplateProvider>
      <main>
        <header className="top-bar content-narrow">
          <h1 className="brand">DocSheet</h1>
          {task && (
            <button type="button" autoFocus onClick={() => setTask(null)}>
              ← Chọn việc khác
            </button>
          )}
        </header>
        <NewVersion />
        <div hidden={task !== null}>
          {openRuns.length > 0 && (
            <nav className="open-tasks content-narrow" aria-label="Việc đang mở">
              {openRuns.map(([id, run]) => (
                <button key={id} type="button" onClick={() => show(id)}>
                  Quay lại: {run.label}
                </button>
              ))}
            </nav>
          )}
          <div ref={setOfferSlot} className="content-narrow" />
          <Home files={files} onFiles={setFiles} onPick={(t) => pick(t.id, t.label, t.files)} />
        </div>
        <ConvertTab
          key={`convert${runs.convert?.key ?? 0}`}
          initialFiles={runs.convert?.files.map((f) => f.file)}
          shown={task === 'convert'}
          offerSlot={task === null ? offerSlot : null}
          onOpen={() => {
            patchRun('convert', { label: 'Chuyển sang Excel', open: true })
            show('convert')
          }}
          onClear={() => cleared('convert')}
          onUnsaved={markUnsaved('convert')}
        />
        {tool('lists', (f) => <CompareTab initialFiles={f} onReplace={replaced('lists')} />)}
        {tool('periods', (f) => <PeriodCompare initialFiles={f} />)}
        {tool('images', (f) => <ImageTab initialFiles={f} onClear={() => cleared('images')} onUnsaved={markUnsaved('images')} />)}
        {tool('pages', (f) => <PdfTab initialFiles={f} onClear={() => cleared('pages')} onUnsaved={markUnsaved('pages')} />)}
        {tool('format', (f) => <WordTab format initialFiles={f} onReplace={replaced('format')} />)}
        {tool('toPdf', (f) => <WordTab initialFiles={f} onReplace={replaced('toPdf')} />)}
        {tool('searchable', (f) => <SearchablePdfTab initialFiles={f} onReplace={replaced('searchable')} />)}
        {tool('documents', (f) => <DocumentsTab files={f} />)}
        {tool('search', (_, run) => <SearchTab initialFiles={run.files} onClear={() => cleared('search')} />)}
        <footer>
          <a href="/privacy.html">Chính sách bảo mật</a>
        </footer>
      </main>
    </TemplateProvider>
  )
}
