import { useEffect, useRef, useState, type CSSProperties, type FormEvent } from 'react'
import { WordTab } from './WordTab'
import { baseName, download } from '../download'
import { DropZone, Spinner } from '../ui'
import { assemblePdf, parsePageRanges, PASSWORD_ERROR, type PageRef, type Rotation } from './pages'
import { SearchablePdfTab } from './SearchablePdfTab'

interface SourceRecord {
  id: number
  name: string
  data: Uint8Array
}

interface PageItem {
  id: number
  sourceId: number
  sourceName: string
  pageIndex: number
  rotate: Rotation
  selected: boolean
  thumbUrl: string | null
}

interface PdfjsViewportLike {
  width: number
  height: number
}

interface PdfjsPageLike {
  getViewport: (opts: { scale: number }) => PdfjsViewportLike
  render: (params: {
    canvasContext: CanvasRenderingContext2D
    viewport: PdfjsViewportLike
    canvas?: HTMLCanvasElement
  }) => { promise: Promise<void> }
  cleanup?: () => void
}

interface PdfjsDocumentLike {
  numPages: number
  getPage: (n: number) => Promise<PdfjsPageLike>
  cleanup?: () => Promise<void>
  destroy?: () => Promise<void>
}

interface PdfjsLoadingTaskLike {
  promise: Promise<PdfjsDocumentLike>
  destroy?: () => Promise<void>
}

interface PdfjsLibLike {
  GlobalWorkerOptions: { workerSrc: string }
  getDocument: (src: { data: Uint8Array; verbosity?: number }) => PdfjsLoadingTaskLike
}

const THUMB_LONG_EDGE = 200

function isPasswordError(err: unknown): boolean {
  const e = err as { name?: string; message?: string } | null
  return e?.name === 'PasswordException' || /password/i.test(e?.message ?? '')
}

function nextRotation(r: Rotation): Rotation {
  return ((r + 90) % 360) as Rotation
}

function buildOutputName(sourceNames: string[], pageCount: number, mode: 'all' | 'selected'): string {
  const first = baseName(sourceNames[0] ?? 'tai-lieu') || 'tai-lieu'
  if (mode === 'selected') return `${first} (tách ${pageCount} trang).pdf`
  if (sourceNames.length > 1) return `${first} (gộp ${sourceNames.length} file).pdf`
  return `${first}.pdf`
}

function uniqueNames(items: PageItem[]): string[] {
  const seen = new Set<number>()
  const names: string[] = []
  for (const it of items) {
    if (seen.has(it.sourceId)) continue
    seen.add(it.sourceId)
    names.push(it.sourceName)
  }
  return names
}

function MoveLeftIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M12.5 8H3.5M7.5 4L3.5 8l4 4" />
    </svg>
  )
}

function MoveRightIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M3.5 8h9M8.5 4l4 4-4 4" />
    </svg>
  )
}

function RotateIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M13 8a5 5 0 1 1-1.46-3.54L13 6" />
      <path d="M13 2.5V6H9.5" />
    </svg>
  )
}

function TrashIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M2.5 4.5h11M6 4.5V3h4v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5" />
    </svg>
  )
}

export function PdfTab() {
  const [mode, setMode] = useState<'pages' | 'word' | 'search'>('pages')
  const [pages, setPages] = useState<PageItem[]>([])
  const [errors, setErrors] = useState<string[]>([])
  const [progress, setProgress] = useState('')
  const [rangeText, setRangeText] = useState('')
  const [rangeError, setRangeError] = useState('')
  const [exporting, setExporting] = useState(false)

  const nextSourceIdRef = useRef(1)
  const nextPageIdRef = useRef(1)
  const sourcesRef = useRef<Map<number, SourceRecord>>(new Map())
  const activeSourceIdsRef = useRef<Set<number>>(new Set())
  const loadedSourceIdsRef = useRef<Set<number>>(new Set())
  const activePageIdsRef = useRef<Set<number>>(new Set())
  const queueRef = useRef<SourceRecord[]>([])
  const drainingRef = useRef(false)
  const unmountedRef = useRef(false)
  const pdfjsRef = useRef<Promise<PdfjsLibLike> | null>(null)
  const activeSourceIdRef = useRef<number | null>(null)
  const activeTaskRef = useRef<PdfjsLoadingTaskLike | null>(null)
  const activeDocRef = useRef<PdfjsDocumentLike | null>(null)

  const destroyActive = async () => {
    const doc = activeDocRef.current
    const task = activeTaskRef.current
    activeDocRef.current = null
    activeTaskRef.current = null
    activeSourceIdRef.current = null
    await doc?.cleanup?.().catch(() => {})
    await (doc?.destroy?.() ?? task?.destroy?.())?.catch(() => {})
  }

  const loadPdfjs = (): Promise<PdfjsLibLike> => {
    if (!pdfjsRef.current) {
      pdfjsRef.current = Promise.all([
        import('pdfjs-dist'),
        import('pdfjs-dist/build/pdf.worker.min.mjs?url'),
      ]).then(([pdfjs, workerMod]) => {
        pdfjs.GlobalWorkerOptions.workerSrc = workerMod.default
        return pdfjs as unknown as PdfjsLibLike
      })
    }
    return pdfjsRef.current
  }

  useEffect(
    () => {
      const queue = queueRef.current
      const sources = sourcesRef.current
      const activeSourceIds = activeSourceIdsRef.current
      const loadedSourceIds = loadedSourceIdsRef.current
      const activePageIds = activePageIdsRef.current
      unmountedRef.current = false
      return () => {
        unmountedRef.current = true
        queue.length = 0
        sources.clear()
        activeSourceIds.clear()
        loadedSourceIds.clear()
        activePageIds.clear()
        void destroyActive()
      }
    },
    [],
  )

  const appendError = (msg: string) => {
    if (unmountedRef.current) return
    setErrors((prev) => [...prev, msg])
  }

  const pruneUnusedSources = (remaining: PageItem[]) => {
    const usedIds = new Set(remaining.map((p) => p.sourceId))
    // Only prune sources that have already produced pages in the grid so queued/opening PDFs survive deletions.
    for (const id of [...loadedSourceIdsRef.current]) {
      if (usedIds.has(id)) continue
      loadedSourceIdsRef.current.delete(id)
      activeSourceIdsRef.current.delete(id)
      sourcesRef.current.delete(id)
      if (activeSourceIdRef.current === id) {
        void destroyActive()
      }
    }
  }

  const processOneSource = async (job: SourceRecord) => {
    if (unmountedRef.current || !activeSourceIdsRef.current.has(job.id)) return

    let task: PdfjsLoadingTaskLike | null = null
    let doc: PdfjsDocumentLike | null = null
    try {
      setProgress(`Đang mở ${job.name}…`)
      const pdfjs = await loadPdfjs()
      if (unmountedRef.current || !activeSourceIdsRef.current.has(job.id)) return

      // Pass a fresh copy because pdfjs may detach the backing ArrayBuffer when transferring to the worker.
      const copy = new Uint8Array(job.data)
      task = pdfjs.getDocument({ data: copy, verbosity: 0 })
      activeSourceIdRef.current = job.id
      activeTaskRef.current = task
      doc = await task.promise
      activeDocRef.current = doc

      if (unmountedRef.current || !activeSourceIdsRef.current.has(job.id)) return

      if (doc.numPages <= 0) {
        activeSourceIdsRef.current.delete(job.id)
        sourcesRef.current.delete(job.id)
        appendError(`${job.name}: File PDF không có trang nào`)
        return
      }

      const newItems: PageItem[] = []
      for (let i = 0; i < doc.numPages; i++) {
        const id = nextPageIdRef.current++
        activePageIdsRef.current.add(id)
        newItems.push({
          id,
          sourceId: job.id,
          sourceName: job.name,
          pageIndex: i,
          rotate: 0,
          selected: false,
          thumbUrl: null,
        })
      }
      loadedSourceIdsRef.current.add(job.id)
      setPages((prev) => [...prev, ...newItems])

      for (let i = 0; i < doc.numPages; i++) {
        if (unmountedRef.current || !activeSourceIdsRef.current.has(job.id)) break
        const pageItem = newItems[i]
        if (!activePageIdsRef.current.has(pageItem.id)) continue

        setProgress(`Đang dựng ảnh xem trước ${job.name}: trang ${i + 1}/${doc.numPages}…`)
        let pdfPage: PdfjsPageLike | null = null
        const canvas = document.createElement('canvas')
        try {
          pdfPage = await doc.getPage(i + 1)
          if (
            unmountedRef.current ||
            !activeSourceIdsRef.current.has(job.id) ||
            !activePageIdsRef.current.has(pageItem.id)
          ) {
            continue
          }

          const baseVp = pdfPage.getViewport({ scale: 1 })
          const scale = THUMB_LONG_EDGE / Math.max(baseVp.width, baseVp.height, 1)
          const viewport = pdfPage.getViewport({ scale })
          canvas.width = Math.max(1, Math.round(viewport.width))
          canvas.height = Math.max(1, Math.round(viewport.height))
          const ctx = canvas.getContext('2d')
          if (ctx) {
            ctx.fillStyle = '#ffffff'
            ctx.fillRect(0, 0, canvas.width, canvas.height)
            await pdfPage.render({ canvasContext: ctx, viewport, canvas }).promise
            const thumbUrl = canvas.toDataURL('image/jpeg', 0.82)
            if (
              !unmountedRef.current &&
              activeSourceIdsRef.current.has(job.id) &&
              activePageIdsRef.current.has(pageItem.id)
            ) {
              setPages((prev) =>
                prev.map((it) => (it.id === pageItem.id ? { ...it, thumbUrl } : it)),
              )
            }
          }
        } catch {
          // Leave thumbnail empty if one page fails to render so the remaining pages still load.
        } finally {
          pdfPage?.cleanup?.()
          canvas.width = 0
          canvas.height = 0
        }

        // Yield to keep the UI responsive between sequential thumbnail renders.
        await new Promise((resolve) => setTimeout(resolve, 0))
      }
    } catch (err) {
      if (unmountedRef.current || !activeSourceIdsRef.current.has(job.id)) return
      activeSourceIdsRef.current.delete(job.id)
      sourcesRef.current.delete(job.id)
      if (isPasswordError(err)) {
        appendError(`${job.name}: ${PASSWORD_ERROR}`)
      } else {
        appendError(`${job.name}: Không thể đọc file PDF (file có thể bị hỏng)`)
      }
    } finally {
      if (activeTaskRef.current === task || activeDocRef.current === doc) {
        activeTaskRef.current = null
        activeDocRef.current = null
        activeSourceIdRef.current = null
      }
      await doc?.cleanup?.().catch(() => {})
      await (doc?.destroy?.() ?? task?.destroy?.())?.catch(() => {})
    }
  }

  const drainQueue = async () => {
    if (drainingRef.current) return
    drainingRef.current = true
    try {
      while (queueRef.current.length > 0 && !unmountedRef.current) {
        const job = queueRef.current.shift()!
        await processOneSource(job)
      }
    } finally {
      drainingRef.current = false
      if (!unmountedRef.current) setProgress('')
    }
  }

  const addFiles = async (dropped: File[]) => {
    setRangeError('')
    for (const file of dropped) {
      const ext = file.name.toLowerCase().split('.').pop() ?? ''
      if (ext !== 'pdf') {
        appendError(`${file.name}: chỉ hỗ trợ file .pdf`)
        continue
      }
      let data: Uint8Array
      try {
        data = new Uint8Array(await file.arrayBuffer())
      } catch {
        appendError(`${file.name}: Không thể đọc file`)
        continue
      }
      if (unmountedRef.current) return
      const id = nextSourceIdRef.current++
      const rec: SourceRecord = { id, name: file.name, data }
      sourcesRef.current.set(id, rec)
      activeSourceIdsRef.current.add(id)
      queueRef.current.push(rec)
    }
    if (queueRef.current.length > 0) void drainQueue()
  }

  const movePage = (index: number, delta: -1 | 1) => {
    setPages((prev) => {
      const nextIndex = index + delta
      if (nextIndex < 0 || nextIndex >= prev.length) return prev
      const next = [...prev]
      const [item] = next.splice(index, 1)
      next.splice(nextIndex, 0, item)
      return next
    })
  }

  const rotatePage = (id: number) => {
    setPages((prev) =>
      prev.map((p) => (p.id === id ? { ...p, rotate: nextRotation(p.rotate) } : p)),
    )
  }

  const toggleSelect = (id: number, checked: boolean) => {
    setPages((prev) => prev.map((p) => (p.id === id ? { ...p, selected: checked } : p)))
  }

  const removePage = (id: number) => {
    activePageIdsRef.current.delete(id)
    const remaining = pages.filter((p) => p.id !== id)
    pruneUnusedSources(remaining)
    setPages(remaining)
    setRangeError('')
  }

  const removeSelected = () => {
    const removed = pages.filter((p) => p.selected)
    if (!removed.length) return
    for (const p of removed) activePageIdsRef.current.delete(p.id)
    const remaining = pages.filter((p) => !p.selected)
    pruneUnusedSources(remaining)
    setPages(remaining)
    setRangeError('')
  }

  const clearAll = () => {
    queueRef.current.length = 0
    activePageIdsRef.current.clear()
    activeSourceIdsRef.current.clear()
    loadedSourceIdsRef.current.clear()
    sourcesRef.current.clear()
    void destroyActive()
    setPages([])
    setErrors([])
    setRangeText('')
    setRangeError('')
    setProgress('')
  }

  const applyRange = (e: FormEvent) => {
    e.preventDefault()
    setRangeError('')
    try {
      const picked = new Set(parsePageRanges(rangeText, pages.length))
      setPages((prev) => prev.map((p, i) => ({ ...p, selected: picked.has(i) })))
    } catch (err) {
      setRangeError((err as Error).message)
    }
  }

  const exportPages = async (target: PageItem[], mode: 'all' | 'selected') => {
    if (!target.length || exporting) return
    setExporting(true)
    setErrors((prev) => prev.filter((msg) => !msg.startsWith('Xuất PDF:')))
    try {
      const sourceIndexMap = new Map<number, number>()
      const sourceBuffers: Uint8Array[] = []
      const refs: PageRef[] = []

      for (const p of target) {
        let srcIdx = sourceIndexMap.get(p.sourceId)
        if (srcIdx === undefined) {
          const rec = sourcesRef.current.get(p.sourceId)
          if (!rec) throw new Error(`Không tìm thấy dữ liệu gốc của "${p.sourceName}"`)
          srcIdx = sourceBuffers.length
          sourceIndexMap.set(p.sourceId, srcIdx)
          sourceBuffers.push(rec.data)
        }
        refs.push({ source: srcIdx, page: p.pageIndex, rotate: p.rotate })
      }

      const bytes = await assemblePdf(sourceBuffers, refs)
      const outName = buildOutputName(uniqueNames(target), target.length, mode)
      download(new Blob([bytes], { type: 'application/pdf' }), outName)
    } catch (err) {
      appendError(`Xuất PDF: ${(err as Error).message}`)
    } finally {
      setExporting(false)
    }
  }

  const selectedPages = pages.filter((p) => p.selected)
  const selectedCount = selectedPages.length
  const hasPages = pages.length > 0
  const word = mode === 'word'
  const search = mode === 'search'

  const header = (
    <>
      <h2 className={(mode === 'pages' && hasPages) || search ? 'sr-only' : 'tab-title'}>
        {word ? 'Chuyển Word, Excel sang PDF' : search ? 'Làm PDF scan tìm được chữ' : 'Tách, gộp, xoay trang PDF'}
      </h2>
      <div className="segmented segmented-3" role="group" aria-label="Chế độ PDF"
        style={{ '--seg-index': mode === 'pages' ? 0 : word ? 1 : 2 } as CSSProperties}>
        <span className="segmented-thumb" aria-hidden="true" />
        <button type="button" className={mode === 'pages' ? 'active' : undefined} aria-pressed={mode === 'pages'} onClick={() => setMode('pages')}>
          Tách, gộp trang
        </button>
        <button type="button" className={word ? 'active' : undefined} aria-pressed={word} onClick={() => setMode('word')}>
          Word, Excel sang PDF
        </button>
        <button type="button" className={search ? 'active' : undefined} aria-pressed={search} onClick={() => setMode('search')}>
          Tìm được chữ
        </button>
      </div>
    </>
  )

  if (word) return <>{header}<WordTab /></>
  if (search) return <>{header}<SearchablePdfTab /></>

  return (
    <>
      {header}
      <div className="content-narrow">
        <DropZone
          accept=".pdf"
          multiple
          compact={hasPages}
          primary={!hasPages}
          disabled={exporting}
          onFiles={addFiles}
          label={hasPages ? 'Thêm file PDF' : 'Kéo file PDF vào đây'}
          hint="Một hoặc nhiều file PDF"
          cta="Chọn file"
        />
        {!hasPages && <p className="foot-note">File được xử lý ngay trên máy bạn.</p>}
        {errors.length > 0 && (
          <div>
            {errors.map((msg, i) => (
              <p key={i} className="error">
                {msg}
              </p>
            ))}
          </div>
        )}
        {progress && (
          <div className="progress">
            <p className="progress-row">
              <Spinner />
              <span>{progress}</span>
            </p>
          </div>
        )}
      </div>

      {hasPages && (
        <section className="card">
          <div className="content-narrow">
            <header className="card-head">
              <h3>Danh sách trang ({pages.length})</h3>
              <button type="button" className="link danger" disabled={exporting} onClick={clearAll}>
                Xóa tất cả
              </button>
            </header>
            <form className="pdf-range" onSubmit={applyRange}>
              <input
                type="text"
                value={rangeText}
                disabled={exporting}
                onChange={(e) => {
                  setRangeText(e.target.value)
                  if (rangeError) setRangeError('')
                }}
                placeholder="Chọn nhanh khoảng trang (vd: 1-3, 5, 8-)"
                aria-label="Khoảng trang cần chọn"
              />
              <button type="submit" disabled={exporting}>
                Chọn
              </button>
              <span className="muted">
                Đã chọn {selectedCount}/{pages.length} trang
              </span>
            </form>
            {rangeError && <p className="error">{rangeError}</p>}
            <div className="actions">
              <button
                type="button"
                className="primary"
                disabled={exporting || !pages.length}
                onClick={() => exportPages(pages, 'all')}
              >
                {exporting ? 'Đang tạo PDF…' : 'Tải PDF'}
              </button>
              <button
                type="button"
                disabled={exporting || selectedCount === 0}
                onClick={() => exportPages(selectedPages, 'selected')}
              >
                Tách trang đã chọn
              </button>
              <button
                type="button"
                className="link danger"
                disabled={exporting || selectedCount === 0}
                onClick={removeSelected}
              >
                Xóa trang đã chọn
              </button>
            </div>
          </div>

          <div className="pdf-grid">
            {pages.map((p, i) => (
              <div key={p.id} className={'pdf-page' + (p.selected ? ' selected' : '')}>
                <div className="pdf-page-head">
                  <label className="check">
                    <input
                      type="checkbox"
                      checked={p.selected}
                      disabled={exporting}
                      aria-label={`Chọn trang ${i + 1} (${p.sourceName})`}
                      onChange={(e) => toggleSelect(p.id, e.target.checked)}
                    />
                    <span>Trang {i + 1}</span>
                  </label>
                  {p.rotate !== 0 && <small className="muted">{p.rotate}°</small>}
                </div>
                <div className="pdf-thumb-box">
                  {p.thumbUrl ? (
                    <img
                      className="pdf-thumb"
                      src={p.thumbUrl}
                      alt={`Trang ${i + 1}`}
                      style={{ transform: `rotate(${p.rotate}deg)` }}
                    />
                  ) : (
                    <span className="muted">Đang dựng…</span>
                  )}
                </div>
                <div className="pdf-page-name" title={p.sourceName}>
                  {p.sourceName}
                </div>
                <div className="pdf-page-controls">
                  <button
                    type="button"
                    className="icon-btn"
                    disabled={exporting || i === 0}
                    aria-label={`Đưa trang ${i + 1} sang trái`}
                    onClick={() => movePage(i, -1)}
                  >
                    <MoveLeftIcon />
                  </button>
                  <button
                    type="button"
                    className="icon-btn"
                    disabled={exporting || i === pages.length - 1}
                    aria-label={`Đưa trang ${i + 1} sang phải`}
                    onClick={() => movePage(i, 1)}
                  >
                    <MoveRightIcon />
                  </button>
                  <button
                    type="button"
                    className="icon-btn"
                    disabled={exporting}
                    aria-label={`Xoay trang ${i + 1} 90 độ`}
                    title="Xoay 90°"
                    onClick={() => rotatePage(p.id)}
                  >
                    <RotateIcon />
                  </button>
                  <button
                    type="button"
                    className="icon-btn"
                    disabled={exporting}
                    aria-label={`Xóa trang ${i + 1}`}
                    onClick={() => removePage(p.id)}
                  >
                    <TrashIcon />
                  </button>
                </div>
              </div>
            ))}
          </div>
        </section>
      )}
    </>
  )
}
