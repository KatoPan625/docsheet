import { useEffect, useEffectEvent, useRef, useState } from 'react'
import { baseName, download } from '../download'
import { sectionsToSheets } from '../excel/xlsx'
import { acceptOf, type ReadProgress } from '../extract'
import { ReportPanel, type Converted } from '../report/ReportPanel'
import { DropZone, Spinner } from '../ui'
import { useInitialFiles } from '../useInitialFiles'
import { CornerEditor } from './CornerEditor'
import { decodePage, detectCorners } from './decodePage'
import type { Quad } from './photo'
import { decodeImage, IMAGE_EXTS } from './decodeImage'
import { moveItem, outputFileName, splitSupportedImages, unsupportedFilesMessage } from './imageList'
import { imagesToMarkdown } from './imagesToMarkdown'
import { imagesToPdf } from './imagesToPdf'
import { imagesToSections } from './imagesToSections'

interface ImageEntry {
  id: number
  file: File
  url: string
  thumbUrl?: string
  corners: Quad | null | undefined
  broken?: boolean
}

const THUMB_MAX_EDGE = 160

function revokeEntryUrls(entry: ImageEntry) {
  URL.revokeObjectURL(entry.url)
  if (entry.thumbUrl) URL.revokeObjectURL(entry.thumbUrl)
}

function sameCorners(a: Quad | null | undefined, b: Quad | null | undefined): boolean {
  if (a === b) return true
  if (!a || !b) return false
  if (!a.every((pt, i) => Math.abs(pt.x - b[i].x) < 1e-6 && Math.abs(pt.y - b[i].y) < 1e-6)) return false
  const ca = a.curves
  const cb = b.curves
  for (let i = 0; i < 4; i++) {
    if (Math.abs((ca?.[i] ?? 0) - (cb?.[i] ?? 0)) >= 1e-6) return false
  }
  return true
}

async function makeThumbUrl(file: File, quad: Quad): Promise<string | null> {
  const canvas = document.createElement('canvas')
  let bitmap: ImageBitmap | undefined
  try {
    bitmap = await decodePage(file, quad)
    const scale = Math.min(1, THUMB_MAX_EDGE / Math.max(bitmap.width, bitmap.height, 1))
    const width = Math.max(1, Math.round(bitmap.width * scale))
    const height = Math.max(1, Math.round(bitmap.height * scale))
    canvas.width = width
    canvas.height = height
    const ctx = canvas.getContext('2d')
    if (!ctx || typeof canvas.toBlob !== 'function') return null
    ctx.drawImage(bitmap, 0, 0, width, height)
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.82))
    return blob ? URL.createObjectURL(blob) : null
  } catch {
    return null
  } finally {
    bitmap?.close()
    canvas.width = canvas.height = 0
  }
}

interface MarkdownResult {
  images: number
  text: string
  avgConfidence: number
}

function ArrowUpIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M8 13V3.5M4 7.5L8 3.5l4 4" />
    </svg>
  )
}

function ArrowDownIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M8 3v9.5M4 8.5l4 4 4-4" />
    </svg>
  )
}

export function ImageTab({
  initialFiles,
  onClear,
  onUnsaved,
}: {
  initialFiles?: File[]
  onClear?: () => void
  onUnsaved?: (unsaved: boolean) => void
}) {
  const [items, setItems] = useState<ImageEntry[]>([])
  const [busy, setBusy] = useState<null | 'pdf' | 'md' | 'xlsx'>(null)
  const [progress, setProgress] = useState('')
  const [error, setError] = useState('')
  const [mdResult, setMdResult] = useState<MarkdownResult | null>(null)
  const [tableFile, setTableFile] = useState<Converted | null>(null)
  const [tableDirty, setTableDirty] = useState(false)
  const [arranged, setArranged] = useState(false) // order or corners changed by hand and not used yet
  const [copied, setCopied] = useState(false)
  const [editingId, setEditingId] = useState<number | null>(null)
  const [editorSeq, setEditorSeq] = useState(0)

  const itemsRef = useRef<ImageEntry[]>(items)
  const mountedRef = useRef(true)
  const nextIdRef = useRef(1)
  const copyTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const detectQueueRef = useRef<{ id: number; file: File }[]>([])
  const detectRunningRef = useRef(false)
  const thumbGenRef = useRef<Map<number, number>>(new Map())
  const editorReturnFocusRef = useRef<HTMLElement | null>(null)

  const isBusy = busy !== null
  const unsaved = arranged || (Boolean(tableFile) && tableDirty)
  const reportUnsaved = useEffectEvent((yes: boolean) => onUnsaved?.(yes))
  useEffect(() => reportUnsaved(unsaved), [unsaved])
  const hasItems = items.length > 0
  const hasPrimaryElsewhere = Boolean(tableFile || mdResult)
  const editingItem = editingId !== null ? items.find((x) => x.id === editingId) ?? null : null

  const updateItems = (next: ImageEntry[]) => {
    itemsRef.current = next
    setItems(next)
  }

  const clearResult = () => {
    setMdResult(null)
    setTableFile(null)
    setTableDirty(false)
    setCopied(false)
    if (copyTimerRef.current) {
      clearTimeout(copyTimerRef.current)
      copyTimerRef.current = null
    }
  }

  const confirmDiscardReport = () => {
    if (!tableFile || !tableDirty) return true
    return window.confirm('Bạn có thay đổi chưa xuất báo cáo. Vẫn muốn xóa kết quả cũ?')
  }

  const restoreEditorFocus = () => {
    const el = editorReturnFocusRef.current
    editorReturnFocusRef.current = null
    if (el && el.isConnected) requestAnimationFrame(() => el.focus())
  }

  const closeEditor = () => {
    setEditingId(null)
    restoreEditorFocus()
  }

  const invalidateThumb = (id: number) => {
    thumbGenRef.current.set(id, (thumbGenRef.current.get(id) ?? 0) + 1)
  }

  const refreshThumb = async (id: number, file: File, quad: Quad) => {
    const gen = (thumbGenRef.current.get(id) ?? 0) + 1
    thumbGenRef.current.set(id, gen)
    const nextUrl = await makeThumbUrl(file, quad)
    const current = itemsRef.current.find((it) => it.id === id)
    if (!mountedRef.current || thumbGenRef.current.get(id) !== gen || !current || !current.corners) {
      if (nextUrl) URL.revokeObjectURL(nextUrl)
      return
    }
    if (!nextUrl) return
    if (current.thumbUrl) URL.revokeObjectURL(current.thumbUrl)
    updateItems(itemsRef.current.map((it) => (it.id === id ? { ...it, thumbUrl: nextUrl } : it)))
  }

  const drainDetectQueue = async () => {
    if (detectRunningRef.current) return
    detectRunningRef.current = true
    try {
      while (detectQueueRef.current.length > 0 && mountedRef.current) {
        const task = detectQueueRef.current.shift()!
        const before = itemsRef.current.find((it) => it.id === task.id)
        if (!before || before.corners !== undefined) continue
        let found: Quad | null = null
        let broken = false
        try {
          found = await detectCorners(task.file)
        } catch {
          broken = await decodeImage(task.file).then((b) => (b.close(), false), () => true)
        }
        if (!mountedRef.current) return
        const after = itemsRef.current.find((it) => it.id === task.id)
        if (!after || after.corners !== undefined) continue
        updateItems(itemsRef.current.map((it) => (it.id === task.id ? { ...it, corners: found, broken } : it)))
        if (found) await refreshThumb(task.id, task.file, found)
      }
    } finally {
      detectRunningRef.current = false
    }
  }

  useEffect(() => {
    mountedRef.current = true
    const thumbGens = thumbGenRef.current
    return () => {
      mountedRef.current = false
      detectQueueRef.current = []
      thumbGens.clear()
      for (const it of itemsRef.current) revokeEntryUrls(it)
      if (copyTimerRef.current) clearTimeout(copyTimerRef.current)
    }
  }, [])

  const addFiles = (dropped: File[]) => {
    const { accepted, rejected } = splitSupportedImages(dropped)
    setError(unsupportedFilesMessage(rejected))
    if (!accepted.length) return
    if (!confirmDiscardReport()) return
    const entries: ImageEntry[] = accepted.map((file) => ({
      id: nextIdRef.current++,
      file,
      url: URL.createObjectURL(file),
      corners: undefined,
    }))
    updateItems([...itemsRef.current, ...entries])
    clearResult()
    for (const entry of entries) detectQueueRef.current.push({ id: entry.id, file: entry.file })
    void drainDetectQueue()
  }

  useInitialFiles(initialFiles, addFiles)

  const move = (index: number, delta: -1 | 1) => {
    const next = moveItem(items, index, delta)
    if (next === items) return
    if (!confirmDiscardReport()) return
    setArranged(true)
    updateItems(next)
    clearResult()
  }

  const removeAt = (index: number) => {
    const target = items[index]
    if (!target) return
    if (!confirmDiscardReport()) return
    invalidateThumb(target.id)
    revokeEntryUrls(target)
    updateItems(items.filter((_, i) => i !== index))
    if (editingId === target.id) setEditingId(null)
    clearResult()
  }

  const clearAll = () => {
    if (!confirmDiscardReport()) return
    for (const it of items) {
      invalidateThumb(it.id)
      revokeEntryUrls(it)
    }
    detectQueueRef.current = []
    updateItems([])
    setEditingId(null)
    setError('')
    setArranged(false)
    clearResult()
    onClear?.()
  }

  const openCornerEditor = (id: number, trigger: HTMLElement) => {
    if (isBusy) return
    editorReturnFocusRef.current = trigger
    setEditingId(id)
    setEditorSeq((n) => n + 1)
  }

  const handleSaveCorners = (nextCorners: Quad | null): boolean => {
    const target = itemsRef.current.find((it) => it.id === editingId)
    if (!target) {
      closeEditor()
      return true
    }
    if (sameCorners(target.corners, nextCorners)) {
      closeEditor()
      return true
    }
    if (!confirmDiscardReport()) return false
    setArranged(true)
    clearResult()
    if (nextCorners === null) {
      invalidateThumb(target.id)
      if (target.thumbUrl) URL.revokeObjectURL(target.thumbUrl)
      updateItems(
        itemsRef.current.map((it) => (it.id === target.id ? { ...it, corners: null, thumbUrl: undefined } : it)),
      )
    } else {
      updateItems(itemsRef.current.map((it) => (it.id === target.id ? { ...it, corners: nextCorners } : it)))
      void refreshThumb(target.id, target.file, nextCorners)
    }
    closeEditor()
    return true
  }

  // one unreadable image must not stop the others
  const readable = items.filter((x) => !x.broken)
  const canRun = () => {
    if (isBusy || !items.length) return false
    if (!readable.length) setError('Không đọc được ảnh nào trong danh sách. Hãy chọn ảnh khác.')
    return readable.length > 0
  }

  const runPdf = async () => {
    if (!canRun()) return
    const files = readable.map((x) => x.file)
    const corners = readable.map((x) => x.corners)
    setBusy('pdf')
    setError('')
    setProgress(`Đang tạo PDF · Ảnh 1/${files.length}…`)
    try {
      const blob = await imagesToPdf(
        files,
        (done, total) => {
          setProgress(`Đang tạo PDF · Ảnh ${Math.min(done + 1, total)}/${total}…`)
        },
        corners,
      )
      download(blob, outputFileName(files.map((f) => f.name), '.pdf'))
      setArranged(false)
    } catch (e) {
      setError((e as Error).message)
    } finally {
      setBusy(null)
      setProgress('')
    }
  }

  const runExcel = async () => {
    if (!canRun()) return
    const broken = items.filter((x) => x.broken).map((x) => x.file.name)
    if (broken.length) {
      // without that page a row that runs on would be joined to the case of another page
      setError(`Không đọc được ảnh: ${broken.join(', ')}. Hãy chụp lại, hoặc bỏ ảnh đó khỏi danh sách rồi lấy bảng lại.`)
      return
    }
    const snapshot = readable.map((x) => ({ file: x.file, corners: x.corners }))
    const usedCorners: (Quad | null)[] = snapshot.map((x) => x.corners ?? null)
    const sources = snapshot.map((entry, i) => ({
      name: entry.file.name,
      decode: () =>
        decodePage(entry.file, entry.corners, {
          ocr: true,
          onCorners: (q) => {
            usedCorners[i] = q
          },
        }),
    }))
    const name = baseName(outputFileName(snapshot.map((f) => f.file.name), '.md'))
    setBusy('xlsx')
    setError('')
    setTableFile(null)
    setTableDirty(false)
    setProgress(`Đang đọc bảng · Ảnh 1/${sources.length}…`)
    try {
      const res = await imagesToSections(sources, (p: ReadProgress) => {
        const idx = p.page ?? 1
        const total = p.totalPages ?? sources.length
        setProgress(
          p.stage === 'loading-ocr'
            ? `Ảnh ${idx}/${total} · ${p.detail}`
            : p.stage === 'parsing'
              ? p.detail
              : `Đang đọc bảng · Ảnh ${idx}/${total}…`,
        )
      })
      setTableFile({
        id: nextIdRef.current++,
        name,
        sections: res.sections,
        info: res.info,
        sheets: sectionsToSheets(res.sections),
        ocr: res.ocr,
        source: { kind: 'images', files: snapshot.map((x) => x.file), corners: usedCorners },
      })
    } catch (e) {
      setError((e as Error).message)
    } finally {
      setBusy(null)
      setProgress('')
    }
  }

  const runMarkdown = async () => {
    if (!canRun()) return
    const sources = readable.map((x) => ({
      name: x.file.name,
      decode: () => decodePage(x.file, x.corners, { ocr: true }),
    }))
    setBusy('md')
    setError('')
    setMdResult(null)
    setCopied(false)
    if (copyTimerRef.current) {
      clearTimeout(copyTimerRef.current)
      copyTimerRef.current = null
    }
    setProgress(`Đang đọc chữ · Ảnh 1/${sources.length}…`)
    try {
      const res = await imagesToMarkdown(sources, (p: ReadProgress) => {
        const idx = p.page ?? 1
        const total = p.totalPages ?? sources.length
        setProgress(
          p.stage === 'loading-ocr'
            ? `Ảnh ${idx}/${total} · ${p.detail}`
            : `Đang đọc chữ · Ảnh ${idx}/${total}…`,
        )
      })
      setMdResult({ text: res.markdown, avgConfidence: res.avgConfidence, images: sources.length })
    } catch (e) {
      setError((e as Error).message)
    } finally {
      setBusy(null)
      setProgress('')
    }
  }

  const downloadMarkdown = () => {
    if (!mdResult || !items.length) return
    download(
      new Blob([mdResult.text], { type: 'text/markdown;charset=utf-8' }),
      outputFileName(readable.map((x) => x.file.name), '.md'),
    )
  }

  const copyMarkdown = async () => {
    if (!mdResult) return
    try {
      if (!navigator.clipboard?.writeText) throw new Error('Clipboard unavailable')
      await navigator.clipboard.writeText(mdResult.text)
      setCopied(true)
      if (copyTimerRef.current) clearTimeout(copyTimerRef.current)
      copyTimerRef.current = setTimeout(() => {
        setCopied(false)
        copyTimerRef.current = null
      }, 2000)
    } catch {
      setError('Không thể sao chép tự động. Hãy chọn văn bản trong ô và bấm Ctrl+C.')
    }
  }

  return (
    <>
      <h2 className={hasItems ? 'sr-only' : 'tab-title'}>Gộp ảnh thành PDF, đọc chữ trong ảnh</h2>
      <div className="content-narrow">
        <DropZone
          accept={acceptOf(IMAGE_EXTS)}
          multiple
          compact={hasItems}
          primary={!hasItems}
          disabled={isBusy}
          onFiles={addFiles}
          label={hasItems ? 'Thêm ảnh' : 'Kéo ảnh vào đây'}
          hint="JPG, PNG, WebP hoặc BMP"
          cta="Chọn ảnh"
        />
        {!hasItems && (
          <p className="foot-note">
            File được xử lý ngay trên máy bạn. Chưa hỗ trợ HEIC; chữ viết tay và ảnh mờ đọc kém.
          </p>
        )}
        {error && <p className="error">{error}</p>}
        {progress && (
          <div className="progress">
            <p className="progress-row">
              <Spinner />
              <span>{progress}</span>
            </p>
          </div>
        )}
      </div>

      {hasItems && (
        <section className="card content-narrow">
          <header className="card-head">
            <h3>Danh sách ảnh ({items.length})</h3>
            <button type="button" className="link danger" disabled={isBusy} onClick={clearAll}>
              Xóa tất cả
            </button>
          </header>
          <ol className="img-list">
            {items.map((it, i) => (
              <li key={it.id} className="img-item">
                <img className="img-thumb" src={it.thumbUrl ?? it.url} alt="" />
                <div className="img-info">
                  <span className="img-name" title={it.file.name}>
                    {i + 1}. {it.file.name}
                  </span>
                  <span className={it.broken ? 'error' : 'img-status'}>
                    {it.broken ? 'Không đọc được ảnh này' : it.corners === undefined ? 'Đang tìm góc…' : it.corners ? 'Đã nắn thẳng' : 'Giữ nguyên ảnh'}
                  </span>
                </div>
                <div className="img-controls">
                  <button
                    type="button"
                    className="link"
                    disabled={isBusy}
                    aria-label={`Chỉnh góc ${it.file.name}`}
                    onClick={(e) => openCornerEditor(it.id, e.currentTarget)}
                  >
                    Chỉnh góc
                  </button>
                  <button
                    type="button"
                    className="icon-btn"
                    disabled={isBusy || i === 0}
                    aria-label={`Đưa ${it.file.name} lên`}
                    onClick={() => move(i, -1)}
                  >
                    <ArrowUpIcon />
                  </button>
                  <button
                    type="button"
                    className="icon-btn"
                    disabled={isBusy || i === items.length - 1}
                    aria-label={`Đưa ${it.file.name} xuống`}
                    onClick={() => move(i, 1)}
                  >
                    <ArrowDownIcon />
                  </button>
                  <button
                    type="button"
                    className="link danger"
                    disabled={isBusy}
                    aria-label={`Xóa ${it.file.name}`}
                    onClick={() => removeAt(i)}
                  >
                    Xóa
                  </button>
                </div>
              </li>
            ))}
          </ol>
          <div className="actions">
            <button
              type="button"
              className={!hasPrimaryElsewhere ? 'primary' : undefined}
              disabled={isBusy}
              onClick={runPdf}
            >
              {busy === 'pdf' ? 'Đang tạo PDF…' : 'Tải PDF'}
            </button>
            <button type="button" disabled={isBusy} onClick={runExcel}>
              {busy === 'xlsx' ? 'Đang đọc bảng…' : 'Lấy bảng ra Excel'}
            </button>
            <button type="button" disabled={isBusy} onClick={runMarkdown}>
              {busy === 'md' ? 'Đang đọc chữ…' : 'Đọc chữ'}
            </button>
          </div>
        </section>
      )}

      {tableFile && (
        <ReportPanel
          files={[tableFile]}
          title={tableFile.name}
          onClear={() => {
            setTableFile(null)
            setTableDirty(false)
          }}
          onFilesChange={(next) => {
            setTableFile(next[0] ? { ...next[0], sheets: sectionsToSheets(next[0].sections) } : null)
          }}
          onUnsavedChange={setTableDirty}
        />
      )}

      {mdResult && (
        <section className="card content-narrow">
          <header className="card-head">
            <h3>Kết quả Markdown</h3>
            <div className="actions" style={{ margin: 0 }}>
              <button type="button" disabled={isBusy} onClick={copyMarkdown}>
                {copied ? 'Đã chép' : 'Chép'}
              </button>
              <button
                type="button"
                className={!tableFile ? 'primary' : undefined}
                disabled={isBusy}
                onClick={downloadMarkdown}
              >
                Tải Markdown
              </button>
            </div>
          </header>
          <p className="ocr-note">
            Đã nhận dạng chữ (OCR cục bộ) {mdResult.images} ảnh, độ tin cậy trung bình ~{mdResult.avgConfidence}%. Nên rà soát lại nội dung, dấu tiếng Việt và bảng biểu (chữ viết tay và ảnh mờ đọc kém).
          </p>
          <textarea
            className="md-out"
            rows={14}
            aria-label="Kết quả Markdown"
            value={mdResult.text}
            onChange={(e) => setMdResult((prev) => (prev ? { ...prev, text: e.target.value } : null))}
          />
        </section>
      )}

      <CornerEditor
        file={editingItem?.file ?? null}
        imageUrl={editingItem?.url ?? null}
        initialCorners={editingItem?.corners}
        sessionKey={editingItem ? `${editorSeq}:${editingItem.id}` : ''}
        onSave={handleSaveCorners}
        onClose={closeEditor}
      />
    </>
  )
}
