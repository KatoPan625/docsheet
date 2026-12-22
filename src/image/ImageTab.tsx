import { useEffect, useRef, useState } from 'react'
import { baseName, download } from '../download'
import { sectionsToSheets } from '../excel/xlsx'
import { acceptOf, type ReadProgress } from '../extract'
import { ReportPanel, type Converted } from '../report/ReportPanel'
import { DropZone, Spinner } from '../ui'
import { decodeImage, IMAGE_EXTS } from './decodeImage'
import { moveItem, outputFileName, splitSupportedImages, unsupportedFilesMessage } from './imageList'
import { imagesToMarkdown } from './imagesToMarkdown'
import { imagesToPdf } from './imagesToPdf'
import { imagesToSections } from './imagesToSections'

interface ImageEntry {
  id: number
  file: File
  url: string
}

interface MarkdownResult {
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

export function ImageTab() {
  const [items, setItems] = useState<ImageEntry[]>([])
  const [busy, setBusy] = useState<null | 'pdf' | 'md' | 'xlsx'>(null)
  const [progress, setProgress] = useState('')
  const [error, setError] = useState('')
  const [mdResult, setMdResult] = useState<MarkdownResult | null>(null)
  const [tableFile, setTableFile] = useState<Converted | null>(null)
  const [copied, setCopied] = useState(false)

  const itemsRef = useRef<ImageEntry[]>(items)
  const nextIdRef = useRef(1)
  const copyTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)

  const isBusy = busy !== null
  const hasItems = items.length > 0
  const hasPrimaryElsewhere = Boolean(tableFile || mdResult)

  const updateItems = (next: ImageEntry[]) => {
    itemsRef.current = next
    setItems(next)
  }

  const clearResult = () => {
    setMdResult(null)
    setTableFile(null)
    setCopied(false)
    if (copyTimerRef.current) {
      clearTimeout(copyTimerRef.current)
      copyTimerRef.current = null
    }
  }

  useEffect(
    () => () => {
      for (const it of itemsRef.current) URL.revokeObjectURL(it.url)
      if (copyTimerRef.current) clearTimeout(copyTimerRef.current)
    },
    [],
  )

  const addFiles = (dropped: File[]) => {
    const { accepted, rejected } = splitSupportedImages(dropped)
    setError(unsupportedFilesMessage(rejected))
    if (!accepted.length) return
    const entries = accepted.map((file) => ({
      id: nextIdRef.current++,
      file,
      url: URL.createObjectURL(file),
    }))
    updateItems([...items, ...entries])
    clearResult()
  }

  const move = (index: number, delta: -1 | 1) => {
    const next = moveItem(items, index, delta)
    if (next === items) return
    updateItems(next)
    clearResult()
  }

  const removeAt = (index: number) => {
    const target = items[index]
    if (!target) return
    URL.revokeObjectURL(target.url)
    updateItems(items.filter((_, i) => i !== index))
    clearResult()
  }

  const clearAll = () => {
    for (const it of items) URL.revokeObjectURL(it.url)
    updateItems([])
    setError('')
    clearResult()
  }

  const runPdf = async () => {
    if (!items.length || isBusy) return
    const files = items.map((x) => x.file)
    setBusy('pdf')
    setError('')
    setProgress(`Đang tạo PDF · Ảnh 1/${files.length}…`)
    try {
      const blob = await imagesToPdf(files, (done, total) => {
        setProgress(`Đang tạo PDF · Ảnh ${Math.min(done + 1, total)}/${total}…`)
      })
      download(blob, outputFileName(files.map((f) => f.name), '.pdf'))
    } catch (e) {
      setError((e as Error).message)
    } finally {
      setBusy(null)
      setProgress('')
    }
  }

  const runExcel = async () => {
    if (!items.length || isBusy) return
    const snapshot = items.map((x) => x.file)
    const sources = snapshot.map((file) => ({
      name: file.name,
      decode: () => decodeImage(file),
    }))
    const name = baseName(outputFileName(snapshot.map((f) => f.name), '.md'))
    setBusy('xlsx')
    setError('')
    setTableFile(null)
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
        source: { kind: 'images', files: snapshot },
      })
    } catch (e) {
      setError((e as Error).message)
    } finally {
      setBusy(null)
      setProgress('')
    }
  }

  const runMarkdown = async () => {
    if (!items.length || isBusy) return
    const sources = items.map((x) => ({
      name: x.file.name,
      decode: () => decodeImage(x.file),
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
      setMdResult({ text: res.markdown, avgConfidence: res.avgConfidence })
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
      outputFileName(items.map((x) => x.file.name), '.md'),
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
                <img className="img-thumb" src={it.url} alt="" />
                <span className="img-name" title={it.file.name}>
                  {i + 1}. {it.file.name}
                </span>
                <div className="img-controls">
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
          onClear={() => setTableFile(null)}
          onFilesChange={(next) =>
            setTableFile(next[0] ? { ...next[0], sheets: sectionsToSheets(next[0].sections) } : null)
          }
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
            Đã nhận dạng chữ (OCR cục bộ) {items.length} ảnh, độ tin cậy trung bình ~{mdResult.avgConfidence}%. Nên rà soát lại nội dung, dấu tiếng Việt và bảng biểu (chữ viết tay và ảnh mờ đọc kém).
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
    </>
  )
}
