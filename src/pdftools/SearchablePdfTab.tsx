import { useEffect, useRef, useState } from 'react'
import { baseName, download } from '../download'
import { DropZone, Spinner } from '../ui'
import { makeSearchable } from './searchablePdf'
import './search.css'

interface SearchResult {
  bytes: Uint8Array<ArrayBuffer>
  pagesAdded: number
  avgConfidence: number
}

export function SearchablePdfTab({ initialFiles, onReplace }: { initialFiles?: File[]; onReplace?: () => void }) {
  const [file, setFile] = useState<File | null>(initialFiles?.[0] ?? null)
  const [running, setRunning] = useState(false)
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null)
  const [result, setResult] = useState<SearchResult | null>(null)
  const [error, setError] = useState('')
  const controllerRef = useRef<AbortController | null>(null)

  useEffect(() => () => controllerRef.current?.abort(), [])

  const chooseFiles = (files: File[]) => {
    const picked = files[0]
    if (!picked) return
    onReplace?.()
    setResult(null)
    setError('')
    if (!picked.name.toLowerCase().endsWith('.pdf')) {
      setFile(null)
      setError(`${picked.name}: chỉ hỗ trợ file .pdf`)
      return
    }
    setFile(picked)
    setProgress(null)
  }

  const cancel = () => controllerRef.current?.abort()

  const run = async () => {
    if (!file || running) return
    const controller = new AbortController()
    controllerRef.current = controller
    setRunning(true)
    setError('')
    setResult(null)
    setProgress({ done: 0, total: 1 })
    try {
      const processed = await makeSearchable(file, {
        signal: controller.signal,
        onProgress: (done, total) => setProgress({ done, total }),
      })
      setResult({
        bytes: processed.bytes,
        pagesAdded: processed.pagesAdded,
        avgConfidence: processed.avgConfidence,
      })
    } catch (err) {
      if ((err as { name?: string } | null)?.name !== 'AbortError') {
        setError((err as Error).message)
      }
    } finally {
      if (controllerRef.current === controller) controllerRef.current = null
      setRunning(false)
      setProgress(null)
    }
  }

  const save = () => {
    if (!file || !result) return
    const name = baseName(file.name) || 'tai-lieu'
    download(new Blob([result.bytes], { type: 'application/pdf' }), `${name} (tìm được chữ).pdf`)
  }

  return (
    <div className="content-narrow searchable-pdf">
      <h2 className={file ? 'sr-only' : 'tab-title'}>Làm PDF scan tìm được chữ</h2>
      <DropZone
        accept=".pdf"
        multiple={false}
        compact={Boolean(file)}
        primary={!file}
        disabled={running}
        onFiles={chooseFiles}
        label={file ? file.name : 'Kéo file PDF vào đây'}
        hint="Một file PDF"
        cta="Chọn file"
      />
      {error && <p className="error">{error}</p>}
      {running && progress && (
        <div className="progress">
          <p className="progress-row">
            <Spinner />
            <span>Trang {Math.min(progress.done + 1, progress.total)}/{progress.total}</span>
          </p>
        </div>
      )}
      <div className="actions searchable-actions">
        {running ? (
          <button type="button" onClick={cancel}>Hủy</button>
        ) : result ? (
          <button type="button" className="primary" onClick={save}>Tải PDF</button>
        ) : (
          <button type="button" className="primary" disabled={!file} onClick={() => void run()}>
            Tạo PDF tìm được chữ
          </button>
        )}
      </div>
      {result && (
        <>
          <p className="searchable-result">
            Đã thêm chữ cho {result.pagesAdded} trang, độ tin cậy trung bình ~{Math.round(result.avgConfidence)}%. Hình trang giữ nguyên.
          </p>
          <p className="ocr-note">
            Dùng Ctrl+F để tìm và chép chữ. Chữ đọc từ ảnh có thể sai. Chữ ký số trong file gốc sẽ không còn hợp lệ.
          </p>
        </>
      )}
    </div>
  )
}
