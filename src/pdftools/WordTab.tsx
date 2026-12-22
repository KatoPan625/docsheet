import { useEffect, useRef, useState } from 'react'
import { DropZone, Spinner } from '../ui'
import { printWord, renderWord } from './wordPrint'

export function WordTab() {
  const [{ files, version }, setSelection] = useState({ files: [] as File[], version: 0 })

  return (
    <div className="content-narrow">
      <DropZone
        accept=".docx"
        compact={files.length === 1}
        primary={files.length !== 1}
        label={files.length === 1 ? files[0].name : 'Kéo file Word vào đây'}
        hint="Một file .docx"
        cta={files.length === 1 ? 'Đổi file' : 'Chọn file'}
        onFiles={(next) => {
          if (!next.length) return
          setSelection({ files: next, version: version + 1 })
        }}
      />
      {files.length > 1 && <p className="error" role="alert">Chỉ chọn một file .docx mỗi lần.</p>}
      {files.length === 1 && <WordPreview key={version} file={files[0]} />}
      <p className="foot-note">Chỗ ngắt trang có thể khác Word. Văn bản để nộp hoặc ký nên xuất từ Word.</p>
    </div>
  )
}

function WordPreview({ file }: { file: File }) {
  const frame = useRef<HTMLIFrameElement>(null)
  const [ready, setReady] = useState(false)
  const [note, setNote] = useState('')
  const [error, setError] = useState('')

  useEffect(() => {
    const iframe = frame.current!
    const controller = new AbortController()
    const { signal } = controller
    let observer: ResizeObserver | undefined
    renderWord(file, iframe, signal).then(({ width, note }) => {
      if (signal.aborted) return
      observer = new ResizeObserver(([entry]) => {
        const box = entry.contentRect
        if (!box.width) return
        const scale = Math.min(1, box.width / width)
        iframe.style.width = `${box.width / scale}px`
        iframe.style.height = `${box.height / scale}px`
        iframe.style.transform = `scale(${scale})`
      })
      observer.observe(iframe.parentElement!)
      setNote(note)
      setReady(true)
    }).catch((err: Error) => {
      if (!signal.aborted) setError(err.message)
    })
    return () => {
      controller.abort()
      observer?.disconnect()
    }
  }, [file])

  if (error) return <p className="error" role="alert">{error}</p>
  return (
    <>
      {!ready && <p className="progress-row" role="status"><Spinner /> Đang đọc file Word…</p>}
      <div className={ready ? 'word-preview' : 'sr-only'} aria-hidden={!ready}>
        <iframe ref={frame} title="Xem trước tài liệu Word" sandbox="allow-same-origin allow-modals" />
      </div>
      {note && <p className="muted">{note}</p>}
      {ready && (
        <div className="actions">
          <button type="button" className="primary" onClick={() => printWord(frame.current!, file.name)}>
            Lưu thành PDF
          </button>
          <span className="muted">Trong hộp thoại in, chọn Lưu dưới dạng PDF. Nếu thấy ngày giờ hoặc địa chỉ trang, bỏ chọn Đầu trang và chân trang.</span>
        </div>
      )}
    </>
  )
}
