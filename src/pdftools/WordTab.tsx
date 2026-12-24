import { useEffect, useRef, useState } from 'react'
import { baseName, download } from '../download'
import { DropZone, Spinner } from '../ui'
import { printWord, renderWord } from './wordPrint'

export function WordTab({ initialFiles = [], onReplace }: { initialFiles?: File[]; onReplace?: () => void }) {
  const [{ files, version }, setSelection] = useState({ files: initialFiles, version: 0 })

  return (
    <div className="content-narrow">
      <h2 className={files.length ? 'sr-only' : 'tab-title'}>Chuyển Word, Excel sang PDF</h2>
      <DropZone
        accept=".docx,.xlsx"
        compact={files.length === 1}
        primary={files.length !== 1}
        label={files.length === 1 ? files[0].name : 'Kéo file Word hoặc Excel vào đây'}
        hint="Một file .docx hoặc .xlsx"
        cta={files.length === 1 ? 'Đổi file' : 'Chọn file'}
        onFiles={(next) => {
          if (!next.length) return
          onReplace?.()
          setSelection({ files: next, version: version + 1 })
        }}
      />
      {files.length > 1 && <p className="error" role="alert">Chỉ chọn một file .docx hoặc .xlsx mỗi lần.</p>}
      {files.length === 1 && <WordPreview key={version} file={files[0]} />}
      <p className="foot-note">Chỗ ngắt trang có thể khác Word hoặc Excel. Văn bản để nộp hoặc ký nên xuất từ ứng dụng gốc.</p>
    </div>
  )
}

function WordPreview({ file }: { file: File }) {
  const frame = useRef<HTMLIFrameElement>(null)
  const [ready, setReady] = useState(false)
  const [note, setNote] = useState('')
  const [word, setWord] = useState<Blob>()
  const name = baseName(file.name) + '.docx'
  const [error, setError] = useState('')

  useEffect(() => {
    const iframe = frame.current!
    const controller = new AbortController()
    const { signal } = controller
    let observer: ResizeObserver | undefined
    async function preview() {
      let source = file
      let converted
      if (/\.xls$/i.test(file.name)) throw new Error('File .xls chưa được hỗ trợ. Hãy lưu thành .xlsx trong Excel rồi thử lại.')
      if (/\.xlsx$/i.test(file.name)) {
        const { xlsxToDocx } = await import('../excel/xlsxToDocx')
        signal.throwIfAborted()
        const data = await file.arrayBuffer()
        signal.throwIfAborted()
        converted = await xlsxToDocx(data)
        signal.throwIfAborted()
        source = new File([converted.blob], name, { type: converted.blob.type })
      } else if (!/\.docx?$/i.test(file.name)) throw new Error('Hãy chọn một file .docx hoặc .xlsx.')
      const { width, note } = await renderWord(source, iframe, signal)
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
      setWord(converted?.blob)
      setNote([...(converted?.notes ?? []), note].filter(Boolean).join(' '))
      setReady(true)
    }
    preview().catch((err: Error) => {
      if (!signal.aborted) setError(err.message)
    })
    return () => {
      controller.abort()
      observer?.disconnect()
    }
  }, [file, name])

  if (error) return <p className="error" role="alert">{error}</p>
  return (
    <>
      {!ready && <p className="progress-row" role="status"><Spinner /> Đang đọc {file.name}…</p>}
      <div className={ready ? 'word-preview' : 'sr-only'} aria-hidden={!ready}>
        <iframe ref={frame} title="Xem trước tài liệu Word hoặc Excel" sandbox="allow-same-origin allow-modals" />
      </div>
      {note && <p className="muted">{note}</p>}
      {ready && (
        <div className="actions">
          <button type="button" className="primary" onClick={() => printWord(frame.current!, word ? name : file.name)}>
            Lưu thành PDF
          </button>
          {word && <button type="button" onClick={() => download(word, name)}>Tải Word</button>}
          <span className="muted">Trong hộp thoại in, chọn Lưu dưới dạng PDF. Nếu thấy ngày giờ hoặc địa chỉ trang, bỏ chọn Đầu trang và chân trang.</span>
        </div>
      )}
    </>
  )
}
