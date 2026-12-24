import { useEffect, useRef, useState } from 'react'
import { baseName, download } from '../download'
import { DropZone, Spinner } from '../ui'
import { printWord, renderWord } from './wordPrint'

/** Preview, print and save a Word or Excel file. format: first set a Word file to the standard layout. */
export function WordTab({
  format = false,
  initialFiles = [],
  onReplace,
}: {
  format?: boolean
  initialFiles?: File[]
  onReplace?: () => void
}) {
  const kinds = format ? 'Word' : 'Word hoặc Excel'
  const [{ files, version }, setSelection] = useState({ files: initialFiles, version: 0 })
  const loaded = files.length === 1 || (format && files.length > 1)

  return (
    <div className="content-narrow">
      <h2 className={files.length ? 'sr-only' : 'tab-title'}>{format ? 'Chỉnh định dạng Word' : 'Chuyển Word, Excel sang PDF'}</h2>
      <DropZone
        accept={format ? '.docx' : '.docx,.xlsx'}
        multiple={format}
        compact={loaded}
        primary={!loaded}
        label={loaded ? (files.length === 1 ? files[0].name : `${files.length} file Word`) : `Kéo file ${kinds} vào đây`}
        hint={format ? 'Một hoặc nhiều file .docx' : 'Một file .docx hoặc .xlsx'}
        cta={loaded ? 'Đổi file' : 'Chọn file'}
        onFiles={(next) => {
          if (!next.length) return
          onReplace?.()
          setSelection({ files: next, version: version + 1 })
        }}
      />
      {files.length > 1 && !format && <p className="error" role="alert">Chỉ chọn một file .docx hoặc .xlsx mỗi lần.</p>}
      {files.length > 1 && format && <FormatMany key={version} files={files} />}
      {files.length === 1 && <WordPreview key={version} file={files[0]} format={format} />}
      {format && (
        <p className="foot-note">
          Chỉnh theo Nghị định 30/2020/NĐ-CP: khổ A4, lề trên và dưới 2 cm, trái 3 cm, phải 1,5 cm; Times New Roman, lời văn cỡ 14, canh đều,
          thụt đầu dòng 1,27 cm, cách đoạn 6 pt; số trang ở giữa lề trên. Câu chữ và số liệu giữ nguyên. Biểu mẫu tố tụng có quy định riêng
          thì theo biểu mẫu. Hãy xem lại bản đã chỉnh trước khi dùng.
        </p>
      )}
      <p className="foot-note">Chỗ ngắt trang có thể khác Word hoặc Excel. Văn bản để nộp hoặc ký nên xuất từ ứng dụng gốc.</p>
    </div>
  )
}

interface Formatted {
  file: File
  name: string
  blob?: Blob
  note: string // what to look at, or why the file was left alone
}

/** Set several Word files to the standard layout, then save them as one .zip. */
function FormatMany({ files }: { files: File[] }) {
  const [done, setDone] = useState<Formatted[]>([])
  const [viewed, setViewed] = useState<File>()
  const [zipping, setZipping] = useState(false)
  const [error, setError] = useState('')

  useEffect(() => {
    let stopped = false
    async function run() {
      const { formatDocx } = await import('../docx/formatDocx')
      const used = new Set<string>()
      for (const file of files) {
        let name = formattedName(file)
        for (let n = 2; used.has(name.toLowerCase()); n++) name = `${baseName(file.name)} (đã chỉnh ${n}).docx`
        used.add(name.toLowerCase())
        let result: Formatted
        try {
          if (!/\.docx$/i.test(file.name)) throw new Error('Không phải file .docx.')
          const { blob, notes } = await formatDocx(await file.arrayBuffer())
          result = { file, name, blob, note: notes.join(' ') }
        } catch (err) {
          result = { file, name, note: (err as Error).message }
        }
        await new Promise((resolve) => setTimeout(resolve)) // let the page show the progress
        if (stopped) return
        setDone((list) => [...list, result])
      }
    }
    run().catch((err: Error) => {
      if (!stopped) setError(err.message)
    })
    return () => {
      stopped = true
    }
  }, [files])

  const good = done.filter((d) => d.blob)
  const busy = done.length < files.length && !error

  async function saveAll() {
    setZipping(true)
    setError('')
    try {
      const { default: JSZip } = await import('jszip')
      const zip = new JSZip()
      for (const d of good) zip.file(d.name, await d.blob!.arrayBuffer())
      download(await zip.generateAsync({ type: 'blob' }), `Word đã chỉnh (${good.length} file).zip`)
    } catch (err) {
      setError((err as Error).message)
    } finally {
      setZipping(false)
    }
  }

  return (
    <>
      <p className="progress-row" role="status">
        {busy ? <><Spinner /> Đang chỉnh {done.length + 1}/{files.length}…</> : `Đã chỉnh ${good.length}/${files.length} file.`}
      </p>
      {error && <p className="error" role="alert">{error}</p>}
      <ul className="format-list">
        {done.map((d, i) => (
          <li key={i}>
            <div>
              <span>{d.file.name}</span>
              {d.note && <span className={d.blob ? 'muted' : 'error'}>{d.note}</span>}
            </div>
            {d.blob && (
              <>
                <button type="button" aria-pressed={viewed === d.file} aria-label={`Xem ${d.file.name}`} onClick={() => setViewed(d.file)}>Xem</button>
                <button type="button" aria-label={`Tải ${d.file.name}`} onClick={() => download(d.blob!, d.name)}>Tải</button>
              </>
            )}
          </li>
        ))}
      </ul>
      {!busy && good.length > 0 && (
        <div className="actions">
          <button type="button" className="primary" disabled={zipping} onClick={saveAll}>Tải tất cả (.zip)</button>
        </div>
      )}
      {viewed && <WordPreview key={files.indexOf(viewed)} file={viewed} format />}
    </>
  )
}

const formattedName = (file: File) => baseName(file.name) + ' (đã chỉnh).docx'

function WordPreview({ file, format }: { file: File; format: boolean }) {
  const frame = useRef<HTMLIFrameElement>(null)
  const [ready, setReady] = useState(false)
  const [note, setNote] = useState('')
  const [word, setWord] = useState<Blob>()
  const name = format ? formattedName(file) : baseName(file.name) + '.docx'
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
      if (format) {
        if (!/\.docx$/i.test(file.name)) throw new Error('Hãy chọn một file .docx. File .doc cũ: mở bằng Word rồi lưu thành .docx.')
        const { formatDocx } = await import('../docx/formatDocx')
        const data = await file.arrayBuffer()
        signal.throwIfAborted()
        converted = await formatDocx(data)
        signal.throwIfAborted()
        source = new File([converted.blob], name, { type: converted.blob.type })
      } else if (/\.xlsx$/i.test(file.name)) {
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
  }, [file, format, name])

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
          {format && <button type="button" className="primary" onClick={() => download(word!, name)}>Tải Word</button>}
          <button type="button" className={format ? undefined : 'primary'} onClick={() => printWord(frame.current!, word ? name : file.name)}>
            Lưu thành PDF
          </button>
          {word && !format && <button type="button" onClick={() => download(word, name)}>Tải Word</button>}
          <span className="muted">Trong hộp thoại in, chọn Lưu dưới dạng PDF. Nếu thấy ngày giờ hoặc địa chỉ trang, bỏ chọn Đầu trang và chân trang.</span>
        </div>
      )}
    </>
  )
}
