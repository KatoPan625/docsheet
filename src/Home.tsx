import { useRef, useState } from 'react'
import { acceptOf } from './extract'
import {
  collectFromEntries, collectFromFileList, dedupeFiles, extractDropSource, fileKey, type CollectedFile, type CollectResult,
} from './search/searchFiles'
import { describeFiles, HOME_EXTS, tasksFor, type TaskChoice } from './tasks'
import { Guide } from './Guide'
import { DropZone } from './ui'

/** The only entrance: drop files, then pick one of the jobs that suit them. */
export function Home({
  files,
  onFiles,
  onPick,
}: {
  files: CollectedFile[]
  onFiles: (update: (prev: CollectedFile[]) => CollectedFile[]) => void
  onPick: (task: TaskChoice) => void
}) {
  const [notice, setNotice] = useState('')
  const folderInput = useRef<HTMLInputElement | null>(null)
  const hasFiles = files.length > 0
  const cleared = useRef(0) // a folder still being read when the list is cleared must not come back

  const add = ({ files: found, skippedCount }: CollectResult) => {
    setNotice(
      skippedCount
        ? `Đã bỏ qua ${skippedCount} file. Trang nhận .docx, .xlsx, .pdf và ảnh JPG, PNG, WebP, BMP. File .doc, .xls cũ: mở ra rồi lưu thành .docx, .xlsx. Ảnh HEIC: đổi sang JPG.`
        : '',
    )
    onFiles((prev) => [...prev, ...dedupeFiles(found, new Set(prev.map((f) => fileKey(f.path, f.file)))).unique])
  }
  const addList = (list: File[]) => {
    if (list.length) add(collectFromFileList(list, HOME_EXTS))
  }
  const drop = (dt: DataTransfer) => {
    const source = extractDropSource(dt)
    if (!source.entries.length) return addList(source.files)
    const before = cleared.current
    collectFromEntries(source.entries, HOME_EXTS).then((found) => before === cleared.current && add(found), () => setNotice('Không đọc được thư mục vừa thả. Hãy thử lại hoặc bấm Chọn thư mục.'))
  }

  return (
    <>
      <h2 className={hasFiles ? 'sr-only' : 'tab-title'}>Thả file, rồi chọn việc cần làm</h2>
      <div className="content-narrow">
        <DropZone
          accept={acceptOf(HOME_EXTS)}
          multiple
          compact={hasFiles}
          primary={!hasFiles}
          onFiles={addList}
          onDropTransfer={drop}
          label={hasFiles ? 'Thêm file' : 'Kéo file hoặc thư mục vào đây'}
          hint="Word, Excel, PDF hoặc ảnh chụp"
          cta="Chọn file"
        />
        <div className="search-drop-actions">
          <input
            ref={(el) => {
              folderInput.current = el
              el?.setAttribute('webkitdirectory', '')
            }}
            type="file"
            multiple
            className="sr-only"
            aria-label="Chọn thư mục"
            tabIndex={-1}
            onChange={(e) => {
              addList(Array.from(e.target.files ?? []))
              e.target.value = ''
            }}
          />
          <button type="button" onClick={() => folderInput.current?.click()}>
            Chọn thư mục
          </button>
          {hasFiles && (
            <button
              type="button"
              className="link danger"
              onClick={() => {
                cleared.current++
                setNotice('')
                onFiles(() => [])
              }}
            >
              Bỏ hết file
            </button>
          )}
        </div>
        {notice && <p className="muted search-note" role="status">{notice}</p>}
        {!hasFiles && <p className="foot-note">File được xử lý ngay trên máy bạn.</p>}

        {hasFiles && (
          <>
            <ul className="period-files home-files" aria-label="File đã chọn">
              {files.map((f) => (
                <li key={fileKey(f.path, f.file)} className="period-file-item">
                  <span className="period-file-name">{f.path}</span>
                  <button
                    type="button"
                    className="link danger"
                    aria-label={`Bỏ ${f.path}`}
                    onClick={() => onFiles((prev) => prev.filter((x) => x !== f))}
                  >
                    Bỏ
                  </button>
                </li>
              ))}
            </ul>
            <h3 className="task-heading" aria-live="polite">
              Muốn làm gì với {describeFiles(files)}?
            </h3>
            <div className="task-list">
              {tasksFor(files).map((t) => (
                <button key={t.id} type="button" disabled={Boolean(t.tooMany)} onClick={() => onPick(t)}>
                  <svg viewBox="0 0 24 24" aria-hidden="true">
                    <path d={t.icon} />
                  </svg>
                  <span className="task-label">{t.label}</span>
                  <span className="task-detail">
                    {t.tooMany ? `Nhận tối đa ${t.tooMany} file, hãy bỏ bớt` : t.detail}
                    {!t.tooMany && t.files.length < files.length && ` · dùng ${t.files.length}/${files.length} file`}
                  </span>
                </button>
              ))}
            </div>
          </>
        )}
        <Guide />
      </div>
    </>
  )
}
