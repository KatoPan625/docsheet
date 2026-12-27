import { Fragment, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import { download } from '../download'
import { readDocxItems, type Item } from '../docx/parseDocx'
import { readXlsx, sheetsToXlsx } from '../excel/xlsx'
import { acceptOf } from '../extract'
import { isMixed, pagesToItems } from '../pdf/layout'
import { normalizeOcrCellText } from '../pdf/ocrImage'
import { readPdfPages } from '../pdf/parsePdf'
import { useTemplate } from '../report/useTemplate'
import { useInitialFiles } from '../useInitialFiles'
import { ChevronIcon, DropZone, Spinner } from '../ui'
import { hitsToSheet } from './searchExport'
import {
  collectFromEntries,
  collectFromFileList,
  dedupeFiles,
  extractDropSource,
  fileKey,
  SUPPORTED_EXTS,
  type CollectedFile,
} from './searchFiles'
import { indexFile, parseQuery, search, type IndexedFile, type SearchHit, type TextRange } from './searchIndex'

const CONCURRENCY = 2
const DISPLAY_LIMIT = 200

interface SearchFileEntry {
  id: string
  key: string
  path: string
  order: number
  file: File
  status: 'done' | 'error'
  indexed?: IndexedFile
  pagesUnread: number
  error?: string
}

type TaskState =
  | { kind: 'read'; done: number; total: number }
  | { kind: 'ocr'; done: number; total: number; detail: string }

function normalizeItemsOcr(items: Item[]): Item[] {
  return items.map((item) => {
    if (item.kind === 'h') return { ...item, h: { ...item.h, title: normalizeOcrCellText(item.h.title) } }
    if (item.kind === 'p') return { ...item, text: normalizeOcrCellText(item.text) }
    return { ...item, rows: item.rows.map((row) => row.map((cell) => normalizeOcrCellText(cell))) }
  })
}

function renderHighlighted(text: string, ranges: TextRange[] | undefined) {
  if (!ranges || !ranges.length) return text
  const parts: React.ReactNode[] = []
  let pos = 0
  for (let i = 0; i < ranges.length; i++) {
    const r = ranges[i]
    if (r.start > pos) parts.push(<Fragment key={`t${i}`}>{text.slice(pos, r.start)}</Fragment>)
    parts.push(
      <mark key={`m${i}`} className="search-mark">
        {text.slice(r.start, r.end)}
      </mark>,
    )
    pos = r.end
  }
  if (pos < text.length) parts.push(<Fragment key="end">{text.slice(pos)}</Fragment>)
  return parts
}

function errorMessage(err: unknown): string {
  return err instanceof Error && err.message ? err.message : 'Không đọc được file'
}

export function SearchTab({ initialFiles, onClear }: { initialFiles?: CollectedFile[]; onClear?: () => void }) {
  const { template } = useTemplate()
  const [entries, setEntries] = useState<SearchFileEntry[]>([])
  const [query, setQuery] = useState('')
  const [task, setTask] = useState<TaskState | null>(null)
  const [notice, setNotice] = useState('')
  const [error, setError] = useState('')
  const [exporting, setExporting] = useState(false)
  const [expanded, setExpanded] = useState<Set<string>>(() => new Set())

  const entriesRef = useRef<SearchFileEntry[]>(entries)
  const runIdRef = useRef(0)
  const nextIdRef = useRef(1)
  const nextOrderRef = useRef(0)
  const mountedRef = useRef(true)
  const searchInputRef = useRef<HTMLInputElement | null>(null)
  const folderInputRef = useRef<HTMLInputElement | null>(null)
  const prevHasFilesRef = useRef(false)

  const setFolderInput = (el: HTMLInputElement | null) => {
    folderInputRef.current = el
    if (el) el.setAttribute('webkitdirectory', '')
  }

  useEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
    }
  }, [])

  const updateEntries = (updater: (prev: SearchFileEntry[]) => SearchFileEntry[]) => {
    const next = updater(entriesRef.current)
    entriesRef.current = next
    setEntries(next)
  }

  const busy = task !== null
  const hasFiles = entries.length > 0

  useEffect(() => {
    if (!prevHasFilesRef.current && hasFiles) {
      searchInputRef.current?.focus()
    }
    prevHasFilesRef.current = hasFiles
  }, [hasFiles])

  const failedFiles = useMemo(() => entries.filter((e) => e.status === 'error'), [entries])
  const unreadScans = useMemo(() => entries.filter((e) => e.status === 'done' && e.pagesUnread > 0), [entries])
  const indexedFiles = useMemo(
    () => entries.flatMap((e) => (e.status === 'done' && e.indexed ? [e.indexed] : [])),
    [entries],
  )

  const searchIndex = useMemo(() => ({ files: indexedFiles, template }), [indexedFiles, template])
  const deferredQuery = useDeferredValue(query)
  const hasQuery = useMemo(() => parseQuery(deferredQuery).length > 0, [deferredQuery])

  const result = useMemo(
    () => (hasQuery ? search(searchIndex, deferredQuery, { limit: DISPLAY_LIMIT, template }) : { hits: [], total: 0, fileCount: 0 }),
    [hasQuery, searchIndex, deferredQuery, template],
  )

  const groupedHits = useMemo(() => {
    const groups: { fileId: string; filePath: string; hits: SearchHit[] }[] = []
    const byFile = new Map<string, { fileId: string; filePath: string; hits: SearchHit[] }>()
    for (const hit of result.hits) {
      let g = byFile.get(hit.fileId)
      if (!g) {
        g = { fileId: hit.fileId, filePath: hit.filePath, hits: [] }
        byFile.set(hit.fileId, g)
        groups.push(g)
      }
      g.hits.push(hit)
    }
    return groups
  }, [result.hits])

  const ingestCollected = async (collected: CollectedFile[], skippedCount: number) => {
    if (!mountedRef.current) return
    const existingKeys = new Set(entriesRef.current.map((e) => e.key))
    const { unique, duplicateCount } = dedupeFiles(collected, existingKeys)

    const notes: string[] = []
    if (skippedCount > 0) notes.push(`Đã bỏ qua ${skippedCount} file không hỗ trợ hoặc file ẩn.`)
    if (duplicateCount > 0) notes.push(`Đã bỏ qua ${duplicateCount} file trùng.`)
    setNotice(notes.join(' '))
    setError('')

    if (!unique.length) return

    const runId = ++runIdRef.current
    const total = unique.length
    let done = 0
    let cursor = 0
    setTask({ kind: 'read', done: 0, total })

    const readOne = async (item: CollectedFile) => {
      const id = `f${nextIdRef.current++}`
      const order = nextOrderRef.current++
      const key = fileKey(item.path, item.file)
      const ext = item.path.toLowerCase().split('.').pop() ?? ''

      try {
        const buf = await item.file.arrayBuffer()
        if (!mountedRef.current || runIdRef.current !== runId) return
        let indexed: IndexedFile
        let pagesUnread = 0

        if (ext === 'docx') {
          const items = await readDocxItems(buf)
          indexed = indexFile({ path: item.path, kind: 'items', items }, id, order, template)
        } else if (ext === 'xlsx') {
          const sections = await readXlsx(buf)
          indexed = indexFile({ path: item.path, kind: 'sections', sections }, id, order, template)
        } else if (ext === 'pdf') {
          const pdfRes = await readPdfPages(buf, item.path, { ocr: false })
          pagesUnread = pdfRes.pagesUnread ?? 0
          const items = pagesToItems(pdfRes.pages)
          indexed = indexFile({ path: item.path, kind: 'items', items }, id, order, template)
        } else {
          throw new Error('Định dạng không hỗ trợ')
        }

        if (!mountedRef.current || runIdRef.current !== runId) return
        updateEntries((prev) => [
          ...prev,
          { id, key, path: item.path, order, file: item.file, status: 'done', indexed, pagesUnread },
        ])
      } catch (err) {
        if (!mountedRef.current || runIdRef.current !== runId) return
        updateEntries((prev) => [
          ...prev,
          { id, key, path: item.path, order, file: item.file, status: 'error', pagesUnread: 0, error: errorMessage(err) },
        ])
      } finally {
        if (mountedRef.current && runIdRef.current === runId) {
          done++
          setTask({ kind: 'read', done, total })
        }
      }
    }

    const workers = Array.from({ length: Math.min(CONCURRENCY, total) }, async () => {
      while (mountedRef.current && runIdRef.current === runId) {
        const idx = cursor++
        if (idx >= total) break
        await readOne(unique[idx])
      }
    })

    await Promise.all(workers)
    if (mountedRef.current && runIdRef.current === runId) {
      setTask(null)
    }
  }

  useInitialFiles(initialFiles, (list) => void ingestCollected(list, 0))

  const handleFileList = (list: File[]) => {
    if (busy) return
    const { files, skippedCount } = collectFromFileList(list)
    void ingestCollected(files, skippedCount)
  }

  const handleDropTransfer = (dt: DataTransfer) => {
    if (busy) return
    const source = extractDropSource(dt)
    void (async () => {
      try {
        const res = source.entries.length
          ? await collectFromEntries(source.entries)
          : collectFromFileList(source.files)
        await ingestCollected(res.files, res.skippedCount)
      } catch (err) {
        if (mountedRef.current) setError(errorMessage(err))
      }
    })()
  }

  const handleStop = () => {
    runIdRef.current++
    setTask(null)
  }

  const handleReadScans = async () => {
    if (busy || !unreadScans.length) return
    const targets = [...unreadScans]
    const runId = ++runIdRef.current
    const total = targets.length
    setError('')
    setTask({ kind: 'ocr', done: 0, total, detail: targets[0].path })

    for (let i = 0; i < targets.length; i++) {
      if (!mountedRef.current || runIdRef.current !== runId) break
      const target = targets[i]
      setTask({ kind: 'ocr', done: i, total, detail: target.path })
      try {
        const buf = await target.file.arrayBuffer()
        if (!mountedRef.current || runIdRef.current !== runId) break
        const pdfRes = await readPdfPages(buf, target.path, {
          ocr: true,
          onProgress: (p) => {
            if (mountedRef.current && runIdRef.current === runId) {
              setTask({ kind: 'ocr', done: i, total, detail: `${target.path}: ${p.detail}` })
            }
          },
        })
        if (!mountedRef.current || runIdRef.current !== runId) break
        const rawItems = pagesToItems(pdfRes.pages)
        const items = pdfRes.ocr && !isMixed(pdfRes.pages) ? normalizeItemsOcr(rawItems) : rawItems
        const indexed = indexFile({ path: target.path, kind: 'items', items }, target.id, target.order, template)
        updateEntries((prev) =>
          prev.map((e) => (e.id === target.id ? { ...e, status: 'done', indexed, pagesUnread: 0, error: undefined } : e)),
        )
      } catch (err) {
        if (!mountedRef.current || runIdRef.current !== runId) break
        updateEntries((prev) =>
          prev.map((e) =>
            e.id === target.id ? { ...e, status: 'error', indexed: undefined, pagesUnread: 0, error: errorMessage(err) } : e,
          ),
        )
      }
    }

    if (mountedRef.current && runIdRef.current === runId) {
      setTask(null)
    }
  }

  const handleClearAll = () => {
    runIdRef.current++
    setTask(null)
    entriesRef.current = []
    setEntries([])
    setQuery('')
    setNotice('')
    setError('')
    setExpanded(new Set())
    onClear?.()
  }

  const toggleExpand = (id: string) => {
    setExpanded((prev) => {
      const next = new Set(prev)
      if (next.has(id)) next.delete(id)
      else next.add(id)
      return next
    })
  }

  const handleExportExcel = async () => {
    if (!hasQuery || result.total === 0 || exporting) return
    setExporting(true)
    setError('')
    try {
      const all = search(searchIndex, deferredQuery, { template, includeRanges: false })
      const blob = await sheetsToXlsx([hitsToSheet(all.hits)])
      download(blob, 'ket-qua-tim-kiem.xlsx')
    } catch (err) {
      if (mountedRef.current) setError(errorMessage(err))
    } finally {
      if (mountedRef.current) setExporting(false)
    }
  }

  const hasResults = hasQuery && result.total > 0

  return (
    <>
      <h2 className={hasFiles ? 'sr-only' : 'tab-title'}>Tìm hồ sơ trong nhiều file</h2>
      <div className="content-narrow">
        <DropZone
          accept={acceptOf([...SUPPORTED_EXTS])}
          multiple
          compact={hasFiles}
          primary={!hasFiles}
          disabled={busy}
          onFiles={handleFileList}
          onDropTransfer={handleDropTransfer}
          label={hasFiles ? 'Thêm file hoặc thư mục' : 'Kéo file hoặc thư mục vào đây'}
          hint="Word, PDF hoặc Excel"
          cta="Chọn file"
        />
        <div className="search-drop-actions">
          <input
            ref={setFolderInput}
            type="file"
            multiple
            className="sr-only"
            disabled={busy}
            onChange={(e) => {
              if (!busy) handleFileList(Array.from(e.target.files ?? []))
              e.target.value = ''
            }}
          />
          <button
            type="button"
            disabled={busy}
            onClick={() => folderInputRef.current?.click()}
          >
            Chọn thư mục
          </button>
          {hasFiles && (
            <button type="button" className="link danger" onClick={handleClearAll}>
              Xóa tất cả
            </button>
          )}
        </div>
        {!hasFiles && <p className="foot-note">File được xử lý ngay trên máy bạn.</p>}
        {notice && <p className="muted search-note">{notice}</p>}
        {error && <p className="error" role="alert">{error}</p>}
        {task && (
          <div className="progress search-progress" role="status">
            <p className="progress-row">
              <Spinner />
              <span>
                {task.kind === 'read'
                  ? `Đã đọc ${task.done}/${task.total} file`
                  : `Đang đọc bản scan ${task.done}/${task.total}: ${task.detail}`}
              </span>
            </p>
            <button type="button" className="link" onClick={handleStop}>
              Dừng
            </button>
          </div>
        )}
        {hasFiles && unreadScans.length > 0 && (
          <div className="search-scan-bar">
            <span className="muted">{unreadScans.length} file scan chưa đọc</span>
            <button type="button" disabled={busy} onClick={() => void handleReadScans()}>
              Đọc bản scan (chậm)
            </button>
          </div>
        )}
        {failedFiles.length > 0 && (
          <details className="settings-row search-errors">
            <summary>
              <span className="summary-main error">{failedFiles.length} file không đọc được</span>
              <ChevronIcon />
            </summary>
            <ul className="search-error-list">
              {failedFiles.map((f) => (
                <li key={f.id}>
                  <span className="search-error-path">{f.path}</span>
                  <span className="muted">{f.error}</span>
                </li>
              ))}
            </ul>
          </details>
        )}
      </div>

      {hasFiles && (
        <section className="card content-narrow">
          <div className="search-bar">
            <input
              ref={searchInputRef}
              type="text"
              className="search-input"
              aria-label="Từ khóa tìm hồ sơ"
              placeholder="Gõ tên, số thụ lý hoặc cụm trong ngoặc kép..."
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
            {hasResults && (
              <button
                type="button"
                className="primary"
                disabled={exporting}
                onClick={() => void handleExportExcel()}
              >
                {exporting ? 'Đang tạo Excel…' : 'Tải Excel'}
              </button>
            )}
          </div>

          {hasQuery && result.total > 0 && (
            <p className="search-status" role="status">
              <b>{result.total}</b> kết quả trong <b>{result.fileCount}</b> file
            </p>
          )}
          {hasQuery && result.total > DISPLAY_LIMIT && (
            <p className="muted search-note">
              Đang hiện {DISPLAY_LIMIT} kết quả đầu trong tổng số {result.total} kết quả. Gõ thêm từ để thu hẹp hoặc tải Excel để xem tất cả.
            </p>
          )}
          {hasQuery && result.total === 0 && (
            <p className="muted search-empty" role="status">
              Không thấy. Thử gõ ít chữ hơn hoặc chỉ gõ số thụ lý.
              {unreadScans.length > 0 ? ` Còn ${unreadScans.length} file scan chưa đọc.` : ''}
            </p>
          )}

          {groupedHits.map((group) => (
            <div key={group.fileId} className="search-group">
              <header className="search-group-head">
                <h3 className="search-file-path" title={group.filePath}>
                  {group.filePath}
                </h3>
                <span className="muted">{group.hits.length} kết quả</span>
              </header>
              <ul className="search-hit-list">
                {group.hits.map((hit) => {
                  const isExpanded = expanded.has(hit.id)
                  const rangeByCol = new Map(hit.matchedCells.map((c) => [c.col, c.ranges]))
                  return (
                    <li key={hit.id} className="search-hit">
                      <button
                        type="button"
                        className="search-hit-toggle"
                        aria-expanded={isExpanded}
                        onClick={() => toggleExpand(hit.id)}
                      >
                        <span className="search-hit-meta">
                          {hit.section && <span className="muted">{hit.section}</span>}
                          {hit.stt && <span className="search-stt">STT {hit.stt}</span>}
                        </span>
                        <span className="search-hit-cells">
                          {hit.matchedCells.map((cell) => (
                            <span key={cell.col} className="search-cell-line">
                              <span className="search-col-label">{cell.header}: </span>
                              <span>{renderHighlighted(cell.text, cell.ranges)}</span>
                            </span>
                          ))}
                        </span>
                      </button>
                      {isExpanded && (
                        <div className="search-expanded">
                          {hit.kind === 'paragraph' ? (
                            <p className="search-expanded-para">
                              {renderHighlighted(hit.cells[0] ?? '', rangeByCol.get(0))}
                            </p>
                          ) : (
                            <dl className="search-expanded-grid">
                              {hit.cells.map((val, col) => {
                                if (!val && !rangeByCol.has(col)) return null
                                return (
                                  <div key={col} className="search-expanded-row">
                                    <dt>{hit.colHeaders[col] ?? `Cột ${col + 1}`}</dt>
                                    <dd>{renderHighlighted(val, rangeByCol.get(col))}</dd>
                                  </div>
                                )
                              })}
                            </dl>
                          )}
                        </div>
                      )}
                    </li>
                  )
                })}
              </ul>
            </div>
          ))}
        </section>
      )}
    </>
  )
}
