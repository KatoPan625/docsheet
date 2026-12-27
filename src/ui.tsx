import { useEffect, useRef, useState, type ReactNode } from 'react'
import { columnCount } from './docx/parseDocx'
import { baseName, download } from './download'
import { sheetsToXlsx, type Mark, type Sheet } from './excel/xlsx'
import { documentToMarkdown } from './extract/documentToMarkdown'
import { documentToDocx } from './extract/documentToDocx'
import type { ReadOptions } from './extract'
import { googleConfigured, pushToGoogleSheet } from './google/sheets'

export function Spinner() {
  return <span className="spinner" aria-hidden="true" />
}

export function ChevronIcon() {
  return (
    <svg className="chevron" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M6 3.5l4.5 4.5L6 12.5" />
    </svg>
  )
}

export function DropZone({
  accept,
  multiple,
  onFiles,
  onDropTransfer,
  label,
  hint,
  cta = 'Chọn file',
  compact,
  primary,
  disabled,
}: {
  accept: string
  multiple?: boolean
  onFiles: (f: File[]) => void
  onDropTransfer?: (dt: DataTransfer) => void
  label: string
  hint?: string
  cta?: string
  compact?: boolean
  primary?: boolean
  disabled?: boolean
}) {
  const [over, setOver] = useState(false)
  const cls = ['drop', over ? 'over' : '', compact ? 'drop-compact' : '', primary ? 'primary' : '', disabled ? 'disabled' : '']
    .filter(Boolean)
    .join(' ')

  return (
    <label
      className={cls}
      onDragOver={(e) => {
        e.preventDefault()
        if (!disabled) setOver(true)
      }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault()
        setOver(false)
        if (disabled) return
        if (onDropTransfer) onDropTransfer(e.dataTransfer)
        else onFiles(Array.from(e.dataTransfer.files))
      }}
    >
      <input
        className="sr-only"
        type="file"
        accept={accept}
        multiple={multiple}
        disabled={disabled}
        onChange={(e) => {
          if (!disabled) onFiles(Array.from(e.target.files ?? []))
          e.target.value = ''
        }}
      />
      {compact ? (
        <>
          <span className="drop-compact-text">
            <span className="drop-title">{label}</span>
            {hint && <span className="drop-hint">{hint}</span>}
          </span>
          <span className="drop-cta">{cta}</span>
        </>
      ) : (
        <>
          <span className="drop-title">{label}</span>
          <span className="drop-cta">{cta}</span>
          {hint && <span className="drop-hint">{hint}</span>}
        </>
      )}
    </label>
  )
}

/** Shared export buttons: download .xlsx / push to a new Google Sheet. Pass a new `sheets` array only when the data changed. */
export function ExportButtons({
  title,
  sheets,
  primary = true,
  afterExcel,
  onExported,
  beforeExport,
}: {
  title: string
  sheets: Sheet[]
  primary?: boolean
  afterExcel?: ReactNode
  onExported?: () => void
  /** false: something has to be looked at first */
  beforeExport?: () => boolean
}) {
  const [busy, setBusy] = useState(false)
  const [pushed, setPushed] = useState<{ url: string; sheets: Sheet[]; partial?: boolean } | null>(null)
  const [err, setErr] = useState('')
  // an edit made while the export was running is not in it, so it still counts as unexported
  const latest = useRef(sheets)
  useEffect(() => {
    latest.current = sheets
  }, [sheets])
  const exported = () => {
    if (latest.current === sheets) onExported?.()
  }
  const downloadXlsx = async () => {
    if (beforeExport?.() === false) return
    setErr('')
    try {
      download(await sheetsToXlsx(sheets), title + '.xlsx')
      exported()
    } catch (e) {
      setErr('Không tạo được file Excel. ' + (e as Error).message)
    }
  }
  const push = async () => {
    if (beforeExport?.() === false) return
    setBusy(true)
    setErr('')
    try {
      const r = await pushToGoogleSheet(title, sheets)
      setPushed({ url: r.url, sheets, partial: r.partial })
      if (r.warning) setErr(r.warning)
      if (!r.partial) exported()
    } catch (e) {
      setErr((e as Error).message)
    } finally {
      setBusy(false)
    }
  }
  return (
    <div className="actions">
      <button type="button" className={primary ? 'primary' : undefined} onClick={downloadXlsx}>
        Tải Excel
      </button>
      {afterExcel}
      <button
        type="button"
        onClick={push}
        disabled={busy || !googleConfigured()}
        title={googleConfigured() ? '' : 'Chưa cấu hình Google Client ID'}
      >
        {busy ? 'Đang đẩy…' : 'Đẩy lên Google Sheet'}
      </button>
      {pushed && (
        <a href={pushed.url} target="_blank" rel="noreferrer">
          {/* the data changed since the push: that Google Sheet does not have the changes */}
          {pushed.partial ? 'Mở bản chưa đủ dữ liệu' : pushed.sheets === sheets ? 'Mở Google Sheet' : 'Mở bản đã đẩy trước đó'}
        </a>
      )}
      {err && <span className="error">{err}</span>}
    </div>
  )
}

export function MarkdownButton({ file }: { file: File }) {
  const lower = file.name.toLowerCase()
  if (!lower.endsWith('.docx') && !lower.endsWith('.pdf')) return null
  return (
    <>
      <DocumentButton file={file} format="Markdown" />
      {lower.endsWith('.pdf') && <DocumentButton file={file} format="Word" />}
    </>
  )
}

function DocumentButton({ file, format }: { file: File; format: 'Markdown' | 'Word' }) {
  const [busy, setBusy] = useState(false)
  const [status, setStatus] = useState('')
  const [err, setErr] = useState('')
  const mountedRef = useRef(true)

  useEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
    }
  }, [])

  const run = async () => {
    if (busy) return
    setBusy(true)
    setErr('')
    setStatus('Đang đọc…')
    try {
      const opts: ReadOptions = {
        onProgress: (p) => {
          if (mountedRef.current) setStatus(p.detail)
        },
      }
      const name = baseName(file.name) || 'tai-lieu'
      if (format === 'Word') {
        const { blob } = await documentToDocx(file, opts)
        if (mountedRef.current) download(blob, `${name}.docx`)
      } else {
        const { markdown } = await documentToMarkdown(file, opts)
        if (mountedRef.current) download(new Blob([markdown], { type: 'text/markdown;charset=utf-8' }), `${name}.md`)
      }
    } catch (e) {
      if (mountedRef.current) setErr((e as Error).message)
    } finally {
      if (mountedRef.current) {
        setBusy(false)
        setStatus('')
      }
    }
  }

  return (
    <span className="md-btn-wrap">
      <button type="button" disabled={busy} onClick={run}>
        {busy ? `Đang tạo ${format}…` : format === 'Word' ? 'PDF sang Word' : 'Tải Markdown'}
      </button>
      {busy && status && (
        <span className="progress-row">
          <Spinner />
          <span>{status}</span>
        </span>
      )}
      {err && <span className="error">{err}</span>}
    </span>
  )
}

export function Preview({
  rows,
  max = 8,
  bold = [0],
  marks = [],
  cells,
  sheetName,
  onCellSelect,
}: {
  rows: string[][]
  max?: number
  bold?: number[]
  marks?: Mark[]
  cells?: Sheet['cells']
  sheetName?: string
  onCellSelect?: (row: number, col: number, trigger: HTMLElement) => void
}) {
  if (!rows.length) return <p className="muted">(trống)</p>
  const width = columnCount(rows)
  const markAt = (r: number, c: number) => marks.filter((m) => m.row === r && m.col === c)
  return (
    <div className="scroll">
      <table>
        <tbody>
          {rows.slice(0, max).map((r, i) => (
            <tr key={i} className={bold.includes(i) ? 'head' : ''}>
              {r.length === 1 ? (
                <td colSpan={width} className="title">
                  {r[0]}
                </td>
              ) : (
                r.map((c, j) => {
                  const ms = markAt(i, j)
                  const editable = Boolean(onCellSelect && cells?.[i]?.[j])
                  const cls = [
                    ms.length ? (ms.some((m) => m.level === 'error') ? 'mark-error' : 'mark-warn') : '',
                    editable ? 'editable' : '',
                  ]
                    .filter(Boolean)
                    .join(' ') || undefined
                  const title = [
                    ...ms.map((m) => m.msg),
                    ...(editable ? ['Bấm hoặc Enter để sửa ô'] : []),
                  ].join('\n') || undefined
                  if (!editable) {
                    return (
                      <td key={j} className={cls} title={title}>
                        {c}
                      </td>
                    )
                  }
                  return (
                    <td
                      key={j}
                      className={cls}
                      title={title}
                      tabIndex={0}
                      role="button"
                      data-cell-key={`${sheetName ?? ''}:${i}:${j}`}
                      onClick={(e) => onCellSelect!(i, j, e.currentTarget)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          e.preventDefault()
                          onCellSelect!(i, j, e.currentTarget)
                        }
                      }}
                    >
                      {c}
                    </td>
                  )
                })
              )}
            </tr>
          ))}
        </tbody>
      </table>
      {rows.length > max && <p className="muted">Còn {rows.length - max} dòng nữa</p>}
    </div>
  )
}

/** Rows of data: without the title, blank and header lines. */
const dataRows = (s: Sheet) => s.rows.filter((r, i) => r.length && !(s.hasTitle && i === 0) && !s.headerRows.includes(i)).length

export function SheetList({
  sheets,
  max,
  openFirst = false,
  onCellSelect,
}: {
  sheets: Sheet[]
  max?: number
  openFirst?: boolean // show the first sheet that has cases without a click
  onCellSelect?: (sheetName: string, row: number, col: number, trigger: HTMLElement) => void
}) {
  const first = openFirst ? sheets.find((s) => !s.numeric && s.rows.length > (s.headerRows.at(-1) ?? 0) + 1)?.name : undefined
  return (
    <div>
      {sheets.map((s) => (
        <details key={s.name} className="sheet-details" open={s.name === first}>
          <summary>
            <span className="summary-main">
              <span>
                Sheet <b>{s.name}</b>
              </span>
              <span className="muted">{dataRows(s)} dòng</span>
              {!!s.marks?.length && <span className="error">{s.marks.length} ô cần xem</span>}
            </span>
            <ChevronIcon />
          </summary>
          <Preview
            rows={s.rows}
            bold={s.headerRows}
            marks={s.marks}
            max={max}
            cells={s.cells}
            sheetName={s.name}
            onCellSelect={onCellSelect ? (r, c, el) => onCellSelect(s.name, r, c, el) : undefined}
          />
        </details>
      ))}
    </div>
  )
}

/** Checkbox list in a dropdown; nothing ticked = all. */
export function MultiPick({
  label,
  options,
  value,
  onChange,
}: {
  label: string
  options: string[]
  value: string[]
  onChange: (v: string[]) => void
}) {
  const ref = useRef<HTMLDetailsElement>(null)
  useEffect(() => {
    const close = (e: Event) => {
      if (!ref.current?.open) return
      if (e instanceof KeyboardEvent) {
        if (e.key !== 'Escape') return
        if (ref.current.contains(document.activeElement)) ref.current.querySelector('summary')?.focus()
      } else if (ref.current.contains(e.target as Node)) return
      ref.current.open = false
    }
    document.addEventListener('pointerdown', close)
    document.addEventListener('keydown', close)
    return () => {
      document.removeEventListener('pointerdown', close)
      document.removeEventListener('keydown', close)
    }
  }, [])
  return (
    <details className="pick" ref={ref}>
      <summary>
        <span>
          {label}: {value.length ? `${value.length} đã chọn` : 'Tất cả'}
        </span>
        <ChevronIcon />
      </summary>
      <div className="pick-list">
        {options.map((o) => (
          <label key={o} className="check">
            <input
              type="checkbox"
              checked={value.includes(o)}
              onChange={(e) => onChange(e.target.checked ? [...value, o] : value.filter((x) => x !== o))}
            />
            {o}
          </label>
        ))}
      </div>
    </details>
  )
}
