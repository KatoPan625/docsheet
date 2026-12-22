import { useEffect, useRef, useState } from 'react'
import type { CellOcr } from '../docx/parseDocx'
import type { Mark } from '../excel/xlsx'
import { Spinner } from '../ui'
import { cropCellBoxes, type CropSource } from './cellCrop'

export interface CellEditorTarget {
  sheetName: string
  row: number
  col: number
  columnLabel: string
  stt: string
  value: string
  marks: Mark[]
  ocr?: CellOcr
  source?: CropSource
}

interface CropState {
  key: string
  loading: boolean
  urls: string[]
  error: string
}

const EMPTY_CROP: CropState = { key: '', loading: false, urls: [], error: '' }

function CropPreview({ source, boxes }: { source: CropSource; boxes: CellOcr['src'] }) {
  const cropKey = `${source.kind}:${boxes.map((b) => `${b.page},${b.x},${b.y},${b.w},${b.h}`).join(';')}`
  const [crop, setCrop] = useState<CropState>(EMPTY_CROP)

  useEffect(() => {
    const controller = new AbortController()
    cropCellBoxes(source, boxes, controller.signal)
      .then((urls) => {
        if (!controller.signal.aborted) setCrop({ key: cropKey, loading: false, urls, error: '' })
      })
      .catch((e) => {
        if (!controller.signal.aborted) {
          setCrop({ key: cropKey, loading: false, urls: [], error: (e as Error).message || 'Không cắt được ảnh gốc' })
        }
      })
    return () => {
      controller.abort()
    }
  }, [source, boxes, cropKey])

  const isCurrent = crop.key === cropKey
  return (
    <div className="cell-crop-area">
      <p className="muted">Ảnh gốc cắt từ bản scan</p>
      {!isCurrent && (
        <p className="progress-row">
          <Spinner />
          <span>Đang cắt ảnh gốc…</span>
        </p>
      )}
      {isCurrent && crop.error && <p className="error">{crop.error}</p>}
      {isCurrent &&
        crop.urls.map((url, i) => (
          <figure key={i} className="cell-crop-fig">
            <img src={url} alt={`Ảnh gốc trang ${(boxes[i]?.page ?? 0) + 1}`} />
            {boxes.length > 1 && (
              <figcaption className="muted">
                Khung {i + 1}/{boxes.length} — Trang {boxes[i].page + 1}
              </figcaption>
            )}
          </figure>
        ))}
    </div>
  )
}

function CloseIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" aria-hidden="true">
      <path d="M4 4l8 8M12 4l-8 8" />
    </svg>
  )
}

function CellEditorBody({
  target,
  hasNextIssue,
  onSave,
  onSaveAndNext,
  onSkip,
  onClose,
  primaryActionRef,
}: {
  target: CellEditorTarget
  hasNextIssue: boolean
  onSave: (value: string) => void
  onSaveAndNext: (value: string) => void
  onSkip: () => void
  onClose: () => void
  primaryActionRef: { current: (() => void) | null }
}) {
  const textareaRef = useRef<HTMLTextAreaElement | null>(null)
  const [draft, setDraft] = useState(target.value)
  const srcBoxes = target.ocr?.src
  const canCrop = Boolean(
    srcBoxes?.length && target.source && (target.source.kind === 'pdf' || target.source.kind === 'images'),
  )

  useEffect(() => {
    primaryActionRef.current = () => {
      if (hasNextIssue) onSaveAndNext(draft)
      else onSave(draft)
    }
    return () => {
      primaryActionRef.current = null
    }
  }, [primaryActionRef, hasNextIssue, onSave, onSaveAndNext, draft])

  useEffect(() => {
    requestAnimationFrame(() => textareaRef.current?.focus())
  }, [])

  const handleSkip = () => {
    if (draft !== target.value && !window.confirm('Bạn đã sửa ô này nhưng chưa lưu. Bỏ qua thay đổi và xem ô tiếp theo?')) {
      return
    }
    onSkip()
  }

  return (
    <div className="cell-dialog-body">
      <header className="cell-dialog-head">
        <h3 id="cell-editor-title">
          Sửa ô: {target.sheetName}
          {target.stt ? ` · STT ${target.stt}` : ''} · {target.columnLabel}
        </h3>
        <button type="button" className="icon-btn" onClick={onClose} aria-label="Đóng khung sửa ô">
          <CloseIcon />
        </button>
      </header>

      {canCrop && target.source && srcBoxes && <CropPreview source={target.source} boxes={srcBoxes} />}

      {target.marks.length > 0 && (
        <ul className="cell-marks">
          {target.marks.map((m, i) => (
            <li key={i} className={m.level === 'error' ? 'mark-error' : 'mark-warn'}>
              {m.msg}
            </li>
          ))}
        </ul>
      )}

      <label className="template-field">
        <span>Giá trị ô (Ctrl+Enter để {hasNextIssue ? 'lưu và xem ô tiếp' : 'lưu'}, Esc để hủy)</span>
        <textarea
          ref={textareaRef}
          rows={4}
          aria-label="Giá trị ô"
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
        />
      </label>

      <div className="cell-dialog-actions">
        <button type="button" className="link" onClick={onClose}>
          Hủy
        </button>
        <div className="cell-dialog-btns">
          {hasNextIssue ? (
            <>
              <button type="button" onClick={handleSkip}>
                Bỏ qua
              </button>
              <button type="button" onClick={() => onSave(draft)}>
                Lưu
              </button>
              <button type="button" className="primary" onClick={() => onSaveAndNext(draft)}>
                Lưu và xem ô tiếp
              </button>
            </>
          ) : (
            <button type="button" className="primary" onClick={() => onSave(draft)}>
              Lưu
            </button>
          )}
        </div>
      </div>
    </div>
  )
}

export function CellEditor({
  target,
  sessionKey,
  hasNextIssue,
  onSave,
  onSaveAndNext,
  onSkip,
  onClose,
}: {
  target: CellEditorTarget | null
  sessionKey: string
  hasNextIssue: boolean
  onSave: (value: string) => void
  onSaveAndNext: (value: string) => void
  onSkip: () => void
  onClose: () => void
}) {
  const dialogRef = useRef<HTMLDialogElement | null>(null)
  const primaryActionRef = useRef<(() => void) | null>(null)

  useEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    if (target) {
      if (!dialog.open) {
        if (typeof dialog.showModal === 'function') dialog.showModal()
        else dialog.setAttribute('open', '')
      }
    } else if (dialog.open) {
      if (typeof dialog.close === 'function') dialog.close()
      else dialog.removeAttribute('open')
    }
  }, [target])

  return (
    <dialog
      ref={dialogRef}
      className="cell-dialog"
      aria-labelledby="cell-editor-title"
      onCancel={(e) => {
        e.preventDefault()
        onClose()
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault()
          onClose()
        } else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && target) {
          e.preventDefault()
          primaryActionRef.current?.()
        }
      }}
    >
      {target && (
        <CellEditorBody
          key={sessionKey}
          target={target}
          hasNextIssue={hasNextIssue}
          onSave={onSave}
          onSaveAndNext={onSaveAndNext}
          onSkip={onSkip}
          onClose={onClose}
          primaryActionRef={primaryActionRef}
        />
      )}
    </dialog>
  )
}
