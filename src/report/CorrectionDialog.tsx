import { useEffect, useRef, useState } from 'react'
import type { CorrectionRule, SimilarMatch } from './corrections'

export interface CorrectionDialogItem {
  match: SimilarMatch
  section: string
  stt: string
  column: string
}

export interface CorrectionDialogProps {
  rule: CorrectionRule | null
  items: CorrectionDialogItem[]
  sessionKey: string
  onApply: (selected: SimilarMatch[], remember: boolean) => void
  onClose: () => void
}

function CloseIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" aria-hidden="true">
      <path d="M4 4l8 8M12 4l-8 8" />
    </svg>
  )
}

function CorrectionDialogBody({
  rule,
  items,
  onApply,
  onClose,
}: {
  rule: CorrectionRule
  items: CorrectionDialogItem[]
  onApply: (selected: SimilarMatch[], remember: boolean) => void
  onClose: () => void
}) {
  const [selected, setSelected] = useState<boolean[]>(() => items.map((it) => it.match.exact))
  const [remember, setRemember] = useState(false)

  const selectedMatches = items.filter((_, i) => selected[i]).map((it) => it.match)
  const selectedCount = selectedMatches.length

  return (
    <div className="cell-dialog-body">
      <header className="cell-dialog-head">
        <h3 id="review-dialog-title">
          Sửa “{rule.from}” thành “{rule.to}”
        </h3>
        <button type="button" className="icon-btn" onClick={onClose} aria-label="Đóng hộp duyệt lỗi">
          <CloseIcon />
        </button>
      </header>

      <div className="scroll">
        <table>
          <tbody>
            <tr className="head">
              <td />
              <td>Mục</td>
              <td>STT</td>
              <td>Cột</td>
              <td>Chữ trước</td>
              <td>Chữ sau</td>
            </tr>
            {items.map((it, i) => (
              <tr key={`${it.match.origin.file}:${it.match.origin.section}:${it.match.origin.table}:${it.match.origin.row}:${it.match.col}`}>
                <td>
                  <input
                    type="checkbox"
                    checked={Boolean(selected[i])}
                    aria-label={`Chọn ô ${it.section}${it.stt ? ` STT ${it.stt}` : ''} cột ${it.column}`}
                    onChange={(e) =>
                      setSelected((prev) => prev.map((v, idx) => (idx === i ? e.target.checked : v)))
                    }
                  />
                </td>
                <td>{it.section}</td>
                <td>{it.stt}</td>
                <td>{it.column}</td>
                <td className="review-diff-before">{it.match.before}</td>
                <td className="review-diff-after">{it.match.after}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <label className="check">
        <input
          type="checkbox"
          checked={remember}
          onChange={(e) => setRemember(e.target.checked)}
        />
        Nhớ lỗi này cho lần sau
      </label>

      <div className="cell-dialog-actions">
        <button type="button" className="link" onClick={onClose}>
          Hủy
        </button>
        <div className="cell-dialog-btns">
          <button
            type="button"
            disabled={selectedCount === 0}
            onClick={() => onApply(selectedMatches, remember)}
          >
            Sửa {selectedCount} ô đã chọn
          </button>
        </div>
      </div>
    </div>
  )
}

export function CorrectionDialog({
  rule,
  items,
  sessionKey,
  onApply,
  onClose,
}: CorrectionDialogProps) {
  const dialogRef = useRef<HTMLDialogElement | null>(null)

  useEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    if (rule) {
      if (!dialog.open) {
        if (typeof dialog.showModal === 'function') dialog.showModal()
        else dialog.setAttribute('open', '')
      }
    } else if (dialog.open) {
      if (typeof dialog.close === 'function') dialog.close()
      else dialog.removeAttribute('open')
    }
  }, [rule])

  return (
    <dialog
      ref={dialogRef}
      className="review-dialog"
      aria-labelledby="review-dialog-title"
      onCancel={(e) => {
        e.preventDefault()
        onClose()
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault()
          onClose()
        }
      }}
    >
      {rule && (
        <CorrectionDialogBody
          key={sessionKey}
          rule={rule}
          items={items}
          onApply={onApply}
          onClose={onClose}
        />
      )}
    </dialog>
  )
}
