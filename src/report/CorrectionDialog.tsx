import { useEffect, useRef, useState, type ReactNode } from 'react'
import type { CorrectionRule, SimilarMatch } from './corrections'
import type { JudgeFix } from './judgeNames'
import type { ReferenceFix } from './referenceNames'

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

/** Modal shell shared by the review dialogs. */
function ReviewDialog({ open, onClose, children }: { open: boolean; onClose: () => void; children: ReactNode }) {
  const dialogRef = useRef<HTMLDialogElement | null>(null)

  useEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    if (open) {
      if (!dialog.open) {
        if (typeof dialog.showModal === 'function') dialog.showModal()
        else dialog.setAttribute('open', '')
      }
    } else if (dialog.open) {
      if (typeof dialog.close === 'function') dialog.close()
      else dialog.removeAttribute('open')
    }
  }, [open])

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
      {open && children}
    </dialog>
  )
}

export function CorrectionDialog({
  rule,
  items,
  sessionKey,
  onApply,
  onClose,
}: CorrectionDialogProps) {
  return (
    <ReviewDialog open={Boolean(rule)} onClose={onClose}>
      {rule && <CorrectionDialogBody key={sessionKey} rule={rule} items={items} onApply={onApply} onClose={onClose} />}
    </ReviewDialog>
  )
}

function JudgeDialogBody({ fixes, values, onApply, onClose }: { fixes: JudgeFix[]; values?: boolean; onApply: (selected: JudgeFix[]) => void; onClose: () => void }) {
  const [selected, setSelected] = useState(() => fixes.map((f) => f.marksOnly && !f.person))
  const chosen = fixes.filter((_, i) => selected[i])
  return (
    <div className="cell-dialog-body">
      <header className="cell-dialog-head">
        <h3 id="review-dialog-title">{values ? 'Ô có thể đọc sai' : 'Tên thẩm phán có thể đọc sai'}</h3>
        <button type="button" className="icon-btn" onClick={onClose} aria-label="Đóng hộp duyệt tên">
          <CloseIcon />
        </button>
      </header>
      <p className="muted">
        {values
          ? 'So với bản gốc trước khi sửa. Cùng cột có nhiều ô ghi gần giống hệt. Tên người và chỗ khác cả chữ cái chưa được chọn sẵn.'
          : 'So với bản gốc trước khi sửa. Bỏ chọn nếu đó là một người khác chưa có trong danh sách tên.'}
      </p>
      <div className="scroll">
        <table>
          <tbody>
            <tr className="head">
              <td />
              <td>Đọc được</td>
              <td>Sửa thành</td>
              <td>Khác nhau</td>
              <td>Số hồ sơ</td>
            </tr>
            {fixes.map((f, i) => (
              <tr key={i}>
                <td>
                  <input
                    type="checkbox"
                    checked={selected[i]}
                    aria-label={`Sửa ${f.from} thành ${f.to}`}
                    onChange={(e) => setSelected((prev) => prev.with(i, e.target.checked))}
                  />
                </td>
                <td className="review-diff-before">{f.from}</td>
                <td className="review-diff-after">{f.to}</td>
                <td>{f.marksOnly ? 'Dấu' : values ? 'Chữ cái' : 'Một chữ cái'}</td>
                <td>{f.cells.length || 'Tên đầu báo cáo'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="cell-dialog-actions">
        <button type="button" className="link" onClick={onClose}>
          Hủy
        </button>
        <div className="cell-dialog-btns">
          <button type="button" disabled={!chosen.length} onClick={() => onApply(chosen)}>
            Sửa {chosen.length} {values ? 'chỗ' : 'tên'} đã chọn
          </button>
        </div>
      </div>
    </div>
  )
}

/** `values`: texts that a column repeats, not judge names. */
export function JudgeDialog({ fixes, values, onApply, onClose }: { fixes: JudgeFix[] | null; values?: boolean; onApply: (selected: JudgeFix[]) => void; onClose: () => void }) {
  return (
    <ReviewDialog open={Boolean(fixes)} onClose={onClose}>
      {fixes && <JudgeDialogBody fixes={fixes} values={values} onApply={onApply} onClose={onClose} />}
    </ReviewDialog>
  )
}

interface ReferenceDialogProps {
  fixes: ReferenceFix[]
  /** the surnames were found without an earlier file */
  surnames?: boolean
  /** an export waits for this review */
  exportHeld?: boolean
  onApply: (selected: ReferenceFix[]) => void
  onClose: () => void
}

function ReferenceDialogBody({ fixes, surnames, exportHeld, onApply, onClose }: ReferenceDialogProps) {
  const [selected, setSelected] = useState<boolean[]>(() => fixes.map((f) => f.marksOnly))
  const chosen = fixes.filter((_, i) => selected[i])

  return (
    <div className="cell-dialog-body">
      <header className="cell-dialog-head">
        <h3 id="review-dialog-title">{surnames ? 'Họ có thể đọc sai dấu' : 'Chữ khác với file cũ'}</h3>
        <button type="button" className="icon-btn" onClick={onClose} aria-label="Đóng hộp đối chiếu">
          <CloseIcon />
        </button>
      </header>
      {exportHeld && <p className="warn">Chưa xuất file. Duyệt các họ dưới đây hoặc bấm Hủy, rồi bấm xuất lại.</p>}
      <p className="muted">
        {surnames
          ? 'So với bản gốc trước khi sửa. Chỉ sửa họ: phần tên còn lại vẫn cần tự soát.'
          : 'So với bản gốc trước khi sửa: file cũ cũng có thể gõ sai. Chỗ khác cả chữ cái chưa được chọn sẵn.'}
      </p>
      <div className="scroll">
        <table>
          <tbody>
            <tr className="head">
              <td />
              <td>{surnames ? 'STT' : 'Số, ngày thụ lý'}</td>
              <td>Đọc được</td>
              <td>{surnames ? 'Sửa thành' : 'File cũ'}</td>
              <td>Khác nhau</td>
            </tr>
            {fixes.map((f, i) => (
              <tr key={`${f.origin.file}:${f.origin.section}:${f.origin.table}:${f.origin.row}:${f.col}:${f.start}`}>
                <td>
                  <input
                    type="checkbox"
                    checked={selected[i]}
                    aria-label={`Hồ sơ ${f.caseNo}: sửa ${f.from} thành ${f.to}`}
                    onChange={(e) => setSelected((prev) => prev.with(i, e.target.checked))}
                  />
                </td>
                <td>{f.caseNo}</td>
                <td className="review-diff-before">{f.from}</td>
                <td className="review-diff-after">{f.to}</td>
                <td>{f.marksOnly ? 'Dấu' : 'Chữ cái'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="cell-dialog-actions">
        <button type="button" className="link" onClick={onClose}>
          Hủy
        </button>
        <div className="cell-dialog-btns">
          <button type="button" disabled={!chosen.length} onClick={() => onApply(chosen)}>
            Sửa {chosen.length} chỗ đã chọn
          </button>
        </div>
      </div>
    </div>
  )
}

export function ReferenceDialog(props: ReferenceDialogProps) {
  return (
    <ReviewDialog open onClose={props.onClose}>
      <ReferenceDialogBody {...props} />
    </ReviewDialog>
  )
}
