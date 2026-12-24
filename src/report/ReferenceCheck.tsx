import { useRef, useState } from 'react'
import { readReportXlsx } from '../excel/reportXlsx'
import { readDocument } from '../extract'
import type { SourceFile } from '../merge/merge'
import { ReferenceDialog } from './CorrectionDialog'
import { findReferenceFixes, type ReferenceFix } from './referenceNames'
import { useTemplate } from './useTemplate'

/** Pick an earlier typed file and review the names that the scan spells differently. */
export function ReferenceCheck({ files, onApply }: { files: SourceFile[]; onApply: (fixes: ReferenceFix[]) => void }) {
  const { template } = useTemplate()
  const [busy, setBusy] = useState(false)
  const [msg, setMsg] = useState('')
  const [err, setErr] = useState('')
  const [fixes, setFixes] = useState<ReferenceFix[] | null>(null)
  const inputRef = useRef<HTMLInputElement | null>(null)
  const buttonRef = useRef<HTMLButtonElement | null>(null)

  const compare = async (picked: File[]) => {
    if (!picked.length) return
    setBusy(true)
    setMsg('')
    setErr('')
    try {
      const refs: SourceFile[] = []
      for (const f of picked) {
        const { sections, info } = /\.xlsx$/i.test(f.name) ? await readReportXlsx(await f.arrayBuffer(), template) : await readDocument(f, ['docx'])
        refs.push({ name: f.name, sections, info })
      }
      const found = findReferenceFixes(files, refs, template)
      const summary = `Khớp ${found.matched} / ${found.total} hồ sơ scan theo số và ngày thụ lý`
      if (!found.matched) setMsg('Không có hồ sơ scan nào trùng số và ngày thụ lý với file này.')
      else if (!found.fixes.length) setMsg(`${summary}, không thấy chữ nào khác file cũ.`)
      else {
        setMsg(`${summary}. Hồ sơ không khớp vẫn cần tự soát.`)
        setFixes(found.fixes)
      }
    } catch (e) {
      setErr((e as Error).message)
    } finally {
      setBusy(false)
    }
  }

  const close = () => {
    setFixes(null)
    requestAnimationFrame(() => buttonRef.current?.focus())
  }

  return (
    <div className="review-suggestion-row reference-check">
      <span>
        {msg || 'Có file Word, Excel cũ của các hồ sơ này? Đối chiếu để tìm tên đương sự bị đọc sai dấu.'}
        {err && <span className="error" role="alert"> {err}</span>}
      </span>
      <button ref={buttonRef} type="button" disabled={busy} onClick={() => inputRef.current?.click()}>
        {busy ? 'Đang đối chiếu…' : 'Đối chiếu với file cũ'}
      </button>
      <input
        ref={inputRef}
        type="file"
        accept=".docx,.xlsx"
        multiple
        hidden
        aria-label="File cũ để đối chiếu tên"
        onChange={(e) => {
          const picked = [...(e.target.files ?? [])]
          e.target.value = ''
          void compare(picked)
        }}
      />
      {fixes && (
        <ReferenceDialog
          fixes={fixes}
          onClose={close}
          onApply={(selected) => {
            onApply(selected)
            close()
          }}
        />
      )}
    </div>
  )
}
