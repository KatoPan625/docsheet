import { useState } from 'react'
import { ChevronIcon } from '../ui'
import { parseJudgeNames, saveJudgeNames } from './judgeNames'
import { useJudgeNames } from './useJudgeNames'

function JudgeForm({ saved, inFiles }: { saved: string[]; inFiles: string[] }) {
  const [text, setText] = useState(() => saved.join('\n'))
  const [msg, setMsg] = useState('')
  const [err, setErr] = useState('')
  const [seen, setSeen] = useState(saved)
  if (seen !== saved) {
    // the list changed elsewhere (settings import, another tab): keep what is being typed
    setSeen(saved)
    setText(text === seen.join('\n') ? saved.join('\n') : parseJudgeNames([text, ...saved].join('\n')).join('\n'))
  }
  const names = parseJudgeNames(text)
  const merged = parseJudgeNames([...names, ...inFiles].join('\n'))
  const skipped = text.split('\n').filter((l) => l.trim() && !parseJudgeNames(l).length)

  const save = () => {
    setMsg('')
    setErr('')
    try {
      saveJudgeNames(names)
      setText(names.join('\n'))
      setMsg(names.length ? `Đã lưu ${names.length} tên` : 'Đã xóa danh sách')
    } catch {
      setErr('Trình duyệt không cho lưu danh sách trên máy này')
    }
  }

  return (
    <div className="template-body">
      <label className="template-field">
        <span>Mỗi dòng một họ tên. Khi đọc bản scan, tên gần giống sẽ được gợi ý sửa để bạn duyệt.</span>
        <textarea rows={6} value={text} onChange={(e) => { setText(e.target.value); setMsg('') }} />
      </label>
      {skipped.length > 0 && <p className="warn">Không phải họ tên đầy đủ, sẽ bỏ khi lưu: {skipped.join('; ')}</p>}
      <div className="actions">
        <button type="button" onClick={save}>
          Lưu
        </button>
        {merged.length > names.length && (
          <button type="button" onClick={() => { setText(merged.join('\n')); setMsg('') }}>
            Thêm {merged.length - names.length} tên từ file đang mở
          </button>
        )}
      </div>
      {msg && <p className="ok" role="status">{msg}</p>}
      {err && <p className="error" role="alert">{err}</p>}
    </div>
  )
}

/** Settings row: the office's judge names, kept in this browser. */
export function JudgeList({ inFiles }: { inFiles: string[] }) {
  const saved = useJudgeNames()
  return (
    <details className="settings-row">
      <summary>
        <span className="summary-main">
          <span>Tên thẩm phán</span>
          <span className="muted">{saved.length || 'Chưa có'}</span>
        </span>
        <ChevronIcon />
      </summary>
      <JudgeForm saved={saved} inFiles={inFiles} />
    </details>
  )
}
