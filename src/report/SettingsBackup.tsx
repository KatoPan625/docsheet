import { useRef, useState } from 'react'
import { download } from '../download'
import { ChevronIcon } from '../ui'
import { mergeLists, parseSettings, settingsToJson } from './settingsFile'
import { COURT_CONFIG } from './template'
import { useTemplate } from './useTemplate'

/** Settings row: carry the template, judge names and remembered corrections to another computer. */
export function SettingsBackup() {
  const { config, save } = useTemplate()
  const [msg, setMsg] = useState('')
  const [err, setErr] = useState('')
  const inputRef = useRef<HTMLInputElement | null>(null)

  const handleImport = async (file?: File) => {
    if (!file) return
    setMsg('')
    setErr('')
    try {
      const next = parseSettings(await file.text())
      const current = JSON.stringify(config)
      const sameTemplate = JSON.stringify(next.template) === current
      const replace = !sameTemplate && (current === JSON.stringify(COURT_CONFIG) ||
        window.confirm(`Thay mẫu báo cáo “${config.name}” trên máy này bằng mẫu “${next.template.name}” trong file?\n\nChọn Hủy để giữ mẫu hiện tại. Tên thẩm phán và lỗi đã nhớ vẫn được thêm vào.`))
      const added = mergeLists(next)
      if (replace) save(next.template)
      setMsg(`Đã thêm ${added.judges} tên thẩm phán, ${added.corrections} lỗi đã nhớ. ${replace ? `Đã dùng mẫu báo cáo “${next.template.name}”.` : 'Mẫu báo cáo giữ nguyên.'}`)
    } catch (e) {
      setErr(e instanceof DOMException ? 'Trình duyệt không cho lưu cài đặt trên máy này' : (e as Error).message)
    }
  }

  return (
    <details className="settings-row">
      <summary>
        <span className="summary-main">
          <span>Chuyển cài đặt sang máy khác</span>
        </span>
        <ChevronIcon />
      </summary>
      <div className="template-body">
        <p className="muted">File gồm mẫu báo cáo, tên thẩm phán và lỗi đã nhớ, không có hồ sơ nào. Mở file này ở DocSheet trên máy kia bằng nút Nhập cài đặt.</p>
        <div className="actions">
          <button
            type="button"
            onClick={() => download(new Blob([settingsToJson(config)], { type: 'application/json' }), 'Cài đặt DocSheet.json')}
          >
            Xuất cài đặt
          </button>
          <button type="button" onClick={() => inputRef.current?.click()}>
            Nhập cài đặt
          </button>
          <input
            ref={inputRef}
            type="file"
            accept=".json,application/json"
            aria-label="File cài đặt DocSheet"
            hidden
            onChange={(e) => {
              const file = e.target.files?.[0]
              e.target.value = ''
              void handleImport(file)
            }}
          />
        </div>
        {msg && <p className="ok" role="status">{msg}</p>}
        {err && <p className="error" role="alert">{err}</p>}
      </div>
    </details>
  )
}
