import { useRef, useState } from 'react'
import { baseName, download } from '../download'
import { ChevronIcon } from '../ui'
import { parseTemplateConfig, type TemplateConfig } from './template'
import { useTemplate } from './useTemplate'

interface CaseTypeDraft {
  code: string
  labelsText: string
}

const splitLines = (text: string) =>
  text
    .split('\n')
    .map((s) => s.trim())
    .filter(Boolean)

const splitLabels = (text: string) =>
  text
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean)

function toDraft(config: TemplateConfig) {
  return {
    name: config.name,
    caseNo: config.columns.caseNo.join('\n'),
    caseType: config.columns.caseType.join('\n'),
    judge: config.columns.judge.join('\n'),
    caseTypes: config.caseTypes.map((ct) => ({ code: ct.code, labelsText: ct.labels.join(', ') })),
  }
}

function TemplateForm({
  initial,
  onSave,
  onReset,
  initialMsg = '',
}: {
  initial: TemplateConfig
  onSave: (next: TemplateConfig) => void
  onReset: () => void
  initialMsg?: string
}) {
  const [name, setName] = useState(() => toDraft(initial).name)
  const [caseNo, setCaseNo] = useState(() => toDraft(initial).caseNo)
  const [caseType, setCaseType] = useState(() => toDraft(initial).caseType)
  const [judge, setJudge] = useState(() => toDraft(initial).judge)
  const [caseTypes, setCaseTypes] = useState<CaseTypeDraft[]>(() => toDraft(initial).caseTypes)
  const [msg, setMsg] = useState(initialMsg)
  const [err, setErr] = useState('')
  const fileInputRef = useRef<HTMLInputElement | null>(null)

  const buildConfig = (): TemplateConfig => {
    const candidate: TemplateConfig = {
      name,
      columns: {
        caseNo: splitLines(caseNo),
        caseType: splitLines(caseType),
        judge: splitLines(judge),
      },
      caseTypes: caseTypes.map((ct) => ({
        code: ct.code,
        labels: splitLabels(ct.labelsText),
      })),
    }
    return parseTemplateConfig(JSON.stringify(candidate))
  }

  const handleSave = () => {
    setErr('')
    setMsg('')
    try {
      const validated = buildConfig()
      onSave(validated)
      setMsg('Đã lưu mẫu báo cáo')
    } catch (e) {
      setErr((e as Error).message)
    }
  }

  const handleReset = () => {
    setErr('')
    onReset()
    setMsg('Đã khôi phục mẫu mặc định')
  }

  const handleExport = () => {
    setErr('')
    setMsg('')
    try {
      const validated = buildConfig()
      const fileStem = baseName(validated.name.trim()).replace(/[\\/:*?"<>|]+/g, '-') || 'mau-bao-cao'
      download(
        new Blob([JSON.stringify(validated, null, 2)], { type: 'application/json;charset=utf-8' }),
        `${fileStem}.json`,
      )
    } catch (e) {
      setErr((e as Error).message)
    }
  }

  const handleImport = async (file: File | undefined) => {
    if (!file) return
    setErr('')
    setMsg('')
    try {
      const text = await file.text()
      const parsed = parseTemplateConfig(text)
      onSave(parsed)
      setMsg('Đã nhập mẫu báo cáo')
    } catch (e) {
      setErr((e as Error).message)
    }
  }

  const updateCaseType = (idx: number, patch: Partial<CaseTypeDraft>) => {
    setCaseTypes((prev) => prev.map((it, i) => (i === idx ? { ...it, ...patch } : it)))
  }

  return (
    <div className="template-body">
      <label className="template-field">
        <span>Tên mẫu</span>
        <input type="text" value={name} onChange={(e) => setName(e.target.value)} />
      </label>
      <div className="template-cols">
        <label className="template-field">
          <span>Từ khóa cột số thụ lý (mỗi dòng một từ khóa)</span>
          <textarea rows={3} value={caseNo} onChange={(e) => setCaseNo(e.target.value)} />
        </label>
        <label className="template-field">
          <span>Từ khóa cột loại án (mỗi dòng một từ khóa)</span>
          <textarea rows={3} value={caseType} onChange={(e) => setCaseType(e.target.value)} />
        </label>
        <label className="template-field">
          <span>Từ khóa cột thẩm phán (mỗi dòng một từ khóa)</span>
          <textarea rows={3} value={judge} onChange={(e) => setJudge(e.target.value)} />
        </label>
      </div>
      <fieldset className="template-types">
        <legend>Bảng mã loại án</legend>
        <p className="muted">Nhãn phân cách bằng dấu phẩy; có thể thêm * ở cuối để khớp tiền tố (vd: hôn nhân*).</p>
        {caseTypes.map((ct, idx) => (
          <div key={idx} className="template-type-row">
            <input
              type="text"
              value={ct.code}
              placeholder="Mã (vd: DS)"
              aria-label={`Mã loại án dòng ${idx + 1}`}
              onChange={(e) => updateCaseType(idx, { code: e.target.value })}
            />
            <input
              type="text"
              value={ct.labelsText}
              placeholder="Các nhãn (vd: ds, dân sự)"
              aria-label={`Nhãn loại án dòng ${idx + 1}`}
              onChange={(e) => updateCaseType(idx, { labelsText: e.target.value })}
            />
            <button
              type="button"
              className="link danger"
              aria-label={`Xóa loại án dòng ${idx + 1}`}
              onClick={() => setCaseTypes((prev) => prev.filter((_, i) => i !== idx))}
            >
              Xóa
            </button>
          </div>
        ))}
        <button type="button" onClick={() => setCaseTypes((prev) => [...prev, { code: '', labelsText: '' }])}>
          Thêm loại án
        </button>
      </fieldset>
      <div className="actions">
        <button type="button" onClick={handleSave}>
          Lưu
        </button>
        <button type="button" onClick={handleReset}>
          Khôi phục mặc định
        </button>
        <button type="button" onClick={handleExport}>
          Xuất mẫu (.json)
        </button>
        <button type="button" onClick={() => fileInputRef.current?.click()}>
          Nhập mẫu
        </button>
        <input
          ref={fileInputRef}
          type="file"
          accept=".json,application/json"
          hidden
          onChange={(e) => {
            const file = e.target.files?.[0]
            e.target.value = ''
            void handleImport(file)
          }}
        />
      </div>
      {msg && (
        <p className="ok" role="status">
          {msg}
        </p>
      )}
      {err && (
        <p className="error" role="alert">
          {err}
        </p>
      )}
    </div>
  )
}

export function TemplateEditor() {
  const { config, notice, save, reset } = useTemplate()
  const configKey = JSON.stringify(config)
  const [flash, setFlash] = useState('')

  return (
    <>
      {notice && (
        <p className="ocr-note" role="status">
          {notice}
        </p>
      )}
      <details className="settings-row template-box">
        <summary>
          <span className="summary-main">
            <span>Mẫu báo cáo</span>
            <span className="muted">{config.name}</span>
          </span>
          <ChevronIcon />
        </summary>
        <TemplateForm
          key={configKey}
          initial={config}
          initialMsg={flash}
          onSave={(next) => {
            setFlash('Đã lưu mẫu báo cáo')
            save(next)
          }}
          onReset={() => {
            setFlash('Đã khôi phục mẫu mặc định')
            reset()
          }}
        />
      </details>
    </>
  )
}
