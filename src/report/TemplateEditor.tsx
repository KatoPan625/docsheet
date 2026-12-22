import { useRef, useState } from 'react'
import { baseName, download } from '../download'
import { ChevronIcon } from '../ui'
import { parseTemplateConfig, type TemplateConfig } from './template'
import { useTemplate } from './useTemplate'

interface CaseTypeDraft {
  code: string
  labelsText: string
}

interface DeadlineRuleDraft {
  code: string
  amount: string
  unit: 'day' | 'month'
}

const normCode = (s: string) => s.normalize('NFC').trim().toLocaleLowerCase('vi')

const parseNum = (s: string) => (s.trim() === '' ? null : Number(s.trim()))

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
    deadlineRules: (config.deadlines?.rules ?? []).map((r) => ({
      code: r.code,
      amount: String(r.amount),
      unit: r.unit,
    })),
    warnDays: config.deadlines ? String(config.deadlines.warnDays) : '30',
    excludeText: config.deadlines ? config.deadlines.exclude.join('\n') : '',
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
  const [deadlineRules, setDeadlineRules] = useState<DeadlineRuleDraft[]>(() => toDraft(initial).deadlineRules)
  const [warnDays, setWarnDays] = useState(() => toDraft(initial).warnDays)
  const [excludeText, setExcludeText] = useState(() => toDraft(initial).excludeText)
  const [excludeTouched, setExcludeTouched] = useState(() => Boolean(initial.deadlines))
  const [msg, setMsg] = useState(initialMsg)
  const [err, setErr] = useState('')
  const fileInputRef = useRef<HTMLInputElement | null>(null)

  const availableCodes = Array.from(new Set(caseTypes.map((ct) => ct.code.trim()).filter(Boolean)))

  const buildConfig = (): TemplateConfig => {
    const candidate: Record<string, unknown> = {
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
      ...(deadlineRules.length > 0
        ? {
            deadlines: {
              rules: deadlineRules.map((r) => ({
                code: r.code,
                amount: parseNum(r.amount),
                unit: r.unit,
              })),
              warnDays: parseNum(warnDays),
              exclude: splitLines(excludeText),
            },
          }
        : {}),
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

  const updateDeadlineRule = (idx: number, patch: Partial<DeadlineRuleDraft>) => {
    setDeadlineRules((prev) => prev.map((it, i) => (i === idx ? { ...it, ...patch } : it)))
  }

  const addDeadlineRule = () => {
    const used = new Set(deadlineRules.map((r) => normCode(r.code)))
    const nextCode = availableCodes.find((c) => !used.has(normCode(c))) ?? availableCodes[0] ?? ''
    if (deadlineRules.length === 0 && !excludeTouched && !excludeText.trim()) {
      setExcludeText('tạm đình chỉ')
    }
    setDeadlineRules((prev) => [...prev, { code: nextCode, amount: '', unit: 'day' }])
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
      <fieldset className="template-types template-deadlines">
        <legend>Hạn xử lý</legend>
        <p className="muted">Tính từ ngày thụ lý. Hãy nhập thời hạn theo quy định đơn vị bạn áp dụng.</p>
        {deadlineRules.map((rule, idx) => {
          const codeOptions =
            rule.code && !availableCodes.includes(rule.code) ? [...availableCodes, rule.code] : availableCodes
          return (
            <div key={idx} className="template-deadline-row">
              <select
                value={rule.code}
                aria-label={`Mã loại án thời hạn dòng ${idx + 1}`}
                onChange={(e) => updateDeadlineRule(idx, { code: e.target.value })}
              >
                {(!rule.code || !availableCodes.length) && <option value="">Chọn mã</option>}
                {codeOptions.map((code) => (
                  <option key={code} value={code}>
                    {code}
                  </option>
                ))}
              </select>
              <input
                type="number"
                min={1}
                max={3650}
                step={1}
                value={rule.amount}
                placeholder="Số"
                aria-label={`Số thời hạn dòng ${idx + 1}`}
                onChange={(e) => updateDeadlineRule(idx, { amount: e.target.value })}
              />
              <select
                value={rule.unit}
                aria-label={`Đơn vị thời hạn dòng ${idx + 1}`}
                onChange={(e) => updateDeadlineRule(idx, { unit: e.target.value as 'day' | 'month' })}
              >
                <option value="day">ngày</option>
                <option value="month">tháng</option>
              </select>
              <button
                type="button"
                className="link danger"
                aria-label={`Xóa thời hạn dòng ${idx + 1}`}
                onClick={() => setDeadlineRules((prev) => prev.filter((_, i) => i !== idx))}
              >
                Xóa
              </button>
            </div>
          )
        })}
        <button type="button" onClick={addDeadlineRule}>
          Thêm thời hạn
        </button>
        <div className="template-deadline-opts">
          <label className="template-field">
            <span>Cảnh báo trước (ngày)</span>
            <input
              type="number"
              min={0}
              max={365}
              step={1}
              value={warnDays}
              onChange={(e) => setWarnDays(e.target.value)}
            />
          </label>
          <label className="template-field">
            <span>Không tính với mục có chữ (mỗi dòng một cụm)</span>
            <textarea
              rows={2}
              value={excludeText}
              placeholder="Ví dụ: tạm đình chỉ"
              onChange={(e) => {
                setExcludeTouched(true)
                setExcludeText(e.target.value)
              }}
            />
          </label>
        </div>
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
