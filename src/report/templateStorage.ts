import { COURT_CONFIG, parseTemplateConfig, type TemplateConfig } from './template'

export const STORAGE_KEY = 'docsheet.template.v1'
export const CORRUPT_NOTICE = 'Dữ liệu mẫu báo cáo đã lưu bị hỏng — đã khôi phục về mẫu mặc định.'

export function loadTemplateConfig(storage?: Storage): { config: TemplateConfig; notice: string } {
  let target = storage
  if (!target) {
    try {
      target = typeof localStorage !== 'undefined' ? localStorage : undefined
    } catch {
      return { config: COURT_CONFIG, notice: '' }
    }
  }
  if (!target) return { config: COURT_CONFIG, notice: '' }
  try {
    const raw = target.getItem(STORAGE_KEY)
    if (!raw) return { config: COURT_CONFIG, notice: '' }
    return { config: parseTemplateConfig(raw), notice: '' }
  } catch {
    return { config: COURT_CONFIG, notice: CORRUPT_NOTICE }
  }
}

export function saveTemplateConfig(config: TemplateConfig, storage?: Storage): TemplateConfig {
  const validated = parseTemplateConfig(JSON.stringify(config))
  let target = storage
  if (!target) {
    try {
      target = typeof localStorage !== 'undefined' ? localStorage : undefined
    } catch {
      return validated
    }
  }
  try {
    target?.setItem(STORAGE_KEY, JSON.stringify(validated))
  } catch {
    // ignore storage quota/privacy failures; keep validated config in memory
  }
  return validated
}

export function removeStoredTemplate() {
  try {
    if (typeof localStorage !== 'undefined') localStorage.removeItem(STORAGE_KEY)
  } catch {
    // ignore storage failures
  }
}
