import { loadRememberedRules, parseRememberedRules, saveRememberedRules, type CorrectionRule } from './corrections'
import { loadJudgeText, parseJudgeNames, saveJudgeNames } from './judgeNames'
import { parseTemplateConfig, type TemplateConfig } from './template'

const KIND = 'docsheet-settings'
const MAX_CHARS = 1_000_000

export interface Settings {
  template: TemplateConfig
  judges: string[]
  corrections: CorrectionRule[]
}

export const settingsToJson = (template: TemplateConfig) =>
  JSON.stringify({ kind: KIND, version: 1, template, judges: parseJudgeNames(loadJudgeText()), corrections: loadRememberedRules() }, null, 2)

/** Throws a message for the user when the file is not a settings file or its template is broken. */
export function parseSettings(json: string): Settings {
  if (json.length > MAX_CHARS) throw new Error('File quá lớn, không phải file cài đặt DocSheet')
  let value: Record<string, unknown> | null = null
  try {
    value = JSON.parse(json)
  } catch {
    // told below
  }
  if (typeof value !== 'object' || value?.kind !== KIND) throw new Error('Đây không phải file cài đặt DocSheet')
  if (value.version !== 1) throw new Error('File cài đặt này được lưu từ bản DocSheet mới hơn. Hãy tải lại trang rồi thử lại')
  const judges = Array.isArray(value.judges) ? value.judges.filter((n) => typeof n === 'string') : []
  return {
    template: parseTemplateConfig(JSON.stringify(value.template ?? null)),
    judges: parseJudgeNames(judges.join('\n')),
    corrections: parseRememberedRules(JSON.stringify(value.corrections ?? [])),
  }
}

/** Add names and corrections to the ones on this computer; its own corrections win. Throws when the browser cannot store them. */
export function mergeLists({ judges, corrections }: Settings): { judges: number; corrections: number } {
  const names = parseJudgeNames(loadJudgeText())
  const rules = loadRememberedRules()
  const nextNames = parseJudgeNames([...names, ...judges].join('\n'))
  saveJudgeNames(nextNames)
  const nextRules = saveRememberedRules([...corrections, ...rules], undefined, true)
  return { judges: nextNames.length - names.length, corrections: nextRules.length - rules.length }
}
