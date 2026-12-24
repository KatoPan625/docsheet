// @vitest-environment happy-dom
import { beforeEach, expect, it } from 'vitest'
import { loadRememberedRules, saveRememberedRules } from './corrections'
import { loadJudgeText, saveJudgeNames } from './judgeNames'
import { mergeLists, parseSettings, settingsToJson } from './settingsFile'
import { COURT_CONFIG } from './template'

beforeEach(() => localStorage.clear())

it('carries the settings to another computer and keeps what is already there', () => {
  saveJudgeNames(['Nguyễn Văn Giả', 'Trần Thị Thử'])
  saveRememberedRules([{ from: 'Hinh sự', to: 'Hình sự' }, { from: 'Dân sư', to: 'Dân sự' }])
  const json = settingsToJson({ ...COURT_CONFIG, name: 'Mẫu thử' })

  localStorage.clear()
  saveJudgeNames(['Lê Văn Mẫu', 'Trần Thị Thử'])
  saveRememberedRules([{ from: 'Dân sư', to: 'Dân sự sơ thẩm' }])
  const settings = parseSettings(json)
  expect(settings.template.name).toBe('Mẫu thử')
  expect(mergeLists(settings)).toEqual({ judges: 1, corrections: 1 })
  expect(loadJudgeText().split('\n')).toEqual(['Lê Văn Mẫu', 'Trần Thị Thử', 'Nguyễn Văn Giả'])
  expect(loadRememberedRules()).toEqual([{ from: 'Hinh sự', to: 'Hình sự' }, { from: 'Dân sư', to: 'Dân sự sơ thẩm' }])
})

it('refuses other files before changing anything', () => {
  for (const bad of ['', 'null', '[]', '{}', JSON.stringify(COURT_CONFIG)]) expect(() => parseSettings(bad)).toThrow('không phải file cài đặt')
  expect(() => parseSettings(JSON.stringify({ kind: 'docsheet-settings', version: 2 }))).toThrow('mới hơn')
  expect(() => parseSettings(JSON.stringify({ kind: 'docsheet-settings', version: 1, template: { name: 'x' } }))).toThrow()
})
