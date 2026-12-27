import { expect, it } from 'vitest'
import { comparePeriods } from '../compare/periods'
import { sheetsToReportSections } from '../excel/reportXlsx'
import { groupFiles } from '../merge/merge'
import { buildReport } from './report'
import { caseTypeCode, compileTemplate, COURT_CONFIG, detectRoles, parseTemplateConfig } from './template'

it('uses custom columns and literal labels throughout the report pipeline', () => {
  const config = {
    name: 'Mẫu',
    columns: { caseNo: ['MÃ'], caseType: ['Nhóm'], judge: ['Người'] },
    caseTypes: [{ code: 'X', labels: ['a.b', '(c)+*'] }],
  }
  const template = compileTemplate(parseTemplateConfig(JSON.stringify(config)))
  expect(caseTypeCode('axb', template)).toBe('axb')
  expect(caseTypeCode('A.B', template)).toBe('X')
  const sections = sheetsToReportSections([{ title: 'A', tables: [[
    ['STT', 'Mã', 'Nhóm', 'Người', 'Thẩm phán (theo báo cáo)', 'Đơn vị'],
    ['1', '123', '(C)+abc', '', 'Z', ''],
  ]] }], template)
  const { groups } = groupFiles([{ name: 'test', sections }])
  const view = { judges: [], years: [], caseTypes: [], sort: 'original' as const, infoCols: false }
  expect(buildReport(groups, view, template).options).toMatchObject({ judges: ['Z'], caseTypes: ['X'] })
  expect(comparePeriods(groups, groups, template).kept).toBe(1)
  expect(parseTemplateConfig(JSON.stringify(COURT_CONFIG))).toEqual(COURT_CONFIG)
})

it('does not take the court that accepted a case for its number', () => {
  expect(detectRoles([['STT', 'TÒA ÁN THỤ LÝ/\nBAN HÀNH', 'SỐ BẢN ÁN', 'BỊ CÁO']]).caseNo).not.toBe(1)
  expect(detectRoles([['STT', 'Tòa án thụ lý', 'Số thụ lý']]).caseNo).toBe(2)
  expect(detectRoles([['STT', 'Tòa án, số thụ lý']]).caseNo).toBe(1)
  expect(detectRoles([['STT', 'Tòa án thụ lý sơ thẩm', 'Thụ lý phúc thẩm']]).caseNo).toBe(2)
  expect(detectRoles([['STT', 'Thụ lý']]).caseNo).toBe(1)
})

it.each(['{', 'null', '[]', ...[
  { name: ' ' }, { columns: { ...COURT_CONFIG.columns, judge: [2] } },
  { caseTypes: [null] }, { caseTypes: [{ code: 'X', labels: [false] }] },
  { caseTypes: [{ code: 'X', labels: [] }] }, { extra: true },
].map((patch) => JSON.stringify({ ...COURT_CONFIG, ...patch }))])('rejects invalid config %#', (json) => {
  expect(() => parseTemplateConfig(json)).toThrow()
})
