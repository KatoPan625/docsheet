import { expect, it } from 'vitest'
import { groupFiles } from '../merge/merge'
import { buildReport, deadlineOf, type View } from './report'
import { compileTemplate, COURT_CONFIG, parseTemplateConfig } from './template'

const rule = { code: 'DS', amount: 1, unit: 'month' as const }
const deadlines = { rules: [rule, { code: 'HS', amount: 2, unit: 'day' as const }], warnDays: 2, exclude: ['tạm'] }
const parse = (value: unknown) => parseTemplateConfig(JSON.stringify({ ...COURT_CONFIG, deadlines: value }))
const template = compileTemplate(parse(deadlines))
const view: View = { judges: [], years: [], caseTypes: [], sort: 'original', infoCols: false, asOf: '2024-02-29' }
const header = ['STT', 'Số thụ lý', 'Loại án']
const { groups } = groupFiles([{ name: 'Mẫu', sections: [
  { title: 'Đang xử lý', tables: [[header,
    ['1', '1 ngày 31/01/2024', 'Dân sự'], ['2', '26/02/2024', 'HS'],
    ['3', '29/02/2024', 'HS'], ['4', '01/03/2024', 'HS'],
  ]] },
  { title: 'Hồ sơ TẠM dừng', tables: [[header, ['1', '12/01/2024', 'DS']]] },
] }])

it('clamps to month end and skips incomplete or impossible dates', () => {
  const due = (s: string) => deadlineOf(s, 'DS', template, '2024-02-29')
  expect(due('31/01/2023')?.due).toBe('28/02/2023')
  expect(due('31/01/2024')).toEqual({ due: '29/02/2024', daysLeft: 0 })
  for (const s of ['31/02/2024', '29/02/2023', '12/2024/TL', 'ngày 1/2']) expect(due(s)).toBeUndefined()
})

it('marks only visible cases, including the warning boundary and due date', () => {
  const report = buildReport(groups, view, template)
  expect(report.deadlines).toEqual({ overdue: 1, soon: 2 })
  const messages = ['Hết hạn hôm nay (29/02/2024)', 'Quá hạn 1 ngày (hạn 28/02/2024)', 'Còn 2 ngày đến hạn (02/03/2024)']
  expect(report.issues.map(i => i.msg)).toEqual(messages)
  expect(report.sheets[0].marks).toEqual(messages.map((msg, i) => ({ row: i + 3, col: 1, level: i === 1 ? 'error' : 'warn', msg })))
  expect(buildReport(groups, { ...view, caseTypes: ['DS'] }, template).deadlines).toEqual({ overdue: 0, soon: 1 })
})

it('matches exclude phrases across NFC and NFD normalization', () => {
  const nfdTitle = 'Hồ sơ tạm đình chỉ'.normalize('NFD')
  const nfcExclude = compileTemplate(parse({ rules: [rule], warnDays: 2, exclude: ['tạm đình chỉ'] }))
  const { groups: nfdGroups } = groupFiles([{ name: 'Mẫu', sections: [
    { title: nfdTitle, tables: [[header, ['1', '12/01/2024', 'DS']]] },
  ] }])
  const res1 = buildReport(nfdGroups, view, nfcExclude)
  expect(res1.deadlines).toEqual({ overdue: 0, soon: 0 })
  expect(res1.issues).toEqual([])

  const nfdExclude = compileTemplate(parse({ rules: [rule], warnDays: 2, exclude: ['tạm đình chỉ'.normalize('NFD')] }))
  const { groups: nfcGroups } = groupFiles([{ name: 'Mẫu', sections: [
    { title: 'Hồ sơ TẠM ĐÌNH CHỈ', tables: [[header, ['1', '12/01/2024', 'DS']]] },
  ] }])
  const res2 = buildReport(nfcGroups, view, nfdExclude)
  expect(res2.deadlines).toEqual({ overdue: 0, soon: 0 })
  expect(res2.issues).toEqual([])
})

it('keeps old templates and empty rules equivalent', () => {
  expect(parse(undefined)).toStrictEqual(COURT_CONFIG)
  const original = buildReport(groups, view)
  expect(original.issues).toEqual([])
  expect(original.deadlines).toEqual({ overdue: 0, soon: 0 })
  expect(buildReport(groups, view, compileTemplate(parse({ ...deadlines, rules: [] })))).toEqual(original)
})

it.each([
  null, {}, { ...deadlines, extra: true }, { ...deadlines, exclude: [1] },
  ...[-1, 366, 1.5, '2'].map(warnDays => ({ ...deadlines, warnDays })),
  { ...deadlines, rules: [rule, { ...rule, code: ' ds ' }] },
  ...[{ code: ' ' }, { unit: 'year' }, { amount: 0 }, { amount: 3651 }, { amount: 1.2 }]
    .map(patch => ({ ...deadlines, rules: [{ ...rule, ...patch }] })),
])('rejects invalid deadlines %#', value => {
  expect(() => parse(value)).toThrow()
})

it('takes the date from a separate acceptance-date column', () => {
  const { groups } = groupFiles([{ name: 'Mẫu', sections: [{ title: 'Danh sách', tables: [[
    ['STT', 'SỐ THỤ LÝ', 'NGÀY\nTHỤ LÝ', 'Loại án'], ['1', '7/2024/TLST-DS', '28/01/2024', 'DS'],
  ]] }] }])
  const report = buildReport(groups, view, template)
  expect(report.deadlines).toEqual({ overdue: 1, soon: 0 })
  expect(report.sheets[0].marks).toMatchObject([{ col: 1, msg: 'Quá hạn 1 ngày (hạn 28/02/2024)' }])
})
