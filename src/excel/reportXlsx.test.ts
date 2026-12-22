import { expect, it } from 'vitest'
import { groupFiles } from '../merge/merge'
import { buildReport } from '../report/report'
import { readReportXlsx, sheetsToReportSections } from './reportXlsx'
import { sheetsToXlsx } from './xlsx'

it.each([true, false])('round trips report headers and cases with infoCols=%s', async (infoCols) => {
  const header = [['STT', 'Số thụ lý', 'THẨM PHÁN', 'Ghi chú', ''], ['', '', '', 'A', 'B']]
  const groups = ['Nhóm A', 'Nhóm B'].map((name) => ({
    title: name + ' có tên đầy đủ dài hơn giới hạn tên sheet',
    header,
    rows: ['', 'B'].map((judge, i) => ({
      origin: { file: 0, section: 0, table: 0, row: i + 2 },
      cells: [String(i + 1), '9' + i, judge, 'x', 'y'], file: 'test', info: { judge: 'A' },
    })),
  }))
  const report = buildReport(groups, { judges: [], years: [], caseTypes: [], sort: 'original', infoCols })
  const file = await sheetsToXlsx(report.sheets)
  const doc = await readReportXlsx(await file.arrayBuffer())
  const result = groupFiles([{ name: 'test.xlsx', ...doc }])
  expect(result.groups).toHaveLength(2)
  result.groups.forEach((g, i) => {
    expect(g.title).toBe(groups[i].title)
    expect(g.header).toEqual(header)
    expect(g.rows.map((r) => r.cells)).toEqual([['1', '90', infoCols ? 'A' : '', 'x', 'y'], ['2', '91', 'B', 'x', 'y']])
  })
})

it('keeps ordinary sheet names and reads repeated merged titles', () => {
  const table = [['STT', 'Tên'], ['1', 'A']]
  expect(sheetsToReportSections([
    { title: 'X', tables: [[[], ['Tên bảng'], ...table]] },
    { title: 'Y', tables: [[['Mục', 'Mục'], [], ...table]] },
  ])).toEqual([{ title: 'X', tables: [table] }, { title: 'Mục', tables: [table] }])
})
