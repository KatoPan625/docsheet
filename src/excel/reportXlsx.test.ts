import { expect, it } from 'vitest'
import { groupFiles } from '../merge/merge'
import { buildReport } from '../report/report'
import { readReportXlsx, sheetsToReportSections } from './reportXlsx'
import ExcelJS from 'exceljs'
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

const head = ['STT', 'SỐ THỤ LÝ', 'NGÀY\nTHỤ LÝ', 'LOẠI ÁN']
const grouped = [
  ['TÒA ÁN MẪU', 'TÒA ÁN MẪU', '', '', '', ''], ['', '', '', '', '', ''], ['DANH SÁCH MẪU', '', '', '', '', 'x'],
  [...head, '', ''],
  ['     THẨM PHÁN  NGUYỄN VĂN MẪU', '', '', '', '', ''], ['1', '11/2025/TLST-DS', '05/01/2025', 'DS', '', ''], ['2', '12/2025/TLST-DS', '05/01/2025', 'DS', '', ''],
  ['THẨM PHÁN TRẦN THỊ THỬ', '', '', '', '', ''], ['3', '11/2025/TLST-DS', '07/02/2025', 'DS', '', ''],
  ['NGƯỜI LẬP BẢNG', '', '', '', '', ''], ['Lê Văn Giả', '', '', '', '', ''],
]

it('keeps the judge of every case in a hand-made list and compares case numbers, not dates', async () => {
  const sections = sheetsToReportSections([{ title: 'Tồn', tables: [grouped] }])
  expect(sections).toHaveLength(1)
  const { groups } = groupFiles([{ name: 'a.xlsx', sections }])
  expect(groups[0].header).toEqual([[...head, 'THẨM PHÁN']])
  expect(groups[0].rows.map((r) => r.cells.at(-1))).toEqual(['Nguyễn Văn Mẫu', 'Nguyễn Văn Mẫu', 'Trần Thị Thử'])

  const report = buildReport(groups, { judges: [], years: [], caseTypes: [], sort: 'original', infoCols: false, asOf: '2026-01-01' })
  expect(report.options.judges).toEqual(['Nguyễn Văn Mẫu', 'Trần Thị Thử'])
  expect(report.issues.map((i) => i.stt)).toEqual(['1', '3']) // same number; rows 1 and 2 only share a date

  const file = await (await sheetsToXlsx(report.sheets)).arrayBuffer()
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(file)
  const ws = wb.worksheets[0]
  expect(ws.views[0]).toMatchObject({ state: 'frozen', ySplit: 3 })
  expect(ws.autoFilter).toBe('A3:E6')
  expect([ws.getCell('A4').value, ws.getCell('C4').value]).toEqual([1, new Date(Date.UTC(2025, 0, 5))])
  const again = groupFiles([{ name: 'b.xlsx', ...(await readReportXlsx(file)) }])
  expect(again.groups[0].rows.map((r) => r.cells)).toEqual(groups[0].rows.map((r) => r.cells))
})

it('keeps other group titles of a hand-made list as sections', () => {
  const rows = [['A'], ['B'], ['STT', 'Tên'], ['HÌNH SỰ', ''], ['1', 'An'], ['DÂN SỰ', ''], ['2', 'Bình']]
  expect(sheetsToReportSections([{ title: 'X', tables: [rows] }])).toEqual([
    { title: 'HÌNH SỰ', tables: [[['STT', 'Tên'], ['1', 'An']]] },
    { title: 'DÂN SỰ', tables: [[['STT', 'Tên'], ['2', 'Bình']]] },
  ])
})

it('does not count signatures and totals of a hand-made list as cases, and survives odd sheets', () => {
  const J = (n: string) => ['THẨM PHÁN ' + n, '', '', '']
  const rows = [
    ['TÒA ÁN MẪU', '', '', ''], ['DANH SÁCH', '', '', ''], [...head],
    J('LÊ VĂN MẪU'), ['Không có', '', '', ''], J('ĐỖ THỊ THỬ'), ['1', '11/2025/TLST-DS', '05/01/2025', 'DS'], ['', '12/2025/TLST-DS', '06/01/2025', 'DS'],
    ['', '', '', 'Ngày 05 tháng 01 năm 2026'], ['Tổng cộng', '', '', '05'], ['NGƯỜI LẬP', '', '', 'CHÁNH ÁN'],
  ]
  const { groups } = groupFiles([{ name: 'a.xlsx', sections: sheetsToReportSections([{ title: 'Tồn', tables: [rows] }]) }])
  expect(groups).toHaveLength(1)
  expect(groups[0].rows.map((r) => [r.cells[1], r.cells.at(-1)])).toEqual([['11/2025/TLST-DS', 'Đỗ Thị Thử'], ['12/2025/TLST-DS', 'Đỗ Thị Thử']])
  expect(sheetsToReportSections([{ title: 'X', tables: [[['STT'], ['1'], ['2']]] }])).toHaveLength(1)
  const codes = [['Mã', 'Tên'], ['HS', 'Hình sự'], ['TT', 'Tổng hợp'], ['KT', 'Kinh tế']]
  expect(sheetsToReportSections([{ title: 'Mã', tables: [codes] }])[0].tables[0]).toEqual(codes)
})
