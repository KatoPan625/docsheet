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

it('joins a case written over several rows, and only those rows', () => {
  const top = ['STT', 'Số, ngày thụ lý', 'Đương sự', 'Kết quả', 'THẨM PHÁN']
  const rows = [
    ['TÒA ÁN MẪU', '', '', '', ''], ['DANH SÁCH MẪU', '', '', '', ''], top,
    ['1', '11/2025/TLST-DS', 'Nguyên đơn:', 'Hoãn', 'Nguyễn Văn Mẫu'],
    ['', '', 'Bà Trần Thị Thử', '', ''],
    ['', '', 'Bị đơn: Ông Lê Văn Giả', 'Hoãn', 'Nguyễn Văn Mẫu'],
    ['2', '12/2025/TLST-DS', 'Phạm Mẫu', '', 'Nguyễn Văn Mẫu'],
    ['2', '12/2025/TLST-DS', 'Đỗ Mẫu', '', 'Nguyễn Văn Mẫu'], // merged STT and number: Excel repeats them
    ['', '13/2025/TLST-DS', 'Võ Mẫu', '', 'Nguyễn Văn Mẫu'], // its own number: another case
    ['II. HÌNH SỰ', '', '', '', ''],
    ['1', '14/2025/TLST-HS', 'Hồ Mẫu', '', 'Nguyễn Văn Mẫu'],
    ['', '', 'Người lập bảng', '', ''],
  ]
  const { groups, skipped } = groupFiles([{ name: 'a.xlsx', sections: sheetsToReportSections([{ title: 'Tồn', tables: [rows] }]) }])
  expect(groups.map((g) => g.rows.map((r) => r.cells))).toEqual([
    [
      ['1', '11/2025/TLST-DS', 'Nguyên đơn:\nBà Trần Thị Thử\nBị đơn: Ông Lê Văn Giả', 'Hoãn', 'Nguyễn Văn Mẫu'],
      ['2', '12/2025/TLST-DS', 'Phạm Mẫu\nĐỗ Mẫu', '', 'Nguyễn Văn Mẫu'],
      ['', '13/2025/TLST-DS', 'Võ Mẫu', '', 'Nguyễn Văn Mẫu'],
    ],
    [['1', '14/2025/TLST-HS', 'Hồ Mẫu', '', 'Nguyễn Văn Mẫu']],
  ])
  expect(skipped).toEqual([{ file: 'a.xlsx', title: 'II. HÌNH SỰ', text: 'Người lập bảng' }])
})

it('keeps a table by judge that nobody has filled in yet, not a blank template line', () => {
  const top = ['STT', 'Số thụ lý', 'Thẩm phán']
  const count = (...names: string[]) =>
    groupFiles([{ name: 'a.xlsx', sections: [{ title: 'Theo dõi', tables: [[top, ...names.map((n, i) => [String(i + 1), '', n])]] }] }]).groups[0].rows.length
  expect([count('Nguyễn Văn Mẫu', 'Trần Thị Thử'), count('Nguyễn Văn Mẫu')]).toEqual([2, 0])
})

it('keeps rows with another judge or acceptance date as cases of their own', () => {
  const read = (rows: string[][]) => groupFiles([{ name: 'a.xlsx', sections: sheetsToReportSections([{ title: 'Tồn', tables: [rows] }]) }]).groups.flatMap((g) => g.rows.map((r) => r.cells))
  // a bare number starts again every year
  const byYear = [['1', '7', '12/03/2025', 'Mẫu A', 'Lê Mẫu'], ['', '7', '12/03/2026', 'Mẫu B', 'Võ Thử'], ['2', '8', '13/03/2026', 'Mẫu C', 'Lê Mẫu']]
  expect(read([['STT', 'Số thụ lý', 'Ngày thụ lý', 'Đương sự', 'Thẩm phán'], ...byYear])).toEqual(byYear)
  const noNumber = [['1', '21/2026/TLST-DS', 'Mẫu A', 'Lê Mẫu'], ['', '', 'Mẫu B', 'Võ Thử'], ['2', '22/2026/TLST-DS', 'Mẫu C', 'Lê Mẫu']]
  expect(read([['STT', 'Số thụ lý', 'Đương sự', 'Thẩm phán'], ...noNumber])).toEqual(noNumber)
  for (const [col, a, b] of [['Số TL', '21/2026/TLST-DS', '22/2026/TLST-DS'], ['Loại án', 'DS', 'HS'], ['Ngày', '12/03/2025', '12/03/2026'], ['Ngày xử', '12-3', '15-3']]) {
    const same = [['1', '7', a, 'Mẫu A'], ['', '7', b, 'Mẫu B']]
    expect(read([['STT', 'Số thụ lý', col, 'Đương sự'], ...same])).toEqual(same)
  }
})

it('keeps a row without STT apart unless only its parties differ and no STT is missing', () => {
  const read = (head: string[], rows: string[][]) => sheetsToReportSections([{ title: 'Tồn', tables: [[head, ...rows]] }])[0].tables[0].slice(1)
  for (const [head, rows] of [
    [['STT', 'Số', 'Ngày thụ lý', 'Đương sự'], [['1', '21', '12/3/2026', 'Mẫu A'], ['', '22', '12/3/2026', 'Mẫu B']]],
    [['STT', 'Số thụ lý', 'Năm', 'Đương sự'], [['1', '7', '2025', 'Mẫu A'], ['', '7', '2026', 'Mẫu B']]],
    [['STT', 'Số thụ lý', 'Đương sự', 'Quan hệ tranh chấp'], [['1', '24/2026/TLST-DS', 'Mẫu A', 'Ly hôn'], ['', '', 'Mẫu B', 'Vay tài sản'], ['2', '26/2026/TLST-DS', 'Mẫu C', 'Ly hôn']]],
    [['STT', 'Ngày thụ lý', 'Mã hồ sơ', 'Đương sự'], [['1', '12/01/2026', 'DS-21', 'Mẫu A'], ['1', '12/01/2026', 'DS-22', 'Mẫu B']]],
    [['STT', 'Ngày thụ lý', 'Tên vụ án', 'Nguyên đơn'], [['1', '05/10/2026', 'Ly hôn', 'Mẫu A'], ['1', '05/10/2026', 'Hợp đồng vay', 'Mẫu B'], ['', '05/10/2026', 'Đòi nhà', 'Mẫu C'], ['2', '06/10/2026', 'Chia thừa kế', 'Mẫu D']]],
    [['STT', 'Số vụ án', 'Ngày thụ lý', 'Bị cáo'], [['1', '7', '', 'Mẫu A'], ['1', '8', '', 'Mẫu B']]],
    [['STT', 'Số thụ lý', 'Ngày thụ lý', 'Tên vụ án'], [['1', '', '12/3/2026', 'Ly hôn Mẫu A'], ['1', '', '12/3/2026', 'Vay tài sản Mẫu B']]],
    [['STT', 'Ngày thụ lý', 'TLST', 'Đương sự'], [['1', '12-03-2026', '7', 'Mẫu A'], ['1', '12-03-2026', '8', 'Mẫu B']]],
    [['STT', 'Số TL', 'Ngày TL', 'Tên vụ án'], [['1', '', '12/03/2026', 'Mẫu A'], ['1', '', '12/03/2026', 'Mẫu B']]],
    [['STT', 'Ngày thụ lý', 'Đương sự'], [['1', '12-03-2026', 'Mẫu A'], ['1', '12-03-2026', 'Mẫu B']]],
    [['STT', 'Ngày thụ lý', 'Đương sự'], [['1', '12/3/26', 'Mẫu A'], ['', '12/3/26', 'Mẫu B'], ['3', '13/3/26', 'Mẫu C']]],
    // STT 2 is missing below: it is this row
    [['STT', 'Ngày thụ lý', 'Tên vụ án'], [['1', '12/3/2026', 'Ly hôn Mẫu A'], ['', '12/3/2026', 'Vay tài sản Mẫu B'], ['3', '13/3/2026', 'Thừa kế Mẫu C']]],
    [['STT', 'Số thụ lý', 'Nguyên đơn', 'Bị đơn'], [['1', '24/2026/TLST-DS', 'Mẫu A', 'Mẫu B'], ['', '', 'Mẫu C', 'Mẫu D'], ['3', '26/2026/TLST-DS', 'Mẫu E', '']]],
  ]) expect(read(head as string[], rows as string[][])).toEqual(rows)
  for (const day of ['12/3/26', '12/3/2026'])
    expect(read(['STT', 'Ngày thụ lý', 'Bị cáo'], [['1', day, 'Mẫu A'], ['1', day, 'Mẫu B'], ['2', '13/3/26', 'Mẫu C']])).toEqual([['1', day, 'Mẫu A\nMẫu B'], ['2', '13/3/26', 'Mẫu C']])
  // one more party is not a case, whatever the next STT; every defendant has a year or date of birth
  expect(read(['STT', 'Số thụ lý', 'Nguyên đơn', 'Bị đơn'], [['1', '1/2026/TLST-DS', 'Mẫu A', 'Mẫu B'], ['', '', '', 'Mẫu C'], ['3', '3/2026/TLST-DS', 'Mẫu E', '']])[0]).toEqual(['1', '1/2026/TLST-DS', 'Mẫu A', 'Mẫu B\nMẫu C'])
  for (const [head, a, b] of [['Năm sinh', '1990', '1991'], ['Ngày sinh', '01/02/1990', '03/04/1991'], ['Tội danh', 'Trộm cắp', 'Che giấu']])
    expect(read(['STT', 'Số thụ lý', 'Bị cáo', head], [['1', '21/2026/TLST-HS', 'Mẫu A', a], ['', '', 'Mẫu B', b], ['2', '22/2026/TLST-HS', 'Mẫu C', a]])[0]).toEqual(['1', '21/2026/TLST-HS', 'Mẫu A\nMẫu B', `${a}\n${b}`])
  // each defendant keeps the own sentence, in order
  const sentences = [['1', '32/2026/TLST-HS', 'Mẫu A', '2 năm'], ['', '', 'Mẫu B', '2 năm'], ['', '', 'Mẫu C', ''], ['', '', 'Mẫu D', '3 năm'], ['2', '33/2026/TLST-HS', 'Mẫu E', '']]
  expect(read(['STT', 'Số thụ lý', 'Bị cáo', 'Hình phạt'], sentences)[0]).toEqual(['1', '32/2026/TLST-HS', 'Mẫu A\nMẫu B\nMẫu C\nMẫu D', '2 năm\n2 năm\n\n3 năm'])
  expect(read(['STT', 'Số thụ lý', 'Bị cáo', 'Hình phạt'], [['1', '28', 'Mẫu A', ''], ['', '', 'Mẫu B', '2 năm'], ['2', '29', 'Mẫu C', '']])[0]).toEqual(['1', '28', 'Mẫu A\nMẫu B', '\n2 năm'])
  expect(read(['STT', 'Số thụ lý', 'Bị cáo', 'Mức án'], [['1', '7', 'Mẫu A', '2 năm'], ['1', '7', 'Mẫu B', '2 năm'], ['2', '8', 'Mẫu C', ''], ['2', '8', 'Mẫu D', '3 năm']])).toEqual([['1', '7', 'Mẫu A\nMẫu B', '2 năm\n2 năm'], ['2', '8', 'Mẫu C\nMẫu D', '\n3 năm']])
  // a planned date repeated on each row does not make another case
  expect(read(['STT', 'Ngày thụ lý', 'Đương sự', 'Ngày dự kiến xử'], [['1', '15/6/2026', 'Mẫu A', '15/12/2026'], ['1', '', 'Mẫu B', '15/12/2026']])).toEqual([['1', '15/6/2026', 'Mẫu A\nMẫu B', '15/12/2026']])
  // a sentence of two lines does not push the next one beside another defendant
  expect(read(['STT', 'Số thụ lý', 'Bị cáo', 'Hình phạt'], [['1', '7', 'Mẫu A', '2 năm tù\nPhạt 5 triệu'], ['1', '7', 'Mẫu B', '2 năm']])).toEqual([['1', '7', 'Mẫu A\n\nMẫu B', '2 năm tù\nPhạt 5 triệu\n2 năm']])
  // the last case before a new count still gets its other party
  expect(read(['STT', 'Số thụ lý', 'Nguyên đơn', 'Bị đơn'], [['1', '1/2026/TLST-DS', 'Mẫu A', 'Mẫu B'], ['', '', 'Mẫu C', 'Mẫu D'], ['1', '2/2026/TLST-DS', 'Mẫu E', '']])).toEqual([
    ['1', '1/2026/TLST-DS', 'Mẫu A\nMẫu C', 'Mẫu B\nMẫu D'], ['1', '2/2026/TLST-DS', 'Mẫu E', ''],
  ])
})
