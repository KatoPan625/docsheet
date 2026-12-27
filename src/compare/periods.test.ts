import { expect, it } from 'vitest'
import { comparePeriods, periodSheets } from './periods'

const group = (title: string, ...numbers: string[]) => ({
  title, header: [['STT', 'Số thụ lý', 'Loại án']],
  rows: numbers.map((n, row) => ({ origin: { file: 0, section: 0, table: 0, row: row + 1 }, cells: ['1', n, 'Dân sự'], file: 'X', info: { judge: 'A' } })),
})

it('compares sets of sections per case regardless of date, order and duplicates', () => {
  const result = comparePeriods(
    [group('A đến ngày 1/2/2025', '1-DS', '2', '3', ''), group('B', '1-DS', '2')],
    [group('B', '1 ds', '2', '2'), group('A đến ngày 15/12/2026', '1 ds', '4')],
  )
  expect(result.kept).toBe(1)
  expect(result.added.map((e) => e.caseNo)).toEqual(['4'])
  expect(result.removed.map((e) => e.caseNo)).toEqual(['3'])
  expect(result.moved).toMatchObject([{ caseNo: '2', before: 'A đến ngày 1/2/2025\nB', after: 'B' }])
  expect(result.noCaseNo).toMatchObject([{ period: 'Kỳ trước' }])
  const sheets = periodSheets(result)
  expect(sheets.map((s) => s.name)).toEqual(['Tóm tắt', 'Hồ sơ mới', 'Không còn trong danh sách', 'Chuyển mục', 'Đổi thẩm phán', 'Thiếu số thụ lý'])
  expect(sheets[1].rows[1]).toEqual(['1', '4', 'DS', 'A', 'A đến ngày 15/12/2026', 'X'])
})

it.each(['tháng 12/2026', 'tháng 12 năm 2026', 'quý 4/2026', 'quý IV năm 2026', 'năm 2026'])('ignores %s', (period) => {
  expect(comparePeriods([group('Án', '1')], [group('Án ' + period, '1')]).kept).toBe(1)
})

it('identifies the period missing a case number column', () => {
  expect(() => comparePeriods([group('A')], [{ ...group('B'), header: [['STT']] }])).toThrow(/Kỳ sau.*số thụ lý/)
})

it('does not report moves when each period is one list under its own name', () => {
  const result = comparePeriods([group('Tồn đọng', '1', '2')], [group('Hồ sơ thụ lý', '1', '3')])
  expect([result.kept, result.moved.length, result.added.length, result.removed.length]).toEqual([1, 0, 1, 1])
  expect(result.sameList).toEqual(['Tồn đọng', 'Hồ sơ thụ lý'])
})

it('tells bare numbers of different years apart by their date column', () => {
  const g = (date: string) => ({ title: 'A', header: [['STT', 'SỐ THỤ LÝ', 'NGÀY THỤ LÝ']], rows: [{ origin: { file: 0, section: 0, table: 0, row: 1 }, cells: ['1', '45', date], file: 'X', info: {} }] })
  expect(comparePeriods([g('05/01/2024')], [g('07/01/2025')])).toMatchObject({ kept: 0, added: [{ caseNo: '45' }], removed: [{ caseNo: '45' }] })
})

it('knows a case whose year a narrow cell cut', () => {
  expect(comparePeriods([group('A', '7/202 6/TLST-DS')], [group('A', '7/2026/TLST-DS')])).toMatchObject({ kept: 1, added: [], removed: [] })
})

const judged = (title: string, file: string, ...rows: [string, string][]) => ({
  title, header: [['STT', 'Số thụ lý', 'THẨM PHÁN']],
  rows: rows.map(([n, judge], row) => ({ origin: { file: 0, section: 0, table: 0, row: row + 1 }, cells: ['1', n, judge], file, info: {} })),
})

it('reports a case handed to another judge inside one list', () => {
  const result = comparePeriods(
    [judged('Án', 'X', ['1', 'Lê Văn Mẫu'], ['2', 'Lê Văn Mẫu'])],
    [judged('Án', 'Y', ['1', 'Thẩm phán  LÊ VĂN MẪU'], ['2', 'Trần Thị Thử'])],
  )
  expect(result).toMatchObject({ kept: 2, moved: [], judgeChanged: [{ caseNo: '2', judgeBefore: 'Lê Văn Mẫu', judgeAfter: 'Trần Thị Thử' }] })
  expect(periodSheets(result)[4].rows[1]).toEqual(['1', '2', '', 'Lê Văn Mẫu', 'Trần Thị Thử', 'Án', 'Y'])
})

it('does not guess a judge change when a period does not name the judge', () => {
  const before = [judged('Án', 'Kỳ 1', ['1', ''], ['2', 'Lê Văn Mẫu; Trần Thị Thử'])]
  const after = [judged('Án', 'Kỳ 2', ['1', 'Lê Văn Mẫu'], ['2', 'Lê Văn Mẫu'])]
  expect(comparePeriods(before, after).judgeChanged).toEqual([])
})
