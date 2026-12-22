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
  expect(sheets.map((s) => s.name)).toEqual(['Tóm tắt', 'Hồ sơ mới', 'Không còn trong danh sách', 'Chuyển mục', 'Thiếu số thụ lý'])
  expect(sheets[1].rows[1]).toEqual(['1', '4', 'DS', 'A', 'A đến ngày 15/12/2026', 'X'])
})

it.each(['tháng 12/2026', 'tháng 12 năm 2026', 'quý 4/2026', 'quý IV năm 2026', 'năm 2026'])('ignores %s', (period) => {
  expect(comparePeriods([group('Án', '1')], [group('Án ' + period, '1')]).kept).toBe(1)
})

it('identifies the period missing a case number column', () => {
  expect(() => comparePeriods([group('A')], [{ ...group('B'), header: [['STT']] }])).toThrow(/Kỳ sau.*số thụ lý/)
})
