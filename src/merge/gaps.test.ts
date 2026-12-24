import { expect, it } from 'vitest'
import { groupFiles } from './merge'
import { buildReport } from '../report/report'

const head = ['STT', 'Số, ngày thụ lý', 'Đương sự']
const list = (...nums: string[]) => [head, ...nums.map((n, i) => [n, `${i + 1}/2025/TLST-DS`, `Người ${i}`])]
const gaps = (...tables: string[][][]) =>
  groupFiles([{ name: 'a.docx', sections: [{ title: 'Danh sách', tables }] }]).groups
    .flatMap((g) => g.rows).filter((r) => r.gap).map((r) => [r.gap!.from, r.gap!.to])

it('finds a jump in the STT and a list that does not start at 1', () => {
  expect(gaps(list('1', '2', '4', '5'))).toEqual([[2, 4]])
  expect(gaps(list('3', '4'))).toEqual([[0, 3]])
  expect(gaps(list('1', '2', '3'), list('2', '3'))).toEqual([[0, 2]])
})

it('accepts lists that restart, carry on, or repeat a number', () => {
  expect(gaps(list('1', '2'), list('1', '2'), list('3', '4'))).toEqual([])
  expect(gaps(list('1', '2', '2', '3'))).toEqual([])
})

it('does not take a misread or an empty number for a missing case', () => {
  expect(gaps(list('1', '2', '30', '4', '5'))).toEqual([])
  expect(gaps(list('7', '2', '3'))).toEqual([])
  expect(gaps(list('1', '', '3'))).toEqual([])
  expect(gaps(list('1', '', '4'))).toEqual([[2, 4]])
})

it('ignores tables whose first column is not a row number', () => {
  expect(gaps([['Năm', 'Số vụ', 'Ghi chú'], ['2020', '5', 'a'], ['2024', '7', 'b']])).toEqual([])
})

it('warns on the case after the gap', () => {
  const { groups } = groupFiles([{ name: 'a.docx', sections: [{ title: 'Danh sách', tables: [list('1', '2', '4')] }] }])
  const { issues } = buildReport(groups, { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: false })
  const found = issues.filter((i) => i.msg.includes('nhảy từ 2 sang 4'))
  expect(found).toHaveLength(1)
  expect(found[0]).toMatchObject({ level: 'warn', stt: '3', column: 'Số, ngày thụ lý' })
})

it('does not report a header that the scan only read a little differently', () => {
  const tables = [list('1', '2'), [['STT', 'Sô, ngày thu ly', 'Đuơng sự'], ['1', '9/2025/TLST-DS', 'Người X']]]
  const section = (scan: boolean) => ({ title: 'Danh sách', tables, ...(scan && { confs: tables.map((t) => t.map(() => [])) }) })
  expect(groupFiles([{ name: 'a.pdf', sections: [section(true)] }]).warnings).toEqual([])
  expect(groupFiles([{ name: 'a.docx', sections: [section(false)] }]).warnings).toHaveLength(1)
})
