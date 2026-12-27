import { expect, it } from 'vitest'
import type { Section } from '../docx/parseDocx'
import { fixHeading } from './ocrHeadings'
import { normalizeOcrSections } from './parsePdf'

it('restores the fixed words of a scanned heading in its own capitals', () => {
  expect(fixHeading('TÊN CƠ QUAN, TÔ CHỨC CN PHI HỢP')).toBe('TÊN CƠ QUAN, TỔ CHỨC CẦN PHỐI HỢP')
  expect(fixHeading('Thắm phán được\nphân công')).toBe('Thẩm phán được\nphân công')
  expect(fixHeading('Tình trạng phần hồi / phối hợp')).toBe('Tình trạng phản hồi / phối hợp')
  expect(fixHeading('Họ tên | Cân nặng')).toBe('Họ tên | Cân nặng')
})

const list = (...heading: string[]): Section => ({ title: 'A', tables: [[heading, ['1', 'KVI0', '7 ngày 1/2/2026']]], confs: [[heading.map(() => ({ conf: 50, src: [] }))]] })
const headings = (...lists: Section[]) => {
  normalizeOcrSections(lists)
  return lists.map((s) => s.tables[0][0].join('|'))
}

it('takes the usual reading of a heading printed above many lists', () => {
  const rest = ['Thẩm phán được phân công', 'Vụ việc / đương sự', 'Tên cơ quan', 'Nhóm vướng mắc']
  const good = () => list('STT', 'Khu vực', 'Số / ngày thụ lý', ...rest)
  expect(headings(good(), good(), good(), list('STT', 'Khu vục', 'Số / gàày thụ', ...rest))[3]).toBe(['STT', 'Khu vực', 'Số / ngày thụ lý', ...rest].join('|'))
  // another year or another list is not a misreading
  expect(headings(good(), good(), good(), list('STT', 'Khu vực', 'Ngày xét xử', ...rest))[3]).toContain('Ngày xét xử')
  const clear = list('STT', 'Khu vực', 'Số / ngày thụ án', ...rest)
  clear.confs![0][0][2]!.conf = 95
  expect(headings(good(), good(), good(), clear)[3]).toContain('Số / ngày thụ án')
  const year = (y: string) => list('STT', 'Khu vực', `Số án năm ${y}`)
  expect(headings(year('2025'), year('2025'), year('2025'), year('2026'))[3]).toBe('STT|Khu vực|Số án năm 2026')
})

it('accepts headings with rows of other widths', () => {
  const ragged = (...second: string[]): Section => ({ title: 'A', tables: [[['STT', 'Số thụ lý'], second, ['1', '9901/2026/TLST-DS']]] })
  expect(headings(ragged('A'), ragged('A'), ragged('A'), ragged('A', 'X'))).toHaveLength(4)
})

it('reads KVII as area 11 only next to areas written with digits', () => {
  const codes = (...values: string[]) => {
    const s: Section = { title: 'A', tables: [[['STT', 'Khu vực'], ...values.map((v, i) => [String(i + 1), v])]] }
    normalizeOcrSections([s])
    return s.tables[0].slice(1).map((r) => r[1])
  }
  expect(codes('KV10', 'KVII', 'KV1I', 'KVI10', 'kKVI0', 'KVJ0', 'KV16')).toEqual(['KV10', 'KV11', 'KV11', 'KV10', 'KV10', 'KV10', 'KV16'])
  const roman: Section = { title: 'A', tables: [[['STT', 'Khu vực', 'Ghi chú'], ['1', 'KV10', 'KVII']]] }
  normalizeOcrSections([roman])
  expect(roman.tables[0][1]).toEqual(['1', 'KV10', 'KVII'])
  expect(codes('KVI', 'KVII')).toEqual(['KVI', 'KVII'])
  expect(codes('đường dây KV110', 'kV10')).toEqual(['đường dây KV110', 'kV10'])
})
