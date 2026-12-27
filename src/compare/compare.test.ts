import { expect, it } from 'vitest'
import { compare, guessHeaderRow, normalizeKey } from './compare'
import { headerMerges, readXlsx, sectionsToSheets, sheetsToXlsx } from '../excel/xlsx'

const A = [
  ['STT', 'Họ tên', 'Ngày sinh'],
  ['1', 'Nguyễn  Văn An ', '01/01/1990'],
  ['2', 'Trần Bình', '02/02/1991'],
  ['3', 'Trần Bình', '02/02/1991'],
  ['', '', ''],
]
const B = [
  ['Họ và tên', 'Đơn vị'],
  ['nguyễn văn an', 'P1'],
  ['Lê Cường', 'P2'],
]

it('finds missing people both ways, ignoring case/spaces, and duplicates', () => {
  const r = compare({ table: A, headerRow: 0, keyCols: [1] }, { table: B, headerRow: 0, keyCols: [0] })
  expect(r.onlyA.map((x) => x[1])).toEqual(['Trần Bình', 'Trần Bình'])
  expect(r.onlyB.map((x) => x[0])).toEqual(['Lê Cường'])
  expect(r.dupA).toHaveLength(2)
  expect(r.matched).toBe(1)
  expect(r.matchedA.map((x) => x[1])).toEqual(['Nguyễn  Văn An '])
})

it('strips Vietnamese accents only when asked', () => {
  expect(normalizeKey('Đặng  Thị Ánh')).toBe('đặng thị ánh')
  expect(normalizeKey('Đặng Thị Ánh', true)).toBe('dang thi anh')
  // NFD input (common when copied from some sources) equals NFC
  expect(normalizeKey('Ánh'.normalize('NFD'))).toBe(normalizeKey('Ánh'))
})

it('rejects mismatched key column counts', () => {
  expect(() =>
    compare({ table: A, headerRow: 0, keyCols: [1, 2] }, { table: B, headerRow: 0, keyCols: [0] }),
  ).toThrow()
})

it('xlsx round-trips sheets with section names', async () => {
  const sheets = sectionsToSheets([
    { title: 'I. Hình sự', tables: [A.slice(0, 2), B] },
    { title: 'II. Hành chính', tables: [B] },
  ])
  expect(sheets[0].headerRows).toEqual([2, 5]) // header of table 1 and table 2 (row 0 = title)
  const blob = await sheetsToXlsx(sheets)
  const back = await readXlsx(await blob.arrayBuffer())
  expect(back.map((s) => s.title)).toEqual(['1. Hình sự', '2. Hành chính'])
  const t = back[1].tables[0]
  expect(t[0][0]).toBe('II. Hành chính')
  expect(guessHeaderRow(t)).toBe(2)
  expect(t.slice(2)).toEqual(B)
})

it('2-line header: header rows detected and Word merges rebuilt', () => {
  const t = [
    ['STT', 'Tên', 'Trường hợp đã ra QĐ', '', 'THẨM PHÁN'],
    ['', '', 'ngày ban hành', 'dự kiến', ''],
    ['1', 'a', 'x', 'y', 'An'],
  ]
  const [s] = sectionsToSheets([{ title: 'M', tables: [t] }])
  expect(s.headerRows).toEqual([2, 3])
  expect(headerMerges(s)).toEqual([
    { r0: 2, c0: 0, r1: 3, c1: 0 }, // STT down
    { r0: 2, c0: 1, r1: 3, c1: 1 }, // Tên down
    { r0: 2, c0: 2, r1: 2, c1: 3 }, // "Trường hợp…" across its 2 sub-columns
    { r0: 2, c0: 4, r1: 3, c1: 4 }, // THẨM PHÁN down
  ])
})

it('does not take cases without STT for header lines', () => {
  const t = [['STT', 'Số thụ lý', 'THẨM PHÁN'], ['', '21/2026/TLST-DS', 'Mẫu A'], ['', '22/2026/TLST-DS', 'Mẫu A'], ['3', '23/2026/TLST-DS', 'Mẫu B']]
  const [s] = sectionsToSheets([{ title: 'M', tables: [t] }])
  expect(s.headerRows).toEqual([2])
  expect(headerMerges(s)).toEqual([])
})

it('starts at the STT row below a merged letterhead', () => {
  expect(guessHeaderRow([['TÒA ÁN MẪU', 'TÒA ÁN MẪU'], ['', ''], ['STT', 'Tên'], ['1', 'An']])).toBe(2)
  expect(guessHeaderRow([['Danh sách', ''], ['Tên', 'Tuổi'], ['An', '30']])).toBe(1)
})
