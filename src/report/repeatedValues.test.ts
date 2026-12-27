import { expect, it } from 'vitest'
import type { SourceFile } from '../merge/merge'
import { applyRule } from './corrections'
import { findRepeatFixes } from './repeatedValues'

const src = [{ page: 0, x: 0, y: 0, w: 1, h: 1 }]
const scan = (values: string[], conf: number | undefined = 90): SourceFile => ({
  name: 'scan.pdf',
  sections: [{
    title: 'A',
    tables: [[['STT', 'Nhóm'], ...values.map((v, i) => [String(i + 1), v])]],
    confs: [[[], ...values.map(() => [undefined, { conf, src }])]],
  }],
})
const fixes = (usual: string, ...others: string[]) => findRepeatFixes([scan([...Array(6).fill(usual), ...others])]).map((f) => [f.from, f.to, f.marksOnly])

it('suggests the text that the column repeats, one entry per misread spelling', () => {
  const file = scan([...Array(6).fill('Đo đạc/bản vẽ'), 'Do đạc/bán vẽ', 'Do đạc/bán vẽ', 'Đo đạcc/bản vẽ'])
  const found = findRepeatFixes([file])
  expect(found.map((f) => [f.from, f.to, f.marksOnly, f.cells.length])).toEqual([['Do đạc/bán vẽ', 'Đo đạc/bản vẽ', true, 2], ['Đo đạcc/bản vẽ', 'Đo đạc/bản vẽ', false, 1]])
  const next = applyRule([file], found.flatMap((f) => f.cells))
  expect(next[0].sections[0].tables[0].slice(7).map((r) => r[1])).toEqual(['Đo đạc/bản vẽ', 'Đo đạc/bản vẽ', 'Đo đạc/bản vẽ'])
  expect(findRepeatFixes(next)).toEqual([])
})

it('leaves numbers, capitals, other values, common values and decided cells', () => {
  expect(fixes('KV10', 'KV16', 'KV11')).toEqual([])
  expect(fixes('Chi nhánh số 8', 'Chi nhánh số 9')).toEqual([])
  expect(fixes('UBND phường Mẫu', 'UBND Phường Mẫu')).toEqual([])
  expect(fixes('UBND phường Mẫu', 'UBND Phương Mẫu')).toEqual([['UBND Phương Mẫu', 'UBND Phường Mẫu', true]])
  expect(fixes('Xã Bình Mẫu', 'Xã Vĩnh Lộc')).toEqual([])
  expect(fixes('Lê Văn Hùng', 'Lê Văn Hưng', 'Lê Văn Hưng', 'Lê Văn Hưng')).toEqual([])
  const people = scan([...Array(6).fill('Nguyễn Văn Hòa'), 'Nguyễn Văn Hóa'])
  people.sections[0].tables[0][0][1] = 'Đương sự'
  expect(findRepeatFixes([people]).map((f) => f.person)).toEqual([true])
  const edited = scan([...Array(6).fill('Đo đạc/bản vẽ'), 'Do đạc/bán vẽ'])
  edited.sections[0].confs![0][7] = [undefined, { src }]
  expect(findRepeatFixes([edited])).toEqual([])
})
