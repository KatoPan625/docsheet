import { expect, it } from 'vitest'
import type { SourceFile } from '../merge/merge'
import { applySurnameFixes, findSurnameFixes } from './surnames'

const src = [{ page: 0, x: 0, y: 0, w: 1, h: 1 }]
const scan = (text: string, column = 'ĐƯƠNG SỰ', conf: number | undefined = 90): SourceFile => ({
  name: 'scan.pdf',
  sections: [{ title: 'A', tables: [[['STT', column], ['1', text]]], confs: [[[], [undefined, { conf, src }]]] }],
})
const fixed = (text: string, column?: string) => findSurnameFixes([scan(text, column)]).map((f) => f.to)

it('suggests the right marks for every surname of a cell and keeps the rest', () => {
  const file = scan('NĐ:NGUYÊN VĂN THỬ, BĐ:BÀ TRÀN THỊ MẪU')
  const fixes = findSurnameFixes([file])
  expect(fixes.map((f) => [f.from, f.to])).toEqual([['NGUYÊN VĂN THỬ', 'NGUYỄN VĂN THỬ'], ['TRÀN THỊ MẪU', 'TRẦN THỊ MẪU']])
  const next = applySurnameFixes([file], fixes)
  expect(next[0].sections[0].tables[0][1][1]).toBe('NĐ:NGUYỄN VĂN THỬ, BĐ:BÀ TRẦN THỊ MẪU')
  expect(next[0].sections[0].confs![0][1][1]?.conf).toBe(90) // still to be checked
  expect(findSurnameFixes(next)).toEqual([])
})

it('knows doubled letters, small letters and a title glued to the party', () => {
  expect(fixed('NGUYÊỄN THỊ THỬ')).toEqual(['NGUYỄN THỊ THỬ'])
  expect(fixed('Trấn Thị Mẫu', 'THẨM PHÁN')).toEqual(['Trần Thị Mẫu'])
  expect(fixed('NĐIÔNG ĐỎ VĂN THỬ')).toEqual(['ĐỖ VĂN THỬ'])
})

it('leaves right names, given names, ordinary words and other columns', () => {
  for (const text of ['NGUYỄN VĂN THỬ', 'Hoàng Nguyên Thử', 'NGUYÊN ĐƠN: LÊ VĂN THỬ', 'HỘ KINH DOANH THỬ', 'TRƯỜNG MẦM NON THỬ', 'Nguyên nhân khác', 'ĐƯỜNG SỐ', 'Lee Min Thử', 'Trần\nNguyên Thử']) expect(fixed(text)).toEqual([])
  expect(fixed('NGUYÊN VĂN THỬ', 'LÝ DO')).toEqual([])
})

it('does not write into a list that changed since', () => {
  const other = [scan('LÊ THỊ MẪU')]
  expect(applySurnameFixes(other, findSurnameFixes([scan('TRÀN VĂN THỬ')]))).toEqual(other)
})

it('finds a judge copied from a heading line, but nothing in a typed list', () => {
  const file = scan('TRÀN VĂN THỬ')
  file.sections[0].confs![0][1] = [{ conf: 90, src }]
  expect(findSurnameFixes([file])).toHaveLength(1)
  file.sections[0].confs![0][1] = []
  expect(findSurnameFixes([file])).toEqual([])
})

it('leaves cells that the user already edited', () => {
  const file = scan('NGUYÊN VĂN THỬ')
  file.sections[0].confs![0][1][1] = { src }
  expect(findSurnameFixes([file])).toEqual([])
})
