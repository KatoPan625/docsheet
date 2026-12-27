import { expect, it } from 'vitest'
import { repairRowNumbers } from './layout'
import { gridLength } from './ocrPdf'

const repair = (pages: string[][], scan = true) => {
  const tables = pages.map((nums) => ({
    rows: nums.map((n) => [n, 'KV1', 'Người A']),
    confs: nums.map(() => [undefined, scan ? { conf: 90, src: [] } : undefined, undefined]),
    headerCount: 1,
  }))
  repairRowNumbers(tables)
  return tables.map((t) => t.rows.map((r) => r[0]))
}

it('restores misread row numbers from the ones around them', () => {
  expect(repair([['STT', ']', '2', '3', '4', 'là', '6', '7', '$', '9', '10', '1', '12', '13']]))
    .toEqual([['STT', '1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12', '13']])
})

it('follows a list over a page break, with or without a repeated header', () => {
  expect(repair([['STT', '38', '39', '140'], ['4l', '42', '43']])).toEqual([['STT', '38', '39', '40'], ['41', '42', '43']])
  expect(repair([['STT', '1', '2', '3'], ['STT', 'à', '5', '6']])).toEqual([['STT', '1', '2', '3'], ['STT', '4', '5', '6']])
})

it('restores the heading that a narrow column cuts', () => {
  expect(repair([['ST T', '1', '2'], ['ST', '1']])).toEqual([['STT', '1', '2'], ['STT', '1']])
  expect(repair([['ST', '1', '2']], false)).toEqual([['ST', '1', '2']])
})

it('leaves a real gap, a real restart and text files alone', () => {
  for (const nums of [['STT', '1', '2', '5', '6'], ['STT', '1', '2', 'a', '6', '7'], ['STT', '87'], ['STT', '1', '2', 'x']])
    expect(repair([nums])).toEqual([nums])
  expect(repair([['STT', '1', 'x', '3', '4']], false)).toEqual([['STT', '1', 'x', '3', '4']])
  expect(repair([['STT', '14', '15', '6']])).toEqual([['STT', '14', '15', '16']])
})

it('knows the heading with a dot and restores a number left blank at the top of a page', () => {
  expect(repair([['STT.', '1', '2'], ['', '4', '5']])).toEqual([['STT.', '1', '2'], ['3', '4', '5']])
})

it('prefers one straight border over the pieces of a tilted one', () => {
  const line = (x1: number, x2: number) => ({ y: 0, x1, x2 })
  expect(gridLength({ hLines: [line(0, 700)], vLines: [] }))
    .toBeGreaterThan(gridLength({ hLines: [line(0, 400), line(300, 700)], vLines: [] }))
})

it('restores numbers under a heading in full, misread or cut off, but not codes', () => {
  expect(repair([['Số thứ tự', '14', '15', '6']])).toEqual([['Số thứ tự', '14', '15', '16']])
  expect(repair([['SIT', '1', 'x', '3', '4']])).toEqual([['SIT', '1', '2', '3', '4']])
  expect(repair([['11', '12'], ['', '14', '15']])).toEqual([['11', '12'], ['13', '14', '15']])
  expect(repair([['STT.', '11', '12'], ['STT.', '', '14', '15']])).toEqual([['STT.', '11', '12'], ['STT.', '13', '14', '15']])
  expect(repair([['TT.', '9', '10'], ['l1', '12', '13']])).toEqual([['TT.', '9', '10'], ['11', '12', '13']])
  expect(repair([['S.T.T', '1', '2', '8', '4', '5']])).toEqual([['S.T.T', '1', '2', '3', '4', '5']])
  expect(repair([['ID', '11', '12', '3']])).toEqual([['ID', '11', '12', '3']])
  for (const head of ['Mã NV', 'Mã', 'Năm']) expect(repair([[head, '1', 'x', '3', '4'], ['5', 'x', '7', '8']])).toEqual([[head, '1', 'x', '3', '4'], ['5', 'x', '7', '8']])
})
