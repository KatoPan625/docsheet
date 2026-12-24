import { expect, it } from 'vitest'
import type { SourceFile } from '../merge/merge'
import { applyReferenceFixes, findReferenceFixes } from './referenceNames'
import { COURT_REPORT } from './template'

const head = ['STT', 'Số, ngày thụ lý', 'Đương sự']
const src = [{ page: 0, x: 0, y: 0, w: 1, h: 1 }]
const scan = (no: string, text: string, conf: number | undefined = 90): SourceFile => ({
  name: 'scan.pdf',
  sections: [{ title: 'A', tables: [[head, ['1', no, text]]], confs: [[[], [undefined, { conf: 90, src }, { conf, src }]]] }],
})
const old = (no: string, text: string): SourceFile => ({ name: 'cu.docx', sections: [{ title: 'B', tables: [[head, ['9', no, text]]] }] })
const find = (a: SourceFile, ...refs: SourceFile[]) => findReferenceFixes([a], refs, COURT_REPORT)

it('suggests the old spelling for the same case and keeps the rest of the cell', () => {
  const file = scan('45\n01/02/2025', 'NĐ: Nguyên Thử Hòng\nBĐ: TRẦN VĂN BINH, số 12')
  const { fixes, matched } = find(file, old('45/2025/TLST-DS ngày 1/2/2025', 'Nguyễn Thử Hồng - Trần Văn Bình'))
  expect(matched).toBe(1)
  expect(fixes.map((f) => [f.from, f.to, f.marksOnly])).toEqual([
    ['Nguyên Thử Hòng', 'Nguyễn Thử Hồng', true],
    ['VĂN BINH', 'VĂN BÌNH', true],
  ])
  const [next] = applyReferenceFixes([file], fixes)
  expect(next.sections[0].tables[0][1][2]).toBe('NĐ: Nguyễn Thử Hồng\nBĐ: TRẦN VĂN BÌNH, số 12')
  expect(find(next, old('45 01/02/2025', 'Nguyễn Thử Hồng')).fixes).toEqual([])
})

it('needs the same number, year and date', () => {
  const file = scan('45 01/02/2025', 'Nguyên Thử Hòng')
  for (const no of ['46 01/02/2025', '45 01/02/2024', '45 03/02/2025']) expect(find(file, old(no, 'Nguyễn Thử Hồng')).matched).toBe(0)
})

it('marks a different letter as unsure', () => {
  const { fixes } = find(scan('45/2025/TLST-DS', 'Nguyễn Thị Hiêu'), old('45/2025/TLST-DS', 'Nguyễn Thị Hiếuu'))
  expect(fixes).toMatchObject([{ from: 'Thị Hiêu', marksOnly: false }])
})

it('does not touch correct names, another way of placing the tone, numbers or a lone word', () => {
  const same = (a: string, b: string) => find(scan('45/2025/TLST-DS', a), old('45/2025/TLST-DS', b)).fixes
  expect(same('Lê Thử Hoà', 'Lê Thử Hòa')).toEqual([])
  expect(same('Lê Thử Hoa', 'Lê Thử Hòa, Lê Thử Hoa')).toEqual([])
  expect(same('Lê Thử Hoa', 'Lê Thử Hòa, Lê Thử Hóa')).toEqual([])
  expect(same('thửa đất số 125', 'thửa đất số 126')).toEqual([])
  expect(same('Binh', 'Bình')).toEqual([])
})

it('leaves cells that the user already edited', () => {
  const file = scan('45/2025/TLST-DS', 'Nguyên Thử Hòng')
  file.sections[0].confs![0][1][2] = { src }
  expect(find(file, old('45/2025/TLST-DS', 'Nguyễn Thử Hồng')).fixes).toEqual([])
})
