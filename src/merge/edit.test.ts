import { expect, it } from 'vitest'
import { buildReport, type View } from '../report/report'
import { groupFiles, type SourceFile } from './merge'
import { editCell } from './edit'

it('edits the source of a sorted, filtered cell and refreshes warnings and totals', () => {
  const header = ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán', 'Ghi chú']
  const ocr = { conf: 77, src: [{ page: 1, x: 5, y: 10, w: 40, h: 20 }] }
  const files: SourceFile[] = [
    { name: 'A', sections: [{ title: 'Mẫu', tables: [[header, ['1', '1/2026', 'DS', 'B']]] }] },
    { name: 'B', sections: [{ title: 'Mẫu',
      tables: [[header, ['1', '2/2024', 'HC', 'C'], ['2', '3/2025', 'HS', 'A', '']]],
      confs: [[[], [], [undefined, { ...ocr, conf: 78 }, ocr, undefined, { ...ocr, conf: 0 }]]],
    }] },
  ]
  const view: View = { judges: ['A', 'B'], years: [], caseTypes: [], sort: 'year', infoCols: true }
  const report = (input: SourceFile[]) => buildReport(groupFiles(input).groups, view)
  const before = report(files)
  expect(before.shown).toBe(2)
  expect(before.issues).toHaveLength(1)
  expect(before.issues[0].msg).toContain('OCR độ tin cậy thấp (77%)')
  const [sheet, stats] = before.sheets
  const cell = sheet.cells![3][2]!
  expect(cell).toEqual({ origin: { file: 1, section: 0, table: 0, row: 2 }, col: 2, ocr })
  expect(sheet.cells![2][2]).toBeUndefined()
  expect(sheet.cells![3][0]).toBeUndefined()
  expect(sheet.cells![3][5]).toBeUndefined()
  expect(stats.cells).toBeUndefined()
  expect(stats.rows).toContainEqual(['HS', '1', '1'])
  const edited = editCell(files, cell.origin, cell.col, 'DS')
  expect(edited[0]).toBe(files[0])
  expect(files[1].sections[0].tables[0][2][2]).toBe('HS')
  expect(files[1].sections[0].confs?.[0][2][2]).toBe(ocr)
  const after = report(edited)
  expect(after.issues).toEqual([])
  expect(after.sheets[0].rows[3][2]).toBe('DS')
  expect(after.sheets[0].cells![3][2]?.ocr).toStrictEqual({ src: ocr.src })
  expect(after.sheets[1].rows).toContainEqual(['DS', '2', '2'])
  expect(editCell(edited, cell.origin, 5, 'X')[1].sections[0].tables[0][2].slice(4)).toEqual(['', 'X'])
})
