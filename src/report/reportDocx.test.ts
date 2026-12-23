// @vitest-environment happy-dom
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { readDocxItems } from '../docx/parseDocx'
import { statsSheet } from './report'
import { reportToDocx } from './reportDocx'

it('round trips three statistics tables before a merged list and an empty section', async () => {
  const rows = [['STT', 'Nội dung', ''], ['', 'Tên', 'Chi tiết'], ['1', 'Mẫu', 'Nội dung minh họa']]
  const stats = statsSheet(['A', 'B'], [[{ judge: 'An', unit: '', caseType: 'DS', year: '2024', caseNo: '1', caseDate: '' }], []])
  const blob = await reportToDocx('Báo cáo mẫu', [
    { name: 'A', hasTitle: true, rows: [['Mục A'], [], ...rows, [' ']], headerRows: [2, 3],
      marks: [{ row: 4, col: 1, level: 'warn', msg: 'Ghi chú riêng' }] },
    { name: 'B', rows: [rows[0]], headerRows: [0] },
    stats,
  ], { asOf: '2024-03-02' })
  const data = await blob.arrayBuffer()
  const items = await readDocxItems(data)
  expect(items.filter(i => i.kind === 't').map(t => t.rows)).toEqual([
    stats.rows.slice(2, 5), stats.rows.slice(6, 9), stats.rows.slice(10, 13), rows,
  ])
  expect(items.filter(i => i.kind !== 't' && (i.kind === 'h' || i.text))).toEqual([
    { kind: 'p', text: 'Báo cáo mẫu' }, { kind: 'p', text: 'Ngày lập: 02/03/2024' },
    { kind: 'h', h: { title: 'Mục A', level: 1 } }, { kind: 'h', h: { title: 'B', level: 1 } },
    { kind: 'p', text: 'Không có.' },
  ])
  const xml = await (await JSZip.loadAsync(data)).file('word/document.xml')!.async('string')
  expect(xml).toContain('w:orient="landscape"')
  expect(xml).toContain('w:top="1134"')
  expect(xml).toContain('<w:gridSpan w:val="2"/>')
  expect(xml).toContain('<w:vMerge w:val="restart"/>')
  expect(xml).not.toContain('Ghi chú riêng')
})
