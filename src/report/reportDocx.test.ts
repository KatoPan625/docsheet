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

it('keeps a wide form within the 63 columns that Word opens', async () => {
  const wide = (used: number) => Array.from({ length: 78 }, (_, c) => (c < used ? `C${c}` : ''))
  const sheet = (used: number) => ({ name: 'Biểu mẫu', rows: [wide(used), wide(used)], headerRows: [0] })
  const xml = await (await JSZip.loadAsync(await (await reportToDocx('Mẫu', [sheet(16)])).arrayBuffer())).file('word/document.xml')!.async('string')
  expect(xml.match(/<w:gridCol /g)).toHaveLength(16)
  await expect(reportToDocx('Mẫu', [sheet(70)])).rejects.toThrow('tối đa 63 cột')
  // a short first heading line does not decide which columns are used
  const gap = Array<string>(61).fill('')
  const ragged = { name: 'Biểu mẫu', headerRows: [0, 1], rows: [['STT', 'Thông tin'], ['', 'Tên', ...gap, 'Số thụ lý'], ['1', 'Mẫu A', ...gap, '42/2026/TLST-DS']] }
  const text = await (await JSZip.loadAsync(await (await reportToDocx('Mẫu', [ragged])).arrayBuffer())).file('word/document.xml')!.async('string')
  expect(text).toContain('42/2026/TLST-DS')
})

it('writes a merged title row once, but keeps the equal cells of a case', async () => {
  const title = 'Nhiệm vụ đã có trong kế hoạch'
  const place = 'Phường Mẫu, Thành phố Mẫu'
  const sheet = { name: 'Biểu', headerRows: [0], rows: [
    ['STT', 'Họ tên', 'Nơi sinh', 'Quê quán', 'Nơi ở'],
    ['I', title, title, title, title],
    ['1', 'Trần Thị Mẫu', place, place, place],
    ['Công tác văn phòng', '', '', '', ''],
    ['2', place, place, place, place],
    ['21/2026/TLST-DS', '', '', '', ''],
  ] }
  const xml = await (await JSZip.loadAsync(await (await reportToDocx('Mẫu', [sheet])).arrayBuffer())).file('word/document.xml')!.async('string')
  expect(xml.split(title)).toHaveLength(2)
  expect(xml.split(place)).toHaveLength(8)
  expect(xml.match(/<w:gridSpan w:val="\d"\/>/g)).toEqual(['<w:gridSpan w:val="4"/>', '<w:gridSpan w:val="5"/>'])
})
