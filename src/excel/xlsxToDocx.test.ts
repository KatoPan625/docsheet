import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { xlsxToDocx } from './xlsxToDocx'

async function convert(wb: ExcelJS.Workbook) {
  const { blob, notes } = await xlsxToDocx(await wb.xlsx.writeBuffer())
  const zip = await JSZip.loadAsync(await blob.arrayBuffer())
  const xml = await zip.file('word/document.xml')!.async('string')
  return { xml, notes, tables: xml.match(/<w:tbl>.*?<\/w:tbl>/gs) ?? [] }
}

it('moves a hidden merge master and keeps body spans after filtering', async () => {
  const wb = new ExcelJS.Workbook()
  wb.addWorksheet('Ẩn', { state: 'veryHidden' }).addRow(['Bỏ qua'])
  wb.addWorksheet('Trống')
  const ws = wb.addWorksheet('Mẫu')
  ws.addRows([['STT', 'Ẩn', 'Tên', 'Nhóm'], ['Ẩn', 'Gộp'], [1], [2]])
  ws.mergeCells('B2:D4')
  ws.getCell('B2').font = { bold: true }
  ws.getColumn(2).hidden = true
  ws.getRow(2).hidden = true
  ws.getCell('A5').value = { formula: '1+1' }
  const { xml, notes } = await convert(wb)
  expect(notes[0]).toContain('1 sheet ẩn, 1 dòng ẩn, 1 cột ẩn, 1 sheet không có chữ')
  expect(notes[1]).toContain('1 ô công thức chưa có kết quả')
  expect(xml).not.toMatch(/Ẩn|Bỏ qua/)
  expect(xml.match(/Gộp/g)).toHaveLength(1)
  expect(xml).toContain('<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')
  expect(xml).toContain('<w:vMerge w:val="continue"/>')
  expect(xml).toContain('<w:b/>')
  expect(xml.match(/<w:tblHeader\/>/g)).toHaveLength(1)
})

it('splits at blank rows, preserves edges and title overflow, and changes paper by section', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Dọc')
  ws.addRows([['Tiêu đề dài'], [], ['Tên', 'Số'], ['Mây', 42]])
  ws.getCell('A3').border = { left: { style: 'thin' }, bottom: { style: 'thin' } }
  ws.getCell('Z50000').font = { bold: true }
  const wide = wb.addWorksheet('Ngang')
  wide.getColumn(1).width = 98
  wide.addRows([['Cột', 'Số'], ['Mực', 8]])
  const { xml, tables } = await convert(wb)
  expect(tables).toHaveLength(3)
  expect(tables[0]).toContain('<w:gridSpan w:val="2"/>')
  expect(tables[0]).not.toContain('<w:tcBorders>')
  expect(tables[1]).toContain('<w:tcBorders><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/></w:tcBorders>')
  expect(tables[1]).toContain('<w:jc w:val="right"/>')
  expect(tables[2].match(/<w:tcBorders>/g)).toHaveLength(4)
  expect(xml.match(/<w:sectPr>/g)).toHaveLength(2)
  expect(xml).toMatch(/<\/w:tbl><w:p><w:pPr>[^]*?w:orient="portrait"[^]*?<\/w:sectPr><\/w:pPr><\/w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/)
  expect(xml).toContain('w:orient="landscape"')
})

it('extends repeated headings past merged rows and separates a title', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Bảng')
  ws.addRows([['Tiêu đề'], ['Mã', 'Loại'], ['', 'Tên'], [7, 'Gió']])
  ws.mergeCells('A2:A3')
  const { tables } = await convert(wb)
  expect(tables).toHaveLength(2)
  expect(tables[0]).not.toContain('<w:tblHeader/>')
  expect(tables[0]).not.toContain('<w:tcBorders>')
  expect(tables[1].match(/<w:tblHeader\/>/g)).toHaveLength(2)
})

it('skips styled hidden rows and honors explicit repeat rows and landscape', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('In', { pageSetup: { orientation: 'landscape', printTitlesRow: '1:3' } })
  ws.addRows([['Tên', 'Giá'], [], ['Mẫu', 'Đơn vị'], ['Hoa', 6], ['Lá', 3]])
  ws.getCell('A2').border = { top: { style: 'thin' } }
  ws.getRow(2).hidden = true
  ws.mergeCells('A4:A5')
  ws.getCell('A5').border = { bottom: { style: 'thin' } }
  const { xml, notes } = await convert(wb)
  expect(notes).toEqual(['Đã bỏ qua 1 dòng ẩn.'])
  expect(xml.match(/<w:tr>/g)).toHaveLength(4)
  expect(xml.match(/<w:tblHeader\/>/g)).toHaveLength(2)
  expect(xml).toContain('w:orient="landscape"')
  expect(xml).toContain('<w:vMerge w:val="restart"/><w:tcBorders><w:bottom')
})

it('spans bordered group rows, repeats only the real heading and keeps dates whole', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Nhóm')
  ws.addRows([['STT', 'Ngày', 'Ghi chú'], ['NHÓM MẪU SỐ MỘT'], [1, '05/01/2026', 'Mây'], [2, '', 'Gió']])
  ws.columns.forEach((col, i) => { col.width = [5, 5, 80][i] })
  ws.eachRow(row => {
    for (let c = 1; c <= 3; c++) row.getCell(c).border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } }
  })
  const { xml } = await convert(wb)
  expect(xml.match(/<w:tblHeader\/>/g)).toHaveLength(1)
  expect(xml.match(/<w:gridSpan w:val="3"\/>/g)).toHaveLength(1)
  expect(xml).toMatch(/<w:gridSpan w:val="3"\/><w:tcBorders>.*?<w:right .*?NHÓM MẪU SỐ MỘT/)
  expect(xml.match(/<w:keepNext\/>/g)).toHaveLength(1)
  expect(xml).toMatch(/<w:p><w:pPr><w:keepNext\/><w:spacing[^]*?NHÓM MẪU SỐ MỘT/)
  const widths = Array.from(xml.matchAll(/<w:gridCol w:w="(\d+)"/g), m => Number(m[1]) / 20)
  expect(widths[1]).toBeGreaterThan(8 * 6.5 + 2 * 3.6 + 5.7)
  expect(widths.reduce((a, b) => a + b)).toBeCloseTo(728.5, 0)
})

it('keeps size 13 for a normal sheet and shrinks long or crowded ones', async () => {
  const wb = new ExcelJS.Workbook()
  wb.addWorksheet('Ngắn').addRows([['Tên', 'Số'], ['Mây', 1]])
  wb.addWorksheet('Hơi dài').addRows(Array.from({ length: 540 }, (_, i) => ['Mây', i]))
  wb.addWorksheet('Rất dài').addRows(Array.from({ length: 3000 }, (_, i) => ['Gió', i]))
  wb.addWorksheet('Nhiều cột').addRows([Array(16).fill('05/01/2026'), Array(16).fill('06/01/2026')])
  const { tables, notes } = await convert(wb)
  const sizes = tables.map(t => [...new Set(Array.from(t.matchAll(/<w:sz w:val="(\d+)"/g), m => Number(m[1]) / 2))])
  expect(sizes[0]).toEqual([])
  expect(sizes[1][0]).toBeGreaterThan(9)
  expect(sizes[1][0]).toBeLessThan(13)
  expect(sizes[2]).toEqual([9])
  expect(sizes[3][0]).toBeLessThan(13)
  expect(notes[0]).toMatch(/^Đã giảm cỡ chữ cho vừa: sheet "Hơi dài" cỡ \d+, "Rất dài" cỡ 9, "Nhiều cột" cỡ \d+\.$/)
})

it('rejects empty, corrupt and overly wide files', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Rộng')
  await expect(convert(wb)).rejects.toThrow('File Excel không có nội dung nào đang hiện.')
  await expect(xlsxToDocx(new ArrayBuffer(2))).rejects.toThrow('Không đọc được file .xlsx')
  ws.addRow(Array(64).fill('X'))
  await expect(convert(wb)).rejects.toThrow(/Rộng.*64.*63/)
})
