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
  expect(xml.match(/<w:tr>(?:(?!<\/w:tr>).)*<w:keepNext\/>/gs)).toHaveLength(2) // the heading and the group title
  expect(xml).toMatch(/<w:p><w:pPr><w:keepNext\/><w:spacing[^]*?NHÓM MẪU SỐ MỘT/)
  const widths = Array.from(xml.matchAll(/<w:gridCol w:w="(\d+)"/g), m => Number(m[1]) / 20)
  expect(widths[1]).toBeGreaterThan(8 * 6.5 + 2 * 3.6 + 5.7)
  expect(widths.reduce((a, b) => a + b)).toBeCloseTo(494.5, 0)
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

it('drops columns outside the print area, says so, and keeps rows below it', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('In')
  ws.addRows([['Tên', 'Số', '', 'Kiểm tra'], ['Mây', 1, '', 'nháp'], ['Hồ sơ thêm sau', 2]])
  ws.pageSetup.printArea = 'A1:B2'
  const { xml, notes } = await convert(wb)
  expect(xml).toContain('Hồ sơ thêm sau')
  expect(xml).not.toMatch(/Kiểm tra|nháp/)
  expect(notes).toEqual(['Đã bỏ cột nằm ngoài vùng in đặt trong Excel: sheet "In" cột D.'])
  ws.getCell('F1').value = { formula: '1+1' }
  expect((await convert(wb)).notes[0]).toContain('cột D, F.')
  // An area without any text is out of date.
  ws.pageSetup.printArea = 'H1:J9'
  expect((await convert(wb)).xml).toContain('Kiểm tra')
})

it('names a sheet only when it has no title, numbers the pages and uses the Excel margins', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Tên riêng', { pageSetup: { margins: { left: 0.2, right: 1, top: 0.5, bottom: 0.5, header: 0, footer: 0 } } })
  ws.addRows([['Mã', 'Tên'], [1, 'Mây']])
  wb.addWorksheet('Trang tính2').addRows([['Mã', 'Tên'], [1, 'Mây']])
  wb.addWorksheet('Có tiêu đề').addRows([['DANH SÁCH MẪU'], ['Mã', 'Tên'], [1, 'Mây']])
  const { xml } = await convert(wb)
  expect(xml).toContain('Tên riêng')
  expect(xml).not.toMatch(/Trang tính2|Có tiêu đề/)
  expect(xml).toContain('w:top="720" w:right="1440" w:bottom="720" w:left="567" w:header="360"')
  expect(xml.match(/<w:headerReference/g)).toHaveLength(1)
  expect(xml.match(/<w:titlePg\/>/g)).toHaveLength(1)
})

it('repeats the heading that starts with STT, not a bordered letterhead above it', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Phụ lục')
  ws.addRows([['TÒA ÁN MẪU', '', 'Phụ lục 3'], ['STT', 'Mã', 'Tên'], [1, 'A1', 'Mây'], [2, 'A2', 'Gió']])
  ws.eachRow(row => row.eachCell(cell => { cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' } } }))
  const { tables, xml } = await convert(wb)
  expect(tables).toHaveLength(2)
  expect(tables[0]).not.toContain('<w:tblHeader/>')
  expect(tables[1]).toMatch(/<w:tblHeader\/>.*?STT/s)
  expect(xml).not.toContain('Phụ lục<')
})

it('spreads a wrapped title over blank cells and shrinks a heading too tall to repeat', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Phụ lục')
  const long = 'Tòa án thụ lý hoặc ban hành trước đây theo địa giới huyện cũ, nay là khu vực mẫu'
  ws.addRows([['BỘ TIÊU CHÍ MẪU ĐỐI VỚI CÔNG CHỨC VÀ NGƯỜI LAO ĐỘNG'], ['STT', long, ...Array(9).fill('Nội dung mẫu')], ...Array.from({ length: 60 }, (_, i) => [i + 1, 'A', ...Array(9).fill('Mây')])])
  ws.getCell('A1').alignment = { wrapText: true }
  ws.getColumn(1).width = 6
  ws.getColumn(2).width = 6
  for (let c = 3; c <= 11; c++) ws.getColumn(c).width = 14
  ws.getRow(2).eachCell(cell => { cell.border = { bottom: { style: 'thin' } } })
  const { tables, notes } = await convert(wb)
  expect(tables[0]).toContain('<w:gridSpan w:val="11"/>')
  expect(notes[0]).toContain('Đã giảm cỡ chữ cho vừa')
})

it('keeps every column when the print area has several ranges', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Hai vùng')
  ws.addRows([['Mã', 'Tên', '', 'Ngày', 'Nơi'], [1, 'Mây', '', 'hôm nay', 'Huế']])
  ws.pageSetup.printArea = 'A1:B2'
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer())
  const book = await zip.file('xl/workbook.xml')!.async('string')
  zip.file('xl/workbook.xml', book.replace(/(\$A\$?1:\$B\$?2)/, "$1,'Hai vùng'!$D$1:$E$2"))
  const { blob, notes } = await xlsxToDocx(await zip.generateAsync({ type: 'arraybuffer' }))
  const xml = await (await JSZip.loadAsync(await blob.arrayBuffer())).file('word/document.xml')!.async('string')
  expect(book).toContain('Print_Area')
  expect(xml).toContain('Huế')
  expect(notes).toEqual([])
})

it('does not take a data row that starts with TT for the heading', async () => {
  const wb = new ExcelJS.Workbook()
  wb.addWorksheet('Mã').addRows([['Mã', 'Tên'], ['VN', 'Mây'], ['TT', 'Gió'], ['US', 'Nắng'], ['LA', 'Mưa']])
  const { tables } = await convert(wb)
  expect(tables).toHaveLength(1)
  expect(tables[0]).toMatch(/<w:tblHeader\/>.*?Mã.*?<\/w:tr>/s)
})

it('repeats an STT heading above codes, not the letterhead', async () => {
  const wb = new ExcelJS.Workbook()
  wb.addWorksheet('Mã').addRows([['Cơ quan mẫu', 'Phụ lục 1'], ['STT', 'Việc'], ['KV 1', 'Mây'], ['KV 2', 'Gió']])
  const { tables } = await convert(wb)
  expect(tables[0]).not.toContain('<w:tblHeader/>')
  expect(tables[1]).toMatch(/<w:tblHeader\/>.*?STT.*?<\/w:tr>/s)
})

it('gives signatures no grid in a sheet without borders', async () => {
  const wb = new ExcelJS.Workbook()
  wb.addWorksheet('Ký').addRows([['Mã', 'Tên'], [1, 'Mây'], [2, 'Gió'], [], ['Người lập', 'Chánh án'], ['', '(ký tên)']])
  const { tables } = await convert(wb)
  expect(tables[0]).toContain('<w:tcBorders>')
  expect(tables[1]).not.toMatch(/<w:tcBorders>|<w:tblHeader/)
  expect(tables[0]!.split('<w:tr>').at(-1)).toContain('<w:keepNext/>')
})

it('keeps the signatures with the last row of the table', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Ký')
  ws.addRows([['Mã', 'Tên'], [1, 'Mây'], [2, 'Gió'], [], ['Người lập', 'Chánh án'], ['', '(ký tên)']])
  ws.getCell('A3').border = { bottom: { style: 'thin' } }
  const { tables, xml } = await convert(wb)
  expect(tables).toHaveLength(2)
  const kept = tables.flatMap(t => t.match(/<w:tr>.*?<\/w:tr>/gs)!.map(row => row.includes('<w:keepNext/>')))
  expect(kept).toEqual([true, false, true, true, false])
  expect(xml).toContain('</w:tbl><w:p><w:pPr><w:keepNext/></w:pPr></w:p><w:tbl>')
})

it('sizes columns by content when every column has the same width', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Đều')
  ws.addRows([['STT', 'Nội dung'], [1, 'Tranh chấp hợp đồng vay tài sản, yêu cầu trả nợ gốc và lãi'], [2, 'Khác']])
  ws.columns.forEach(col => { col.width = 13 })
  const { xml } = await convert(wb)
  const [a, b] = Array.from(xml.matchAll(/<w:gridCol w:w="(\d+)"/g), m => Number(m[1]))
  expect(b).toBeGreaterThan(a * 4)
})

it('rejects empty, corrupt and overly wide files', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Rộng')
  await expect(convert(wb)).rejects.toThrow('File Excel không có nội dung nào đang hiện.')
  await expect(xlsxToDocx(new ArrayBuffer(2))).rejects.toThrow('Không đọc được file .xlsx')
  ws.addRow(Array(64).fill('X'))
  await expect(convert(wb)).rejects.toThrow(/Rộng.*64.*63/)
})
