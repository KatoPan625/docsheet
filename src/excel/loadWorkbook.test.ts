import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { loadWorkbook, trimBlankCells } from './loadWorkbook'
import { readXlsx, sheetsToXlsx } from './xlsx'

const blanks = (n: number) => Array.from({ length: n }, (_, i) => `<c r="X${i}" s="1"/>`).join('')

describe('loadWorkbook', () => {
  it('cuts long runs of blank cells at the end of a row only', () => {
    const value = '<c r="A1"><v>1</v></c>'
    const xml = `<row r="1">${value}${blanks(60)}${value}${blanks(300)}</row><row r="2"/><row r="3">${blanks(50)}</row>`
    expect(trimBlankCells(xml)).toBe(`<row r="1">${value}${blanks(60)}${value}${blanks(50)}</row><row r="2"/><row r="3">${blanks(50)}</row>`)
    expect(trimBlankCells('<row r="1"><c r="A1"/></row>')).toBe('<row r="1"><c r="A1"/></row>')
  })

  it('reads the same text from a sheet with 16 000 blank columns', async () => {
    const rows = [['STT', 'Họ tên'], ['1', 'Nguyễn Văn Mẫu']]
    const zip = await JSZip.loadAsync(await (await sheetsToXlsx([{ name: 'Án', rows, headerRows: [0] }])).arrayBuffer())
    const name = 'xl/worksheets/sheet1.xml'
    const col = (n: number): string => (n > 26 ? col(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + ((n - 1) % 26))
    let r = 0
    const wide = (await zip.file(name)!.async('string')).replaceAll('</row>', () => {
      r++
      return Array.from({ length: 16000 }, (_, i) => `<c r="${col(i + 3)}${r}" s="1"/>`).join('') + '</row>'
    })
    const data = await zip.file(name, wide).generateAsync({ type: 'arraybuffer' })
    expect((await loadWorkbook(data)).worksheets[0].columnCount).toBe(52)
    expect((await readXlsx(data))[0].tables[0].map((row) => row.slice(0, 2))).toEqual(rows)
  })

  it('reads files with prefixed tags and with charts', async () => {
    const zip = await JSZip.loadAsync(await (await sheetsToXlsx([{ name: 'Án', rows: [['STT'], ['1']], headerRows: [0] }])).arrayBuffer())
    for (const file of zip.file(/^xl\/(worksheets\/)?[^/]+\.xml$/)) {
      const xml = (await file.async('string')).replace('</worksheet>', '<drawing r:id="rId9"/></worksheet>')
      zip.file(file.name, xml.replace(/<(\/?)(?=\w+[ />])(?!\w+:)/g, '<$1x:').replace('xmlns="http://schemas.openxmlformats.org/spreadsheetml', 'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml'))
    }
    zip.file('xl/drawings/drawing1.xml', '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>')
    zip.file('xl/drawings/_rels/drawing1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    const sections = await readXlsx(await zip.generateAsync({ type: 'arraybuffer' }))
    expect(sections).toMatchObject([{ title: 'Án', tables: [[['STT'], ['1']]] }])
  })

  it('does not read blank formatted rows, and shortens a huge gap', async () => {
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('A')
    ws.getCell('A1').value = 'STT'
    ws.getCell('A4').value = '1'
    ws.getCell('B5000').value = 'x'
    ws.getCell('A9000').font = { bold: true }
    const [table] = (await readXlsx((await wb.xlsx.writeBuffer()) as ArrayBuffer))[0].tables
    expect(table).toHaveLength(4 + 1000 + 1)
    expect([table[1], table[3], table.at(-1)]).toEqual([['', ''], ['1', ''], ['', 'x']])
  })

  it('reads tabs whose names Excel does not allow, as other programs write them', async () => {
    const long = 'Danh sách án hôn nhân và gia đình năm '
    const names = ['Án 10/2026', "'Mẫu'", 'History', long + '2025', long + '2026', 'Dân sự &amp; HNGĐ', '9. Án-DS', 'Án-DS', 'Án/DS']
    const wb = new ExcelJS.Workbook()
    names.forEach((_, i) => { wb.addWorksheet(`S${i}`).getCell('A1').value = `Mẫu ${i}` })
    const zip = await JSZip.loadAsync((await wb.xlsx.writeBuffer()) as ArrayBuffer)
    const xml = await zip.file('xl/workbook.xml')!.async('string')
    zip.file('xl/workbook.xml', xml.replace(/name="S(\d+)"/g, (_, i) => `name="${names[i]}"`))
    const sections = await readXlsx(await zip.generateAsync({ type: 'arraybuffer' }))
    expect(sections.map((s) => s.tables[0][0][0])).toEqual(names.map((_, i) => `Mẫu ${i}`))
    expect(sections.map((s) => s.title)).toEqual(['Án 10-2026', 'Mẫu', '3. History', long.slice(0, 31), ('5. ' + long).slice(0, 31), 'Dân sự & HNGĐ', '9. Án-DS', 'Án-DS', '10. Án-DS'])
  })

  it('explains a broken file in Vietnamese', async () => {
    await expect(readXlsx(new ArrayBuffer(8))).rejects.toThrow('Không đọc được file .xlsx')
  })
})
