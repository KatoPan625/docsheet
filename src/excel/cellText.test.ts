import ExcelJS from 'exceljs'
import { expect, it } from 'vitest'
import { cellText } from './cellText'
import { readXlsx } from './xlsx'

const date = new Date(Date.UTC(2026, 0, 5, 15, 4, 9))
const cases: [ExcelJS.CellValue, string, string][] = [
  [date, 'mm-dd-yy', '05/01/2026'],
  [date, '[$-409]d/m/yy h:mm:ss AM/PM;@', '5/1/26 3:04:09 PM'],
  [date, '"Ngày "dd\\-mm\\-yyyy hh:mm', 'Ngày 05-01-2026 15:04'],
  [date, 'mmm d', '05/01/2026'],
  [1234567.5, '#,##0.##', '1.234.567,5'],
  [123456789.12345, 'General', '123456789,12'],
  [123456789012345, 'General', '123456789012345'],
  [1234567890.55, 'General', '1234567890,55'],
  [12.5, '0.0E+00', '12,5'],
  [12.5, '# ?/?', '12,5'],
  [12, '0000', '0012'],
  [-1234, '0;[Red](#,##0) [$₫-42A];"-"', '(1.234) ₫'],
  [0, '0;[Red](0);"-"', '-'],
  [0.125, '_(* 0.0%_)', '12,5%'],
  [0.285, '0%', '29%'],
  [new Date(Date.UTC(1899, 11, 31, 2, 5)), '[h]:mm', '26:05'],
  [{ formula: '1-1', result: 0 }, '000', '000'],
  [{ formula: 'A1', result: date }, 'yyyy/mm/dd', '2026/01/05'],
  [{ formula: 'A1', result: { error: '#N/A' } }, '', '#N/A'],
  [{ formula: 'A1' }, '', ''],
  [{ richText: [{ text: 'Một' }, { text: ' hai' }] }, '', 'Một hai'],
  [{ text: 'Ba', hyperlink: 'https://example.org' }, '', 'Ba'],
  [true, '', 'TRUE'], [false, '', 'FALSE'],
]

it.each(cases)('formats %j with %s', (value, format, expected) => {
  const cell = new ExcelJS.Workbook().addWorksheet().getCell('B1')
  cell.value = value
  cell.numFmt = format
  expect(cellText(cell)).toBe(expected)
})

it('keeps hidden and merged dates day-first for comparisons', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Ngày', { state: 'hidden' })
  ws.getCell('A1').value = date
  ws.getCell('A1').numFmt = 'yyyy/mm/dd'
  ws.mergeCells('A1:B1')
  ws.getRow(1).hidden = true
  ws.getColumn(1).hidden = true
  const [section] = await readXlsx(await wb.xlsx.writeBuffer())
  expect(section.tables[0][0]).toEqual(['05/01/2026', '05/01/2026'])
})
