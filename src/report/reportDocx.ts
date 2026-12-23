import type { Item } from '../docx/parseDocx'
import { itemsToDocx, type WordTable } from '../docx/writeDocx'
import { fitTable } from '../excel/textWidth'
import type { Sheet } from '../excel/xlsx'

function columnWidths(rows: string[][]) {
  const widths: number[] = []
  for (const row of rows) {
    row.forEach((cell, i) => {
      for (const line of cell.split('\n')) {
        widths[i] = Math.min(42, Math.max(widths[i] ?? 8, line.trim().length))
      }
    })
  }
  if (rows[0][0]?.trim().toUpperCase() === 'STT' && widths.length > 1) {
    // Reserve at least 36 points on the 728-point printable page.
    const rest = widths.slice(1).reduce((a, b) => a + b, 0)
    widths[0] = Math.max(4, rest * 36 / (728 - 36))
  }
  return widths
}

export async function reportToDocx(title: string, sheets: Sheet[], opts?: { asOf?: string }): Promise<Blob> {
  const date = opts?.asOf ?? new Date().toLocaleDateString('sv-SE')
  const items: (Item | WordTable)[] = [
    { kind: 'p', text: title, center: true, bold: true },
    { kind: 'p', text: 'Ngày lập: ' + date.split('-').reverse().join('/') },
  ]
  const table = (rows: string[][], headerCount: number) => {
    const { widths, fontSize } = fitTable(rows, columnWidths(rows), 728.5, 481.9) // A4 landscape inside 2 cm margins
    items.push({ kind: 't', rows, headerCount, spanRows: new Set(), widths, ...(fontSize < 13 && { fontSize }) })
  }
  const filled = (row: string[]) => row.some(cell => cell.trim())
  for (const sheet of sheets.filter(s => s.numeric)) {
    let rows: string[][] = []
    for (const row of sheet.rows.slice(sheet.hasTitle ? 1 : 0)) {
      if (filled(row)) rows.push(row)
      else if (rows.length) {
        table(rows, 1)
        rows = []
      }
    }
    if (rows.length) table(rows, 1)
  }
  for (const sheet of sheets.filter(s => !s.numeric)) {
    const heading = (sheet.hasTitle && sheet.rows[0]?.[0]) || sheet.longName || sheet.name
    items.push({ kind: 'h', h: { title: heading, level: 1 } })
    const headers = sheet.headerRows.map(i => sheet.rows[i]).filter(filled)
    const data = sheet.rows.filter((row, i) => !(sheet.hasTitle && i === 0) && !sheet.headerRows.includes(i) && filled(row))
    if (data.length) table([...headers, ...data], headers.length)
    else items.push({ kind: 'p', text: 'Không có.' })
  }
  return itemsToDocx(items, { width: 841.89, height: 595.28 })
}
