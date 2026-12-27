import type { Item } from '../docx/parseDocx'
import { itemsToDocx, type WordTable } from '../docx/writeDocx'
import { fitTable } from '../excel/textWidth'
import { headerMerges, type Merge, type Sheet } from '../excel/xlsx'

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

/**
 * A cell that Excel merges across columns is read once per column. In a title or signature row (nothing but such texts)
 * it is one cell again, and a title in the narrow first column runs over the blank cells beside it, as in Excel.
 * A case keeps its cells: one with the same address in three columns, or with nothing but its number.
 */
function mergedRuns(rows: string[][]): Merge[] {
  const out: Merge[] = []
  rows.forEach((row, r) => {
    const runs: Merge[] = []
    let other = false
    for (let c = 0, end; c < row.length; c = end) {
      end = c + 1
      while (end < row.length && row[end] === row[c]) end++
      if (end - c >= 3 && row[c].trim().length >= 12) runs.push({ r0: r, r1: r, c0: c, c1: end - 1 })
      else if (c > 0 && row[c].trim()) other = true
    }
    if (/^\d+\.?$/.test(row[0]?.trim() ?? '') && runs.length < 2) return
    if (!other && !runs.length && row.length > 1 && row[0].trim().length >= 12 && !/^\s*\d+\s*\//.test(row[0])) runs.push({ r0: r, r1: r, c0: 0, c1: row.length - 1 })
    if (!other) out.push(...runs)
  })
  return out
}

export async function reportToDocx(title: string, sheets: Sheet[], opts?: { asOf?: string }): Promise<Blob> {
  const date = opts?.asOf ?? new Date().toLocaleDateString('sv-SE')
  const items: (Item | WordTable)[] = [
    { kind: 'p', text: title, center: true, bold: true },
    { kind: 'p', text: 'Ngày lập: ' + date.split('-').reverse().join('/') },
  ]
  const table = (all: string[][], headerCount: number) => {
    // Word opens at most 63 columns; a form made in Excel can have more, most of them blank
    const width = all.reduce((w, r) => Math.max(w, r.length), 0)
    const used = Array.from({ length: width }, (_, c) => all.some((r) => r[c]?.trim()))
    const rows = width > 63 ? all.map((r) => r.filter((_, c) => used[c])) : all
    const heading = headerMerges({ name: '', rows, headerRows: Array.from({ length: headerCount }, (_, i) => i) })
    const runs = mergedRuns(rows).filter((run) => !heading.some((m) => m.r0 <= run.r0 && run.r0 <= m.r1))
    const single = rows.map((row) => [...row])
    for (const m of runs) single[m.r0].fill('', m.c0, m.c1 + 1) // a merged text does not widen its columns
    const { widths, fontSize } = fitTable(single, columnWidths(single), 728.5, 481.9) // A4 landscape inside 2 cm margins
    items.push({ kind: 't', rows, headerCount, spanRows: new Set(), widths, merges: [...heading, ...runs], ...(fontSize < 13 && { fontSize }) })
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
