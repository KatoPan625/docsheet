import ExcelJS from 'exceljs'
import { cellText } from './cellText'
import { loadWorkbook } from './loadWorkbook'
import { lineCount, textWidth, wordWidth } from './textWidth'
import { isSttHeading, type Row } from '../merge/merge'
import { type CellOcr, columnCount, isDataRow, sheetNames, type Section, type Table } from '../docx/parseDocx'

export const FONT = { name: 'Times New Roman', size: 13 }

/** Sheet = rows of all tables in a section, stacked with one blank row between. */
export interface Sheet {
  cells?: ({ origin: Row['origin']; col: number; ocr?: CellOcr } | undefined)[][]
  name: string // ≤31 chars (Excel)
  longName?: string // ≤100 chars (Google Sheets)
  rows: string[][]
  headerRows: number[] // 0-based indexes of column-header rows (bold, centered)
  hasTitle?: boolean // row 0 is the full section title
  marks?: Mark[] // cells flagged by the data check
  numeric?: boolean // write digit-only cells as numbers (statistics)
}

/** A flagged cell: red = error, orange = warning; msg becomes the cell note. 0-based. */
export interface Mark {
  row: number
  col: number
  level: 'error' | 'warn'
  msg: string
}

export const MARK_ARGB = { error: 'FFF8CBCB', warn: 'FFFFE3B3' }
export const cellValue = (s: Sheet, v: string): string | number => (s.numeric && /^\d+$/.test(v) ? Number(v) : v)

/** Header lines of a table = rows before the first case, numbered ("1", "2."…) or not, 1 to 3 lines. */
export function headerCount(t: Table): number {
  const i = t.findIndex((r) => /^\d+\.?$/.test((r[0] ?? '').trim()) || isDataRow(r))
  return i < 1 ? 1 : Math.min(i, 3)
}

export function sectionsToSheets(sections: Section[]): Sheet[] {
  const titles = sections.map((s) => s.title)
  const names = sheetNames(titles)
  const longNames = sheetNames(titles, 100)
  return sections.map((s, i) => {
    // full section title on top, since sheet names are shortened
    const rows: string[][] = [[s.title]]
    const headerRows: number[] = []
    s.tables.forEach((t) => {
      rows.push([])
      for (let h = 0; h < Math.min(headerCount(t), t.length); h++) headerRows.push(rows.length + h)
      for (const row of t) rows.push(row)
    })
    return { name: names[i], longName: longNames[i], rows, headerRows, hasTitle: true }
  })
}

export interface Merge {
  r0: number
  c0: number
  r1: number
  c1: number
} // 0-based, inclusive

/**
 * Rebuild Word's merged header cells for a 2-line header:
 * empty cell below → merge down ("STT"); empty cells to the right on top while the line below
 * has sub-titles → merge across ("Trường hợp đã ra quyết định…" over two sub-columns).
 * A heading merged in Excel is read once per cell instead: equal texts side by side or below each other are one cell.
 */
export function headerMerges(s: Sheet): Merge[] {
  const out: Merge[] = []
  const head = new Set(s.headerRows)
  const at = (r: number, c: number) => out.find((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1)
  for (const r of s.headerRows) {
    s.rows[r].forEach((v, c, row) => {
      if (!v.trim() || at(r, c)) return
      let r1 = r
      let c1 = c
      while (head.has(r1 + 1) && s.rows[r1 + 1][c] === v) r1++
      // each column keeps its own name in the last line, and "Họ tên" of two parties under two headings stays two cells
      const joins = (next: number) => row[next] === v && !at(r, next) && (!head.has(r - 1) || (at(r - 1, c) && at(r - 1, c) === at(r - 1, next)))
        && s.rows.slice(r, r1 + 1).every((x) => x[next] === v)
      if (head.has(r1 + 1)) while (joins(c1 + 1)) c1++
      if (r1 > r || c1 > c) out.push({ r0: r, c0: c, r1, c1 })
    })
  }
  for (const r of s.headerRows) {
    if (!s.headerRows.includes(r + 1)) continue
    const top = s.rows[r]
    const bot = s.rows[r + 1]
    const width = Math.max(top.length, bot.length)
    let start = -1
    for (let c = 0; c <= width; c++) {
      const t = (top[c] ?? '').trim()
      const b = (bot[c] ?? '').trim()
      const taken = c === width || at(r, c) // also merged down from the line above in a 3-line header
      if (!taken && !t && b && start >= 0) continue // still inside the span
      if (start >= 0 && c - 1 > start) out.push({ r0: r, c0: start, r1: r, c1: c - 1 })
      start = !taken && t && b ? c : -1
      if (!taken && t && !b) out.push({ r0: r, c0: c, r1: r + 1, c1: c })
    }
  }
  return out
}

const border = { style: 'thin' } as const
const POINTS = 5.25 // one unit of Excel column width

/** The sheet's only table: its header lines follow each other and the cases run to the end. */
export function onlyTable(s: Sheet): { header: number; last: number } | undefined {
  const last = s.headerRows.at(-1)
  if (last === undefined || s.numeric || s.headerRows.some((r, i) => r !== s.headerRows[0] + i)) return
  return s.rows.slice(last + 1).every((r) => r.length) ? { header: s.headerRows[0], last } : undefined
}

/** Row numbers of a list, stored as real numbers so that they sort 1, 2, 10. */
export const isSttColumn = (s: Sheet, header: number, c: number) => c === 0 && (s.rows[header][0]?.trim() === '#' || isSttHeading(s.rows[header][0]))
export const sttValue = (v: string): string | number => (/^[1-9]\d{0,5}$/.test(v) ? Number(v) : v)

const FULL_DATE = /^(\d{2})\/(\d{2})\/(\d{4})$/
function realDate(text: string): Date | undefined {
  const m = FULL_DATE.exec(text)
  if (!m) return
  const date = new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]))
  return +m[3] >= 1900 && date.getUTCDate() === +m[1] && date.getUTCMonth() === +m[2] - 1 ? date : undefined
}

// Total width of a sheet. Printed on one landscape A4 page width, size 13 then comes out at about 9.5.
const PAGE_UNITS = 200

/** Column widths in Excel units: the longest word first, then whatever makes the rows shortest. */
export function columnWidths(s: Sheet, count: number): number[] {
  const heads = new Set(s.headerRows)
  const rows = s.rows.map((r, i) => ({ r, bold: heads.has(i) ? 1.1 : 1 })).filter(({ r }, i) => r.length && !(s.hasTitle && i === 0))
  // width of every line of every cell, in points
  const lines = Array.from({ length: count }, (_, c) => rows.map(({ r, bold }) => (r[c] ?? '').split('\n').map((l) => textWidth(l) * bold)))
  const units = (points: number) => Math.ceil((points + 8) / POINTS)
  const widths: number[] = []
  const limits: number[] = []
  for (let c = 0; c < count; c++) {
    const word = rows.reduce((n, { r, bold }) => Math.max(n, wordWidth(r[c] ?? '') * bold), 22)
    // Headings may wrap to about three lines; they must not widen a column of short values.
    const natural = rows.reduce((n, { bold }, i) => Math.max(n, Math.max(...lines[c][i]) / (bold > 1 ? 3 : 1)), 0)
    limits.push(Math.min(60, units(Math.max(word, natural))))
    widths.push(Math.min(limits[c], 45, units(word)))
  }
  const height = (c: number, row: number, width: number) => {
    let n = 0
    for (const w of lines[c][row]) n += Math.max(1, Math.ceil(w / (width * POINTS - 8)))
    return n
  }
  const heights = widths.map((w, c) => rows.map((_, i) => height(c, i, w)))
  const text = lines.map((cells) => cells.reduce((sum, ls) => sum + ls.reduce((a, b) => a + b, 0), 0))
  const step = 3
  for (let left = PAGE_UNITS - widths.reduce((a, b) => a + b, 0); left >= step; left -= step) {
    const tallest = rows.map((_, i) => {
      let first = 0
      let second = 0
      for (let c = 0; c < count; c++) {
        if (heights[c][i] > first) [first, second] = [heights[c][i], first]
        else if (heights[c][i] > second) second = heights[c][i]
      }
      return { first, second }
    })
    let best = -1
    let bestGain = 0
    for (let c = 0; c < count; c++) {
      if (widths[c] >= limits[c]) continue
      // Lines saved over the whole sheet; the amount of wrapped text decides between equal columns.
      let gain = (0.05 * text[c]) / POINTS * (1 / widths[c] - 1 / (widths[c] + step))
      rows.forEach((_, i) => {
        const { first, second } = tallest[i]
        if (heights[c][i] === first && second < first) gain += first - Math.max(second, height(c, i, widths[c] + step))
      })
      if (gain > bestGain) [best, bestGain] = [c, gain]
    }
    if (best < 0) break
    widths[best] = Math.min(limits[best], widths[best] + step)
    heights[best] = rows.map((_, i) => height(best, i, widths[best]))
  }
  return widths
}

/** A longer cell makes Excel "repair" the file and Google refuse the data. */
export function checkCellLength(sheets: Sheet[], max: number) {
  for (const s of sheets) {
    for (const [i, r] of s.rows.entries()) {
      const c = r.findIndex((v) => v.length > max)
      if (c >= 0) throw new Error(`Ô ở dòng ${i + 1}, cột ${c + 1} của sheet "${s.name}" dài hơn ${max.toLocaleString('vi-VN')} ký tự. Hãy rút ngắn ô này rồi làm lại`)
    }
  }
}

export async function sheetsToXlsx(sheets: Sheet[]): Promise<Blob> {
  checkCellLength(sheets, 32_767)
  const wb = new ExcelJS.Workbook()
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name)
    s.rows.forEach((r) => ws.addRow(r.map((v) => cellValue(s, v))))
    const heads = new Set(s.headerRows)
    const width = columnCount(s.rows.slice(s.hasTitle ? 1 : 0))
    const table = onlyTable(s)
    if (table) {
      const body = s.rows.slice(table.last + 1)
      for (let c = 0; c < width; c++) {
        // Real numbers and dates sort and filter correctly in Excel. Mixed columns stay as text.
        const values = body.map((r) => r[c] ?? '')
        const stt = isSttColumn(s, table.header, c)
        const dates = values.some(Boolean) && values.every((v) => !v || realDate(v))
        if (!stt && !dates) continue
        values.forEach((v, i) => {
          const cell = ws.getCell(table.last + 2 + i, c + 1)
          if (stt) cell.value = sttValue(v)
          else if (dates && v) {
            cell.value = realDate(v)!
            cell.numFmt = 'dd/mm/yyyy'
          }
        })
      }
      ws.views = [{ state: 'frozen', ySplit: table.last + 1 }]
      if (body.length) ws.autoFilter = { from: { row: table.last + 1, column: 1 }, to: { row: s.rows.length, column: width } }
      // shortcut: a tab named "H'Mẫu" prints its heading on the first page only, until ExcelJS doubles the quote: Excel refuses the file otherwise
      if (!s.name.includes("'")) ws.pageSetup.printTitlesRow = `${table.header + 1}:${table.last + 1}`
    }
    Object.assign(ws.pageSetup, {
      paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
    })
    s.rows.forEach((r, i) => {
      if (!r.length || (s.hasTitle && i === 0)) return
      const row = ws.getRow(i + 1)
      for (let c = 1; c <= width; c++) {
        const cell = row.getCell(c)
        cell.font = { ...FONT }
        cell.border = { top: border, left: border, bottom: border, right: border }
        if (heads.has(i)) {
          cell.font = { ...FONT, bold: true }
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EEF7' } }
        } else {
          const centered = !s.numeric && (typeof cell.value === 'number' || cell.value instanceof Date)
          cell.alignment = { vertical: 'top', wrapText: true, ...(centered && { horizontal: 'center' as const }) }
        }
      }
    })
    for (const m of headerMerges(s)) ws.mergeCells(m.r0 + 1, m.c0 + 1, m.r1 + 1, m.c1 + 1)
    // one note per cell even when several checks flag it
    const notes = new Map<string, Mark[]>()
    for (const m of s.marks ?? []) notes.set(`${m.row},${m.col}`, [...(notes.get(`${m.row},${m.col}`) ?? []), m])
    for (const ms of notes.values()) {
      const cell = ws.getCell(ms[0].row + 1, ms[0].col + 1)
      const level = ms.some((m) => m.level === 'error') ? 'error' : 'warn'
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: MARK_ARGB[level] } }
      cell.note = ms.map((m) => m.msg).join('\n')
    }
    const widths = columnWidths(s, width)
    widths.forEach((w, i) => (ws.getColumn(i + 1).width = w))
    // Excel does not grow rows for wrapped text in generated files: estimate line count per row
    s.rows.forEach((r, i) => {
      if (!r.length || (s.hasTitle && i === 0)) return
      const lines = Math.max(1, ...r.map((text, c) => lineCount(text, (widths[c] * POINTS - 6) / (heads.has(i) ? 1.1 : 1))))
      ws.getRow(i + 1).height = Math.min(409, lines * 17 + 4) // Times 13 ≈ 17pt per line; 409 = Excel max
    })
    if (s.hasTitle) {
      // title row: one long line spilling over the empty cells, no wrap/border
      const title = ws.getCell('A1')
      title.font = { ...FONT, bold: true }
      title.alignment = { wrapText: false }
      title.border = {}
    }
  }
  const buf = await wb.xlsx.writeBuffer()
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
}

const MAX_GAP = 1000 // blank rows kept between two filled ones

/** .xlsx → sections (one per worksheet, one table each) so it can be compared like a docx. */
export async function readXlsx(data: ArrayBuffer): Promise<Section[]> {
  const wb = await loadWorkbook(data)
  return wb.worksheets.map((ws) => {
    const rows: Table = []
    const columns = ws.columnCount // counted over all rows on every call
    let next = 1
    // rows without values are skipped here: formatted blank rows can reach row 1 048 576
    ws.eachRow((row, number) => {
      const gap = Math.min(number - next, MAX_GAP)
      for (let i = 0; i < gap; i++) rows.push(Array<string>(columns).fill(''))
      const cells: string[] = []
      for (let c = 1; c <= columns; c++) cells.push(cellText(row.getCell(c), true).trim())
      rows.push(cells)
      next = number + 1
    })
    return { title: ws.name, tables: rows.length ? [rows] : [] }
  })
}
