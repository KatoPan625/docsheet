import ExcelJS from 'exceljs'
import { cellText } from './cellText'
import type { Row } from '../merge/merge'
import { type CellOcr, sheetNames, type Section, type Table } from '../docx/parseDocx'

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

/** Header lines of a table = rows before the first numbered row ("1", "2."…), 1 to 3 lines. */
export function headerCount(t: Table): number {
  const i = t.findIndex((r) => /^\d+\.?$/.test((r[0] ?? '').trim()))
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
      rows.push(...t)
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
 */
export function headerMerges(s: Sheet): Merge[] {
  const out: Merge[] = []
  for (const r of s.headerRows) {
    if (!s.headerRows.includes(r + 1)) continue
    const top = s.rows[r]
    const bot = s.rows[r + 1]
    const width = Math.max(top.length, bot.length)
    let start = -1
    for (let c = 0; c <= width; c++) {
      const t = (top[c] ?? '').trim()
      const b = (bot[c] ?? '').trim()
      if (c < width && !t && b && start >= 0) continue // still inside the span
      if (start >= 0 && c - 1 > start) out.push({ r0: r, c0: start, r1: r, c1: c - 1 })
      start = c < width && t && b ? c : -1
      if (c < width && t && !b) out.push({ r0: r, c0: c, r1: r + 1, c1: c })
    }
  }
  return out
}

const border = { style: 'thin' } as const

export async function sheetsToXlsx(sheets: Sheet[]): Promise<Blob> {
  const wb = new ExcelJS.Workbook()
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name)
    s.rows.forEach((r) => ws.addRow(r.map((v) => cellValue(s, v))))
    const heads = new Set(s.headerRows)
    const width = Math.max(0, ...s.rows.slice(s.hasTitle ? 1 : 0).map((r) => r.length))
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
        } else cell.alignment = { vertical: 'top', wrapText: true }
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
    for (let c = 1; c <= width; c++) {
      const longest = Math.max(
        6,
        ...s.rows
          .slice(s.hasTitle ? 1 : 0)
          .map((r) => Math.max(0, ...(r[c - 1] ?? '').split('\n').map((l) => l.length))),
      )
      // Times 13 is wider than Calibri 11 (Excel's width unit)
      ws.getColumn(c).width = Math.min(60, Math.round(longest * 1.2) + 2)
    }
    // Excel does not grow rows for wrapped text in generated files: estimate line count per row
    s.rows.forEach((r, i) => {
      if (!r.length || (s.hasTitle && i === 0)) return
      const lines = Math.max(
        1,
        ...r.map((text, c) => {
          const perLine = Math.max(1, ((ws.getColumn(c + 1).width ?? 10) - 1) / 1.2)
          return text.split('\n').reduce((n, l) => n + Math.max(1, Math.ceil(l.length / perLine)), 0)
        }),
      )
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

/** .xlsx → sections (one per worksheet, one table each) so it can be compared like a docx. */
export async function readXlsx(data: ArrayBuffer): Promise<Section[]> {
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(data)
  return wb.worksheets.map((ws) => {
    const rows: Table = []
    ws.eachRow({ includeEmpty: true }, (row) => {
      const cells: string[] = []
      for (let c = 1; c <= ws.columnCount; c++) cells.push(cellText(row.getCell(c), true).trim())
      rows.push(cells)
    })
    return { title: ws.name, tables: rows.length ? [rows] : [] }
  })
}
