import { buildSections, firstDataRow, isSectionRow, type Section, type Table } from '../docx/parseDocx'
import type { DocResult } from '../extract'
import { COURT_REPORT, detectRoles, type Template } from '../report/template'
import { headerCount, readXlsx } from './xlsx'

const filled = (row: string[]) => row.some((cell) => cell.trim())

function reportTable(rows: Table, exported: boolean, template: Template): Table {
  const header = rows[0]
  const extra = header.at(-2) === 'Thẩm phán (theo báo cáo)' && header.at(-1) === 'Đơn vị'
  const width = header.length - (extra ? 2 : 0)
  const count = headerCount(rows)
  const table = rows.map((row) => extra ? row.slice(0, width) : [...row])

  // ExcelJS repeats the master cell across merged two-line headers.
  if (exported && count === 2) {
    const [top, bottom] = table
    for (let c = width - 1; c >= 0; c--) {
      if (bottom[c] === top[c]) bottom[c] = ''
      else if (c && top[c] === top[c - 1]) top[c] = ''
    }
  }
  if (extra) {
    const { judge } = detectRoles(table.slice(0, count), template)
    if (judge >= 0) {
      for (let i = count; i < table.length; i++) {
        if (!table[i][judge]?.trim()) table[i][judge] = rows[i][width] ?? ''
      }
    }
  }
  return table
}

const single = (row: string[]) => !!row[0]?.trim() && new Set(row.map((v) => v.trim()).filter(Boolean)).size === 1

/**
 * A list kept by hand in Excel: letterhead above the "STT" row, and group titles ("THẨM PHÁN …", "II. HÌNH SỰ")
 * between the cases. Returns undefined for a plain table, which needs none of this.
 */
function groupedList(title: string, rows: Table): Section[] | undefined {
  const head = rows.findIndex((r) => /^(stt|tt|số\s*tt)$/i.test(r[0]?.trim() ?? ''))
  if (head < 0 || head > firstDataRow(rows, rows.length)) return
  const used = rows.slice(head).filter(filled)
  // merged letterhead cells can reach past the table
  const width = Math.max(...used.filter((r) => !single(r)).map((r) => r.findLastIndex((v) => v.trim()) + 1))
  const list = used.map((r) => (single(r) ? [r[0], ...Array(width - 1).fill('')] : r.slice(0, width)))
  // Only a title that leads to a case is a group; signatures below the table are not.
  const spanRows = new Set<number>()
  for (let i = list.length - 2; i > 0; i--) {
    if (single(list[i]) && isSectionRow(list[i][0]) && (spanRows.has(i + 1) || /^\d+\.?$/.test(list[i + 1][0].trim()))) spanRows.add(i)
  }
  if (spanRows.size) return buildSections([{ kind: 'h', h: { level: 1, title } }, { kind: 't', rows: list, spanRows }])
  // one title line above the table is handled by the caller
  return rows.slice(0, head).filter(filled).length > 1 ? [{ title, tables: [list] }] : undefined
}

export function sheetsToReportSections(sections: Section[], template: Template = COURT_REPORT): Section[] {
  return sections.filter((s) => s.title !== 'Thống kê').flatMap((s) => {
    const grouped = s.tables.length === 1 && groupedList(s.title, s.tables[0])
    if (grouped) return grouped
    let title = s.title
    const tables: Table[] = []
    for (const rows of s.tables) {
      let start = rows.findIndex(filled)
      if (start < 0) continue
      const values = new Set(rows[start].map((v) => v.trim()).filter(Boolean))
      const exported = start === 0 && values.size === 1 && rows.length > 2 && !filled(rows[1])
      if (exported) title = rows[0].find((v) => v.trim())!.trim()
      if (values.size === 1 && start + 1 < rows.length) start++
      while (start < rows.length && !filled(rows[start])) start++
      if (start < rows.length) tables.push(reportTable(rows.slice(start), exported, template))
    }
    return { title, tables }
  })
}

export async function readReportXlsx(data: ArrayBuffer, template: Template = COURT_REPORT): Promise<DocResult> {
  return { sections: sheetsToReportSections(await readXlsx(data), template), info: {} }
}
