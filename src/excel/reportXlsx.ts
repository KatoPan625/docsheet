import type { Section, Table } from '../docx/parseDocx'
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

export function sheetsToReportSections(sections: Section[], template: Template = COURT_REPORT): Section[] {
  return sections.filter((s) => s.title !== 'Thống kê').map((s) => {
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
