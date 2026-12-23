import type { TableConfs, ReportInfo, Section, Table } from '../docx/parseDocx'
import { detectRoles } from '../report/template'

export interface SourceFile {
  name: string
  sections: Section[]
  info?: ReportInfo
}

/** One case row with where it came from. */
export interface Row {
  cells: string[]
  origin: { file: number; section: number; table: number; row: number }
  confs?: TableConfs[number]
  file: string // file name without extension
  info: ReportInfo
}

/** All rows of one section title across files. */
export interface Group {
  title: string
  header: Table // padded to the group width
  rows: Row[]
}

const isNum = (s: string) => /^\d+\.?$/.test(s.trim())
const norm = (s: string) => s.normalize('NFC').replace(/\s+/g, ' ').trim().toLocaleLowerCase('vi')
const headerKey = (header: Table) => header.map((r) => norm(r.join('|'))).join('\n')

/** "Danh sách … 15/12/2026: Không có." and "2. Danh sách … 15/12/2026" → same key. */
export const sectionKey = (title: string) =>
  norm(title)
    .replace(/^(?:([ivxlc]+|\d{1,2})\s*[.)\-:–]\s*)+/, '')
    .replace(/[\s:.,;-]*không có[\s.]*$/, '')
    .replace(/[\s:.]+$/, '')

/** Rows before the first numbered row are the header (1 or 2 lines). */
function splitTable(t: Table): { header: Table; data: Table } {
  let i = t.findIndex((r) => isNum(r[0] ?? ''))
  if (i < 0) i = Math.min(1, t.length) // no numbered rows: first row is the header
  return { header: t.slice(0, i), data: t.slice(i) }
}

/** Same-titled sections of many files → one group each; header from the first file that has one. */
export function groupFiles(files: SourceFile[]): { groups: Group[]; warnings: string[] } {
  const groups = new Map<string, { title: string; header: Table | null; rows: Row[] }>()
  const warnings: string[] = []

  for (const [fi, f] of files.entries()) {
    const file = f.name.replace(/\.[^.]+$/, '').trim()
    for (const [si, s] of f.sections.entries()) {
      const key = sectionKey(s.title)
      let g = groups.get(key)
      if (!g) {
        g = { title: s.title.replace(/[\s:.,;-]*không có[\s.]*$/i, ''), header: null, rows: [] }
        groups.set(key, g)
      }
      s.tables.forEach((t, ti) => {
        const { header, data } = splitTable(t)
        const dataConfs = s.confs?.[ti]?.slice(header.length)
        if (!g.header && header.length) g.header = header
        else if (g.header && header.length && headerKey(header.map((r) => r.slice(0, -1))) === headerKey(g.header) && header[0].length === g.header[0].length + 1)
          g.header = header // the same list, here with a judge column at the end
        else if (g.header && header.length && headerKey(header) !== headerKey(g.header) && headerKey(g.header.map((r) => r.slice(0, -1))) !== headerKey(header))
          warnings.push(`${f.name}: cột của mục "${g.title}" khác file đầu tiên — kiểm tra lại sheet gộp`)
        const { caseNo } = detectRoles(header.length ? header : g.header ?? [])
        data.forEach((r, ri) => {
          // template placeholder ("0", "...", or only STT / only the judge's name filled): not a case
          const hasCaseNo = /[1-9]\d*\s*\/\s*\d/.test(r[caseNo] ?? '')
          if (!hasCaseNo && r.slice(1).filter((c) => c.trim()).length < 2) return
          const rowConfs = dataConfs?.[ri]
          const origin = { file: fi, section: si, table: ti, row: header.length + ri }
          g.rows.push({ cells: r, confs: rowConfs, origin, file, info: f.info ?? {} })
        })
      })
    }
  }

  return {
    warnings,
    groups: [...groups.values()].map((g) => {
      const width = Math.max(g.header?.[0]?.length ?? 0, ...g.rows.map((r) => r.cells.length))
      const pad = (r: string[]) => [...r, ...Array(Math.max(0, width - r.length)).fill('')]
      const padC = (c?: TableConfs[number]) =>
        c ? [...c, ...Array(Math.max(0, width - c.length)).fill(undefined)] : undefined
      return {
        title: g.title,
        header: (g.header ?? [Array(width).fill('')]).map(pad),
        rows: g.rows.map((r) => (r.confs ? { ...r, cells: pad(r.cells), confs: padC(r.confs) } : { ...r, cells: pad(r.cells) })),
      }
    }),
  }
}

/** Group → one table, STT renumbered 1..n. A group with no cases keeps its header. */
export function groupToSection(g: Group): Section {
  const sttCol = norm(g.header[0]?.[0] ?? '') === 'stt'
  const rows = g.rows.map((r, i) => (sttCol ? [String(i + 1), ...r.cells.slice(1)] : r.cells))
  return { title: g.title, tables: [[...g.header, ...rows]] }
}

export function mergeFiles(files: SourceFile[]): { sections: Section[]; warnings: string[]; groups: Group[] } {
  const { groups, warnings } = groupFiles(files)
  return { sections: groups.map(groupToSection), warnings, groups }
}
