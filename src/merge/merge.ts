import type { TableConfs, ReportInfo, Section, Table } from '../docx/parseDocx'
import { editDistance, fold, isDataRow, numbered, startsData } from '../docx/parseDocx'
import { detectRoles, type Roles, type Template } from '../report/template'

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
  gap?: { from: number; to: number } // rows may be missing before this one: the file's own STT jumps from → to
}

/** A line with text that is no row of the list: a note, total or signature under it. */
export interface Skipped {
  file: string
  title: string
  text: string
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
/** The same header read twice from a scan: a few letters differ ("Thắm phán" / "Thẩm phán"). */
const alikeOnScan = (a: Table, b: Table) => {
  const [x, y] = [a, b].map((h) => fold(headerKey(h)).replace(/[^\p{L}\p{N}|]/gu, ''))
  return a[0].length === b[0].length && editDistance(x, y) <= Math.max(x.length, y.length) * 0.15
}

/** "Danh sách … 15/12/2026: Không có." and "2. Danh sách … 15/12/2026" → same key. */
export const sectionKey = (title: string) =>
  norm(title)
    .replace(/^(?:([ivxlc]+|\d{1,2})\s*[.)\-:–]\s*)+/, '')
    .replace(/[\s:.,;-]*không có[\s.]*$/, '')
    .replace(/[\s:.]+$/, '')

/** "A | Nhóm …", "| II. Nhóm …": a group line of the list; "A | B | 1 | 2" numbers the columns and is header. */
const isGroupLine = (r: string[]) => {
  const first = (r[0] ?? '').trim()
  const rest = r.slice(1).filter((c) => c.trim())
  return first
    ? /^(?:[A-Z]|[IVXLC]+)\.?$/.test(first) && rest.some((c) => /\p{L}{2}/u.test(c))
    : rest.length === 1 && /^\s*(?:[A-Z]|[IVXLC]+)\s*[.)]\s*\p{L}{2}/u.test(rest[0])
}

/** Rows before the first numbered row are the header (1 or 2 lines). */
function splitTable(t: Table): { header: Table; data: Table } {
  let i = t.findIndex((r, k) => isDataRow(r) || (k > 0 && (isGroupLine(r) || startsData(t, k))))
  if (i < 0) i = Math.min(1, t.length) // no numbered rows: first row is the header
  return { header: t.slice(0, i), data: t.slice(i) }
}

const STT_HEADING = /^(?:(?:s(?:ố)?[\s.]*t[\s.]*t|s\s*t)(?=$|[\s(.:])|t\s*t(?=$|\s*[\d(.:]))/ // "STT", "TT", "Số TT", "ST" on a scan; not "TT giải quyết"
export const isSttHeading = (cell: string | undefined) => STT_HEADING.test(norm(cell ?? ''))

/** Where the STT written in one file jumps ahead, by table row (from 0: the list does not start at 1).
 * A number that only disagrees with both its neighbours is misread, and rows without a number fill the gap they stand in. */
function numberGaps(sections: Table[][]): Map<string[], { from: number; to: number }> {
  const gaps = new Map<string[], { from: number; to: number }>()
  const num = (r?: string[]) => (isNum(r?.[0] ?? '') ? Number.parseInt(r![0]) : 0)
  let last = 0
  for (const [t, ti] of sections.flatMap((tables) => tables.map((t, i) => [t, i] as const))) {
    const headed = isSttHeading(t[0]?.[0])
    if (!headed && !num(t[0])) continue // not a numbered list
    const { data } = splitTable(t)
    let starting = headed
    let unnumbered = 0
    for (const [i, r] of data.entries()) {
      const n = num(r)
      const isCase = r.slice(1).filter((c) => c.trim()).length >= Math.min(2, r.length - 1)
      if (!n) {
        if (isCase) unnumbered++
        continue
      }
      const next = num(data.slice(i + 1).find(num))
      const expected = (starting && (n <= last || next === 2 + unnumbered) ? 0 : last) + 1 + unnumbered
      if (n !== expected && next === expected + 1) last = expected
      else {
        if (n > expected && isCase) gaps.set(r, { from: starting && !(ti && n > last) ? 0 : expected - 1, to: n })
        last = n
      }
      starting = false
      unnumbered = 0
    }
  }
  return gaps
}

/** False for a template line left blank: "0", "...", "Không có", only the STT or only the judge's name. */
function isEntry(r: string[], { caseNo, judge }: Roles, inCaseList: boolean, otherTable: boolean, hasStt: boolean, judges: boolean): boolean {
  if (inCaseList && isGroupLine(r) && /^\D+$/.test(r[caseNo] ?? '')) return false // "I | Dân sự | 01 vụ"
  if (/[1-9]\d*\s*\/\s*\d/.test(r[caseNo] ?? '') || r.slice(1).filter((c) => c.trim()).length >= 2) return true
  const numbered = hasStt && isNum(r[0] ?? '')
  if (hasStt && /^(?:tổng|cộng)(?!\p{L})/u.test(norm(r[0] ?? ''))) return false // "Tổng cộng | 12"
  if (hasStt && SIGNATURE.test(norm(r.join(' ')))) return false
  if (inCaseList && numbered && /^\s*[1-9]\d*\s*$/.test(r[caseNo] ?? '')) return true
  if (otherTable || (inCaseList && (caseNo < 0 || !numbered))) return false // signature block or total under a list
  // one value next to the STT ("1 | Họ tên") or to a question ("Nội dung | Trả lời") is data
  return r.some((c, i) =>
    (i > 0 || !numbered) && i !== caseNo && (i !== judge || i === 0 || (numbered && (!inCaseList || judges))) &&
    (inCaseList ? /[\p{L}1-9]/u : /[\p{L}\d]/u).test(c) && !NONE.test(c.normalize('NFC').trim()))
}
const SIGNATURE = /^\(?(?:người lập|lập biểu|ký(?!\p{L})|(?:tm|kt|tl)\.|(?:(?:phó )?chánh (?:án|tòa|văn phòng)|thẩm phán|thư ký|chấp hành viên|kiểm sát viên)$)/u
const NONE = /^không( có)?[\s.]*$/i

/** The same list under two headers: equal, misread on a scan, or one with a judge column at the end. */
const sameList = (a: Table, b: Table, scan: boolean) => {
  const short = (t: Table) => (detectRoles(t).judge === t[0].length - 1 ? headerKey(t.map((r) => r.slice(0, -1))) : undefined)
  return headerKey(a) === headerKey(b) || short(a) === headerKey(b) || headerKey(a) === short(b) || (scan && alikeOnScan(a, b))
}

/** Same-titled sections of many files → one group each; header from the first file that has one.
 * A second list with other columns in the same section gets a group of its own. */
export function groupFiles(files: SourceFile[]): { groups: Group[]; warnings: string[]; skipped: Skipped[] } {
  const groups: { key: string; title: string; header: Table | null; rows: Row[] }[] = []
  const warnings: string[] = []
  const skipped: Skipped[] = []

  for (const [fi, f] of files.entries()) {
    const file = f.name.replace(/\.[^.]+$/, '').trim()
    const gaps = numberGaps(f.sections.map((s) => s.tables))
    for (const [si, s] of f.sections.entries()) {
      const key = sectionKey(s.title)
      const title = s.title.replace(/[\s:.,;-]*không có[\s.]*$/i, '')
      let g = groups.find((x) => x.key === key)!
      if (!g) groups.push((g = { key, title, header: null, rows: [] }))
      let placed = false // a table of this section already stands under a header
      s.tables.forEach((t, ti) => {
        const { header, data } = splitTable(t)
        const scan = !!s.confs?.[ti]
        const dataConfs = s.confs?.[ti]?.slice(header.length)
        let known = true
        if (header.length) {
          const same = groups.filter((x) => x.key === key)
          const match = same.find((x) => !x.header || sameList(header, x.header, scan))
          const first = data.find(numbered)
          const goesOn = header[0].length === g.header?.[0].length && (scan || alikeOnScan(header, g.header) || (!!first && Number.parseInt(first[0]) > 1))
          if (match) g = match
          else if (placed && !goesOn && (isSttHeading(header[0][0]) || first)) {
            g = { key, title: `${title} (bảng ${same.length + 1})`, header: null, rows: [] }
            groups.splice(groups.indexOf(same.at(-1)!) + 1, 0, g)
          } else {
            // the same list with one more column at the end, in another section or file
            const width = Math.min(header[0].length, g.header![0].length)
            const [a, b] = [header, g.header!].map((h) => headerKey(h.map((r) => r.slice(0, width))))
            known = width > 1 && a === b
          }
          // the header with a judge column at the end holds both
          if (!g.header || (known && header[0].length > g.header[0].length)) g.header = header
          placed = true
        }
        const roles = detectRoles(header.length ? header : g.header ?? [])
        const inCaseList = roles.caseNo >= 0 || detectRoles(g.header ?? []).caseNo >= 0
        const otherTable = !known && !data.some(numbered)
        const hasStt = inCaseList || isSttHeading((header[0] ?? g.header?.[0] ?? ['stt'])[0])
        // several judges, each alone in a numbered row: a table by judge, not the unused lines below real cases
        const alone = data.filter((r) => numbered(r) && r[roles.judge]?.trim() && r.slice(1).filter((c) => c.trim()).length === 1)
        const judges = !data.some((r) => /\d\s*\/\s*\d/.test(r[roles.caseNo] ?? '')) && new Set(alone.map((r) => r[roles.judge].trim())).size > 1
        const before = g.rows.length
        const headings = new Set((header.length ? header : g.header ?? []).map((r) => headerKey([r])))
        data.forEach((r, ri) => {
          if (headings.has(headerKey([r]))) return // the header repeated inside the table
          if (!isEntry(r, roles, inCaseList, otherTable, hasStt, judges)) {
            const says = r.some((c, i) => (i !== roles.judge || !numbered(r)) && /\p{L}/u.test(c) && !NONE.test(c.normalize('NFC').trim()))
            if (says) skipped.push({ file: f.name, title: g.title, text: r.filter((c) => c.trim()).join(' | ').replace(/\s+/g, ' ') })
            return
          }
          const rowConfs = dataConfs?.[ri]
          const origin = { file: fi, section: si, table: ti, row: header.length + ri }
          const gap = gaps.get(r)
          g.rows.push({ cells: r, confs: rowConfs, origin, file, info: f.info ?? {}, ...(gap && { gap }) })
        })
        if (!known && g.rows.length > before) warnings.push(`${f.name}: có bảng trong mục "${g.title}" khác cột với bảng đầu tiên. Hãy kiểm tra lại sheet này`)
      })
    }
  }

  return {
    skipped,
    warnings: [...new Set(warnings)],
    groups: groups.map((g) => {
      const width = g.rows.reduce((n, r) => Math.max(n, r.cells.length), g.header?.[0]?.length ?? 0)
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

/** New STT column: cases are counted 1..n, other lists only run on across files ("A", "II" stay).
 * Undefined: the first column stays as it is in the file. */
export function newNumbers(header: Table, rows: Row[], template?: Template): string[] | undefined {
  if (!isSttHeading(header[0]?.[0])) return
  const { caseNo, caseType, judge } = detectRoles(header, template)
  if (Math.max(caseNo, caseType, judge) >= 0) return rows.map((_, i) => String(i + 1))
  if (new Set(rows.map((r) => r.origin.file)).size < 2) return
  let n = 0
  return rows.map((r) => (isNum(r.cells[0]) ? String(++n) : r.cells[0]))
}

/** Group → one table with its new STT. A group with no cases keeps its header. */
export function groupToSection(g: Group): Section {
  const stt = newNumbers(g.header, g.rows)
  const rows = g.rows.map((r, i) => (stt ? [stt[i], ...r.cells.slice(1)] : r.cells))
  return { title: g.title, tables: [[...g.header, ...rows]] }
}

export function mergeFiles(files: SourceFile[]): { sections: Section[]; warnings: string[]; groups: Group[] } {
  const { groups, warnings } = groupFiles(files)
  return { sections: groups.map(groupToSection), warnings, groups }
}
