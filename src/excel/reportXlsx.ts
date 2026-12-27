import { buildSections, columnCount, fold, isListHeader, isSectionRow, judgeOf, listHeaderIndex, numbered, onlyText, ROMAN, type Section, type Table } from '../docx/parseDocx'
import type { DocResult } from '../extract'
import { STATS_TITLE } from '../report/report'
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

/** Columns where one case has several values, one per row: its parties and what is said about each of them. */
const PERSON = /\bsinh\b|\btuoi\b|gioi tinh|que quan|cu tru|thuong tru|nghe nghiep|chuc vu|can cuoc|cccd|cmnd|dien thoai/
const PARTY = /duong su|vu viec|vu, viec|vu an|nguyen don|bi don|bi cao|bi hai|khoi kien|bi kien|lien quan|\bten\b|dia chi|toi danh|hinh phat|muc an/
/** Something about each party on its own row: "2 năm" twice is two sentences. */
const EACH = /^(?:(?:nam|ngay|noi)\b.*\bsinh\b|tuoi|gioi tinh|que quan|noi cu tru|noi thuong tru|nghe nghiep|chuc vu|(?:so )?(?:can cuoc|cccd|cmnd)|(?:so )?dien thoai|dia chi|toi danh|(?:muc )?hinh phat|muc an)/

/**
 * One case written over several rows (STT and case number merged or left blank, each party on its own row)
 * becomes one row; otherwise every party would count as a case.
 */
function joinCases(rows: Table, template: Template): Table {
  const first = rows.findIndex(numbered)
  if (first < 1) return rows
  const { caseNo, caseType, judge } = detectRoles(rows.slice(0, first), template)
  if (caseNo < 0) return rows
  const headings = Array.from({ length: columnCount(rows) }, (_, c) => fold(rows.slice(0, first).map((r) => r[c] ?? '').join(' ')).replace(/\s+/g, ' ').trim())
  // what belongs to one case only: its judge, type, dates and numbers
  const single = (c: number, value = '') => !PERSON.test(headings[c]) && (
    c === judge || c === caseType || /\bngay\b|thu ly|\btl(?:st|pt)?\b|^(?:so|ma|nam)\b|\bso$/.test(headings[c]) || /\d\s*\/\s*\d{4}/.test(value))
  const last = rows.findLastIndex(numbered)
  const text = (r: string[], c: number) => (r[c] ?? '').trim()
  const isTitle = (r: string[]) => {
    const values = r.filter((v) => v.trim())
    return values.length === 1 && (ROMAN.test(values[0]) || !!judgeOf(values[0]) || /^\s*(tổng|cộng)/i.test(values[0].normalize('NFC')))
  }
  const nextStt: number[] = [] // the STT of the row itself or the first one below it
  for (let i = rows.length - 1; i >= first; i--) nextStt[i] = numbered(rows[i]) ? Number.parseInt(rows[i][0]) : nextStt[i + 1] ?? 0
  const out = rows.slice(0, first)
  let at = -1 // the current case in `out`
  let start: string[] = [] // its first row as written
  const joined = new Map<number, string[][]>() // rows of each joined case, as written
  rows.slice(first).forEach((r, k) => {
    const [stt, no] = [text(r, 0), text(r, caseNo)]
    const known = !!no && !/^\d{1,2}([/.-])\d{1,2}\1(?:\d{4}|\d{2})$/.test(no) // a date alone does not name the case: two cases can be accepted on one day
    const ownDate = !known && r.some((v, c) => v.trim() && (c === caseNo || /\bngay (?:thu ly|tl)\b/.test(headings[c])))
    // when one of those differs it is another case, also with the number missing or the same ("7" of another year)
    // Without an STT or a case number only the parties may differ, and the next STT must leave no number for this row (one value alone is no case).
    const differs = at >= 0 && r.some((_, c) => c > 0 && text(r, c) && text(out[at], c) && text(r, c) !== text(out[at], c) &&
      (single(c, text(r, c)) || ((!stt || !known) && !PARTY.test(headings[c]) && !PERSON.test(headings[c]))))
    const skipped = !stt && !known && at >= 0 && r.filter((v) => v.trim()).length > 1 && nextStt[first + k] > Number.parseInt(text(start, 0)) + 1
    // one STT and one date, only the defendants differ: one criminal case, also without a number
    const defendants = !!stt && at >= 0 && r.every((_, c) => !c || !text(r, c) || text(r, c) === text(start, c) || /\bbi cao\b/.test(headings[c]) || EACH.test(headings[c]))
    const goesOn = at >= 0 && !differs && !skipped && (!ownDate || defendants) && (stt
      ? numbered(r) && stt === text(start, 0) && (!no || no === text(start, caseNo))
      : no ? no === text(start, caseNo) : first + k < last && filled(r) && !isTitle(r))
    if (goesOn) {
      if (joined.has(at)) joined.get(at)!.push(r)
      else joined.set(at, [start, r])
      out[at] = out[at].map((v, c) => {
        const more = text(r, c)
        return !more || c === 0 || v.split('\n').includes(more) || v.trim() === more ? v : v.trim() ? `${v}\n${more}` : more
      })
      return
    }
    if (numbered(r) || no) [at, start] = [out.length, r]
    else if (filled(r)) at = -1
    out.push(r)
  })
  // one line per party in every column that tells them apart, so that each keeps the own values
  const height = (v: string) => v.split('\n').length
  for (const [i, own] of joined) {
    const heights = own.map((r) => Math.max(...r.map((v, c) => (PARTY.test(headings[c]) || PERSON.test(headings[c]) ? height(v.trim()) : 1))))
    out[i] = out[i].map((v, c) => {
      const lines = own.map((r) => text(r, c))
      return !c || single(c) || (lines[0] && !EACH.test(headings[c]) && lines.every((l) => !l || l === lines[0])) ? v : lines.map((l, k) => l + '\n'.repeat(Math.max(0, heights[k] - height(l)))).join('\n').trimEnd()
    })
  }
  return out
}

/**
 * A list kept by hand in Excel: letterhead above the "STT" row, and group titles ("THẨM PHÁN …", "II. HÌNH SỰ")
 * between the cases. Returns undefined for a plain table, which needs none of this.
 */
function groupedList(title: string, rows: Table, template: Template): Section[] | undefined {
  const head = listHeaderIndex(rows)
  if (head < 0) return
  const used = rows.slice(head).filter(filled)
  // merged letterhead cells can reach past the table
  const width = used.reduce((n, r) => (onlyText(r) ? n : Math.max(n, r.findLastIndex((v) => v.trim()) + 1)), 1)
  const list = joinCases(used.map((r) => (onlyText(r) ? [r[0], ...Array(width - 1).fill('')] : r.slice(0, width))), template)
  // Only a title that leads to a case is a group; signatures below the table are not.
  const spanRows = new Set<number>()
  for (let i = list.length - 2; i > 0; i--) {
    if (onlyText(list[i]) && isSectionRow(list[i][0]) && (spanRows.has(i + 1) || isListHeader(list[i + 1]) || judgeOf(onlyText(list[i + 1])) || /^\d+\.?$/.test(list[i + 1][0].trim()))) spanRows.add(i)
  }
  if (spanRows.size || list.some((r) => judgeOf(onlyText(r)))) return buildSections([{ kind: 'h', h: { level: 1, title } }, { kind: 't', rows: list, spanRows }])
  // one title line above the table is handled by the caller
  return rows.slice(0, head).filter(filled).length > 1 ? [{ title, tables: [list] }] : undefined
}

export function sheetsToReportSections(sections: Section[], template: Template = COURT_REPORT): Section[] {
  // our own statistics are counted again; a list that someone else named "Thống kê" is data
  return sections.filter((s) => s.title !== 'Thống kê' || s.tables[0]?.[0]?.[0] !== STATS_TITLE).flatMap((s) => {
    const grouped = s.tables.length === 1 && groupedList(s.title, s.tables[0], template)
    if (grouped) return grouped
    let title = s.title
    const tables: Table[] = []
    for (const rows of s.tables) {
      let start = rows.findIndex(filled)
      if (start < 0) continue
      const values = new Set(rows[start].map((v) => v.trim()).filter(Boolean))
      const exported = start === 0 && values.size === 1 && rows.length > 2 && !filled(rows[1])
      if (exported) title = rows[0].find((v) => v.trim())!.trim()
      // in a one-column list the first row is the heading, not a title
      if (values.size === 1 && start + 1 < rows.length && rows.some((r) => new Set(r.filter((v) => v.trim())).size > 1)) start++
      while (start < rows.length && !filled(rows[start])) start++
      if (start < rows.length) tables.push(joinCases(reportTable(rows.slice(start), exported, template), template))
    }
    return { title, tables }
  })
}

export async function readReportXlsx(data: ArrayBuffer, template: Template = COURT_REPORT): Promise<DocResult> {
  return { sections: sheetsToReportSections(await readXlsx(data), template), info: {} }
}
