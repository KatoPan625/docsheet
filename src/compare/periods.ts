import type { Sheet } from '../excel/xlsx'
import { sectionKey, type Group, type Row } from '../merge/merge'
import { caseKey, factsOf, type Facts } from '../report/report'
import { caseDateColumn, COURT_REPORT, detectRoles, type Template } from '../report/template'

type Period = 'Kỳ trước' | 'Kỳ sau'
type Entry = Facts & { section: string; file: string }

export interface PeriodResult {
  added: Entry[]
  removed: Entry[]
  moved: (Entry & { before: string; after: string })[]
  kept: number
  noCaseNo: (Entry & { period: Period; row: Row })[]
  sameList?: [string, string] // two different names taken for one list
}

const titleKey = (title: string) => sectionKey(title)
  .replace(/\b\d{1,2}\s*[./-]\s*\d{1,2}\s*[./-]\s*\d{2,4}\b/g, '')
  .replace(/\b\d{1,2}\s+tháng\s+\d{1,2}\s+năm\s+\d{4}\b/g, '')
  .replace(/(?<![\p{L}\p{N}_])(?:(?:tháng\s+\d{1,2}|quý\s+(?:[1-4]|iv|iii?|i))\s*(?:\/|năm\s+)\s*|năm\s+)\d{4}(?![\p{L}\p{N}_])/gu, '')
  .replace(/\s+/g, ' ').trim()

function indexCases(groups: Group[], period: Period, missing: PeriodResult['noCaseNo'], template: Template) {
  const cases = new Map<string, { entry: Entry; titles: Map<string, string>; files: Set<string> }>()
  let hasColumn = false
  for (const group of groups) {
    const roles = detectRoles(group.header, template)
    if (roles.caseNo >= 0) hasColumn = true
    const dateCol = caseDateColumn(group.header, roles.caseNo)
    const title = titleKey(group.title)
    for (const row of group.rows) {
      const entry = { ...factsOf(row, roles, template, dateCol), section: group.title, file: row.file }
      // a bare "45" is unique only together with its date
      const key = caseKey(entry.caseNo) && caseKey(/\/\s*\d{4}/.test(entry.caseNo) ? entry.caseNo : `${entry.caseNo} ${entry.caseDate}`)
      if (!key) {
        missing.push({ ...entry, period, row })
        continue
      }
      const item = cases.get(key) ?? { entry, titles: new Map<string, string>(), files: new Set<string>() }
      item.titles.set(title, group.title)
      item.files.add(row.file)
      cases.set(key, item)
    }
  }
  if (!hasColumn) throw new Error(period + ' không có mục nào có cột số thụ lý')
  for (const { entry, titles, files } of cases.values()) {
    entry.section = [...titles.values()].join('\n')
    entry.file = [...files].join('\n')
  }
  return cases
}

export function comparePeriods(before: Group[], after: Group[], template: Template = COURT_REPORT): PeriodResult {
  const result: PeriodResult = { added: [], removed: [], moved: [], kept: 0, noCaseNo: [] }
  const prev = indexCases(before, 'Kỳ trước', result.noCaseNo, template)
  const next = indexCases(after, 'Kỳ sau', result.noCaseNo, template)
  // One list per period: another name for the list does not mean that its cases moved.
  const single = before.length === 1 && after.length === 1
  if (single && titleKey(before[0].title) !== titleKey(after[0].title)) result.sameList = [before[0].title, after[0].title]
  for (const [key, { entry, titles }] of next) {
    const old = prev.get(key)
    if (!old) result.added.push(entry)
    else if (single || (old.titles.size === titles.size && [...titles.keys()].every((t) => old.titles.has(t)))) result.kept++
    else result.moved.push({ ...entry, before: old.entry.section, after: entry.section })
  }
  for (const [key, { entry }] of prev) {
    if (!next.has(key)) result.removed.push(entry)
  }
  return result
}

export function periodSheets(result: PeriodResult): Sheet[] {
  const sheet = (name: string, rows: string[][]): Sheet => ({ name, rows, headerRows: [0] })
  const header = ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán']
  const cells = (e: Entry, i: number) => [String(i + 1), e.caseNo, e.caseType, e.judge]
  const cases = (name: string, entries: Entry[]) => sheet(name, [
    [...header, 'Mục', 'File nguồn'],
    ...entries.map((e, i) => [...cells(e, i), e.section, e.file]),
  ])
  return [
    sheet('Tóm tắt', [
      ['Trạng thái', 'Số lượng'],
      ['Hồ sơ mới', String(result.added.length)],
      ['Không còn trong danh sách', String(result.removed.length)],
      ['Chuyển mục', String(result.moved.length)],
      ['Giữ nguyên mục', String(result.kept)],
      ['Dòng thiếu số thụ lý', String(result.noCaseNo.length)],
    ]),
    cases('Hồ sơ mới', result.added),
    cases('Không còn trong danh sách', result.removed),
    sheet('Chuyển mục', [
      [...header, 'Mục trước', 'Mục sau', 'File nguồn'],
      ...result.moved.map((e, i) => [...cells(e, i), e.before, e.after, e.file]),
    ]),
    sheet('Thiếu số thụ lý', [
      [...header, 'Mục', 'File nguồn', 'Kỳ', 'STT gốc'],
      ...result.noCaseNo.map((e, i) => [...cells(e, i), e.section, e.file, e.period, e.row.cells[0] ?? '']),
    ]),
  ]
}
