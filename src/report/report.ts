import { sheetNames } from '../docx/parseDocx'
import type { Sheet } from '../excel/xlsx'
import type { Group, Row } from '../merge/merge'
import { caseDateColumn, caseTypeCode, COURT_REPORT, detectRoles, type Roles, type Template } from './template'

export interface Facts {
  judge: string // report header judge, else first line of the THẨM PHÁN cell, else file name
  unit: string
  caseType: string // short code (DS, HS…)
  year: string // year of "Số, ngày thụ lý"
  caseNo: string
  caseDate: string // text of a separate "Ngày thụ lý" column
}

export type SortKey = 'original' | 'year' | 'judge' | 'type'

export interface View {
  asOf?: string
  judges: string[] // empty = all
  caseTypes: string[]
  years: string[]
  sort: SortKey
  infoCols: boolean // add "Thẩm phán (theo báo cáo)" + "Đơn vị" columns
}

export interface Issue {
  level: 'error' | 'warn'
  sheet: string
  stt: string
  column: string
  msg: string
}

export interface Report {
  deadlines: { overdue: number; soon: number }
  sheets: Sheet[]
  issues: Issue[]
  shown: number
  total: number
  options: { judges: string[]; caseTypes: string[]; years: string[] }
}

const collator = new Intl.Collator('vi')
const NO_VALUE = '(trống)'
/** unique, Vietnamese order, "(trống)" last */
const sortVals = (xs: string[]) => [...new Set(xs.map((x) => x || NO_VALUE))].sort((a, b) => (a === NO_VALUE ? 1 : b === NO_VALUE ? -1 : collator.compare(a, b)))

export function factsOf(r: Row, roles: Roles, template: Template = COURT_REPORT, dateCol = -1): Facts {
  const cell = (i: number) => (i >= 0 ? (r.cells[i] ?? '').trim() : '')
  const caseNo = cell(roles.caseNo)
  const caseDate = cell(dateCol)
  const year =
    caseNo.match(/^\s*\d+\s*\/\s*(\d{4})\b/)?.[1] ?? // 123/2026/TLST-DS
    `${caseNo} ${caseDate}`.match(/\b\d{1,2}\/\d{1,2}\/(\d{4})\b/)?.[1] ?? // 45 ngày 10/6/2020
    ''
  const tableJudge = cell(roles.judge).split('\n')[0].trim()
  // a report signed by several judges ("A; B"): the row's own THẨM PHÁN cell says who handles the case
  const several = (r.info.judge ?? '').split(/\s*[;,]\s*/).filter(Boolean).length > 1
  return {
    judge: (several ? tableJudge || r.info.judge : r.info.judge || tableJudge) || r.file,
    unit: r.info.unit ?? '',
    caseType: caseTypeCode(cell(roles.caseType), template),
    year,
    caseNo,
    caseDate,
  }
}

/** dd/mm/yyyy that does not exist (31/02/2026, 15/13/2026) or an implausible year. */
export function badDates(text: string): string[] {
  const out: string[] = []
  for (const m of text.matchAll(/\b(\d{1,2})\/(\d{1,2})\/(\d{4})\b/g)) {
    const [d, mo, y] = [+m[1], +m[2], +m[3]]
    const dt = new Date(y, mo - 1, d)
    if (y < 1990 || y > 2100 || dt.getMonth() !== mo - 1 || dt.getDate() !== d) out.push(m[0])
  }
  return out
}

export const caseKey = (s: string) =>
  s.normalize('NFC').toLocaleLowerCase('vi').replace(/ngày/g, '').replace(/[\s.,:;–-]+/g, '')

const sortValue = (f: Facts, k: SortKey) => (k === 'year' ? f.year || '9999' : k === 'judge' ? f.judge : f.caseType)

function calendarDate(year: number, month: number, day: number) {
  const date = new Date(0)
  date.setUTCFullYear(year, month - 1, day)
  if (year > 0 && date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day) return date
}

const UNSLASHED_DATE = /(?<![\d/])(?:(\d{2})(\d{2})\/?(\d{4})|(\d{1,2})\/(\d{1,2})(\d{4}))(?![\d/])/g

/** Date-like tokens missing at least one "/" (05022025, 0502/2025, 05/022025) that form a real date in 1990-2100. */
export function unslashedDates(text: string): string[] {
  const out: string[] = []
  for (const m of text.matchAll(UNSLASHED_DATE)) {
    const d = +(m[1] ?? m[4])
    const mo = +(m[2] ?? m[5])
    const y = +(m[3] ?? m[6])
    if (y >= 1990 && y <= 2100 && calendarDate(y, mo, d)) out.push(m[0])
  }
  return out
}

export function deadlineOf(caseNoText: string, code: string, template: Template, asOf: string) {
  const rule = template.deadlines?.rules.find(r => r.code.toUpperCase() === code.toUpperCase())
  if (!rule) return
  const match = caseNoText.match(/\b(\d{1,2})\/(\d{1,2})\/(\d{4})\b/)
  const ref = asOf.match(/^(\d{4})-(\d{2})-(\d{2})$/)
  if (!match || !ref) return
  const due = calendarDate(+match[3], +match[2], +match[1])
  const today = calendarDate(+ref[1], +ref[2], +ref[3])
  if (!due || !today) return
  if (rule.unit === 'day') due.setUTCDate(due.getUTCDate() + rule.amount)
  else {
    const day = due.getUTCDate()
    // Day zero of the following month is the last day of the target month.
    due.setUTCMonth(due.getUTCMonth() + rule.amount + 1, 0)
    due.setUTCDate(Math.min(day, due.getUTCDate()))
  }
  return {
    due: due.toISOString().split('T')[0].split('-').reverse().join('/'),
    daysLeft: (due.getTime() - today.getTime()) / 86_400_000,
  }
}

export function buildReport(groups: Group[], view: View, template: Template = COURT_REPORT): Report {
  const prepared = groups.map((g) => {
    const roles = detectRoles(g.header, template)
    const dateCol = caseDateColumn(g.header, roles.caseNo)
    return { g, roles, rows: g.rows.map((r) => ({ r, f: factsOf(r, roles, template, dateCol) })) }
  })
  const all = prepared.flatMap((p) => p.rows.map((x) => x.f))
  const options = { judges: sortVals(all.map((f) => f.judge)), caseTypes: sortVals(all.map((f) => f.caseType)), years: sortVals(all.map((f) => f.year)) }

  const keep = (sel: string[], v: string) => !sel.length || sel.includes(v || NO_VALUE)
  const shownGroups = prepared.map((p) => {
    const rows = p.rows.filter(({ f }) => keep(view.judges, f.judge) && keep(view.caseTypes, f.caseType) && keep(view.years, f.year))
    if (view.sort !== 'original') rows.sort((a, b) => collator.compare(sortValue(a.f, view.sort), sortValue(b.f, view.sort))) // stable
    return { ...p, rows }
  })

  // Files without a report header line have nothing to put in these columns.
  const infoCols = view.infoCols && groups.some((g) => g.rows.some((r) => r.info.judge || r.info.unit))
  const titles = groups.map((g) => g.title)
  const names = sheetNames(titles)
  const longNames = sheetNames(titles, 100)
  const issues: Issue[] = []
  const deadlines = { overdue: 0, soon: 0 }
  const asOf = view.asOf ?? new Date().toLocaleDateString('sv-SE')
  const seen = new Map<string, { sheet: Sheet; row: number; col: number; where: string }[]>()

  const sheets: Sheet[] = shownGroups.map(({ g, roles, rows }, gi) => {
    const header = g.header.map((h, i) => (infoCols ? [...h, i === 0 ? 'Thẩm phán (theo báo cáo)' : '', i === 0 ? 'Đơn vị' : ''] : h))
    const sttCol = (g.header[0]?.[0] ?? '').trim().toLocaleLowerCase('vi') === 'stt'
    const data = rows.map(({ r, f }, i) => {
      const cells = sttCol ? [String(i + 1), ...r.cells.slice(1)] : [...r.cells]
      return infoCols ? [...cells, r.info.judge ?? '', f.unit] : cells
    })
    const first = 2 + header.length // title, blank, header lines
    const sheet: Sheet = {
      name: names[gi],
      longName: longNames[gi],
      rows: [[g.title], [], ...header, ...data],
      headerRows: header.map((_, i) => 2 + i),
      hasTitle: true,
      marks: [],
      cells: [
        ...Array.from({ length: first }, () => []),
        ...rows.map(({ r }) => r.cells.map((_, col) =>
          sttCol && col === 0 ? undefined : { origin: r.origin, col, ocr: r.confs?.[col] },
        )),
      ],
    }
    const colName = (c: number) => header.map((h) => h[c] ?? '').join(' ').replace(/\s+/g, ' ').trim() || `Cột ${c + 1}`
    const mark = (row: number, col: number, level: Issue['level'], msg: string) => {
      sheet.marks!.push({ row, col, level, msg })
      issues.push({ level, sheet: sheet.name, stt: sheet.rows[row][0] ?? '', column: colName(col), msg })
    }

    const config = template.deadlines
    const titleNorm = g.title.normalize('NFC').toLocaleLowerCase('vi')
    const check =
      config?.rules.length &&
      !config.exclude.some((s) => titleNorm.includes(s.normalize('NFC').toLocaleLowerCase('vi')))
    rows.forEach(({ r, f }, i) => {
      const row = first + i
      if (r.gap) {
        const { from, to } = r.gap
        const col = roles.caseNo >= 0 ? roles.caseNo : Math.min(1, r.cells.length - 1)
        mark(row, col, 'warn', from
          ? `STT trong file gốc nhảy từ ${from} sang ${to} ngay trước hồ sơ này: có thể thiếu ${to - from - 1} hồ sơ (${r.file})`
          : `Danh sách trong file gốc bắt đầu từ STT ${to}, không phải 1: có thể thiếu hồ sơ phía trước (${r.file})`)
      }
      if (roles.caseNo >= 0 && !f.caseNo) mark(row, roles.caseNo, 'error', 'Thiếu số, ngày thụ lý')
      if (roles.judge >= 0 && !(r.cells[roles.judge] ?? '').trim()) {
        if (r.info.judge) mark(row, roles.judge, 'warn', `Ô thẩm phán trống (theo báo cáo: ${r.info.judge})`)
        else mark(row, roles.judge, 'error', 'Thiếu tên thẩm phán')
      }
      r.cells.forEach((text, c) => {
        const bad = badDates(text)
        if (bad.length) mark(row, c, 'error', `Ngày không hợp lệ: ${bad.join(', ')}`)
        const ocr = r.confs?.[c]
        const conf = ocr?.conf
        if (conf !== undefined && conf < 78 && text.trim()) {
          mark(row, c, 'warn', `OCR độ tin cậy thấp (${conf}%) — nên kiểm tra lại`)
        }
        if (ocr?.src && conf !== undefined) {
          const missed = unslashedDates(text)
          if (missed.length) mark(row, c, 'warn', `Ngày có thể thiếu dấu gạch: ${missed.join(', ')}`)
        }
      })
      if (f.caseNo) {
        const deadline = check && deadlineOf(`${f.caseNo} ${f.caseDate}`, f.caseType, template, asOf)
        if (deadline && config && deadline.daysLeft <= config.warnDays) {
          const { daysLeft, due } = deadline
          if (daysLeft < 0) {
            deadlines.overdue++
            mark(row, roles.caseNo, 'error', `Quá hạn ${-daysLeft} ngày (hạn ${due})`)
          } else {
            deadlines.soon++
            mark(row, roles.caseNo, 'warn', daysLeft === 0 ? `Hết hạn hôm nay (${due})` : `Còn ${daysLeft} ngày đến hạn (${due})`)
          }
        }
        // a bare "45" is unique only together with its date
        const k = caseKey(/\/\s*\d{4}/.test(f.caseNo) ? f.caseNo : `${f.caseNo} ${f.caseDate}`)
        seen.set(k, [...(seen.get(k) ?? []), { sheet, row, col: roles.caseNo, where: `${sheet.name}, STT ${sheet.rows[row][0]} (${r.file})` }])
      }
    })
    return sheet
  })

  for (const occ of seen.values()) {
    if (occ.length < 2) continue
    for (const o of occ) {
      const others = occ.filter((x) => x !== o).map((x) => x.where)
      o.sheet.marks!.push({ row: o.row, col: o.col, level: 'error', msg: `Trùng số thụ lý với: ${others.join('; ')}` })
      issues.push({ level: 'error', sheet: o.sheet.name, stt: o.sheet.rows[o.row][0] ?? '', column: 'Số, ngày thụ lý', msg: `Trùng với: ${others.join('; ')}` })
    }
  }

  const shownFacts = shownGroups.map((p) => p.rows.map((x) => x.f))
  sheets.push(statsSheet(names, shownFacts))
  return { sheets, issues, deadlines, shown: shownFacts.flat().length, total: all.length, options }
}

/** "Thống kê": cases per judge × section and per case type × section, with totals. */
export function statsSheet(sectionNames: string[], factsBySection: Facts[][]): Sheet {
  const rows: string[][] = [['Thống kê số hồ sơ'], []]
  const headerRows: number[] = []
  const table = (label: string, key: (f: Facts) => string) => {
    const values = sortVals(factsBySection.flat().map(key))
    headerRows.push(rows.length)
    rows.push([label, ...sectionNames, 'Tổng'])
    const totals = sectionNames.map(() => 0)
    for (const v of values) {
      const counts = factsBySection.map((fs) => fs.filter((f) => (key(f) || NO_VALUE) === v).length)
      counts.forEach((n, i) => (totals[i] += n))
      rows.push([v, ...counts.map(String), String(counts.reduce((a, b) => a + b, 0))])
    }
    headerRows.push(rows.length)
    rows.push(['Tổng cộng', ...totals.map(String), String(totals.reduce((a, b) => a + b, 0))])
    rows.push([])
  }
  table('Thẩm phán', (f) => f.judge)
  table('Loại án', (f) => f.caseType)
  table('Năm thụ lý', (f) => f.year)
  return { name: 'Thống kê', rows, headerRows, hasTitle: true, numeric: true }
}

