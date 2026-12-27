import { editDistance, fold } from '../docx/parseDocx'
import { editCell } from '../merge/edit'
import type { Row, SourceFile } from '../merge/merge'
import { headerLengthOf } from './corrections'
import { caseDateColumn, detectRoles, type Template } from './template'

/** Words of a scanned cell that an earlier, typed file spells differently for the same case. */
export interface ReferenceFix {
  origin: Row['origin']
  col: number
  start: number // in the NFC text of the cell
  end: number
  from: string
  to: string
  caseNo: string
  marksOnly: boolean // same letters, only tone marks differ; otherwise a letter differs too
}

interface Word { text: string; start: number; end: number }

const words = (text: string): Word[] =>
  [...text.matchAll(/[\p{L}\p{M}\p{N}]+/gu)].map((m) => ({ text: m[0], start: m.index, end: m.index + m[0].length }))

const TONES = /[\u0300\u0301\u0303\u0309\u0323]/g
/** Same for "Hòa" and "Hoà": where the tone mark sits is a habit of typing, not another name. */
const spelling = (s: string) => {
  const plain = s.toLocaleLowerCase('vi').normalize('NFD')
  return plain.replace(TONES, '').normalize('NFC') + (plain.match(TONES) ?? []).join('')
}

const isUpper = (s: string) => s === s.toLocaleUpperCase('vi')
/** A name, not a common word ("cung", "chứng") or an abbreviation ("QSDĐ"), may differ by one letter. */
const nameLike = (s: string) => s.length >= 3 && /^\p{Lu}/u.test(s) && /[aeiouy]/.test(fold(s))
/** The reference spelling, in capitals where the scan has capitals. */
export function withCaseOf(scan: string, name: string): string {
  if (scan.length > 1 && isUpper(scan)) return name.toLocaleUpperCase('vi')
  const lower = name.toLocaleLowerCase('vi')
  return isUpper(scan[0]) ? lower[0].toLocaleUpperCase('vi') + lower.slice(1) : lower
}

/** Number and year of "144/2022/TLST-DS 31/03/2022" or "283 21/3/2025", with the full date when there is one. */
function caseId(text: string): { key: string; date: string } | undefined {
  const n = text.match(/^\D*(\d+)/)?.[1]
  const date = text.match(/(?<!\d)(\d{1,2})\/(\d{1,2})\/(\d{4})(?!\d)/)
  const year = text.match(/^\D*\d+\s*\/\s*(\d{4})(?!\d)/)?.[1] ?? date?.[3]
  if (!n || !year || n.length > 6) return undefined
  return { key: `${+n}/${year}`, date: date ? `${+date[1]}/${+date[2]}/${date[3]}` : '' }
}

function* cases(file: SourceFile, template: Template) {
  for (const [section, { tables }] of file.sections.entries()) {
    for (const [table, rows] of tables.entries()) {
      const head = headerLengthOf(rows)
      const header = rows.slice(0, head)
      const { caseNo, judge } = detectRoles(header, template)
      if (caseNo < 0) continue
      const dateCol = caseDateColumn(header, caseNo)
      for (let row = head; row < rows.length; row++) {
        const text = `${rows[row][caseNo] ?? ''} ${dateCol >= 0 ? rows[row][dateCol] ?? '' : ''}`.trim()
        const id = caseId(text)
        if (id) yield { ...id, text: text.replace(/\s+/g, ' '), section, table, row, cells: rows[row], skip: [0, caseNo, dateCol, judge] }
      }
    }
  }
}

/** Fixes for one cell: the longest stretches of words it shares with the reference, at least two of them with the same letters. */
function compareCell(text: string, refs: readonly Word[][]) {
  const scan = words(text)
  const plain = scan.map((w) => fold(w.text))
  const runs: { at: number; to: string[]; exact: number }[] = []
  for (const ref of refs) {
    const refPlain = ref.map((w) => fold(w.text))
    const alike = (i: number, j: number) =>
      i >= 0 && j >= 0 && i < scan.length && j < ref.length && (plain[i] === refPlain[j] ||
        (nameLike(scan[i].text) && nameLike(ref[j].text) && !/\d/.test(plain[i] + refPlain[j]) && editDistance(plain[i], refPlain[j]) === 1))
    for (let i = 0; i < scan.length; i++) {
      for (let j = 0; j < ref.length; j++) {
        if (!alike(i, j) || alike(i - 1, j - 1)) continue
        let same = 0
        let exact = 0
        let n = 0
        for (; alike(i + n, j + n); n++) {
          if (plain[i + n] === refPlain[j + n]) same++
          if (spelling(scan[i + n].text) === spelling(ref[j + n].text)) exact++
        }
        if (same >= 2) runs.push({ at: i, to: ref.slice(j, j + n).map((w) => w.text), exact })
      }
    }
  }
  runs.sort((a, b) => b.to.length - a.to.length || b.exact - a.exact)
  const taken = new Set<number>()
  const out: Pick<ReferenceFix, 'start' | 'end' | 'from' | 'to' | 'marksOnly'>[] = []
  for (const run of runs) {
    const at = run.to.map((_, k) => run.at + k)
    if (at.some((i) => taken.has(i))) continue
    at.forEach((i) => taken.add(i))
    // two spellings fit equally well: nothing to choose by
    if (runs.some((r) => r !== run && r.at === run.at && r.to.length === run.to.length && r.exact === run.exact && r.to.some((w, k) => spelling(w) !== spelling(run.to[k])))) continue
    const wrong = at.filter((i, k) => spelling(scan[i].text) !== spelling(run.to[k]))
    if (!wrong.length) continue
    const [first, last] = [wrong[0], wrong.at(-1)!]
    // one word around the difference shows whose name it is
    const [a, b] = [Math.max(run.at, first - 1), Math.min(at.at(-1)!, last + 1)]
    let to = ''
    for (let i = a; i <= b; i++) {
      to += wrong.includes(i) ? withCaseOf(scan[i].text, run.to[i - run.at]) : scan[i].text
      if (i < b) to += text.slice(scan[i].end, scan[i + 1].start)
    }
    out.push({
      start: scan[a].start,
      end: scan[b].end,
      from: text.slice(scan[a].start, scan[b].end),
      to,
      marksOnly: wrong.every((i) => plain[i] === fold(run.to[i - run.at])),
    })
  }
  return out.sort((a, b) => a.start - b.start)
}

/** Compare the scanned files with earlier typed ones, case by case. */
export function findReferenceFixes(files: readonly SourceFile[], refs: readonly SourceFile[], template: Template) {
  const known = new Map<string, { date: string; cells: Word[][] }[]>()
  for (const ref of refs) {
    for (const c of cases(ref, template)) {
      const list = known.get(c.key) ?? []
      known.set(c.key, list)
      list.push({ date: c.date, cells: c.cells.filter((_, i) => !c.skip.includes(i)).map((t) => words(t.normalize('NFC'))) })
    }
  }
  const fixes: ReferenceFix[] = []
  let total = 0
  let matched = 0
  for (const [file, f] of files.entries()) {
    for (const c of cases(f, template)) {
      const confs = f.sections[c.section].confs?.[c.table]?.[c.row]
      if (!confs?.some((x) => x?.src)) continue
      total++
      const same = (known.get(c.key) ?? []).filter((k) => !k.date || !c.date || k.date === c.date)
      if (!same.length) continue
      matched++
      const refWords = same.flatMap((k) => k.cells)
      c.cells.forEach((cell, col) => {
        // an edited cell keeps `src` but drops `conf`: the user already decided
        if (c.skip.includes(col) || !confs[col]?.src || confs[col].conf === undefined) return
        const origin = { file, section: c.section, table: c.table, row: c.row }
        for (const fix of compareCell(cell.normalize('NFC'), refWords)) fixes.push({ ...fix, origin, col, caseNo: c.text })
      })
    }
  }
  return { fixes, total, matched }
}

export function applyReferenceFixes<T extends SourceFile>(files: T[], fixes: readonly ReferenceFix[]): T[] {
  let next = files
  // from the end of a cell to its start, so that the earlier positions stay right
  for (const { origin: o, col, start, end, to } of [...fixes].sort((a, b) => b.start - a.start)) {
    const text = next[o.file].sections[o.section].tables[o.table][o.row][col].normalize('NFC')
    next = editCell(next, o, col, text.slice(0, start) + to + text.slice(end))
  }
  return next
}
