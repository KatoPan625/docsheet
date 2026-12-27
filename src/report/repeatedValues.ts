import { fold } from '../docx/parseDocx'
import type { SourceFile } from '../merge/merge'
import { headerLengthOf } from './corrections'
import type { JudgeFix } from './judgeNames'
import { NAME_COLUMN } from './surnames'

/** Below this the user is asked to look at a scanned cell. */
export const LOW_CONFIDENCE = 78
const KNOWN = 5 // a text read this often in one column is a fixed choice of the list

const same = (s: string) => s.normalize('NFC').replace(/\s+/g, ' ').trim()
/** One key for a column in every list of the file; a second column under the same heading has its own. */
export const columnKeys = (headings: string[]) => {
  const keys = headings.map((h) => fold(same(h)))
  return keys.map((k, i) => `${k}\n${keys.slice(0, i).filter((x) => x === k).length}`)
}
type Counts = Map<string, { all: number; sure: number }>

/** How often each text stands in each scanned column, all lists with that heading together. */
export function countValues(tables: Iterable<{ keys: string[]; rows: { cells: string[]; confs?: ({ conf?: number } | undefined)[] }[] }>) {
  const columns = new Map<string, Counts>()
  const totals = new Map<string, number>()
  for (const { keys, rows } of tables) {
    for (const [col, key] of keys.entries()) {
      const counts: Counts = columns.get(key) ?? new Map()
      columns.set(key, counts)
      for (const { cells, confs } of rows) {
        const text = same(cells[col] ?? '')
        if (!text) continue
        const n = counts.get(text) ?? { all: 0, sure: 0 }
        n.all++
        if ((confs?.[col]?.conf ?? 100) >= LOW_CONFIDENCE) n.sure++
        counts.set(text, n)
        totals.set(key, (totals.get(key) ?? 0) + 1)
      }
    }
  }
  return {
    columns,
    /** The same text was read clearly elsewhere in the column. One other digit is another code, so a code must also fill half the column. */
    confirmed(key: string, text: string) {
      const n = columns.get(key)?.get(same(text))
      return !!n && n.sure >= KNOWN && (!/\d/.test(text) || n.all * 2 >= (totals.get(key) ?? 0))
    },
  }
}

/** Letters to change between two folded texts: 0, 1, or 2 for more. */
const lettersApart = (a: string, b: string) => {
  if (a === b) return 0
  const longer = Math.max(a.length, b.length)
  const shorter = Math.min(a.length, b.length)
  if (longer - shorter > 1) return 2
  let start = 0
  while (start < shorter && a[start] === b[start]) start++
  let end = 0
  while (end < shorter - start && a[a.length - 1 - end] === b[b.length - 1 - end]) end++
  return longer - start - end <= 1 ? 1 : 2
}

/** The repeated text in the capitals of the scan: "văn phòng" and "Văn phòng" are both right. */
const inCaseOf = (scan: string, to: string) =>
  scan.length !== to.length ? to : [...to].map((c, i) => (scan[i] === scan[i].toLocaleLowerCase('vi') ? c.toLocaleLowerCase('vi') : c.toLocaleUpperCase('vi'))).join('')

/** Scanned cells that differ by marks or one letter from a text that the same column repeats: "Do đạc/bán vẽ" among 100 "Đo đạc/bản vẽ". */
export function findRepeatFixes(files: readonly SourceFile[]): JudgeFix[] {
  const cells = files.flatMap((f, file) => f.sections.flatMap((s, section) => s.tables.flatMap((rows, table) => {
    const confs = s.confs?.[table]
    if (!confs) return []
    const head = headerLengthOf(rows)
    return [{
      origin: { file, section, table }, head,
      keys: columnKeys((rows[0] ?? []).map((_, col) => rows.slice(0, head).map((r) => r[col] ?? '').join(' '))),
      rows: rows.slice(head).map((r, i) => ({ cells: r, confs: confs[head + i] })),
    }]
  })))
  const { columns } = countValues(cells)
  // shortcut: the 200 most repeated texts of a column, raise it if a list has more fixed choices
  const usual = new Map([...columns].map(([key, counts]) =>
    [key, [...counts].filter(([, c]) => c.all >= KNOWN).sort((a, b) => b[1].all - a[1].all).slice(0, 200).map(([to, c]) => ({ to, all: c.all, plain: fold(to), digits: to.replace(/\D/g, '') }))]))
  const fixes = new Map<string, JudgeFix | null>()
  for (const { origin, head, keys, rows } of cells) {
    for (const [i, { cells: row, confs }] of rows.entries()) {
      row.forEach((value, col) => {
        // the first column holds numbers; an edited cell keeps `src` but drops `conf`: the user already decided
        const from = same(value)
        if (!col || confs?.[col]?.conf === undefined || from.length < 4 || /\d{2}|\//.test(from.replace(/\p{L}\/\p{L}/gu, ''))) return
        const key = keys[col]
        if (!usual.get(key)?.length) return
        const id = `${key}\n${from}`
        if (!fixes.has(id)) {
          const n = columns.get(key)!.get(from)?.all ?? 0
          const plain = fold(from)
          const digits = from.replace(/\D/g, '')
          const near = usual.get(key)!.flatMap((u) => {
            const letters = u.to === from || u.all < n * 3 ? 2 : lettersApart(plain, u.plain)
            return letters <= (u.to.length >= 8 ? 1 : 0) && u.digits === digits ? [{ ...u, letters }] : []
          }).sort((a, b) => a.letters - b.letters || b.all - a.all)
          const to = near[0] && inCaseOf(from, near[0].to)
          fixes.set(id, to && to !== from ? { from, to, marksOnly: near[0].letters === 0, person: NAME_COLUMN.test(key), cells: [], files: [] } : null)
        }
        const fix = fixes.get(id)
        fix?.cells.push({ origin: { ...origin, row: head + i }, col, after: fix.to })
      })
    }
  }
  return [...fixes.values()].filter((f) => f !== null)
}
