import { editDistance, fold, startsData, type Section, type Table, type TableConfs } from '../docx/parseDocx'

/** Fixed words of court lists. In a heading their letters allow only one reading, whatever marks the scan shows. */
const PHRASES: [RegExp, string][] = ([
  ['tham phan', 'thẩm phán'], ['to chuc', 'tổ chức'], ['ca?n pho?i hop', 'cần phối hợp'], ['phoi hop', 'phối hợp'], ['phan hoi', 'phản hồi'],
  ['vuong mac', 'vướng mắc'], ['duong su', 'đương sự'], ['thu ly', 'thụ lý'], ['co quan', 'cơ quan'], ['chi nhanh', 'chi nhánh'],
] as const).map(([letters, words]) => [new RegExp(`(?<![\\p{L}\\d])${letters.replaceAll(' ', '\\s+')}(?![\\p{L}\\d])`, 'gu'), words])

const isUpper = (s: string) => s === s.toLocaleUpperCase('vi')
const caseOf = (scan: string, word: string) =>
  scan.length > 1 && isUpper(scan) ? word.toLocaleUpperCase('vi') : isUpper(scan[0]) ? word[0].toLocaleUpperCase('vi') + word.slice(1) : word

export const headLength = (t: Table) => Math.max(0, t.findIndex((_, i) => startsData(t, i)))

export function fixHeading(source: string): string {
  let text = source.normalize('NFC')
  for (const [re, phrase] of PHRASES) {
    const words = phrase.split(' ')
    // from the end, as a restored letter moves what follows it
    for (const m of [...fold(text).matchAll(re)].reverse()) {
      let k = 0
      const end = m.index + m[0].length
      text = text.slice(0, m.index) + text.slice(m.index, end).replace(/\S+/g, (w) => caseOf(w, words[k++])) + text.slice(end)
    }
  }
  return text
}

const letters = (s: string) => fold(s).replace(/\s+/g, ' ').replace(/ ?([^\p{L}\d ]) ?/gu, '$1').trim()
const near = (a: string, b: string, share: number) => editDistance(a, b) <= Math.max(a.length, b.length) * share
const digits = (s: string) => s.replace(/\D/g, '')

/** Titles and table headings of a scan. A list printed many times in the file also shows how most of its headings read. */
export function restoreHeadings(sections: Section[]): void {
  const heads: Table[] = []
  const confs: (TableConfs | undefined)[] = []
  for (const s of sections) {
    s.title = fixHeading(s.title)
    for (const [k, t] of s.tables.entries()) {
      const head = t.slice(0, headLength(t))
      for (const row of head) row.forEach((c, i) => (row[i] = fixHeading(c)))
      if (head.length) {
        heads.push(head)
        confs.push(s.confs?.[k])
      }
    }
  }
  const plain = heads.map((h) => h.map((row) => row.map(letters)))
  const before = heads.map((h) => h.map((row) => [...row]))
  heads.forEach((head, i) => {
    const cells = head.reduce((n, row) => n + row.length, 0)
    const same = before.filter((h, j) => h.length === head.length && h.every((row, r) => row.length === head[r].length) &&
      plain[i].reduce((n, row, r) => n + row.filter((c, k) => c !== plain[j][r][k]).length, 0) <= Math.max(1, cells / 4))
    if (same.length < 3) return
    head.forEach((row, r) => row.forEach((cell, c) => {
      const counts = new Map<string, number>()
      for (const h of same) counts.set(h[r][c], (counts.get(h[r][c]) ?? 0) + 1)
      const [best, n] = [...counts].reduce((a, b) => (b[1] > a[1] ? b : a))
      if (n * 2 <= same.length || cell === best || digits(cell) !== digits(best)) return
      // other letters read clearly are another heading: "Ngày xử" beside "Ngày ký"
      const unsure = (confs[i]?.[r]?.[c]?.conf ?? 100) < 90 && near(letters(cell), letters(best), 0.4)
      if (unsure || letters(cell) === letters(best)) row[c] = best
    }))
  })
}
