import type { Merge } from './xlsx'

export const FONT_SIZES = [13, 12, 11, 10, 9]
// A table longer than this at size 13 gets a smaller font, down to the last size above.
const MAX_PAGES = 10

/** Estimated width in points of one line in Times New Roman 13. */
export function textWidth(line: string) {
  let width = 0
  for (const char of line.normalize('NFC')) {
    width += /\d/.test(char) ? 6.5 : /\p{Lu}/u.test(char) ? 9.6 : /\s/.test(char) ? 3.3 : /[/.,:;|()-]/.test(char) ? 4.4 : 6.6
  }
  return width
}

/** Width of the longest word that cannot be broken across lines. */
export const wordWidth = (text: string) => Math.max(0, ...text.split(/\s+|(?<=-)/).map(textWidth))

/** Estimated number of lines of a cell, wrapped word by word. */
export function lineCount(text: string, width: number) {
  let lines = 0
  for (const line of text.split('\n')) {
    lines++
    let used = 0
    for (const part of line.split(/(?<=[\s-])/)) {
      const word = textWidth(part.trimEnd())
      if (used && used + word > width) {
        lines++
        used = 0
      }
      used += textWidth(part)
    }
  }
  return lines
}

/** Keep the given proportions, but take slack from wide columns so that words and dates are not cut. */
export function fitWords(widths: number[], words: number[], available: number) {
  const total = widths.reduce((a, b) => a + b)
  const mins = words.map(w => Math.min(w, available / 4))
  const needed = mins.reduce((a, b) => a + b)
  widths.forEach((w, i) => widths[i] = w * available / total)
  if (needed >= available) return mins.forEach((w, i) => widths[i] = w || 1)
  const missing = widths.reduce((sum, w, i) => sum + Math.max(0, mins[i] - w), 0)
  const slack = widths.reduce((sum, w, i) => sum + Math.max(0, w - mins[i]), 0)
  widths.forEach((w, i) => widths[i] = w < mins[i] ? mins[i] : w - (w - mins[i]) * missing / slack)
}

/** Column widths that keep words and dates whole, and the largest font size that keeps the table to a reasonable length. */
export function fitTable(rows: string[][], widths: number[], available: number, height: number, merges: Merge[] = [], headings: { r0: number; r1: number }[] = []) {
  const spans = new Map(merges.map((m) => [m.r0 + ',' + m.c0, m]))
  const longest = (measure: (text: string) => number) => widths.map((_, c) => rows.reduce((max, row, i) => {
    const m = spans.get(i + ',' + c)
    return m && m.c1 > m.c0 ? max : Math.max(max, measure(row[c] ?? ''))
  }, 0))
  const words = longest(wordWidth)
  // Case numbers such as 12/2030/TLST-DS break at the hyphen. Keep them whole when that does not make the table longer.
  const whole = longest((s) => Math.max(wordWidth(s), ...s.split(/\s+/)
    .filter((t) => /\d/.test(t) && t.includes('/') && t.indexOf('/') < t.lastIndexOf('-')).map(textWidth)))
  let fitted = widths
  let fontSize = FONT_SIZES[0]
  for (fontSize of FONT_SIZES) {
    const scale = fontSize / 13
    const layout = (sizes: number[]) => {
      const mins = sizes.map((w) => w && w * scale + 7)
      const columns = [...widths]
      fitWords(columns, mins, available)
      let total = 0
      rows.forEach((row, i) => {
        let lines = 1
        row.forEach((s, c) => {
          const m = spans.get(i + ',' + c)
          if (!s || (m && m.r1 > m.r0)) return
          const width = m ? columns.slice(c, m.c1 + 1).reduce((a, b) => a + b) : columns[c]
          lines = Math.max(lines, lineCount(s, (width - 6) / scale))
        })
        total += lines * fontSize * 1.15 + 0.5
      })
      // Chrome repeats a heading only when it takes at most a quarter of the page.
      const low = total <= height || headings.every(({ r0, r1 }) => rows.slice(r0, r1 + 1).every((row, i) => row.every((s, c) => {
        const m = spans.get(r0 + i + ',' + c)
        const width = columns.slice(c, (m?.c1 ?? c) + 1).reduce((a, b) => a + b)
        return !s || (lineCount(s, (width - 6) / scale) * fontSize * 1.15) <= height * 0.22
      })))
      return { columns, total, fits: low && mins.reduce((a, b) => a + b) <= available }
    }
    let best = layout(words)
    if (whole.some((w, c) => w > words[c])) {
      const kept = layout(whole)
      if (kept.fits && kept.total <= best.total) best = kept
    }
    fitted = best.columns
    if (best.total <= MAX_PAGES * height && best.fits) break
  }
  return { widths: fitted, fontSize }
}
