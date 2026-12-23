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
export function fitTable(rows: string[][], widths: number[], available: number, height: number, merges: Merge[] = []) {
  const spans = new Map(merges.map((m) => [m.r0 + ',' + m.c0, m]))
  const words = widths.map((_, c) => rows.reduce((max, row, i) => {
    const m = spans.get(i + ',' + c)
    return m && m.c1 > m.c0 ? max : Math.max(max, wordWidth(row[c] ?? ''))
  }, 0))
  let fitted = widths
  let fontSize = FONT_SIZES[0]
  for (fontSize of FONT_SIZES) {
    const scale = fontSize / 13
    const mins = words.map((w) => w && w * scale + 7)
    fitted = [...widths]
    fitWords(fitted, mins, available)
    let total = 0
    rows.forEach((row, i) => {
      let lines = 1
      row.forEach((s, c) => {
        const m = spans.get(i + ',' + c)
        if (!s || (m && m.r1 > m.r0)) return
        const width = m ? fitted.slice(c, m.c1 + 1).reduce((a, b) => a + b) : fitted[c]
        lines = Math.max(lines, lineCount(s, (width - 6) / scale))
      })
      total += lines * fontSize * 1.15 + 0.5
    })
    if (total <= MAX_PAGES * height && mins.reduce((a, b) => a + b) <= available) break
  }
  return { widths: fitted, fontSize }
}
