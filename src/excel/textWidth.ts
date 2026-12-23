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
