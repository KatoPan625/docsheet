import { findTableGrids, type PageLayout, type TextBox } from '../pdf/layout'

const center = (word: TextBox) => word.y + word.h / 2

function lineCenter(line: TextBox[]) {
  const ys = line.map(center).sort((a, b) => a - b)
  const mid = Math.floor(ys.length / 2)
  return ys.length % 2 ? ys[mid] : (ys[mid - 1] + ys[mid]) / 2
}

function aligned(left: TextBox[][], right: TextBox[][], tolerance: number) {
  const [shorter, longer] = left.length <= right.length ? [left, right] : [right, left]
  const centers = longer.map(lineCenter)
  let index = 0
  let matches = 0
  for (const line of shorter) {
    const y = lineCenter(line)
    while (index < centers.length && centers[index] < y - tolerance) index++
    if (index < centers.length && centers[index] <= y + tolerance) matches++
  }
  return matches >= shorter.length * 0.6
}

export function choiceLabel(text: string) {
  const match = /^(?:[O0©1○◯●☐☑□◉☒]\s*([a-h])\.*|([a-h])\.+)\s+(.+)$/u.exec(text)
  if (!match) return
  const letter = match[1] || match[2]
  return { code: letter.charCodeAt(0), text: `${letter}. ${match[3]}`, body: match[3] }
}

function readRow(words: TextBox[]) {
  const text = words.map(w => w.str).join(' ')
  const label = choiceLabel(text)
  const bodyIndex = label ? words.length - label.body.split(' ').length : 0
  const bodyX = bodyIndex > 0 ? words[bodyIndex].x : undefined
  return { words, label, bodyX }
}

function restoreLabels(rows: ReturnType<typeof readRow>[], tolerance: number) {
  for (let i = 1; i < rows.length - 1; i++) {
    const prev = rows[i - 1]
    const next = rows[i + 1]
    const row = rows[i]
    if (row.label || !prev.label || !next.label || next.label.code !== prev.label.code + 2) continue
    if (prev.bodyX === undefined || next.bodyX === undefined) continue
    const x = row.words[0].x
    if (Math.max(x, prev.bodyX, next.bodyX) - Math.min(x, prev.bodyX, next.bodyX) > tolerance) continue
    row.label = choiceLabel(`${String.fromCharCode(prev.label.code + 1)}. ${row.words.map(w => w.str).join(' ')}`)
  }
}

/** AUTO can put both columns in one OCR line. Look for a continuous vertical gutter. */
export function orderImageText(page: PageLayout): PageLayout {
  const words = page.items
  if (!words.length || findTableGrids(page.hLines, page.vLines).some(g => g.xs.length >= 3 || g.ys.length >= 3)) return page
  const height = words.map(w => w.h).sort((a, b) => a - b)[Math.floor(words.length / 2)]
  const byX = [...words].sort((a, b) => a.x - b.x)
  let right = byX[0].x
  let gap = 2 * height
  let split = Infinity
  for (const word of byX) {
    if (word.x - right > gap) {
      gap = word.x - right
      split = word.x
    }
    right = Math.max(right, word.x + word.w)
  }

  function group(column: TextBox[]) {
    const lines: TextBox[][] = []
    for (const word of column.sort((a, b) => center(a) - center(b))) {
      const last = lines.at(-1)
      if (last && center(word) - center(last[0]) <= height * 0.75) last.push(word)
      else lines.push([word])
    }
    return lines.map(line => line.sort((a, b) => a.x - b.x))
  }
  const left = group(byX.filter(w => w.x < split))
  const other = group(byX.filter(w => w.x >= split))
  const overlap = other.length && center(left[0][0]) <= center(other.at(-1)![0]) &&
    center(other[0][0]) <= center(left.at(-1)![0])
  const columns = overlap && left.length >= 2 && other.length >= 2 && !aligned(left, other, height * 0.35)
    ? [left, other] : [group(byX)]
  const offset = center(left.at(-1)![0]) + height
  const items = columns.flatMap((column, col) => {
    const rows = column.map(line => {
      const row = readRow(line)
      if (row.label || (line[0].conf ?? 100) >= 30 || !/^(?:G|[^\p{L}\d]{1,2})$/u.test(line[0].str)) return row
      const rest = readRow(line.slice(1))
      return rest.label ? rest : row
    })
    restoreLabels(rows, height * 0.35)
    return rows.flatMap(({ words: line, label }, i) => {
      // Preserve a weak label only when the neighboring label confirms the sequence.
      const confirmed = label && (rows[i - 1]?.label?.code === label.code - 1 || rows[i + 1]?.label?.code === label.code + 1)
      const boxes = confirmed ? [{ ...line[0], str: label.text, conf: undefined }] : column[i]
      // pagesToItems sorts by vertical position, so stack independent columns vertically.
      return col ? boxes.map(w => ({ ...w, y: w.y + offset })) : boxes
    })
  })
  return columns.length > 1 ? { ...page, items, hLines: [], vLines: [] } : { ...page, items }
}
