import { expect, it } from 'vitest'
import { inferBorders } from './borderless'

const [W, H] = [800, 1300]
const LEFT = [20, 70, 300, 560]

/** Draws "words" as dashes: each entry is [column, line, width]. */
function page(words: [number, number, number][], height = 14) {
  const gray = new Uint8Array(W * H).fill(255)
  for (const [x, y, width] of words) {
    for (let k = 0; k < width; k += 12) for (let r = y; r < y + height; r++) gray.fill(20, r * W + x + k, r * W + x + Math.min(width, k + 8))
  }
  return gray
}

function list(rows = 6) {
  const words: [number, number, number][] = [[200, 20, 400]] // the title
  LEFT.forEach((x, c) => words.push([x, 60, c ? 100 : 24]))
  words.push([30, 90, 320]) // a heading between the rows, over three columns
  for (let r = 0; r < rows; r++) {
    const y = 120 + r * 50
    LEFT.forEach((x, c) => words.push([x, y, c ? 180 - ((r * 17) % 50) : 14]))
    words.push([LEFT[2], y + 20, 120])
  }
  return words
}

it('finds the columns and rows of a numbered list without borders', () => {
  const found = inferBorders(page(list()), W, H)!
  expect(found.header).toBe(false)
  const inner = [...new Set(found.vLines.map((l) => l.x))].sort((a, b) => a - b).slice(1, -1)
  expect(inner).toHaveLength(3)
  inner.forEach((x, i) => expect(x > LEFT[i] && x < LEFT[i + 1]).toBe(true))
  expect(found.hLines).toHaveLength(9) // header, heading and six rows
  const heading = found.hLines[1].y
  expect(found.vLines.filter((l) => l.y1 === heading)).toHaveLength(0) // one cell across
})

it('joins accents that stand apart from small letters to their line', () => {
  const words = Array.from({ length: 8 }, (_, i) => [40, 130, 320, 560].map((x, c): [number, number, number] => [x, 30 + i * 30, c ? 90 : 14])).flat()
  const gray = page(words)
  for (const [x, y] of words) if (x > 40) for (const r of [y - 3, y - 2, y + 16, y + 17]) gray.fill(20, r * W + x + 13, r * W + x + 17)
  expect(inferBorders(gray, W, H)!.hLines).toHaveLength(9)
})

it('takes a first column that stands far from the second', () => {
  const words = Array.from({ length: 8 }, (_, i) => [40, 230, 420, 610].map((x, c): [number, number, number] => [x, 30 + i * 30, c ? 90 : 14])).flat()
  expect(inferBorders(page(words), W, H)!.hLines).toHaveLength(9)
})

it('keeps a value that is longer than the others, below a solid banner', () => {
  const rows = list(20).map(([x, y, width]): [number, number, number] => [x, y + 60, x === 560 ? (y === 220 ? 200 : 90) : width])
  const gray = page(rows)
  gray.fill(20, 10 * W, 50 * W)
  const found = inferBorders(gray, W, H)!
  expect(Math.max(...found.vLines.map((l) => l.x))).toBeGreaterThanOrEqual(760)
})

it('leaves plain text, and a list whose numbers do not stand on the first line, alone', () => {
  expect(inferBorders(page(Array.from({ length: 12 }, (_, i) => [40, 30 + i * 30, 640 - i * 7])), W, H)).toBeNull()
  const twoColumns = Array.from({ length: 12 }, (_, i): [number, number, number][] => [[40, 30 + i * 30, 200], [450, 30 + i * 30, 200]]).flat()
  expect(inferBorders(page(twoColumns), W, H)).toBeNull()
  const words = Array.from({ length: 8 }, (_, i) => [40, 230, 420, 610].map((x): [number, number, number] => [x, 30 + i * 30, 90])).flat()
  expect(inferBorders(page(words), W, H)).toBeNull() // columns, but no row numbers
  const centred = list().map(([x, y, width]): [number, number, number] => [x, x < 100 && y >= 120 ? y + 20 : y, width])
  expect(inferBorders(page(centred), W, H)).toBeNull()
})
