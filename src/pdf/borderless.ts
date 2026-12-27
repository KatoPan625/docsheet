import type { HLine, VLine } from './layout'

interface Band {
  y0: number
  y1: number
  ink: Uint8Array // columns with ink
  /** Ink spans of the line, joined where the gap is no wider than a space between words. */
  spans: [number, number][]
}

interface Borders {
  hLines: HLine[]
  vLines: VLine[]
  header: boolean
}

/** The rows of text of a page: runs of rows with ink. */
function textBands(gray: Uint8Array, w: number, h: number): Band[] {
  const bands: Band[] = []
  let y0 = -1
  for (let y = 0; y <= h; y++) {
    let ink = 0
    if (y < h) for (let x = 0; x < w && ink < 2; x++) if (gray[y * w + x] < 150) ink++
    if (ink > 1 && y0 < 0) y0 = y
    if (ink > 1 || y0 < 0) continue
    bands.push({ y0, y1: y, ink: new Uint8Array(w), spans: [] })
    y0 = -1
  }
  return bands
}

/** Joins accents and dots that a white row parts from their letters to the nearest line. */
function withAccents(bands: Band[]): Band[] {
  // weighted by height: accents and dots are many, but thin
  const lineH = median(bands.flatMap((b) => Array<number>(b.y1 - b.y0).fill(b.y1 - b.y0)))
  const out: Band[] = []
  bands.forEach((b, i) => {
    const last = out[out.length - 1]
    const above = last ? b.y0 - last.y1 : Infinity
    const below = i + 1 < bands.length ? bands[i + 1].y0 - b.y1 : Infinity
    const thin = (x: Band) => x.y1 - x.y0 < lineH * 0.5
    if (last && above <= lineH * 0.25 && (thin(last) || (thin(b) && above <= below))) last.y1 = b.y1
    else out.push(b)
  })
  return out
}

const median = (values: number[]) => [...values].sort((a, b) => a - b)[values.length >> 1] ?? 0

/**
 * Borders for a numbered list drawn without any (shaded rows only): columns lie between the gaps that stay white in
 * every row, and a row starts at each number of the first column. Null unless the page clearly is such a list.
 */
export function inferBorders(gray: Uint8Array, w: number, h: number): Borders | null {
  return bordersOf(textBands(gray, w, h), gray, w, h) ?? bordersOf(withAccents(textBands(gray, w, h)), gray, w, h)
}

function bordersOf(bands: Band[], gray: Uint8Array, w: number, h: number): Borders | null {
  const lineH = median(bands.map((b) => b.y1 - b.y0))
  bands = bands.filter((b) => b.y1 - b.y0 >= lineH * 0.4)
  if (bands.length < 6 || lineH < 8) return null
  const tail = bands[bands.length - 1]
  if (tail.y1 - tail.y0 < lineH * 0.7) bands.pop() // a line cut by the edge of the picture

  for (const b of bands) {
    const block = b.y1 - b.y0 > lineH * 2.2 // a shaded header: its edges and the lines between its columns are no text
    let last = -Infinity
    for (let x = 0; x < w; x++) {
      let ink = 0
      for (let y = b.y0; y < b.y1; y++) if (gray[y * w + x] < 150 && !(block && (y < b.y0 + 4 || y >= b.y1 - 4))) ink++
      if (!ink || (block && ink > (b.y1 - b.y0) * 0.75)) continue
      b.ink[x] = 1
      if (x - last > lineH * 0.35) b.spans.push([x, x + 1])
      else b.spans[b.spans.length - 1][1] = x + 1
      last = x
    }
  }
  bands = bands.filter((b) => b.spans.length)
  let listed = bands.filter((b) => b.spans.length >= 4)
  let [x1, x2] = [0, w]
  let cuts: number[] = []
  /** The line runs over the columns: a title, or a heading between the rows such as a judge's name. */
  const crosses = (b: Band) => {
    const within = cuts.filter((c) => c > b.spans[0][0] && c < b.spans[b.spans.length - 1][1])
    const hit = within.filter((c) => b.ink[c - 1] || b.ink[c] || b.ink[c + 1]).length
    return hit > 0 && hit >= within.length / 2
  }
  // first roughly, then without the lines that turn out to run over the columns
  for (const share of [0.15, 0.06]) {
    listed = listed.filter((b) => !crosses(b))
    if (listed.length < 4) return null
    // how many lines have ink at x; a few may run over the gap ("KDTM" in a column of "DS")
    const used = new Uint16Array(w)
    for (const b of listed) for (let x = 0; x < w; x++) used[x] += b.ink[x]
    const few = Math.floor(listed.length * share)
    const left = used.findIndex((n) => n > few)
    const right = used.findLastIndex((n) => n > few)
    // out to the longest value of all, or its end would be lost
    x1 = Math.max(0, used.findIndex((n) => n > 0) - Math.round(lineH / 2))
    x2 = Math.min(w, used.findLastIndex((n) => n > 0) + Math.round(lineH / 2))
    cuts = []
    for (let x = left; x < right; x++) {
      if (used[x] > few) continue
      const from = x
      while (used[x] <= few) x++
      if (x - from < lineH * 0.3) continue
      const least = Math.min(...used.subarray(from, x))
      const clear: number[] = []
      for (let k = from; k < x; k++) if (used[k] === least) clear.push(k)
      cuts.push(median(clear))
    }
    if (cuts.length < 3) return null
  }
  const numbered = (b: Band) => !crosses(b) && b.spans.some(([x0]) => x0 < cuts[0])
  const first = bands.findIndex(numbered)
  if (first < 0) return null
  let top = first // the header is centred: lines above "STT" belong to it as long as they keep to their columns
  while (top > 0 && !crosses(bands[top - 1]) && bands[top].y0 - bands[top - 1].y1 < lineH * 1.5) top--
  const starts = [top]
  let end = first
  let numbers = 0
  for (let i = first + 1; i < bands.length; i++) {
    const cross = crosses(bands[i])
    if (cross || numbered(bands[i]) || crosses(bands[i - 1])) starts.push(i)
    if (numbered(bands[i])) numbers++
    if (!cross) end = i
  }
  if (numbers < 3) return null
  // words down the first column are no row numbers
  const widths = bands.slice(first, end + 1).filter(numbered).map((b) => b.ink.subarray(0, cuts[0]).lastIndexOf(1) + 1 - b.spans[0][0])
  if (median(widths) > lineH * 2.2) return null
  // Rows whose text is centred, not top-aligned, would be cut in the wrong place: there no gap stands above a number.
  const gapAbove = (i: number) => bands[i].y0 - bands[i - 1].y1
  const inside = bands.slice(first + 1, end + 1).map((_, k) => first + 1 + k)
  const wrapped = inside.filter((i) => !starts.includes(i)).map(gapAbove)
  const mean = (a: number[]) => a.reduce((s, v) => s + v, 0) / Math.max(1, a.length)
  if (wrapped.length && mean(inside.filter((i) => starts.includes(i)).map(gapAbove)) < mean(wrapped) * 1.15) return null

  const pad = Math.round(lineH / 2)
  const rows = starts.filter((i) => i <= end)
  const edge = (i: number) => (i > 0 && i < bands.length ? Math.round((bands[i - 1].y1 + bands[i].y0) / 2) : 0)
  const ys = [Math.max(edge(rows[0]), bands[rows[0]].y0 - pad), ...rows.slice(1).map(edge), Math.min(h, bands[end].y1 + 3)]
  const vLines: VLine[] = [x1, x2].map((x) => ({ x, y1: ys[0], y2: ys[ys.length - 1] }))
  rows.forEach((i, r) => {
    if (!crosses(bands[i])) for (const x of cuts) vLines.push({ x, y1: ys[r], y2: ys[r + 1] })
  })
  const header = top < first || bands[first].y1 - bands[first].y0 > lineH * 2.2
  return { hLines: ys.map((y) => ({ y, x1, x2 })), vLines, header }
}
