import type { HLine, TextBox, VLine } from './layout'

export interface OcrBbox {
  x0: number
  y0: number
  x1: number
  y1: number
}

export interface OcrWordLike {
  text: string
  confidence: number
  bbox: OcrBbox
}

export interface OcrLineLike {
  words: OcrWordLike[]
}

export interface OcrParagraphLike {
  lines: OcrLineLike[]
}

export interface OcrBlockLike {
  paragraphs: OcrParagraphLike[]
}

/** Convert RGBA pixel buffer to 8-bit grayscale. */
export function rgbaToGray(rgba: Uint8ClampedArray, width: number, height: number): Uint8Array {
  const len = width * height
  const gray = new Uint8Array(len)
  for (let i = 0; i < len; i++) {
    const p = i * 4
    gray[i] = (77 * rgba[p] + 150 * rgba[p + 1] + 29 * rgba[p + 2]) >> 8
  }
  return gray
}

/**
 * White text on a dark fill (coloured table headings) → dark text on white, in place.
 * Otherwise the whole fill counts as ink and turns into dozens of false table borders.
 * Inside such an area everything that differs from the fill, lighter text or darker borders, becomes ink.
 */
export function invertDarkAreas(gray: Uint8Array, width: number, height: number, scale: number): void {
  const DARK = 140
  const cell = Math.max(1, Math.round(scale / 2))
  const cols = Math.ceil(width / cell)
  const rows = Math.ceil(height / cell)
  if (cols < 2 || rows < 2) return
  const half = Math.max(2, Math.round((5 * scale) / cell)) // window of about 10 pt, taller than the text of a heading

  // Integral images over coarse cells: number and sum of the dark pixels.
  const stride = cols + 1
  const counts = new Float64Array(stride * (rows + 1))
  const sums = new Float64Array(stride * (rows + 1))
  const bright = new Uint16Array(cols * rows) // near-white pixels per cell
  for (let r = 0; r < rows; r++) {
    let count = 0
    let sum = 0
    for (let c = 0; c < cols; c++) {
      for (let y = r * cell; y < Math.min(height, (r + 1) * cell); y++) {
        for (let x = c * cell; x < Math.min(width, (c + 1) * cell); x++) {
          const g = gray[y * width + x]
          if (g < DARK) {
            count++
            sum += g
          } else if (g > 190) bright[r * cols + c]++
        }
      }
      const i = (r + 1) * stride + c + 1
      counts[i] = counts[i - stride] + count
      sums[i] = sums[i - stride] + sum
    }
  }
  const fill = new Uint8Array(cols * rows) // 0 = not in a dark area, else 1 + the fill's gray level
  for (let r = 0; r < rows; r++) {
    const r0 = Math.max(0, r - half) * stride
    const r1 = (Math.min(rows - 1, r + half) + 1) * stride
    for (let c = 0; c < cols; c++) {
      const c0 = Math.max(0, c - half)
      const c1 = Math.min(cols - 1, c + half) + 1
      const box = (a: Float64Array) => a[r1 + c1] - a[r0 + c1] - a[r1 + c0] + a[r0 + c0]
      const dark = box(counts)
      // Bold body text stays well below half; the rim left out here merges with the border around the area.
      const boxW = Math.min(width, c1 * cell) - c0 * cell
      const boxH = Math.min(height, (r1 / stride) * cell) - (r0 / stride) * cell
      if (dark > boxW * boxH * 0.55) fill[r * cols + c] = 1 + Math.round(box(sums) / dark)
    }
  }
  // Keep only areas that hold light text: a shadow or a black scan edge has none, a barcode or a logo has far more.
  const seen = new Uint8Array(cols * rows)
  for (let start = 0; start < fill.length; start++) {
    if (!fill[start] || seen[start]) continue
    const area = [start]
    seen[start] = 1
    let light = 0
    for (let k = 0; k < area.length; k++) {
      const i = area[k]
      light += bright[i]
      const c = i % cols
      for (const n of [c > 0 ? i - 1 : -1, c < cols - 1 ? i + 1 : -1, i - cols, i + cols]) {
        if (n < 0 || n >= fill.length || seen[n] || !fill[n]) continue
        seen[n] = 1
        area.push(n)
      }
    }
    const share = light / (area.length * cell * cell)
    if (share < 0.01 || share > 0.28) for (const i of area) fill[i] = 0
  }
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const level = fill[r * cols + c]
      if (!level) continue
      for (let y = r * cell; y < Math.min(height, (r + 1) * cell); y++) {
        for (let x = c * cell; x < Math.min(width, (c + 1) * cell); x++) {
          const i = y * width + x
          const diff = gray[i] - (level - 1)
          // Thin borders are only a little darker than the fill: stretch them, but not the grain of a scan.
          const ink = diff >= 0 ? diff * 1.6 : (Math.max(0, -diff - 12) * 255) / Math.max(40, level - 25)
          gray[i] = Math.max(0, 255 - Math.round(ink))
        }
      }
    }
  }
}

/** Compute Otsu global threshold clamped to [100, 225]. */
export function otsuThreshold(gray: Uint8Array): number {
  const hist = new Uint32Array(256)
  for (let i = 0; i < gray.length; i++) hist[gray[i]]++

  const total = gray.length
  if (!total) return 180

  let sum = 0
  for (let i = 0; i < 256; i++) sum += i * hist[i]

  let sumB = 0
  let wB = 0
  let maxVar = -1
  let threshold = 180

  for (let t = 0; t < 256; t++) {
    wB += hist[t]
    if (!wB) continue
    const wF = total - wB
    if (!wF) break
    sumB += t * hist[t]
    const mB = sumB / wB
    const mF = (sum - sumB) / wF
    const diff = mB - mF
    const between = wB * wF * diff * diff
    if (between > maxVar) {
      maxVar = between
      threshold = t
    }
  }

  return Math.max(100, Math.min(225, threshold))
}

/** Binarize grayscale image (1 = ink, 0 = background) via integral-image local mean + Otsu guard. */
export function adaptiveBinarize(gray: Uint8Array, width: number, height: number, windowSize = 31): Uint8Array {
  const bin = new Uint8Array(width * height)
  if (width <= 0 || height <= 0) return bin

  const otsu = otsuThreshold(gray)
  const globalCap = Math.min(otsu + 15, 225)
  const half = Math.max(3, Math.floor(windowSize / 2))

  // Integral image with 1-based padding row/col so box sums are O(1)
  const stride = width + 1
  const integ = new Float64Array(stride * (height + 1))
  for (let y = 0; y < height; y++) {
    let rowSum = 0
    const srcOff = y * width
    const prevOff = y * stride
    const curOff = (y + 1) * stride
    for (let x = 0; x < width; x++) {
      rowSum += gray[srcOff + x]
      integ[curOff + x + 1] = integ[prevOff + x + 1] + rowSum
    }
  }

  for (let y = 0; y < height; y++) {
    const y0 = Math.max(0, y - half)
    const y1 = Math.min(height - 1, y + half)
    const r0 = y0 * stride
    const r1 = (y1 + 1) * stride
    const rowH = y1 - y0 + 1
    const off = y * width
    for (let x = 0; x < width; x++) {
      const g = gray[off + x]
      if (g >= globalCap) continue
      const x0 = Math.max(0, x - half)
      const x1 = Math.min(width - 1, x + half)
      const area = rowH * (x1 - x0 + 1)
      const sum = integ[r1 + x1 + 1] - integ[r0 + x1 + 1] - integ[r1 + x0] + integ[r0 + x0]
      const mean = sum / area
      if (g < mean - 15) bin[off + x] = 1
    }
  }

  return bin
}

/** Estimate small page skew angle in degrees within [-4, +4] via horizontal projection variance. */
export function estimateSkewAngle(binary: Uint8Array, width: number, height: number): number {
  if (width < 40 || height < 40) return 0

  const step = Math.max(1, Math.floor(width / 400))
  const sw = Math.floor(width / step)
  const sh = Math.floor(height / step)
  if (sw < 20 || sh < 20) return 0

  const points: number[] = []
  for (let sy = 0; sy < sh; sy++) {
    const y = sy * step
    for (let sx = 0; sx < sw; sx++) {
      const x = sx * step
      if (binary[y * width + x]) points.push(sx, sy)
    }
  }
  if (points.length < 30) return 0

  const cx = sw / 2
  const cy = sh / 2
  const hist = new Float64Array(sh)

  const scoreAngle = (deg: number): number => {
    const rad = (deg * Math.PI) / 180
    const sin = Math.sin(rad)
    const cos = Math.cos(rad)
    hist.fill(0)
    for (let i = 0; i < points.length; i += 2) {
      const dx = points[i] - cx
      const dy = points[i + 1] - cy
      const ry = Math.round(dx * sin + dy * cos + cy)
      if (ry >= 0 && ry < sh) hist[ry]++
    }
    let mean = 0
    for (let i = 0; i < sh; i++) mean += hist[i]
    mean /= sh
    let variance = 0
    for (let i = 0; i < sh; i++) {
      const d = hist[i] - mean
      variance += d * d
    }
    return variance
  }

  let bestAngle = 0
  let bestScore = scoreAngle(0)

  for (let deg = -4; deg <= 4.001; deg += 0.5) {
    const s = scoreAngle(deg)
    if (s > bestScore) {
      bestScore = s
      bestAngle = deg
    }
  }

  const fineStart = Math.max(-4, bestAngle - 0.6)
  const fineEnd = Math.min(4, bestAngle + 0.6)
  for (let deg = fineStart; deg <= fineEnd + 0.001; deg += 0.15) {
    const s = scoreAngle(deg)
    if (s > bestScore) {
      bestScore = s
      bestAngle = deg
    }
  }

  return Math.abs(bestAngle) < 0.25 ? 0 : Math.round(bestAngle * 100) / 100
}

/** Downsample grayscale buffer by 2x (2x2 box average) for fast skew/grid detection. */
export function downsampleGray2x(
  gray: Uint8Array,
  width: number,
  height: number,
): { gray: Uint8Array; width: number; height: number } {
  const w2 = Math.floor(width / 2)
  const h2 = Math.floor(height / 2)
  if (w2 <= 0 || h2 <= 0) return { gray: new Uint8Array(gray), width, height }
  const out = new Uint8Array(w2 * h2)
  for (let y = 0; y < h2; y++) {
    const r0 = y * 2 * width
    const r1 = (y * 2 + 1) * width
    const dst = y * w2
    for (let x = 0; x < w2; x++) {
      const sx = x * 2
      out[dst + x] = (gray[r0 + sx] + gray[r0 + sx + 1] + gray[r1 + sx] + gray[r1 + sx + 1] + 2) >> 2
    }
  }
  return { gray: out, width: w2, height: h2 }
}

function cubic1D(p0: number, p1: number, p2: number, p3: number, t: number): number {
  const a0 = -0.5 * p0 + 1.5 * p1 - 1.5 * p2 + 0.5 * p3
  const a1 = p0 - 2.5 * p1 + 2 * p2 - 0.5 * p3
  const a2 = -0.5 * p0 + 0.5 * p2
  const a3 = p1
  return ((a0 * t + a1) * t + a2) * t + a3
}

/** Rotate grayscale buffer around its center using Catmull-Rom bicubic interpolation (white background). */
export function rotateGray(gray: Uint8Array, width: number, height: number, angleDeg: number): Uint8Array {
  if (!angleDeg) return new Uint8Array(gray)
  const out = new Uint8Array(width * height)
  out.fill(255)

  // Inverse mapping: rotate by angleDeg in image coordinates (clockwise for +angleDeg) so
  // passing detected skew from estimateSkewAngle straightens tilted lines back to horizontal.
  const rad = (angleDeg * Math.PI) / 180
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)
  const cx = (width - 1) / 2
  const cy = (height - 1) / 2
  const maxX = width - 1
  const maxY = height - 1

  const sample = (ix: number, iy: number): number => {
    const sx = ix < 0 ? 0 : ix > maxX ? maxX : ix
    const sy = iy < 0 ? 0 : iy > maxY ? maxY : iy
    return gray[sy * width + sx]
  }

  for (let y = 0; y < height; y++) {
    const dy = y - cy
    const rowOff = y * width
    for (let x = 0; x < width; x++) {
      const dx = x - cx
      const sx = dx * cos + dy * sin + cx
      const sy = -dx * sin + dy * cos + cy
      if (sx < 0 || sx >= maxX || sy < 0 || sy >= maxY) continue
      const x1 = Math.floor(sx)
      const y1 = Math.floor(sy)
      const fx = sx - x1
      const fy = sy - y1
      if (x1 >= 1 && x1 <= width - 3 && y1 >= 1 && y1 <= height - 3) {
        const y0 = y1 - 1
        const y2 = y1 + 1
        const y3 = y1 + 2
        const x0 = x1 - 1
        const r0 = cubic1D(gray[y0 * width + x0], gray[y0 * width + x1], gray[y0 * width + x1 + 1], gray[y0 * width + x1 + 2], fx)
        const r1 = cubic1D(gray[y1 * width + x0], gray[y1 * width + x1], gray[y1 * width + x1 + 1], gray[y1 * width + x1 + 2], fx)
        const r2 = cubic1D(gray[y2 * width + x0], gray[y2 * width + x1], gray[y2 * width + x1 + 1], gray[y2 * width + x1 + 2], fx)
        const r3 = cubic1D(gray[y3 * width + x0], gray[y3 * width + x1], gray[y3 * width + x1 + 1], gray[y3 * width + x1 + 2], fx)
        const v = cubic1D(r0, r1, r2, r3, fy)
        out[rowOff + x] = v <= 0 ? 0 : v >= 255 ? 255 : Math.round(v)
      } else {
        const r0 = cubic1D(sample(x1 - 1, y1 - 1), sample(x1, y1 - 1), sample(x1 + 1, y1 - 1), sample(x1 + 2, y1 - 1), fx)
        const r1 = cubic1D(sample(x1 - 1, y1), sample(x1, y1), sample(x1 + 1, y1), sample(x1 + 2, y1), fx)
        const r2 = cubic1D(sample(x1 - 1, y1 + 1), sample(x1, y1 + 1), sample(x1 + 1, y1 + 1), sample(x1 + 2, y1 + 1), fx)
        const r3 = cubic1D(sample(x1 - 1, y1 + 2), sample(x1, y1 + 2), sample(x1 + 1, y1 + 2), sample(x1 + 2, y1 + 2), fx)
        const v = cubic1D(r0, r1, r2, r3, fy)
        out[rowOff + x] = v <= 0 ? 0 : v >= 255 ? 255 : Math.round(v)
      }
    }
  }
  return out
}

/** Gentle contrast stretch + optional 3x3 unsharp mask to sharpen Vietnamese diacritics for Tesseract LSTM. */
export function enhanceGrayForOcr(gray: Uint8Array, width?: number, height?: number): Uint8Array {
  const out = new Uint8Array(gray.length)
  const stretch = (v: number): number => {
    if (v >= 236) return 255
    if (v <= 40) return 0
    return Math.round(((v - 40) * 255) / 196)
  }

  if (!width || !height || width < 3 || height < 3) {
    for (let i = 0; i < gray.length; i++) out[i] = stretch(gray[i])
    return out
  }

  for (let y = 0; y < height; y++) {
    const off = y * width
    if (y === 0 || y === height - 1) {
      for (let x = 0; x < width; x++) out[off + x] = stretch(gray[off + x])
      continue
    }
    out[off] = stretch(gray[off])
    out[off + width - 1] = stretch(gray[off + width - 1])
    const prev = off - width
    const next = off + width
    for (let x = 1; x < width - 1; x++) {
      const c = gray[off + x]
      const mean =
        (gray[prev + x - 1] +
          gray[prev + x] +
          gray[prev + x + 1] +
          gray[off + x - 1] +
          c +
          gray[off + x + 1] +
          gray[next + x - 1] +
          gray[next + x] +
          gray[next + x + 1]) /
        9
      const sharp = c + 0.45 * (c - mean)
      out[off + x] = stretch(sharp)
    }
  }
  return out
}

// Whole-word fixes for fixed words of the court report template that Tesseract misreads.
// `\b` is ASCII-only in JS, so word edges are written as "no letter/digit next to it".
const OCR_FIXES: [RegExp, string][] = [
  [/SIT|STI|5TT/gu, 'STT'],
  [/Th[âầẳấ]m\s+phán/gu, 'Thẩm phán'],
  [/TH[ÂẢẦẲẤ]M\s+PHÁN/gu, 'THẨM PHÁN'],
  [/th[ẳầâ]\s*m\s+định/gu, 'thẩm định'],
  [/Th[ẳầâ]\s*m\s+định/gu, 'Thẩm định'],
  [/TÓ\s+CHỨC/gu, 'TỔ CHỨC'],
  [/THÀNH\s+PHÔ/gu, 'THÀNH PHỐ'],
  [/HỖ\s+CHÍ\s+MINH/gu, 'HỒ CHÍ MINH'],
  [/Xây\s+dụng/gu, 'Xây dựng'],
].map(([re, to]) => [new RegExp(`(?<![\\p{L}\\d])(?:${(re as RegExp).source})(?![\\p{L}\\d])`, 'gu'), to as string])

/** Conservative post-OCR cleanup for unambiguous misreads of the report template's fixed words. */
export function normalizeOcrCellText(text: string): string {
  if (!text) return text
  return areaCodes(OCR_FIXES.reduce((t, [re, to]) => t.replace(re, to), text))
}

/** "KVI0", "kKV10", "KV1I0" for KV10 (khu vực): a 1 reads as a letter, or twice. "KVII" may be a Roman number: only `all` reads it as 11. */
export const areaCodes = (text: string, all = false) =>
  text.replace(/(?<![\p{L}\d])(k?)([kK])V([\dIlJ]{2,3})(?![\p{L}\d])/gu, (code, extra: string, k: string, digits: string) => {
    const letters = /[IlJ]/.test(digits)
    if (!(letters && (all || /\d/.test(digits))) && !(extra && k === 'K' && /^\d+$/.test(digits))) return code
    const n = digits.replace(/[IlJ]/g, '1')
    return 'KV' + (letters && /^11\d$/.test(n) ? n.slice(1) : n)
  })

/** Detect table horizontal and vertical border lines from a binary (1=ink) image, returned in PDF points. */
export function detectGridLines(
  binary: Uint8Array,
  width: number,
  height: number,
  scale: number,
): { hLines: HLine[]; vLines: VLine[] } {
  const safeScale = scale > 0 ? scale : 1
  const edge = Math.max(6, Math.round(safeScale * 3))
  const xMin = Math.min(edge, Math.floor(width / 4))
  const xMax = Math.max(xMin, width - xMin)
  const yMin = Math.min(edge, Math.floor(height / 4))
  const yMax = Math.max(yMin, height - yMin)

  const gapTol = Math.max(3, Math.round(safeScale * 1.8))
  const minH = Math.max(50, Math.round(width * 0.08))
  const minV = Math.max(36, Math.round(height * 0.03))
  const mergeDist = Math.max(3, Math.round(safeScale * 2))

  interface Seg {
    pos: number
    start: number
    end: number
  }

  // Text can stand in a line too: the same letter in every row of a tight list ("Nguyễn"), or a number as wide as its
  // cell. It has far more gaps than a border.
  const isBorder = (start: number, end: number, ink: number, min: number) => end - start + 1 >= min && ink >= (end - start + 1) * 0.75
  const rawH: Seg[] = []
  for (let y = yMin; y < yMax; y++) {
    const rowOff = y * width
    let runStart = -1
    let runEnd = -1
    let gap = 0
    let ink = 0
    for (let x = xMin; x < xMax; x++) {
      if (binary[rowOff + x]) {
        if (runStart < 0) runStart = x
        runEnd = x
        gap = 0
        ink++
      } else if (runStart >= 0) {
        gap++
        if (gap > gapTol) {
          if (isBorder(runStart, runEnd, ink, minH)) rawH.push({ pos: y, start: runStart, end: runEnd })
          runStart = -1
          runEnd = -1
          gap = 0
          ink = 0
        }
      }
    }
    if (runStart >= 0 && isBorder(runStart, runEnd, ink, minH)) {
      rawH.push({ pos: y, start: runStart, end: runEnd })
    }
  }

  const rawV: Seg[] = []
  for (let x = xMin; x < xMax; x++) {
    let runStart = -1
    let runEnd = -1
    let gap = 0
    let ink = 0
    for (let y = yMin; y < yMax; y++) {
      if (binary[y * width + x]) {
        if (runStart < 0) runStart = y
        runEnd = y
        gap = 0
        ink++
      } else if (runStart >= 0) {
        gap++
        if (gap > gapTol) {
          if (isBorder(runStart, runEnd, ink, minV)) rawV.push({ pos: x, start: runStart, end: runEnd })
          runStart = -1
          runEnd = -1
          gap = 0
          ink = 0
        }
      }
    }
    if (runStart >= 0 && isBorder(runStart, runEnd, ink, minV)) {
      rawV.push({ pos: x, start: runStart, end: runEnd })
    }
  }

  const clusterSegments = (segs: Seg[]): Seg[] => {
    if (!segs.length) return []
    const sorted = [...segs].sort((a, b) => a.pos - b.pos || a.start - b.start)
    const clusters: { posSum: number; count: number; anchor: number; start: number; end: number }[] = []
    for (const s of sorted) {
      let merged = false
      for (let i = clusters.length - 1; i >= 0; i--) {
        const c = clusters[i]
        if (s.pos - c.anchor > mergeDist) break
        if (s.start <= c.end + mergeDist && s.end >= c.start - mergeDist) {
          c.posSum += s.pos
          c.count++
          c.start = Math.min(c.start, s.start)
          c.end = Math.max(c.end, s.end)
          merged = true
          break
        }
      }
      if (!merged) {
        clusters.push({ posSum: s.pos, count: 1, anchor: s.pos, start: s.start, end: s.end })
      }
    }
    return clusters.map((c) => ({ pos: c.posSum / c.count, start: c.start, end: c.end }))
  }

  let hLines: HLine[] = clusterSegments(rawH).map((s) => ({
    y: s.pos / safeScale,
    x1: s.start / safeScale,
    x2: s.end / safeScale,
  }))
  let vLines: VLine[] = clusterSegments(rawV).map((s) => ({
    x: s.pos / safeScale,
    y1: s.start / safeScale,
    y2: s.end / safeScale,
  }))

  const tol = 3
  const hitsHV = (h: HLine, v: VLine) =>
    v.x >= h.x1 - tol && v.x <= h.x2 + tol && h.y >= v.y1 - tol && h.y <= v.y2 + tol

  // Iteratively drop spurious segments that do not bridge at least 2 perpendicular table borders
  for (let pass = 0; pass < 4; pass++) {
    const nextH = hLines.filter((h) => {
      let minX = Infinity
      let maxX = -Infinity
      let hits = 0
      for (const v of vLines) {
        if (!hitsHV(h, v)) continue
        hits++
        if (v.x < minX) minX = v.x
        if (v.x > maxX) maxX = v.x
      }
      return hits >= 2 && maxX - minX >= 15
    })
    const nextV = vLines.filter((v) => {
      let minY = Infinity
      let maxY = -Infinity
      let hits = 0
      for (const h of nextH) {
        if (!hitsHV(h, v)) continue
        hits++
        if (h.y < minY) minY = h.y
        if (h.y > maxY) maxY = h.y
      }
      return hits >= 2 && maxY - minY >= 8
    })
    const unchanged = nextH.length === hLines.length && nextV.length === vLines.length
    hLines = nextH
    vLines = nextV
    if (unchanged) break
  }

  return { hLines, vLines }
}

/** Count dark/ink pixels inside a pixel rectangle [x0, y0, x1, y1). */
export function countInkPixels(
  gray: Uint8Array,
  width: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  threshold = 190,
): number {
  const height = Math.floor(gray.length / width)
  const lx0 = Math.max(0, Math.floor(x0))
  const ly0 = Math.max(0, Math.floor(y0))
  const lx1 = Math.min(width, Math.ceil(x1))
  const ly1 = Math.min(height, Math.ceil(y1))
  let count = 0
  for (let y = ly0; y < ly1; y++) {
    const off = y * width
    for (let x = lx0; x < lx1; x++) {
      if (gray[off + x] < threshold) count++
    }
  }
  return count
}

/** White out the table borders around a cell cut along their centre lines, and nothing more: a fixed margin would
 * cut the first letter of text that stands close to the border. */
export function eraseBorders(gray: Uint8Array, w: number, h: number, maxPx: number): void {
  const side = (length: number, depth: number, at: (i: number, d: number) => number) => {
    const limit = Math.min(maxPx, Math.floor(depth / 3))
    const runs = Array.from({ length }, (_, i) => {
      let from = 0
      while (from < limit && gray[at(i, from)] >= 200) from++ // a bent border strays from its centre line
      let end = from
      while (end < limit && gray[at(i, end)] < 200) end++
      return { from, end: from === limit ? 0 : end }
    })
    // a border, even a broken one, comes near both ends of the side; ink in the middle only is a digit, where the border is missing
    const inked = runs.filter((r) => r.end)
    const away = inked.filter((r) => r.from > 3).length > inked.length / 2
    const fifth = Math.ceil(length / 5)
    const inkIn = (from: number, to: number) => runs.slice(from, to).some((r) => r.end)
    if (away && !(inkIn(limit, fifth) && inkIn(length - fifth, length - limit))) return
    // the thin quarter is where no letter touches the border, even in a column full of text
    const window = 40
    for (let i = 0; i < length; i += window) {
      const near = runs.slice(Math.max(0, i - window), i + 2 * window).map((r) => r.end).sort((a, b) => a - b)
      const end = near[Math.floor(near.length / 4)]
      for (let k = i; k < Math.min(length, i + window); k++) for (let d = 0; d <= end && d < depth; d++) gray[at(k, d)] = 255
    }
  }
  side(h, w, (i, d) => i * w + d)
  side(h, w, (i, d) => i * w + w - 1 - d)
  side(w, h, (i, d) => d * w + i)
  side(w, h, (i, d) => (h - 1 - d) * w + i)
  // where two borders cross, a speck is left that would stretch the text area to the whole cell
  const corner = Math.min(maxPx, Math.floor(w / 3), Math.floor(h / 3))
  for (let y = 0; y < corner; y++) {
    for (const row of [y * w, (h - 1 - y) * w]) gray.fill(255, row, row + corner).fill(255, row + w - corner, row + w)
  }
}

/** White out residual table border lines hugging the outer edges of a cropped cell buffer. */
export function clearBorderResidue(gray: Uint8Array, w: number, h: number, maxBorderPx = 4): void {
  if (w <= 0 || h <= 0) return
  const colLimit = Math.min(maxBorderPx, Math.floor(w / 3))
  const rowLimit = Math.min(maxBorderPx, Math.floor(h / 3))
  const minColInk = Math.ceil(h * 0.65)
  const minRowInk = Math.ceil(w * 0.65)

  for (let x = 0; x < colLimit; x++) {
    let dark = 0
    for (let y = 0; y < h; y++) if (gray[y * w + x] < 180) dark++
    if (dark >= minColInk) {
      for (let y = 0; y < h; y++) gray[y * w + x] = 255
    }
  }
  for (let x = w - colLimit; x < w; x++) {
    let dark = 0
    for (let y = 0; y < h; y++) if (gray[y * w + x] < 180) dark++
    if (dark >= minColInk) {
      for (let y = 0; y < h; y++) gray[y * w + x] = 255
    }
  }

  for (let y = 0; y < rowLimit; y++) {
    const off = y * w
    let dark = 0
    for (let x = 0; x < w; x++) if (gray[off + x] < 180) dark++
    if (dark >= minRowInk) {
      for (let x = 0; x < w; x++) gray[off + x] = 255
    }
  }
  for (let y = h - rowLimit; y < h; y++) {
    const off = y * w
    let dark = 0
    for (let x = 0; x < w; x++) if (gray[off + x] < 180) dark++
    if (dark >= minRowInk) {
      for (let x = 0; x < w; x++) gray[off + x] = 255
    }
  }
}

/** Find tight bounding box [x0, y0, x1, y1) of ink pixels (< threshold); returns null if < 6 ink pixels. */
export function findInkBounds(
  gray: Uint8Array,
  imgW: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  threshold = 195,
): OcrBbox | null {
  const height = Math.floor(gray.length / imgW)
  const lx0 = Math.max(0, Math.floor(x0))
  const ly0 = Math.max(0, Math.floor(y0))
  const lx1 = Math.min(imgW, Math.ceil(x1))
  const ly1 = Math.min(height, Math.ceil(y1))
  let minX = lx1
  let minY = ly1
  let maxX = -1
  let maxY = -1
  let count = 0

  for (let y = ly0; y < ly1; y++) {
    const off = y * imgW
    for (let x = lx0; x < lx1; x++) {
      if (gray[off + x] < threshold) {
        count++
        if (x < minX) minX = x
        if (x > maxX) maxX = x
        if (y < minY) minY = y
        if (y > maxY) maxY = y
      }
    }
  }

  if (count < 6 || maxX < minX || maxY < minY) return null
  return { x0: minX, y0: minY, x1: maxX + 1, y1: maxY + 1 }
}

/** A lone x that marks a cell. Tesseract needs words around a letter and reads it as M, Ị or nothing. */
export function isCrossMark(gray: Uint8Array, w: number, h: number): boolean {
  if (w < 8 || h < 8 || w > h * 1.4 || h > w * 1.45) return false // digits are taller: an 8 has the same waist
  /** Mean darkness of a part of the letter, given in shares of its width and height. */
  const dark = (left: number, right: number, top: number, bottom: number) => {
    let sum = 0
    let n = 0
    for (let y = Math.floor(top * h); y < bottom * h; y++) {
      for (let x = Math.floor(left * w); x < right * w; x++) {
        sum += gray[y * w + x] < 200 ? 255 - gray[y * w + x] : 0
        n++
      }
    }
    return sum / n
  }
  const waist = dark(0.35, 0.65, 0.4, 0.6)
  const beside = Math.max(dark(0, 0.2, 0.4, 0.6), dark(0.85, 1, 0.4, 0.6))
  const arms = Math.min(dark(0, 0.35, 0, 0.3), dark(0.65, 1, 0, 0.3), dark(0, 0.35, 0.7, 1), dark(0.65, 1, 0.7, 1))
  return waist > 50 && beside < waist * 0.25 && arms > waist * 0.2
}

/** Heuristic: detect whether a cell region contains at most a single horizontal text band. */
export function isSingleTextLine(
  binary: Uint8Array,
  width: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  scale: number,
): boolean {
  const height = Math.floor(binary.length / width)
  const lx0 = Math.max(0, Math.floor(x0))
  const ly0 = Math.max(0, Math.floor(y0))
  const lx1 = Math.min(width, Math.ceil(x1))
  const ly1 = Math.min(height, Math.ceil(y1))
  if (lx1 <= lx0 || ly1 <= ly0) return true

  const minGapRows = Math.max(2, Math.round(scale * 1.5))
  let bands = 0
  let inBand = false
  let gapRows = 0
  let bandRows = 0

  for (let y = ly0; y < ly1; y++) {
    const off = y * width
    let rowInk = 0
    for (let x = lx0; x < lx1; x++) {
      if (binary[off + x]) rowInk++
    }
    if (rowInk >= 2) {
      if (!inBand) {
        inBand = true
        bandRows = 1
      } else {
        bandRows++
      }
      gapRows = 0
    } else if (inBand) {
      gapRows++
      if (gapRows >= minGapRows) {
        if (bandRows >= 2) bands++
        inBand = false
        gapRows = 0
        bandRows = 0
      }
    }
  }
  if (inBand && bandRows >= 2) bands++
  return bands <= 1
}

/** Compute foreground ink density inside a strip/line bounding box for bold estimation. */
export function computeLineInkDensity(
  binary: Uint8Array,
  width: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
): number {
  const height = Math.floor(binary.length / width)
  const lx0 = Math.max(0, Math.floor(x0))
  const ly0 = Math.max(0, Math.floor(y0))
  const lx1 = Math.min(width, Math.ceil(x1))
  const ly1 = Math.min(height, Math.ceil(y1))
  const area = (lx1 - lx0) * (ly1 - ly0)
  if (area <= 0) return 0
  let ink = 0
  for (let y = ly0; y < ly1; y++) {
    const off = y * width
    for (let x = lx0; x < lx1; x++) {
      if (binary[off + x]) ink++
    }
  }
  return ink / area
}

/**
 * A word with no letter or digit read from border residue or specks ("„", "¬", "|", "_", "..").
 * A real "-" bullet or "–" dash is kept when Tesseract is confident about it.
 */
export function isOcrJunk(text: string, confidence: number): boolean {
  if (/[\p{L}\d]/u.test(text)) return false
  if (/^[|¦„¬_~`^ˆ'"“”‘’.,:;]+$/.test(text)) return true
  return !(confidence >= 60)
}

/** Page margin (pt) where a scan has no text, only specks and punch holes: court documents use ≥ 2 cm margins. */
const SCAN_MARGIN = 20

/** Drop OCR words whose centre lies in the outer page margin (speck noise read as "Sun", "mm"). */
export function dropMarginNoise(items: TextBox[], width: number, height: number): TextBox[] {
  return items.filter((i) => {
    const cx = i.x + i.w / 2
    const cy = i.y + i.h / 2
    return cx > SCAN_MARGIN && cx < width - SCAN_MARGIN && cy > SCAN_MARGIN && cy < height - SCAN_MARGIN
  })
}

/** Map Tesseract block/line/word bounding boxes from a cropped image back to PDF point TextBox items. */
export function ocrBlocksToTextBoxes(
  blocks: OcrBlockLike[] | null | undefined,
  offsetX: number,
  offsetY: number,
  padPx: number,
  scale: number,
  bold = false,
): { items: TextBox[]; confSum: number; confCount: number } {
  const items: TextBox[] = []
  let confSum = 0
  let confCount = 0
  if (!blocks?.length) return { items, confSum, confCount }
  const safeScale = scale > 0 ? scale : 1

  for (const block of blocks) {
    for (const para of block.paragraphs ?? []) {
      for (const line of para.lines ?? []) {
        for (const word of line.words ?? []) {
          const text = (word.text ?? '').trim()
          if (!text || isOcrJunk(text, word.confidence)) continue
          const x = (offsetX + word.bbox.x0 - padPx) / safeScale
          const y = (offsetY + word.bbox.y0 - padPx) / safeScale
          const w = Math.max(1, word.bbox.x1 - word.bbox.x0) / safeScale
          const h = Math.max(1, word.bbox.y1 - word.bbox.y0) / safeScale
          const conf =
            typeof word.confidence === 'number' && Number.isFinite(word.confidence)
              ? Math.round(word.confidence)
              : undefined
          items.push(conf !== undefined ? { str: text, x, y, w, h, bold, conf } : { str: text, x, y, w, h, bold })
          if (conf !== undefined) {
            confSum += conf
            confCount++
          }
        }
      }
    }
  }

  return { items, confSum, confCount }
}
