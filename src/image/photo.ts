export type Point = { x: number; y: number }
// Signed midpoint offsets in image fractions, clockwise from the top.
// Array copies made by the corner editor naturally discard the automatic fit.
type Curves = [number, number, number, number]
export type Quad = [Point, Point, Point, Point] & { curves?: Curves }
type Pixels = Uint8Array | Uint8ClampedArray

const length = (a: Point, b: Point) => Math.hypot(a.x - b.x, a.y - b.y)

export function isQuad(value: unknown): value is Quad {
  if (!Array.isArray(value) || value.length !== 4) return false
  const curves = (value as Quad).curves
  if (curves !== undefined && (!Array.isArray(curves) || curves.length !== 4
    || !curves.every(v => Number.isFinite(v) && Math.abs(v) <= 0.15))) return false
  for (const p of value) {
    if (!p || !Number.isFinite(p.x) || !Number.isFinite(p.y)
      || p.x < 0 || p.x > 1 || p.y < 0 || p.y > 1) return false
  }
  return value.every((a, i) => {
    const b = value[(i + 1) % 4]
    const c = value[(i + 2) % 4]
    return (b.x - a.x) * (c.y - b.y) > (b.y - a.y) * (c.x - b.x)
  })
}

type Line = { m: number; b: number; q: number }
const at = (line: Line, x: number) => (line.q * x + line.m) * x + line.b

// Fit depth as a function of position. Vote before least squares so text and
// wood grain can win individual scan lines without pulling the edge.
function edge(image: Float32Array, start: number, step: number, stride: number, span: number, depth: number, threshold: number) {
  const points: Point[] = []
  for (let x = 0; x < span; x++) {
    const base = start + x * step
    let best = threshold
    let y = 0
    for (let j = 2; j < depth * 0.46; j++) {
      const k = base + j * stride
      const jump = image[k + stride] - image[k - 2 * stride]
      const score = jump + image[k] - image[k - stride]
      if (jump > threshold && score > best && image[k + stride] > 255 * 0.18) {
        best = score
        y = j
      }
      if (best > threshold * 2.5 && j > y) break
    }
    if (y) points.push({ x: x + 0.5, y })
  }
  let count = 0
  let m = 0
  let b = 0
  const skip = Math.max(1, Math.floor(points.length / 55))
  for (let i = 0; i < points.length; i += skip) {
    const a = points[i]
    for (let j = i + skip; j < points.length; j += skip) {
      const c = points[j]
      if (c.x - a.x < span * 0.2) continue
      const slope = (c.y - a.y) / (c.x - a.x)
      if (Math.abs(slope) > 0.8) continue
      const intercept = a.y - slope * a.x
      let votes = 0
      for (const p of points) if (Math.abs(p.y - slope * p.x - intercept) < 1.5) votes++
      if (votes > count) {
        count = votes
        m = slope
        b = intercept
      }
    }
  }
  // A quadratic needs substantially more support than the best straight
  // line. Widely spaced triples avoid fitting a short arc of text.
  let q = 0
  const straight = count
  const gap = Math.max(1, Math.floor(points.length / 24))
  if (straight < points.length * 0.95) {
    for (let i = 0; i < points.length; i += gap) {
      const a = points[i]
      for (let j = i + gap; j < points.length; j += gap) {
        const c = points[j]
        if (c.x - a.x < span * 0.18) continue
        const slope = (c.y - a.y) / (c.x - a.x)
        for (let k = j + gap; k < points.length; k += gap) {
          const d = points[k]
          if (d.x - c.x < span * 0.18) continue
          const bend = ((d.y - c.y) / (d.x - c.x) - slope) / (d.x - a.x)
          if (Math.abs(bend) * span > 0.6) continue
          const tilt = slope - bend * (a.x + c.x)
          const offset = a.y - (tilt + bend * a.x) * a.x
          let votes = 0
          for (const p of points) {
            if (Math.abs(p.y - (bend * p.x + tilt) * p.x - offset) < 1.5) votes++
          }
          if (votes > count && votes > straight + span * 0.06) {
            count = votes
            q = bend
            m = tilt
            b = offset
          }
        }
      }
    }
  }
  if (count < span * 0.34) return null
  // Least squares on inliers, eliminating the intercept by centring.
  const line = points.filter(p => Math.abs(p.y - at({ m, b, q }, p.x)) < 1.5)
  let sx = 0, sy = 0, xx = 0, xy = 0, xxx = 0, xxxx = 0, xxy = 0
  for (const { x, y } of line) {
    sx += x
    sy += y
    xx += x * x
    xy += x * y
    xxx += x * x * x
    xxxx += x * x * x * x
    xxy += x * x * y
  }
  const variance = xx - sx * sx / count
  const cross = xxx - sx * xx / count
  const cov = xy - sx * sy / count
  if (q) q = (xxy - xx * sy / count - cross * cov / variance)
    / (xxxx - xx * xx / count - cross * cross / variance)
  m = (cov - q * cross) / variance
  return { m, b: (sy - m * sx - q * xx) / count, q }
}

function intersect(horizontal: Line, vertical: Line): Point {
  let x = vertical.b
  for (let i = 0; i < 16; i++) x = at(vertical, at(horizontal, x))
  return { x, y: at(horizontal, x) }
}

function clearEdge(image: Float32Array, w: number, h: number, a: Point, b: Point,
  horizontal: boolean, bend: number, threshold: number, frame: boolean) {
  const size = length(a, b)
  const dx = (b.x - a.x) / size
  const dy = (b.y - a.y) / size
  let support = 0
  let ink = 0
  for (let i = 3; i < size - 3; i++) {
    const offset = 4 * bend * (i / size) * (1 - i / size)
    const x = a.x + dx * i + (horizontal ? 0 : offset)
    const y = a.y + dy * i + (horizontal ? offset : 0)
    const sample = (t: number, d: number) => {
      const u = Math.floor(x + dx * t - dy * d)
      const v = Math.floor(y + dy * t + dx * d)
      return u >= 0 && v >= 0 && u < w && v < h ? image[v * w + u] : 0
    }
    if (frame) {
      if (sample(0, 1) > 255 * 0.3 && sample(0, 5) > 255 * 0.3) support++
      continue
    }
    if (sample(0, 2) - sample(0, -2) > threshold) support++
    // Short, high-contrast strokes just outside may belong to the document.
    for (let d = -2; d >= -Math.min(12, size * 0.05); d--) {
      const v = sample(0, d)
      if (v + threshold * 2 < Math.min(sample(-3, d), sample(3, d))
        || (d <= -4 && v + threshold * 2 < Math.min(sample(0, d - 2), sample(0, d + 2)))) {
        ink++
        break
      }
    }
  }
  if (support <= size * 0.7) return 'weak'
  return ink < Math.max(3, size * 0.012) ? 'clear' : 'ink'
}

export function findPage(rgba: Pixels, width: number, height: number): Quad | null {
  const scale = Math.min(1, 600 / Math.max(width, height))
  const w = Math.round(width * scale)
  const h = Math.round(height * scale)
  if (Math.min(w, h) < 64) return null
  const image = new Float32Array(w * h)
  const levels = new Uint32Array(256)
  const noise = new Uint32Array(256)
  for (let y = 0; y < h; y++) {
    const row = Math.floor((y + 0.5) * height / h) * width
    for (let x = 0; x < w; x++) {
      const i = 4 * (row + Math.floor((x + 0.5) * width / w))
      // The weakest channel separates warm wood from shaded, near-neutral paper.
      const level = Math.min(rgba[i], rgba[i + 1], rgba[i + 2])
      image[y * w + x] = level
      levels[level]++
      if (x) noise[Math.abs(level - image[y * w + x - 1])]++
    }
  }
  function percentile(hist: Uint32Array, fraction: number) {
    let n = fraction * image.length
    let i = 0
    while (i < 255 && (n -= hist[i]) > 0) i++
    return i
  }
  const low = percentile(levels, 0.02)
  const range = percentile(levels, 0.95) - low
  const jitter = percentile(noise, 0.5)
  if (range <= 5 * jitter) return null
  const gain = 255 / range
  const threshold = Math.max(255 * 0.09, jitter * gain * 3)
  // Average within each thumbnail pixel only when noise is significant.
  const radius = jitter * gain > 255 * 0.03 && scale <= 1 / 3 ? 1 : 0
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      let level = image[y * w + x]
      if (radius) {
        let sum = 0, n = 0
        const cx = Math.floor((x + 0.5) * width / w)
        const cy = Math.floor((y + 0.5) * height / h)
        for (let v = Math.max(0, cy - radius); v <= Math.min(height - 1, cy + radius); v++) {
          for (let u = Math.max(0, cx - radius); u <= Math.min(width - 1, cx + radius); u++) {
            const i = 4 * (v * width + u)
            sum += Math.min(rgba[i], rgba[i + 1], rgba[i + 2])
            n++
          }
        }
        level = sum / n
      }
      image[y * w + x] = (level - low) * gain
    }
  }
  const edges = [
    edge(image, 0, 1, w, w, h, threshold),
    edge(image, w - 1, w, -1, h, w, threshold),
    edge(image, (h - 1) * w, 1, -w, w, h, threshold),
    edge(image, 0, w, 1, h, w, threshold),
  ]
  const frame = edges.indexOf(null)
  if (frame >= 0 && edges.lastIndexOf(null) !== frame) return null
  return fitPage(image, w, h, threshold, edges, frame)
}

function fitPage(image: Float32Array, w: number, h: number, threshold: number,
  edges: (Line | null)[], frame: number): Quad | null {
  const [top, right, bottom, left] = edges.map((e, i) => i === frame || !e ? { m: 0, b: 0, q: 0 } : e)
  const r = { m: -right.m, b: w - right.b, q: -right.q }
  const d = { m: -bottom.m, b: h - bottom.b, q: -bottom.q }
  const lines = [top, r, d, left]
  const points = [intersect(top, left), intersect(top, r), intersect(d, r), intersect(d, left)]
  const quad = points.map(p => ({ x: p.x / w, y: p.y / h }))
  if (!isQuad(quad)) return null
  const sides = points.map((p, i) => length(p, points[(i + 1) % 4]))
  if (Math.max(...sides) > 3 * Math.min(...sides)) return null
  const curves: Curves = [0, 0, 0, 0]
  let area = 0
  for (const [i, a] of points.entries()) {
    const b = points[(i + 1) % 4]
    const horizontal = i % 2 === 0
    const delta = horizontal ? b.x - a.x : b.y - a.y
    const bend = -lines[i].q * delta * delta / 4
    curves[i] = bend / (horizontal ? h : w)
    if (i !== frame && (i + 3) % 4 !== frame && Math.min(a.x, w - a.x, a.y, h - a.y) < 3) return null
    const status = clearEdge(image, w, h, a, b, horizontal, bend, threshold, i === frame)
    // A table rule can win the vote on a clipped sheet. Retry only one
    // weak side, requiring paper at the frame and three clear edges.
    if (status === 'weak' && frame < 0) return fitPage(image, w, h, threshold, edges, i)
    if (status !== 'clear') return null
    area += a.x * b.y - a.y * b.x
  }
  if (curves.some(Boolean)) quad.curves = curves
  return area > 0.4 * w * h && isQuad(quad) ? quad : null
}

// Map output pixel centres through the unit-square-to-page homography.
export function warpPage(rgba: Pixels, w: number, h: number, quad: Quad) {
  if (!isQuad(quad)) throw new Error('Góc trang không hợp lệ')
  return warp(rgba, w, h, quad.map(p => ({ x: p.x * w, y: p.y * h })), quad.curves)
}

/** Corners in pixels. With `outside`, they may lie outside the picture, where the result gets that gray level. */
export function warp(rgba: Pixels, w: number, h: number, [a, b, c, d]: Point[], curves?: Curves, outside?: number) {
  const wide = Math.max(length(a, b), length(d, c))
  const tall = Math.max(length(a, d), length(b, c))
  const scale = Math.min(1, 3508 / Math.max(wide, tall))
  const width = Math.max(1, Math.round(wide * scale))
  const height = Math.max(1, Math.round(tall * scale))
  const data = new Uint8ClampedArray(width * height * 4)
  const dx = a.x - b.x + c.x - d.x
  const dy = a.y - b.y + c.y - d.y
  const det = (b.x - c.x) * (d.y - c.y) - (d.x - c.x) * (b.y - c.y)
  const g = (dx * (d.y - c.y) - dy * (d.x - c.x)) / det
  const k = (dy * (b.x - c.x) - dx * (b.y - c.y)) / det
  const ux = b.x * (1 + g) - a.x
  const uy = b.y * (1 + g) - a.y
  // Blend opposite boundary displacements over the projective map.
  // Each parabola vanishes at its endpoints, so corners stay fixed.
  let dest = 0
  for (let y = 0; y < height; y++) {
    const v = (y + 0.5) / height
    const x0 = a.x + v * (d.x * (1 + k) - a.x)
    const y0 = a.y + v * (d.y * (1 + k) - a.y)
    for (let x = 0; x < width; x++) {
      const u = (x + 0.5) / width
      const z = 1 / (1 + u * g + v * k)
      let sx = (x0 + ux * u) * z - 0.5
      let sy = (y0 + uy * u) * z - 0.5
      if (curves) {
        sx += 4 * w * v * (1 - v) * (curves[3] * (1 - u) + curves[1] * u)
        sy += 4 * h * u * (1 - u) * (curves[0] * (1 - v) + curves[2] * v)
      }
      if (outside !== undefined && (sx < -1 || sy < -1 || sx > w || sy > h)) {
        data.fill(outside, dest, dest + 3)
        data[dest + 3] = 255
        dest += 4
        continue
      }
      sx = Math.max(0, Math.min(w - 1, sx))
      sy = Math.max(0, Math.min(h - 1, sy))
      const ix = Math.floor(sx), iy = Math.floor(sy)
      const fx = sx - ix, fy = sy - iy
      const i = 4 * (iy * w + ix)
      const j = ix + 1 < w ? i + 4 : i
      const row = iy + 1 < h ? 4 * w : 0
      for (let ch = 0; ch < 4; ch++) {
        const top = rgba[i + ch] * (1 - fx) + rgba[j + ch] * fx
        const bottom = rgba[i + row + ch] * (1 - fx) + rgba[j + row + ch] * fx
        data[dest++] = top * (1 - fy) + bottom * fy
      }
    }
  }
  return { data, width, height }
}

// A high percentile ignores ink and isolated highlights. Interpolate the
// background between tile centres, applying the same gain to all channels.
export function evenLight(rgba: Pixels, width: number, height: number) {
  const tile = Math.max(8, Math.round(Math.min(width, height) / 36))
  const cols = Math.max(1, Math.round(width / tile))
  const rows = Math.max(1, Math.round(height / tile))
  const light = new Float32Array(cols * rows)
  const hist = new Uint32Array(256)
  let minLight = 255
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      hist.fill(0)
      let n = 0
      for (let y = Math.floor(r * height / rows); y < Math.floor((r + 1) * height / rows); y += 2) {
        for (let x = Math.floor(c * width / cols); x < Math.floor((c + 1) * width / cols); x += 2) {
          const i = (y * width + x) * 4
          hist[(rgba[i] + 2 * rgba[i + 1] + rgba[i + 2]) >> 2]++
          n++
        }
      }
      let level = 255
      let remaining = n * 0.15
      while (level > 28 && (remaining -= hist[level]) > 0) level--
      light[r * cols + c] = level
      if (level < minLight) minLight = level
    }
  }
  const data = new Uint8ClampedArray(rgba.length)
  const needClean = 260 / minLight > 2
  const rowStride = width * 4
  let i = 0
  for (let y = 0; y < height; y++) {
    const v = Math.max(0, (y + 0.5) * rows / height - 0.5)
    const row = Math.floor(v)
    const next = Math.min(rows - 1, row + 1)
    const fy = v - row
    const r0 = row * cols
    const r1 = next * cols
    const yP = y > 0 ? -rowStride : 0
    const yN = y + 1 < height ? rowStride : 0
    for (let x = 0; x < width; x++) {
      const u = Math.max(0, (x + 0.5) * cols / width - 0.5)
      const col = Math.floor(u)
      const right = Math.min(cols - 1, col + 1)
      const fx = u - col
      const a = light[r0 + col] * (1 - fx) + light[r0 + right] * fx
      const b = light[r1 + col] * (1 - fx) + light[r1 + right] * fx
      const bg = a * (1 - fy) + b * fy
      const gain = 260 / bg
      let r = rgba[i]
      let g = rgba[i + 1]
      let bl = rgba[i + 2]
      const strength = needClean ? Math.max(0, Math.min(1, (gain - 2) / 1.5)) : 0
      if (strength > 0) {
        const rawLum = (r + 2 * g + bl) * 0.25
        const minC0 = r < g ? (r < bl ? r : bl) : (g < bl ? g : bl)
        const maxC0 = r > g ? (r > bl ? r : bl) : (g > bl ? g : bl)
        const rawSat = (maxC0 - minC0) / bg
        const rawRatio = rawLum / bg
        // Smooth grain only on near-paper neutrals so thin/colored ink stays sharp.
        if (rawRatio > 0.42 && rawSat < 0.28) {
          const w = strength * Math.min(1, (rawRatio - 0.42) / 0.16)
          const xP = x > 0 ? -4 : 0
          const xN = x + 1 < width ? 4 : 0
          const ar = (rgba[i + yP + xP] + 2 * rgba[i + yP] + rgba[i + yP + xN]
            + 2 * rgba[i + xP] + 4 * r + 2 * rgba[i + xN]
            + rgba[i + yN + xP] + 2 * rgba[i + yN] + rgba[i + yN + xN]) * 0.0625
          const ag = (rgba[i + yP + xP + 1] + 2 * rgba[i + yP + 1] + rgba[i + yP + xN + 1]
            + 2 * rgba[i + xP + 1] + 4 * g + 2 * rgba[i + xN + 1]
            + rgba[i + yN + xP + 1] + 2 * rgba[i + yN + 1] + rgba[i + yN + xN + 1]) * 0.0625
          const ab = (rgba[i + yP + xP + 2] + 2 * rgba[i + yP + 2] + rgba[i + yP + xN + 2]
            + 2 * rgba[i + xP + 2] + 4 * bl + 2 * rgba[i + xN + 2]
            + rgba[i + yN + xP + 2] + 2 * rgba[i + yN + 2] + rgba[i + yN + xN + 2]) * 0.0625
          r += (ar - r) * w
          g += (ag - g) * w
          bl += (ab - bl) * w
        }
        const lum = (r + 2 * g + bl) * 0.25
        const minC = r < g ? (r < bl ? r : bl) : (g < bl ? g : bl)
        const maxC = r > g ? (r > bl ? r : bl) : (g > bl ? g : bl)
        if ((maxC - minC) / bg < 0.28) {
          const ratio = lum / bg
          const whiteCut = 0.98 - 0.12 * strength
          const knee = whiteCut - 0.1 * strength
          if (ratio >= whiteCut) {
            data[i] = 255
            data[i + 1] = 255
            data[i + 2] = 255
            data[i + 3] = rgba[i + 3]
            i += 4
            continue
          }
          if (ratio > knee) {
            const t = (ratio - knee) / (whiteCut - knee)
            const s = t * t * (3 - 2 * t)
            data[i] = r * gain * (1 - s) + 255 * s
            data[i + 1] = g * gain * (1 - s) + 255 * s
            data[i + 2] = bl * gain * (1 - s) + 255 * s
            data[i + 3] = rgba[i + 3]
            i += 4
            continue
          }
        }
      }
      data[i] = r * gain
      data[i + 1] = g * gain
      data[i + 2] = bl * gain
      data[i + 3] = rgba[i + 3]
      i += 4
    }
  }
  return data
}
