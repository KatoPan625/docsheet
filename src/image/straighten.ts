import { adaptiveBinarize, rgbaToGray } from '../pdf/ocrImage'
import { evenLight, warp, type Point } from './photo'

type Corners = [Point, Point, Point, Point] // pixels, clockwise from the top left

const line = (a: Point, b: Point, t: number): Point => ({ x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t })

/** Median step between neighbours: 0 on a screenshot, 1 or more in the grain of a photo. */
function grain(gray: Uint8Array) {
  const steps = new Uint32Array(256)
  for (let i = 1; i < gray.length; i++) steps[Math.abs(gray[i] - gray[i - 1])]++
  let level = 0
  for (let left = gray.length / 2 - steps[0]; left > 0; left -= steps[level]) level++
  return level
}

/** Gaussian blur: removes the stripes (moiré) of a photographed screen and the grain of a phone camera. */
function smooth(gray: Uint8Array, w: number, h: number, sigma: number) {
  const radius = Math.ceil(sigma * 2.5)
  const kernel = Array.from({ length: 2 * radius + 1 }, (_, i) => Math.exp(-((i - radius) ** 2) / (2 * sigma * sigma)))
  const total = kernel.reduce((a, b) => a + b)
  const pass = (src: Uint8Array, along: number, across: number, step: number, stride: number) => {
    const out = new Uint8Array(src.length)
    for (let r = 0; r < across; r++) {
      for (let i = 0; i < along; i++) {
        let sum = 0
        for (let k = -radius; k <= radius; k++) sum += kernel[k + radius] * src[r * stride + Math.max(0, Math.min(along - 1, i + k)) * step]
        out[r * stride + i * step] = Math.round(sum / total)
      }
    }
    return out
  }
  return pass(pass(gray, w, h, 1, w), h, w, w, 1)
}

/** Corners of the ruled tables: their borders are one connected shape, however tilted. Tables below each other count as one. */
export function findTableCorners(gray: Uint8Array, width: number, height: number): Corners | null {
  const f = Math.max(1, Math.round(Math.max(width, height) / 1000))
  const w = Math.floor(width / f)
  const h = Math.floor(height / f)
  const small = new Uint8Array(w * h)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      let sum = 0
      for (let v = 0; v < f; v++) for (let u = 0; u < f; u++) sum += gray[(y * f + v) * width + x * f + u]
      small[y * w + x] = sum / (f * f)
    }
  }
  const ink = adaptiveBinarize(small, w, h)
  // a lens bends a long border by a few pixels
  const near = (p: Point) => {
    for (let y = Math.round(p.y) - 5; y <= p.y + 5; y++) for (let x = Math.round(p.x) - 5; x <= p.x + 5; x++) if (x >= 0 && x < w && ink[y * w + x]) return true
    return false
  }
  const tables: Corners[] = []
  const seen = new Uint8Array(w * h)
  for (let start = 0; start < ink.length; start++) {
    if (!ink[start] || seen[start]) continue
    seen[start] = 1
    const shape = [start]
    const first = { x: start % w, y: Math.floor(start / w) }
    const c: Corners = [first, first, first, first]
    for (let k = 0; k < shape.length; k++) {
      const x = shape[k] % w
      const y = Math.floor(shape[k] / w)
      if (x + y < c[0].x + c[0].y) c[0] = { x, y }
      if (x - y > c[1].x - c[1].y) c[1] = { x, y }
      if (x + y > c[2].x + c[2].y) c[2] = { x, y }
      if (x - y < c[3].x - c[3].y) c[3] = { x, y }
      // two pixels away still counts: the border of a photo has small breaks
      for (let v = Math.max(0, y - 2); v <= Math.min(h - 1, y + 2); v++) {
        for (let u = Math.max(0, x - 2); u <= Math.min(w - 1, x + 2); u++) {
          const n = v * w + u
          if (ink[n] && !seen[n]) {
            seen[n] = 1
            shape.push(n)
          }
        }
      }
    }
    if (Math.min(c[1].x, c[2].x) - Math.max(c[0].x, c[3].x) < w * 0.35 || c[3].y - c[0].y + c[2].y - c[1].y < h * 0.1) continue
    const ruled = c.every((a, i) => {
      let hits = 0
      for (let t = 0; t <= 100; t++) if (near(line(a, c[(i + 1) % 4], t / 100))) hits++
      return hits >= 85
    })
    if (ruled) tables.push(c)
  }
  if (!tables.length) return null
  const last = tables.at(-1)!
  const all: Corners = [tables[0][0], tables[0][1], last[2], last[3]]
  const off = (p: Point, a: Point, b: Point) => Math.abs(p.x - line(a, b, (p.y - a.y) / (b.y - a.y)).x)
  /** The next table is as wide as this one and stands straight below it, seen along its bottom border. */
  const continues = (t: Corners, next: Corners) => {
    const [dx, dy] = [t[2].x - t[3].x, t[2].y - t[3].y]
    const wide = Math.hypot(dx, dy)
    const shift = ((next[0].x - t[3].x) * dx + (next[0].y - t[3].y) * dy) / wide
    return Math.abs(Math.hypot(next[1].x - next[0].x, next[1].y - next[0].y) - wide) < wide * 0.04 && Math.abs(shift) < wide * 0.03
  }
  const aligned = tables.every((t, i) => !i || continues(tables[i - 1], t)) && tables.every((t) => [t[0], t[3]].every((p) => off(p, all[0], all[3]) < w * 0.012) && [t[1], t[2]].every((p) => off(p, all[1], all[2]) < w * 0.012))
  const size = (t: Corners) => (t[1].x - t[0].x) * (t[3].y - t[0].y)
  const best = aligned ? all : tables.reduce((a, b) => (size(b) > size(a) ? b : a))
  return best.map((p) => ({ x: (p.x + 0.5) * f, y: (p.y + 0.5) * f })) as Corners
}

/** Grow the table to the whole picture, in the table's own perspective, so that the text around it is kept.
 * Null for a view so steep that the picture would grow without end. */
function wholePicture(t: Corners, w: number, h: number): Corners | null {
  const [a, b, c, d] = t
  const dx = a.x - b.x + c.x - d.x
  const dy = a.y - b.y + c.y - d.y
  const det = (b.x - c.x) * (d.y - c.y) - (d.x - c.x) * (b.y - c.y)
  const g = (dx * (d.y - c.y) - dy * (d.x - c.x)) / det
  const k = (dy * (b.x - c.x) - dx * (b.y - c.y)) / det
  const [m0, m1, m3, m4] = [b.x * (1 + g) - a.x, d.x * (1 + k) - a.x, b.y * (1 + g) - a.y, d.y * (1 + k) - a.y]
  const at = (u: number, v: number): Point => ({ x: (m0 * u + m1 * v + a.x) / (g * u + k * v + 1), y: (m3 * u + m4 * v + a.y) / (g * u + k * v + 1) })
  const uv = [[0, 0], [w, 0], [w, h], [0, h]].map(([x, y]) => {
    const [p, q, r, s] = [m0 - g * x, m1 - k * x, m3 - g * y, m4 - k * y]
    const n = p * s - q * r
    return { u: ((x - a.x) * s - (y - a.y) * q) / n, v: ((y - a.y) * p - (x - a.x) * r) / n }
  })
  const [u0, u1] = [Math.min(...uv.map((p) => p.u)), Math.max(...uv.map((p) => p.u))]
  const [v0, v1] = [Math.min(...uv.map((p) => p.v)), Math.max(...uv.map((p) => p.v))]
  const grown: Corners = [at(u0, v0), at(u1, v0), at(u1, v1), at(u0, v1)]
  const facing = [u0, u1].every((u) => [v0, v1].every((v) => g * u + k * v + 1 > 0.2))
  return facing && grown.every((p) => p.x > -w && p.x < 2 * w && p.y > -h && p.y < 2 * h) ? grown : null
}

/** A photo whose paper edges were not found (a screen, a page that fills the frame): remove stripes and shadows,
 * and straighten it by its table. Null for a screenshot or a picture with transparent parts, which need none of this. */
export function cleanPhoto(rgba: Uint8ClampedArray, w: number, h: number) {
  for (let i = 3; i < rgba.length; i += 4) if (rgba[i] < 255) return null
  const raw = rgbaToGray(rgba, w, h)
  const noise = grain(raw)
  if (!noise) return null
  // The stripes of a photographed screen need twice the blur, which would cost a photo of paper its small digits.
  const gray = smooth(raw, w, h, Math.max(w, h) / (noise > 16 ? 2700 : 5400))
  const flat = new Uint8ClampedArray(rgba.length)
  for (let i = 0; i < gray.length; i++) flat.set([gray[i], gray[i], gray[i], 255], i * 4)
  const data = evenLight(flat, w, h)
  const table = findTableCorners(rgbaToGray(data, w, h), w, h)
  const page = table && wholePicture(table, w, h)
  return page ? warp(data, w, h, page, undefined, 255) : { data, width: w, height: h }
}
