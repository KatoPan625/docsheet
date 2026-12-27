import { expect, it } from 'vitest'
import { cleanPhoto, findTableCorners } from './straighten'

const [W, H] = [900, 700]

/** A ruled 4 × 5 table, drawn point by point through `place`. */
function picture(place: (u: number, v: number) => [number, number], grain: number) {
  const data = new Uint8ClampedArray(W * H * 4)
  for (let i = 0; i < W * H; i++) data.fill(205 + ((i * 7919) % 13) * grain, i * 4, i * 4 + 3).fill(255, i * 4 + 3, i * 4 + 4)
  const dot = (u: number, v: number) => {
    const [x, y] = place(u, v).map(Math.round)
    for (let dy = 0; dy < 3; dy++) for (let dx = 0; dx < 3; dx++) data.fill(20, ((y + dy) * W + x + dx) * 4, ((y + dy) * W + x + dx) * 4 + 3)
  }
  for (let t = 0; t <= 2000; t++) {
    for (let k = 0; k <= 5; k++) dot(t / 2000, k / 5)
    for (let k = 0; k <= 4; k++) dot(k / 4, t / 2000)
  }
  return data
}

/** Height of the first border met from the top in a column. */
const topBorder = (page: { data: Uint8ClampedArray; width: number; height: number }, x: number) => {
  for (let y = 0; y < page.height; y++) if (page.data[(y * page.width + x) * 4] < 120) return y
  return -1
}

it('straightens a photo by its table and keeps the picture around it', () => {
  // 5 degrees of tilt, and the right side further away
  const tilted = picture((u, v) => [120 + 620 * u, 130 + 54 * u + v * (420 - 60 * u)], 1)
  const page = cleanPhoto(tilted, W, H)!
  const [left, right] = [0.3, 0.7].map((x) => topBorder(page, Math.round(page.width * x)))
  expect(left).toBeGreaterThan(50) // the title above the table is still there
  expect(Math.abs(left - right)).toBeLessThanOrEqual(3)
})

it('does not join two tables of different width', () => {
  const gray = new Uint8Array(1000 * 1000).fill(255)
  const table = (left: number, top: number, wide: number) => {
    for (let k = 0; k <= 60; k += 30) for (let y = top + k; y < top + k + 3; y++) gray.fill(20, y * 1000 + left, y * 1000 + left + wide)
    for (let k = 0; k <= 4; k++) for (let y = top; y < top + 63; y++) gray.fill(20, y * 1000 + left + (k * (wide - 3)) / 4, y * 1000 + left + (k * (wide - 3)) / 4 + 3)
  }
  table(100, 100, 800)
  table(200, 800, 600)
  const [a, b, c, d] = findTableCorners(gray, 1000, 1000)!
  expect(Math.abs(a.x - d.x)).toBeLessThan(5)
  expect(Math.abs(b.x - c.x)).toBeLessThan(5)
})

it('leaves a screenshot, and a picture with transparent parts, alone', () => {
  expect(cleanPhoto(picture((u, v) => [120 + 620 * u, 130 + 420 * v], 0), W, H)).toBeNull()
  const photo = picture((u, v) => [120 + 620 * u, 130 + 420 * v], 1)
  photo[3] = 0
  expect(cleanPhoto(photo, W, H)).toBeNull()
})

it('only cleans a photo without a table, or one seen from too steep an angle', () => {
  const noTable = new Uint8ClampedArray(W * H * 4).map((_, i) => (i % 4 === 3 ? 255 : 200 + ((i >> 2) * 7919) % 13))
  expect(cleanPhoto(noTable, W, H)).toMatchObject({ width: W, height: H })
  const steep = picture((u, v) => [60 + 700 * u, 20 + 300 * u + v * (640 - 580 * u)], 1)
  expect(cleanPhoto(steep, W, H)).toMatchObject({ width: W, height: H })
})
