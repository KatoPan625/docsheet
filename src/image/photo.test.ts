import { describe, expect, it } from 'vitest'
import { evenLight, findPage, isQuad, warpPage, type Quad } from './photo'

const page: Quad = [{ x: 0.2, y: 0.1 }, { x: 0.8, y: 0.15 }, { x: 0.9, y: 0.9 }, { x: 0.1, y: 0.85 }]

function draw(quad: Quad, size = 400) {
  const data = new Uint8ClampedArray(size * size * 4)
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const inside = quad.every((a, i) => {
        const b = quad[(i + 1) % 4]
        return (b.x - a.x) * (y / size - a.y) >= (b.y - a.y) * (x / size - a.x)
      })
      const light = Math.min(1, 0.45 + Math.max(0, (x + y - size * 0.8) / size))
      const wood = 48 + 12 * Math.sin(y / 5 + x / 30)
      const color = inside ? [250 * light, 242 * light, 214 * light] : [wood + 40, wood + 10, wood]
      data.set([...color, 255], 4 * (y * size + x))
    }
  }
  return data
}

describe('findPage', () => {
  it('finds a flat sheet in dim, noisy light without adding curvature', () => {
    const data = draw(page).map((v, i) => i % 4 === 3 ? v : v / 3 + (i * 17 % 7))
    const found = findPage(data, 400, 400)
    expect(found).not.toBeNull()
    expect(found!.curves).toBeUndefined()
    page.forEach((p, i) => expect(Math.hypot(found![i].x - p.x, found![i].y - p.y)).toBeLessThan(0.01))
  })

  it('uses the frame only when paper reaches it along one side', () => {
    const clipped: Quad = [{ x: 0, y: 0.1 }, { x: 0.8, y: 0.1 }, { x: 0.8, y: 0.9 }, { x: 0, y: 0.9 }]
    const data = draw(clipped)
    const found = findPage(data, 400, 400)
    expect(found?.[0].x).toBe(0)
    expect(found?.[3].x).toBe(0)
    for (let y = 0; y < 400; y++) data.fill(0, y * 1600, y * 1600 + 4)
    expect(findPage(data, 400, 400)).toBeNull()
    const twoDark: Quad = [{ x: 0, y: 0 }, { x: 0.8, y: 0 }, { x: 0.8, y: 0.9 }, { x: 0, y: 0.9 }]
    const twoBright: Quad = [{ x: 0.2, y: 0.1 }, { x: 1, y: 0.1 }, { x: 1, y: 1 }, { x: 0.2, y: 1 }]
    expect(findPage(draw(twoDark), 400, 400)).toBeNull()
    expect(findPage(draw(twoBright), 400, 400)).toBeNull()
  })

  it('straightens a bowed rule after session cloning and leaves manual corners flat', () => {
    const pixels = new Uint8Array(400 * 400 * 4)
    for (let x = 40; x < 360; x++) {
      const shift = Math.round(18 * (1 - ((x - 200) / 160) ** 2))
      for (let y = 40; y < 360; y++) {
        const i = ((y + shift) * 400 + x) * 4
        pixels.fill(Math.abs(y - 200) <= 2 ? 10 : 210, i, i + 3)
      }
    }
    const found = findPage(pixels, 400, 400)!
    expect(found.curves?.[0]).toBeCloseTo(18 / 400, 2)
    const restored = structuredClone(found)
    const page = warpPage(pixels, 400, 400, restored)
    for (const x of [20, 160, 300]) expect(page.data[(160 * page.width + x) * 4]).toBeLessThan(30)
    const manual = warpPage(pixels, 400, 400, [...found] as Quad)
    expect(manual.data[(160 * manual.width + 160) * 4]).toBe(210)
    expect(isQuad(Object.assign([...found], { curves: [0, NaN, 0, 0] }))).toBe(false)
  })

  it('fits yellow paper across a shadow on a textured surface', () => {
    const found = findPage(draw(page), 400, 400)
    expect(found).not.toBeNull()
    page.forEach((p, i) => {
      expect(Math.hypot(found![i].x - p.x, found![i].y - p.y)).toBeLessThan(0.01)
    })
  })

  it('rejects full frames, tiny sheets, flat backgrounds and strokes outside the edge', () => {
    const full: Quad = [{ x: 0, y: 0 }, { x: 1, y: 0 }, { x: 1, y: 1 }, { x: 0, y: 1 }]
    const tiny = full.map(p => ({ x: 0.4 + p.x / 5, y: 0.4 + p.y / 5 })) as Quad
    const strokes = draw(page)
    for (let x = 120; x < 180; x += 5) {
      for (let y = 0; y < 6; y++) {
        const i = 4 * ((Math.floor(40 + (x - 80) / 12) - 9 + y) * 400 + x)
        strokes.fill(0, i, i + 3)
      }
    }
    for (const data of [draw(full), draw(tiny), strokes, new Uint8Array(400 * 400 * 4)]) {
      expect(findPage(data, 400, 400)).toBeNull()
    }
    expect(isQuad([page[0], page[2], page[1], page[3]])).toBe(false)
  })
})

it('maps the centre to the diagonal intersection and samples between pixels', () => {
  const ramp = new Uint8Array(100 * 100 * 4)
  for (let i = 0; i < 10000; i++) ramp.set([i % 100, Math.floor(i / 100), 0, 255], i * 4)
  const { data, width, height } = warpPage(ramp, 100, 100, [
    { x: 0.2, y: 0 }, { x: 0.8, y: 0 }, { x: 1, y: 1 }, { x: 0, y: 1 },
  ])
  expect([width, height]).toEqual([100, 102])
  const i = 4 * (50 * width + 49)
  expect(data[i]).toBe(49)
  expect(data[i + 1]).toBe(37)
  const half = warpPage(new Uint8Array([0, 0, 0, 255, 200, 0, 0, 255]), 2, 1, [
    { x: 0.25, y: 0 }, { x: 0.75, y: 0 }, { x: 0.75, y: 1 }, { x: 0.25, y: 1 },
  ])
  expect(half.data[0]).toBe(100)
})

it('brightens shadow while keeping red and blue ink and suppressing paper grain', () => {
  const data = new Uint8ClampedArray(160 * 80 * 4)
  for (let i = 0; i < 160 * 80; i++) {
    const v = (i % 160 < 80 ? 105 : 230) + i % 3
    data.set([v, v, v, 255], 4 * i)
  }
  data.set([80, 10, 10, 255, 5, 10, 90, 255])
  const out = evenLight(data, 160, 80)
  expect(out[0]).toBeGreaterThan(7 * out[1])
  expect(out[6]).toBeGreaterThan(8 * out[5])
  expect(out[8]).toBeGreaterThan(250)
  expect(Math.abs(out[8] - out[400])).toBeLessThan(5)
  expect(data[8]).toBe(107)
})

it('cleans dark noisy paper to white while preserving thin strokes, colours and bright images', () => {
  const w = 160
  const h = 80
  const dark = new Uint8ClampedArray(w * h * 4)
  for (let i = 0; i < w * h; i++) {
    const v = 54 + ((i * 29 + (i >> 3) * 13) % 15) - 7
    dark.set([v, v, v, 255], 4 * i)
  }
  // 1px dark stroke at x = 80
  for (let y = 20; y < 60; y++) dark.set([10, 10, 10, 255], 4 * (y * w + 80))
  // Red and blue ink pixels
  dark.set([45, 5, 5, 255, 4, 6, 48, 255])
  const darkOut = evenLight(dark, w, h)
  for (let y = 10; y < 70; y++) {
    for (let x = 10; x < 70; x++) {
      expect(darkOut[4 * (y * w + x)]).toBeGreaterThanOrEqual(240)
    }
  }
  expect(darkOut[4 * (40 * w + 20)]).toBeGreaterThanOrEqual(250)
  expect(darkOut[4 * (40 * w + 80)]).toBeLessThan(80)
  expect(darkOut[0]).toBeGreaterThan(5 * darkOut[1])
  expect(darkOut[6]).toBeGreaterThan(5 * darkOut[5])

  const bright = new Uint8ClampedArray(w * h * 4)
  for (let i = 0; i < w * h; i++) bright.set([220, 220, 220, 255], 4 * i)
  for (let y = 20; y < 60; y++) bright.set([40, 40, 40, 255], 4 * (y * w + 80))
  const brightOut = evenLight(bright, w, h)
  const expectedLine = Math.round(40 * (260 / 220))
  expect(brightOut[4 * (40 * w + 80)]).toBe(expectedLine)
  expect(brightOut[4 * (40 * w + 20)]).toBe(255)
})
