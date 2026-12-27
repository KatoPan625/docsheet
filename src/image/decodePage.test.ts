import { afterEach, expect, it, vi } from 'vitest'
import { cropCellBoxes } from '../report/cellCrop'
import { decodePage, detectCorners } from './decodePage'
import type { Quad } from './photo'

const quad: Quad = [{ x: 0.1, y: 0.2 }, { x: 0.9, y: 0.2 }, { x: 0.9, y: 0.8 }, { x: 0.1, y: 0.8 }]

function setup() {
  const files = [new File([], 'a.png'), new File([], 'b.png')]
  const bitmap = { width: 200, height: 100, close: vi.fn() }
  const page = { width: 160, height: 60, close: vi.fn() }
  const data = new Uint8ClampedArray(200 * 100 * 4).fill(145)
  const ctx = { drawImage: vi.fn(), fillRect: vi.fn(), getImageData: vi.fn(() => ({ data })) }
  const canvas = { getContext: () => ctx, width: 0, height: 0, toDataURL: () => 'crop' }
  vi.stubGlobal('document', { createElement: () => canvas })
  vi.stubGlobal('ImageData', class {
    constructor(data: Uint8ClampedArray, width: number, height: number) {
      Object.assign(this, { data, width, height })
    }
  })
  const create = vi.fn((input: File | ImageData) => Promise.resolve(input instanceof File ? bitmap : page))
  vi.stubGlobal('createImageBitmap', create)
  return { files, bitmap, page, ctx, canvas, create }
}

afterEach(() => vi.unstubAllGlobals())

it('preserves original bitmap ownership on a miss and caches null per file', async () => {
  const { files, bitmap, ctx } = setup()
  expect(await detectCorners(files[0])).toBeNull()
  expect(bitmap.close).toHaveBeenCalledOnce()
  expect(await decodePage(files[0], undefined, { ocr: true })).toBe(bitmap)
  expect(await decodePage(files[1], null)).toBe(bitmap)
  expect(ctx.getImageData).toHaveBeenCalledTimes(2) // to find the page, then to see whether it is a photo
  expect(bitmap.close).toHaveBeenCalledOnce()
})

it('uses saved corners for the requested cell page and preserves source colours', async () => {
  const { files, create, page, bitmap, ctx, canvas } = setup()
  const out = await cropCellBoxes({ kind: 'images', files, corners: [null, quad] },
    [{ page: 1, x: 30, y: 30, w: 20, h: 20 }])
  expect(out).toEqual(['crop'])
  expect(create.mock.calls[0][0]).toBe(files[1])
  const image = create.mock.calls[1][0] as ImageData
  expect([image.width, image.height, image.data[0]]).toEqual([160, 60, 145])
  expect(ctx.drawImage.mock.calls.at(-1)?.[0]).toBe(page)
  expect(bitmap.close).toHaveBeenCalledOnce()
  expect([canvas.width, canvas.height]).toEqual([0, 0])
  // the next cell of the same page does not straighten the photo again
  const decoded = create.mock.calls.length
  await cropCellBoxes({ kind: 'images', files, corners: [null, quad] }, [{ page: 1, x: 40, y: 30, w: 20, h: 20 }])
  expect(create).toHaveBeenCalledTimes(decoded)
})

it('releases the original and canvas if pixel access fails', async () => {
  const { files, ctx, canvas, bitmap } = setup()
  ctx.getImageData.mockImplementation(() => { throw new Error('read') })
  await expect(decodePage(files[0], quad)).rejects.toThrow('read')
  expect(bitmap.close).toHaveBeenCalledOnce()
  expect([canvas.width, canvas.height]).toEqual([0, 0])
})

it('reuses detected geometry and applies lighting only to OCR', async () => {
  const { files, ctx, create } = setup()
  const data = new Uint8ClampedArray(200 * 100 * 4)
  for (let y = 0; y < 100; y++) {
    for (let x = 0; x < 200; x++) {
      const v = x >= 40 && x < 160 && y >= 10 && y < 90 ? 175 : 60
      data.set([v, v, v, 255], (y * 200 + x) * 4)
    }
  }
  ctx.getImageData.mockReturnValue({ data })
  const found = await detectCorners(files[0])
  expect(found).not.toBeNull()
  expect(await detectCorners(files[0])).toEqual(found)
  expect(ctx.getImageData).toHaveBeenCalledOnce()
  const onCorners = vi.fn()
  await decodePage(files[0], undefined, { ocr: true, onCorners })
  expect(onCorners).toHaveBeenCalledWith(found)
  const image = create.mock.calls.at(-1)![0] as ImageData
  expect([image.width, image.height, image.data[100]]).toEqual([120, 80, 255])
})

it('whitens the 0.2% edge for OCR whether corners are auto-detected or passed explicitly', async () => {
  const size = 600
  const file = new File([], 'large.png')
  const bitmap = { width: size, height: size, close: vi.fn() }
  const data = new Uint8ClampedArray(size * size * 4)
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const inPaper = x >= 40 && x < 560 && y >= 40 && y < 560
      const onRim = inPaper && (x === 40 || x === 559 || y === 40 || y === 559)
      const v = !inPaper ? 40 : onRim ? 140 : 200
      data.set([v, v, v, 255], (y * size + x) * 4)
    }
  }
  const ctx = { drawImage: vi.fn(), fillRect: vi.fn(), getImageData: vi.fn(() => ({ data })) }
  const canvas = { getContext: () => ctx, width: 0, height: 0 }
  vi.stubGlobal('document', { createElement: () => canvas })
  vi.stubGlobal('ImageData', class {
    constructor(d: Uint8ClampedArray, width: number, height: number) {
      Object.assign(this, { data: d, width, height })
    }
  })
  const create = vi.fn((input: File | ImageData) =>
    Promise.resolve(input instanceof File ? bitmap : { width: input.width, height: input.height, close: vi.fn() }))
  vi.stubGlobal('createImageBitmap', create)

  const found = await detectCorners(file)
  expect(found).not.toBeNull()

  await decodePage(file, undefined, { ocr: true })
  const imgAuto = create.mock.calls.at(-1)![0] as ImageData

  await decodePage(file, found, { ocr: true })
  const imgExplicit = create.mock.calls.at(-1)![0] as ImageData

  expect(imgExplicit.width).toBeGreaterThanOrEqual(500)
  expect(imgExplicit.height).toBeGreaterThanOrEqual(500)
  expect([imgExplicit.width, imgExplicit.height]).toEqual([imgAuto.width, imgAuto.height])
  expect(imgExplicit.data).toEqual(imgAuto.data)
  expect(imgExplicit.data[0]).toBe(255)

  await decodePage(file, found)
  const imgPlain = create.mock.calls.at(-1)![0] as ImageData
  expect(imgPlain.data[0]).toBeLessThan(255)
})
