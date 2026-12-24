import { afterEach, expect, it, vi } from 'vitest'
import { isMisreadNumber, ocrPdfPage, type OcrRenderablePage } from './ocrPdf'

function stubBlankCanvas() {
  const ctx = {
    fillStyle: '',
    fillRect: vi.fn(),
    getImageData: vi.fn((_x: number, _y: number, w: number, h: number) => ({
      data: new Uint8ClampedArray(w * h * 4).fill(255),
    })),
  }
  const canvas = {
    width: 0,
    height: 0,
    getContext: vi.fn(() => ctx),
  }
  vi.stubGlobal('document', { createElement: vi.fn(() => canvas) })
  return { ctx, canvas }
}

afterEach(() => vi.unstubAllGlobals())

it('renders scanned pages with intent: print and resets canvas afterwards', async () => {
  const { ctx, canvas } = stubBlankCanvas()
  const render = vi.fn(() => ({ promise: Promise.resolve() }))
  const page: OcrRenderablePage = {
    getViewport: ({ scale }) => ({
      width: 40 * scale,
      height: 40 * scale,
      transform: [scale, 0, 0, -scale, 0, 40 * scale],
    }),
    render,
  }

  const res = await ocrPdfPage(page, { pageNum: 1, totalPages: 1, fileName: 'mau.pdf' })

  expect(render).toHaveBeenCalledOnce()
  expect(render).toHaveBeenCalledWith(
    expect.objectContaining({
      canvasContext: ctx,
      viewport: expect.objectContaining({ width: expect.any(Number), height: expect.any(Number) }),
      canvas,
      intent: 'print',
    }),
  )
  expect([canvas.width, canvas.height]).toEqual([0, 0])
  expect(res.layout.items).toEqual([])
  expect([res.confSum, res.confCount]).toEqual([0, 0])
})

it('stays compatible with render implementations that ignore intent', async () => {
  const { canvas } = stubBlankCanvas()
  const seen: { hasCtx: boolean; width: number; height: number }[] = []
  const page: OcrRenderablePage = {
    getViewport: ({ scale }) => ({
      width: 40 * scale,
      height: 30 * scale,
      transform: [scale, 0, 0, -scale, 0, 30 * scale],
    }),
    render: ({ canvasContext, viewport }) => {
      const vp = viewport as { width: number; height: number }
      seen.push({ hasCtx: Boolean(canvasContext), width: vp.width, height: vp.height })
      return { promise: Promise.resolve() }
    },
  }

  const res = await ocrPdfPage(page, { pageNum: 1, totalPages: 1, fileName: 'anh-mau.png' })

  expect(seen).toHaveLength(1)
  expect(seen[0].hasCtx).toBe(true)
  expect(seen[0].width).toBeGreaterThan(40)
  expect(seen[0].height).toBeGreaterThan(30)
  expect([canvas.width, canvas.height]).toEqual([0, 0])
  expect(res.layout.width).toBe(40)
  expect(res.layout.height).toBe(30)
})

it('spots row numbers that were read as letters, not words or real numbers', () => {
  expect(['l', 'I2', '1O', '|.'].every(isMisreadNumber)).toBe(true)
  expect(['1', '12.', 'I', 'II.', 'STT', 'Tổng', '', '12345l'].some(isMisreadNumber)).toBe(false)
})
