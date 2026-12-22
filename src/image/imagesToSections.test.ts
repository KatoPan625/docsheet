import { expect, it, vi } from 'vitest'
import { ocrPdfPage } from '../pdf/ocrPdf'
import { imagesToSections } from './imagesToSections'

vi.mock('../pdf/ocrPdf', () => ({ ocrPdfPage: vi.fn() }))

const box = (str: string, x: number, y: number) => ({ str, x, y, w: 60, h: 10, bold: y < 125 })
const page = {
  width: 595, height: 842,
  hLines: [100, 125, 150].map((y) => ({ y, x1: 50, x2: 300 })),
  vLines: [50, 150, 300].map((x) => ({ x, y1: 100, y2: 150 })),
  items: [box('I. Ví dụ', 55, 75), box('STT', 60, 108), box('Thâm phán', 160, 108), box('1', 60, 133), box('A', 160, 133)],
}
const close = vi.fn()
const image = { name: 'A', decode: async () => ({ width: 100, height: 200, close }) as ImageBitmap }

it('normalizes OCR tables, closes each bitmap and weights confidence by count', async () => {
  vi.mocked(ocrPdfPage)
    .mockResolvedValueOnce({ layout: page, confSum: 80, confCount: 1 })
    .mockResolvedValueOnce({ layout: { ...page, items: [], hLines: [], vLines: [] }, confSum: 190, confCount: 2 })
  const doc = await imagesToSections([image, image])
  expect(doc.ocr).toEqual({ pagesOcred: 2, avgConfidence: 90 })
  expect(doc.sections[0].tables[0][0]).toEqual(['STT', 'Thẩm phán'])
  expect(close).toHaveBeenCalledTimes(2)
})

it('reports image errors for blank and text-only images', async () => {
  const plain = { ...page, hLines: [], vLines: [] }
  vi.mocked(ocrPdfPage)
    .mockResolvedValueOnce({ layout: { ...plain, items: [] }, confSum: 0, confCount: 0 })
    .mockResolvedValueOnce({ layout: plain, confSum: 0, confCount: 0 })
  await expect(imagesToSections([image])).rejects.toThrow('Không nhận dạng được chữ nào trong ảnh')
  await expect(imagesToSections([image])).rejects.toThrow('Không tìm thấy bảng có kẻ khung trong ảnh')
})
