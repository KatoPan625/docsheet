import { describe, expect, it, vi } from 'vitest'
import { readPdfPagesWithLib, type PdfjsLibLike } from '../pdf/parsePdf'

const OPS = {
  paintImageXObject: 85,
  save: 10,
  restore: 11,
  transform: 12,
  constructPath: 91,
  stroke: 20,
  fill: 22,
}

function makeFakePdfjs(pages: { text: string; hasImage: boolean }[]): PdfjsLibLike {
  return {
    OPS,
    getDocument: () => ({
      promise: Promise.resolve({
        numPages: pages.length,
        getPage: async (n: number) => {
          const p = pages[n - 1]
          return {
            getViewport: () => ({ width: 595, height: 842, transform: [1, 0, 0, -1, 0, 842] }),
            getOperatorList: async () => ({
              fnArray: p.hasImage ? [OPS.paintImageXObject] : [],
              argsArray: p.hasImage ? [['img1']] : [],
            }),
            getTextContent: async () => ({
              items: p.text
                ? [{ str: p.text, transform: [1, 0, 0, 1, 50, 750], width: 120, height: 12, fontName: 'F1' }]
                : [],
              styles: {},
            }),
            render: () => ({ promise: Promise.resolve() }),
            commonObjs: { has: () => false, get: () => null },
            objs: { has: () => false, get: () => null },
          }
        },
        cleanup: async () => {},
        destroy: async () => {},
      }),
    }),
  }
}

describe('readPdfPagesWithLib ocr option', () => {
  it('runs OCR by default when ocr option is omitted', async () => {
    const fakePdfjs = makeFakePdfjs([
      { text: '', hasImage: true },
      { text: 'Trang có chữ đầy đủ rồi', hasImage: false },
    ])
    const ocrPage = vi.fn(async () => ({
      layout: {
        width: 595,
        height: 842,
        items: [{ str: 'Chữ OCR giả lập', x: 50, y: 100, w: 90, h: 12, bold: false }],
        hLines: [],
        vLines: [],
      },
      confSum: 90,
      confCount: 1,
    }))

    const res = await readPdfPagesWithLib(new Uint8Array([1, 2, 3]), fakePdfjs, 'scan.pdf', { ocrPage })
    expect(ocrPage).toHaveBeenCalledTimes(1)
    expect(res.ocr).toEqual({ pagesOcred: 1, avgConfidence: 90 })
    expect(res.pagesUnread).toBeUndefined()
    expect(res.pages[0].items[0].str).toBe('Chữ OCR giả lập')
  })

  it('skips OCR and reports pagesUnread when ocr is false', async () => {
    const fakePdfjs = makeFakePdfjs([
      { text: '', hasImage: true },
      { text: 'Trang có chữ đầy đủ rồi', hasImage: false },
      { text: 'ngắn', hasImage: true },
    ])
    const ocrPage = vi.fn()

    const res = await readPdfPagesWithLib(new Uint8Array([1, 2, 3]), fakePdfjs, 'mix.pdf', {
      ocr: false,
      ocrPage,
    })
    expect(ocrPage).not.toHaveBeenCalled()
    expect(res.ocr).toBeUndefined()
    expect(res.pagesUnread).toBe(2)
    expect(res.pages[1].items[0].str).toBe('Trang có chữ đầy đủ rồi')
  })
})
