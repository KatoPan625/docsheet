import { beforeEach, describe, expect, it, vi } from 'vitest'
import type { Item } from '../docx/parseDocx'
import type { OcrPageContext, OcrPageResult, OcrRenderablePage } from '../pdf/ocrPdf'
import { imagesToMarkdown, pageBox } from './imagesToMarkdown'
import { itemsToMarkdown } from './markdown'

const ocrPdfPageMock = vi.fn<(page: OcrRenderablePage, ctx: OcrPageContext) => Promise<OcrPageResult>>()

vi.mock('../pdf/ocrPdf', () => ({
  ocrPdfPage: ocrPdfPageMock,
}))

const table = (rows: string[][]): Item => ({ kind: 't', rows, spanRows: new Set() })

describe('itemsToMarkdown', () => {
  it('normalizes OCR text in headings, paragraphs, and table cells', () => {
    const md = itemsToMarkdown([
      { kind: 'h', h: { level: 1, title: 'I. THÀNH PHÔ HỒ CHÍ MINH' } },
      { kind: 'p', text: 'Thâm phán Nguyễn Văn An, đơn vị KVI1' },
      table([
        ['Mục', 'Nội dung'],
        ['1', 'Hội đồng thầm định tại THÀNH PHÔ'],
      ]),
    ])

    expect(md).toBe(
      [
        '## I. THÀNH PHỐ HỒ CHÍ MINH',
        '',
        'Thẩm phán Nguyễn Văn An, đơn vị KV11',
        '',
        '| Mục | Nội dung |',
        '| --- | --- |',
        '| 1 | Hội đồng thẩm định tại THÀNH PHỐ |',
      ].join('\n'),
    )
  })

  it('converts level 2 headings to ### only when followed by a non-empty table', () => {
    const md = itemsToMarkdown([
      { kind: 'h', h: { level: 2, title: '1. Danh sách minh họa' } },
      { kind: 'p', text: '   ' },
      table([
        ['STT', 'Tên'],
        ['1', 'Trần Thị Bình'],
      ]),
      { kind: 'h', h: { level: 2, title: '2. Dòng liệt kê thường' } },
      { kind: 'p', text: 'Nội dung tiếp theo' },
      { kind: 'h', h: { level: 2, title: '3. Theo sau là bảng rỗng' } },
      table([['  ', '']]),
      { kind: 'h', h: { level: 2, title: '4. Dòng cuối cùng' } },
    ])

    expect(md).toBe(
      [
        '### 1. Danh sách minh họa',
        '',
        '| STT | Tên |',
        '| --- | --- |',
        '| 1 | Trần Thị Bình |',
        '',
        '2. Dòng liệt kê thường  ',
        'Nội dung tiếp theo  ',
        '3. Theo sau là bảng rỗng  ',
        '4. Dòng cuối cùng',
      ].join('\n'),
    )
  })

  it('separates paragraphs and preserves internal line breaks', () => {
    const md = itemsToMarkdown([
      { kind: 'p', text: '' },
      { kind: 'p', text: 'Dòng thứ nhất' },
      { kind: 'p', text: '   \n\t  ' },
      { kind: 'p', text: 'Dòng thứ hai\nDòng thứ ba' },
      { kind: 'p', text: '  ' },
    ])

    expect(md).toBe('Dòng thứ nhất\n\nDòng thứ hai  \nDòng thứ ba')
  })

  it('drops weak OCR strips and renders a single populated row as text from 60%', () => {
    const strip = (conf: number): Item => ({
      kind: 't', rows: [[], ['Mẫu', 'A'], ['']], spanRows: new Set(),
      confs: [[], [{ conf: 80, src: [] }, { conf, src: [] }], []],
    })
    expect(itemsToMarkdown([strip(39)])).toBe('')
    expect(itemsToMarkdown([strip(40)])).toBe('Mẫu A')
    expect(itemsToMarkdown([{
      kind: 't', rows: [[], ['Mẫu', 'A']], spanRows: new Set(),
      confs: [[], [{ src: [] }, { conf: 39, src: [] }]],
    }])).toBe('')
    expect(itemsToMarkdown([table([['A']])], { ocr: false })).toContain('| A |')
  })

  it('renders GFM tables with blank lines, escaping, <br>, column padding, and skips empty tables', () => {
    const md = itemsToMarkdown([
      table([]),
      table([[]]),
      table([
        [' ', ''],
        ['', '   '],
      ]),
      { kind: 'p', text: 'Đoạn mở đầu' },
      table([
        ['Mã', 'Ghi chú'],
        ['A\\1|2', 'dòng 1\ndòng 2', 'cột thừa'],
        ['B\\|3'],
      ]),
      { kind: 'p', text: 'Đoạn kết' },
    ])

    expect(md).toBe(
      [
        'Đoạn mở đầu',
        '',
        '| Mã | Ghi chú |  |',
        '| --- | --- | --- |',
        '| A\\\\1\\|2 | dòng 1<br>dòng 2 | cột thừa |',
        '| B\\\\\\|3 |  |  |',
        '',
        'Đoạn kết',
      ].join('\n'),
    )
  })

  it('escapes Markdown line prefixes and inline characters without escaping numbered lines', () => {
    const md = itemsToMarkdown([
      { kind: 'p', text: '# không phải heading' },
      { kind: 'p', text: '> trích dẫn' },
      { kind: 'p', text: '+ dấu cộng' },
      { kind: 'p', text: '- dấu trừ' },
      { kind: 'p', text: '* dấu sao đầu dòng' },
      { kind: 'p', text: '=== gạch ngang' },
      { kind: 'p', text: '--- gạch trừ' },
      { kind: 'p', text: 'Thẻ <b> và *nghiêng* và _gạch_ và `mã`' },
      { kind: 'p', text: '1. Giữ nguyên số thứ tự' },
    ])

    expect(md).toBe(
      [
        '\\# không phải heading',
        '\\> trích dẫn',
        '\\+ dấu cộng',
        '\\- dấu trừ',
        '\\* dấu sao đầu dòng',
        '\\=== gạch ngang',
        '\\--- gạch trừ',
        'Thẻ \\<b> và \\*nghiêng\\* và \\_gạch\\_ và \\`mã\\`',
        '1. Giữ nguyên số thứ tự',
      ].join('  \n'),
    )
  })
})

describe('pageBox', () => {
  it('fits a large portrait image inside A4 portrait with at least 24 pt margins', () => {
    const box = pageBox(2480, 3508)
    expect(box.margin).toBeGreaterThanOrEqual(24)
    expect(box.imageWidth).toBeCloseTo(595.2, 1)
    expect(box.imageHeight).toBeCloseTo(841.89, 1)
    expect(box.imageWidth / box.imageHeight).toBeCloseTo(2480 / 3508, 4)
    expect(box.width).toBeCloseTo(box.imageWidth + box.margin * 2, 4)
    expect(box.height).toBeCloseTo(box.imageHeight + box.margin * 2, 4)
  })

  it('keeps small images at 0.75 pt per px without upscaling and adds at least 24 pt margins', () => {
    const box = pageBox(400, 200)
    expect(box.margin).toBeGreaterThanOrEqual(24)
    expect(box.imageWidth).toBeCloseTo(300, 4)
    expect(box.imageHeight).toBeCloseTo(150, 4)
    expect(box.width).toBeCloseTo(300 + box.margin * 2, 4)
    expect(box.height).toBeCloseTo(150 + box.margin * 2, 4)
  })

  it('fits a large landscape image inside A4 landscape preserving aspect ratio', () => {
    const box = pageBox(3000, 2000)
    expect(box.margin).toBeGreaterThanOrEqual(24)
    expect(box.width).toBeGreaterThan(box.height)
    expect(box.imageWidth).toBeCloseTo(841.89, 1)
    expect(box.imageHeight).toBeCloseTo(561.26, 1)
    expect(box.imageWidth / box.imageHeight).toBeCloseTo(3000 / 2000, 4)
    expect(box.width).toBeCloseTo(box.imageWidth + box.margin * 2, 4)
    expect(box.height).toBeCloseTo(box.imageHeight + box.margin * 2, 4)
  })
})

describe('imagesToMarkdown', () => {
  beforeEach(() => {
    ocrPdfPageMock.mockReset()
  })

  it('processes images sequentially, uses viewport dimensions in render, and closes each bitmap', async () => {
    const events: string[] = []
    const drawImage = vi.fn()
    const fillRect = vi.fn()
    const fakeCtx = {
      fillStyle: '',
      fillRect,
      drawImage,
    } as unknown as CanvasRenderingContext2D

    const makeBitmap = (name: string, width: number, height: number) =>
      ({
        width,
        height,
        close: vi.fn(() => {
          events.push(`close:${name}`)
        }),
      }) as unknown as ImageBitmap

    const b1 = makeBitmap('anh-1.png', 400, 200)
    const b2 = makeBitmap('anh-2.png', 400, 200)

    ocrPdfPageMock.mockImplementation(async (page, ctx) => {
      events.push(`ocr:${ctx.fileName}:${ctx.pageNum}/${ctx.totalPages}`)
      const vp = page.getViewport({ scale: 3 })
      await page.render?.({ canvasContext: fakeCtx, viewport: vp }).promise
      return {
        layout: {
          width: vp.width / 3,
          height: vp.height / 3,
          items: [
            {
              str: ctx.pageNum === 1 ? 'Nội dung trang một' : 'Nội dung trang hai',
              x: 40,
              y: 40,
              w: 120,
              h: 12,
              bold: false,
              conf: ctx.pageNum === 1 ? 80 : 90,
            },
          ],
          hLines: [],
          vLines: [],
        },
        confSum: ctx.pageNum === 1 ? 80 : 180,
        confCount: ctx.pageNum === 1 ? 1 : 2,
      }
    })

    const result = await imagesToMarkdown([
      {
        name: 'anh-1.png',
        decode: async () => {
          events.push('decode:anh-1.png')
          return b1
        },
      },
      {
        name: 'anh-2.png',
        decode: async () => {
          events.push('decode:anh-2.png')
          return b2
        },
      },
    ])

    expect(events).toEqual([
      'decode:anh-1.png',
      'ocr:anh-1.png:1/2',
      'close:anh-1.png',
      'decode:anh-2.png',
      'ocr:anh-2.png:2/2',
      'close:anh-2.png',
    ])

    const box = pageBox(400, 200)
    expect(fillRect).toHaveBeenCalledWith(0, 0, box.width * 3, box.height * 3)
    expect(drawImage).toHaveBeenNthCalledWith(
      1,
      b1,
      box.margin * 3,
      box.margin * 3,
      box.imageWidth * 3,
      box.imageHeight * 3,
    )
    expect(result.markdown).toBe('Nội dung trang một\n\nNội dung trang hai')
    expect(result.avgConfidence).toBe(Math.round((80 + 180) / 3))
  })

  it('closes the bitmap even when OCR throws', async () => {
    const close = vi.fn()
    ocrPdfPageMock.mockRejectedValueOnce(new Error('Lỗi OCR giả lập'))

    await expect(
      imagesToMarkdown([
        {
          name: 'loi.png',
          decode: async () => ({ width: 800, height: 600, close }) as unknown as ImageBitmap,
        },
      ]),
    ).rejects.toThrow('Lỗi OCR giả lập')

    expect(close).toHaveBeenCalledTimes(1)
  })

  it('throws when no text is recognized or input is empty', async () => {
    await expect(imagesToMarkdown([])).rejects.toThrow('Không nhận dạng được chữ nào trong ảnh')

    const close = vi.fn()
    ocrPdfPageMock.mockResolvedValueOnce({
      layout: {
        width: 348,
        height: 198,
        items: [],
        hLines: [],
        vLines: [],
      },
      confSum: 0,
      confCount: 0,
    })

    await expect(
      imagesToMarkdown([
        {
          name: 'trang-trang.png',
          decode: async () => ({ width: 400, height: 200, close }) as unknown as ImageBitmap,
        },
      ]),
    ).rejects.toThrow('Không nhận dạng được chữ nào trong ảnh')

    expect(close).toHaveBeenCalledTimes(1)
  })
})
