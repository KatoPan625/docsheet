import { describe, expect, it } from 'vitest'
import { groupFiles } from '../merge/merge'
import { buildReport } from '../report/report'
import { detectRoles } from '../report/template'
import { findTableGrids, parsePdfLayout } from './layout'
import {
  invertDarkAreas,
  adaptiveBinarize,
  clearBorderResidue,
  computeLineInkDensity,
  countInkPixels,
  detectGridLines,
  downsampleGray2x,
  eraseBorders,
  enhanceGrayForOcr,
  estimateSkewAngle,
  findInkBounds,
  isCrossMark,
  isSingleTextLine,
  dropMarginNoise,
  isOcrJunk,
  normalizeOcrCellText,
  ocrBlocksToTextBoxes,
  rgbaToGray,
  rotateGray,
} from './ocrImage'
import { parsePdfWithLib, type PdfjsLibLike } from './parsePdf'

function createBlankGray(w: number, h: number, bg = 255): Uint8Array {
  const buf = new Uint8Array(w * h)
  buf.fill(bg)
  return buf
}

function drawHLine(buf: Uint8Array, w: number, h: number, y: number, x1: number, x2: number, thick = 2, val = 10) {
  for (let yy = Math.max(0, y); yy < Math.min(h, y + thick); yy++) {
    for (let xx = Math.max(0, x1); xx <= Math.min(w - 1, x2); xx++) {
      buf[yy * w + xx] = val
    }
  }
}

function drawVLine(buf: Uint8Array, w: number, h: number, x: number, y1: number, y2: number, thick = 2, val = 10) {
  for (let yy = Math.max(0, y1); yy <= Math.min(h - 1, y2); yy++) {
    for (let xx = Math.max(0, x); xx < Math.min(w, x + thick); xx++) {
      buf[yy * w + xx] = val
    }
  }
}

function drawRect(buf: Uint8Array, w: number, h: number, x0: number, y0: number, x1: number, y1: number, val = 20) {
  for (let y = Math.max(0, y0); y < Math.min(h, y1); y++) {
    for (let x = Math.max(0, x0); x < Math.min(w, x1); x++) {
      buf[y * w + x] = val
    }
  }
}

describe('ocrImage pure image and grid helpers', () => {
  it('converts RGBA to gray and binarizes unevenly lit background', () => {
    const w = 120
    const h = 80
    const rgba = new Uint8ClampedArray(w * h * 4)
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        // Uneven shadow gradient from 245 (left) down to 165 (right)
        const bg = Math.round(245 - (x / w) * 80)
        const isInk = x >= 40 && x <= 80 && y >= 30 && y <= 33
        const v = isInk ? 30 : bg
        const p = (y * w + x) * 4
        rgba[p] = v
        rgba[p + 1] = v
        rgba[p + 2] = v
        rgba[p + 3] = 255
      }
    }

    const gray = rgbaToGray(rgba, w, h)
    expect(gray[0]).toBeGreaterThan(240)
    const bin = adaptiveBinarize(gray, w, h, 25)
    expect(bin[31 * w + 60]).toBe(1)
    expect(bin[10 * w + 10]).toBe(0)
    expect(bin[10 * w + 110]).toBe(0)
  })

  it('estimates and corrects +2 degree page skew', () => {
    const w = 400
    const h = 300
    const straight = createBlankGray(w, h)
    for (const y of [60, 110, 160, 210]) {
      drawHLine(straight, w, h, y, 40, 360, 3, 15)
    }
    const tilted = rotateGray(straight, w, h, -2)
    const binTilted = adaptiveBinarize(tilted, w, h)
    const detected = estimateSkewAngle(binTilted, w, h)
    expect(detected).toBeGreaterThan(1.4)
    expect(detected).toBeLessThan(2.6)

    const deskewed = rotateGray(tilted, w, h, detected)
    const binAfter = adaptiveBinarize(deskewed, w, h)
    const residual = estimateSkewAngle(binAfter, w, h)
    expect(Math.abs(residual)).toBeLessThan(0.5)
  })

  it('detects bordered table grid with merged section row, vertical merge, 2px gap, and noise', () => {
    const scale = 2
    const w = 600
    const h = 420
    const gray = createBlankGray(w, h)

    // Outer & row horizontal borders at y = 60, 110, 160, 240, 320
    drawHLine(gray, w, h, 60, 50, 550, 2)
    drawHLine(gray, w, h, 110, 50, 550, 2)
    drawHLine(gray, w, h, 160, 50, 550, 2)
    // Vertical merge on col 2 (x = 350..550): skip internal horizontal line at y = 240 for col 2
    drawHLine(gray, w, h, 240, 50, 350, 2)
    drawHLine(gray, w, h, 320, 50, 550, 2)

    // Inject a 2px gap inside a horizontal line to verify gap bridging
    gray[110 * w + 200] = 255
    gray[110 * w + 201] = 255
    gray[111 * w + 200] = 255
    gray[111 * w + 201] = 255

    // Vertical borders: outer at 50, 550 for full height; inner 130, 350 start below merged section row (y=110)
    drawVLine(gray, w, h, 50, 60, 322, 2)
    drawVLine(gray, w, h, 130, 110, 322, 2)
    drawVLine(gray, w, h, 350, 110, 322, 2)
    drawVLine(gray, w, h, 550, 60, 322, 2)

    // Isolated short underline outside table that should be ignored
    drawHLine(gray, w, h, 25, 60, 140, 2)

    const bin = adaptiveBinarize(gray, w, h)
    const { hLines, vLines } = detectGridLines(bin, w, h, scale)
    const grids = findTableGrids(hLines, vLines)

    expect(grids).toHaveLength(1)
    const grid = grids[0]
    expect(grid.xs).toHaveLength(4)
    expect(grid.ys).toHaveLength(5)

    // Top row is merged across all 3 columns (c0=0, c1=3)
    const topSpan = grid.cells.find((c) => c.r0 === 0 && c.c0 === 0)
    expect(topSpan?.c1).toBe(3)

    // Last column rows 2..3 are vertically merged (r0=2, r1=4)
    const vMerged = grid.cells.find((c) => c.r0 === 2 && c.c0 === 2)
    expect(vMerged?.r1).toBe(4)
  })

  it('checks ink pixels, single vs multi-line bands, ink density, and OCR box mapping', () => {
    const w = 120
    const h = 80
    const gray = createBlankGray(w, h)
    drawRect(gray, w, h, 10, 12, 80, 20, 30)
    drawRect(gray, w, h, 10, 38, 80, 46, 30)

    const enhanced = enhanceGrayForOcr(gray)
    expect(enhanced[15 * w + 20]).toBe(0)
    expect(enhanced[0]).toBe(255)
    expect(countInkPixels(enhanced, w, 0, 0, 120, 28)).toBeGreaterThan(100)
    expect(countInkPixels(enhanced, w, 90, 50, 118, 78)).toBe(0)

    const bin = adaptiveBinarize(gray, w, h)
    expect(isSingleTextLine(bin, w, 5, 5, 90, 28, 2)).toBe(true)
    expect(isSingleTextLine(bin, w, 5, 5, 90, 55, 2)).toBe(false)
    expect(computeLineInkDensity(bin, w, 10, 12, 80, 20)).toBeGreaterThan(0.5)

    const mapped = ocrBlocksToTextBoxes(
      [
        {
          paragraphs: [
            {
              lines: [
                {
                  words: [
                    { text: 'Nguyễn', confidence: 92, bbox: { x0: 20, y0: 24, x1: 60, y1: 44 } },
                    { text: '  ', confidence: 10, bbox: { x0: 62, y0: 24, x1: 66, y1: 44 } },
                    { text: 'An', confidence: 88, bbox: { x0: 70, y0: 24, x1: 90, y1: 44 } },
                  ],
                },
              ],
            },
          ],
        },
      ],
      100,
      200,
      16,
      2,
      true,
    )

    expect(mapped.items).toEqual([
      { str: 'Nguyễn', x: 52, y: 104, w: 20, h: 10, bold: true, conf: 92 },
      { str: 'An', x: 77, y: 104, w: 10, h: 10, bold: true, conf: 88 },
    ])
    expect(mapped.confSum).toBe(180)
    expect(mapped.confCount).toBe(2)
  })

  it('clears residual border lines on cell edges and finds tight ink bounds', () => {
    const w = 40
    const h = 30
    const gray = createBlankGray(w, h)
    // Simulate residual 2px left border & 1px top border, plus inner text block
    drawVLine(gray, w, h, 0, 0, h - 1, 2, 15)
    drawHLine(gray, w, h, 0, 0, w - 1, 1, 15)
    drawRect(gray, w, h, 10, 8, 28, 20, 25)

    clearBorderResidue(gray, w, h, 4)
    expect(gray[15 * w + 0]).toBe(255)
    expect(gray[15 * w + 1]).toBe(255)
    expect(gray[20]).toBe(255)

    const bounds = findInkBounds(gray, w, 0, 0, w, h)
    expect(bounds).toEqual({ x0: 10, y0: 8, x1: 28, y1: 20 })
    expect(findInkBounds(createBlankGray(w, h), w, 0, 0, w, h)).toBeNull()
  })

  it('erases a bent border but keeps a letter close to it, and leaves no speck in the corners', () => {
    const [w, h] = [90, 120]
    const gray = createBlankGray(w, h)
    for (let y = 0; y < h; y++) gray.fill(20, y * w + (y < 60 ? 0 : 1), y * w + (y < 60 ? 2 : 3)) // moves 1 px half way
    drawHLine(gray, w, h, 0, 0, w - 1, 2, 20)
    gray[6 * w + 6] = 150 // where the two borders cross
    drawRect(gray, w, h, 6, 50, 14, 66, 20)
    eraseBorders(gray, w, h, 8)
    expect(findInkBounds(gray, w, 0, 0, w, h)).toEqual({ x0: 6, y0: 50, x1: 14, y1: 66 })
  })

  it('does not erase a digit beside a border that is missing', () => {
    const [w, h] = [100, 40]
    const gray = createBlankGray(w, h)
    drawVLine(gray, w, h, 6, 9, 30, 3, 20)
    eraseBorders(gray, w, h, 8)
    expect(findInkBounds(gray, w, 0, 0, w, h)).toEqual({ x0: 6, y0: 9, x1: 9, y1: 31 })
  })

  it('keeps the first letters of a column full of text that touches the border', () => {
    const [w, h] = [90, 160]
    const gray = createBlankGray(w, h)
    drawVLine(gray, w, h, 0, 0, h - 1, 2, 20)
    for (let y = 10; y < 150; y += 20) drawRect(gray, w, h, 2, y, 7, y + 13, 20)
    eraseBorders(gray, w, h, 8)
    expect(countInkPixels(gray, w, 0, 0, w, h)).toBeGreaterThan(7 * 13 * 3)
  })

  it('knows a lone x from other letters', () => {
    const letter = (rows: string[]) => {
      const zoom = 3
      const [w, h] = [rows[0].length * zoom, rows.length * zoom]
      return isCrossMark(Uint8Array.from({ length: w * h }, (_, i) => (rows[Math.floor(i / w / zoom)][Math.floor((i % w) / zoom)] === '#' ? 40 : 255)), w, h)
    }
    expect(letter(['#...#', '.#.#.', '..#..', '.#.#.', '#...#'])).toBe(true)
    expect(letter(['#...#', '##.##', '#.#.#', '#...#', '#...#'])).toBe(false) // M
    expect(letter(['.###.', '#...#', '#...#', '#...#', '.###.'])).toBe(false) // o
    expect(letter(['.###.', '#...#', '#...#', '.###.', '.###.', '#...#', '#...#', '.###.'])).toBe(false) // 8
    expect(letter(['..#..', '..#..', '#####', '..#..', '..#..'])).toBe(false) // +
    expect(letter(['#...#', '.#.#.', '..#..', '..#..', '..#..'])).toBe(false) // Y
  })

  it('does not take the same letter in every row for a border', () => {
    const [w, h] = [600, 420]
    const gray = createBlankGray(w, h)
    for (let y = 40; y <= 400; y += 24) drawHLine(gray, w, h, y, 50, 550, 2)
    for (const x of [50, 160, 550]) drawVLine(gray, w, h, x, 40, 401, 2)
    for (let y = 40; y < 400; y += 24) drawVLine(gray, w, h, 170, y + 6, y + 20, 2)
    const { hLines, vLines } = detectGridLines(adaptiveBinarize(gray, w, h), w, h, 2)
    expect(findTableGrids(hLines, vLines).map((g) => g.xs.length)).toEqual([3])
    // a dashed border still counts
    const dashed = createBlankGray(w, h)
    for (let y = 40; y <= 400; y += 24) drawHLine(dashed, w, h, y, 50, 550, 2)
    for (const x of [50, 550]) drawVLine(dashed, w, h, x, 40, 401, 2)
    for (let y = 40; y < 400; y += 10) drawVLine(dashed, w, h, 160, y, y + 7, 2)
    const found = detectGridLines(adaptiveBinarize(dashed, w, h), w, h, 2)
    expect(findTableGrids(found.hLines, found.vLines).map((g) => g.xs.length)).toEqual([3])
  })

  it('ignores scan edge shadows and single-touch vertical text strokes inside cells', () => {
    const scale = 2
    const w = 600
    const h = 420
    const gray = createBlankGray(w, h)

    // Scanner dark border shadow hugging page edges (within 4px of top/left)
    drawHLine(gray, w, h, 2, 0, 599, 3, 10)
    drawVLine(gray, w, h, 2, 0, 419, 3, 10)

    // Real 2-col table
    drawHLine(gray, w, h, 60, 50, 550, 2)
    drawHLine(gray, w, h, 140, 50, 550, 2)
    drawHLine(gray, w, h, 240, 50, 550, 2)
    drawVLine(gray, w, h, 50, 60, 242, 2)
    drawVLine(gray, w, h, 160, 60, 242, 2)
    drawVLine(gray, w, h, 550, 60, 242, 2)

    // Spurious vertical stroke touching only 1 horizontal line inside a cell
    drawVLine(gray, w, h, 300, 140, 185, 2)

    const bin = adaptiveBinarize(gray, w, h)
    const { hLines, vLines } = detectGridLines(bin, w, h, scale)
    const grids = findTableGrids(hLines, vLines)

    expect(grids).toHaveLength(1)
    expect(grids[0].xs).toHaveLength(3)
    expect(grids[0].ys).toHaveLength(3)
  })

  it('keeps newline between case number and date in narrow cells', () => {
    const res = parsePdfLayout([
      {
        width: 595,
        height: 842,
        hLines: [
          { y: 60, x1: 50, x2: 200 },
          { y: 85, x1: 50, x2: 200 },
          { y: 125, x1: 50, x2: 200 },
        ],
        vLines: [
          { x: 50, y1: 60, y2: 125 },
          { x: 100, y1: 60, y2: 125 },
          { x: 200, y1: 60, y2: 125 },
        ],
        items: [
          { str: 'STT', x: 55, y: 68, w: 25, h: 10, bold: true },
          { str: 'Số thụ lý', x: 105, y: 68, w: 50, h: 10, bold: true },
          { str: '1', x: 55, y: 95, w: 8, h: 10, bold: false },
          { str: '08/2023', x: 112, y: 92, w: 72, h: 10, bold: false },
          { str: '24/02/2023', x: 112, y: 106, w: 76, h: 10, bold: false },
        ],
      },
    ])

    expect(res.sections[0].tables[0][1]).toEqual(['1', '08/2023\n24/02/2023'])
  })
})

describe('parsePdfWithLib OCR integration', () => {
  it('runs ocrPage only on scanned pages in a mixed PDF and merges across page break', async () => {
    const OPS = {
      paintImageXObject: 85,
      constructPath: 91,
      stroke: 20,
      fill: 21,
      save: 10,
      restore: 11,
      transform: 12,
    }

    const ocrCalls: number[] = []

    const fakePdfjs: PdfjsLibLike = {
      OPS,
      getDocument: () => ({
        promise: Promise.resolve({
          numPages: 2,
          getPage: async (n: number) => {
            if (n === 1) {
              // Page 1 has real text layer + vector table borders (height 842, y top-down via transform [1,0,0,-1,0,842])
              return {
                getViewport: () => ({ width: 595, height: 842, transform: [1, 0, 0, -1, 0, 842] }),
                getOperatorList: async () => ({
                  fnArray: [OPS.constructPath],
                  argsArray: [
                    [
                      OPS.stroke,
                      [
                        new Float32Array([
                          // horizontal lines y_pdf = 742 (top=100), 717 (top=125), 692 (top=150)
                          0, 50, 742, 1, 350, 742,
                          0, 50, 717, 1, 350, 717,
                          0, 50, 692, 1, 350, 692,
                          // vertical lines x = 50, 110, 350
                          0, 50, 742, 1, 50, 692,
                          0, 110, 742, 1, 110, 692,
                          0, 350, 742, 1, 350, 692,
                        ]),
                      ],
                    ],
                  ],
                }),
                getTextContent: async () => ({
                  items: [
                    { str: 'I. Dân sự', transform: [1, 0, 0, 1, 50, 767], width: 60, height: 12, fontName: 'F1' },
                    { str: 'STT', transform: [1, 0, 0, 1, 56, 725], width: 25, height: 10, fontName: 'F1' },
                    { str: 'Đương sự', transform: [1, 0, 0, 1, 116, 725], width: 50, height: 10, fontName: 'F1' },
                    { str: '1', transform: [1, 0, 0, 1, 56, 700], width: 8, height: 10, fontName: 'F2' },
                    { str: 'Nguyễn Văn A', transform: [1, 0, 0, 1, 116, 700], width: 80, height: 10, fontName: 'F2' },
                  ],
                  styles: { F1: { fontFamily: 'TimesBold' }, F2: { fontFamily: 'Times' } },
                }),
                commonObjs: { has: (name: string) => name === 'F1', get: () => ({ bold: true }) },
                objs: { has: () => false, get: () => null },
              }
            }

            // Page 2: scanned image (no text items, has paintImageXObject)
            return {
              getViewport: () => ({ width: 595, height: 842, transform: [1, 0, 0, -1, 0, 842] }),
              getOperatorList: async () => ({
                fnArray: [OPS.paintImageXObject],
                argsArray: [['img_0', 1000, 1400]],
              }),
              getTextContent: async () => ({ items: [], styles: {} }),
              commonObjs: { has: () => false, get: () => null },
              objs: { has: () => false, get: () => null },
            }
          },
        }),
      }),
    }

    const res = await parsePdfWithLib(new Uint8Array([1, 2, 3]), fakePdfjs, 'mixed.pdf', {
      ocrPage: async (_page, ctx) => {
        ocrCalls.push(ctx.pageNum)
        return {
          layout: {
            width: 595,
            height: 842,
            hLines: [
              { y: 60, x1: 50, x2: 350 },
              { y: 85, x1: 50, x2: 350 },
            ],
            vLines: [
              { x: 50, y1: 60, y2: 85 },
              { x: 110, y1: 60, y2: 85 },
              { x: 350, y1: 60, y2: 85 },
            ],
            items: [
              { str: '2', x: 56, y: 68, w: 8, h: 10, bold: false },
              { str: 'Trần Thị B', x: 116, y: 68, w: 70, h: 10, bold: false },
            ],
          },
          confSum: 184,
          confCount: 2,
        }
      },
    })

    expect(ocrCalls).toEqual([2])
    expect(res.ocr).toEqual({ pagesOcred: 1, avgConfidence: 92 })
    expect(res.sections).toHaveLength(1)
    expect(res.sections[0].title).toBe('I. Dân sự')
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Đương sự'],
      ['1', 'Nguyễn Văn A'],
      ['2', 'Trần Thị B'],
    ])
  })

  it('throws clear error when scanned PDF OCR yields zero text', async () => {
    const OPS = { paintImageXObject: 85 }
    const fakePdfjs: PdfjsLibLike = {
      OPS,
      getDocument: () => ({
        promise: Promise.resolve({
          numPages: 1,
          getPage: async () => ({
            getViewport: () => ({ width: 595, height: 842, transform: [1, 0, 0, -1, 0, 842] }),
            getOperatorList: async () => ({ fnArray: [OPS.paintImageXObject], argsArray: [['img', 100, 100]] }),
            getTextContent: async () => ({ items: [], styles: {} }),
            commonObjs: { has: () => false, get: () => null },
            objs: { has: () => false, get: () => null },
          }),
        }),
      }),
    }

    await expect(
      parsePdfWithLib(new Uint8Array([1, 2, 3]), fakePdfjs, 'blank-scan.pdf', {
        ocrPage: async () => ({
          layout: { width: 595, height: 842, items: [], hLines: [], vLines: [] },
          confSum: 0,
          confCount: 0,
        }),
      }),
    ).rejects.toThrow('blank-scan.pdf: Không nhận dạng được chữ nào từ PDF ảnh scan')
  })

  it('keeps existing scan error when no ocrPage handler is passed', () => {
    expect(() => parsePdfLayout([{ width: 595, height: 842, items: [], hLines: [], vLines: [] }], 'scan.pdf')).toThrow(
      'scan.pdf: PDF dạng ảnh scan, chưa hỗ trợ (cần OCR)',
    )
  })

  it('downsamples, sharpens, normalizes conservative OCR typos, matches accent-less headers, and flags low-confidence cells', () => {
    const img = createBlankGray(8, 8, 240)
    img[2 * 8 + 2] = 20
    img[2 * 8 + 3] = 20
    const ds = downsampleGray2x(img, 8, 8)
    expect(ds.width).toBe(4)
    expect(ds.height).toBe(4)
    expect(ds.gray[1 * 4 + 1]).toBeLessThan(150)

    const sharp = enhanceGrayForOcr(img, 8, 8)
    expect(sharp[0]).toBe(255)
    expect(sharp[2 * 8 + 2]).toBe(0)

    expect(normalizeOcrCellText('KVI0 · Thâm phán · Sở Xây dụng · thẳm định')).toBe(
      'KV10 · Thẩm phán · Sở Xây dựng · thẩm định',
    )
    // word edges work next to Vietnamese letters (JS \b is ASCII-only), and parts of other words are left alone
    expect(normalizeOcrCellText('TP. THÀNH PHÔ HỖ CHÍ MINH')).toBe('TP. THÀNH PHỐ HỒ CHÍ MINH')
    expect(normalizeOcrCellText('THÀNH PHÔI')).toBe('THÀNH PHÔI')
    expect(normalizeOcrCellText('SIT · STI · 5TT · SITE · sit · 15TT · STICK')).toBe(
      'STT · STT · STT · SITE · sit · 15TT · STICK',
    )
    expect(normalizeOcrCellText('THẢM PHÁN · Thảm phán · thảm phán')).toBe(
      'THẨM PHÁN · Thảm phán · thảm phán',
    )
    expect(isOcrJunk('„', 95)).toBe(true)
    expect(isOcrJunk('-', 30)).toBe(true)
    expect(isOcrJunk('-', 90)).toBe(false)
    expect(isOcrJunk('(1)', 20)).toBe(false)
    const tb = (str: string, x: number) => ({ str, x, y: 300, w: 20, h: 10, bold: false, conf: 0 })
    expect(dropMarginNoise([tb('Sun', 2), tb('Họ', 90), tb('mm', 580)], 595, 842).map((b) => b.str)).toEqual(['Họ'])

    expect(detectRoles([['STT', 'Thâm phán được phân công', 'Số /ngày thụ lý']])).toEqual({
      caseNo: 2,
      caseType: -1,
      judge: 1,
    })

    const parsed = parsePdfLayout([
      {
        width: 595,
        height: 842,
        hLines: [
          { y: 60, x1: 50, x2: 400 },
          { y: 85, x1: 50, x2: 400 },
          { y: 115, x1: 50, x2: 400 },
        ],
        vLines: [
          { x: 50, y1: 60, y2: 115 },
          { x: 100, y1: 60, y2: 115 },
          { x: 240, y1: 60, y2: 115 },
          { x: 400, y1: 60, y2: 115 },
        ],
        items: [
          { str: 'STT', x: 55, y: 68, w: 25, h: 10, bold: true },
          { str: 'Số thụ lý', x: 105, y: 68, w: 50, h: 10, bold: true },
          { str: 'Thâm phán được phân công', x: 245, y: 68, w: 120, h: 10, bold: true },
          { str: '1', x: 55, y: 92, w: 8, h: 10, bold: false, conf: 95 },
          { str: '283/2025', x: 105, y: 92, w: 50, h: 10, bold: false, conf: 62 },
          { str: 'Dương Quốc Thái', x: 245, y: 92, w: 90, h: 10, bold: false, conf: 91 },
        ],
      },
    ])

    const { groups } = groupFiles([{ name: 'scan.pdf', sections: parsed.sections, info: parsed.info }])
    const report = buildReport(groups, { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: false })
    const lowWarnings = report.issues.filter((i) => i.msg.includes('OCR độ tin cậy thấp'))
    expect(lowWarnings).toHaveLength(1)
    expect(lowWarnings[0].column).toBe('Số thụ lý')
    expect(report.options.judges).toEqual(['Dương Quốc Thái'])
  })
})

it('reads a table heading with white text on a dark fill without inventing borders', () => {
  const scale = 4
  const [w, h] = [800, 400]
  const gray = new Uint8Array(w * h).fill(255)
  const rect = (x0: number, y0: number, x1: number, y1: number, v: number) => {
    for (let y = y0; y < y1; y++) gray.fill(v, y * w + x0, y * w + x1)
  }
  rect(100, 100, 700, 200, 97) // dark heading above one light row
  for (let x = 130; x < 660; x += 24) if (Math.abs(x - 400) > 20) rect(x, 130, x + 6, 170, 255) // white letters
  for (const x of [100, 400, 696]) rect(x, 100, x + 4, 300, 0)
  for (const y of [100, 198, 296]) rect(100, y, 700, y + 4, 0)
  const light = gray.slice(210 * w, 290 * w)

  invertDarkAreas(gray, w, h, scale)
  const { vLines, hLines } = detectGridLines(adaptiveBinarize(gray, w, h), w, h, scale)
  expect(vLines).toHaveLength(3)
  expect(hLines).toHaveLength(3)
  expect(gray[115 * w + 250]).toBeGreaterThan(220) // fill, nearly white
  expect(gray[150 * w + 133]).toBeLessThan(60) // letter
  expect(gray.slice(210 * w, 290 * w)).toEqual(light) // ordinary cells are untouched
})
