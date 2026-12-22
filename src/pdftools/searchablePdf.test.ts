import { degrees, PDFArray, PDFDocument, PDFDict, PDFName, PDFNumber } from '@cantoo/pdf-lib'
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { ocrPdfPage } from '../pdf/ocrPdf'
import { makeSearchable } from './searchablePdf'

const pdfMocks = vi.hoisted(() => ({ existingTextPages: new Set<number>() }))

vi.mock('pdfjs-dist/build/pdf.worker.min.mjs?url', () => ({
  default: new URL('../../node_modules/pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).href,
}))
vi.mock('pdfjs-dist', async (importOriginal) => {
  const actual = await importOriginal<typeof import('pdfjs-dist')>()
  return {
    ...actual,
    getDocument: (options: Parameters<typeof actual.getDocument>[0]) => {
      const task = actual.getDocument(options)
      const promise = task.promise.then((document) => ({
        numPages: document.numPages,
        getPage: async (pageNumber: number) => {
          const page = await document.getPage(pageNumber)
          if (!pdfMocks.existingTextPages.has(pageNumber)) return page
          const content = await page.getTextContent()
          const item = {
            str: 'Existing words',
            dir: 'ltr',
            width: 0,
            height: 0,
            transform: [1, 0, 0, 1, 0, 0],
            fontName: 'Helvetica',
            hasEOL: false,
          }
          return {
            getViewport: page.getViewport.bind(page),
            getTextContent: async () => ({ ...content, items: [...content.items, item] }),
            cleanup: page.cleanup.bind(page),
          }
        },
        cleanup: document.cleanup.bind(document),
      }))
      return {
        promise,
        destroy: task.destroy.bind(task),
      } as unknown as ReturnType<typeof actual.getDocument>
    },
  }
})
vi.mock('../pdf/ocrPdf', () => ({ ocrPdfPage: vi.fn() }))

const imageBytes = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/lO8AAAAASUVORK5CYII='),
  (char) => char.charCodeAt(0),
)

const sourceWords = [
  { str: 'Tiếng', x: 52, y: 62, w: 38, h: 12, bold: false },
  { str: 'Việt', x: 102, y: 62, w: 30, h: 12, bold: false },
]
const decomposedWords = [{ ...sourceWords[0], str: 'Tie\u0302\u0301ng' }, sourceWords[1]]

async function makeSource(rotations: number[] = [0, 90, 180, 270, 0]): Promise<File> {
  const document = await PDFDocument.create()
  const image = await document.embedPng(imageBytes)
  for (const rotation of rotations) {
    const page = document.addPage([300, 400])
    page.setCropBox(14, 18, 240, 340)
    page.setRotation(degrees(rotation))
    page.node.set(PDFName.of('UserUnit'), PDFNumber.of(1.25))
    page.drawImage(image, { x: 22, y: 24, width: 4, height: 4 })
    page.node.addContentStream(document.context.register(document.context.stream('2 0 0 2 35 41 cm')))
  }
  const bytes = await document.save()
  return new File([bytes], 'mau-bia.pdf', { type: 'application/pdf' })
}

function rotateBox(box: (typeof sourceWords)[number], skew: number, width: number, height: number) {
  const angle = (skew * Math.PI) / 180
  const cos = Math.cos(angle)
  const sin = Math.sin(angle)
  const cx = width / 2
  const cy = height / 2
  const points = [
    [box.x, box.y],
    [box.x + box.w, box.y],
    [box.x, box.y + box.h],
    [box.x + box.w, box.y + box.h],
  ].map(([x, y]) => {
    const dx = x - cx
    const dy = y - cy
    return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos]
  })
  const xs = points.map(([x]) => x)
  const ys = points.map(([, y]) => y)
  const x = Math.min(...xs)
  const y = Math.min(...ys)
  return { ...box, x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y }
}

async function countImages(bytes: Uint8Array): Promise<number> {
  const document = await PDFDocument.load(bytes)
  return document.getPages().reduce((total, page) => {
    const objects = page.node.Resources()?.lookup(PDFName.of('XObject'), PDFDict)
    return total + (objects?.keys().length ?? 0)
  }, 0)
}

async function readText(bytes: Uint8Array) {
  const task = getDocument({ data: new Uint8Array(bytes), useSystemFonts: true })
  const document = await task.promise
  try {
    const result = []
    for (let i = 1; i <= document.numPages; i++) {
      const page = await document.getPage(i)
      result.push({ content: await page.getTextContent(), viewport: page.getViewport({ scale: 1 }) })
    }
    return result
  } finally {
    document.cleanup()
    await task.destroy()
  }
}

afterEach(() => {
  pdfMocks.existingTextPages.clear()
  vi.mocked(ocrPdfPage).mockReset()
})

describe('makeSearchable', () => {
  it('writes invisible Vietnamese text in the right place for each rotation and preserves images', async () => {
    const file = await makeSource()
    pdfMocks.existingTextPages.add(5)
    const skew = 0.35
    vi.mocked(ocrPdfPage).mockImplementation(async (page) => {
      const viewport = page.getViewport({ scale: 1 })
      return {
        layout: {
          width: viewport.width,
          height: viewport.height,
          items: decomposedWords.map((box) => rotateBox(box, skew, viewport.width, viewport.height)),
          hLines: [],
          vLines: [],
        },
        confSum: 180,
        confCount: 2,
        skew,
      }
    })

    const result = await makeSearchable(file)
    expect(result.pagesAdded).toBe(4)
    expect(result.pagesSkipped).toBe(1)
    expect(result.avgConfidence).toBe(90)
    expect(await countImages(result.bytes)).toBe(await countImages(new Uint8Array(await file.arrayBuffer())))

    const texts = await readText(result.bytes)
    const pageStrings = texts.map((content) =>
      content.content.items.map((item) => ('str' in item ? item.str : '')).join(''),
    )
    expect(pageStrings.slice(0, 4).every((text) => text.includes('Tiếng Việt'))).toBe(true)
    expect(pageStrings[4]).not.toContain('Tiếng')

    for (let pageIndex = 0; pageIndex < 4; pageIndex++) {
      const target = texts[pageIndex].content.items.filter(
        (item): item is typeof item & { str: string; transform: number[]; width: number } => 'str' in item,
      )
      const visibleTarget = target.filter((item) => item.str.trim())
      for (let i = 0; i < sourceWords.length; i++) {
        const [a, b, c, d, e, f] = texts[pageIndex].viewport.transform
        const item = visibleTarget[i] as (typeof visibleTarget)[number] & { height: number }
        const x = a * item.transform[4] + c * item.transform[5] + e
        const y = b * item.transform[4] + d * item.transform[5] + f
        const verticalX = a * item.transform[2] + c * item.transform[3]
        const verticalY = b * item.transform[2] + d * item.transform[3]
        const verticalEndX = x + verticalX
        const verticalEndY = y + verticalY
        const itemDeterminant =
          item.transform[0] * item.transform[3] - item.transform[1] * item.transform[2]
        expect(x).toBeGreaterThanOrEqual(sourceWords[i].x - 1)
        expect(x).toBeLessThanOrEqual(sourceWords[i].x + 1)
        expect(y).toBeGreaterThanOrEqual(sourceWords[i].y + sourceWords[i].h - 1)
        expect(y).toBeLessThanOrEqual(sourceWords[i].y + sourceWords[i].h + 1)
        expect(item.width * Math.hypot(a, b)).toBeGreaterThanOrEqual(sourceWords[i].w - 1)
        expect(item.width * Math.hypot(a, b)).toBeLessThanOrEqual(sourceWords[i].w + 1)
        expect(verticalX).toBeCloseTo(0, 5)
        expect(verticalY).toBeLessThan(0)
        expect(Math.hypot(verticalX, verticalY)).toBeGreaterThanOrEqual(sourceWords[i].h - 1)
        expect(Math.hypot(verticalX, verticalY)).toBeLessThanOrEqual(sourceWords[i].h + 1)
        expect(verticalEndX).toBeGreaterThanOrEqual(sourceWords[i].x - 1)
        expect(verticalEndX).toBeLessThanOrEqual(sourceWords[i].x + 1)
        expect(verticalEndY).toBeGreaterThanOrEqual(sourceWords[i].y - 1)
        expect(verticalEndY).toBeLessThanOrEqual(sourceWords[i].y + 1)
        expect(itemDeterminant).toBeGreaterThan(0)
        expect(item.height).toBeCloseTo(Math.hypot(item.transform[2], item.transform[3]), 5)
      }
    }

    const outputDocument = await PDFDocument.load(result.bytes)
    const fonts = outputDocument
      .getPages()[0]
      .node.Resources()!
      .lookup(PDFName.of('Font'), PDFDict)
    const glyphlessFont = fonts
      .keys()
      .map((key) => fonts.lookup(key, PDFDict))
      .find((font) => font.get(PDFName.of('BaseFont'))?.toString() === '/GlyphLessFont')!
    const descendant = glyphlessFont
      .lookup(PDFName.of('DescendantFonts'), PDFArray)
      .lookup(0, PDFDict)
    const descriptor = descendant.lookup(PDFName.of('FontDescriptor'), PDFDict)
    expect(descriptor.lookup(PDFName.of('Ascent'), PDFNumber).asNumber()).toBe(1000)
    expect(descriptor.lookup(PDFName.of('Descent'), PDFNumber).asNumber()).toBe(0)
    expect(descriptor.lookup(PDFName.of('CapHeight'), PDFNumber).asNumber()).toBe(1000)
    const fontBBox = descriptor.lookup(PDFName.of('FontBBox'), PDFArray)
    expect([0, 1, 2, 3].map((index) => fontBBox.lookup(index, PDFNumber).asNumber())).toEqual([
      0, 0, 1000, 1000,
    ])
  })

  it('orders words with varied vertical bounds on one line without merging nearby lines', async () => {
    const file = await makeSource([0])
    const words = [
      { str: 'Lê', x: 290, y: 58, w: 18, h: 11, bold: false },
      { str: '9102', x: 50, y: 55, w: 30, h: 14, bold: false },
      { str: 'Giả', x: 250, y: 61, w: 24, h: 12, bold: false },
      { str: 'ngày', x: 95, y: 59, w: 32, h: 10, bold: false },
      { str: 'Phạm', x: 205, y: 57, w: 35, h: 16, bold: false },
      { str: '05/02/2025', x: 135, y: 53, w: 65, h: 16, bold: false },
      { str: 'dòng2', x: 50, y: 72, w: 38, h: 12, bold: false },
    ]
    vi.mocked(ocrPdfPage).mockImplementation(async (page) => {
      const viewport = page.getViewport({ scale: 1 })
      return {
        layout: {
          width: viewport.width,
          height: viewport.height,
          items: words,
          hLines: [],
          vLines: [],
        },
        confSum: 100,
        confCount: words.length,
      }
    })

    const result = await makeSearchable(file)
    const [page] = await readText(result.bytes)
    const text = page.content.items
      .filter((item): item is typeof item & { str: string } => 'str' in item)
      .map((item) => item.str)
      .join('')
      .replace(/\s/g, '')

    expect(text).toBe('9102ngày05/02/2025PhạmGiảLêdòng2')
  })

  it('reports the existing-text message when no page needs OCR', async () => {
    const file = await makeSource([0])
    pdfMocks.existingTextPages.add(1)
    await expect(makeSearchable(file)).rejects.toThrow('PDF đã có chữ, không cần thêm')
    expect(ocrPdfPage).not.toHaveBeenCalled()
  })

  it('stops between pages when aborted during OCR', async () => {
    const file = await makeSource([0, 90])
    let finishOcr!: (value: Awaited<ReturnType<typeof ocrPdfPage>>) => void
    vi.mocked(ocrPdfPage).mockImplementationOnce(
      () =>
        new Promise((resolve) => {
          finishOcr = resolve
        }),
    )
    const controller = new AbortController()
    const processing = makeSearchable(file, { signal: controller.signal })
    await vi.waitFor(() => expect(ocrPdfPage).toHaveBeenCalledOnce())
    controller.abort()
    finishOcr({
      layout: { width: 300, height: 400, items: sourceWords, hLines: [], vLines: [] },
      confSum: 100,
      confCount: 2,
    })
    await expect(processing).rejects.toMatchObject({ name: 'AbortError' })
    expect(ocrPdfPage).toHaveBeenCalledOnce()
  })
})
