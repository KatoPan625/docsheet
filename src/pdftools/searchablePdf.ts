import { PASSWORD_ERROR } from './pages'
import type { TextBox } from '../pdf/layout'
import type { OcrPageResult } from '../pdf/ocrPdf'
import type { PDFContext, PDFDocument, PDFPage, PDFRef } from '@cantoo/pdf-lib'

export interface SearchablePdfOptions {
  signal?: AbortSignal
  onProgress?: (done: number, total: number) => void
}

interface PdfjsViewport {
  width: number
  height: number
  transform: number[]
}

interface PdfjsPage {
  getViewport: (opts: { scale: number }) => PdfjsViewport
  getTextContent: () => Promise<{ items: Array<{ str?: string }> }>
  cleanup?: () => void
}

interface PdfjsDocument {
  numPages: number
  getPage: (page: number) => Promise<PdfjsPage>
  cleanup?: () => Promise<void>
  destroy?: () => Promise<void>
}

interface PdfjsTask {
  promise: Promise<PdfjsDocument>
  destroy?: () => Promise<void>
}

interface PdfjsLibrary {
  GlobalWorkerOptions: { workerSrc: string }
  getDocument: (source: { data: Uint8Array; verbosity?: number; useSystemFonts?: boolean }) => PdfjsTask
}

interface PageText {
  pageIndex: number
  viewport: PdfjsViewport
  boxes: TextBox[]
}

const CORRUPT_ERROR = 'Không thể đọc file PDF (file bị hỏng hoặc không đúng định dạng)'
const NO_TEXT_ERROR = 'Không nhận dạng được chữ nào trong PDF'

function isAbortError(err: unknown): boolean {
  return (err as { name?: string } | null)?.name === 'AbortError'
}

function checkAborted(signal?: AbortSignal): void {
  if (signal?.aborted) throw new DOMException('Đã hủy thao tác', 'AbortError')
}

function pdfNumber(value: number): string {
  return Number.isFinite(value) ? String(Number(value.toFixed(5))) : '0'
}

function toUtf16Hex(value: string): string {
  let hex = ''
  for (let i = 0; i < value.length; i++) hex += value.charCodeAt(i).toString(16).padStart(4, '0')
  return hex.toUpperCase()
}

function makeToUnicodeCMap(charToCid: Map<string, number>): string {
  const entries = [...charToCid.entries()]
  const lines = [
    '/CIDInit /ProcSet findresource begin',
    '12 dict begin',
    'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /Adobe-Identity-UCS def',
    '/CMapType 2 def',
    '1 begincodespacerange',
    '<0000> <FFFF>',
    'endcodespacerange',
  ]
  for (let i = 0; i < entries.length; i += 100) {
    const batch = entries.slice(i, i + 100)
    lines.push(`${batch.length} beginbfchar`)
    for (const [char, cid] of batch) {
      lines.push(`<${cid.toString(16).padStart(4, '0')}> <${toUtf16Hex(char)}>`)
    }
    lines.push('endbfchar')
  }
  lines.push('endcmap', 'CMapName currentdict /CMap defineresource pop', 'end', 'end')
  return lines.join('\n')
}

function transformSkewBox(box: TextBox, skew: number, width: number, height: number): TextBox {
  if (!skew) return box
  const angle = (skew * Math.PI) / 180
  const cos = Math.cos(angle)
  const sin = Math.sin(angle)
  const cx = width / 2
  const cy = height / 2
  const corners = [
    [box.x, box.y],
    [box.x + box.w, box.y],
    [box.x, box.y + box.h],
    [box.x + box.w, box.y + box.h],
  ].map(([x, y]) => {
    const dx = x - cx
    const dy = y - cy
    return [cx + dx * cos + dy * sin, cy - dx * sin + dy * cos]
  })
  const xs = corners.map(([x]) => x)
  const ys = corners.map(([, y]) => y)
  const x = Math.min(...xs)
  const y = Math.min(...ys)
  const right = Math.max(...xs)
  const bottom = Math.max(...ys)
  return { ...box, x, y, w: right - x, h: bottom - y }
}

function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b)
  const middle = Math.floor(sorted.length / 2)
  return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2
}

function orderedBoxes(items: TextBox[], skew: number, width: number, height: number): TextBox[] {
  const sorted = items.map((item) => transformSkewBox(item, skew, width, height)).sort((a, b) => a.y - b.y)
  const lines: Array<{ boxes: TextBox[] }> = []
  for (const box of sorted) {
    const line = lines
      .map((candidate) => {
        const top = median(candidate.boxes.map((item) => item.y))
        const bottom = median(candidate.boxes.map((item) => item.y + item.h))
        const overlap = Math.max(0, Math.min(bottom, box.y + box.h) - Math.max(top, box.y))
        const ratio = overlap / Math.min(bottom - top, box.h)
        return { candidate, ratio }
      })
      .filter(({ ratio }) => ratio >= 0.5)
      .sort((a, b) => b.ratio - a.ratio)[0]?.candidate
    if (line) {
      line.boxes.push(box)
    } else {
      lines.push({ boxes: [box] })
    }
  }
  return lines
    .sort(
      (a, b) =>
        median(a.boxes.map((box) => box.y + box.h / 2)) -
        median(b.boxes.map((box) => box.y + box.h / 2)),
    )
    .flatMap((line) => line.boxes.sort((a, b) => a.x - b.x))
}

function inverseViewportPoint(viewport: PdfjsViewport, x: number, y: number): [number, number] {
  const [a, b, c, d, e, f] = viewport.transform
  const determinant = a * d - b * c
  if (!determinant) throw new Error('Không thể xác định tọa độ trang PDF')
  return [(d * (x - e) - c * (y - f)) / determinant, (-b * (x - e) + a * (y - f)) / determinant]
}

function encodeCidText(text: string, charToCid: Map<string, number>): string {
  let output = ''
  for (const char of text) {
    const cid = charToCid.get(char)
    if (cid === undefined) throw new Error('Không thể mã hóa lớp chữ PDF')
    output += cid.toString(16).padStart(4, '0')
  }
  return output.toUpperCase()
}

function makeGlyphlessFont(
  context: PDFContext,
  pdfLib: typeof import('@cantoo/pdf-lib'),
  charToCid: Map<string, number>,
): PDFRef {
  const { PDFArray, PDFDict, PDFName, PDFNumber, PDFString } = pdfLib
  const info = PDFDict.withContext(context)
  info.set(PDFName.of('Registry'), PDFString.of('Adobe'))
  info.set(PDFName.of('Ordering'), PDFString.of('Identity'))
  info.set(PDFName.of('Supplement'), PDFNumber.of(0))

  const descriptor = context.obj({
    Type: 'FontDescriptor',
    FontName: 'GlyphLessFont',
    Flags: 4,
    FontBBox: [0, 0, 1000, 1000],
    ItalicAngle: 0,
    Ascent: 1000,
    Descent: 0,
    CapHeight: 1000,
    StemV: 0,
  })
  const descriptorRef = context.register(descriptor)
  const cidFont = context.obj({
    Type: 'Font',
    Subtype: 'CIDFontType2',
    BaseFont: 'GlyphLessFont',
    CIDSystemInfo: info,
    FontDescriptor: descriptorRef,
    CIDToGIDMap: 'Identity',
    DW: 1000,
  })
  const cidFontRef = context.register(cidFont)
  const descendants = PDFArray.withContext(context)
  descendants.push(cidFontRef)
  const cmap = context.stream(makeToUnicodeCMap(charToCid))
  const cmapRef = context.register(cmap)
  const type0 = context.obj({
    Type: 'Font',
    Subtype: 'Type0',
    BaseFont: 'GlyphLessFont',
    Encoding: 'Identity-H',
    DescendantFonts: descendants,
    ToUnicode: cmapRef,
  })
  return context.register(type0)
}

function appendInvisibleText(
  pdfPage: PDFPage,
  context: PDFContext,
  fontRef: PDFRef,
  viewport: PdfjsViewport,
  boxes: TextBox[],
  charToCid: Map<string, number>,
): void {
  const start = context.getPushGraphicsStateContentStream()
  const end = context.getPopGraphicsStateContentStream()
  if (pdfPage.node.Contents()) pdfPage.node.wrapContentStreams(start, end)
  const fontKey = pdfPage.node.newFontDictionary('OCR', fontRef)
  const commands = ['q', 'BT', '3 Tr']

  for (const box of boxes) {
    const text = box.str.normalize('NFC').trim()
    if (!text || box.w <= 0 || box.h <= 0) continue
    const withSpace = `${text} `
    const charCount = [...text].length
    const horizontalScale = (box.w / (charCount * box.h)) * 100
    const [x, y] = inverseViewportPoint(viewport, box.x, box.y + box.h)
    const [a, b, c, d] = viewport.transform
    const determinant = a * d - b * c
    const matrix = [d / determinant, -b / determinant, c / determinant, -a / determinant]
    commands.push(
      `${fontKey} ${pdfNumber(box.h)} Tf`,
      `${pdfNumber(horizontalScale)} Tz`,
      `${matrix.map(pdfNumber).join(' ')} ${pdfNumber(x)} ${pdfNumber(y)} Tm`,
      `<${encodeCidText(withSpace, charToCid)}> Tj`,
    )
  }
  commands.push('ET', 'Q')
  const stream = context.stream(commands.join('\n'))
  pdfPage.node.addContentStream(context.register(stream))
}

function createCharMap(pages: PageText[]): Map<string, number> {
  const map = new Map<string, number>()
  for (const page of pages) {
    for (const box of page.boxes) {
      for (const char of `${box.str.normalize('NFC').trim()} `) {
        if (!map.has(char)) map.set(char, map.size + 1)
      }
    }
  }
  if (map.size > 0xffff) throw new Error('Văn bản OCR quá dài để tạo lớp chữ PDF')
  return map
}

export async function makeSearchable(
  file: File,
  opts: SearchablePdfOptions = {},
): Promise<{ bytes: Uint8Array<ArrayBuffer>; pagesAdded: number; pagesSkipped: number; avgConfidence: number }> {
  checkAborted(opts.signal)
  let loadingTask: PdfjsTask | null = null
  let pdfjsDocument: PdfjsDocument | null = null
  let pdfDocument: PDFDocument | null = null

  try {
    const [pdfLib, pdfjs, worker] = await Promise.all([
      import('@cantoo/pdf-lib'),
      import('pdfjs-dist'),
      import('pdfjs-dist/build/pdf.worker.min.mjs?url'),
    ])
    checkAborted(opts.signal)
    ;(pdfjs.GlobalWorkerOptions as { workerSrc: string }).workerSrc = worker.default
    const data = new Uint8Array(await file.arrayBuffer())
    checkAborted(opts.signal)
    loadingTask = (pdfjs as unknown as PdfjsLibrary).getDocument({
      data: new Uint8Array(data),
      verbosity: 0,
      useSystemFonts: true,
    })
    pdfjsDocument = await loadingTask.promise
    pdfDocument = await pdfLib.PDFDocument.load(data)
    if (pdfDocument.isEncrypted) throw new Error(PASSWORD_ERROR)
    const pages = pdfDocument.getPages()
    if (pages.length !== pdfjsDocument.numPages) throw new Error(CORRUPT_ERROR)
    if (!pages.length) throw new Error(CORRUPT_ERROR)

    const resultPages: PageText[] = []
    let pagesSkipped = 0
    let pagesWithText = 0
    let confidenceSum = 0
    let confidenceCount = 0
    const { ocrPdfPage } = await import('../pdf/ocrPdf')

    for (let i = 0; i < pdfjsDocument.numPages; i++) {
      checkAborted(opts.signal)
      opts.onProgress?.(i, pdfjsDocument.numPages)
      const page = await pdfjsDocument.getPage(i + 1)
      try {
        const viewport = page.getViewport({ scale: 1 })
        const content = await page.getTextContent()
        checkAborted(opts.signal)
        const existingText = content.items.map((item) => item.str ?? '').join('')
        if ([...existingText].filter((char) => /[\p{L}\p{N}]/u.test(char)).length >= 10) {
          pagesSkipped++
          pagesWithText++
          opts.onProgress?.(i + 1, pdfjsDocument.numPages)
          continue
        }
        checkAborted(opts.signal)
        const result: OcrPageResult = await ocrPdfPage(page, {
          pageNum: i + 1,
          totalPages: pdfjsDocument.numPages,
          fileName: file.name,
        })
        checkAborted(opts.signal)
        const boxes = orderedBoxes(result.layout.items, result.skew ?? 0, viewport.width, viewport.height)
        if (!boxes.some((box) => box.str.trim())) {
          pagesSkipped++
        } else {
          resultPages.push({ pageIndex: i, viewport, boxes })
        }
        confidenceSum += result.confSum
        confidenceCount += result.confCount
        opts.onProgress?.(i + 1, pdfjsDocument.numPages)
      } finally {
        page.cleanup?.()
      }
    }

    if (!resultPages.length) {
      if (pagesWithText === pdfjsDocument.numPages) throw new Error('PDF đã có chữ, không cần thêm')
      throw new Error(NO_TEXT_ERROR)
    }
    checkAborted(opts.signal)

    const chars = createCharMap(resultPages)
    const fontRef = makeGlyphlessFont(pdfDocument.context, pdfLib, chars)
    for (const pageText of resultPages) {
      checkAborted(opts.signal)
      appendInvisibleText(
        pages[pageText.pageIndex],
        pdfDocument.context,
        fontRef,
        pageText.viewport,
        pageText.boxes,
        chars,
      )
    }
    const saved = await pdfDocument.save()
    checkAborted(opts.signal)
    opts.onProgress?.(pdfjsDocument.numPages, pdfjsDocument.numPages)
    return {
      bytes: new Uint8Array(saved),
      pagesAdded: resultPages.length,
      pagesSkipped,
      avgConfidence: confidenceCount ? confidenceSum / confidenceCount : 0,
    }
  } catch (err) {
    if (isAbortError(err)) throw err
    if (
      err instanceof Error &&
      [PASSWORD_ERROR, 'PDF đã có chữ, không cần thêm', NO_TEXT_ERROR].includes(err.message)
    ) {
      throw err
    }
    if (err instanceof Error && err.message.startsWith('Không thể')) throw err
    const error = err as { name?: string; message?: string } | null
    if (
      pdfDocument?.isEncrypted ||
      error?.name === 'EncryptedPDFError' ||
      error?.name === 'PasswordException' ||
      /encrypt|password/i.test(error?.message ?? '')
    ) {
      throw new Error(`${file.name}: ${PASSWORD_ERROR}`)
    }
    throw new Error(`${file.name}: ${CORRUPT_ERROR}`)
  } finally {
    await pdfjsDocument?.cleanup?.().catch(() => {})
    await (pdfjsDocument?.destroy?.() ?? loadingTask?.destroy?.())?.catch(() => {})
  }
}
