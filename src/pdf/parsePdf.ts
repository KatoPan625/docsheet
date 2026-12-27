import type { ReportInfo, Section } from '../docx/parseDocx'
import type { OcrSummary, ReadOptions, ReadProgress } from '../extract'
import { parsePdfLayout, type HLine, type PageLayout, type TextBox, type VLine } from './layout'
import { areaCodes, normalizeOcrCellText } from './ocrImage'
import { headLength, restoreHeadings } from './ocrHeadings'
import type { OcrPageContext, OcrPageResult, OcrRenderablePage } from './ocrPdf'

type Matrix = [number, number, number, number, number, number]

const DRAW_MOVE_TO = 0
const DRAW_LINE_TO = 1
const DRAW_CURVE_TO = 2
const DRAW_QUAD_TO = 3
const DRAW_CLOSE_PATH = 4

const MAX_LINE_THICKNESS = 2.5
const MIN_LINE_LENGTH = 4

interface PdfjsFontLike {
  bold?: boolean
  name?: string
}

interface PdfjsObjsLike {
  has: (name: string) => boolean
  get: (name: string) => unknown
}

interface PdfjsStructNodeLike {
  role?: string
  type?: string
  id?: string
  children?: PdfjsStructNodeLike[]
}

interface PdfjsTextItemLike {
  type?: string
  id?: string
  str?: string
  transform?: number[]
  width?: number
  height?: number
  fontName?: string
}

interface PdfjsPageLike extends OcrRenderablePage {
  getViewport: (opts: { scale: number }) => { width: number; height: number; transform: number[] }
  getOperatorList: () => Promise<{ fnArray: number[]; argsArray: unknown[] }>
  getStructTree?: () => Promise<PdfjsStructNodeLike | null>
  getTextContent: (opts?: { includeMarkedContent?: boolean }) => Promise<{
    items: PdfjsTextItemLike[]
    styles: Record<string, { fontFamily?: string }>
  }>
  commonObjs: PdfjsObjsLike
  objs: PdfjsObjsLike
  cleanup?: () => void
}

interface PdfjsDocumentLike {
  numPages: number
  getPage: (n: number) => Promise<PdfjsPageLike>
  cleanup?: () => Promise<void>
  destroy?: () => Promise<void>
}

interface PdfjsLoadingTaskLike {
  promise: Promise<PdfjsDocumentLike>
  destroy?: () => Promise<void>
}

export interface PdfjsLibLike {
  OPS: Record<string, number>
  getDocument: (src: {
    data: Uint8Array
    useSystemFonts?: boolean
    disableFontFace?: boolean
    fontExtraProperties?: boolean
    verbosity?: number
  }) => PdfjsLoadingTaskLike
}

function mulMatrix(m1: Matrix, m2: Matrix): Matrix {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ]
}

function applyPoint(m: Matrix, x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]
}

function isWhiteOrTransparent(color: unknown): boolean {
  if (color === 'transparent') return true
  if (typeof color === 'string') {
    const c = color.toLowerCase()
    return c === '#ffffff' || c === '#fff' || c === 'rgb(255, 255, 255)'
  }
  if (Array.isArray(color) || ArrayBuffer.isView(color)) {
    const arr = Array.from(color as ArrayLike<number>)
    if (arr.length === 1) return arr[0] >= 0.99
    if (arr.length >= 3) return arr[0] >= 254 && arr[1] >= 254 && arr[2] >= 254
  }
  return false
}

interface OpLineEnd {
  y: number
  xStart: number
  xEnd: number
  trailingSpace: boolean
  pageEndBreakAfter: boolean
}

function buildMcidToParaMap(structTree: PdfjsStructNodeLike | null): Map<string, number> {
  const map = new Map<string, number>()
  if (!structTree) return map
  let nextId = 0
  const walk = (node: PdfjsStructNodeLike, curPara: number | undefined) => {
    if (node.type === 'content' && typeof node.id === 'string') {
      if (curPara !== undefined) map.set(node.id, curPara)
      return
    }
    let para = curPara
    if (typeof node.role === 'string' && /^(P|H[1-6]?|LI|LBody|Caption|Title)$/i.test(node.role)) {
      para = ++nextId
    }
    if (Array.isArray(node.children)) {
      for (const ch of node.children) walk(ch, para)
    }
  }
  walk(structTree, undefined)
  return map
}

function readMatrix(args: unknown[]): Matrix | null {
  const src =
    args.length >= 6
      ? (args as ArrayLike<number>)
      : args.length === 1 && args[0] && typeof args[0] === 'object'
        ? (args[0] as ArrayLike<number>)
        : null
  if (!src || src.length < 6) return null
  return [Number(src[0]), Number(src[1]), Number(src[2]), Number(src[3]), Number(src[4]), Number(src[5])]
}

function extractOpLineEnds(
  fnArray: number[],
  argsArray: unknown[],
  OPS: Record<string, number>,
  baseTransform: Matrix,
): OpLineEnd[] {
  const events: Array<{ str: string; x: number; y: number; mcid: string | number | null }> = []
  const stack: Matrix[] = []
  let ctm: Matrix = [...baseTransform]
  let tm: Matrix = [1, 0, 0, 1, 0, 0]
  let tlm: Matrix = [1, 0, 0, 1, 0, 0]
  let leading = 0
  const mcStack: Array<string | number | null> = []

  for (let i = 0; i < fnArray.length; i++) {
    const fn = fnArray[i]
    const args = argsArray[i] as unknown[] | null
    if (fn === OPS.save) {
      stack.push([...ctm])
    } else if (fn === OPS.restore) {
      const prev = stack.pop()
      if (prev) ctm = prev
    } else if (fn === OPS.transform && args) {
      const mat = readMatrix(args)
      if (mat) ctm = mulMatrix(ctm, mat)
    } else if (fn === OPS.beginMarkedContent || fn === OPS.beginMarkedContentProps) {
      const rawId = args && args.length >= 2 ? args[1] : null
      const id = typeof rawId === 'string' || typeof rawId === 'number' ? rawId : null
      mcStack.push(id)
    } else if (fn === OPS.endMarkedContent) {
      mcStack.pop()
    } else if (fn === OPS.beginText) {
      tm = [1, 0, 0, 1, 0, 0]
      tlm = [1, 0, 0, 1, 0, 0]
    } else if (fn === OPS.setLeading && args) {
      leading = Number(args[0])
    } else if (fn === OPS.setTextMatrix && args) {
      const mat = readMatrix(args)
      if (mat) {
        tm = mat
        tlm = [...mat]
      }
    } else if ((fn === OPS.moveText || fn === OPS.setLeadingMoveText) && args && args.length >= 2) {
      const tx = Number(args[0])
      const ty = Number(args[1])
      if (fn === OPS.setLeadingMoveText) leading = -ty
      tlm = mulMatrix(tlm, [1, 0, 0, 1, tx, ty])
      tm = [...tlm]
    } else if (fn === OPS.nextLine) {
      tlm = mulMatrix(tlm, [1, 0, 0, 1, 0, -leading])
      tm = [...tlm]
    } else if (fn === OPS.showText && args && Array.isArray(args[0])) {
      const glyphs = args[0] as Array<{ unicode?: string } | number>
      let str = ''
      for (const g of glyphs) {
        if (g && typeof g === 'object' && typeof g.unicode === 'string') str += g.unicode
      }
      if (!str) continue
      const m = mulMatrix(ctm, tm)
      let mcid: string | number | null = null
      for (let k = mcStack.length - 1; k >= 0; k--) {
        if (mcStack[k] !== null && mcStack[k] !== undefined) {
          mcid = mcStack[k]
          break
        }
      }
      events.push({ str, x: m[4], y: m[5], mcid })
    }
  }

  const out: OpLineEnd[] = []
  let i = 0
  while (i < events.length) {
    let j = i + 1
    while (j < events.length && Math.abs(events[j].y - events[i].y) <= 1.5 && events[j].x >= events[j - 1].x - 2) {
      j++
    }
    let lastNonWs = -1
    for (let k = j - 1; k >= i; k--) {
      if (events[k].str.trim()) {
        lastNonWs = k
        break
      }
    }
    if (lastNonWs >= 0) {
      const ev = events[lastNonWs]
      const hasEmbeddedTrailSpace = /\s$/.test(ev.str)
      let sameMcidTrailSpace = false
      let diffMcidTrailSpace = false
      let xEnd = ev.x
      for (let k = lastNonWs + 1; k < j; k++) {
        xEnd = Math.max(xEnd, events[k].x)
        if (events[k].mcid !== null && events[k].mcid === ev.mcid) sameMcidTrailSpace = true
        else diffMcidTrailSpace = true
      }
      const trailingSpace = hasEmbeddedTrailSpace || diffMcidTrailSpace
      const pageEndBreakAfter = !hasEmbeddedTrailSpace && sameMcidTrailSpace
      out.push({ y: ev.y, xStart: events[i].x, xEnd, trailingSpace, pageEndBreakAfter })
    }
    i = j
  }
  return out
}

interface Subpath {
  segments: Array<[number, number, number, number]>
  points: Array<[number, number]>
  hasCurve: boolean
}

function extractLinesFromOpList(
  fnArray: number[],
  argsArray: unknown[],
  OPS: Record<string, number>,
  baseTransform: Matrix,
  pageWidth: number,
  pageHeight: number,
): { hLines: HLine[]; vLines: VLine[] } {
  const hLines: HLine[] = []
  const vLines: VLine[] = []
  const clipH: HLine[] = []
  const clipV: VLine[] = []

  const stack: Array<{ ctm: Matrix; fillWhite: boolean; strokeWhite: boolean }> = []
  let ctm: Matrix = [...baseTransform]
  let fillWhite = false
  let strokeWhite = false

  const emitThinRect = (sub: Subpath) => {
    if (sub.hasCurve || sub.points.length < 3) return
    let minX = Infinity
    let maxX = -Infinity
    let minY = Infinity
    let maxY = -Infinity
    for (const [x, y] of sub.points) {
      if (x < minX) minX = x
      if (x > maxX) maxX = x
      if (y < minY) minY = y
      if (y > maxY) maxY = y
    }
    const w = maxX - minX
    const h = maxY - minY
    if (h <= MAX_LINE_THICKNESS && w >= MIN_LINE_LENGTH) {
      hLines.push({ y: (minY + maxY) / 2, x1: minX, x2: maxX })
    } else if (w <= MAX_LINE_THICKNESS && h >= MIN_LINE_LENGTH) {
      vLines.push({ x: (minX + maxX) / 2, y1: minY, y2: maxY })
    }
  }

  const emitStrokedSegments = (sub: Subpath) => {
    for (const [x1, y1, x2, y2] of sub.segments) {
      const dx = Math.abs(x2 - x1)
      const dy = Math.abs(y2 - y1)
      if (dy <= 1.5 && dx >= MIN_LINE_LENGTH) {
        hLines.push({ y: (y1 + y2) / 2, x1: Math.min(x1, x2), x2: Math.max(x1, x2) })
      } else if (dx <= 1.5 && dy >= MIN_LINE_LENGTH) {
        vLines.push({ x: (x1 + x2) / 2, y1: Math.min(y1, y2), y2: Math.max(y1, y2) })
      }
    }
  }

  const decodeDrawOps = (data: ArrayLike<number>): Subpath[] => {
    const subs: Subpath[] = []
    let cur: Subpath | null = null
    let cx = 0
    let cy = 0
    let sx = 0
    let sy = 0

    const ensureSub = () => {
      if (!cur) {
        cur = { segments: [], points: [], hasCurve: false }
        subs.push(cur)
      }
      return cur
    }

    for (let i = 0; i < data.length; ) {
      const cmd = data[i++]
      if (cmd === DRAW_MOVE_TO) {
        const [x, y] = applyPoint(ctm, data[i++], data[i++])
        cur = { segments: [], points: [[x, y]], hasCurve: false }
        subs.push(cur)
        cx = sx = x
        cy = sy = y
      } else if (cmd === DRAW_LINE_TO) {
        const [x, y] = applyPoint(ctm, data[i++], data[i++])
        const s = ensureSub()
        s.segments.push([cx, cy, x, y])
        s.points.push([x, y])
        cx = x
        cy = y
      } else if (cmd === DRAW_CURVE_TO) {
        i += 4
        const [x, y] = applyPoint(ctm, data[i++], data[i++])
        const s = ensureSub()
        s.hasCurve = true
        s.points.push([x, y])
        cx = x
        cy = y
      } else if (cmd === DRAW_QUAD_TO) {
        i += 2
        const [x, y] = applyPoint(ctm, data[i++], data[i++])
        const s = ensureSub()
        s.hasCurve = true
        s.points.push([x, y])
        cx = x
        cy = y
      } else if (cmd === DRAW_CLOSE_PATH) {
        const s = ensureSub()
        if (Math.hypot(cx - sx, cy - sy) > 0.01) {
          s.segments.push([cx, cy, sx, sy])
        }
        cx = sx
        cy = sy
      } else {
        break
      }
    }
    return subs
  }

  const paintSubpaths = (paintOp: number, subs: Subpath[]) => {
    const isStroke =
      paintOp === OPS.stroke ||
      paintOp === OPS.closeStroke ||
      paintOp === OPS.fillStroke ||
      paintOp === OPS.eoFillStroke ||
      paintOp === OPS.closeFillStroke ||
      paintOp === OPS.closeEOFillStroke
    const isFill =
      paintOp === OPS.fill ||
      paintOp === OPS.eoFill ||
      paintOp === OPS.fillStroke ||
      paintOp === OPS.eoFillStroke ||
      paintOp === OPS.closeFillStroke ||
      paintOp === OPS.closeEOFillStroke

    if (!isStroke && !isFill) return
    for (const sub of subs) {
      if (isFill && !fillWhite) emitThinRect(sub)
      if (isStroke && !strokeWhite) emitStrokedSegments(sub)
    }
  }

  for (let i = 0; i < fnArray.length; i++) {
    const fn = fnArray[i]
    const args = argsArray[i] as unknown[] | null

    if (fn === OPS.save) {
      stack.push({ ctm: [...ctm], fillWhite, strokeWhite })
    } else if (fn === OPS.restore) {
      const prev = stack.pop()
      if (prev) {
        ctm = prev.ctm
        fillWhite = prev.fillWhite
        strokeWhite = prev.strokeWhite
      }
    } else if (fn === OPS.transform && args && args.length >= 6) {
      ctm = mulMatrix(ctm, [
        Number(args[0]),
        Number(args[1]),
        Number(args[2]),
        Number(args[3]),
        Number(args[4]),
        Number(args[5]),
      ])
    } else if (fn === OPS.setFillRGBColor && args) {
      fillWhite = isWhiteOrTransparent(args[0])
    } else if (fn === OPS.setStrokeRGBColor && args) {
      strokeWhite = isWhiteOrTransparent(args[0])
    } else if (fn === OPS.setFillGray && args) {
      fillWhite = Number(args[0]) >= 0.99
    } else if (fn === OPS.setStrokeGray && args) {
      strokeWhite = Number(args[0]) >= 0.99
    } else if (fn === OPS.setFillTransparent) {
      fillWhite = true
    } else if (fn === OPS.setStrokeTransparent) {
      strokeWhite = true
    } else if (fn === OPS.constructPath && args && args.length >= 2) {
      const opOrOps = args[0]
      if (typeof opOrOps === 'number') {
        const dataArr = (args[1] as Array<ArrayLike<number> | null> | null)?.[0]
        if (dataArr && dataArr.length) {
          const subs = decodeDrawOps(dataArr)
          paintSubpaths(opOrOps, subs)
          const prevFn = i > 0 ? fnArray[i - 1] : -1
          if (opOrOps === OPS.endPath && (prevFn === OPS.eoClip || prevFn === OPS.clip)) {
            for (const sub of subs) {
              if (sub.hasCurve || sub.points.length < 4) continue
              let minX = Infinity
              let maxX = -Infinity
              let minY = Infinity
              let maxY = -Infinity
              for (const [x, y] of sub.points) {
                if (x < minX) minX = x
                if (x > maxX) maxX = x
                if (y < minY) minY = y
                if (y > maxY) maxY = y
              }
              const w = maxX - minX
              const h = maxY - minY
              if (w >= MIN_LINE_LENGTH && h >= MIN_LINE_LENGTH && (w < pageWidth * 0.85 || h < pageHeight * 0.85)) {
                clipH.push({ y: minY, x1: minX, x2: maxX }, { y: maxY, x1: minX, x2: maxX })
                clipV.push({ x: minX, y1: minY, y2: maxY }, { x: maxX, y1: minY, y2: maxY })
              }
            }
          }
        }
      }
    }
  }

  if (hLines.length === 0 || vLines.length === 0) {
    return { hLines: clipH, vLines: clipV }
  }
  return { hLines, vLines }
}

export type OcrPageFn = (page: OcrRenderablePage, ctx: OcrPageContext) => Promise<OcrPageResult>

export interface ParsePdfOptions extends ReadOptions {
  ocrPage?: OcrPageFn
}

export interface ReadPagesResult {
  pages: PageLayout[]
  ocr?: OcrSummary
  pagesUnread?: number
}

function hasImageOps(fnArray: number[], OPS: Record<string, number>): boolean {
  const imageOps = [
    OPS.paintImageXObject,
    OPS.paintInlineImageXObject,
    OPS.paintImageMaskXObject,
    OPS.paintImageXObjectRepeat,
  ].filter((v): v is number => typeof v === 'number')
  if (!imageOps.length) return false
  for (let i = 0; i < fnArray.length; i++) {
    if (imageOps.includes(fnArray[i])) return true
  }
  return false
}

async function readPages(
  data: ArrayBuffer | Uint8Array,
  pdfjs: PdfjsLibLike,
  fileName?: string,
  opts?: ParsePdfOptions,
): Promise<ReadPagesResult> {
  const bytes = data instanceof Uint8Array ? new Uint8Array(data) : new Uint8Array(data)
  let task: PdfjsLoadingTaskLike | null = null
  let pdf: PdfjsDocumentLike | null = null

  try {
    try {
      task = pdfjs.getDocument({
        data: bytes,
        useSystemFonts: false,
        disableFontFace: true,
        fontExtraProperties: true,
        verbosity: 0,
      })
      pdf = await task.promise
    } catch (err) {
      const e = err as { name?: string; message?: string }
      if (e?.name === 'PasswordException' || /password/i.test(e?.message ?? '')) {
        throw new Error('PDF có mật khẩu, hãy bỏ mật khẩu rồi thử lại')
      }
      if (e?.name === 'InvalidPDFException') throw new Error('Không đọc được file PDF. File có thể bị hỏng.', { cause: err })
      throw err
    }

    const doc = pdf
    type PageRead = { layout: PageLayout; ocr?: { confSum: number; confCount: number }; unread?: boolean }
    const readPage = async (pageNum: number): Promise<PageRead> => {
      const page = await doc.getPage(pageNum)
      try {
        const viewport = page.getViewport({ scale: 1 })
        const baseTransform = viewport.transform as Matrix
        const opList = await page.getOperatorList()
        const opLineEnds = extractOpLineEnds(opList.fnArray, opList.argsArray, pdfjs.OPS, baseTransform)
        const structTree = page.getStructTree ? await page.getStructTree().catch(() => null) : null
        const mcidToPara = buildMcidToParaMap(structTree)
        const textContent = await page.getTextContent(mcidToPara.size > 0 ? { includeMarkedContent: true } : undefined)

        const { hLines, vLines } = extractLinesFromOpList(
          opList.fnArray,
          opList.argsArray,
          pdfjs.OPS,
          baseTransform,
          viewport.width,
          viewport.height,
        )

        const items: TextBox[] = []
        const mcStack: Array<string | undefined> = []
        let nonWsChars = 0
        for (const raw of textContent.items) {
          if (raw.type === 'beginMarkedContentProps' || raw.type === 'beginMarkedContent') {
            mcStack.push(typeof raw.id === 'string' ? raw.id : undefined)
            continue
          }
          if (raw.type === 'endMarkedContent') {
            mcStack.pop()
            continue
          }
          if (typeof raw.str !== 'string' || !raw.transform) continue
          nonWsChars += raw.str.replace(/\s+/g, '').length
          const m = mulMatrix(baseTransform, raw.transform as Matrix)
          const h = Math.hypot(m[2], m[3]) || raw.height || 10
          const w = Math.abs(raw.width ?? 0)
          const x = m[4]
          const y = m[5] - 0.8 * h
          const fontName = raw.fontName ?? ''
          let fontObj: PdfjsFontLike | null = null
          if (fontName) {
            if (page.commonObjs.has(fontName)) fontObj = page.commonObjs.get(fontName) as PdfjsFontLike
            else if (page.objs.has(fontName)) fontObj = page.objs.get(fontName) as PdfjsFontLike
          }
          const styleFamily = fontName ? textContent.styles[fontName]?.fontFamily ?? '' : ''
          const bold = Boolean(
            fontObj?.bold ||
              /bold|black|heavy|demi/i.test(fontObj?.name ?? '') ||
              /bold/i.test(fontName) ||
              /bold/i.test(styleFamily),
          )
          let para: number | undefined
          for (let k = mcStack.length - 1; k >= 0; k--) {
            const id = mcStack[k]
            if (id && mcidToPara.has(id)) {
              para = mcidToPara.get(id)
              break
            }
          }
          const baseY = m[5]
          let trailingSpace = false
          let pageEndBreakAfter = false
          if (raw.str.trim()) {
            for (const le of opLineEnds) {
              if (Math.abs(le.y - baseY) <= 1.5 && x >= le.xStart - 2 && x <= le.xEnd + 2) {
                trailingSpace = le.trailingSpace
                pageEndBreakAfter = le.pageEndBreakAfter
                break
              }
            }
          }
          items.push({ str: raw.str, x, y, w, h, bold, para, trailingSpace, pageEndBreakAfter })
        }

        const isScanPage = nonWsChars < 10 && hasImageOps(opList.fnArray, pdfjs.OPS)
        if (isScanPage) {
          if (opts?.ocr !== false && opts?.ocrPage) {
            const ocrRes = await opts.ocrPage(page, {
              pageNum,
              totalPages: doc.numPages,
              fileName: fileName ?? 'PDF',
              onProgress: opts.onProgress,
            })
            return { layout: { ...ocrRes.layout, fromOcr: true }, ocr: { confSum: ocrRes.confSum, confCount: ocrRes.confCount } }
          }
          if (opts?.ocr === false) {
            return { layout: { width: viewport.width, height: viewport.height, items, hLines, vLines }, unread: true }
          }
        }
        return { layout: { width: viewport.width, height: viewport.height, items, hLines, vLines } }
      } finally {
        page.cleanup?.()
      }
    }

    // Two pages in flight: while the OCR workers read one scanned page, the main thread renders and
    // prepares the next one. Pages keep their order.
    const PAGES_IN_FLIGHT = 2
    const reads: Promise<PageRead>[] = []
    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      if (reads.length >= PAGES_IN_FLIGHT) await reads[reads.length - PAGES_IN_FLIGHT]
      const read = readPage(pageNum)
      read.catch(() => {}) // a failure is reported by the awaits; avoid an unhandled rejection meanwhile
      reads.push(read)
    }
    const done = await Promise.all(reads)
    const pages: PageLayout[] = done.map((d) => d.layout)
    const ocrDone = done.filter((d) => d.ocr)
    const pagesOcred = ocrDone.length
    const pagesUnread = done.filter((d) => d.unread).length
    const confSum = ocrDone.reduce((a, d) => a + d.ocr!.confSum, 0)
    const confCount = ocrDone.reduce((a, d) => a + d.ocr!.confCount, 0)

    if (pagesOcred > 0 && !pages.some((p) => p.items.some((i) => i.str.trim().length > 0))) {
      throw new Error(
        `${fileName ? `${fileName}: ` : ''}Không nhận dạng được chữ nào từ PDF ảnh scan (ảnh quá mờ hoặc trang trắng)`,
      )
    }

    if (opts?.ocr === false) return { pages, pagesUnread }
    if (!pagesOcred) return { pages }
    return { pages, ocr: { pagesOcred, avgConfidence: confCount ? Math.round(confSum / confCount) : 0 } }
  } finally {
    await pdf?.cleanup?.()
    await (pdf?.destroy?.() ?? task?.destroy?.())
  }
}

export function normalizeOcrSections(sections: Section[]): void {
  for (const section of sections) {
    section.title = normalizeOcrCellText(section.title)
    for (const table of section.tables) {
      for (const row of table) {
        for (let i = 0; i < row.length; i++) row[i] = normalizeOcrCellText(row[i])
      }
    }
  }
  restoreHeadings(sections)
  // "KVII" is area 11 only in a column that writes its areas with digits
  const tables = sections.flatMap((s) => s.tables)
  const lists = tables.map((t) => {
    const head = headLength(t)
    return { rows: t.slice(head), keys: (t[0] ?? []).map((_, i) => `${i}|${t.slice(0, head).map((r) => r[i]).join('|')}`) }
  })
  const columns = new Set(lists.flatMap(({ rows, keys }) => rows.flatMap((row) => row.flatMap((c, i) => (/^KV\d\d$/.test(c.trim()) ? [keys[i]] : [])))))
  if (columns.size) for (const { rows, keys } of lists) for (const row of rows) row.forEach((c, i) => { if (columns.has(keys[i])) row[i] = areaCodes(c, true) })
}

async function parsePages(
  result: ReturnType<typeof readPages>,
  fileName?: string,
  opts?: ReadOptions,
): Promise<{ sections: Section[]; info: ReportInfo; ocr?: OcrSummary }> {
  const { pages, ocr } = await result
  opts?.onProgress?.({
    fileName: fileName ?? 'PDF',
    stage: 'parsing',
    detail: 'Đang dựng bảng…',
  } satisfies ReadProgress)
  const mixed = !!ocr && ocr.pagesOcred < pages.length
  const parsed = parsePdfLayout(pages, fileName, mixed)
  if (!ocr) return parsed
  if (!mixed) normalizeOcrSections(parsed.sections)
  return { ...parsed, ocr }
}

export function parsePdfWithLib(
  data: ArrayBuffer | Uint8Array,
  pdfjs: PdfjsLibLike,
  fileName?: string,
  opts?: ParsePdfOptions,
) {
  return parsePages(readPages(data, pdfjs, fileName, opts), fileName, opts)
}

export function parsePdfFile(
  data: ArrayBuffer | Uint8Array,
  fileName?: string,
  opts?: ReadOptions,
) {
  return parsePages(readPdfPages(data, fileName, opts), fileName, opts)
}

export function readPdfPagesWithLib(
  data: ArrayBuffer | Uint8Array,
  pdfjs: PdfjsLibLike,
  fileName?: string,
  opts?: ParsePdfOptions,
): Promise<ReadPagesResult> {
  return readPages(data, pdfjs, fileName, opts)
}

export async function readPdfPages(
  data: ArrayBuffer | Uint8Array,
  fileName?: string,
  opts?: ReadOptions,
): Promise<ReadPagesResult> {
  const [pdfjs, workerMod] = await Promise.all([
    import('pdfjs-dist'),
    import('pdfjs-dist/build/pdf.worker.min.mjs?url'),
  ])
  pdfjs.GlobalWorkerOptions.workerSrc = workerMod.default
  const ocrPage: OcrPageFn | undefined =
    opts?.ocr === false
      ? undefined
      : async (page, ctx) => {
          const mod = await import('./ocrPdf')
          return mod.ocrPdfPage(page, ctx)
        }
  return readPages(data, pdfjs as unknown as PdfjsLibLike, fileName, { ...opts, ocrPage })
}
