import { createWorker, OEM, PSM, type Worker } from 'tesseract.js'
import type { ReadProgress } from '../extract'
import { findTableGrids, type HLine, type PageLayout, type TextBox, type VLine } from './layout'
import {
  adaptiveBinarize,
  clearBorderResidue,
  computeLineInkDensity,
  countInkPixels,
  detectGridLines,
  downsampleGray2x,
  dropMarginNoise,
  enhanceGrayForOcr,
  estimateSkewAngle,
  findInkBounds,
  isSingleTextLine,
  ocrBlocksToTextBoxes,
  invertDarkAreas,
  rgbaToGray,
  rotateGray,
  type OcrBlockLike,
} from './ocrImage'

export interface OcrPageContext {
  pageNum: number
  totalPages: number
  fileName: string
  onProgress?: (p: ReadProgress) => void
}

export interface OcrPageResult {
  layout: PageLayout
  confSum: number
  confCount: number
  skew?: number
}

export interface OcrRenderablePage {
  getViewport: (opts: { scale: number }) => { width: number; height: number; transform: number[] }
  render?: (params: {
    canvasContext: CanvasRenderingContext2D
    viewport: unknown
    canvas?: HTMLCanvasElement
    intent?: string
  }) => { promise: Promise<void> }
}

/** A row number read as letters ("l", "I2", "1O"): the row would pass for a header line and its case would be lost. "I", "II" are Roman section numbers. */
export const isMisreadNumber = (text: string) => /^[\dlI|iOo]{1,4}\.?$/.test(text) && !/^(?:\d+|I+)\.?$/.test(text)

const IDLE_MS = 60_000
const MAX_WORKERS = 6

interface PooledWorker {
  worker: Worker
  psm: PSM
  dpi: string
  whitelist: string
}

let poolInit: Promise<PooledWorker[]> | null = null
const idleWorkers: PooledWorker[] = []
const waiters: Array<(w: PooledWorker) => void> = []
let idleTimer: ReturnType<typeof setTimeout> | null = null
let activeJobs = 0

function resetIdleTimer() {
  if (idleTimer) {
    clearTimeout(idleTimer)
    idleTimer = null
  }
  if (activeJobs === 0 && poolInit) {
    idleTimer = setTimeout(() => {
      void terminateOcr()
    }, IDLE_MS)
  }
}

async function initWorkerPool(onStatus?: (msg: string) => void): Promise<PooledWorker[]> {
  if (!poolInit) {
    poolInit = (async () => {
      const origin = window.location.origin
      onStatus?.('Đang tải bộ nhận dạng tiếng Việt…')
      const hw = typeof navigator !== 'undefined' ? (navigator.hardwareConcurrency ?? 2) : 2
      const count = Math.min(MAX_WORKERS, Math.max(1, Math.floor(hw / 2)))
      const created: PooledWorker[] = []
      try {
        for (let i = 0; i < count; i++) {
          const w = await createWorker('vie', OEM.LSTM_ONLY, {
            workerPath: `${origin}/ocr/worker.min.js`,
            corePath: `${origin}/ocr`,
            langPath: `${origin}/ocr`,
            workerBlobURL: false,
            gzip: true,
            errorHandler: () => {}, // the promise is rejected too; without this the library also throws outside it
          })
          await w.setParameters({
            tessedit_pageseg_mode: PSM.SINGLE_BLOCK,
            preserve_interword_spaces: '1',
            user_defined_dpi: '240',
            tessedit_char_whitelist: '',
          })
          const entry: PooledWorker = { worker: w, psm: PSM.SINGLE_BLOCK, dpi: '240', whitelist: '' }
          created.push(entry)
          idleWorkers.push(entry)
        }
        return created
      } catch (err) {
        await Promise.allSettled(created.map((c) => c.worker.terminate()))
        idleWorkers.length = 0
        poolInit = null
        // the library rejects with a plain string
        throw new Error('Không tải được bộ nhận dạng chữ. Hãy kiểm tra mạng rồi thử lại.', { cause: err })
      }
    })()
  }
  return poolInit
}

async function runRecognize(
  canvas: HTMLCanvasElement,
  psm: PSM,
  dpi: string,
  onStatus?: (msg: string) => void,
  whitelist = '',
): Promise<OcrBlockLike[] | null> {
  if (idleTimer) {
    clearTimeout(idleTimer)
    idleTimer = null
  }
  await initWorkerPool(onStatus)

  const entry = await new Promise<PooledWorker>((resolve) => {
    const avail = idleWorkers.pop()
    if (avail) resolve(avail)
    else waiters.push(resolve)
  })

  activeJobs++
  try {
    const updates: Record<string, string | PSM> = {}
    if (entry.psm !== psm) {
      updates.tessedit_pageseg_mode = psm
      entry.psm = psm
    }
    if (entry.dpi !== dpi) {
      updates.user_defined_dpi = dpi
      entry.dpi = dpi
    }
    if (entry.whitelist !== whitelist) {
      updates.tessedit_char_whitelist = whitelist
      entry.whitelist = whitelist
    }
    if (Object.keys(updates).length) {
      await entry.worker.setParameters(updates)
    }
    // canvas.toBlob inside tesseract.js waits for browser idle time, so every table cell stalls when the window is covered or busy
    const res = await entry.worker.recognize(canvas.toDataURL('image/png'), {}, { blocks: true }).catch((err) => {
      throw err instanceof Error ? err : new Error('Không nhận dạng được chữ. Hãy thử lại.', { cause: err })
    })
    return res.data.blocks as unknown as OcrBlockLike[] | null
  } finally {
    activeJobs--
    const next = waiters.shift()
    if (next) next(entry)
    else idleWorkers.push(entry)
    resetIdleTimer()
  }
}

/** Terminate cached Tesseract OCR workers immediately. */
export async function terminateOcr(): Promise<void> {
  if (idleTimer) {
    clearTimeout(idleTimer)
    idleTimer = null
  }
  const pending = poolInit
  poolInit = null
  if (!pending) return
  try {
    const list = await pending
    idleWorkers.length = 0
    await Promise.allSettled(list.map((e) => e.worker.terminate()))
  } catch {
    idleWorkers.length = 0
  }
}

function grayBufferToCanvas(gray: Uint8Array, bufW: number, bufH: number, padPx: number, zoom = 1): HTMLCanvasElement {
  const outW = Math.max(1, Math.round(bufW * zoom))
  const outH = Math.max(1, Math.round(bufH * zoom))
  const srcCanvas = document.createElement('canvas')
  srcCanvas.width = bufW
  srcCanvas.height = bufH
  const sCtx = srcCanvas.getContext('2d')!
  const imgData = sCtx.createImageData(bufW, bufH)
  const dst = imgData.data
  for (let i = 0; i < bufW * bufH; i++) {
    const v = gray[i]
    const p = i * 4
    dst[p] = v
    dst[p + 1] = v
    dst[p + 2] = v
    dst[p + 3] = 255
  }
  sCtx.putImageData(imgData, 0, 0)

  const canvas = document.createElement('canvas')
  canvas.width = outW + padPx * 2
  canvas.height = outH + padPx * 2
  const ctx = canvas.getContext('2d')!
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, canvas.width, canvas.height)
  ctx.imageSmoothingEnabled = zoom !== 1
  ctx.drawImage(srcCanvas, padPx, padPx, outW, outH)
  srcCanvas.width = 0
  srcCanvas.height = 0
  return canvas
}

function extractSubGray(
  src: Uint8Array,
  srcW: number,
  srcH: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
): { buf: Uint8Array; w: number; h: number; x0: number; y0: number } {
  const rx0 = Math.max(0, Math.floor(x0))
  const ry0 = Math.max(0, Math.floor(y0))
  const rx1 = Math.min(srcW, Math.ceil(x1))
  const ry1 = Math.min(srcH, Math.ceil(y1))
  const w = Math.max(1, rx1 - rx0)
  const h = Math.max(1, ry1 - ry0)
  const buf = new Uint8Array(w * h)
  for (let y = 0; y < h; y++) {
    const sOff = (ry0 + y) * srcW + rx0
    buf.set(src.subarray(sOff, sOff + w), y * w)
  }
  return { buf, w, h, x0: rx0, y0: ry0 }
}

/** How long and unbroken the detected borders are. Squared, because a tilted border is found as several
 * overlapping pieces whose plain total beats the single straight line they come from. */
export const gridLength = (g: { hLines: HLine[]; vLines: VLine[] }) =>
  g.hLines.reduce((s, h) => s + (h.x2 - h.x1) ** 2, 0) + g.vLines.reduce((s, v) => s + (v.y2 - v.y1) ** 2, 0)

/** Render a scanned PDF page to canvas, detect table grids, and run local Vietnamese OCR. */
export async function ocrPdfPage(page: OcrRenderablePage, ctxInfo: OcrPageContext): Promise<OcrPageResult> {
  if (!page.render) {
    throw new Error(`${ctxInfo.fileName}: không thể kết xuất trang PDF để OCR`)
  }

  const baseVp = page.getViewport({ scale: 1 })
  const maxDim = Math.max(baseVp.width, baseVp.height, 1)
  const scale = Math.max(3.0, Math.min(4.2, 3300 / maxDim))
  const dpi = String(Math.round(72 * scale))
  const vp = page.getViewport({ scale })
  const width = Math.max(1, Math.round(vp.width))
  const height = Math.max(1, Math.round(vp.height))

  const pageCanvas = document.createElement('canvas')
  pageCanvas.width = width
  pageCanvas.height = height

  let gray: Uint8Array
  try {
    const canvasCtx = pageCanvas.getContext('2d', { willReadFrequently: true })
    if (!canvasCtx) throw new Error('Trình duyệt không hỗ trợ Canvas 2D cho OCR')
    canvasCtx.fillStyle = '#ffffff'
    canvasCtx.fillRect(0, 0, width, height)
    // intent: 'print' avoids pdfjs's requestAnimationFrame wait so OCR keeps running in background tabs
    await page.render({ canvasContext: canvasCtx, viewport: vp, canvas: pageCanvas, intent: 'print' }).promise
    const rawRgba = canvasCtx.getImageData(0, 0, width, height).data
    gray = rgbaToGray(rawRgba, width, height)
    invertDarkAreas(gray, width, height, scale)
  } finally {
    pageCanvas.width = 0
    pageCanvas.height = 0
  }

  let ds = downsampleGray2x(gray, width, height)
  let dsBin = adaptiveBinarize(ds.gray, ds.width, ds.height)
  const dsScale = ds.width / Math.max(1, baseVp.width)
  let { hLines, vLines } = detectGridLines(dsBin, ds.width, ds.height, dsScale)
  const skew = estimateSkewAngle(dsBin, ds.width, ds.height)
  let appliedSkew = 0
  if (Math.abs(skew) >= 0.25) {
    // the skew estimate can be wrong on dense pages: keep the rotation only if it yields longer table borders
    const rGray = rotateGray(gray, width, height, skew)
    const rDs = downsampleGray2x(rGray, width, height)
    const rBin = adaptiveBinarize(rDs.gray, rDs.width, rDs.height)
    const rLines = detectGridLines(rBin, rDs.width, rDs.height, dsScale)
    if (gridLength(rLines) > gridLength({ hLines, vLines }) * 1.05) {
      gray = rGray
      ds = rDs
      dsBin = rBin
      ;({ hLines, vLines } = rLines)
      appliedSkew = skew
    }
  }
  // Ignore isolated 1x1 boxes (e.g. cover-letter barcodes/stamps) that are not multi-row/multi-column tables
  const grids = findTableGrids(hLines, vLines).filter((g) => g.xs.length >= 3 || g.ys.length >= 3)
  const enhanced = enhanceGrayForOcr(gray, width, height)

  const reportStage = (stage: ReadProgress['stage'], detail: string) => {
    ctxInfo.onProgress?.({
      fileName: ctxInfo.fileName,
      stage,
      page: ctxInfo.pageNum,
      totalPages: ctxInfo.totalPages,
      detail,
    })
  }
  const onLoadStatus = (detail: string) => reportStage('loading-ocr', detail)
  reportStage('ocr-page', `Đang nhận dạng trang ${ctxInfo.pageNum}/${ctxInfo.totalPages}…`)

  const items: TextBox[] = []
  let confSum = 0
  let confCount = 0
  const padPx = 28

  if (grids.length > 0) {
    const inset = Math.max(5, Math.round(scale * 2.0))
    const cellTasks: Promise<void>[] = []

    for (const grid of grids) {
      for (const cell of grid.cells) {
        const x0 = Math.round(cell.left * scale) + inset
        const y0 = Math.round(cell.top * scale) + inset
        const x1 = Math.round(cell.right * scale) - inset
        const y1 = Math.round(cell.bottom * scale) - inset
        if (x1 - x0 < 6 || y1 - y0 < 6) continue

        const cellSub = extractSubGray(enhanced, width, height, x0, y0, x1, y1)
        clearBorderResidue(cellSub.buf, cellSub.w, cellSub.h, 5)
        const ink = findInkBounds(cellSub.buf, cellSub.w, 0, 0, cellSub.w, cellSub.h)
        if (!ink) continue

        const tightX0 = Math.max(0, ink.x0 - 4)
        const tightY0 = Math.max(0, ink.y0 - 4)
        const tightX1 = Math.min(cellSub.w, ink.x1 + 4)
        const tightY1 = Math.min(cellSub.h, ink.y1 + 4)
        const inkW = ink.x1 - ink.x0
        const inkH = ink.y1 - ink.y0

        const absX0 = cellSub.x0 + tightX0
        const absY0 = cellSub.y0 + tightY0
        const absX1 = cellSub.x0 + tightX1
        const absY1 = cellSub.y0 + tightY1

        const isStt = cell.c0 === 0 && cell.c1 === 1 && cell.r0 > 0
        const isNarrowStt = isStt && cell.right - cell.left <= 55
        // Small text can leave no blank row between two lines (accents touch descenders). One line of 14 pt text is
        // under 16 pt tall, and reading two lines as one silently loses a line.
        const single = inkH / scale <= 16 && isSingleTextLine(dsBin, ds.width, absX0 / 2, absY0 / 2, absX1 / 2, absY1 / 2, dsScale)
        const psm = single ? PSM.SINGLE_LINE : PSM.SINGLE_BLOCK
        const tight = extractSubGray(cellSub.buf, cellSub.w, cellSub.h, tightX0, tightY0, tightX1, tightY1)
        const cropZoom = tight.w < 16 || tight.h < 20 ? 2 : 1

        cellTasks.push(
          (async () => {
            const crop = grayBufferToCanvas(tight.buf, tight.w, tight.h, padPx, cropZoom)
            try {
              const effScale = scale * cropZoom
              const effDpi = String(Math.round(72 * effScale))
              let blocks = await runRecognize(crop, psm, effDpi, onLoadStatus)
              let mapped = ocrBlocksToTextBoxes(blocks, absX0 * cropZoom, absY0 * cropZoom, padPx, effScale)
              if (!mapped.items.length && psm !== PSM.SINGLE_BLOCK) {
                blocks = await runRecognize(crop, PSM.SINGLE_BLOCK, effDpi, onLoadStatus)
                mapped = ocrBlocksToTextBoxes(blocks, absX0 * cropZoom, absY0 * cropZoom, padPx, effScale)
              }
              if (!mapped.items.length && inkW < inkH * 0.9) {
                blocks = await runRecognize(crop, PSM.SINGLE_CHAR, effDpi, onLoadStatus)
                mapped = ocrBlocksToTextBoxes(blocks, absX0 * cropZoom, absY0 * cropZoom, padPx, effScale)
              }
              const rawText = mapped.items.map((it) => it.str).join('').trim()
              if (isNarrowStt || (isStt && isMisreadNumber(rawText))) {
                if (!mapped.items.length || !/^\d+\.?$/.test(rawText)) {
                  const sttZoom = tight.w < 28 || tight.h < 32 ? 2 : cropZoom
                  const sttCrop =
                    sttZoom === cropZoom ? crop : grayBufferToCanvas(tight.buf, tight.w, tight.h, padPx, sttZoom)
                  try {
                    const sttScale = scale * sttZoom
                    const sttDpi = String(Math.round(72 * sttScale))
                    for (const sttPsm of [PSM.SINGLE_WORD, PSM.SINGLE_CHAR]) {
                      const sttBlocks = await runRecognize(sttCrop, sttPsm, sttDpi, onLoadStatus, '0123456789')
                      const sttMapped = ocrBlocksToTextBoxes(
                        sttBlocks,
                        absX0 * sttZoom,
                        absY0 * sttZoom,
                        padPx,
                        sttScale,
                      )
                      const sttText = sttMapped.items.map((it) => it.str).join('').trim()
                      if (/^\d+$/.test(sttText)) {
                        mapped = sttMapped
                        break
                      }
                    }
                  } finally {
                    if (sttCrop !== crop) {
                      sttCrop.width = 0
                      sttCrop.height = 0
                    }
                  }
                }
              }
              items.push(...mapped.items)
              confSum += mapped.confSum
              confCount += mapped.confCount
            } finally {
              crop.width = 0
              crop.height = 0
            }
          })(),
        )
      }
    }

    // Also OCR horizontal bands outside detected table grids (report info, section headings)
    const sortedGrids = [...grids].sort((a, b) => a.top - b.top)
    const strips: Array<{ y0: number; y1: number }> = []
    let cursorY = 0
    const stripMargin = Math.max(4, Math.round(scale * 2.0))
    for (const g of sortedGrids) {
      const topPx = Math.max(0, Math.floor(g.top * scale) - stripMargin)
      if (topPx - cursorY >= Math.round(scale * 8)) {
        strips.push({ y0: cursorY, y1: topPx })
      }
      cursorY = Math.max(cursorY, Math.min(height, Math.ceil(g.bottom * scale) + stripMargin))
    }
    if (height - cursorY >= Math.round(scale * 8)) {
      strips.push({ y0: cursorY, y1: height })
    }

    interface StripHit {
      boxes: TextBox[]
      density: number
    }
    const stripHits: StripHit[] = []

    for (const strip of strips) {
      const stripInk = findInkBounds(enhanced, width, 0, strip.y0, width, strip.y1)
      if (!stripInk) continue
      const sx0 = Math.max(0, stripInk.x0 - 4)
      const sy0 = Math.max(strip.y0, stripInk.y0 - 4)
      const sx1 = Math.min(width, stripInk.x1 + 4)
      const sy1 = Math.min(strip.y1, stripInk.y1 + 4)
      if (countInkPixels(enhanced, width, sx0, sy0, sx1, sy1) < 15) continue
      const tightStrip = extractSubGray(enhanced, width, height, sx0, sy0, sx1, sy1)

      cellTasks.push(
        (async () => {
          const crop = grayBufferToCanvas(tightStrip.buf, tightStrip.w, tightStrip.h, padPx)
          try {
            const blocks = await runRecognize(crop, PSM.SINGLE_BLOCK, dpi, onLoadStatus)
            if (!blocks?.length) return
            for (const block of blocks) {
              for (const para of block.paragraphs ?? []) {
                for (const line of para.lines ?? []) {
                  const mapped = ocrBlocksToTextBoxes(
                    [{ paragraphs: [{ lines: [line] }] }],
                    sx0,
                    sy0,
                    padPx,
                    scale,
                  )
                  if (!mapped.items.length) continue
                  const lx0 = (Math.min(...line.words.map((w) => w.bbox.x0)) + sx0 - padPx) / 2
                  const ly0 = (Math.min(...line.words.map((w) => w.bbox.y0)) + sy0 - padPx) / 2
                  const lx1 = (Math.max(...line.words.map((w) => w.bbox.x1)) + sx0 - padPx) / 2
                  const ly1 = (Math.max(...line.words.map((w) => w.bbox.y1)) + sy0 - padPx) / 2
                  const density = computeLineInkDensity(dsBin, ds.width, lx0, ly0, lx1, ly1)
                  stripHits.push({ boxes: mapped.items, density })
                  confSum += mapped.confSum
                  confCount += mapped.confCount
                }
              }
            }
          } finally {
            crop.width = 0
            crop.height = 0
          }
        })(),
      )
    }

    await Promise.all(cellTasks)

    if (stripHits.length) {
      const sortedDensities = stripHits.map((h) => h.density).sort((a, b) => a - b)
      const median = sortedDensities[Math.floor(sortedDensities.length / 2)] || 0
      for (const hit of stripHits) {
        const isBold = median > 0 && hit.density > median * 1.18
        for (const box of hit.boxes) {
          items.push(isBold ? { ...box, bold: true } : box)
        }
      }
    }
  } else if (countInkPixels(enhanced, width, 0, 0, width, height) >= 15) {
    const pageCrop = grayBufferToCanvas(enhanced, width, height, padPx)
    try {
      const blocks = await runRecognize(pageCrop, PSM.AUTO, dpi, onLoadStatus)
      const mapped = ocrBlocksToTextBoxes(blocks, 0, 0, padPx, scale)
      items.push(...mapped.items)
      confSum += mapped.confSum
      confCount += mapped.confCount
    } finally {
      pageCrop.width = 0
      pageCrop.height = 0
    }
  }

  return {
    layout: {
      width: baseVp.width,
      height: baseVp.height,
      items: dropMarginNoise(items, baseVp.width, baseVp.height),
      hLines,
      vLines,
    },
    confSum,
    confCount,
    ...(appliedSkew ? { skew: appliedSkew } : {}),
  }
}
