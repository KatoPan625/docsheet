import type { CellOcr } from '../docx/parseDocx'
import { decodePage } from '../image/decodePage'
import type { Quad } from '../image/photo'
import { pageBox } from '../image/imagesToMarkdown'

export type CropSource =
  | { kind: 'pdf'; file: File }
  | { kind: 'images'; files: File[]; corners?: (Quad | null | undefined)[] }
  | { kind: 'file'; file: File }

export const PAD_PT = 8 // slightly skewed OCR scans can shift cell bounds by a few pt

interface PdfjsViewportLike {
  width: number
  height: number
}

interface PdfjsPageLike {
  getViewport: (opts: { scale: number }) => PdfjsViewportLike
  render: (params: {
    canvasContext: CanvasRenderingContext2D
    viewport: PdfjsViewportLike
    canvas?: HTMLCanvasElement
  }) => { promise: Promise<void> }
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

interface PdfjsLibLike {
  GlobalWorkerOptions: { workerSrc: string }
  getDocument: (src: { data: Uint8Array; verbosity?: number }) => PdfjsLoadingTaskLike
}

function clampRect(
  box: { x: number; y: number; w: number; h: number },
  pageW: number,
  pageH: number,
  pad = PAD_PT,
) {
  const x0 = Math.max(0, box.x - pad)
  const y0 = Math.max(0, box.y - pad)
  const x1 = Math.min(pageW, box.x + box.w + pad)
  const y1 = Math.min(pageH, box.y + box.h + pad)
  return { x0, y0, w: Math.max(1, x1 - x0), h: Math.max(1, y1 - y0) }
}

async function cropFromPdf(
  file: File,
  boxes: CellOcr['src'],
  signal?: AbortSignal,
): Promise<string[]> {
  const [pdfjs, workerMod] = await Promise.all([
    import('pdfjs-dist'),
    import('pdfjs-dist/build/pdf.worker.min.mjs?url'),
  ])
  if (signal?.aborted) return []
  pdfjs.GlobalWorkerOptions.workerSrc = workerMod.default
  const lib = pdfjs as unknown as PdfjsLibLike

  const bytes = new Uint8Array(await file.arrayBuffer())
  if (signal?.aborted) return []

  let task: PdfjsLoadingTaskLike | null = null
  let doc: PdfjsDocumentLike | null = null
  const pageCanvas = document.createElement('canvas')
  let renderedPage = -1
  let renderedScale = 1
  let renderedBaseW = 1
  let renderedBaseH = 1
  const out: string[] = []

  try {
    task = lib.getDocument({ data: bytes, verbosity: 0 })
    doc = await task.promise
    if (signal?.aborted) return []

    for (const box of boxes) {
      if (signal?.aborted) return []
      if (box.page < 0 || box.page >= doc.numPages) continue

      if (renderedPage !== box.page) {
        let pdfPage: PdfjsPageLike | null = null
        try {
          pdfPage = await doc.getPage(box.page + 1)
          if (signal?.aborted) return []
          const baseVp = pdfPage.getViewport({ scale: 1 })
          const scale = Math.min(2, 2400 / Math.max(baseVp.width, baseVp.height, 1))
          const vp = pdfPage.getViewport({ scale })
          pageCanvas.width = Math.max(1, Math.round(vp.width))
          pageCanvas.height = Math.max(1, Math.round(vp.height))
          const ctx = pageCanvas.getContext('2d')
          if (!ctx) throw new Error('Trình duyệt không hỗ trợ Canvas 2D để cắt ảnh gốc')
          ctx.fillStyle = '#ffffff'
          ctx.fillRect(0, 0, pageCanvas.width, pageCanvas.height)
          await pdfPage.render({ canvasContext: ctx, viewport: vp, canvas: pageCanvas }).promise
          if (signal?.aborted) return []
          renderedPage = box.page
          renderedScale = scale
          renderedBaseW = baseVp.width
          renderedBaseH = baseVp.height
        } finally {
          pdfPage?.cleanup?.()
        }
      }

      const rect = clampRect(box, renderedBaseW, renderedBaseH)
      const sx = rect.x0 * renderedScale
      const sy = rect.y0 * renderedScale
      const sw = Math.max(1, rect.w * renderedScale)
      const sh = Math.max(1, rect.h * renderedScale)
      const cropCanvas = document.createElement('canvas')
      try {
        cropCanvas.width = Math.max(1, Math.round(sw))
        cropCanvas.height = Math.max(1, Math.round(sh))
        const cctx = cropCanvas.getContext('2d')
        if (!cctx) throw new Error('Trình duyệt không hỗ trợ Canvas 2D để cắt ảnh gốc')
        cctx.fillStyle = '#ffffff'
        cctx.fillRect(0, 0, cropCanvas.width, cropCanvas.height)
        cctx.drawImage(pageCanvas, sx, sy, sw, sh, 0, 0, cropCanvas.width, cropCanvas.height)
        out.push(cropCanvas.toDataURL('image/png'))
      } finally {
        cropCanvas.width = 0
        cropCanvas.height = 0
      }
    }
    return signal?.aborted ? [] : out
  } finally {
    pageCanvas.width = 0
    pageCanvas.height = 0
    await doc?.cleanup?.().catch(() => {})
    await (doc?.destroy?.() ?? task?.destroy?.())?.catch(() => {})
  }
}

/** The page shown last: straightening a photo takes a second, and cells are reviewed one after another. */
let shown: { file: File; corners: Quad | null | undefined; bitmap: ImageBitmap } | undefined

async function pageOf(file: File, corners: Quad | null | undefined): Promise<ImageBitmap> {
  if (shown?.file === file && shown.corners === corners) return shown.bitmap
  const bitmap = await decodePage(file, corners, { ocr: !corners })
  shown = { file, corners, bitmap } // the old one is left to the garbage collector: another crop may still use it
  return bitmap
}

async function cropFromImages(
  { files, corners }: Extract<CropSource, { kind: 'images' }>,
  boxes: CellOcr['src'],
  signal?: AbortSignal,
): Promise<string[]> {
  const out: string[] = []
  for (const box of boxes) {
    if (signal?.aborted) return []
    const file = files[box.page]
    if (!file) continue
    const bitmap = await pageOf(file, corners?.[box.page])
    let cropCanvas: HTMLCanvasElement | undefined
    try {
      if (signal?.aborted) return []
      cropCanvas = document.createElement('canvas')
      const pb = pageBox(bitmap.width, bitmap.height)
      const rect = clampRect(box, pb.width, pb.height)
      const natScale = bitmap.width / Math.max(1, pb.imageWidth)
      const scale = Math.min(natScale, 1600 / Math.max(rect.w, rect.h, 1))
      cropCanvas.width = Math.max(1, Math.round(rect.w * scale))
      cropCanvas.height = Math.max(1, Math.round(rect.h * scale))
      const ctx = cropCanvas.getContext('2d')
      if (!ctx) throw new Error('Trình duyệt không hỗ trợ Canvas 2D để cắt ảnh gốc')
      ctx.fillStyle = '#ffffff'
      ctx.fillRect(0, 0, cropCanvas.width, cropCanvas.height)
      // CellOcr coordinates live on pageBox's virtual page (with margins), not raw image pixels.
      ctx.drawImage(
        bitmap,
        (pb.margin - rect.x0) * scale,
        (pb.margin - rect.y0) * scale,
        pb.imageWidth * scale,
        pb.imageHeight * scale,
      )
      out.push(cropCanvas.toDataURL('image/png'))
    } finally {
      if (cropCanvas) cropCanvas.width = cropCanvas.height = 0
    }
  }
  return signal?.aborted ? [] : out
}

export async function cropCellBoxes(
  source: CropSource,
  boxes: CellOcr['src'],
  signal?: AbortSignal,
): Promise<string[]> {
  if (!boxes.length || signal?.aborted) return []
  if (source.kind === 'pdf') return cropFromPdf(source.file, boxes, signal)
  if (source.kind === 'images') return cropFromImages(source, boxes, signal)
  return []
}
