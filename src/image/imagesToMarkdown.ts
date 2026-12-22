import type { ReadProgress } from '../extract'
import { pagesToItems, type PageLayout } from '../pdf/layout'
import type { OcrRenderablePage } from '../pdf/ocrPdf'
import { itemsToMarkdown } from './markdown'
import { orderImageText } from './orderImageText'

const A4_SHORT = 595.28
const A4_LONG = 841.89
const MARGIN_PT = 24 // keep text away from dropMarginNoise's 20 pt edge cutoff
const PX_TO_PT = 0.75

export interface PageBox {
  width: number
  height: number
  margin: number
  imageWidth: number
  imageHeight: number
}

export interface ImageSource {
  name: string
  decode: () => Promise<ImageBitmap>
}

/** Virtual page geometry in PDF points, capped to A4 with white margins around the image. */
export function pageBox(width: number, height: number): PageBox {
  const w = Math.max(1, width)
  const h = Math.max(1, height)
  const landscape = w > h
  const a4W = landscape ? A4_LONG : A4_SHORT
  const a4H = landscape ? A4_SHORT : A4_LONG
  const natW = w * PX_TO_PT
  const natH = h * PX_TO_PT
  const fit = Math.min(1, a4W / natW, a4H / natH)
  const imageWidth = natW * fit
  const imageHeight = natH * fit
  return {
    width: imageWidth + MARGIN_PT * 2,
    height: imageHeight + MARGIN_PT * 2,
    margin: MARGIN_PT,
    imageWidth,
    imageHeight,
  }
}

function bitmapToPage(bitmap: ImageBitmap): OcrRenderablePage {
  const box = pageBox(bitmap.width, bitmap.height)
  return {
    getViewport: ({ scale }) => ({
      width: box.width * scale,
      height: box.height * scale,
      transform: [scale, 0, 0, -scale, 0, box.height * scale],
    }),
    render: ({ canvasContext, viewport }) => {
      const vp = viewport as { width?: number; height?: number } | null | undefined
      const vpW = typeof vp?.width === 'number' && vp.width > 0 ? vp.width : box.width
      const vpH = typeof vp?.height === 'number' && vp.height > 0 ? vp.height : box.height
      const sx = vpW / box.width
      const sy = vpH / box.height
      canvasContext.fillStyle = '#ffffff'
      canvasContext.fillRect(0, 0, vpW, vpH)
      canvasContext.drawImage(
        bitmap,
        box.margin * sx,
        box.margin * sy,
        box.imageWidth * sx,
        box.imageHeight * sy,
      )
      return { promise: Promise.resolve() }
    },
  }
}

export async function ocrImages(
  images: ImageSource[],
  onProgress?: (p: ReadProgress) => void,
): Promise<{ pages: PageLayout[]; confSum: number; confCount: number }> {
  if (!images.length) {
    throw new Error('Không nhận dạng được chữ nào trong ảnh')
  }

  const { ocrPdfPage } = await import('../pdf/ocrPdf')
  const pages: PageLayout[] = []
  let confSum = 0
  let confCount = 0

  for (let i = 0; i < images.length; i++) {
    const bitmap = await images[i].decode()
    try {
      const res = await ocrPdfPage(bitmapToPage(bitmap), {
        pageNum: i + 1,
        totalPages: images.length,
        fileName: images[i].name,
        onProgress,
      })
      pages.push(res.layout)
      confSum += res.confSum
      confCount += res.confCount
    } finally {
      bitmap.close()
    }
  }

  return { pages, confSum, confCount }
}

export async function imagesToMarkdown(
  images: ImageSource[],
  onProgress?: (p: ReadProgress) => void,
): Promise<{ markdown: string; avgConfidence: number }> {
  const { pages, confSum, confCount } = await ocrImages(images, onProgress)
  const markdown = itemsToMarkdown(pagesToItems(pages.map(orderImageText)), { choices: true })
  if (!markdown.trim()) {
    throw new Error('Không nhận dạng được chữ nào trong ảnh')
  }

  const avgConfidence = confCount ? Math.round(confSum / confCount) : 0
  return { markdown, avgConfidence }
}
