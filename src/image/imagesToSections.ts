import type { DocResult, ReadProgress } from '../extract'
import { parsePdfLayout } from '../pdf/layout'
import { normalizeOcrSections } from '../pdf/parsePdf'
import { ocrImages, type ImageSource } from './imagesToMarkdown'

export async function imagesToSections(
  images: ImageSource[],
  onProgress?: (p: ReadProgress) => void,
): Promise<DocResult> {
  const { pages, confSum, confCount } = await ocrImages(images, onProgress)
  if (!pages.some((page) => page.items.some((item) => item.str.trim()))) {
    throw new Error('Không nhận dạng được chữ nào trong ảnh')
  }

  try {
    const parsed = parsePdfLayout(pages)
    normalizeOcrSections(parsed.sections)
    return {
      ...parsed,
      ocr: { pagesOcred: pages.length, avgConfidence: confCount ? Math.round(confSum / confCount) : 0 },
    }
  } catch (err) {
    if (err instanceof Error && err.message === 'Không tìm thấy bảng có kẻ khung trong PDF') {
      throw new Error('Không tìm thấy bảng có kẻ khung trong ảnh')
    }
    throw err
  }
}
