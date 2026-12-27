import { readDocxItems } from '../docx/parseDocx'
import { itemsToMarkdown } from '../image/markdown'
import { isMixed, pagesToItems } from '../pdf/layout'
import type { OcrSummary, ReadOptions } from './index'

export async function documentToMarkdown(
  file: File,
  opts?: ReadOptions,
): Promise<{ markdown: string; ocr?: OcrSummary }> {
  const name = file.name.toLowerCase()
  let markdown: string
  let ocr: OcrSummary | undefined
  if (name.endsWith('.docx')) {
    markdown = itemsToMarkdown(await readDocxItems(await file.arrayBuffer()), { ocr: false, paragraphs: true })
  } else if (name.endsWith('.pdf')) {
    const { readPdfPages } = await import('../pdf/parsePdf')
    const result = await readPdfPages(await file.arrayBuffer(), file.name, opts)
    ocr = result.ocr
    markdown = itemsToMarkdown(pagesToItems(result.pages), { ocr: !!ocr, repair: !!ocr && !isMixed(result.pages) })
  } else {
    throw new Error(`${file.name}: chỉ hỗ trợ .docx và .pdf`)
  }
  if (!markdown.trim()) throw new Error(`${file.name}: Không tìm thấy chữ nào trong tài liệu`)
  return ocr ? { markdown, ocr } : { markdown }
}
