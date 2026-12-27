import type { Item } from '../docx/parseDocx'
import { itemsToDocx } from '../docx/writeDocx'
import { nextMeaningfulItem, singleRowToText } from '../image/markdown'
import { isMixed, layoutPages } from '../pdf/layout'
import { normalizeOcrCellText } from '../pdf/ocrImage'
import type { OcrSummary, ReadOptions } from './index'

function cleanScan(input: Item[], mixed: boolean): Item[] {
  const fix = mixed ? (s: string) => s : normalizeOcrCellText
  return input.flatMap(singleRowToText).map((item, i, items) => {
    if (item.kind === 't') return { ...item, rows: item.rows.map(row => row.map(fix)) }
    if (item.kind === 'p') return { ...item, text: fix(item.text) }
    const title = fix(item.h.title)
    if (item.h.level === 2 && nextMeaningfulItem(items, i + 1)?.kind !== 't') return { kind: 'p', text: title, columns: item.columns }
    return { kind: 'h', h: { ...item.h, title } }
  })
}

export async function documentToDocx(
  file: File,
  opts?: ReadOptions,
): Promise<{ blob: Blob; ocr?: OcrSummary }> {
  if (!file.name.toLowerCase().endsWith('.pdf')) throw new Error(`${file.name}: chỉ hỗ trợ .pdf`)
  const { readPdfPages } = await import('../pdf/parsePdf')
  const { pages, ocr } = await readPdfPages(await file.arrayBuffer(), file.name, opts)
  const { items: raw, margins } = layoutPages(pages)
  const items = ocr ? cleanScan(raw, isMixed(pages)) : raw
  if (!nextMeaningfulItem(items, 0)) throw new Error(`${file.name}: Không tìm thấy chữ nào trong tài liệu`)

  // shortcut: one section keeps the first paper size and uses the first table's orientation throughout.
  const { width, height } = pages[0]
  const page = pages[items.find(item => item.kind === 't')?.pageIndex ?? 0]
  const rotate = (page.width > page.height) !== (width > height)
  const blob = await itemsToDocx(items, rotate ? { width: height, height: width, margins } : { width, height, margins })
  return ocr ? { blob, ocr } : { blob }
}
