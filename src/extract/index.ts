import { parseDocxFile, type ReportInfo, type Section } from '../docx/parseDocx'
import { readXlsx } from '../excel/xlsx'
import type { Quad } from '../image/photo'

export interface OcrSummary {
  pagesOcred: number
  avgConfidence: number
}

export interface ReadProgress {
  fileName: string
  stage: 'loading-ocr' | 'ocr-page' | 'parsing'
  page?: number
  totalPages?: number
  detail: string
}

export interface ReadOptions {
  onProgress?: (p: ReadProgress) => void
  ocr?: boolean
}

export interface DocResult {
  sections: Section[]
  info: ReportInfo
  ocr?: OcrSummary
  /** scanned pages found inside a Word file, with the corners used to read them: `src` of an OCR cell points into this list */
  pictures?: { files: File[]; corners: (Quad | null)[] }
  /** what could not be read, shown to the user beside the result */
  note?: string
}

/** Typed tables first, then those of the scanned pages. */
async function readDocx(data: ArrayBuffer, _name?: string, opts?: ReadOptions): Promise<DocResult> {
  const typed = await parseDocxFile(data)
  if (opts?.ocr === false) return typed
  const { files, unread } = await import('../docx/docxPictures').then((m) => m.docxPictures(data))
  const hasTables = typed.sections.some((s) => s.tables.length)
  const note = unread ? `${unread} ảnh trong file Word ở dạng trình duyệt không mở được (như TIFF, EMF) nên chưa được đọc. Nếu đó là bản scan, hãy mở bằng Word, lưu thành PDF rồi thả lại.` : undefined
  if (!files.length) {
    if (note && !hasTables) throw new Error(note)
    return note ? { ...typed, note } : typed
  }
  const [{ imagesToSections }, { decodePage }] = await Promise.all([import('../image/imagesToSections'), import('../image/decodePage')])
  const corners: (Quad | null)[] = files.map(() => null)
  try {
    const sources = files.map((f, i) => ({ name: f.name, decode: () => decodePage(f, undefined, { ocr: true, onCorners: (q) => void (corners[i] = q) }) }))
    const scanned = await imagesToSections(sources, opts?.onProgress)
    return {
      sections: [...typed.sections, ...scanned.sections],
      info: { judge: typed.info.judge ?? scanned.info.judge, unit: typed.info.unit ?? scanned.info.unit },
      ocr: scanned.ocr,
      pictures: { files, corners },
      ...(note && { note }),
    }
  } catch (e) {
    if (!hasTables) throw e
    // the typed tables are good: a logo, a photo or a failed OCR must not take them away
    const missed = `Chưa lấy được bảng từ ${files.length} ảnh trong file Word (${(e as Error).message}). Nếu ảnh là danh sách scan, kết quả đang thiếu phần đó.`
    return { ...typed, note: note ? `${missed} ${note}` : missed }
  }
}

/**
 * One reader per file extension. A new input format (PDF text layer, OCR of scanned images…)
 * plugs in here by returning the same DocResult; the rest of the app does not change.
 */
const readers: Record<string, (data: ArrayBuffer, fileName?: string, opts?: ReadOptions) => Promise<DocResult>> = {
  docx: readDocx,
  pdf: (d, name, opts) => import('../pdf/parsePdf').then((m) => m.parsePdfFile(d, name, opts)),
  xlsx: async (data) => ({ sections: await readXlsx(data), info: {} }),
}

/** For <input accept>: ".docx,.xlsx" */
export const acceptOf = (exts: string[]) => exts.map((e) => '.' + e).join(',')

export async function readDocument(
  file: File,
  allowed: string[] = Object.keys(readers),
  opts?: ReadOptions,
): Promise<DocResult> {
  const ext = file.name.toLowerCase().split('.').pop() ?? ''
  const read = allowed.includes(ext) ? readers[ext] : undefined
  if (!read)
    throw new Error(
      `${file.name}: chỉ hỗ trợ ${acceptOf(allowed)}` + (ext === 'doc' ? ' (file .doc cũ: mở bằng Word → Lưu thành .docx)' : ''),
    )
  return read(await file.arrayBuffer(), file.name, opts)
}
