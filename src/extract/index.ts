import { parseDocxFile, type ReportInfo, type Section } from '../docx/parseDocx'
import { readXlsx } from '../excel/xlsx'

export interface DocResult {
  sections: Section[]
  info: ReportInfo
}

/**
 * One reader per file extension. A new input format (PDF text layer, OCR of scanned images…)
 * plugs in here by returning the same DocResult; the rest of the app does not change.
 */
const readers: Record<string, (data: ArrayBuffer, fileName?: string) => Promise<DocResult>> = {
  docx: parseDocxFile,
  pdf: (d, name) => import('../pdf/parsePdf').then((m) => m.parsePdfFile(d, name)),
  xlsx: async (data) => ({ sections: await readXlsx(data), info: {} }),
}

/** For <input accept>: ".docx,.xlsx" */
export const acceptOf = (exts: string[]) => exts.map((e) => '.' + e).join(',')

export async function readDocument(file: File, allowed: string[] = Object.keys(readers)): Promise<DocResult> {
  const ext = file.name.toLowerCase().split('.').pop() ?? ''
  const read = allowed.includes(ext) ? readers[ext] : undefined
  if (!read)
    throw new Error(
      `${file.name}: chỉ hỗ trợ ${acceptOf(allowed)}` + (ext === 'doc' ? ' (file .doc cũ: mở bằng Word → Lưu thành .docx)' : ''),
    )
  return read(await file.arrayBuffer(), file.name)
}
