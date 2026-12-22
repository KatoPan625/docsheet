import type { PDFDocument, PDFPage } from '@cantoo/pdf-lib'

export type Rotation = 0 | 90 | 180 | 270

export interface PageRef {
  source: number
  page: number
  rotate: Rotation
}

export const PASSWORD_ERROR = 'PDF có mật khẩu, hãy bỏ mật khẩu rồi thử lại'

function isEncryptedError(err: unknown, EncryptedPDFError: new () => Error): boolean {
  if (err instanceof EncryptedPDFError) return true
  const e = err as { name?: string; message?: string } | null
  if (e?.name === 'EncryptedPDFError') return true
  return /encrypt|password/i.test(e?.message ?? '')
}

export async function assemblePdf(
  sources: (ArrayBuffer | Uint8Array)[],
  pages: PageRef[],
): Promise<Uint8Array<ArrayBuffer>> {
  if (!pages.length) throw new Error('Cần ít nhất một trang để tạo PDF')

  for (const ref of pages) {
    if (!Number.isInteger(ref.source) || ref.source < 0 || ref.source >= sources.length) {
      throw new Error('Nguồn PDF không hợp lệ')
    }
  }

  const { PDFDocument: PdfDoc, degrees, EncryptedPDFError } = await import('@cantoo/pdf-lib')

  // Load each referenced source document at most once.
  const loaded = new Map<number, PDFDocument>()
  for (const ref of pages) {
    if (loaded.has(ref.source)) continue
    let doc: PDFDocument
    try {
      doc = await PdfDoc.load(sources[ref.source])
    } catch (err) {
      if (isEncryptedError(err, EncryptedPDFError)) throw new Error(PASSWORD_ERROR)
      throw new Error('Không thể đọc file PDF (file bị hỏng hoặc không đúng định dạng)')
    }
    if (doc.isEncrypted) throw new Error(PASSWORD_ERROR)
    loaded.set(ref.source, doc)
  }

  const bySource = new Map<number, { outPositions: number[]; pageIndices: number[] }>()
  for (let i = 0; i < pages.length; i++) {
    const ref = pages[i]
    const srcDoc = loaded.get(ref.source)!
    const count = srcDoc.getPageCount()
    if (!Number.isInteger(ref.page) || ref.page < 0 || ref.page >= count) {
      throw new Error('Số trang không hợp lệ')
    }
    let group = bySource.get(ref.source)
    if (!group) {
      group = { outPositions: [], pageIndices: [] }
      bySource.set(ref.source, group)
    }
    group.outPositions.push(i)
    group.pageIndices.push(ref.page)
  }

  const out = await PdfDoc.create()
  const copiedByIndex: PDFPage[] = new Array(pages.length)

  for (const [sourceIndex, group] of bySource) {
    const srcDoc = loaded.get(sourceIndex)!
    const copied = await out.copyPages(srcDoc, group.pageIndices)
    for (let k = 0; k < copied.length; k++) {
      copiedByIndex[group.outPositions[k]] = copied[k]
    }
  }

  for (let i = 0; i < pages.length; i++) {
    const page = copiedByIndex[i]
    const ref = pages[i]
    if (ref.rotate !== 0) {
      const base = page.getRotation().angle
      const next = ((base + ref.rotate) % 360 + 360) % 360
      page.setRotation(degrees(next))
    }
    out.addPage(page)
  }

  const saved = await out.save()
  if (
    saved.buffer instanceof ArrayBuffer &&
    saved.byteOffset === 0 &&
    saved.byteLength === saved.buffer.byteLength
  ) {
    return saved as Uint8Array<ArrayBuffer>
  }
  return new Uint8Array(saved)
}

export function parsePageRanges(text: string, total: number): number[] {
  if (!Number.isInteger(total) || total <= 0) {
    throw new Error('Chưa có trang nào để chọn')
  }
  const trimmed = text.trim()
  if (!trimmed) {
    throw new Error('Hãy nhập khoảng trang (vd: 1-3, 5, 8-)')
  }

  const indices = new Set<number>()
  for (const raw of trimmed.split(',')) {
    const part = raw.trim()
    if (!part) throw new Error('Khoảng trang không đúng cú pháp')

    const single = /^(\d+)$/.exec(part)
    if (single) {
      const n = Number(single[1])
      if (n < 1 || n > total) throw new Error(`Trang ${n} nằm ngoài phạm vi 1–${total}`)
      indices.add(n - 1)
      continue
    }

    const openEnd = /^(\d+)\s*-$/.exec(part)
    if (openEnd) {
      const start = Number(openEnd[1])
      if (start < 1 || start > total) throw new Error(`Trang ${start} nằm ngoài phạm vi 1–${total}`)
      for (let p = start; p <= total; p++) indices.add(p - 1)
      continue
    }

    const range = /^(\d+)\s*-\s*(\d+)$/.exec(part)
    if (range) {
      const start = Number(range[1])
      const end = Number(range[2])
      if (start < 1 || end < 1 || start > total || end > total) {
        throw new Error(`Khoảng trang "${part}" vượt quá ${total} trang`)
      }
      if (start > end) {
        throw new Error(`Khoảng trang "${part}" không hợp lệ (trang đầu lớn hơn trang cuối)`)
      }
      for (let p = start; p <= end; p++) indices.add(p - 1)
      continue
    }

    throw new Error(`Khoảng trang không đúng cú pháp: "${part}"`)
  }

  return [...indices].sort((a, b) => a - b)
}
