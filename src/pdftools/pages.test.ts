import { degrees, PDFDocument } from '@cantoo/pdf-lib'
import { describe, expect, it, vi } from 'vitest'
import { assemblePdf, parsePageRanges, PASSWORD_ERROR } from './pages'

async function makePdf(
  specs: Array<{ width: number; height: number; rotate?: 0 | 90 | 180 | 270 }>,
  password?: string,
): Promise<Uint8Array<ArrayBuffer>> {
  const doc = await PDFDocument.create()
  for (const s of specs) {
    const page = doc.addPage([s.width, s.height])
    if (s.rotate) page.setRotation(degrees(s.rotate))
  }
  if (password) {
    doc.encrypt({ userPassword: password, ownerPassword: `${password}-owner` })
  }
  return doc.save()
}

async function inspectPdf(bytes: Uint8Array) {
  const doc = await PDFDocument.load(bytes)
  return doc.getPages().map((p) => ({
    width: p.getWidth(),
    height: p.getHeight(),
    rotate: ((p.getRotation().angle % 360) + 360) % 360,
  }))
}

describe('assemblePdf', () => {
  it('reorders pages from a single source and returns a standalone ArrayBuffer-backed Uint8Array', async () => {
    const src = await makePdf([
      { width: 200, height: 300 },
      { width: 350, height: 450 },
      { width: 500, height: 600 },
    ])

    const out = await assemblePdf(
      [src],
      [
        { source: 0, page: 2, rotate: 0 },
        { source: 0, page: 0, rotate: 0 },
        { source: 0, page: 1, rotate: 0 },
      ],
    )

    expect(out.buffer).toBeInstanceOf(ArrayBuffer)
    expect(await inspectPdf(out)).toEqual([
      { width: 500, height: 600, rotate: 0 },
      { width: 200, height: 300, rotate: 0 },
      { width: 350, height: 450, rotate: 0 },
    ])
  })

  it('merges two sources interleaved, removes omitted pages, and loads each source only once', async () => {
    const a = await makePdf([
      { width: 210, height: 297 },
      { width: 220, height: 320 },
      { width: 230, height: 330 },
    ])
    const b = await makePdf([
      { width: 400, height: 300 },
      { width: 420, height: 350 },
    ])

    const loadSpy = vi.spyOn(PDFDocument, 'load')
    try {
      const out = await assemblePdf(
        [a, b],
        [
          { source: 1, page: 1, rotate: 0 },
          { source: 0, page: 0, rotate: 0 },
          { source: 1, page: 0, rotate: 0 },
          { source: 0, page: 2, rotate: 0 },
        ],
      )

      expect(loadSpy).toHaveBeenCalledTimes(2)
      expect(await inspectPdf(out)).toEqual([
        { width: 420, height: 350, rotate: 0 },
        { width: 210, height: 297, rotate: 0 },
        { width: 400, height: 300, rotate: 0 },
        { width: 230, height: 330, rotate: 0 },
      ])
    } finally {
      loadSpy.mockRestore()
    }
  })

  it('adds rotation modulo 360 to the source page rotation, including duplicated pages', async () => {
    const src = await makePdf([
      { width: 300, height: 400, rotate: 0 },
      { width: 310, height: 410, rotate: 90 },
      { width: 320, height: 420, rotate: 180 },
      { width: 330, height: 430, rotate: 270 },
    ])

    const out = await assemblePdf(
      [src.buffer],
      [
        { source: 0, page: 0, rotate: 90 },
        { source: 0, page: 1, rotate: 90 },
        { source: 0, page: 1, rotate: 0 },
        { source: 0, page: 2, rotate: 180 },
        { source: 0, page: 3, rotate: 180 },
      ],
    )

    expect(await inspectPdf(out)).toEqual([
      { width: 300, height: 400, rotate: 90 },
      { width: 310, height: 410, rotate: 180 },
      { width: 310, height: 410, rotate: 90 },
      { width: 320, height: 420, rotate: 0 },
      { width: 330, height: 430, rotate: 90 },
    ])
  })

  it('rejects empty page list, invalid indices, corrupted PDFs, and password-protected PDFs', async () => {
    const valid = await makePdf([{ width: 200, height: 200 }])
    const encrypted = await makePdf([{ width: 200, height: 200 }], '1234')
    const corrupt = new Uint8Array([1, 2, 3, 4, 5])

    await expect(assemblePdf([valid], [])).rejects.toThrow('Cần ít nhất một trang để tạo PDF')
    await expect(assemblePdf([valid], [{ source: 1, page: 0, rotate: 0 }])).rejects.toThrow('Nguồn PDF không hợp lệ')
    await expect(assemblePdf([valid], [{ source: 0, page: 2, rotate: 0 }])).rejects.toThrow('Số trang không hợp lệ')
    await expect(assemblePdf([corrupt], [{ source: 0, page: 0, rotate: 0 }])).rejects.toThrow(
      'Không thể đọc file PDF (file bị hỏng hoặc không đúng định dạng)',
    )
    await expect(assemblePdf([encrypted], [{ source: 0, page: 0, rotate: 0 }])).rejects.toThrow(PASSWORD_ERROR)
  })
})

describe('parsePageRanges', () => {
  it('parses single pages, closed ranges, open-ended ranges, and deduplicates sorted indices', () => {
    expect(parsePageRanges('1-3, 5, 8-', 10)).toEqual([0, 1, 2, 4, 7, 8, 9])
    expect(parsePageRanges('5, 2-4, 3', 6)).toEqual([1, 2, 3, 4])
    expect(parsePageRanges(' 1 ', 1)).toEqual([0])
    expect(parsePageRanges('10-', 10)).toEqual([9])
  })

  it('throws Vietnamese errors on invalid syntax or out-of-range inputs', () => {
    expect(() => parsePageRanges('1', 0)).toThrow('Chưa có trang nào để chọn')
    expect(() => parsePageRanges('   ', 5)).toThrow('Hãy nhập khoảng trang')
    expect(() => parsePageRanges('1,,3', 5)).toThrow('không đúng cú pháp')
    expect(() => parsePageRanges('1,', 5)).toThrow('không đúng cú pháp')
    expect(() => parsePageRanges('abc', 5)).toThrow('không đúng cú pháp')
    expect(() => parsePageRanges('-3', 5)).toThrow('không đúng cú pháp')
    expect(() => parsePageRanges('1-2-3', 5)).toThrow('không đúng cú pháp')
    expect(() => parsePageRanges('0', 5)).toThrow('nằm ngoài phạm vi')
    expect(() => parsePageRanges('6', 5)).toThrow('nằm ngoài phạm vi')
    expect(() => parsePageRanges('6-', 5)).toThrow('nằm ngoài phạm vi')
    expect(() => parsePageRanges('2-6', 5)).toThrow('vượt quá 5 trang')
    expect(() => parsePageRanges('4-2', 5)).toThrow('trang đầu lớn hơn trang cuối')
  })
})
