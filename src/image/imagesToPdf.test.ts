import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { expect, it } from 'vitest'
import { buildPdf } from './imagesToPdf'

function image(width: number, height: number) {
  const jpeg = new Uint8Array([
    0xff, 0xd8,
    0xff, 0xdb, 0, 67, 0, ...Array(64).fill(1),
    0xff, 0xc0, 0, 17, 8, 0, height, 0, width, 3, 1, 17, 0, 2, 17, 0, 3, 17, 0,
    0xff, 0xc4, 0, 38, 0, 1, ...Array(16).fill(0), 16, 1, ...Array(16).fill(0),
    0xff, 0xda, 0, 12, 3, 1, 0, 2, 0, 3, 0, 0, 63, 0, 3, 0xff, 0xd9,
  ])
  return { jpeg, width, height }
}

it('tạo một trang A4 cho mỗi ảnh theo đúng thứ tự và hướng', async () => {
  const task = getDocument({ data: buildPdf([image(1, 2), image(2, 1), image(1, 1)]) })
  try {
    const pdf = await task.promise
    expect(pdf.numPages).toBe(3)
    expect((await pdf.getPage(1)).view).toEqual([0, 0, 595.28, 841.89])
    expect((await pdf.getPage(2)).view).toEqual([0, 0, 841.89, 595.28])
    expect((await pdf.getPage(3)).view).toEqual([0, 0, 595.28, 841.89])
  } finally {
    await task.destroy()
  }
})

it('ghi startxref và mọi vị trí đối tượng theo byte', () => {
  const bytes = buildPdf([image(1, 2), image(2, 1)])
  const pdf = String.fromCharCode(...bytes)
  const start = Number(/startxref\n(\d+)\n%%EOF/.exec(pdf)?.[1])
  const lines = pdf.slice(start).split('\n')
  expect(lines.slice(0, 3)).toEqual(['xref', '0 9', '0000000000 65535 f '])
  expect(lines[11]).toBe('trailer')
  lines.slice(3, 11).forEach((line, i) => {
    expect(line).toMatch(/^\d{10} 00000 n $/)
    const offset = Number(line.slice(0, 10))
    expect(pdf.startsWith(`${i + 1} 0 obj\n`, offset)).toBe(true)
  })
})

it('từ chối danh sách ảnh rỗng', () => {
  expect(() => buildPdf([])).toThrow('Cần ít nhất một ảnh')
})
