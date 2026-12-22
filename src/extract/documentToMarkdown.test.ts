// @vitest-environment happy-dom
import { expect, it, vi } from 'vitest'
import JSZip from 'jszip'
import { documentToMarkdown } from './documentToMarkdown'
import { readPdfPages } from '../pdf/parsePdf'

vi.mock('../pdf/parsePdf', () => ({ readPdfPages: vi.fn() }))

async function word(text: string) {
  const zip = new JSZip()
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:body>
  </w:document>`)
  return new File([await zip.generateAsync({ type: 'arraybuffer' })], 'A.DOCX')
}

it('retains Word headings without a table and rejects empty or unsupported input', async () => {
  expect(await documentToMarkdown(await word('Ví dụ KVI2'))).toEqual({ markdown: '### Ví dụ KVI2' })
  const paragraphs = await word('A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p><w:p><w:r><w:t>C')
  expect((await documentToMarkdown(paragraphs)).markdown).toBe('### A\n\nB\n\nC')
  await expect(documentToMarkdown(await word(''))).rejects.toThrow(/chữ/)
  await expect(documentToMarkdown(new File([], 'A.txt'))).rejects.toThrow(/chỉ hỗ trợ/)
})

it('keeps text PDF headings and applies the OCR heading rule for scans', async () => {
  const pages = [{
    width: 595, height: 842, hLines: [], vLines: [],
    items: [{ str: '1. Mẫu', x: 55, y: 75, w: 50, h: 10, bold: true }],
  }]
  const ocr = { pagesOcred: 1, avgConfidence: 89 }
  vi.mocked(readPdfPages).mockResolvedValueOnce({ pages }).mockResolvedValueOnce({ pages, ocr })
  const file = new File([], 'A.pdf')
  expect(await documentToMarkdown(file)).toEqual({ markdown: '### 1. Mẫu' })
  expect(await documentToMarkdown(file)).toEqual({ markdown: '1. Mẫu', ocr })
})
