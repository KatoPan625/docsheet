// @vitest-environment happy-dom
import JSZip from 'jszip'
import { expect, it, vi } from 'vitest'
import { parseDocxFile, readDocxItems } from '../docx/parseDocx'
import { itemsToDocx } from '../docx/writeDocx'
import { pagesToItems } from '../pdf/layout'
import { readPdfPages } from '../pdf/parsePdf'
import { documentToDocx } from './documentToDocx'
import { documentToMarkdown } from './documentToMarkdown'

vi.mock('../pdf/parsePdf', () => ({ readPdfPages: vi.fn() }))

const file = new File([], 'Mau.PDF')
const page = { width: 600, height: 800, hLines: [], vLines: [] }
const box = (str: string, y: number, w = 100, x = 50, bold = false) => ({ str, x, y, w, h: 12, bold })

it('round trips headings, XML text, breaks, padded and spanning cells', async () => {
  const text = 'Đề <A> & "B" \'C\' 🐈'
  const blob = await itemsToDocx([
    { kind: 'h', h: { title: 'Phần thử', level: 1 } },
    { kind: 'p', text: text + '\u0001\uffff\ud800' },
    { kind: 'h', h: { title: 'Bảng thử', level: 2 } },
    { kind: 't', rows: [['Mã', 'Tên'], ['1', 'A\nB'], ['2'], ['Nhóm']], widths: [1, 3], spanRows: new Set([3]) },
  ])
  const data = await blob.arrayBuffer()
  const zip = await JSZip.loadAsync(data)
  for (const path of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/_rels/document.xml.rels']) {
    const xml = await zip.file(path)!.async('string')
    expect(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror')).toHaveLength(0)
  }
  const xml = await zip.file('word/document.xml')!.async('string')
  expect(xml.match(/<w:cantSplit\/>/g)).toHaveLength(4)
  expect(xml.match(/<w:tblHeader\/>/g)).toHaveLength(1)
  expect(xml.match(/<w:tcW /g)).toHaveLength(7)
  const rows = [['Mã', 'Tên'], ['1', 'A\nB'], ['2', ''], ['Nhóm', '']]
  expect(await readDocxItems(data)).toEqual([
    { kind: 'h', h: { title: 'Phần thử', level: 1 } },
    { kind: 'p', text },
    { kind: 'h', h: { title: 'Bảng thử', level: 2 } },
    { kind: 't', rows, spanRows: new Set([3]) },
    { kind: 'p', text: '' },
  ])
  expect((await parseDocxFile(data)).sections.flatMap(s => s.tables)).toEqual([rows])
})

it('joins only likely continuations in Word and keeps original PDF lines', async () => {
  const items = [
    box('MẪU', 100, 100, 250, true), box('Dòng kéo dài', 120, 500), box('đến đây', 136),
    box('Đoạn sau', 152, 500), box('Thụt đầu', 168, 480, 70), box('Dòng cuối', 184, 500),
    box('• Mục mới', 200),
  ]
  const pages = [{ ...page, items }]
  const lines = pagesToItems(pages)
  expect(lines).toHaveLength(items.length)
  expect(lines[0]).toMatchObject({ bold: true, center: true })
  expect(lines.filter(l => l.kind === 'p' && l.joinNext)).toEqual([lines[1], lines[4]])
  vi.mocked(readPdfPages).mockResolvedValueOnce({ pages })
  const { blob } = await documentToDocx(file)
  const result = await readDocxItems(await blob.arrayBuffer())
  expect(result[1]).toEqual({ kind: 'p', text: 'Dòng kéo dài đến đây' })
  expect(result[2]).toEqual({ kind: 'p', text: 'Đoạn sau' })
  expect(result[3]).toEqual({ kind: 'p', text: 'Thụt đầu Dòng cuối' })
  expect(result).toHaveLength(5)
})

async function documentXml(blob: Blob) {
  return (await JSZip.loadAsync(await blob.arrayBuffer())).file('word/document.xml')!.async('string')
}

it('keeps staggered letterhead and signature lines in borderless columns without changing PDF text', async () => {
  const items = [
    box('CƠ QUAN', 70), box('CỘNG HÒA', 70, 200, 350, true),
    box('NAM', 84, 30, 435, true), box('PHÒNG A', 96, 80, 60, true),
    box('Báo cáo', 115, 100, 250), box('Nội dung.', 140, 500),
    box('Người lập', 600), box('Người duyệt', 600, 100, 450),
    box('An', 620, 260), box('Bình', 620, 100, 450),
  ]
  const raw = pagesToItems([{ ...page, items }])
  expect(raw.slice(0, 3)).toMatchObject([{ text: 'CƠ QUAN CỘNG HÒA' }, { text: 'NAM' }, { text: 'PHÒNG A' }])
  const xml = await documentXml(await itemsToDocx(raw))
  expect(xml.match(/<w:tbl>/g)).toHaveLength(2)
  expect(xml.match(/<\/w:tbl><w:p\/>/g)).toHaveLength(2)
  expect(xml.match(/w:val="nil"/g)).toHaveLength(12)
  const cells = xml.match(/<w:tc>.*?<\/w:tc>/gs)!
  expect(cells).toHaveLength(4)
  expect(cells[0]).toMatch(/CƠ QUAN.*<w:b\/>.*PHÒNG A/)
  expect(cells[0].match(/<w:b\/>/g)).toHaveLength(1)
  expect(cells[1]).toMatch(/CỘNG HÒA.*NAM/)
  expect(cells[2]).toMatch(/Người lập.*An/)
  expect(cells[3]).toMatch(/Người duyệt.*Bình/)
  for (const cell of cells) expect(cell.match(/w:val="center"/g)).toHaveLength(2)
})

it('uses first-page bounds for margins, centering, indentation and justified lines', async () => {
  const items = [
    box('Tiêu đề', 10, 100, 265), box('Mở đầu', 50, 420, 120),
    box('tiếp theo', 66, 450, 90), box('kết thúc.', 82, 80, 90),
  ]
  vi.mocked(readPdfPages).mockResolvedValueOnce({ pages: [{ ...page, items }, { ...page, items: [box('Khác', 90)] }] })
  const xml = await documentXml((await documentToDocx(file)).blob)
  expect(xml).toContain('w:top="567" w:right="1200" w:bottom="1984" w:left="1800"')
  expect(xml).toMatch(/w:val="center".*Tiêu đề/)
  expect(xml).toMatch(/w:after="120".*w:firstLine="600".*w:val="both".*Mở đầu tiếp theo kết thúc/)
})

it('merges and repeats both header rows with single spacing', async () => {
  const rows = [['Mã', 'Kỳ', ''], ['', 'Từ', 'Đến'], ['1', 'A', 'B']]
  const xml = await documentXml(await itemsToDocx([{ kind: 't', rows, spanRows: new Set() }]))
  expect(xml.match(/<w:tblHeader\/>/g)).toHaveLength(2)
  expect(xml).toContain('<w:gridSpan w:val="2"/>')
  for (const v of ['restart', 'continue']) expect(xml).toContain(`<w:vMerge w:val="${v}"/>`)
  expect(xml.match(/<w:b\/>/g)).toHaveLength(5)
  expect(xml.match(/w:val="center"/g)).toHaveLength(5)
  expect(xml.match(/w:before="0" w:after="0" w:line="240" w:lineRule="auto"/g)).toHaveLength(8)
  expect(xml).toContain('<w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/>')
})

it('normalizes scans, keeps only table subheadings and rotates the first paper size', async () => {
  const pages = [
    { ...page, items: [box('1. KVI2', 100, 100, 50, true), box('2. Mẫu', 130, 100, 50, true)] },
    { width: 900, height: 500, items: [box('5TT', 110, 30), box('1', 140, 30)],
      hLines: [100, 130, 160].map(y => ({ y, x1: 40, x2: 440 })),
      vLines: [40, 140, 440].map(x => ({ x, y1: 100, y2: 160 })) },
  ]
  const ocr = { pagesOcred: 2, avgConfidence: 92 }
  expect(pagesToItems(pages).at(-1)).toMatchObject({ widths: [0.25, 0.75] })
  vi.mocked(readPdfPages).mockResolvedValueOnce({ pages, ocr })
  const result = await documentToDocx(file)
  expect(result.ocr).toEqual(ocr)
  const data = await result.blob.arrayBuffer()
  const items = await readDocxItems(data)
  expect(items[0]).toEqual({ kind: 'p', text: '1. KV12' })
  expect(items[1]).toEqual({ kind: 'h', h: { level: 2, title: '2. Mẫu' } })
  expect(items[3]).toMatchObject({ kind: 't', rows: [['STT', ''], ['1', '']] })
  const xml = await (await JSZip.loadAsync(data)).file('word/document.xml')!.async('string')
  expect(xml).toContain('w:w="16000" w:h="12000" w:orient="landscape"')
})

it('repairs only the scanned pages of a file that also has typed ones', async () => {
  const table = { hLines: [100, 130, 160].map(y => ({ y, x1: 40, x2: 440 })), vLines: [40, 140, 440].map(x => ({ x, y1: 100, y2: 160 })) }
  const items = [box('kKV10 SIT', 60), box('Mã', 110, 30), box('Tên', 110, 30, 150), box('KVI2', 140, 30), box('A', 140, 30, 150)]
  const pages = [{ ...page, ...table, items }, { ...page, ...table, items, fromOcr: true }]
  vi.mocked(readPdfPages).mockResolvedValue({ pages, ocr: { pagesOcred: 1, avgConfidence: 92 } })
  const word = JSON.stringify(await readDocxItems(await (await documentToDocx(file)).blob.arrayBuffer()))
  const { markdown } = await documentToMarkdown(file)
  vi.mocked(readPdfPages).mockReset()
  for (const text of [word, markdown]) for (const s of ['kKV10 SIT', 'KVI2', 'KV10 STT', 'KV12']) expect(text.split(s)).toHaveLength(2)
})

it('rejects empty and unsupported files', async () => {
  vi.mocked(readPdfPages).mockResolvedValueOnce({ pages: [{ ...page, items: [] }] })
  await expect(documentToDocx(file)).rejects.toThrow(/Không tìm thấy chữ/)
  await expect(documentToDocx(new File([], 'A.docx'))).rejects.toThrow(/chỉ hỗ trợ/)
})
