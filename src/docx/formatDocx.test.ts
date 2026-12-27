// @vitest-environment happy-dom
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { formatDocx } from './formatDocx'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const p = (text: string, pPr = '', rPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`

async function docx(body: string, extra: Record<string, string> = {}) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`)
  for (const [name, text] of Object.entries(extra)) zip.file(name, text)
  return zip.generateAsync({ type: 'uint8array' })
}

async function format(body: string, extra?: Record<string, string>) {
  const { blob, notes } = await formatDocx(await docx(body, extra))
  const zip = await JSZip.loadAsync(await blob.arrayBuffer())
  const xml = await zip.file('word/document.xml')!.async('string')
  const doc = new DOMParser().parseFromString(xml.replace(/^<\?xml[^>]*\?>/, ''), 'application/xml')
  const find = (text: string) => Array.from(doc.getElementsByTagName('w:p')).find((el) => el.textContent!.includes(text))!
  const get = (el: Element, tag: string, attr = 'val') => el.getElementsByTagName('w:' + tag)[0]?.getAttribute('w:' + attr)
  return { doc, zip, notes, find, get, text: doc.documentElement.textContent!.replace(/\s/g, '') }
}

describe('formatDocx', () => {
  it('sets body text to the standard and keeps every word', async () => {
    const { find, get, text, doc } = await format(
      p('      Ông Trần Văn Mẫu trình bày như sau.', '<w:spacing w:line="480" w:lineRule="auto"/><w:jc w:val="left"/>', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="22"/>') +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>')
    const body = find('Trần Văn Mẫu')
    expect(text).toBe('ÔngTrầnVănMẫutrìnhbàynhưsau.')
    expect(body.textContent).toBe('Ông Trần Văn Mẫu trình bày như sau.') // typed spaces became a real indent
    expect(get(body, 'jc')).toBe('both')
    expect(get(body, 'ind', 'firstLine')).toBe('720')
    expect([get(body, 'spacing', 'after'), get(body, 'spacing', 'line')]).toEqual(['120', '360'])
    const run = body.getElementsByTagName('w:r')[0]
    expect([get(run, 'rFonts', 'ascii'), get(run, 'color'), get(run, 'sz')]).toEqual(['Times New Roman', '000000', '28'])
    expect(run.getElementsByTagName('w:b')).toHaveLength(1)
    // Word needs the schema order
    expect(Array.from(run.children[0].children, (c) => c.localName)).toEqual(['rFonts', 'b', 'color', 'sz', 'szCs'])
    const page = doc.documentElement
    expect([get(page, 'pgSz', 'w'), get(page, 'pgSz', 'h')]).toEqual(['11906', '16838'])
    expect(['top', 'right', 'bottom', 'left'].map((side) => get(page, 'pgMar', side))).toEqual(['1134', '850', '1134', '1701'])
  })

  it('formats headings and legal grounds, but not an opening line that mentions a date', async () => {
    const { find, get } = await format(
      p('QUYẾT ĐỊNH') + p('Căn cứ Luật Mẫu;') + p('Chương I') + p('QUY ĐỊNH CHUNG') + p('Điều 1. Phạm vi') +
      p('Hôm nay, ngày 05 tháng 01 năm 2026') + p('Căn cứ lời khai;') + p('Tỉnh Mẫu, ngày 05 tháng 01 năm 2026'))
    for (const t of ['QUYẾT ĐỊNH', 'Chương I', 'QUY ĐỊNH CHUNG']) expect([t, get(find(t), 'jc')]).toEqual([t, 'center'])
    expect(find('Luật Mẫu').getElementsByTagName('w:i')).toHaveLength(1)
    expect(find('lời khai').getElementsByTagName('w:i')).toHaveLength(0)
    expect(find('Điều 1').getElementsByTagName('w:b')).toHaveLength(1)
    expect(get(find('Hôm nay'), 'jc')).toBe('both')
    expect(get(find('Tỉnh Mẫu'), 'jc')).toBe('right')
  })

  it('leaves text placed by tabs, and the font size of a data table', async () => {
    const { find, get } = await format(
      `<w:p><w:r><w:t>THƯ KÝ</w:t><w:tab/><w:t>THẨM PHÁN</w:t></w:r></w:p>
       <w:tbl><w:tblGrid><w:gridCol w:w="20000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="20000" w:type="dxa"/></w:tcPr>${p('Số liệu', '', '<w:sz w:val="18"/>')}</w:tc></w:tr></w:tbl>`)
    expect(find('THƯ KÝ').getElementsByTagName('w:tab')).toHaveLength(1)
    expect(find('THƯ KÝ').getElementsByTagName('w:jc')).toHaveLength(0)
    expect(get(find('Số liệu').getElementsByTagName('w:r')[0], 'sz')).toBe('18')
  })

  it('formats the letterhead and the signature tables', async () => {
    const cell = (body: string) => `<w:tc><w:tcPr><w:tcW w:w="4600" w:type="dxa"/></w:tcPr>${body}</w:tc>`
    const table = (a: string, b: string) => `<w:tbl><w:tblGrid><w:gridCol w:w="4600"/><w:gridCol w:w="4600"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`
    const { find, get, doc } = await format(
      table(p('TÒA ÁN MẪU') + p('Số: 05/BC-TAM'), p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM') + p('Độc lập - Tự do - Hạnh phúc')) + p('Nội dung.') +
      table(p('Nơi nhận:') + p('- Lưu: VT.'), p('CHÁNH ÁN') + p('Nguyễn Văn Mẫu')))
    const size = (t: string) => get(find(t).getElementsByTagName('w:r')[0], 'sz')
    expect(['CỘNG HÒA', 'Độc lập', 'Số:', 'Nơi nhận', 'Lưu', 'CHÁNH ÁN'].map(size)).toEqual(['24', '26', '26', '24', '22', '28'])
    expect(Number(get(doc.documentElement, 'gridCol', 'w'))).toBeLessThan(4600) // room for the national title on one line
    for (const t of ['TÒA ÁN', 'CỘNG HÒA', 'CHÁNH ÁN', 'Nguyễn Văn Mẫu']) expect([t, get(find(t), 'jc')]).toEqual([t, 'center'])
    expect(find('Nguyễn Văn Mẫu').getElementsByTagName('w:b')).toHaveLength(1)
    expect(find('TÒA ÁN').getElementsByTagName('w:b')).toHaveLength(0) // the higher office is not bold: left as typed
    expect(doc.getElementsByTagName('w:cantSplit')).toHaveLength(1)

    const share = (w: number, body: string) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/></w:tcPr>${body}</w:tc>`
    const wide = await format(`<w:tbl><w:tblGrid><w:gridCol w:w="3700"/><w:gridCol w:w="5600"/></w:tblGrid><w:tr>${share(2000, p('TÒA ÁN MẪU'))}${share(3000, p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'))}</w:tr></w:tbl>`)
    expect(Array.from(wide.doc.getElementsByTagName('w:tcW'), (el) => el.getAttribute('w:w'))).toEqual(['2000', '3000'])

    // the title block typed as one paragraph with line breaks, in two equal halves
    const half = (body: string) => `<w:tc><w:tcPr><w:tcW w:w="4536" w:type="dxa"/></w:tcPr>${body}</w:tc>`
    const broken = await format(`<w:tbl><w:tblGrid><w:gridCol w:w="4032"/><w:gridCol w:w="5040"/></w:tblGrid><w:tr>${half(p('TÒA ÁN MẪU'))}${half(p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</w:t><w:br/><w:t>Độc lập - Tự do - Hạnh phúc'))}</w:tr></w:tbl>`)
    expect(Array.from(broken.doc.getElementsByTagName('w:tcW'), (el) => el.getAttribute('w:w'))).toEqual(['3629', '5443'])
    expect(broken.find('CỘNG HÒA').getElementsByTagName('w:b')).toHaveLength(1)

    // a table narrower than the page: 60% would leave "NAM" alone on a second line in Word
    const narrow = await format(`<w:tbl><w:tblGrid><w:gridCol w:w="4320"/><w:gridCol w:w="4320"/></w:tblGrid><w:tr>${half(p('TÒA ÁN MẪU'))}${half(p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'))}</w:tr></w:tbl>`)
    const [left, right] = Array.from(narrow.doc.getElementsByTagName('w:tcW'), (el) => Number(el.getAttribute('w:w')))
    expect(left + right).toBe(8640)
    expect(right).toBeGreaterThanOrEqual(5031 + 216)

    // in a narrow column both lines shrink together; the motto stays one size larger
    const upper = await format(`<w:tbl><w:tblGrid><w:gridCol w:w="4320"/><w:gridCol w:w="4320"/></w:tblGrid><w:tr>${half(p('TÒA ÁN MẪU'))}${half(p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</w:t></w:r><w:r><w:br/><w:t>Độc lập - Tự do - Hạnh phúc', '', '<w:sz w:val="28"/>'))}</w:tr></w:tbl>`)
    expect(Array.from(upper.find('CỘNG HÒA').getElementsByTagName('w:r'), (r) => upper.get(r, 'sz'))).toEqual(['24', '26'])

    // typed without a table
    const plainText = await format(p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</w:t><w:br/><w:t>Độc lập - Tự do - Hạnh phúc') + p('Nội dung.'))
    const title = plainText.find('CỘNG HÒA')
    expect([plainText.get(title, 'jc'), title.getElementsByTagName('w:b').length]).toEqual(['center', 1])
  })

  it('fits a table that is wider than the page', async () => {
    const { doc, get, notes } = await format(`<w:tbl><w:tblGrid><w:gridCol w:w="20000"/></w:tblGrid><w:tr><w:tc>${p('a')}</w:tc></w:tr></w:tbl>`)
    expect(Number(get(doc.documentElement, 'gridCol', 'w'))).toBe(11906 - 1701 - 850)
    expect(notes[0]).toContain('1 bảng')
  })

  it('numbers pages in the top margin except the first, unless the file has its own header', async () => {
    const { doc, zip } = await format(p('a'))
    expect(await zip.file('word/docsheet-page.xml')!.async('string')).toContain(' PAGE ')
    expect(doc.getElementsByTagName('w:titlePg')).toHaveLength(1)
    const withFooter = (text: string) => format(
      p('a') + '<w:sectPr xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:footerReference w:type="default" r:id="rId9"/></w:sectPr>',
      {
        'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Target="footer1.xml"/></Relationships>',
        'word/footer1.xml': `<w:ftr xmlns:w="${W}">${p(text)}</w:ftr>`,
      })
    const number = await withFooter('2') // only a page number: moved from the foot to the head
    expect(number.zip.file('word/docsheet-page.xml')).not.toBeNull()
    expect(number.doc.getElementsByTagName('w:footerReference')).toHaveLength(0)
    const own = await withFooter('Tòa án Mẫu')
    expect(own.zip.file('word/docsheet-page.xml')).toBeNull()
    expect(own.doc.getElementsByTagName('w:footerReference')).toHaveLength(1)
    expect(own.notes[0]).toContain('chân trang')
  })

  it('refuses old Vietnamese fonts, signed files and broken files', async () => {
    await expect(docx(p('Tßa ¸n', '', '<w:rFonts w:ascii=".VnTime" w:hAnsi=".VnTime"/>')).then(formatDocx)).rejects.toThrow('font cũ')
    await expect(docx(p('a'), { '_xmlsignatures/sig1.xml': '<a/>' }).then(formatDocx)).rejects.toThrow('ký số')
    await expect(formatDocx(new Uint8Array([1, 2]))).rejects.toThrow('Không đọc được')
  })
})
