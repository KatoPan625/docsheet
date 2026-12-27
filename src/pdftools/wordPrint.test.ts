// @vitest-environment happy-dom
import JSZip from 'jszip'
import { Window } from 'happy-dom'
import { expect, it, vi } from 'vitest'
import { itemsToDocx } from '../docx/writeDocx'
import { filterLinks, pageLayout, prepareTables, printWord, releaseTallGroups, renderWord } from './wordPrint'

function xml(content: string) {
  return new DOMParser().parseFromString('<w:sectPr xmlns:w="urn:word">' + content + '</w:sectPr>', 'application/xml')
}

it('renders Normal over run defaults and keeps only explicit page breaks', async () => {
  const zip = new JSZip()
  const ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  zip.file('_rels/.rels', `<Relationships><Relationship Id="r0" Type="${ns}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<Relationships><Relationship Id="r1" Type="${ns}/styles" Target="styles.xml"/></Relationships>`)
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  // happy-dom retains prefixes in Attr.localName, so use local attribute names here.
  zip.file('word/styles.xml', `<w:styles xmlns:w="${word}">
    <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts ascii="Cambria"/><w:sz val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
    <w:style type="paragraph" default="1" styleId="Normal">
      <w:rPr><w:rFonts ascii="Times New Roman"/><w:sz val="26"/></w:rPr>
      <w:pPr><w:spacing line="240" lineRule="auto"/></w:pPr>
    </w:style></w:styles>`)
  zip.file('word/document.xml', `<w:document xmlns:w="${word}"><w:body>
    <w:p><w:r><w:t>A</w:t><w:lastRenderedPageBreak/><w:t>B</w:t><w:br type="page"/><w:t>C</w:t></w:r></w:p>
    <w:p/><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>D</w:t></w:r></w:p>
    <w:p/><w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p><w:p/>
    <w:sectPr/></w:body></w:document>`)
  const file = new File([await zip.generateAsync({ type: 'arraybuffer' })], 'test.docx')
  const frame = document.createElement('iframe')
  const win = new Window()
  Object.defineProperty(frame, 'contentDocument', { value: win.document })
  try {
    await renderWord(file, frame, new AbortController().signal)
    const doc = frame.contentDocument!
    expect(Array.from(doc.querySelectorAll('section'), s => s.textContent)).toEqual(['AB', 'C', 'D', ''])
    const paragraphs = win.document.querySelectorAll('article > p')
    expect(Array.from(doc.querySelectorAll('.word-trailing-empty'))).toEqual([paragraphs[paragraphs.length - 1]])
    expect(win.getComputedStyle(paragraphs[paragraphs.length - 1]).display).not.toBe('none')
    expect(doc.head.textContent).toContain('font-size: 13.00pt')
    expect(doc.documentElement.style.fontFamily).toContain('Times New Roman')
    expect(doc.head.textContent).toContain('line-height: normal')
    expect(doc.head.querySelector('meta')?.content).toContain("default-src 'none'")
  } finally {
    await win.happyDOM.close()
  }
})

it.each(['original', 'custom'])('prints borders and empty lines in an itemsToDocx table (%s)', async mode => {
  const blob = await itemsToDocx([{ kind: 't', rows: [['A', '']], spanRows: new Set(), headerCount: 0 }])
  let data = await blob.arrayBuffer()
  if (mode === 'custom') {
    const zip = await JSZip.loadAsync(data)
    const body = await zip.file('word/document.xml')!.async('string')
    zip.file('word/document.xml', body
      .replace('</w:tcPr>', '<w:tcBorders><w:left w:val="nil"/><w:right w:val="none"/>' +
        '<w:bottom w:val="single" w:color="112233"/></w:tcBorders></w:tcPr>')
      .replace('<w:p/>', '<w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr></w:p><w:p><w:r><w:t/></w:r></w:p>'))
    const styles = await zip.file('word/styles.xml')!.async('string')
    zip.file('word/styles.xml', styles.replace('<w:rPr>',
      '<w:pPr><w:pBdr><w:bottom w:val="double"/></w:pBdr></w:pPr><w:rPr>'))
    data = await zip.generateAsync({ type: 'arraybuffer' })
  }
  const file = new File([data], 'table.docx')
  const frame = document.createElement('iframe')
  const win = new Window({ settings: { device: { mediaType: 'print' } } })
  Object.defineProperty(frame, 'contentDocument', { value: win.document })
  // Match browser namespace handling for attributes parsed by happy-dom.
  const localName = vi.spyOn(Attr.prototype, 'localName', 'get').mockImplementation(function (this: Attr) {
    return this.name.replace(/^w:/, '')
  })
  try {
    await renderWord(file, frame, new AbortController().signal)
    const doc = frame.contentDocument!
    const cells = doc.querySelectorAll('td')
    expect(cells).toHaveLength(2)
    for (const cell of cells) expect(cell.style.borderTop).toMatch(/0?\.5(?:0)?pt solid black/)
    expect(cells[0].querySelector('p')!.style.minHeight).toBe('')
    expect(cells[1].querySelector('p')!.style.minHeight).toBe('1lh')
    const empty = doc.querySelector<HTMLElement>('article > p')!
    const trailing = win.document.querySelectorAll('article > p')
    expect(trailing).toHaveLength(mode === 'custom' ? 2 : 1)
    for (const p of trailing) expect(win.getComputedStyle(p).display).toBe('none')
    expect(win.getComputedStyle(win.document.querySelectorAll('td p')[1]).display).not.toBe('none')
    if (mode === 'custom') {
      expect(empty.style.fontSize).toBe('18pt')
      expect(doc.head.textContent).toContain('border-bottom: 0.50pt double black')
      expect(cells[0].style.borderBottom).toContain('0.5pt solid #112233')
      expect(cells[0].style.borderLeftStyle).toBe('none')
      expect(cells[0].style.borderRightStyle).toBe('none')
    }
  } finally {
    localName.mockRestore()
    await win.happyDOM.close()
  }
})

it('uses section dimensions and margins in twips for named pages', () => {
  const section = xml('<w:pgSz w:orient="landscape" w:w="16838" w:h="11906"/>' +
    '<w:pgMar w:top="1440" w:right="1134" w:bottom="1440" w:left="1701"/>')
  expect(pageLayout(section.documentElement, 2).rule).toBe(
    '@page word2 { size: 841.9pt 595.3pt; margin: 72pt 56.7pt 72.55pt 85.05pt;', // 451.3pt is 601.73px: the rest goes to the bottom margin
  )
})

it('keeps only safe link targets', () => {
  const root = document.createElement('div')
  for (const href of ['https://example.org', 'HTTP://example.org', 'mailto:a@example.org', '#part', 'javaScript:alert(1)', 'data:text/html,x', '//bad', 'file:///x']) {
    const link = document.createElement('a')
    link.setAttribute('href', href)
    root.append(link)
  }
  filterLinks(root)
  expect(Array.from(root.querySelectorAll('a[href]'), a => a.getAttribute('href'))).toEqual([
    'https://example.org', 'HTTP://example.org', 'mailto:a@example.org', '#part',
  ])
})

it('repeats heading rows and allows splitting unless explicitly forbidden', () => {
  const root = document.createElement('div')
  root.innerHTML = '<article><table><tbody><tr><td>A</td></tr><tr></tr><tr></tr></tbody></table></article>'
  prepareTables(root, xml('<w:tr><w:trPr><w:tblHeader/></w:trPr></w:tr>' +
    '<w:tr><w:trPr><w:cantSplit/></w:trPr></w:tr><w:tr><w:trPr><w:cantSplit w:val="0"/></w:trPr></w:tr>'))
  expect(root.querySelector('thead tr')?.textContent).toBe('A')
  expect(Array.from(root.querySelectorAll<HTMLTableRowElement>('tbody tr'), row => row.style.breakInside)).toEqual(['avoid', ''])
})

it('moves only what fits beside the last row into the table', () => {
  const root = document.createElement('div')
  const rows = (n: number, cell = '') => ('<tr>' + cell + '<td></td></tr>').repeat(n)
  const html = (after: string) => '<article><table style="width: 400pt"><tr><td rowspan="5"></td><td></td></tr>' + rows(4) + '<tr><td></td><td></td></tr></table>' + after + '</article>'
  root.innerHTML = html('<p style="break-after: avoid"></p><table class="sign" style="width: 400pt"><tr><td>Ký</td></tr></table><p class="after"></p>')
  const tr = (props: string, keep = '') => `<w:tr><w:trPr>${props}</w:trPr><w:tc><w:p><w:pPr>${keep}</w:pPr></w:p></w:tc></w:tr>`
  const source = xml(tr('<w:cantSplit/>').repeat(5) + tr('<w:cantSplit/>', '<w:keepNext/>') + tr('<w:cantSplit/>'))
  prepareTables(root, source)
  const table = root.querySelector('table')!
  const main = Array.from(table.rows).filter(row => row.closest('table') === table)
  expect(main.map(row => row.style.breakInside)).toEqual(Array(7).fill('avoid'))
  expect(main.at(-1)!.querySelector('.sign')?.textContent).toBe('Ký')
  expect(main.at(-1)!.cells[0].colSpan).toBe(2)
  expect(table.nextElementSibling?.className).toBe('after')

  // Only a group taller than the page may break.
  const group = table.querySelector<HTMLTableCellElement>('td[rowspan]')!
  Object.defineProperty(group, 'offsetHeight', { value: 700 })
  releaseTallGroups(root, 700)
  expect(main[0].style.breakInside).toBe('avoid')
  releaseTallGroups(root, 699)
  expect(main.map(row => row.style.breakInside)).toEqual([...Array(5).fill('auto'), 'avoid', 'avoid'])

  root.innerHTML = html('<p>Đoạn văn</p>')
  prepareTables(root, source)
  expect(root.querySelector('article > p')?.textContent).toBe('Đoạn văn')
})

it.each([['a.doc', 'lưu thành .docx'], ['a.pdf', 'chọn một file'], ['bad.docx', 'mật khẩu']])(
  'reports a readable error for %s', async (name, message) => {
    const file = new File(['broken'], name)
    await expect(renderWord(file, document.createElement('iframe'), new AbortController().signal)).rejects.toThrow(message)
  },
)

it('restores the tab title after printing', () => {
  const win = Object.assign(new EventTarget(), { document: { title: '' }, print: vi.fn() })
  const before = document.title
  printWord({ contentWindow: win } as unknown as HTMLIFrameElement, 'Mẫu.docx')
  expect(win.print).toHaveBeenCalledOnce()
  expect([document.title, win.document.title]).toEqual(['Mẫu', 'Mẫu'])
  win.dispatchEvent(new Event('afterprint'))
  expect(document.title).toBe(before)
})
