// @vitest-environment happy-dom
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { buildSections, parseDocx, parseDocumentXml, reportInfoFromLines, sheetNames } from './parseDocx'

it('aligns OCR metadata when a text table continues on a scanned page', () => {
  const cell = { conf: 72, src: [{ page: 1, x: 10, y: 20, w: 50, h: 15 }] }
  const [section] = buildSections([
    { kind: 'p', text: 'Mẫu' },
    { kind: 't', rows: [['STT', 'Mã'], ['1', 'A']], spanRows: new Set() },
    { kind: 'p', text: '' },
    { kind: 't', rows: [['2', 'B']], spanRows: new Set(), confs: [[undefined, cell]] },
  ])
  expect(section.title).toBe('Mẫu')
  expect(section.confs?.[0][2][1]).toEqual(cell)
})

describe('rows above the first merged section row', () => {
  const H = ['STT', 'Số thụ lý']
  const cell = (conf: number) => ({ conf, src: [{ page: 1, x: 10, y: 20, w: 50, h: 15 }] })

  it('stay in the section above instead of repeating in every section below', () => {
    const rows = [H, ['1', '12/2026/TLST-HS'], ['II. DÂN SỰ', ''], ['2', '13/2026/TLST-DS'], ['III. HÀNH CHÍNH', ''], ['3', '14/2026/TLST-HC']]
    const s = buildSections([
      { kind: 'h', h: { level: 1, title: 'I. Hình sự' } },
      { kind: 't', rows, spanRows: new Set([2, 4]), confs: rows.map((_, i) => [undefined, cell(i)]) },
    ])
    expect(s.map((x) => [x.title, x.tables])).toEqual([
      ['I. Hình sự', [[H, rows[1]]]],
      ['II. DÂN SỰ', [[H, rows[3]]]],
      ['III. HÀNH CHÍNH', [[H, rows[5]]]],
    ])
    expect(s.map((x) => x.confs?.[0].map((r) => r[1]?.conf))).toEqual([[0, 1], [0, 3], [0, 5]])
  })

  it('are kept when the table comes before the first heading', () => {
    const s = buildSections([
      { kind: 'p', text: 'Danh sách án' },
      { kind: 't', rows: [H, ['1', '12/2026/TLST-HS'], ['II. DÂN SỰ', ''], ['2', '13/2026/TLST-DS']], spanRows: new Set([2]) },
      { kind: 'h', h: { level: 1, title: 'III. Khác' } },
    ])
    expect(s.map((x) => [x.title, x.tables[0].slice(1)])).toEqual([
      ['Danh sách án', [['1', '12/2026/TLST-HS']]],
      ['II. DÂN SỰ', [['2', '13/2026/TLST-DS']]],
    ])
  })

  it('continue the previous table, whose header is reused, when a table is split across pages', () => {
    const s = buildSections([
      { kind: 't', rows: [H, ['I. HÌNH SỰ', ''], ['1', '12/2026/TLST-HS']], spanRows: new Set([1]) },
      { kind: 't', rows: [['2', '15/2026/TLST-HS'], ['II. DÂN SỰ', ''], ['3', '13/2026/TLST-DS']], spanRows: new Set([1]) },
    ])
    expect(s.map((x) => [x.title, x.tables])).toEqual([
      ['I. HÌNH SỰ', [[H, ['1', '12/2026/TLST-HS'], ['2', '15/2026/TLST-HS']]]],
      ['II. DÂN SỰ', [[H, ['3', '13/2026/TLST-DS']]]],
    ])
  })

  it('keep a column-number row in the repeated header', () => {
    const rows = [H, ['1', '2'], ['I. HÌNH SỰ', ''], ['1', '12/2026/TLST-HS']]
    const s = buildSections([{ kind: 't', rows, spanRows: new Set([2]) }])
    expect(s.map((x) => x.tables)).toEqual([[[H, ['1', '2'], ['1', '12/2026/TLST-HS']]]])
  })
})

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const doc = (body: string) => `<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`
const p = (t: string, bold = false) =>
  `<w:p><w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${t}</w:t></w:r></w:p>`
const tc = (t: string, pr = '') => `<w:tc>${pr ? `<w:tcPr>${pr}</w:tcPr>` : ''}${p(t)}</w:tc>`
const tr = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
const tbl = (cols: number, ...rows: string[]) =>
  `<w:tbl><w:tblGrid>${'<w:gridCol/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`

describe('parseDocumentXml', () => {
  it('splits by roman heading paragraphs above tables', () => {
    const xml = doc(
      p('BÁO CÁO') +
        p('I. Hình sự') +
        tbl(2, tr(tc('Công việc'), tc('Thẩm phán')), tr(tc('Vụ 1'), tc('Nguyễn Văn A'))) +
        tbl(2, tr(tc('Công việc'), tc('Thẩm phán')), tr(tc('Vụ 2'), tc('Trần B'))) +
        p('II. Hành chính') +
        tbl(2, tr(tc('Công việc'), tc('Thẩm phán')), tr(tc('Vụ 3'), tc('Lê C'))),
    )
    const s = parseDocumentXml(xml)
    expect(s.map((x) => x.title)).toEqual(['I. Hình sự', 'II. Hành chính'])
    expect(s[0].tables).toHaveLength(2)
    expect(s[1].tables[0]).toEqual([
      ['Công việc', 'Thẩm phán'],
      ['Vụ 3', 'Lê C'],
    ])
  })

  it('splits one big table at merged section rows and repeats header', () => {
    const span = '<w:gridSpan w:val="3"/>'
    const xml = doc(
      tbl(
        3,
        tr(tc('STT'), tc('Họ tên'), tc('Ghi chú')),
        tr(tc('I. HÌNH SỰ', span)),
        tr(tc('1'), tc('An'), tc('x', '<w:vMerge w:val="restart"/>')),
        tr(tc('2'), tc('Bình'), tc('', '<w:vMerge/>')),
        tr(tc('II. HÀNH CHÍNH', span)),
        tr(tc('1'), tc('Cường', '<w:gridSpan w:val="2"/>')),
      ),
    )
    const s = parseDocumentXml(xml)
    expect(s.map((x) => x.title)).toEqual(['I. HÌNH SỰ', 'II. HÀNH CHÍNH'])
    expect(s[0].tables[0]).toEqual([
      ['STT', 'Họ tên', 'Ghi chú'],
      ['1', 'An', 'x'],
      ['2', 'Bình', 'x'], // vMerge continue copies value above
    ])
    expect(s[1].tables[0][1]).toEqual(['1', 'Cường', ''])
  })

  it("accepts an XML declaration with single quotes (version='1.0')", () => {
    const xml = doc(p('I. A') + tbl(1, tr(tc('x')), tr(tc('y')))).replace(
      '<?xml version="1.0"?>',
      "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>\n",
    )
    expect(parseDocumentXml(xml)[0].tables[0]).toEqual([['x'], ['y']])
  })

  it('uses preceding paragraph when no headings exist', () => {
    const s = parseDocumentXml(doc(p('Danh sách cán bộ') + tbl(1, tr(tc('Tên')), tr(tc('An')))))
    expect(s[0].title).toBe('Danh sách cán bộ')
  })

  it('report layout: auto-numbered sub-items own the tables, page-split tables join, 1-row tables dropped', () => {
    const numbered = (t: string) =>
      `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${t}</w:t></w:r></w:p>`
    const H = tr(tc('STT'), tc('Vụ'), tc('THẨM PHÁN', '<w:vMerge w:val="restart"/>'))
    const H2 = tr(tc('', '<w:vMerge/>'), tc('', '<w:vMerge/>'), tc('', '<w:vMerge/>')) // 2nd line of merged header
    const xml = doc(
      tbl(2, tr(tc('TÒA ÁN'), tc('CỘNG HÒA')), tr(tc(''), tc('TP. HCM'))) + // 2-row letterhead
        p('I. VỤ, VIỆC CHƯA GIẢI QUYẾT', true) +
        numbered('Danh sách hồ sơ giải quyết dứt điểm trước 15/12/2026:') +
        tbl(3, H, H2, tr(tc('1'), tc('a'), tc('X')), tr(tc('2'), tc('b'), tc('X'))) +
        tbl(3, tr(tc('3'), tc('c'), tc('X'))) + // continues on next page
        p('Tổng cộng: 03 vụ việc') +
        numbered('Danh sách hồ sơ không giải quyết dứt điểm trước 15/12/2026:') +
        tbl(3, H, tr(tc('1'), tc('d'), tc('Y'))) +
        p('II. TẠM ĐÌNH CHỈ', true) +
        numbered('Danh sách hồ sơ tạm đình chỉ giải quyết dứt điểm: Không có.') + // no table, still a sheet
        p('III. KHÓ KHĂN', true) +
        numbered('Thuế chậm trả lời.') + // stray bold numbered line, not a list
        p('Không có') +
        tbl(2, tr(tc('XÁC NHẬN'), tc('THẨM PHÁN'))), // signature
    )
    const s = parseDocumentXml(xml)
    expect(s.map((x) => x.title)).toEqual([
      'Danh sách hồ sơ giải quyết dứt điểm trước 15/12/2026',
      'Danh sách hồ sơ không giải quyết dứt điểm trước 15/12/2026',
      'Danh sách hồ sơ tạm đình chỉ giải quyết dứt điểm: Không có.',
    ])
    expect(s[2].tables).toEqual([])
    expect(s[0].tables).toHaveLength(1)
    expect(s[0].tables[0].map((r) => r[1])).toEqual(['Vụ', 'a', 'b', 'c'])
  })
})

it('parseDocx reads a real zip', async () => {
  const zip = new JSZip()
  zip.file('word/document.xml', doc(p('I. Dân sự') + tbl(1, tr(tc('A')), tr(tc('B')))))
  const s = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
  expect(s[0].tables[0]).toEqual([['A'], ['B']])
})

it('sheetNames strips multi-level numbering ("1.1.", "2.2.")', () => {
  expect(sheetNames(['1.1. Các vụ án vướng mắc', '2.2. Án tạm đình chỉ'])).toEqual(['1. Các vụ án vướng mắc', '2. Án tạm đình chỉ'])
})

it('sheetNames numbers sheets, strips numbering/illegal chars', () => {
  expect(sheetNames(['I. Hình sự', 'II. Hành chính', 'III: a/b'])).toEqual(['1. Hình sự', '2. Hành chính', '3. A b'])
})

it('sheetNames drops the shared prefix and fits Excel 31 chars at a word boundary', () => {
  const t = [
    'Danh sách hồ sơ giải quyết dứt điểm trước 15/12/2026',
    'Danh sách hồ sơ không giải quyết dứt điểm trước 15/12/2026',
    'Danh sách hồ sơ tạm đình chỉ giải quyết dứt điểm trước 15/12/2026',
    'Danh sách hồ sơ tạm đình chỉ không giải quyết dứt điểm trước 15/12/2026',
  ]
  expect(sheetNames(t)).toEqual([
    '1. Giải quyết dứt điểm',
    '2. Không giải quyết dứt điểm',
    '3. Tạm đình chỉ giải quyết dứt',
    '4. Tạm đình chỉ không giải',
  ])
  expect(sheetNames(t, 100)[3]).toBe('4. ' + t[3])
})

it('reads the judge line when OCR drops diacritics from the labels', () => {
  expect(reportInfoFromLines(['Họ và tên Thâm phán: Phan Văn Bình   Đơn vi (1): TAND KV10.'])).toEqual({
    judge: 'Phan Văn Bình',
    unit: 'TAND KV10',
  })
  expect(reportInfoFromLines(['Họ và tên Thẩm phán: TRẦN VĂN BÌNH'])).toEqual({ judge: 'Trần Văn Bình', unit: undefined })
})
