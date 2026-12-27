// @vitest-environment happy-dom
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { type Item, buildSections, judgeOf, parseDocx, parseDocumentXml, reportInfoFromLines, sheetNames } from './parseDocx'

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
  it('does not repeat unnumbered cases from a previous table as headers', () => {
    const sections = buildSections([
      { kind: 't', rows: [H, ['', '916/ZZ']], spanRows: new Set() },
      { kind: 't', rows: [['II. HAI', ''], ['2', '917/ZZ']], spanRows: new Set([0]) },
    ])
    expect(sections[1].tables).toEqual([[H, ['2', '917/ZZ']]])
  })

  it('keeps unnumbered data below STT when no numbered row disambiguates the header', () => {
    const rows = [['I. MỘT', ''], H, ['', '918/ZZ']]
    expect(buildSections([{ kind: 't', rows, spanRows: new Set([0]) }])[0]?.tables).toEqual([rows.slice(1)])
  })

  it('applies a pending header to cases both before and after the next title', () => {
    const sections = buildSections([
      { kind: 't', rows: [H, ['I. MỘT', '']], spanRows: new Set([1]) },
      { kind: 't', rows: [['1', '919/ZZ'], ['II. HAI', ''], ['2', '920/ZZ']], spanRows: new Set([1]) },
    ])
    expect(sections.map(s => s.tables)).toEqual([[[H, ['1', '919/ZZ']]], [[H, ['2', '920/ZZ']]]])
  })

  it('keeps a single shared header after the first title before any paragraph heading', () => {
    const rows = [['I. MỘT', ''], H, ['1', '911/ZZ'], ['II. HAI', ''], ['2', '912/ZZ']]
    const sections = buildSections([
      { kind: 't', rows, spanRows: new Set([3, 0]) },
      { kind: 'h', h: { title: 'III. Khác', level: 1 } },
    ])
    expect(sections.map(s => s.tables)).toEqual([[[H, rows[2]]], [[H, rows[4]]]])
  })

  it('preserves a one-line header across a page ending at a title', () => {
    const sections = buildSections([
      { kind: 't', rows: [H, ['I. MỘT', '']], spanRows: new Set([1]) },
      { kind: 't', rows: [['1', '913/ZZ']], spanRows: new Set() },
    ])
    expect(sections.map(s => s.tables)).toEqual([[[H, ['1', '913/ZZ']]]])
  })
  const cell = (conf: number) => ({ conf, src: [{ page: 1, x: 10, y: 20, w: 50, h: 15 }] })

  it('shares a header below a section title, skipping empty sections and preserving OCR offsets', () => {
    const rows = [['I. MỘT', ''], H, ['', 'Ngày'], ['1', '2'], ['1', '901/ZZ'], ['II. HAI', ''], ['III. BA', ''], ['2', '902/ZZ']]
    const sections = buildSections([{ kind: 't', rows, spanRows: new Set([0, 5, 6]), confs: rows.map((_, i) => [cell(i)]) }])
    expect(sections.map(s => s.tables)).toEqual([[rows.slice(1, 5)], [[...rows.slice(1, 4), rows[7]]]])
    expect(sections.map(s => s.confs?.[0].map(r => r[0]?.conf))).toEqual([[1, 2, 3, 4], [1, 2, 3, 7]])
  })

  it('keeps a single case after consecutive titles without borrowing a different width', () => {
    const sections = buildSections([
      { kind: 't', rows: [[...H, 'Mã'], ['1', '903/ZZ', 'X']], spanRows: new Set() },
      { kind: 't', rows: [['I. MỘT', ''], ['II. HAI', ''], ['2', '904/ZZ']], spanRows: new Set([0, 1]) },
    ])
    expect(sections.map(s => s.tables[0].at(-1))).toEqual([['1', '903/ZZ', 'X'], ['2', '904/ZZ']])
  })

  it('does not emit a multi-line header alone when the last section continues on another page', () => {
    const rows = [H, ['1', '2'], ['I. MỘT', ''], ['II. HAI', '']]
    const sections = buildSections([
      { kind: 't', rows, spanRows: new Set([2, 3]) },
      { kind: 't', rows: [['1', '905/ZZ']], spanRows: new Set() },
    ])
    expect(sections.map(s => s.tables)).toEqual([[[H, ['1', '2'], ['1', '905/ZZ']]]])
  })

  it('does not append a continuation to the input and duplicate it on the next pass', () => {
    const rows = [H, ['1', '906/ZZ']]
    buildSections([
      { kind: 't', rows, spanRows: new Set() },
      { kind: 't', rows: [['2', '907/ZZ'], ['II. HAI', ''], ['3', '908/ZZ']], spanRows: new Set([1]) },
    ])
    expect(rows).toHaveLength(2)
  })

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

  it('are neither repeated nor lost when no table has a header', () => {
    const s = buildSections([
      { kind: 'p', text: 'Danh sách án' },
      { kind: 't', rows: [['1', '12/2026/TLST-HS'], ['II. DÂN SỰ', ''], ['2', '13/2026/TLST-DS']], spanRows: new Set([1]) },
    ])
    expect(s.map((x) => [x.title, x.tables])).toEqual([
      ['Danh sách án', [[['1', '12/2026/TLST-HS']]]],
      ['II. DÂN SỰ', [[['2', '13/2026/TLST-DS']]]],
    ])
  })

  it('reuse the previous header when the page breaks right before a section row', () => {
    const s = buildSections([
      { kind: 't', rows: [H, ['I. HÌNH SỰ', ''], ['1', '12/2026/TLST-HS']], spanRows: new Set([1]) },
      { kind: 't', rows: [['II. DÂN SỰ', ''], ['2', '13/2026/TLST-DS']], spanRows: new Set([0]) },
    ])
    expect(s[1]).toEqual({ title: 'II. DÂN SỰ', tables: [[H, ['2', '13/2026/TLST-DS']]] })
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

it('folds judge rows of one table into a column, across a page break and with OCR data', () => {
  const conf = (n: number) => ({ conf: n, src: [] })
  const sections = buildSections([
    { kind: 'p', text: 'Danh sách mẫu' },
    { kind: 't', spanRows: new Set([1, 3]), rows: [['STT', 'Tên'], ['THẨM PHÁN LÊ VĂN MẪU', ''], ['1', 'An'], ['THẨM PHÁN ĐỖ THỊ THỬ', ''], ['2', 'Bình']],
      confs: [[], [], [undefined, conf(90)], [], [undefined, conf(80)]] },
    { kind: 't', spanRows: new Set([1]), rows: [['3', 'Chi'], ['THÁM PHÁN VÕ GIẢ', ''], ['4', 'Dung']] },
  ])
  expect(sections.map(({ title, tables }) => ({ title, tables }))).toEqual([{ title: 'Danh sách mẫu', tables: [[
    ['STT', 'Tên', 'THẨM PHÁN'], ['1', 'An', 'Lê Văn Mẫu'], ['2', 'Bình', 'Đỗ Thị Thử'], ['3', 'Chi', 'Đỗ Thị Thử'], ['4', 'Dung', 'Võ Giả'],
  ]] }])
  expect(sections[0].confs![0].map((r) => r[1]?.conf)).toEqual([undefined, 90, 80, undefined, undefined])
})

describe('the judge of every case', () => {
  const H = ['STT', 'SỐ THỤ LÝ', 'ĐƯƠNG SỰ']
  const c = (stt: string, no = stt) => [stt, `${no}/2025/TLST-DS`, 'Đương sự ' + no]
  const row = (text: string) => [text, '', '']
  const p = (text: string) => ({ kind: 'p' as const, text })
  const t = (...rows: string[][]) => ({ kind: 't' as const, rows, spanRows: new Set(rows.flatMap((r, i) => (r[0] && !r[1] && !r[2] ? [i] : []))) })
  /** "number/judge" of every row that has a case number */
  const judges = (items: Parameters<typeof buildSections>[0]) => buildSections(items).flatMap((s) => s.tables.flatMap((rows) => {
    const col = rows[0].indexOf('THẨM PHÁN')
    return rows.filter((r) => /^\d+\/2025/.test(r[1])).map((r) => `${r[1].split('/')[0]}/${col < 0 ? '?' : r[col]}`)
  }))
  const [A, B] = ['THẨM PHÁN LÊ VĂN MẪU', 'THẨM PHÁN ĐỖ THỊ THỬ']
  const [a, b] = ['Lê Văn Mẫu', 'Đỗ Thị Thử']

  it.each<[string, Parameters<typeof buildSections>[0], string[]]>([
    ['paragraphs between tables', [p('Danh sách'), p(A), t(H, c('1')), p(B), p('Gồm 1 vụ:'), t(H, c('1', '2'))], [`1/${a}`, `2/${b}`]],
    ['mixed case and a count in brackets', [t(H, row(A), c('1'), row('Thẩm phán Đỗ Thị Thử (12 vụ)'), c('2'))], [`1/${a}`, `2/${b}`]],
    ['a case without STT right below the judge', [t(H, row(A), c('1'), row(B), ['', '13/2025/TLST-DS', 'X'], c('3'))], [`1/${a}`, `13/${b}`, `3/${b}`]],
    ['a judge without cases', [t(H, row(A), row(B), c('1'))], [`1/${b}`]],
    ['a page that repeats the header', [t(H, row(A), c('1')), t(H, c('2'), row(B)), t(H, c('3'))], [`1/${a}`, `2/${a}`, `3/${b}`]],
    ['a page that ends right after the header', [t(H, row(A)), t(c('1'), row(B), c('2'))], [`1/${a}`, `2/${b}`]],
    ['sections below each judge', [t(H, row(A), row('I. HÌNH SỰ'), c('1'), row('II. DÂN SỰ'), c('2'), row(B), row('I. HÌNH SỰ'), c('3'))], [`1/${a}`, `2/${a}`, `3/${b}`]],
    ['judges below each section', [t(H, row('I. HÌNH SỰ'), row(A), c('1'), row('II. DÂN SỰ'), c('2'), row(B), c('3'))], [`1/${a}`, '2/', `3/${b}`]],
    ['a second list with its own title', [t(H, row(A), c('1'), c('2')), p('DANH SÁCH KHÁC'), t(H, c('1', '9'))], [`1/${a}`, `2/${a}`, '9/?']],
    ['cases above the first judge', [t(H, c('1'), row(A), c('2'))], ['1/', `2/${a}`]],
  ])('%s', (_, items, expected) => expect(judges(items)).toEqual(expected))

  it('starts a new judge at a scanned title that is misspelt or cut by a false column line', () => {
    const table = t(H, row(A), c('1'), ['THẤM PHÁN ĐỖ THỊ T,', '', '.Ử'], c('2'), row('THẲẮM PHÁN VÕ GIẢ'), c('3'))
    expect(judges([{ ...table, confs: table.rows.map(() => []) }])).toEqual([`1/${a}`, '2/Đỗ Thị Tử', '3/Võ Giả'])
  })

  it('fills only the blanks of an existing column and ignores text that is not a name', () => {
    const own = [...H, 'Thẩm phán phụ trách']
    const [section] = buildSections([{ kind: 't', spanRows: new Set([1]), rows: [own, [A, '', '', ''], ['1', 'x', 'y', ''], ['2', 'x', 'y', 'Võ Giả']] }])
    expect(section.tables[0]).toEqual([own, ['1', 'x', 'y', a], ['2', 'x', 'y', 'Võ Giả']])
    expect([A, 'Thẩm phán: Lê Văn Mẫu', 'THẨM PHÁN', 'Thẩm phán đã nghỉ hưu', 'Thẩm phán được phân công'].map(judgeOf)).toEqual([a, a, undefined, undefined, undefined])
    expect([`${A}          —  27 hồ sơ tạm đình chỉ`, `${A}: 3 vụ`, `${A} - 5 án`].map(judgeOf)).toEqual([a, a, a])
    // one wrong letter in the label of a scan
    expect(['THẲẮM PHÁN LÊ VĂN MẪU', 'THẨM PHẢM LÊ VĂN MẪU', 'THÀNH PHẦN LÊ VĂN MẪU', 'Trần Văn Lê Mẫu'].map(judgeOf)).toEqual(['Lê Văn Mẫu', 'Lê Văn Mẫu', undefined, undefined])
  })
})

it('keeps every numbered list above the first heading, each in its own section', () => {
  const t = (...rows: string[][]) => ({ kind: 't' as const, rows, spanRows: new Set<number>() })
  const p = (text: string) => ({ kind: 'p' as const, text })
  const people = ['STT', 'Họ và tên']
  const sections = buildSections([
    t(['ĐƠN VỊ MẪU', 'CỘNG HÒA'], ['', 'TP. Mẫu']), // letterhead
    p('CƠ CẤU TỔ CHỨC'), p('Mỗi tổ chức ghi một dòng.'), t(['STT', 'Tên', 'Loại'], ['1', 'Tổ Mẫu', 'Tổ']),
    p('A. NGƯỜI GIỮ CHỨC VỤ'), t(people, ['1', 'Nguyễn Văn Mẫu']), p(''), t(['2', 'Trần Văn Mẫu']),
    p('B. NGƯỜI KHÁC'), t(people, ['1', 'Lê Văn Mẫu']),
    p('Danh sách khác'), t(people, ['1', 'Phạm Văn Mẫu']),
    p('E. MỘT NGƯỜI'), t(['1', 'Hồ Văn Mẫu']),
    p('D. KHÔNG CÓ DÒNG TIÊU ĐỀ'), t(['1', 'Đỗ Văn Mẫu'], ['2', 'Vũ Văn Mẫu']),
    p('B.1. Các bước'), t(['Bước', 'Công việc'], ['1', 'Soạn']),
    { kind: 'h', h: { level: 1, title: 'C. Thông tin thêm' } }, t(['Nội dung', 'Trả lời'], ['Sổ', 'Có']),
  ])
  expect(sections.map((s) => [s.title, s.tables.map((x) => x.length)])).toEqual([
    ['CƠ CẤU TỔ CHỨC', [2]], ['A. NGƯỜI GIỮ CHỨC VỤ', [3]], ['B. NGƯỜI KHÁC', [2]], ['Danh sách khác', [2]], ['E. MỘT NGƯỜI', [1]], ['D. KHÔNG CÓ DÒNG TIÊU ĐỀ', [2]], ['B.1. Các bước', [2]], ['C. Thông tin thêm', [2]],
  ])
  expect(sheetNames(sections.map((s) => s.title))).toEqual(['1. CƠ CẤU TỔ CHỨC', '2. NGƯỜI GIỮ CHỨC VỤ', '3. NGƯỜI KHÁC', '4. Danh sách khác', '5. MỘT NGƯỜI', '6. KHÔNG CÓ DÒNG TIÊU ĐỀ', '7. Các bước', '8. Thông tin thêm'])
})

it('names a scanned list by its title, not by the note under the title', () => {
  const cell = { conf: 90, src: [] }
  const rows = [['STT', 'Họ và tên', 'Chức vụ'], ['1', 'Nguyễn Văn Mẫu', 'Thư ký'], ['2', 'Trần Thị Mẫu', 'Thư ký']]
  const [section] = buildSections([
    { kind: 'p', text: 'B. NGƯỜI KHÔNG GIỮ CHỨC VỤ' },
    { kind: 'p', text: 'Mỗi người ghi một dòng, đơn vị thêm dòng theo số lượng thực tế.' },
    { kind: 't', rows, spanRows: new Set(), confs: rows.map((r) => r.map(() => cell)) },
  ])
  expect(section.title).toBe('B. NGƯỜI KHÔNG GIỮ CHỨC VỤ')
})

it('keeps a scanned list in one piece when the title of each page is misread in another way', () => {
  const page = (title: string, stt: string) => [
    { kind: 'p' as const, text: title },
    { kind: 't' as const, rows: [['STT', 'Tên'], [stt, 'Mẫu ' + stt]], confs: [[], [{ conf: 90, src: [] }, { conf: 90, src: [] }]], spanRows: new Set<number>() },
  ]
  const sections = buildSections([...page('DANH SÁCH CẦN PHỐI HỢP', '1'), ...page('DANH SÁCH CÂN PHÔI HỢP', '2'), ...page('DANH SÁCH CN PHÓI HỢP', '1')])
  expect(sections.map((s) => [s.title, s.tables.length])).toEqual([['DANH SÁCH CẦN PHỐI HỢP', 3]])
})

it('explains a damaged Word file in Vietnamese', async () => {
  for (const bytes of [new Uint8Array(0), new TextEncoder().encode('không phải Word')]) {
    await expect(parseDocx(bytes)).rejects.toThrow('Không đọc được file Word. File có thể bị hỏng')
  }
})

it('leaves out a letterhead, not a list that holds the same words', () => {
  const read = (rows: string[][]) => buildSections([{ kind: 'p', text: 'Mẫu' }, { kind: 't', rows, spanRows: new Set() }]).flatMap((s) => s.tables)
  for (const list of [
    [['Số thụ lý', 'Đương sự', 'Địa chỉ'], ['21/2026/TLST-DS', 'Mẫu', '1 Độc Lập - Hà Nội']],
    [['Tổ chức', 'Số người'], ['Đảng Cộng sản Việt Nam', '5']],
    [['Số thụ lý', 'Đương sự', 'Ghi chú'], ['21/2026/TLST-DS', 'Mẫu', 'Chưa ghi rõ họ tên']],
  ]) expect(read(list)).toEqual([list])
  expect(read([['TÒA ÁN MẪU', 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc'], ['Số: 01', 'Mẫu, ngày 01/01/2026']])).toEqual([])
  expect(read([['ĐẢNG BỘ MẪU\n*', 'ĐẢNG CỘNG SẢN VIỆT NAM'], ['Số: 01', '']])).toEqual([])
  expect(read([['Nơi nhận:', 'NGƯỜI LẬP'], ['- Như trên', '(Ký, ghi rõ họ tên)']])).toEqual([])
})

it('reads a text box once and leaves out text that was moved away', () => {
  const box = (text: string) => `<w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent>`
  const cell = (inner: string) => `<w:tc><w:p>${inner}</w:p></w:tc>`
  const t = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`
  const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:v"><w:body><w:tbl>
    <w:tr>${cell(t('STT'))}${cell(t('Tên'))}</w:tr>
    <w:tr>${cell(t('1'))}${cell(`<w:r><mc:AlternateContent><mc:Choice Requires="wps">${box('Mẫu')}</mc:Choice><mc:Fallback><v:shape>${box('Mẫu')}</v:shape></mc:Fallback></mc:AlternateContent></w:r>`)}</w:tr>
    <w:tr>${cell(t('2'))}${cell(`<w:moveFrom w:id="1">${t('Cũ')}</w:moveFrom><w:moveTo w:id="2">${t('Thử')}</w:moveTo>`)}</w:tr>
  </w:tbl></w:body></w:document>`
  expect(parseDocumentXml(xml)[0].tables).toEqual([[['STT', 'Tên'], ['1', 'Mẫu'], ['2', 'Thử']]])
})

it('keeps the first case of each judge when it reads like column numbers', () => {
  const list = (judge: string, ...rows: string[][]) => [
    { kind: 'h' as const, h: { level: 1, title: judge } },
    { kind: 't' as const, rows: [['STT', 'Số thụ lý', 'Số bị cáo'], ...rows], spanRows: new Set<number>() },
  ]
  const sections = buildSections([...list('THẨM PHÁN LÊ VĂN MẪU', ['1', '8', '1']), ...list('THẨM PHÁN ĐỖ THỊ THỬ', ['1', '2', '3'], ['2', '5', '1'])])
  expect(sections.flatMap((x) => x.tables.flat()).filter((r) => /^\d/.test(r[0])).map((r) => [r[1], r.at(-1)])).toEqual([['8', 'Lê Văn Mẫu'], ['2', 'Đỗ Thị Thử'], ['5', 'Đỗ Thị Thử']])
})

it('keeps the first case of a judge when its STT was left blank', () => {
  const list = (judge: string, ...rows: string[][]) => [
    { kind: 'h' as const, h: { level: 1, title: judge } },
    { kind: 't' as const, rows: [['STT', 'Số thụ lý', 'Đương sự'], ...rows], spanRows: new Set<number>() },
  ]
  const sections = buildSections([...list('Thẩm phán Lê Văn Mẫu', ['1', '71/2026/TLST-DS', 'Mẫu A']), ...list('Thẩm phán Đỗ Thị Thử', ['', '72/2026/TLST-DS', 'Mẫu B'], ['2', '73/2026/TLST-DS', 'Mẫu C'])])
  expect(sections.flatMap((x) => x.tables.flat()).filter((r) => /^7/.test(r[1])).map((r) => [r[1], r.at(-1)])).toEqual([['71/2026/TLST-DS', 'Lê Văn Mẫu'], ['72/2026/TLST-DS', 'Đỗ Thị Thử'], ['73/2026/TLST-DS', 'Đỗ Thị Thử']])
})

it('gives the judge to a first case with only its number', () => {
  const list = (judge: string, ...rows: string[][]) => [
    { kind: 'h' as const, h: { level: 1, title: judge } },
    { kind: 't' as const, rows: [['STT', 'Số thụ lý', 'Thẩm phán'], ...rows], spanRows: new Set<number>() },
  ]
  const sections = buildSections([...list('Thẩm phán Lê Văn Mẫu', ['1', '71/2026/TLST-DS', '']), ...list('Thẩm phán Đỗ Thị Thử', ['', '72/2026/TLST-DS', ''], ['2', '73/2026/TLST-DS', ''])])
  expect(sections.flatMap((x) => x.tables.flat()).filter((r) => /^7/.test(r[1])).map((r) => r[2])).toEqual(['Lê Văn Mẫu', 'Đỗ Thị Thử', 'Đỗ Thị Thử'])
})

it('tells a register with a signature column from a signature block', () => {
  const read = (...rows: string[][]) => buildSections([{ kind: 't', rows, spanRows: new Set<number>() }]).length
  expect(read(['Số hồ sơ', 'Người nhận', 'Ký, ghi rõ họ tên'], ['HS-17', 'Mẫu A', ''])).toBe(1)
  expect(read(['NGƯỜI LẬP', 'CHÁNH ÁN'], ['(Ký, ghi rõ họ tên)', '(Ký, ghi rõ họ tên)'])).toBe(0)
  expect(read(['(Đã ký)', '(Ký, ghi rõ họ tên)'], ['Mẫu A', 'Mẫu B'])).toBe(0)
})

describe('appendices', () => {
  const p = (text: string): Item => ({ kind: 'p', text })
  const list = (first: string, scan = true): Item => {
    const rows = [['STT', 'Số thụ lý', 'Đương sự'], [first, '9901/2026/TLST-DS', 'Mẫu A']]
    return { kind: 't', rows, spanRows: new Set(), ...(scan && { confs: rows.map((r) => r.map(() => ({ conf: 90, src: [] }))) }) }
  }
  const titles = (...items: Item[]) => buildSections(items).map((s) => [s.title, s.tables.length])

  it('makes each appendix of a scan a section and leaves the main list whole', () => {
    expect(titles(p('DANH SÁCH VỤ ÁN'), list('1'), p('DANH SÁCH VỤ ẢN'), list('2'),
      p('DANH SÁCH VỤ ÁN'), p('PHỤ LỤC 01 - Sở Mẫu A'), list('1'), p('PHỤ LỤC 01 - Sở Mẫu A'), list('2'), p('Phụ lục 327 — Sở Mẫu B'), list('87'), p('PHỤ LỤC 03 Sở Mẫu C'), list('1')))
      .toEqual([['DANH SÁCH VỤ ÁN', 2], ['PHỤ LỤC 01 - Sở Mẫu A', 2], ['Phụ lục 02 — Sở Mẫu B', 1], ['PHỤ LỤC 03 Sở Mẫu C', 1]])
  })

  it('starts another list after the last appendix of a typed file, and repairs only the number of the appendix', () => {
    expect(titles(p('PHỤ LỤC 01 - Sở Mẫu'), list('1', false), p('PHỤ LỤC 02 - Sở Thử'), list('1', false), p('DANH SÁCH BỔ SUNG'), list('1', false)))
      .toEqual([['PHỤ LỤC 01 - Sở Mẫu', 1], ['PHỤ LỤC 02 - Sở Thử', 1], ['DANH SÁCH BỔ SUNG', 1]])
    expect(titles(p('DANH SÁCH CHÍNH'), list('1', false), p('PHỤ LỤC 01 - Sở Mẫu'), list('1', false), list('1', false), p('PHỤ LỤC 02 - Sở Thử'), list('1', false)).map(([t]) => t))
      .toEqual(['DANH SÁCH CHÍNH', 'PHỤ LỤC 01 - Sở Mẫu', 'PHỤ LỤC 01 - Sở Mẫu', 'PHỤ LỤC 02 - Sở Thử'])
    expect(titles(p('PHỤ LỤC 01 - A'), list('1'), p('PHỤ LỤC II - KV10'), list('1'), p('PHỤ LỤC 03 - B'), list('1'))[1][0]).toBe('PHỤ LỤC II - KV10')
  })

  it('adds the title of the list to a bare number', () => {
    expect(titles(p('Phụ lục I'), p('(Kèm theo Công văn số 1)'), p('DANH SÁCH ÁN QUÁ HẠN'), list('1', false), p('Phụ lục II'), p('DANH SÁCH ÁN QUÁ HẠN'), list('1', false)))
      .toEqual([['Phụ lục I - DANH SÁCH ÁN QUÁ HẠN', 1], ['Phụ lục II - DANH SÁCH ÁN QUÁ HẠN', 1]])
  })

  it('keeps the title of the list below a single appendix or a mention in a letter', () => {
    expect(titles(p('Phụ lục I'), p('DANH SÁCH ÁN QUÁ HẠN'), list('1', false))).toEqual([['DANH SÁCH ÁN QUÁ HẠN', 1]])
    expect(titles(p('Phụ lục 1: danh sách'), p('Phụ lục 2: thống kê'), p('Nơi nhận'), p('Lưu'), p('Ký'), p('Mẫu'), p('DANH SÁCH ÁN QUÁ HẠN'), list('1', false))).toEqual([['DANH SÁCH ÁN QUÁ HẠN', 1]])
  })
})
