// @vitest-environment happy-dom
import { expect, it } from 'vitest'
import { buildSections, documentXmlToItems, type Table } from '../docx/parseDocx'
import { buildReport, type View } from '../report/report'
import { editCell } from './edit'
import { groupFiles, type SourceFile } from './merge'

const view: View = { judges: [], years: [], caseTypes: [], sort: 'original', infoCols: false }
const word = (body: string, name = 'Mẫu.docx'): SourceFile => {
  const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`
  return { name, sections: buildSections(documentXmlToItems(xml)) }
}
const source = (...tables: Table[]): SourceFile => ({ name: 'Mẫu.xlsx', sections: [{ title: 'Phụ lục', tables }] })
const report = (...files: SourceFile[]) => buildReport(groupFiles(files).groups, view)
const records = (...files: SourceFile[]) => report(...files).sheets
  .filter(s => !s.numeric).flatMap(s => s.rows.slice(2 + s.headerRows.length))
const run = (v: string, bold = false) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t>${v}</w:t></w:r>`
const p = (v: string, bold = false) => `<w:p>${run(v, bold)}</w:p>`
const tc = (body: string, props = '') => `<w:tc><w:tcPr>${props}</w:tcPr>${body}</w:tc>`
const cell = (v: string) => tc(p(v))
const tr = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
const row = (...values: string[]) => tr(...values.map(cell))
const tbl = (...rows: string[]) => `<w:tbl>${rows.join('')}</w:tbl>`
const sdt = (body: string) => `<w:sdt><w:sdtContent>${body}</w:sdtContent></w:sdt>`
const page = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
const span = (n: number) => `<w:gridSpan w:val="${n}"/>`
const start = '<w:vMerge w:val="restart"/>'
const more = '<w:vMerge/>'
const head = ['STT', 'Số thụ lý', 'Đương sự']
const a = ['1', '9901/2025/TLST-DS', 'Lê Mây Mẫu']
const b = ['2', '9902/2025/TLST-DS', 'Võ Lá Mẫu']
const letter = tbl(row('ĐƠN VỊ MẪU', 'CỘNG HÒA XÃ HỘI VIỆT NAM'), row('', 'Độc lập - Tự do - Hạnh phúc'))

// Record the logical grid at write time. STT runs continuously and the only
// copied merge is in the header, so even a single shifted payload fails equality.
type Variant = 'ordinary' | 'row control' | 'cell control' | 'inline header'
function generate(seed: number, variant: Variant) {
  let state = seed
  const pick = (n: number) => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0
    return Math.floor(state * n / 2 ** 32)
  }
  const title = ['A. NHÂN SỰ', 'I. NHÂN SỰ', '1. Nhân sự', ''][seed % 4]
  const two = pick(2)
  const header = two
    ? tr(tc(p('STT'), start), tc(p('Thông tin'), span(2))) + tr(tc('<w:p/>', more), cell('Tên'), cell('Mã'))
    : row('STT', 'Tên', 'Mã')
  const expected: Table = []
  const pages: string[] = []
  const count = 1 + pick(3)
  for (let i = 0; i < count; i++) {
    const rows = [i === 0 || pick(2) ? header : '']
    const size = 3 + pick(5)
    for (let j = 0; j < size; j++) {
      const id = String(expected.length + 1)
      const name = `Mẫu${seed}X${id}`
      const code = `HS${seed}Z${id}`
      let text = name
      let body = p(name)
      switch (pick(6)) {
        case 0:
          body = `<w:p><w:hyperlink w:anchor="Ten">${run(name)}</w:hyperlink></w:p>`
          break
        case 1:
          body = `<w:p><w:del w:id="1" w:author="Mẫu"><w:r><w:delText>Cũ</w:delText></w:r></w:del><w:ins w:id="2" w:author="Mẫu">${run(name)}</w:ins></w:p>`
          break
        case 2:
          body = `<w:p>${run(name)}<w:r><w:br/><w:t>Phụ</w:t><w:tab/><w:t>lục</w:t></w:r></w:p>`
          text += '\nPhụ lục'
          break
        case 3:
          body = tbl(row(name, name + 'B')) + '<w:p/>'
          text += '\n' + name + 'B'
          break
        case 4:
          body = sdt(p(name))
      }
      const target = !i && j === 1
      const wide = !target && !pick(5)
      const value = !target && (wide || !pick(4)) ? '' : code
      const middle = tc(body, wide ? span(2) : '')
      const line = tr(cell(id), target && variant === 'cell control' ? sdt(middle) : middle, wide ? '' : cell(value))
      if (target && variant === 'inline header') rows.push(header)
      rows.push(target && variant === 'row control' ? sdt(line) : line)
      if (!pick(4)) rows.push(row('', '', ''))
      expected.push([id, text, value])
    }
    const table = tbl(...rows)
    pages.push(pick(2) ? table : sdt(table))
  }
  const body = (title && seed % 2 ? letter : '') + (title ? p(title, title.startsWith('1')) : '') + pages.join(page)
  return { file: word(body), expected }
}

function checkSeed(seed: number, variant: Variant) {
  const { file, expected } = generate(seed, variant)
  const result = report(file)
  expect(result.sheets).toHaveLength(1)
  const sheet = result.sheets[0]
  expect(sheet.rows.slice(2 + sheet.headerRows.length)).toEqual(expected)
  // Catch payloads duplicated into the title/header as well.
  expect(sheet.rows.flat().filter(v => /Mẫu\d+X|HS\d+Z/.test(v))).toEqual(expected.flat().filter(v => /Mẫu\d+X|HS\d+Z/.test(v)))
}

it.each(Array.from({ length: 32 }, (_, i) => 77123 + 997 * i))('preserves generated document %i', seed => {
  checkSeed(seed, 'ordinary')
})

it('keeps a row inside a content control', () => checkSeed(32, 'row control'))
it('keeps a controlled middle cell in place', () => checkSeed(32, 'cell control'))
it('skips a pasted header inside one table', () => checkSeed(32, 'inline header'))

it('expands vertical data merges without shifting adjacent cells', () => {
  const file = word(tbl(row('STT', 'Tổ', 'Tên'), tr(cell('1'), tc(p('Tổ Mơ'), start), cell(a[2])),
    tr(cell('2'), tc('<w:p/>', more), cell(b[2]))))
  expect(records(file)).toEqual([['1', 'Tổ Mơ', a[2]], ['2', 'Tổ Mơ', b[2]]])
})

it('reads the nonbreaking hyphen as a plain one, as typed in other files', () => {
  const body = '<w:p><w:r><w:t>HS</w:t><w:noBreakHyphen/><w:t>781</w:t></w:r></w:p>'
  expect(records(word(tbl(row('STT', 'Mã'), tr(cell('1'), tc(body)))))).toEqual([['1', 'HS-781']])
})

it('excludes a row marked deleted in row properties', () => {
  const deleted = tr('<w:trPr><w:del w:id="7" w:author="Mẫu"/></w:trPr>', ...b.map(cell))
  expect(records(word(tbl(row(...head), row(...a), deleted)))).toEqual([a])
})

it('keeps cases before a merged title out of shared headers', () => {
  const title = (v: string) => tr(tc(p(v), span(3)))
  const file = word(tbl(row(...head), row('', a[1], a[2]), title('I. MỘT'), row(...b), title('II. HAI'), row('3', '9903/2025/TLST-DS', 'Đỗ Mẫu')))
  const sheets = report(file).sheets
  expect(sheets.flatMap(s => s.rows.flat()).filter(x => x === a[1])).toHaveLength(1)
})

it('keeps the first case after a repeated page header when STT is blank', () => {
  const file = word(tbl(row(...head), row(...a)) + page + tbl(row(...head), row('', b[1], b[2]), row('3', '9903/2025/TLST-DS', 'Đỗ Mẫu')))
  expect(records(file).map(r => r[1])).toEqual([a[1], b[1], '9903/2025/TLST-DS'])
})

it('keeps a bare positive case number with no name', () => {
  expect(records(word(tbl(row(...head), row('1', '784', ''))))).toEqual([['1', '784', '']])
})

it('lists the rows of a small table without numbers under a list as left out: it may be a signature block', () => {
  const file = word(p('I. Phụ lục') + tbl(row('STT', 'Tên'), row('1', a[2])) +
    tbl(row('Nội dung', 'Trả lời'), row('Số phòng', '815'), row('Số bàn', '26')))
  expect(records(file)).toEqual([['1', a[2]]])
  expect(groupFiles([file]).skipped.map((x) => x.text)).toEqual(['Số phòng | 815', 'Số bàn | 26'])
})

it('treats a second list with an extra non-judge field as distinct', () => {
  const file = source([['STT', 'Tên'], ['1', a[2]]], [['STT', 'Tên', 'Lương'], ['1', b[2], '9876']])
  expect(report(file).sheets.map(s => s.rows[2])).toEqual([['STT', 'Tên'], ['STT', 'Tên', 'Lương']])
})

it('edits only the sorted source cell across three files and two tables', () => {
  const files = ['2024', '2026', '2023'].map((year, i) => {
    const list = (n: number) => tbl(row(...head), row(String(n), `${800 + n}/${year}/TLST-HS`, a[2]))
    return word(p('I. Mẫu') + list(1) + page + list(2), `Mẫu${i}.docx`)
  })
  const sorted = buildReport(groupFiles(files).groups, { ...view, sort: 'year', years: ['2023', '2026'] })
  const ref = sorted.sheets[0].cells![4][2]!
  expect(ref.origin).toEqual({ file: 2, section: 0, table: 1, row: 1 })
  const edited = editCell(files, ref.origin, ref.col, b[2])
  expect(records(...edited)).toEqual(records(...files).map((r, i) => i === 5 ? [r[0], r[1], b[2]] : r))
  expect(records(...files).every(r => r[2] === a[2])).toBe(true)
})

it('retains an edit in a padded judge column and clears just its OCR score', () => {
  const first = source([head, a])
  const second = source([[...head, 'Thẩm phán'], [...b, 'Hồ Mẫu']])
  const ocr = { conf: 41, src: [{ page: 0, x: 3, y: 4, w: 35, h: 10 }] }
  first.sections[0].confs = [[[], [undefined, ocr, ocr]]]
  const files = [first, second]
  const original = report(...files).sheets[0]
  const padded = original.cells![3][3]!
  const updated = editCell(files, padded.origin, padded.col, 'Võ Mẫu')
  const name = original.cells![3][2]!
  const final = report(...editCell(updated, name.origin, name.col, 'Lê Mẫu')).sheets[0]
  expect(final.rows.slice(3)).toEqual([['1', a[1], 'Lê Mẫu', 'Võ Mẫu'], [...b, 'Hồ Mẫu']])
  expect(final.cells![3][2]?.ocr).toEqual({ src: ocr.src })
  expect(final.cells![3][1]?.ocr).toEqual(ocr)
  expect(original.cells![3][2]?.ocr?.conf).toBe(41)
})

it('reports a gap on the right case after sorting across files', () => {
  const files = [source([head, a, ['4', '417/2023/TLST-HS', b[2]]]), source([head, ['1', '419/2024/TLST-HS', 'An Mẫu']])]
  const result = buildReport(groupFiles(files).groups, { ...view, sort: 'year' })
  expect(result.issues).toHaveLength(1)
  expect(result.issues[0]).toMatchObject({ stt: '1', msg: expect.stringContaining('nhảy từ 1 sang 4') })
})

it('warns about the gap in a two-column case list', () => {
  const list = source([head.slice(0, 2), ['1', a[1]], ['4', b[1]]])
  expect(report(list).issues.map(x => x.msg)).toContainEqual(expect.stringContaining('nhảy từ 1 sang 4'))
})

it('reports the actual last STT across a repeated page header', () => {
  const file = word(tbl(row(...head), row(...a), row(...b)) + page + tbl(row(...head), row('4', '9904/2025/TLST-DS', 'Hà Mẫu')))
  expect(report(file).issues.map(x => x.msg)).toContainEqual(expect.stringContaining('nhảy từ 2 sang 4'))
})

it('does not invent a gap from an unnumbered first case', () => {
  const file = source([head, ['', a[1], a[2]], b])
  expect(report(file).issues.filter(x => x.msg.includes('STT'))).toEqual([])
})

const dated = ['STT', 'Số thụ lý', 'Ngày thụ lý']
it('separates case numbers from day digits in duplicate keys', () => {
  const file = source([dated, ['1', '1', '12/3/2026'], ['2', '11', '2/3/2026']])
  expect(report(file).issues).toEqual([])
})

it('flags the same acceptance date with and without leading zeros', () => {
  const file = source([dated, ['1', '81', '2/3/2026'], ['2', '81', '02/03/2026']])
  expect(report(file).issues.filter(x => x.msg.includes('Trùng'))).toHaveLength(2)
})

it('uses the case year ahead of the date and preserves dates on filtering', () => {
  const file = source([dated, ['1', '81/2025/TLST-HS', '1/1/2026'], ['2', '82', '12/3/2026']])
  const r = buildReport(groupFiles([file]).groups, { ...view, years: ['2026'] })
  expect(r.options.years).toEqual(['2025', '2026'])
  expect(r.sheets[0].rows.slice(3)).toEqual([['1', '82', '12/3/2026']])
})

it('keeps a new judge when the judge paragraph uses Heading1', () => {
  const title = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' + run('THẨM PHÁN VÕ LÁ MẪU') + '</w:p>'
  const file = word(p('THẨM PHÁN LÊ MÂY MẪU') + tbl(row(...head), row(...a)) + title + tbl(row(...head), row(...b)))
  expect(records(file).map(r => r.at(-1))).toEqual([a[2], b[2]])
})

it('uses a new judge after a page ending with a judge title', () => {
  const file = word(tbl(row(...head), tr(tc(p('THẨM PHÁN LÊ MÂY MẪU'), span(3))), row(...a),
    tr(tc(p('THẨM PHÁN VÕ LÁ MẪU'), span(3)))) + page + tbl(row(...head), row(...b)))
  expect(records(file).map(r => r.at(-1))).toEqual([a[2], b[2]])
})

it('keeps a numbered case with only digits after a merged title on its own page', () => {
  const file = word(tbl(row(...dated), tr(tc(p('I. HỒ SƠ'), span(3)))) + page + tbl(row('1', '91', '1/3/2025')))
  expect(records(file)).toEqual([['1', '91', '1/3/2025']])
})

it('keeps a first numeric-only row after a page break without a header', () => {
  const file = word(tbl(row('STT', 'Điểm'), row('1', '6')) + page + tbl(row('2', '7')))
  expect(records(file)).toEqual([['1', '6'], ['2', '7']])
})

it('preserves a long Vietnamese cell across runs and paragraphs', () => {
  const chunk = 'Nguyễn Mẫu 843. '.repeat(4000).trim()
  const note = tc(`<w:p>${run(chunk.slice(0, 137))}${run(chunk.slice(137))}</w:p>${p('Hết')}`)
  expect(records(word(tbl(row('STT', 'Ghi chú'), tr(cell('1'), note))))).toEqual([['1', chunk + '\nHết']])
})

it('preserves all 5000 numbered Word rows through the report', () => {
  const values = Array.from({ length: 5000 }, (_, i) => [String(i + 1), `${8001 + i}/2025/TLST-DS`, `Mẫu ${i}`])
  const file = word(tbl(row(...head), ...values.map(r => row(...r))))
  expect(records(file)).toEqual(values)
}, 20000)

it('merges fourteen 10000-row contact lists without a stack overflow', () => {
  const files = Array.from({ length: 14 }, (_, i) => ({
    ...source([['Tên', 'Mã'], ...Array.from({ length: 10000 }, (_, j) => [`Mẫu ${i}`, `K${i}-${j}`])]),
    name: `Tổ ${i}.xlsx`,
  }))
  expect(groupFiles(files).groups[0].rows).toHaveLength(140000)
}, 15000)

it('keeps separate lettered lists when there is no later roman heading', () => {
  const file = word(p('A. NHÂN SỰ') + tbl(row('STT', 'Tên'), row('1', a[2])) +
    p('B. NHÂN SỰ DỰ BỊ') + tbl(row('STT', 'Tên'), row('1', b[2])))
  expect(report(file).sheets.map(s => [s.rows[0][0], ...s.rows.slice(3).map(r => r[1])]))
    .toEqual([['A. NHÂN SỰ', a[2]], ['B. NHÂN SỰ DỰ BỊ', b[2]]])
})

it('excludes a two-row national letterhead without a later heading', () => {
  const file = word(letter + p('DANH SÁCH') + tbl(row('STT', 'Tên'), row('1', a[2])))
  expect(records(file)).toEqual([['1', a[2]]])
})

it('keeps a single-row continuation whose STT is vertically merged', () => {
  const first = tbl(row('STT', 'Tên', 'Mã'), tr(tc(p('1'), start), cell(a[2]), cell('A771')),
    tr(tc('<w:p/>', more), cell(b[2]), cell('B886')))
  expect(records(word(first))).toEqual([['1', a[2], 'A771'], ['1', b[2], 'B886']])
})

it('keeps explicit list headers after an introductory merged caption', () => {
  const title = tr(tc(p('Danh sách mẫu'), span(3)))
  const file = word(tbl(title, row(...head), row(...a), row(...b)))
  expect(records(file)).toEqual([a, b])
})

it('does not count explicit column numbering as another case', () => {
  const file = word(tbl(row(...head), row('1', '2', '3'), row(...a), row(...b)))
  expect(records(file)).toEqual([a, b])
})

it('does not overwrite measurements headed T (°C) across files', () => {
  const data = (t: string, code: string) => source([['T (°C)', 'Mã mẫu'], [t, code]])
  expect(records(data('22', 'N82'), data('27', 'N91'))).toEqual([['22', 'N82'], ['27', 'N91']])
})

it('keeps distinct rows after editing a merged case number to match another', () => {
  const files = [source([head, a]), source([head, b])]
  const ref = report(...files).sheets[0].cells![4][1]!
  const after = report(...editCell(files, ref.origin, ref.col, a[1]))
  expect(after.sheets[0].rows.slice(3)).toEqual([a, ['2', a[1], b[2]]])
  expect(after.issues.filter(i => i.msg.includes('Trùng')).map(i => i.stt)).toEqual(['1', '2'])
})

it('does not lose an actual case after a leading empty table row', () => {
  const file = word(tbl(row('', '', ''), row(...head), row(...a), row(...b)))
  expect(records(file)).toEqual([a, b])
})

it('keeps all generated payloads in file order when lists are merged', () => {
  const docs = [77123, 77127, 77131].map(seed => generate(seed, 'ordinary'))
  const files = docs.map(({ file }, i) => ({ ...file, name: `Sổ ${i}.docx` }))
  const expected = docs.flatMap(doc => doc.expected).map((r, i) => [String(i + 1), ...r.slice(1)])
  expect(records(...files)).toEqual(expected)
})

it('keeps the rightmost cell under its header with gridBefore and a hyperlink', () => {
  const body = `<w:p><w:hyperlink w:anchor="So">${run('HS')}${run('137')}</w:hyperlink></w:p>`
  const partial = tr('<w:trPr><w:gridBefore w:val="2"/></w:trPr>', tc(body))
  const file = word(tbl(row('STT', 'Tên', 'Mã'), row('1', a[2], 'HS136'), partial))
  expect(records(file)).toEqual([['1', a[2], 'HS136'], ['', '', 'HS137']])
})

it('expands a merged department in an unnumbered staff list', () => {
  const file = word(tbl(row('Tổ', 'Nhân viên'), tr(tc(p('Tổ Mơ'), start), cell(a[2])),
    tr(tc('<w:p/>', more), cell(b[2]))))
  expect(records(file)).toEqual([['Tổ Mơ', a[2]], ['Tổ Mơ', b[2]]])
})

it('keeps two field values even when the display text is split between runs', () => {
  const field = (v: string) => `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> MERGEFIELD Ten </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(v.slice(0, 1))}${run(v.slice(1))}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
  const file = word(tbl(row('STT', 'Tên'), tr(cell('1'), tc(field(a[2]))), tr(cell('2'), tc(field(b[2])))))
  expect(records(file)).toEqual([['1', a[2]], ['2', b[2]]])
})

it('does not treat a repeated two-line header as cases on a new page', () => {
  const header = tr(tc(p('STT'), start), tc(p('Thông tin'), span(2))) +
    tr(tc('<w:p/>', more), cell('Số thụ lý'), cell('Đương sự'))
  const file = word(tbl(header, row(...a)) + page + tbl(header, row(...b)))
  expect(records(file)).toEqual([a, b])
  expect(report(file).total).toBe(2)
})

it('joins sections in first appearance order across files with reversed sections', () => {
  const list = (title: string, n: number) => p(title) + tbl(row(...head), row('1', `${n}/2025/TLST-DS`, `Mẫu ${n}`))
  const files = [word(list('I. Mở', 781) + list('II. Đóng', 782), 'Một.docx'),
    word(list('I. Đóng', 783) + list('II. Mở', 784), 'Hai.docx')]
  const { sheets, shown } = report(...files)
  expect(shown).toBe(4)
  expect(sheets.slice(0, 2).map(s => s.rows.slice(3).map(r => r[2]))).toEqual([
    ['Mẫu 781', 'Mẫu 784'], ['Mẫu 782', 'Mẫu 783'],
  ])
})

it('preserves every case when a letterhead precedes lettered and roman sections', () => {
  const file = word(letter + p('A. DÂN SỰ') + tbl(row(...head), row(...a)) +
    p('I. HỒ SƠ') + tbl(row(...head), row(...b)))
  const { sheets } = report(file)
  expect(sheets.slice(0, 2).map(s => [s.rows[0][0], s.rows[3][1]])).toEqual([
    ['A. DÂN SỰ', a[1]], ['I. HỒ SƠ', b[1]],
  ])
})

it('warns on impossible leap days while preserving the original dates', () => {
  const values = [['1', '91', '29/02/2024'], ['2', '92', '29/02/2025']]
  const result = report(source([dated, ...values]))
  expect(result.sheets[0].rows.slice(3)).toEqual(values)
  expect(result.issues.map(i => [i.stt, i.column, i.msg])).toEqual([['2', 'Ngày thụ lý', 'Ngày không hợp lệ: 29/02/2025']])
})

it('counts the first case of a photo whose STT 1 is misread', () => {
  for (const one of [']', '|', 'l', 'I', '']) {
    const table = [['SJI', 'Số thụ lý', 'Đương sự'], [one, '9201/2026/TLST-DS', 'Mẫu A'], ['2', '9202/2026/TLST-DS', 'Mẫu B']]
    const { groups } = groupFiles([{ name: 'Mẫu.png', sections: [{ title: 'Mục 1', tables: [table] }] }])
    expect(groups[0].header).toEqual([table[0]])
    expect(groups[0].rows.map((r) => r.cells[1])).toEqual(['9201/2026/TLST-DS', '9202/2026/TLST-DS'])
  }
})
