import { expect, it } from 'vitest'
import { groupFiles, mergeFiles, sectionKey } from './merge'

const H = ['STT', 'Vụ', 'THẨM PHÁN']

it('keeps cases when only the case number is filled after STT', () => {
  const table = [['STT', 'Số thụ lý', 'Thẩm phán'], ['5', '12/2026/TLST-HS', '']]
  const { sections } = mergeFiles([{ name: 'a.docx', sections: [{ title: 'Hình sự', tables: [table] }] }])
  expect(sections[0].tables[0].slice(1)).toEqual([['1', '12/2026/TLST-HS', '']])
})

it.each(['0', '...', '-', 'Không', '/2026/TLST-HS'])('drops template rows whose case number is only "%s"', (placeholder) => {
  const table = [['STT', 'Số thụ lý', 'Thẩm phán'], ['1', placeholder, '']]
  const { groups } = mergeFiles([{ name: 'a.docx', sections: [{ title: 'Hình sự', tables: [table] }] }])
  expect(groups[0].rows).toEqual([])
})

it('warns when subcolumns under the same merged header are reversed', () => {
  const top = ['STT', 'Quyết định', '']
  const { warnings } = mergeFiles([
    { name: 'a.docx', sections: [{ title: 'Án', tables: [[top, ['', 'Số', 'Ngày'], ['1', '12', '1/2/2026']]] }] },
    { name: 'b.docx', sections: [{ title: 'Án', tables: [[top, ['', 'Ngày', 'Số'], ['1', '2/2/2026', '13']]] }] },
  ])
  expect(warnings).toHaveLength(1)
})

it('section keys ignore numbering, trailing colon and "Không có"', () => {
  const k = sectionKey('Danh sách hồ sơ tạm đình chỉ trước 15/12/2026')
  expect(sectionKey('2. Danh sách hồ sơ tạm đình chỉ trước 15/12/2026:')).toBe(k)
  expect(sectionKey('Danh sách hồ sơ tạm đình chỉ trước 15/12/2026: Không có.')).toBe(k)
  expect(sectionKey('2.1. Danh sách hồ sơ tạm đình chỉ trước 15/12/2026')).toBe(k)
})

it('merges same sections across files, renumbers STT, drops placeholders', () => {
  const { sections, warnings } = mergeFiles([
    {
      name: 'Thẩm phán A.docx',
      sections: [
        { title: 'Danh sách giải quyết', tables: [[H, ['1', 'a', 'A'], ['2', 'b', 'A']]] },
        { title: 'Danh sách tạm đình chỉ: Không có.', tables: [] },
      ],
    },
    {
      name: 'Thẩm phán B.docx',
      sections: [
        { title: 'Danh sách giải quyết:', tables: [[H, ['1', 'c', 'B']]] },
        { title: 'Danh sách tạm đình chỉ', tables: [[H, ['0', '', ''], ['', '', 'B'], ['3', '', '']]] }, // placeholders
      ],
    },
  ])
  expect(warnings).toEqual([])
  expect(sections.map((s) => s.title)).toEqual(['Danh sách giải quyết', 'Danh sách tạm đình chỉ'])
  expect(sections[0].tables[0]).toEqual([
    ['STT', 'Vụ', 'THẨM PHÁN'],
    ['1', 'a', 'A'],
    ['2', 'b', 'A'],
    ['3', 'c', 'B'],
  ])
  // header comes from the file that has a table; no data rows
  expect(sections[1].tables[0]).toEqual([['STT', 'Vụ', 'THẨM PHÁN']])
})

it('keeps a 2-line header and warns when columns differ', () => {
  const two = [['STT', 'QĐ', ''], ['', 'ngày', 'số'], ['1', 'x', 'y']]
  const { sections, warnings } = mergeFiles([
    { name: 'a.docx', sections: [{ title: 'M', tables: [two] }] },
    { name: 'b.docx', sections: [{ title: 'M', tables: [[['STT', 'Khác', 'X'], ['1', 'z', 'w']]] }] },
  ])
  expect(sections[0].tables[0].slice(0, 2)).toEqual([
    ['STT', 'QĐ', ''],
    ['', 'ngày', 'số'],
  ])
  expect(sections[0].tables[0][3]).toEqual(['2', 'z', 'w'])
  expect(warnings).toHaveLength(1)
})

it('keeps one-value rows of ordinary lists and leaves out only blank template lines', () => {
  const rows = (table: string[][], more: string[][][] = []) =>
    mergeFiles([{ name: 'a.docx', sections: [{ title: 'Mục', tables: [table, ...more] }] }]).sections[0].tables[0].slice(1)
  expect(rows([['STT', 'Họ và tên'], ['1', 'Nguyễn Văn Mẫu'], ['2', ''], ['3', '...'], ['', 'Không có']], [[['Nơi nhận', 'BÍ THƯ'], ['- Lưu', '(đã ký)']]])).toEqual([['1', 'Nguyễn Văn Mẫu']])
  expect(rows([['STT', 'Điểm'], ['1', '0'], ['2', '5']])).toEqual([['1', '0'], ['2', '5']])
  expect(rows([['Nội dung', 'Trả lời'], ['Con dấu riêng', 'Không có'], ['Số sổ', ''], ['…', '....']])).toEqual([['Con dấu riêng', 'Không có'], ['Số sổ', '']])
  expect(rows([['Số phòng', 'Ghi chú'], ['101', ''], ['102', 'Trống']])).toEqual([['101', ''], ['102', 'Trống']])
  expect(rows([['Thẩm phán'], ['Nguyễn Văn Mẫu']])).toEqual([['Nguyễn Văn Mẫu']])
  // a signature block under a list of cases is not a case; a case that lost its number is
  const cases = [['STT', 'Số thụ lý', 'Bị cáo', 'Thẩm phán'], ['1', '12/2026/TLST-HS', '', ''], ['2', '', 'Trần Văn Mẫu', ''], ['', '', '', 'Lê Thị Mẫu']]
  expect(rows(cases, [[['Nơi nhận', 'CHÁNH ÁN'], ['- Lưu', '(đã ký)']]])).toEqual([['1', '12/2026/TLST-HS', '', ''], ['2', '', 'Trần Văn Mẫu', '']])
})

it('keeps the numbering of ordinary lists, running on only when files are merged', () => {
  const file = (name: string, ...rows: string[][]) => ({ name, sections: [{ title: 'Tiêu chí', tables: [[['TT', 'Nội dung', 'Điểm'], ...rows]] }] })
  const a = file('a.docx', ['1', 'Mẫu a', '5'], ['A', 'Nhóm mẫu', ''], ['1', 'Mẫu b', '6'])
  const stt = (files: ReturnType<typeof file>[]) => mergeFiles(files).sections[0].tables[0].slice(1).map((r) => r[0])
  expect(stt([a])).toEqual(['1', 'A', '1'])
  expect(stt([a, file('b.docx', ['1', 'Mẫu c', '7'])])).toEqual(['1', 'A', '2', '3'])
  // a group line right under the header is not part of the header
  expect(stt([file('a.docx', ['I', 'Nhóm mẫu', ''], ['1', 'Mẫu a', '5']), file('b.docx', ['II', 'Nhóm khác', ''], ['1', 'Mẫu b', '6'])])).toEqual(['I', '1', 'II', '2'])
})

it('gives a second list with other columns in one section its own group', () => {
  const people = [['STT', 'Họ tên', 'Chức vụ'], ['1', 'Nguyễn Văn Mẫu', 'Thư ký']]
  const rooms = [['STT', 'Phòng', 'Tầng', 'Ghi chú'], ['1', 'Phòng mẫu', '2', '']]
  const signature = [['Nơi nhận', 'BÍ THƯ'], ['- Lưu', '(đã ký)']]
  const file = (name: string) => ({ name, sections: [{ title: 'Phụ lục', tables: [people, rooms, signature] }] })
  const { groups, warnings } = mergeFiles([file('a.docx'), file('b.docx')])
  expect(groups.map((g) => [g.title, g.header[0].length, g.rows.length])).toEqual([['Phụ lục', 3, 2], ['Phụ lục (bảng 2)', 4, 2]])
  expect(warnings).toEqual([])
})

it('keeps "I. …" lines that stand alone in their row, right under the header too', () => {
  const table = [['TT', 'Nhiệm vụ', 'Thời hạn'], ['', 'I. Nhiệm vụ Thẩm phán', ''], ['1', 'Việc mẫu', 'Quý 3'], ['', 'II. Nhiệm vụ khác', '']]
  const { groups } = mergeFiles([{ name: 'a.docx', sections: [{ title: 'Kế hoạch', tables: [table] }] }])
  expect([groups[0].header, groups[0].rows.map((r) => r.cells)]).toEqual([[table[0]], table.slice(1)])
})

it('tells column numbers from a first case that happens to read 1, 2, 3', () => {
  const cells = (...rows: string[][]) => groupFiles([{ name: 'a.docx', sections: [{ title: 'Mẫu', tables: [[['STT', 'Số thụ lý', 'Số bị cáo'], ...rows]] }] }]).groups[0].rows.map((r) => r.cells)
  expect(cells(['1', '2', '3'], ['2', '4', '1'])).toEqual([['1', '2', '3'], ['2', '4', '1']])
  expect(cells(['1', '2', '3'], ['1', '4', '1'], ['2', '5', '1'])).toEqual([['1', '4', '1'], ['2', '5', '1']])
  // "TT" can be short for something else: its text is not replaced by a row number
  const other = [['TT giải quyết', 'Số thụ lý', 'Đương sự'], ['Tạm đình chỉ', '21/2026/TLST-DS', 'Mẫu']]
  expect(mergeFiles([{ name: 'a.docx', sections: [{ title: 'Mẫu', tables: [other] }] }]).sections[0].tables[0]).toEqual(other)
})

it('leaves out unused lines with only a judge once the list has a case', () => {
  const table = [['STT', 'Số thụ lý', 'Thẩm phán'], ['1', '24/2026/TLST-DS', 'Lê Văn Mẫu'], ['2', '', 'Lê Văn Mẫu'], ['3', '', 'Đỗ Thị Thử']]
  expect(groupFiles([{ name: 'a.docx', sections: [{ title: 'Tồn', tables: [table] }] }]).groups[0].rows).toHaveLength(1)
  // a count per judge: an empty cell says that there are none
  const counts = [['STT', 'Thẩm phán', 'Số vụ thụ lý'], ['1', 'Lê Văn Mẫu', '3'], ['2', 'Đỗ Thị Thử', ''], ['3', 'Trần Văn Giả', '']]
  expect(groupFiles([{ name: 'a.docx', sections: [{ title: 'Số liệu', tables: [counts] }] }]).groups[0].rows).toHaveLength(3)
})

it('keeps the heading of a column that only a later table of the same list has', () => {
  const [short, long] = [['STT', 'Số thụ lý', 'Đương sự'], ['STT', 'Số thụ lý', 'Đương sự', 'Ghi chú']]
  const a = { title: 'Án tồn', tables: [[short, ['1', '24/2026/TLST-DS', 'Mẫu A']]] }
  const b = { title: 'Án tồn', tables: [[long, ['1', '26/2026/TLST-DS', 'Mẫu B', 'Hoãn']]] }
  for (const sections of [[a, b], [b, a]]) {
    const { groups, warnings } = groupFiles([{ name: 'a.docx', sections }])
    expect([groups.length, groups[0].header, warnings]).toEqual([1, [long], []])
  }
})

it('reads a case without STT in the first row of a table as a case', () => {
  const table = [['', '113/2026/TLST-DS', '12/06/2026', 'Mẫu A'], ['14', '114/2026/TLST-DS', '12/06/2026', 'Mẫu B']]
  expect(groupFiles([{ name: 'a.pdf', sections: [{ title: 'Tồn', tables: [table] }] }]).groups[0].rows).toHaveLength(2)
})

it('does not count totals and group lines of a case list as cases', () => {
  const read = (...rows: string[][]) => {
    const { groups, skipped } = groupFiles([{ name: 'a.docx', sections: [{ title: 'Tồn', tables: [rows] }] }])
    return [groups[0].header.length, groups[0].rows.map((r) => r.cells[1]), skipped.map((s) => s.text)]
  }
  expect(read(['STT', 'Số TL', 'Đương sự'], ['1', '11', 'Mẫu A'], ['Tổng cộng', '1', ''], ['', '', 'Người lập biểu'])).toEqual([1, ['11'], ['Tổng cộng | 1', 'Người lập biểu']])
  expect(read(['STT', 'Mã hồ sơ', 'Đương sự'], ['1', 'DS-11', 'Mẫu A'], ['', '', 'Người lập biểu'])).toEqual([1, ['DS-11'], ['Người lập biểu']])
  expect(read(['STT', 'Nguyên đơn', 'Bị đơn'], ['1', 'Mẫu A', 'Mẫu B'], ['', '', 'CHÁNH ÁN'])).toEqual([1, ['Mẫu A'], ['CHÁNH ÁN']])
  // other lists keep their part titles, not the total
  expect(read(['STT', 'Họ tên', 'Tổ'], ['1', 'Mẫu A', '2'], ['B. TỔ HÀNH CHÍNH', '', ''], ['2', 'Mẫu B', '3'], ['Tổng cộng:', '', '2'])).toEqual([1, ['Mẫu A', '', 'Mẫu B'], ['Tổng cộng: | 2']])
  expect(read(['STT', 'Số thụ lý', 'Đương sự'], ['I', 'Dân sự', '01 vụ'], ['1', '11/2026/TLST-DS', 'Mẫu A'])).toEqual([1, ['11/2026/TLST-DS'], ['I | Dân sự | 01 vụ']])
})
