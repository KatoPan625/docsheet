import { expect, it } from 'vitest'
import { mergeFiles, sectionKey } from './merge'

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
