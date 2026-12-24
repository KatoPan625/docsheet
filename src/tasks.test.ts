import { describe, expect, it } from 'vitest'
import { describeFiles, tasksFor } from './tasks'

const pick = (...names: string[]) => names.map((path) => ({ path, file: new File(['x'], path) }))
const labels = (...names: string[]) => tasksFor(pick(...names)).map((t) => t.label)

describe('tasksFor', () => {
  it('names the jobs after the kind of file', () => {
    const compareAndSearch = ['So sánh hai danh sách', 'So sánh hai kỳ báo cáo', 'Tìm hồ sơ']
    expect(labels('a.XLSX')).toEqual(['Lọc, gộp, thống kê', 'Chuyển sang PDF', ...compareAndSearch])
    expect(labels('a.docx')).toEqual(['Chuyển sang Excel', 'Chỉnh định dạng Word', 'Chuyển sang PDF', 'Chuyển sang Markdown', ...compareAndSearch])
    expect(labels('a.pdf')).toEqual([
      'Chuyển sang Excel', 'Chuyển sang Word, Markdown', 'Tách, gộp, xoay trang', 'Tìm được chữ trong PDF scan', ...compareAndSearch,
    ])
    expect(labels('a.jpg', 'b.png')).toEqual(['Đọc ảnh chụp'])
    expect(labels()).toEqual([])
  })

  it('gives each job only the files it can read', () => {
    const names = Object.fromEntries(
      tasksFor(pick('a.xlsx', 'b.docx', 'c.pdf', 'd.jpg')).map((t) => [t.id, t.files.map((f) => f.path)]),
    )
    expect(names).toEqual({
      convert: ['a.xlsx', 'b.docx', 'c.pdf'],
      format: ['b.docx'],
      toPdf: ['a.xlsx', 'b.docx'],
      documents: ['b.docx', 'c.pdf'],
      pages: ['c.pdf'],
      searchable: ['c.pdf'],
      lists: ['a.xlsx', 'b.docx', 'c.pdf'],
      periods: ['a.xlsx', 'b.docx', 'c.pdf'],
      search: ['a.xlsx', 'b.docx', 'c.pdf'],
      images: ['d.jpg'],
    })
  })

  it('formats several Word files at once', () => {
    expect(tasksFor(pick('a.docx', 'b.docx')).find((t) => t.id === 'format')).toMatchObject({ files: [{}, {}], tooMany: undefined })
  })

  it('marks the jobs that got more files than they take', () => {
    const limits = (...names: string[]) =>
      Object.fromEntries(tasksFor(pick(...names)).filter((t) => t.tooMany).map((t) => [t.id, t.tooMany]))
    expect(limits('a.pdf')).toEqual({})
    expect(limits('a.pdf', 'b.pdf')).toEqual({ searchable: 1 })
    expect(limits('a.pdf', 'b.pdf', 'c.pdf')).toEqual({ searchable: 1, lists: 2, periods: 2 })
  })
})

it('describeFiles counts the files of each kind', () => {
  expect(describeFiles(pick('a.pdf', 'b.docx', 'c.docx', 'd.webp'))).toBe('2 file Word, 1 file PDF, 1 ảnh')
})
