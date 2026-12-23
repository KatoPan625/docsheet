import { describe, expect, it } from 'vitest'
import type { Item, Section } from '../docx/parseDocx'
import { readXlsx, sheetsToXlsx } from '../excel/xlsx'
import { compileTemplate, COURT_CONFIG } from '../report/template'
import { hitsToSheet } from './searchExport'
import { createSearchIndex, normalizeFoldedWithMap, search } from './searchIndex'

function sliceHighlights(text: string, ranges: { start: number; end: number }[]): string[] {
  return ranges.map((r) => text.slice(r.start, r.end))
}

describe('searchIndex', () => {
  it('keeps the shared header across a blank paragraph at a page break', () => {
    const header = [['STT', 'Số thụ lý']]
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items: [
      { kind: 't', rows: [...header, ['I. MỘT', '']], spanRows: new Set([1]) },
      { kind: 'p', text: '' },
      { kind: 't', rows: [['1', '921/ZZ']], spanRows: new Set() },
    ] }])
    expect(index.files[0].records.map(r => r.cells)).toEqual([['1', '921/ZZ']])
  })

  it('keeps column numbers in the header on the page preceding a section', () => {
    const header = [['STT', 'Số thụ lý'], ['1', '2']]
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items: [
      { kind: 't', rows: [...header, ['1', '914/ZZ']], spanRows: new Set() },
      { kind: 't', rows: [['II. HAI', ''], ['2', '915/ZZ']], spanRows: new Set([0]) },
    ] }])
    expect(index.files[0].records.map(r => [r.cells[1], r.rawHeader])).toEqual([['914/ZZ', header], ['915/ZZ', header]])
  })

  it('indexes only cases under a shared header following a merged title', () => {
    const header = [['STT', 'Số thụ lý'], ['', 'Ngày'], ['1', '2']]
    const rows = [['I. MỘT', ''], ...header, ['1', '901/ZZ'], ['II. HAI', ''], ['III. BA', ''], ['2', '902/ZZ']]
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items: [
      { kind: 't', rows, spanRows: new Set([0, 5, 6]) },
    ] }])
    expect(index.files[0].records.map(r => [r.section, r.cells, r.rawHeader])).toEqual([
      ['I. MỘT', rows[4], header], ['III. BA', rows[7], header],
    ])
  })

  it('retains the previous header across an empty section at the page boundary', () => {
    const header = [['STT', 'Số thụ lý']]
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items: [
      { kind: 't', rows: [...header, ['1', '909/ZZ']], spanRows: new Set() },
      { kind: 't', rows: [['I. MỘT', ''], ['II. HAI', ''], ['2', '910/ZZ']], spanRows: new Set([0, 1]) },
    ] }])
    expect(index.files[0].records.map(r => r.rawHeader)).toEqual([header, header])
  })
  it('keeps numbered rows before the first merged section heading', () => {
    const items: Item[] = [
      { kind: 'h', h: { level: 1, title: 'I. Hình sự' } },
      {
        kind: 't',
        rows: [
          ['STT', 'Số thụ lý'],
          ['1', '12/2026/TLST-HS'],
          ['II. DÂN SỰ', ''],
          ['2', '13/2026/TLST-DS'],
        ],
        spanRows: new Set([2]),
      },
    ]
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items }])
    expect(search(index, '12/2026/TLST-HS').hits.map((h) => h.section)).toEqual(['I. Hình sự'])
    expect(search(index, '13/2026').hits[0].matchedCells[0].header).toBe('Số thụ lý')
  })

  it('indexes rows above a merged section heading when the table continues from the previous page', () => {
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items: [
      { kind: 't', rows: [['STT', 'Số thụ lý'], ['I. HÌNH SỰ', ''], ['1', '12/2026/TLST-HS']], spanRows: new Set([1]) },
      { kind: 't', rows: [['2', '15/2026/TLST-HS'], ['II. DÂN SỰ', ''], ['3', '13/2026/TLST-DS']], spanRows: new Set([1]) },
    ] }])
    expect(index.files[0].records.map((r) => [r.section, r.cells[1], r.colHeaders[1]])).toEqual([
      ['I. HÌNH SỰ', '12/2026/TLST-HS', 'Số thụ lý'],
      ['I. HÌNH SỰ', '15/2026/TLST-HS', 'Số thụ lý'],
      ['II. DÂN SỰ', '13/2026/TLST-DS', 'Số thụ lý'],
    ])
  })

  it('indexes section tables that have no header row, or only one on the previous page', () => {
    const second = { kind: 't' as const, rows: [['II. DÂN SỰ', ''], ['2', '13/2026/TLST-DS']], spanRows: new Set([0]) }
    const records = (items: Item[]) => createSearchIndex([{ path: 'an.docx', kind: 'items', items }]).files[0].records.map((r) => [r.section, r.cells[1], r.colHeaders[1]])
    expect(records([{ kind: 't', rows: [['1', '12/2026/TLST-HS'], ['II. DÂN SỰ', ''], ['2', '13/2026/TLST-DS']], spanRows: new Set([1]) }])).toEqual([
      ['', '12/2026/TLST-HS', 'Cột 2'],
      ['II. DÂN SỰ', '13/2026/TLST-DS', 'Cột 2'],
    ])
    expect(records([{ kind: 't', rows: [['STT', 'Số thụ lý'], ['1', '12/2026/TLST-HS']], spanRows: new Set() }, second]).at(-1)).toEqual(['II. DÂN SỰ', '13/2026/TLST-DS', 'Số thụ lý'])
  })

  it('does not index a column-number row above the first merged section heading', () => {
    const rows = [['STT', 'Số thụ lý'], ['1', '2'], ['I. HÌNH SỰ', ''], ['1', '12/2026/TLST-HS']]
    const index = createSearchIndex([{ path: 'an.docx', kind: 'items', items: [{ kind: 't', rows, spanRows: new Set([2]) }] }])
    expect(index.files[0].records.map((r) => r.cells)).toEqual([['1', '12/2026/TLST-HS']])
  })

  it('matches whole numbers at the edges of quoted phrases', () => {
    const items: Item[] = [
      { kind: 'p', text: 'Số 12 ngày 07/03/2026' },
      { kind: 'p', text: 'Số 123 ngày 08/03/2026' },
      { kind: 'p', text: 'Số 112 ngày 09/03/2026' },
    ]
    const index = createSearchIndex([{ path: 'so.docx', kind: 'items', items }])
    expect(search(index, '"Số 12"').total).toBe(1)
    expect(search(index, '"12 ngày"').total).toBe(1)
  })

  it('indexes table rows and paragraphs from Item[], excludes column headers, joins joinNext paragraphs, and splits spanRows', () => {
    const items: Item[] = [
      { kind: 'h', h: { level: 1, title: 'I. Hình sự' } },
      { kind: 'p', text: 'Ghi chú đầu mục về hồ sơ', joinNext: true },
      { kind: 'p', text: 'tạm hoãn năm 2026.' },
      {
        kind: 't',
        rows: [
          ['STT', 'Số thụ lý', 'Đương sự', 'Ghi chú'],
          ['1', '123/2026/TLST-HS', 'Nguyễn Văn Giả', 'Đang xử lý'],
          ['2', '124/2026/TLST-HS', 'Trần Thị Mẫu', 'Đã xong'],
        ],
        spanRows: new Set(),
      },
      // Continuation table split across page (no header row)
      {
        kind: 't',
        rows: [['3', '125/2026/TLST-HS', 'Lê Văn Bịa', 'Chờ lịch']],
        spanRows: new Set(),
      },
      // Merged section row inside one table
      {
        kind: 't',
        rows: [
          ['STT', 'Số, ngày thụ lý', 'Người khởi kiện'],
          ['II. DÂN SỰ', '', ''],
          ['1', '9001/2025/TLST-DS', 'Phạm Thị Ảo'],
        ],
        spanRows: new Set([1]),
      },
    ]

    const index = createSearchIndex([{ path: 'thu-muc/bao-cao-a.docx', kind: 'items', items }])

    // Column header text must not appear as a result
    expect(search(index, 'Đương sự').total).toBe(0)
    expect(search(index, 'Người khởi kiện').total).toBe(0)

    // Continuation table inherits header & section
    const cont = search(index, '125/2026')
    expect(cont.total).toBe(1)
    expect(cont.hits[0].section).toBe('I. Hình sự')
    expect(cont.hits[0].stt).toBe('3')
    expect(cont.hits[0].matchedCells[0].header).toBe('Số thụ lý')

    // Merged spanRow updates section and is not itself a row result
    const ds = search(index, '9001')
    expect(ds.total).toBe(1)
    expect(ds.hits[0].section).toBe('II. DÂN SỰ')
    expect(ds.hits[0].stt).toBe('1')

    // Joined paragraph across joinNext lines is searchable as one unit
    const para = search(index, '"hồ sơ tạm hoãn"')
    expect(para.total).toBe(1)
    expect(para.hits[0].kind).toBe('paragraph')
    expect(para.hits[0].section).toBe('I. Hình sự')
  })

  it('indexes Section[] from readXlsx/readReportXlsx and skips exported title & header rows', () => {
    const sections: Section[] = [
      {
        title: '1. Dân sự',
        tables: [
          [
            ['I. Danh sách hồ sơ dân sự', '', '', ''],
            ['', '', '', ''],
            ['STT', 'Số thụ lý', 'Họ tên', 'Loại án'],
            ['1', '45/2025/TLST-DS', 'Đặng Văn Thử', 'DS'],
          ],
        ],
      },
    ]

    const index = createSearchIndex([{ path: 'nam-2025/ds.xlsx', kind: 'sections', sections }])
    expect(search(index, 'Họ tên').total).toBe(0)
    const res = search(index, 'dang van thu')
    expect(res.total).toBe(1)
    expect(res.hits[0].section).toBe('I. Danh sách hồ sơ dân sự')
    expect(res.hits[0].stt).toBe('1')
  })

  it('matches case-insensitively, without Vietnamese diacritics, across spacing and NFC/NFD', () => {
    const nfdName = 'Nguye\u0302\u0303n  Va\u0306n\nĐa\u0323t'
    const index = createSearchIndex([
      {
        path: 'a.docx',
        kind: 'items',
        items: [
          {
            kind: 't',
            rows: [
              ['STT', 'Họ tên', 'Ghi chú'],
              ['1', nfdName, 'Mẫu thử nghiệm'],
            ],
            spanRows: new Set(),
          },
        ],
      },
    ])

    // Search NFC accented against NFD text (unquoted multi-word highlights each word, preserving NFD boundaries)
    const r1 = search(index, 'nguyễn văn đạt')
    expect(r1.total).toBe(1)
    expect(sliceHighlights(r1.hits[0].matchedCells[0].text, r1.hits[0].matchedCells[0].ranges)).toEqual([
      'Nguye\u0302\u0303n',
      'Va\u0306n',
      'Đa\u0323t',
    ])

    // Search quoted phrase against NFD text with extra newline/space highlights the whole span
    const r2 = search(index, '"nguyen van dat"')
    expect(r2.total).toBe(1)
    expect(sliceHighlights(r2.hits[0].matchedCells[0].text, r2.hits[0].matchedCells[0].ranges)).toEqual([nfdName])

    // Search NFD query against NFC text
    const r3 = search(index, 'thu\u0309 nghie\u0323m')
    expect(r3.total).toBe(1)
    expect(sliceHighlights(r3.hits[0].matchedCells[0].text, r3.hits[0].matchedCells[0].ranges)).toEqual(['thử', 'nghiệm'])

    // Verify map preserves exact combining mark boundaries
    const mapped = normalizeFoldedWithMap(nfdName)
    expect(mapped.folded).toBe('nguyen van dat')
    expect(nfdName.slice(mapped.starts[0], mapped.ends[mapped.ends.length - 1])).toBe(nfdName)
  })

  it('matches whole numeric tokens, case numbers, and dates without substring false positives', () => {
    const index = createSearchIndex([
      {
        path: 'so.docx',
        kind: 'items',
        items: [
          {
            kind: 't',
            rows: [
              ['STT', 'Số thụ lý', 'Ghi chú'],
              ['1', '9001/2026/TLST-DS', 'Ngày 07/03/2025'],
              ['2', '19001/2026/TLST-DS', 'Mã 90012'],
              ['3', '123/2026/TLST-HS', 'Liên quan 1123/2026 và 123/20260'],
              ['4', '107/03/2025', 'Số 07/03/20251'],
            ],
            spanRows: new Set(),
          },
        ],
      },
    ])

    const r9001 = search(index, '9001')
    expect(r9001.total).toBe(1)
    expect(r9001.hits[0].stt).toBe('1')

    const rCase = search(index, '123/2026')
    expect(rCase.total).toBe(1)
    expect(rCase.hits[0].stt).toBe('3')

    const rDate = search(index, '07/03/2025')
    expect(rDate.total).toBe(1)
    expect(rDate.hits[0].stt).toBe('1')
  })

  it('requires all terms in the same row/paragraph and supports quoted phrases that do not cross cells', () => {
    const index = createSearchIndex([
      {
        path: 'multi.docx',
        kind: 'items',
        items: [
          {
            kind: 't',
            rows: [
              ['STT', 'Nguyên đơn', 'Bị đơn'],
              ['1', 'Nguyễn An', 'Trần Bình'],
              ['2', 'Nguyễn', 'An Trần'],
            ],
            spanRows: new Set(),
          },
        ],
      },
    ])

    expect(search(index, 'nguyen binh').total).toBe(1)
    expect(search(index, 'nguyen binh').hits[0].stt).toBe('1')

    // Quoted phrase matches inside one cell, not across two cells
    const quoted = search(index, '"nguyen an"')
    expect(quoted.total).toBe(1)
    expect(quoted.hits[0].stt).toBe('1')
  })

  it('ranks exact diacritic matches first, then caseNo column matches using active template, then file order', () => {
    const customTemplate = compileTemplate({
      ...COURT_CONFIG,
      columns: {
        ...COURT_CONFIG.columns,
        caseNo: ['mã hồ sơ'],
      },
    })

    const index = createSearchIndex(
      [
        {
          path: 'file-1.docx',
          kind: 'items',
          items: [
            {
              kind: 't',
              rows: [
                ['STT', 'Mã hồ sơ', 'Ghi chú'],
                ['1', '77/2026', 'Hồ sơ số 55'],
                ['2', '55/2026', 'Bình thường'],
              ],
              spanRows: new Set(),
            },
          ],
        },
        {
          path: 'file-2.docx',
          kind: 'items',
          items: [
            {
              kind: 't',
              rows: [
                ['STT', 'Mã hồ sơ', 'Tên'],
                ['1', '88/2026', 'Lê Thị Mẫu'],
                ['2', '89/2026', 'Le Thi Mau'],
              ],
              spanRows: new Set(),
            },
          ],
        },
      ],
      customTemplate,
    )

    // Diacritic exact match ranks ahead of folded match (3 words match with exact diacritics)
    const byName = search(index, 'Lê Thị Mẫu', { template: customTemplate })
    expect(byName.hits.map((h) => h.stt)).toEqual(['1', '2'])
    expect(byName.hits[0].exactCount).toBe(3)
    expect(byName.hits[1].exactCount).toBe(0)

    // CaseNo column match ranks ahead of note column match when template matches "mã hồ sơ"
    const byCode = search(index, '55', { template: customTemplate })
    expect(byCode.hits.map((h) => h.stt)).toEqual(['2', '1'])
    expect(byCode.hits[0].caseNoMatch).toBe(true)
    expect(byCode.hits[1].caseNoMatch).toBe(false)
  })

  it('searches 200 files x 200 rows quickly and exports all hits (including >200) to Excel', async () => {
    const inputs = Array.from({ length: 200 }, (_, f) => {
      const rows = [['STT', 'Số thụ lý', 'Đương sự']]
      for (let r = 1; r <= 200; r++) {
        rows.push([String(r), `${r}/2026/TLST-DS`, r === 50 ? 'Trần Văn Đích' : `Người mẫu ${f}-${r}`])
      }
      return {
        path: `tap-${f + 1}.docx`,
        kind: 'items' as const,
        items: [{ kind: 't' as const, rows, spanRows: new Set<number>() }],
      }
    })

    const index = createSearchIndex(inputs)
    const t0 = performance.now()
    const res = search(index, 'tran van dich', { limit: 200 })
    const elapsed = performance.now() - t0
    expect(res.total).toBe(200)
    expect(res.fileCount).toBe(200)
    expect(elapsed).toBeLessThan(1500)

    // Export > 200 hits and read back via readXlsx
    const all = search(index, '50/2026')
    expect(all.total).toBe(200)
    const extra = search(index, '2026')
    expect(extra.total).toBe(40_000)

    const sampleHits = search(index, 'tran van dich', { includeRanges: false }).hits
    const blob = await sheetsToXlsx([hitsToSheet(sampleHits)])
    const roundTrip = await readXlsx(await blob.arrayBuffer())
    expect(roundTrip[0].tables[0].length).toBe(201)
    expect(roundTrip[0].tables[0][0]).toEqual(['File', 'Mục', 'STT', 'Số thụ lý', 'Đương sự'])
    expect(roundTrip[0].tables[0][1]).toEqual(['tap-1.docx', '', '50', '50/2026/TLST-DS', 'Trần Văn Đích'])
  })
})

it('finds the cases of a judge named above them, in Word and in a hand-made Excel list', () => {
  const list = [['STT', 'SỐ THỤ LÝ'], ['THẨM PHÁN LÊ VĂN MẪU', ''], ['1', '911/ZZ'], ['2', '912/ZZ'], ['THẨM PHÁN ĐỖ THỊ THỬ', ''], ['3', '913/ZZ']]
  const index = createSearchIndex([
    { path: 'a.docx', kind: 'items', items: [{ kind: 't', rows: list, spanRows: new Set([1, 4]) }] },
    { path: 'b.xlsx', kind: 'sections', sections: [{ title: 'Tồn', tables: [[['TÒA ÁN MẪU', 'TÒA ÁN MẪU'], ['', ''], ...list]] }] },
  ])
  const found = search(index, 'lê văn mẫu').hits
  expect(found.map((h) => [h.filePath, h.cells[1]])).toEqual([['a.docx', '911/ZZ'], ['a.docx', '912/ZZ'], ['b.xlsx', '911/ZZ'], ['b.xlsx', '912/ZZ']])
  expect(index.files[1].records.at(-1)).toMatchObject({ section: 'THẨM PHÁN ĐỖ THỊ THỬ', colHeaders: ['STT', 'SỐ THỤ LÝ'], caseNoCol: 1 })
})
