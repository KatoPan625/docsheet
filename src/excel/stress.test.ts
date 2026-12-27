import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { comparePeriods } from '../compare/periods'
import { compare } from '../compare/compare'
import { hitsToSheet } from '../search/searchExport'
import { createSearchIndex, search } from '../search/searchIndex'
import { loadWorkbook } from './loadWorkbook'
import { readReportXlsx, sheetsToReportSections } from './reportXlsx'
import { headerMerges, readXlsx, sectionsToSheets, sheetsToXlsx, type Sheet } from './xlsx'
import { xlsxToDocx } from './xlsxToDocx'

const sheet = (rows: string[][], name = 'Hồ sơ'): Sheet => ({ name, rows, headerRows: [0] })
const write = async (...sheets: Sheet[]) => (await sheetsToXlsx(sheets)).arrayBuffer()
const rowsOf = async (data: ArrayBuffer) => (await readXlsx(data))[0].tables[0]
const index = (rows: string[][]) => createSearchIndex([{
  kind: 'sections', path: 'Mẫu.xlsx', sections: [{ title: 'Mẫu', tables: [rows] }],
}])

async function workbook(setup: (ws: ExcelJS.Worksheet) => void, date1904 = false) {
  const wb = new ExcelJS.Workbook()
  wb.properties.date1904 = date1904
  setup(wb.addWorksheet('Phiếu'))
  return wb.xlsx.writeBuffer()
}

it('round trips 20000 cases in order with distinct zero-padded IDs', async () => {
  const rows = [['STT', 'Mã', 'Tên'], ...Array.from({ length: 20000 }, (_, i) =>
    [String(i + 1), String(i).padStart(8, '0'), 'Đỗ Mẫu ' + i])]
  const back = await rowsOf(await write(sheet(rows)))
  expect(back).toHaveLength(rows.length)
  expect(back.findIndex((row, i) => row.length !== 3 || row.some((cell, c) => cell !== rows[i][c]))).toBe(-1)
}, 60000)

it('round trips literal formulas, leap days, invalid dates, IDs and NFD across sheets', async () => {
  const first = sheet([
    ['STT', 'Ngày', 'Ghi chú', 'Mã', 'Hạn'],
    ['001', '29/02/2024', '=SUM(1,2)', '000000000000000009', '29/02/2025'],
    ['2', '01/01/2026', 'Đỗ Mẫu\n& <3'.normalize('NFD'), '0123', '31/12/2026'],
  ], "Đợt 'A' mới")
  const second = sheet([['Mã', 'Tên'], ['01', 'Mây'], ['01', 'Mây']])
  expect(await readXlsx(await write(first, second))).toEqual(
    [first, second].map(s => ({ title: s.name, tables: [s.rows] })))
})

it('preserves full titles for long, quoted, duplicate and forbidden sheet names', async () => {
  const long = 'Danh sách thử nghiệm / khu vực miền Đông tháng mười hai'
  const titles = [long, long, "'Mục' / A:*?", 'A\\B [C]', 'A/B [C]', 'X'.repeat(31)]
  const sections = titles.map((title, i) => ({ title, tables: [[['STT', 'Tên'], ['1', 'Mây ' + i]]] }))
  const bytes = await write(...sectionsToSheets(sections))
  const names = (await readXlsx(bytes)).map(s => s.title)
  expect(new Set(names).size).toBe(titles.length)
  expect(names.every(n => n.length <= 31)).toBe(true)
  expect((await readReportXlsx(bytes)).sections).toEqual(sections)
})

it('exports a long title truncated immediately after a quoted word', async () => {
  const title = "Danh sách hồ sơ 'Mẫu' 2026-2027 theo dõi nội bộ"
  const sheets = sectionsToSheets([{ title, tables: [[['STT', 'Tên'], ['1', 'Mây']]] }])
  expect((await rowsOf(await write(...sheets)))[0][0]).toBe(title)
})

it('reads cached zero, false, error, rich text, literal error and formatted IDs', async () => {
  const bytes = await workbook(ws => {
    ws.addRow([{ formula: '1-1', result: 0 }, { formula: '2=3', result: false },
      { formula: '1/0', result: { error: '#DIV/0!' } }, { error: '#N/A' },
      { richText: [{ text: 'Đào' }, { text: ' Mây' }] }, 57])
    ws.getCell('F1').numFmt = '000000'
  })
  expect(await rowsOf(bytes)).toEqual([['0', 'FALSE', '#DIV/0!', '#N/A', 'Đào Mây', '000057']])
})

it('keeps a formula error in a date column', async () => {
  const bytes = await workbook(ws => {
    ws.getCell('A1').value = { formula: 'NA()', result: { error: '#N/A' } }
    ws.getCell('A1').numFmt = 'dd/mm/yyyy'
  })
  expect(await rowsOf(bytes)).toEqual([['#N/A']])
})

it('keeps text returned by IF in a date column', async () => {
  const bytes = await workbook(ws => {
    ws.getCell('A1').value = { formula: 'IF(B1=0,"Chưa có",B1)', result: 'Chưa có' }
    ws.getCell('A1').numFmt = 'dd/mm/yyyy'
  })
  expect(await rowsOf(bytes)).toEqual([['Chưa có']])
})

it('keeps elapsed hours in a 1904 workbook', async () => {
  const bytes = await workbook(ws => {
    ws.getCell('A1').value = 1.5
    ws.getCell('A1').numFmt = '[h]:mm'
  }, true)
  expect(await rowsOf(bytes)).toEqual([['36:00']])
})

it('scales a displayed amount in millions', async () => {
  const bytes = await workbook(ws => {
    ws.getCell('A1').value = 25000000
    ws.getCell('A1').numFmt = '0,," triệu"'
  })
  expect(await rowsOf(bytes)).toEqual([['25 triệu']])
})

it('retains a time when normalizing day-first timestamps', async () => {
  const bytes = await workbook(ws => {
    ws.addRow([new Date('2026-05-03T15:45:00Z')])
    ws.getCell('A1').numFmt = 'dd/mm/yyyy hh:mm'
  })
  expect(await rowsOf(bytes)).toEqual([['03/05/2026 15:45']])
})

it('keeps hidden rows for comparison and counts uncached formulas in Word', async () => {
  const bytes = await workbook(ws => {
    ws.addRows([['Tên', 'Ghi chú'], ['Bí mật', 'Ẩn'], ['Mẫu', ''], ['Mây', { formula: 'B2' }]])
    ws.mergeCells('A3:B3')
    ws.getRow(2).hidden = true
  })
  expect(await rowsOf(bytes)).toEqual([['Tên', 'Ghi chú'], ['Bí mật', 'Ẩn'], ['Mẫu', 'Mẫu'], ['Mây', '']])
  const { blob, notes } = await xlsxToDocx(bytes)
  const xml = await (await JSZip.loadAsync(await blob.arrayBuffer())).file('word/document.xml')!.async('string')
  expect(xml).not.toContain('Bí mật')
  expect(xml.match(/Mẫu/g)).toHaveLength(1)
  expect(notes.join(' ')).toMatch(/1 dòng ẩn.*1 ô công thức/)
})

it('explains zero bytes, broken ZIP and a valid empty worksheet', async () => {
  for (const bytes of [new ArrayBuffer(0), new Uint8Array([80, 75, 3, 4, 1]).buffer]) {
    await expect(loadWorkbook(bytes)).rejects.toThrow(/Không đọc được file/)
  }
  const blank = await workbook(() => {})
  expect(await readXlsx(blank)).toEqual([{ title: 'Phiếu', tables: [] }])
  await expect(xlsxToDocx(blank)).rejects.toThrow(/không có nội dung/)
})

it('keeps a hand-made case list named Thống kê', async () => {
  const rows = [['STT', 'Số thụ lý', 'Tên'], ['1', '9901/2026/TLST-DS', 'Hà Mây']]
  const bytes = await workbook(ws => {
    ws.name = 'Thống kê'
    ws.addRows(rows)
  })
  expect((await readReportXlsx(bytes)).sections).toEqual([{ title: 'Thống kê', tables: [rows] }])
})

it('preserves source order among unmatched rows sharing a key', () => {
  const rows = [['1', 'Mây'], ['2', 'Nắng'], ['3', 'Mây']]
  const side = { headerRow: 0, keyCols: [1], table: [['STT', 'Tên'], ...rows] }
  expect(compare(side, { ...side, table: [side.table[0], ['1', 'Gió']] }).onlyA).toEqual(rows)
})

it('compares NFD duplicates, blank keys and incomplete composite keys', () => {
  const name = 'Đỗ Thị Mây'
  const a = { headerRow: 0, keyCols: [1, 2], table: [['STT', 'Tên', 'Mã'],
    ['1', name, '001'], ['2', name.normalize('NFD'), '001'], ['3', ' ', ''], ['4', '', '001']] }
  const b = { ...a, table: [a.table[0], ['5', 'do thi may', '001'], ['6', '', '001']] }
  expect(compare(a, b).matched).toBe(1)
  expect(compare(a, b, true)).toMatchObject({ matched: 2, matchedA: [a.table[1], a.table[4]],
    onlyA: [], onlyB: [], dupA: a.table.slice(1, 3) })
})

it('finds an unaccented phrase in NFD with its full highlight and numeric boundaries', () => {
  const name = 'Đỗ Thị Mây'.normalize('NFD')
  const data = index([['STT', 'Tên', 'Mã'], ['1', name, '77'], ['2', name, '177']])
  const result = search(data, '"do thi may" 77')
  expect(result.total).toBe(1)
  expect(result.hits[0].matchedCells[0].ranges).toEqual([{ start: 0, end: name.length }])
  expect(search(data, '"may 77"').total).toBe(0)
})

it('keeps all search columns when a generated suffix is already a header', () => {
  const data = index([['STT', 'Tên', 'Tên', 'Tên (2)'], ['1', 'Mây', 'Nắng', 'Gió']])
  const exported = hitsToSheet(search(data, 'may').hits)
  expect(exported.rows[1].slice(3)).toEqual(['Mây', 'Nắng', 'Gió'])
})

it('indexes the first case with blank STT before a numbered case', () => {
  const data = index([['STT', 'Số thụ lý', 'Tên'], ['', '9921/2026/TLST-DS', 'Mây'], ['2', '9922/2026/TLST-DS', 'Gió']])
  expect(search(data, '9921/2026').total).toBe(1)
})

const period = (number: string, date: string) => [{
  title: 'Đang giải quyết', header: [['STT', 'Số thụ lý', 'Ngày thụ lý']],
  rows: [{ origin: { file: 0, section: 0, table: 0, row: 1 }, cells: ['1', number, date], file: 'Mẫu', info: {} }],
}]

it('separates a bare number from the day of month', () => {
  const result = comparePeriods(period('7', '11/2/2026'), period('71', '1/2/2026'))
  expect(result).toMatchObject({ kept: 0, added: [{ caseNo: '71' }], removed: [{ caseNo: '7' }] })
})

it('matches a bare number across padded and unpadded dates', () => {
  const result = comparePeriods(period('75', '1/2/2026'), period('75', '01/02/2026'))
  expect([result.kept, result.added.length, result.removed.length]).toEqual([1, 0, 0])
})

it('matches full case numbers despite a corrected date', () => {
  const result = comparePeriods(period('75/2026/TLST-DS', '1/2/2026'), period('75/2026/TLST-DS', '02/02/2026'))
  expect(result.kept).toBe(1)
})

it('rejects a ZIP missing the workbook instead of returning no sheets', async () => {
  const zip = await JSZip.loadAsync(await write(sheet([['STT', 'Tên'], ['1', 'Mây']])))
  zip.remove('xl/workbook.xml')
  await expect(readXlsx(await zip.generateAsync({ type: 'arraybuffer' }))).rejects.toThrow(/Không đọc được/)
})

it('keeps numeric hyperlink labels readable', async () => {
  const bytes = await workbook(ws => {
    ws.addRow([57])
    ws.getCell('A1').numFmt = '000000'
  })
  // Excel links are attached independently of the underlying value.
  const zip = await JSZip.loadAsync(bytes)
  const path = 'xl/worksheets/sheet1.xml'
  const xml = await zip.file(path)!.async('string')
  zip.file(path, xml.replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>'))
  zip.file('xl/worksheets/_rels/sheet1.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/57" TargetMode="External"/></Relationships>')
  expect(await rowsOf(await zip.generateAsync({ type: 'arraybuffer' }))).toEqual([['000057']])
})

it('keeps zero and negative formatted values in separate sections', async () => {
  const bytes = await workbook(ws => {
    ws.addRow([0, -1234, 450])
    for (const address of ['A1', 'B1', 'C1']) ws.getCell(address).numFmt = '#,##0;[Red](#,##0);"-"'
  })
  expect(await rowsOf(bytes)).toEqual([['-', '(1.234)', '450']])
})

it('keeps the real header on a one-column report', async () => {
  const rows = [['Số thụ lý'], ['9921/2026/TLST-DS'], ['9922/2026/TLST-DS']]
  const data = await write(sheet(rows))
  expect((await readReportXlsx(data)).sections[0].tables[0]).toEqual(rows)
})

it('keeps the first row of a headerless continuation in search', () => {
  const data = createSearchIndex([{ kind: 'items', path: 'Mẫu.pdf', items: [
    { kind: 't', headerCount: 0, rows: [['21', 'Mây'], ['22', 'Nắng']], spanRows: new Set() },
  ] }])
  expect(search(data, 'may').total).toBe(1)
})

it('keeps 1904 calendar dates including a cached date formula', async () => {
  const bytes = await workbook(ws => {
    const day = new Date(Date.UTC(2024, 1, 29))
    ws.addRow([day, { formula: 'A1', result: day }])
    ws.getCell('A1').numFmt = 'dd/mm/yyyy'
    ws.getCell('B1').numFmt = 'dd/mm/yyyy'
  }, true)
  expect(await rowsOf(bytes)).toEqual([['29/02/2024', '29/02/2024']])
})

it('keeps the integer part of amounts with optional digits', async () => {
  const bytes = await workbook(ws => {
    ws.addRow([125.75, -0.25])
    ws.getCell('A1').numFmt = '#,##0.00'
    ws.getCell('B1').numFmt = '0.00%'
  })
  expect(await rowsOf(bytes)).toEqual([['125,75', '-25,00%']])
})

it('round trips empty interior rows and repeated data with two-line headers', async () => {
  const rows = [['STT', 'Nơi ở', ''], ['', 'Xã', 'Tỉnh'], ['1', 'X', 'Y'], ['', '', ''], ['2', 'X', 'Y']]
  const sections = [{ title: 'Nhóm', tables: [rows] }]
  const bytes = await write(...sectionsToSheets(sections))
  expect((await readReportXlsx(bytes)).sections).toEqual(sections)
})

it('keeps zero-padded IDs distinct when comparing search hits', async () => {
  const rows = [['STT', 'Mã', 'Tên'], ['1', '017', 'Mây'], ['2', '17', 'Mây']]
  const data = index(await rowsOf(await write(sheet(rows))))
  expect(search(data, '17 may').hits.map(h => h.stt)).toEqual(['2'])
  expect(search(data, '017 may').hits.map(h => h.stt)).toEqual(['1'])
})

it('preserves the second entry when a sheet has a blank separator between rows', () => {
  const data = index([['STT', 'Tên'], ['1', 'Gió'], [], ['', 'Mây']])
  expect(search(data, 'may').hits.map(h => h.cells)).toEqual([['', 'Mây']])
})

it('retains a day-formatted formula that returns a blank string', async () => {
  const bytes = await workbook(ws => {
    ws.addRow(['Mây', { formula: 'IF(C1=0,"",C1)', result: '' }])
    ws.getCell('B1').numFmt = 'dd/mm/yyyy'
  })
  expect(await rowsOf(bytes)).toEqual([['Mây', '']])
})

it('does not silently lose a worksheet whose XML part is missing', async () => {
  const bytes = await write(sheet([['Tên'], ['Mây']], 'Mục A'), sheet([['Tên'], ['Gió']], 'Mục B'))
  const zip = await JSZip.loadAsync(bytes)
  zip.remove('xl/worksheets/sheet2.xml')
  await expect(readXlsx(await zip.generateAsync({ type: 'arraybuffer' }))).rejects.toThrow(/Không đọc được/)
})

it('indexes a large Excel list without exceeding the call stack', () => {
  const rows = Array.from({ length: 150000 }, (_, i) => [String(i + 1), 'Mẫu ' + i])
  const data = index([['STT', 'Tên'], ...rows])
  expect(search(data, '150000', { limit: 1 }).hits[0].cells).toEqual(['150000', 'Mẫu 149999'])
}, 30000)

it('compares 20000 rows with repeated keys and preserves duplicate counts', () => {
  const rows = Array.from({ length: 20000 }, (_, i) => [String(i + 1), 'Tổ ' + (i % 5)])
  const side = { headerRow: 0, keyCols: [1], table: [['STT', 'Tổ'], ...rows] }
  const result = compare(side, { ...side, table: side.table.slice(0, 6) })
  expect([result.dupA.length, result.dupB.length, result.onlyA.length, result.matched]).toEqual([20000, 0, 0, 5])
}, 15000)

it('keeps a filtered sheet with no matching data rows', async () => {
  const rows = [['STT', 'Họ tên', 'Số thụ lý']]
  expect(await rowsOf(await write(sheet(rows)))).toEqual(rows)
})

it('distinguishes matching text across different files with the same basename', () => {
  const data = createSearchIndex(['A', 'B'].map(folder => ({
    kind: 'sections', path: folder + '/Mẫu.xlsx',
    sections: [{ title: 'Hồ sơ', tables: [[['STT', 'Tên'], ['1', 'Mây']]] }],
  })))
  const result = search(data, 'may', { limit: 1 })
  expect([result.fileCount, result.total, result.hits.length]).toEqual([2, 2, 1])
  expect(result.hits[0].filePath).toBe('A/Mẫu.xlsx')
})

it('converts a large section to sheets without exceeding the call stack', () => {
  const table = [['STT', 'Tên'], ...Array.from({ length: 150000 }, (_, i) => [String(i + 1), 'Mẫu ' + i])]
  const [result] = sectionsToSheets([{ title: 'Mẫu lớn', tables: [table] }])
  expect(result.rows.at(-1)).toEqual(['150000', 'Mẫu 149999'])
})

it('accepts a large hand-made list for report import', () => {
  const rows = [['STT', 'Mã'], ...Array.from({ length: 150000 }, (_, i) => [String(i + 1), 'HS-' + i])]
  const [result] = sheetsToReportSections([{ title: 'Mẫu lớn', tables: [rows] }])
  expect(result.tables[0].at(-1)).toEqual(['150000', 'HS-149999'])
})

it('exports a list with a three-line heading', async () => {
  // "Ghi chú" is merged down from the first line, next to a span of the second line
  const s = { ...sheet([['STT', 'Kết quả', '', 'Ghi chú'], ['', 'Đã xử', '', ''], ['', 'Tháng 1', 'Tháng 2', 'Tháng 3'], ['1', '2', '3', '4']]), headerRows: [0, 1, 2] }
  expect(headerMerges(s)).toEqual([{ r0: 0, c0: 0, r1: 1, c1: 0 }, { r0: 0, c0: 3, r1: 1, c1: 3 }, { r0: 1, c0: 1, r1: 1, c1: 2 }])
  await write(s) // overlapping merges make Excel and Google refuse the whole file
})

it('merges a heading that was read once per cell from a merged Excel cell', () => {
  const rows = [
    ['STT', 'Bị cáo', 'Kết quả', 'Kết quả', 'Kết quả', 'Nguyên đơn', 'Bị đơn'],
    ['STT', 'Bị cáo', 'Sơ thẩm', 'Sơ thẩm', 'Khác', 'Họ tên', 'Họ tên'],
    ['STT', 'Bị cáo', 'Tù', 'Treo', 'Khác', 'Họ tên', 'Họ tên'],
  ]
  expect(headerMerges({ name: 'A', rows, headerRows: [0, 1, 2] })).toEqual([
    { r0: 0, c0: 0, r1: 2, c1: 0 }, { r0: 0, c0: 1, r1: 2, c1: 1 }, { r0: 0, c0: 2, r1: 0, c1: 4 },
    { r0: 1, c0: 2, r1: 1, c1: 3 }, { r0: 1, c0: 4, r1: 2, c1: 4 }, { r0: 1, c0: 5, r1: 2, c1: 5 }, { r0: 1, c0: 6, r1: 2, c1: 6 },
  ])
  // one heading line: every column keeps its own name for the filter
  expect(headerMerges({ name: 'A', rows: [['Số', 'Số']], headerRows: [0] })).toEqual([])
})

it('never lets two heading merges overlap, which Excel refuses', () => {
  let seed = 7
  const pick = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let n = 0; n < 3000; n++) {
    const height = 1 + pick(4)
    const rows = Array.from({ length: height }, () => Array.from({ length: 1 + pick(6) }, () => ['', '', 'A', 'B', 'C'][pick(5)]))
    const seen = new Set<string>()
    for (const m of headerMerges({ name: 'A', rows, headerRows: rows.map((_, i) => i) })) {
      for (let r = m.r0; r <= m.r1; r++) for (let c = m.c0; c <= m.c1; c++) {
        expect(seen.has(`${r},${c}`), JSON.stringify(rows)).toBe(false)
        seen.add(`${r},${c}`)
        // a merge keeps the text of its first cell only
        expect(['', rows[m.r0][m.c0]], JSON.stringify(rows)).toContain(rows[r]?.[c] ?? '')
      }
    }
  }
})

it("writes no print titles for a tab name with a quote, which made Excel refuse the file", async () => {
  const tables = [[['STT', 'Số thụ lý'], ['1', '1/2026/TLST-DS']]]
  const zip = await JSZip.loadAsync(await write(...sectionsToSheets([{ title: "Án H'Mẫu", tables }, { title: 'Án', tables }])))
  const xml = await zip.file('xl/workbook.xml')!.async('string')
  expect(xml).toContain('name="1. Án H&apos;Mẫu"')
  expect(xml.match(/<definedName .*?<\/definedName>/g)).toEqual([expect.stringContaining('&apos;2. Án&apos;!$3:$3')])
})
