import { expect, it } from 'vitest'
import { groupFiles } from '../merge/merge'
import { parsePdfLayout, type PageLayout } from './layout'
import { parsePdfWithLib, readPdfPagesWithLib, type PdfjsLibLike } from './parsePdf'

function grid(rows: string[][], scan = false): PageLayout {
  const x = (c: number) => 45 + c * 165
  const y = (r: number) => 80 + r * 25
  return {
    width: 595, height: 842,
    hLines: Array.from({ length: rows.length + 1 }, (_, r) => ({ y: y(r), x1: x(0), x2: x(rows[0].length) })),
    vLines: Array.from({ length: rows[0].length + 1 }, (_, c) => ({ x: x(c), y1: y(0), y2: y(rows.length) })),
    items: rows.flatMap((row, r) => row.map((str, c) => ({
      str, x: x(c) + 6, y: y(r) + 6, w: str.length * 5, h: 10, bold: false,
      ...(scan ? { conf: 99 } : {}),
    }))).filter(item => item.str),
  }
}

const tables = (...pages: PageLayout[]) => parsePdfLayout(pages).sections.flatMap(s => s.tables)
const header = ['STT', 'Tên', 'Mã']
const body = [['1', 'Đào Lam', '0012'], ['2', 'Đỗ Mây', '0013']]

it('orders PDF text by cells even when the drawing order is reversed', () => {
  const page = grid([header, ...body])
  page.items.reverse()
  expect(tables(page)).toEqual([[header, ...body]])
})

it('keeps the title that stands above the table on every page, once', () => {
  const page = (row: string[]) => {
    const p = grid([header, row])
    p.items.push({ str: 'DANH SÁCH NHÂN SỰ', x: 200, y: 50, w: 150, h: 10, bold: true })
    return p
  }
  expect(parsePdfLayout([page(body[0]), page(body[1])]).sections).toMatchObject([{ title: 'DANH SÁCH NHÂN SỰ', tables: [[header, ...body]] }])
})

it('retains duplicate names and repeated codes across a page break', () => {
  const repeated = ['3', ...body[0].slice(1)]
  expect(tables(grid([header, ...body]), grid([header, repeated]))).toEqual([[header, ...body, repeated]])
})

function framed(page: PageLayout) {
  page.hLines.push(...[20, 822].map(y => ({ y, x1: 20, x2: 575 })))
  page.vLines.push(...[20, 575].map(x => ({ x, y1: 20, y2: 822 })))
  return page
}

it('keeps the table inside a decorative page border', () => {
  expect(tables(framed(grid([header, ...body])))).toEqual([[header, ...body]])
})

it('keeps cases on a framed page following an ordinary page', () => {
  const page = framed(grid([header, body[1]]))
  expect(tables(grid([header, body[0]]), page).flat()).toContainEqual(body[1])
})

it('reads a code printed twice in place for simulated bold only once', () => {
  const page = grid([header, ...body])
  const code = page.items.find(i => i.str === '0012')!
  page.items.push({ ...code, x: code.x + 0.2 })
  expect(tables(page)[0][1][2]).toBe('0012')
})

it('keeps repeated digits in adjacent, non-overlapping text runs', () => {
  const page = grid([header, ...body])
  const code = page.items.find(i => i.str === '0012')!
  page.items.push({ ...code, x: code.x + code.w })
  expect(tables(page)[0][1][2]).toBe('00120012')
})

it('does not renumber employee IDs on a scan without STT', () => {
  const rows = [['Mã NV', 'Tên', 'Tổ'], ...['101', '102', '208', '104', '105'].map((id, i) => [id, 'Nhân viên ' + i, 'Tổ Đỏ'])]
  expect(tables(grid(rows, true))).toEqual([rows])
})

it('keeps similar first records on headerless scanned pages', () => {
  const rows = ['01', '02', '03', '04'].map(id => ['NV-' + id, 'Công ty Lam Vân', 'Kho Bắc'])
  expect(tables(grid(rows.slice(0, 2), true), grid(rows.slice(2), true)).flat()).toEqual(rows)
})

it('copies merged team names down in lists keyed by alphanumeric IDs', () => {
  const page = grid([['Mã NV', 'Tên', 'Tổ'], ['NV01', 'Đào Lam', 'Tổ Đỏ'], ['NV02', 'Đỗ Mây', '']])
  page.hLines[2].x2 = page.vLines[2].x
  expect(tables(page)[0][2]).toEqual(['NV02', 'Đỗ Mây', 'Tổ Đỏ'])
})

it('copies merged team names down when STT is numeric', () => {
  const page = grid([['STT', 'Tên', 'Tổ'], ['1', 'Đào Lam', 'Tổ Đỏ'], ['2', 'Đỗ Mây', '']])
  page.hLines[2].x2 = page.vLines[2].x
  expect(tables(page)[0][2]).toEqual(['2', 'Đỗ Mây', 'Tổ Đỏ'])
})

// Use the PDF.js boundary to exercise vector parsing and the scan fallback without a PDF worker.
function documentWith(pages: (PageLayout | 'scan')[]): PdfjsLibLike {
  const OPS = { paintImageXObject: 85, constructPath: 91, stroke: 20 }
  const objects = { has: () => false, get: () => null }
  return {
    OPS,
    getDocument: () => ({
      promise: Promise.resolve({
        numPages: pages.length,
        getPage: async n => {
          const page = pages[n - 1]
          const path = page === 'scan' ? [] : [
            ...page.hLines.flatMap(l => [0, l.x1, 842 - l.y, 1, l.x2, 842 - l.y]),
            ...page.vLines.flatMap(l => [0, l.x, 842 - l.y1, 1, l.x, 842 - l.y2]),
          ]
          return {
            getViewport: () => ({ width: 595, height: 842, transform: [1, 0, 0, -1, 0, 842] }),
            getOperatorList: async () => page === 'scan'
              ? { fnArray: [OPS.paintImageXObject], argsArray: [['img', 1190, 1684]] }
              : { fnArray: [OPS.constructPath], argsArray: [[OPS.stroke, [new Float32Array(path)]]] },
            getTextContent: async () => ({
              items: page === 'scan' ? [] : page.items.map(({ str, x, y, w }) => ({
                str, transform: [10, 0, 0, 10, x, 842 - y - 8], width: w,
              })),
              styles: {},
            }),
            commonObjs: objects, objs: objects,
          }
        },
      }),
    }),
  }
}

const vector = grid([header, ['1', 'Công ty STI', '0012']])

it('keeps company initials in a vector-only PDF', async () => {
  const result = await parsePdfWithLib(new Uint8Array(), documentWith([vector]))
  expect(result.sections[0].tables[0][1][1]).toBe('Công ty STI')
})

it('does not apply OCR substitutions to the text layer of a mixed PDF', async () => {
  const result = await parsePdfWithLib(new Uint8Array(), documentWith([vector, 'scan']), 'mixed.pdf', {
    ocrPage: async () => ({ layout: grid([header, body[1]], true), confSum: 99, confCount: 1 }),
  })
  expect(result.sections[0].tables[0][1][1]).toBe('Công ty STI')
})

it('reports every skipped scan and keeps the text page in position', async () => {
  const result = await readPdfPagesWithLib(new Uint8Array(), documentWith(['scan', vector, 'scan']), 'mixed.pdf', { ocr: false })
  expect(result.pagesUnread).toBe(2)
  expect(result.pages.map(page => page.items.map(i => i.str))).toEqual([[], vector.items.map(i => i.str), []])
})

it('joins a row that runs over the page also where the next pages repeat a title', () => {
  const titled = (rows: string[][]) => {
    const p = grid(rows)
    p.items.push({ str: 'DANH SÁCH', x: 200, y: 50, w: 60, h: 10, bold: true })
    return p
  }
  expect(tables(grid([header, body[0]]), titled([['', 'Vân', '']]), titled([header, body[1]]))).toEqual([[header, ['1', 'Đào Lam\nVân', '0012'], body[1]]])
})

it('follows a scanned list whose heading was read with a dot', () => {
  const head = (stt: string) => [stt, 'Tên', 'Ghi chú', 'Số thụ lý']
  const row = (stt: string, n: number) => [stt, `Mẫu ${n}`, '', `${n}/2025/TLST-DS`]
  // case 3 lost its number at the top of the page
  const rows = tables(grid([head('STT.'), row('1', 1), row('2', 2)], true), grid([head('STT.'), row('', 3), row('4', 4), row('5', 5)], true)).flat()
  expect(rows.filter((r) => /TLST/.test(r[3])).map((r) => r[3])).toEqual([1, 2, 3, 4, 5].map((n) => `${n}/2025/TLST-DS`))
  // a name that runs on under the repeated heading
  const three = ['STT', 'Tên', 'Số thụ lý']
  expect(tables(grid([three, ['1', 'Nguyễn Văn', '1/2025/TLST-DS']], true), grid([['STT.', 'Tên', 'Số thụ lý'], ['', 'Mẫu', '']], true)).flat().slice(1).map((r) => r[1].replace(/\s+/g, ' '))).toEqual(['Nguyễn Văn Mẫu'])
})

it('keeps a scanned case whose number was not read at the top of a page', () => {
  const head = ['Số thứ tự', 'Số thụ lý', 'Ngày thụ lý']
  const row = (stt: string, n: number, date = '12/06/2026') => [stt, `${n}/2026/TLST-DS`, date]
  const first = [head, row('11', 111), row('12', 112)]
  for (const [a, date, next] of [[first, '', '14'], [first.slice(1), '', '14'], [first, '12/06/2026', '14'], [first, '', '27']] as const) {
    const sections = parsePdfLayout([grid([...a], true), grid([row('', 113, date), row(next, 114), row(String(+next + 1), 115)], true)]).sections
    expect(groupFiles([{ name: 'a.pdf', sections }]).groups.flatMap((g) => g.rows.map((r) => r.cells[1]))).toEqual([111, 112, 113, 114, 115].map((n) => `${n}/2026/TLST-DS`))
  }
})

it('joins a case that a page break cuts under a misread heading or before its number', () => {
  const head = ['STT', 'Số thụ lý', 'Đương sự']
  const two = tables(grid([head, ['1', '21/2026/TLST-DS', 'Mẫu A'], ['2', '22/2026/TLST-DS', 'Mẫu B']], true), grid([['SIT', ...head.slice(1)], ['', '', 'Mẫu C']], true)).flat()
  expect(two.map((r) => r[2].replace(/\s+/g, ' '))).toEqual(['Đương sự', 'Mẫu A', 'Mẫu B Mẫu C'])
  expect(tables(grid([head, ['1', '', 'Mẫu A']]), grid([['', '21/2026/TLST-DS', ''], ['2', '22/2026/TLST-DS', 'Mẫu B']])).flat()).toEqual([head, ['1', '21/2026/TLST-DS', 'Mẫu A'], ['2', '22/2026/TLST-DS', 'Mẫu B']])
})

it('joins decisions and parties that run on under a bare case number', () => {
  const head = ['STT', 'Số thụ lý', 'Ghi chú']
  const rows = tables(grid([head, ['1', '12', '23/2026/QĐST-DS']]), grid([['', '', '41/2026/QĐST-DS'], ['2', '13', '']])).flat()
  expect(rows).toEqual([head, ['1', '12', '23/2026/QĐST-DS\n41/2026/QĐST-DS'], ['2', '13', '']])
})

it('continues a note with a decision number on the next page', () => {
  const head = ['STT', 'Số thụ lý', 'Ghi chú']
  for (const scan of [false, true]) {
    const rows = tables(grid([head, ['1', '11/2026/TLST-DS', 'Quyết định số']], scan), grid([['', '', '23/2026/QĐST-DS'], ['2', '12/2026/TLST-DS', '']], scan)).flat()
    expect(rows.map((r) => r.map((c) => c.replace(/\s+/g, ' ')))).toEqual([head, ['1', '11/2026/TLST-DS', 'Quyết định số 23/2026/QĐST-DS'], ['2', '12/2026/TLST-DS', '']])
  }
})
