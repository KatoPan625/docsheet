import ExcelJS from 'exceljs'
import { margin, sectionsToDocx, type CellStyle, type WordSection, type WordTable } from '../docx/writeDocx'
import { cellText, displayValue } from './cellText'
import { loadWorkbook } from './loadWorkbook'
import { fitTable, FONT_SIZES, lineCount, textWidth } from './textWidth'
import { headerCount, type Merge } from './xlsx'

interface Counts {
  hidden: number
  empty: number
  rows: number
  cols: number
  missing: number
  small: string[]
  outside: string[]
}

function visible(first: number, last: number, hidden: Set<number>) {
  const indices: number[] = []
  for (let n = first; n <= last; n++) if (!hidden.has(n)) indices.push(n)
  return indices
}

function include(box: Merge, r: number, c: number) {
  box.r0 = Math.min(box.r0, r)
  box.r1 = Math.max(box.r1, r)
  box.c0 = Math.min(box.c0, c)
  box.c1 = Math.max(box.c1, c)
}

const uncounted = (cell: ExcelJS.Cell) => cell.type === ExcelJS.ValueType.Formula && cell.result == null

function bounds(ws: ExcelJS.Worksheet, counts: Counts) {
  // eachRow skips styled blank rows, including hidden ones with borders.
  const model = ws.model as ExcelJS.WorksheetModel & { rows: { number: number, hidden: boolean }[] }
  const hiddenRows = new Set(model.rows.filter(row => row.hidden).map(row => row.number))
  const hiddenCols = new Set<number>()
  ws.columns?.forEach((col, i) => {
    if (col.hidden) hiddenCols.add(i + 1)
  })
  const outside = new Set<number>()
  // Columns outside the print area are helper columns. Rows below it are often cases added later, so they stay.
  const printed = (ws.pageSetup.printArea ?? '').split('&&').map(area => /^([A-Z]+)\d+:([A-Z]+)\d+$/.exec(area))
  if (printed.every(m => m !== null)) {
    const ranges = printed.map(m => [ws.getColumn(m[1]).number, ws.getColumn(m[2]).number])
    const inside = (c: number) => ranges.some(([first, last]) => c >= first && c <= last)
    const filled = new Set<number>()
    ws.eachRow((row, r) => {
      if (!hiddenRows.has(r)) row.eachCell((cell, c) => { if (!hiddenCols.has(c) && cell.master === cell && (uncounted(cell) || cellText(cell).trim())) filled.add(c) })
    })
    const dropped = [...filled].filter(c => !inside(c)).sort((a, b) => a - b)
    if (dropped.length < filled.size) {
      const count = ws.columnCount // counts every row again on each read
      for (let c = 1; c <= count; c++) if (!inside(c)) outside.add(c)
      if (dropped.length) counts.outside.push('"' + ws.name + '" cột ' + dropped.map(c => ws.getColumn(c).letter).join(', '))
    }
  }
  counts.cols += hiddenCols.size
  for (const c of outside) hiddenCols.add(c)
  const box = { r0: Infinity, r1: 0, c0: Infinity, c1: 0 }
  const missing = new Set<ExcelJS.Cell>()
  ws.eachRow((row, r) => {
    if (row.hidden) return
    row.eachCell((cell, c) => {
      if (hiddenCols.has(c)) return
      const source = cell.master
      if (uncounted(source)) missing.add(source)
      if (cellText(source).trim()) include(box, r, c)
    })
  })
  counts.rows += hiddenRows.size
  counts.missing += missing.size
  if (!box.r1) return

  const regions = model.merges.flatMap(range => {
    const [start, end] = range.split(':').map(address => ws.getCell(address).fullAddress)
    const rows = visible(start.row, end.row, hiddenRows)
    const cols = visible(start.col, end.col, hiddenCols)
    if (!rows.length || !cols.length) return []
    return [{ r0: rows[0], r1: rows.at(-1)!, c0: cols[0], c1: cols.at(-1)!, start, end }]
  })
  const included = new Set<typeof regions[number]>()
  // Expanding one edge may bring a second blank merge into the print area.
  let previous
  do {
    previous = included.size
    for (const m of regions) {
      if (m.r1 < box.r0 || m.r0 > box.r1 || m.c1 < box.c0 || m.c0 > box.c1) continue
      include(box, m.r0, m.c0)
      include(box, m.r1, m.c1)
      included.add(m)
    }
  } while (previous !== included.size)
  const cols = visible(box.c0, box.c1, hiddenCols)
  if (cols.length > 63) throw new Error('Sheet "' + ws.name + '" có ' + cols.length + ' cột đang hiện. Word hỗ trợ tối đa 63 cột.')
  // One separator suffices even when the next populated row is very far away.
  const rows: number[] = []
  let next = box.r0
  for (const { number: r, hidden } of model.rows) {
    if (r < box.r0 || r > box.r1) continue
    if (next < r) rows.push(next)
    if (!hidden) rows.push(r)
    next = r + 1
  }
  return { rows, cols, included }
}

const allBorders = { top: true, left: true, bottom: true, right: true }
function edges(cell?: ExcelJS.Cell) {
  const b = cell?.border
  return { top: !!b?.top?.style, left: !!b?.left?.style, bottom: !!b?.bottom?.style, right: !!b?.right?.style }
}

function format(cell?: ExcelJS.Cell): CellStyle {
  const value = cell && displayValue(cell)
  const { horizontal, vertical } = cell?.alignment ?? {}
  let align: CellStyle['align'] = 'left'
  if (horizontal === 'centerContinuous' || horizontal === 'distributed') align = 'center'
  else if (horizontal && horizontal !== 'fill') align = horizontal
  else if (typeof value === 'number' || value instanceof Date) align = 'right'
  else if (typeof value === 'boolean' || (value && typeof value === 'object' && 'error' in value)) align = 'center'
  return {
    align, bold: cell?.font?.bold,
    valign: vertical === 'top' || vertical === 'bottom' ? vertical : vertical ? 'center' : 'bottom',
    borders: edges(cell),
  }
}

const isNumberHeading = (s: string) => /^(stt|tt|số\s*tt)$/i.test(s.trim())

const isNumbered = (row: string[]) => /^\(?\d{1,5}[.)]*$/.test(row[0].trim())

const bordered = (style: CellStyle) => Object.values(style.borders ?? {}).some(Boolean)

const distinct = (row: string[]) => new Set(row.map(s => s.trim()).filter(Boolean)).size >= 2

const MAX_CLOSING = 12 // rows
const SIGNATURE = /^\s*(người lập|lập (biểu|bảng)|chánh án|phó chánh án|thủ trưởng|giám đốc|thư ký|(t\/?m|kt|tl)\.? |\(?ký)/im

/** Keep a short closing block, such as the signatures, on the page of the last table row. */
function keepSignature(items: WordTable[]) {
  const table = items.findLastIndex(item => item.kind === 't' && item.styles?.some(row => row.some(bordered)))
  const closing = items.slice(table + 1)
  if (table < 0 || !closing.length || closing.reduce((n, item) => n + item.rows.length, 0) > MAX_CLOSING) return
  for (const item of items.slice(table)) {
    const all = item !== items[table]
    item.rows.forEach((_, i) => { if (all || i === item.rows.length - 1) item.keepNext!.add(i) })
  }
  const end = items.at(-1)!
  const row = end.rows.length - 1
  end.keepNext!.delete(row)
  // Blank lines left for a signature must not start another page.
  end.rows[row] = end.rows[row].map(s => s.trimEnd())
}

function sheetSection(ws: ExcelJS.Worksheet, counts: Counts): WordSection | undefined {
  const area = bounds(ws, counts)
  if (!area) return
  const { rows, cols, included } = area
  const widths = cols.map(c => (ws.columns?.[c - 1]?.width ?? ws.properties.defaultColWidth ?? 8.43) * 5.25 + 3.75)
  const section: WordSection = { items: [] }
  const cells = rows.map(r => cols.map(c => ws.findCell(r, c)))
  const text = cells.map(row => row.map(cell => cell && !cell.isMerged ? cellText(cell) : ''))
  const styles = cells.map(row => row.map(format))
  const merges: Merge[] = []
  const crossed = new Set<number>()
  const rowIndex = new Map(rows.map((r, i) => [r, i]))
  for (const region of included) {
    const { start, end } = region
    const r0 = rowIndex.get(region.r0)!
    const r1 = rowIndex.get(region.r1)!
    const c0 = cols.indexOf(region.c0)
    const c1 = cols.indexOf(region.c1)
    const master = ws.getCell(start.row, start.col)
    text[r0][c0] = cellText(master)
    styles[r0][c0] = format(master)
    merges.push({ r0, r1, c0, c1 })
    const border = { top: false, bottom: false, left: false, right: false }
    for (let c = start.col; c <= end.col; c++) {
      border.top ||= edges(ws.findCell(start.row, c)).top
      border.bottom ||= edges(ws.findCell(end.row, c)).bottom
    }
    for (let r = start.row; r <= end.row; r++) {
      border.left ||= edges(ws.findCell(r, start.col)).left
      border.right ||= edges(ws.findCell(r, end.col)).right
    }
    for (let i = r0; i <= r1; i++) {
      if (i > r0) crossed.add(i)
      // docx-preview hides continuations, so the rowspan also needs the bottom edge.
      styles[i][c0].borders = { ...border, top: i === r0 && border.top, bottom: (i === r0 || i === r1) && border.bottom }
    }
  }

  const plain = !styles.some(row => row.some(bordered))
  const [first, last] = (ws.pageSetup.printTitlesRow ?? '').replaceAll('$', '').split(':').map(Number)
  function table(start: number, end: number, headers: number, grid = plain) {
    if (headers) headings.push({ r0: start, r1: start + headers - 1 })
    const formats = styles.slice(start, end)
    const data = text.slice(start, end)
    if (grid && data.length > 1 && data.some(distinct)) {
      for (const row of formats) for (const style of row) style.borders = allBorders
    }
    const item: WordTable = {
      kind: 't', rows: data, widths, spanRows: new Set(), styles: formats,
      headerCount: headers,
      // A title inside the table, such as a judge's name, must not end a page alone.
      keepNext: new Set(data.flatMap((row, i) => i < data.length - 1 && (i < headers || row.filter(s => s.trim()).length === 1) ? [i] : [])),
      merges: merges.filter(m => m.r0 >= start && m.r0 < end)
        .map(m => ({ ...m, r0: m.r0 - start, r1: m.r1 - start })),
    }
    section.items.push(item)
  }

  function block(start: number, end: number) {
    if (start === end) return
    // In a sheet without borders, the signatures must not get a grid like the tables do.
    if (plain && section.items.length && end === rows.length && end - start <= MAX_CLOSING && !text.slice(start, end).some(isNumbered) &&
      SIGNATURE.test(text.slice(start, end).flat().join('\n'))) return table(start, end, 0, false)
    // A bordered letterhead above the table is not its heading.
    const numbered = text.slice(start, Math.min(end, start + 15)).findIndex((row, i, area) => isNumberHeading(row[0]) && !area.slice(0, i).some(isNumbered) &&
      // A bare "TT" can also be a code in the data, so numbers must follow it.
      (!/^tt\W*$/i.test(row[0].trim()) || text.slice(start + i + 1, Math.min(end, start + i + 7)).some(isNumbered)))
    const offset = numbered >= 0 && !crossed.has(start + numbered) ? numbered : text.slice(start, end).findIndex(distinct)
    let headers = 0
    if (rows[start] === first) {
      while (start + headers < end && rows[start + headers] <= (last ?? first)) headers++
    } else if (offset >= 0 && !crossed.has(start + offset)) {
      if (offset) table(start, start + offset, 0)
      start += offset
      headers = isNumberHeading(text[start][0]) ? headerCount(text.slice(start, end)) : 1
      // A group title such as a person's name above the first numbered row is not a heading.
      const group = text.slice(start + 1, start + headers).findIndex((row, i) => !distinct(row) && !crossed.has(start + 1 + i))
      if (group >= 0) headers = group + 1
    }
    while (crossed.has(start + headers)) headers++
    table(start, end, headers > 5 || end - start === 1 ? 0 : headers)
  }

  const headings: { r0: number, r1: number }[] = []
  let start = 0
  text.forEach((row, i) => {
    const filled = row.filter(s => s.trim()).length
    if (!filled && !styles[i].some(bordered) && !crossed.has(i) && !crossed.has(i + 1)) {
      block(start, i)
      start = i + 1
      return
    }
    if (plain && filled !== 1) return
    row.forEach((s, c) => {
      const cell = cells[i][c]
      if (!s.trim() || !cell || cell.isMerged) return
      // A wrapped title in a narrow column would print as a tall strip, so it may spill as well.
      if (cell.alignment?.wrapText && (bordered(styles[i][c]) || lineCount(s, widths[c]) <= 4)) return
      // Excel lets text spill over bordered blanks too. Limit that to group rows, so ordinary blank cells keep their grid.
      const group = filled === 1 && s.trim().length > (ws.columns?.[cols[c] - 1]?.width ?? 8.43)
      if (bordered(styles[i][c]) && !group) return
      const value = displayValue(cell)
      if (typeof value !== 'string' && !(value && typeof value === 'object' && ('richText' in value || 'hyperlink' in value))) return
      if (cell.alignment?.horizontal && cell.alignment.horizontal !== 'left') return
      let right = c
      while (right + 1 < cols.length && !row[right + 1].trim() && !cells[i][right + 1]?.isMerged && (group || !bordered(styles[i][right + 1]))) right++
      if (right === c) return
      merges.push({ r0: i, r1: i, c0: c, c1: right })
      styles[i][c].borders = { ...styles[i][c].borders, right: styles[i][right].borders?.right }
    })
  })
  block(start, rows.length)
  // Excel does not print the sheet name. Show it only when the sheet opens with its table and has no title of its own.
  if ((plain || styles[0].some(bordered)) && (section.items[0] as WordTable).headerCount && !/^(sheet|trang tính)\s*\d*$/i.test(ws.name)) {
    section.items.unshift({ kind: 'h', h: { level: 1, title: ws.name } })
  }
  keepSignature(section.items as WordTable[])

  // Columns left at one common width, as in a new Google Sheet, say nothing about their content.
  if (new Set(widths).size === 1) {
    const spans = new Set(merges.filter(m => m.c1 > m.c0).map(m => m.r0 + ',' + m.c0))
    cols.forEach((_, c) => {
      widths[c] = text.reduce((max, row, r) => spans.has(r + ',' + c) ? max : Math.max(max, ...row[c].split('\n').map(textWidth)), 24)
      widths[c] = Math.min(widths[c], 200) + 7
    })
  }
  const inches = ws.pageSetup.margins ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 }
  const margins = { left: inches.left * 72, right: inches.right * 72, top: inches.top * 72, bottom: inches.bottom * 72 }
  const across = (margin(margins.left) + margin(margins.right)) / 20
  const landscape = ws.pageSetup.orientation === 'landscape' || widths.reduce((a, b) => a + b) > 595.28 - across
  const [width, height] = landscape ? [841.89, 595.28] : [595.28, 841.89]
  section.paper = { width, height, margins }
  const { widths: fitted, fontSize } = fitTable(text, widths, width - across, height - (margin(margins.top) + margin(margins.bottom)) / 20, merges, headings)
  for (const item of section.items) {
    if (item.kind !== 't') continue
    item.widths = fitted
    if (fontSize < FONT_SIZES[0]) (item as WordTable).fontSize = fontSize
  }
  if (fontSize < FONT_SIZES[0]) counts.small.push('"' + ws.name + '" cỡ ' + fontSize)
  return section
}

export async function xlsxToDocx(data: ArrayBuffer): Promise<{ blob: Blob, notes: string[] }> {
  const wb = await loadWorkbook(data)
  const counts: Counts = { hidden: 0, empty: 0, rows: 0, cols: 0, missing: 0, small: [], outside: [] }
  const sections: WordSection[] = []
  for (const ws of wb.worksheets) {
    if (ws.state !== 'visible') {
      counts.hidden++
      continue
    }
    const section = sheetSection(ws, counts)
    if (section) sections.push(section)
    else counts.empty++
  }
  if (!sections.length) throw new Error('File Excel không có nội dung nào đang hiện.')
  const notes: string[] = []
  const skipped = [
    counts.hidden && counts.hidden + ' sheet ẩn', counts.rows && counts.rows + ' dòng ẩn',
    counts.cols && counts.cols + ' cột ẩn', counts.empty && counts.empty + ' sheet không có chữ',
  ].filter(Boolean)
  if (skipped.length) notes.push('Đã bỏ qua ' + skipped.join(', ') + '.')
  if (counts.outside.length) notes.push('Đã bỏ cột nằm ngoài vùng in đặt trong Excel: sheet ' + counts.outside.join('; ') + '.')
  if (counts.small.length) notes.push('Đã giảm cỡ chữ cho vừa: sheet ' + counts.small.join(', ') + '.')
  if (counts.missing) notes.push(counts.missing + ' ô công thức chưa có kết quả. Mở file bằng Excel, lưu lại rồi thử lại.')
  return { blob: await sectionsToDocx(sections, { pageNumbers: true }), notes }
}
