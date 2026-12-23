import ExcelJS from 'exceljs'
import { sectionsToDocx, type CellStyle, type WordSection, type WordTable } from '../docx/writeDocx'
import { cellText, displayValue } from './cellText'
import { headerCount, type Merge } from './xlsx'

interface Counts {
  hidden: number
  empty: number
  rows: number
  cols: number
  missing: number
  small: string[]
}

const FONT_SIZES = [13, 12, 11, 10, 9]
// A sheet longer than this at size 13 gets a smaller font, down to the last size above.
const MAX_PAGES = 10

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

function bounds(ws: ExcelJS.Worksheet, counts: Counts) {
  // eachRow skips styled blank rows, including hidden ones with borders.
  const model = ws.model as ExcelJS.WorksheetModel & { rows: { number: number, hidden: boolean }[] }
  const hiddenRows = new Set(model.rows.filter(row => row.hidden).map(row => row.number))
  const hiddenCols = new Set<number>()
  ws.columns?.forEach((col, i) => {
    if (col.hidden) hiddenCols.add(i + 1)
  })
  const box = { r0: Infinity, r1: 0, c0: Infinity, c1: 0 }
  const missing = new Set<ExcelJS.Cell>()
  ws.eachRow((row, r) => {
    if (row.hidden) return
    row.eachCell((cell, c) => {
      if (hiddenCols.has(c)) return
      const source = cell.master
      if (source.type === ExcelJS.ValueType.Formula && source.result == null) missing.add(source)
      if (cellText(source).trim()) include(box, r, c)
    })
  })
  counts.rows += hiddenRows.size
  counts.cols += hiddenCols.size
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

const bordered = (style: CellStyle) => Object.values(style.borders ?? {}).some(Boolean)

// Estimated Times New Roman 13 advance of the longest unbreakable word.
function wordWidth(text: string) {
  let longest = 0
  for (const word of text.split(/\s+|(?<=-)/)) {
    let width = 0
    for (const char of word.normalize('NFC')) width += /\d/.test(char) ? 6.5 : /\p{Lu}/u.test(char) ? 9.6 : /[/.,:;|()-]/.test(char) ? 4.4 : 6.6
    longest = Math.max(longest, width)
  }
  return longest
}

/** Estimated number of lines of a cell, wrapped word by word. */
function lineCount(text: string, width: number) {
  let lines = 0
  for (const line of text.split('\n')) {
    lines++
    let used = 0
    for (const word of line.split(/(?<=[\s-])/)) {
      const w = wordWidth(word)
      if (used && used + w > width) {
        lines++
        used = 0
      }
      used += w + (/\s$/.test(word) ? 3.3 : 0)
    }
  }
  return lines
}

/** Keep Excel's proportions, but take slack from wide columns so that words and dates are not cut. */
function fitWords(widths: number[], words: number[], available: number) {
  const total = widths.reduce((a, b) => a + b)
  const mins = words.map(w => Math.min(w, available / 4))
  const needed = mins.reduce((a, b) => a + b)
  widths.forEach((w, i) => widths[i] = w * available / total)
  if (needed >= available) return mins.forEach((w, i) => widths[i] = w || 1)
  const missing = widths.reduce((sum, w, i) => sum + Math.max(0, mins[i] - w), 0)
  const slack = widths.reduce((sum, w, i) => sum + Math.max(0, w - mins[i]), 0)
  widths.forEach((w, i) => widths[i] = w < mins[i] ? mins[i] : w - (w - mins[i]) * missing / slack)
}

const distinct = (row: string[]) => new Set(row.map(s => s.trim()).filter(Boolean)).size >= 2

function sheetSection(ws: ExcelJS.Worksheet, counts: Counts): WordSection | undefined {
  const area = bounds(ws, counts)
  if (!area) return
  const { rows, cols, included } = area
  const widths = cols.map(c => (ws.columns?.[c - 1]?.width ?? ws.properties.defaultColWidth ?? 8.43) * 5.25 + 3.75)
  const landscape = ws.pageSetup.orientation === 'landscape' || widths.reduce((a, b) => a + b) > 17 * 72 / 2.54
  const section: WordSection = {
    items: [{ kind: 'h', h: { level: 1, title: ws.name } }],
    paper: landscape ? { width: 841.89, height: 595.28 } : {},
  }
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
  function table(start: number, end: number, headers: number) {
    const formats = styles.slice(start, end)
    const data = text.slice(start, end)
    if (plain && data.length > 1 && data.some(distinct)) {
      for (const row of formats) for (const style of row) style.borders = allBorders
    }
    const item: WordTable = {
      kind: 't', rows: data, widths, spanRows: new Set(), styles: formats,
      headerCount: headers,
      // A title inside the table, such as a judge's name, must not end a page alone.
      keepNext: new Set(data.flatMap((row, i) => i < data.length - 1 && row.filter(s => s.trim()).length === 1 ? [i] : [])),
      merges: merges.filter(m => m.r0 >= start && m.r0 < end)
        .map(m => ({ ...m, r0: m.r0 - start, r1: m.r1 - start })),
    }
    section.items.push(item)
  }

  function block(start: number, end: number) {
    if (start === end) return
    const offset = text.slice(start, end).findIndex(distinct)
    let headers = 0
    if (rows[start] === first) {
      while (start + headers < end && rows[start + headers] <= (last ?? first)) headers++
    } else if (offset >= 0 && !crossed.has(start + offset)) {
      if (offset) table(start, start + offset, 0)
      start += offset
      headers = /^(stt|tt|số\s*tt)$/i.test(text[start][0].trim()) ? headerCount(text.slice(start, end)) : 1
      // A group title such as a person's name above the first numbered row is not a heading.
      const group = text.slice(start + 1, start + headers).findIndex((row, i) => !distinct(row) && !crossed.has(start + 1 + i))
      if (group >= 0) headers = group + 1
    }
    while (crossed.has(start + headers)) headers++
    table(start, end, headers > 5 || end - start === 1 ? 0 : headers)
  }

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
      if (!s.trim() || !cell || cell.isMerged || cell.alignment?.wrapText) return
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
  const wide = new Set(merges.filter(m => m.c1 > m.c0).map(m => m.r0 + ',' + m.c0))
  const words = cols.map((_, c) => text.reduce((max, row, i) => wide.has(i + ',' + c) ? max : Math.max(max, wordWidth(row[c])), 0))
  const [paperWidth, paperHeight] = landscape ? [841.89, 595.28] : [595.28, 841.89]
  const available = paperWidth - 4 * 72 / 2.54
  const height = paperHeight - 4 * 72 / 2.54
  const spans = new Map(merges.map(m => [m.r0 + ',' + m.c0, m]))
  let fitted = widths
  let fontSize = FONT_SIZES[0]
  for (fontSize of FONT_SIZES) {
    const scale = fontSize / 13
    const mins = words.map(w => w && w * scale + 7)
    fitted = [...widths]
    fitWords(fitted, mins, available)
    let total = 0
    text.forEach((row, i) => {
      let lines = 1
      row.forEach((s, c) => {
        const m = spans.get(i + ',' + c)
        if (!s || (m && m.r1 > m.r0)) return
        const width = m ? fitted.slice(c, m.c1 + 1).reduce((a, b) => a + b) : fitted[c]
        lines = Math.max(lines, lineCount(s, (width - 6) / scale))
      })
      total += lines * fontSize * 1.15 + 0.5
    })
    if (total <= MAX_PAGES * height && mins.reduce((a, b) => a + b) <= available) break
  }
  for (const item of section.items) {
    if (item.kind !== 't') continue
    item.widths = fitted
    if (fontSize < FONT_SIZES[0]) (item as WordTable).fontSize = fontSize
  }
  if (fontSize < FONT_SIZES[0]) counts.small.push('"' + ws.name + '" cỡ ' + fontSize)
  return section
}

export async function xlsxToDocx(data: ArrayBuffer): Promise<{ blob: Blob, notes: string[] }> {
  const wb = new ExcelJS.Workbook()
  try {
    await wb.xlsx.load(data)
  } catch (cause) {
    throw new Error('Không đọc được file .xlsx. File có thể bị hỏng hoặc được bảo vệ bằng mật khẩu.', { cause })
  }
  const counts: Counts = { hidden: 0, empty: 0, rows: 0, cols: 0, missing: 0, small: [] }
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
  if (counts.small.length) notes.push('Đã giảm cỡ chữ cho vừa: sheet ' + counts.small.join(', ') + '.')
  if (counts.missing) notes.push(counts.missing + ' ô công thức chưa có kết quả. Mở file bằng Excel, lưu lại rồi thử lại.')
  return { blob: await sectionsToDocx(sections), notes }
}
