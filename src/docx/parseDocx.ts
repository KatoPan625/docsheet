import JSZip from 'jszip'

export type Table = string[][]
export interface CellOcr {
  conf?: number
  /** Table cell bounds in points, zero-based page. */
  src: { page: number; x: number; y: number; w: number; h: number }[]
}
export type TableConfs = (CellOcr | undefined)[][]
export interface Section {
  title: string
  tables: Table[]
  confs?: TableConfs[]
}

// "I. Hình sự", "II - Hành chính", "1. Dân sự"
export const ROMAN = /^\s*([IVXLC]+)\s*[.)\-:–]\s*\S/
export const ARABIC = /^\s*(\d{1,2})\s*[.)\-:–]\s*\S/
// Quốc hiệu, tiêu ngữ, nơi nhận and signatures: tables used for layout, matched without accents
const LAYOUT_LINE = /^\W*(?:cong hoa xa hoi|dang cong san viet nam|doc lap\s*[-–—]\s*tu do|noi nhan\s*:)/m
/** The first row says so, as data can hold the same words ("1 Độc Lập - Hà Nội"). */
/** "Số hồ sơ | Người nhận | Ký, ghi rõ họ tên" is a register to sign, not a signature block. */
const signColumn = (head: string[]) => head.some((c) => SIGN.test(fold(c))) && head.some((c) => c.trim() && !SIGN.test(fold(c)))
const SIGN = /^\W*(?:(?:chu |da )?ky|dong dau)\b/
const isLayoutTable = (rows: Table) =>
  !rows.some((r) => r.some((c) => CASE_NUMBER.test(c.normalize('NFC')))) &&
  (LAYOUT_LINE.test(fold((rows[0] ?? []).join('\n'))) || (/^\W*(?:chu )?ky\b.*ghi ro ho/m.test(fold(rows.flat().join('\n'))) && !signColumn(rows[0])))
// "A. Người giữ chức vụ", "B.1. Văn bản đến"
const LETTER = /^\s*[A-Z](?:\.\d{1,2})*\s*[.)]\s*\S/

const kids = (el: Element, name?: string) =>
  Array.from(el.childNodes).filter(
    (n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name),
  )
const child = (el: Element | undefined, name: string) => (el ? kids(el, name)[0] : undefined)
/** Children in document order, also those wrapped in content controls (w:sdt). */
const unwrapped = (el: Element, ...names: string[]): Element[] =>
  kids(el).flatMap((c) => {
    if (c.localName === 'sdt') return unwrapped(child(c, 'sdtContent') ?? c, ...names)
    return c.localName === 'customXml' ? unwrapped(c, ...names) : names.includes(c.localName) ? [c] : []
  })
const attr = (el: Element | undefined, name: string) =>
  el?.getAttribute('w:' + name) ?? el?.getAttribute(name) ?? null

/** Text of a paragraph/cell: w:t joined, w:br → newline, paragraphs → newline. */
function textOf(el: Element): string {
  let out = ''
  const walk = (n: Element) => {
    for (const c of kids(n)) {
      const ln = c.localName
      if (ln === 't') out += c.textContent ?? ''
      else if (ln === 'tab') out += ' '
      else if (ln === 'br' || ln === 'cr') out += '\n'
      else if (ln === 'noBreakHyphen') out += '-'
      // deleted or moved-away text, field codes, and the second copy of a text box for old Word versions
      else if (ln === 'delText' || ln === 'instrText' || ln === 'moveFrom' || ln === 'Fallback') continue
      else {
        walk(c)
        if (ln === 'p') out += '\n'
      }
    }
  }
  walk(el)
  return out
    .split('\n')
    .map((s) => s.replace(/[ \t ]+/g, ' ').trim())
    .filter(Boolean)
    .join('\n')
}

export interface HeadingInfo {
  level: number // 1 = top (roman / Heading1), 2 = arabic / Heading2
  title: string
}

export type ColumnLine = { text: string; bold: boolean }
export interface WordColumns {
  left: ColumnLine[]
  right: ColumnLine[]
  fraction: number
}

export type Item = (
  | { kind: 'h'; h: HeadingInfo }
  | { kind: 'p'; text: string; joinNext?: boolean; bold?: boolean; center?: boolean; firstLine?: number; right?: number }
  | { kind: 't'; rows: Table; spanRows: Set<number>; confs?: TableConfs; widths?: number[]; pageIndex?: number; headerCount?: number }
) & { columns?: WordColumns }

function headingOf(p: Element, text: string): HeadingInfo | null {
  if (!text || text.length > 150 || text.includes('\n')) return null
  const pPr = child(p, 'pPr')
  const style = (attr(child(pPr, 'pStyle'), 'val') ?? '').toLowerCase()
  const hm = style.match(/heading\s*(\d)|^(\d)$/) // "Heading1", custom "1"
  if (hm) return { level: Number(hm[1] ?? hm[2]), title: text }
  if (style === 'title') return null
  if (ROMAN.test(text)) return { level: 1, title: text }
  const runs = Array.from(p.getElementsByTagName('w:r'))
  const textRuns = runs.filter((r) => (r.textContent ?? '').trim())
  const bold =
    textRuns.length > 0 &&
    textRuns.every((r) => {
      const b = child(child(r, 'rPr'), 'b')
      return b && attr(b, 'val') !== '0' && attr(b, 'val') !== 'false'
    })
  // shortcut: bold set only via paragraph style (styles.xml) is not detected; refine with real samples
  if (bold && ARABIC.test(text)) return { level: 2, title: text }
  if (bold && child(pPr, 'numPr')) return { level: 2, title: text } // Word auto-numbering
  return null
}

/**
 * Table → grid. gridSpan fills extra cells with "". vMerge continue copies the cell above in data rows,
 * but stays "" in the header block (a 2-line merged header must not repeat its titles).
 */
function parseTable(tbl: Element): { rows: Table; spanRows: Set<number> } {
  const rows: Table = []
  const spanRows = new Set<number>() // rows that are a single cell spanning the whole table
  const gridCols = kids(child(tbl, 'tblGrid') ?? tbl, 'gridCol').length
  let inData = false // passed the first row numbered "1", "2"... in column 1
  const mergeStart: number[] = [] // by column: the row where the vertical merge began
  const below: [number, number][] = [] // merged cells whose merge began under the first row
  for (const tr of unwrapped(tbl, 'tr')) {
    if (child(child(tr, 'trPr'), 'del')) continue // row deleted with tracked changes
    const row: string[] = []
    let own = false // row has at least one cell that is not a vertical-merge continuation
    const merged: number[] = []
    const cells = unwrapped(tr, 'tc')
    // gridBefore: leading empty grid columns
    const before = Number(attr(child(child(tr, 'trPr'), 'gridBefore'), 'val') ?? 0)
    for (let i = 0; i < before; i++) row.push('')
    for (const tc of cells) {
      const tcPr = child(tc, 'tcPr')
      const span = Number(attr(child(tcPr, 'gridSpan'), 'val') ?? 1) || 1
      const vm = child(tcPr, 'vMerge')
      const col = row.length
      let text = textOf(tc)
      if (vm && attr(vm, 'val') !== 'restart') {
        text = inData ? (rows[rows.length - 1]?.[col] ?? '') : ''
        if (mergeStart[col] > 0) merged.push(col)
      } else {
        own = true
        mergeStart[col] = rows.length
      }
      row.push(text)
      for (let i = 1; i < span; i++) row.push('')
    }
    inData ||= /^\d+\.?$/.test(row[0] ?? '')
    if (rows.length && (!own || (!inData && row.every((c) => !c)))) continue
    if (cells.length === 1 && Math.max(gridCols, row.length) > 1 && row[0]) spanRows.add(rows.length)
    for (const col of merged) below.push([rows.length, col])
    rows.push(row)
  }
  // a list without numbers: only its first row is the header
  if (!inData) for (const [r, c] of below) rows[r][c] ||= rows[r - 1][c]
  const width = columnCount(rows)
  for (const r of rows) while (r.length < width) r.push('')
  return { rows, spanRows }
}

/** Not Math.max(...rows): a list of 130 000 rows overflows the call stack. */
export const columnCount = (rows: Table) => rows.reduce((n, r) => Math.max(n, r.length), 0)

export const isSectionRow = (text: string) =>
  ROMAN.test(text) ||
  ARABIC.test(text) ||
  (/\p{L}/u.test(text) && text === text.toLocaleUpperCase('vi') && text.length <= 80)

/** "STT", "TT", "Số TT" in the first cell: the heading row of a numbered list. */
export const isListHeader = (row: string[]) => /^(stt|tt|số\s*tt)$/i.test((row[0] ?? '').normalize('NFC').trim())

/** Index of the "STT" row above the first numbered case; -1 when there is none (a code "TT" in the data is not a heading). */
export function listHeaderIndex(rows: Table): number {
  const first = firstDataRow(rows, rows.length)
  const i = rows.findIndex(isListHeader)
  return first < rows.length && i < first ? i : -1
}

/** The one text of a row that has no other text (merged cells repeat it); else ''. */
export function onlyText(row: string[]): string {
  const values = new Set(row.map((v) => v.trim()).filter(Boolean))
  return values.size === 1 && row[0]?.trim() ? row[0].trim() : ''
}

export const isColumnNumbers = (row: string[]) =>
  row.length > 1 && row.every((c, k) => c.trim() === String(k + 1))

export const numbered = (row: string[]) => /^\d+\.?$/.test((row[0] ?? '').trim()) && !isColumnNumbers(row)

/** A case whose STT was left blank or misread on a scan ("]", "l" for 1): "| 9901/2025/TLST-DS | …", "| 9921 ngày 10/10/2026 | …". */
const CASE_NUMBER = /^\s*[1-9]\d*\s*(?:\/\s*\d{4}\s*\/|[\s,;]\s*(?:ngày\s*)?\d{1,2}\/\d{1,2}\/\d{4})/i
export const isDataRow = (row: string[]) => numbered(row) || (/^(?:[^\p{L}\d]*|[lIi])$/u.test((row[0] ?? '').trim()) && row.some((c) => CASE_NUMBER.test(c.normalize('NFC'))))

/** "1 | 2 | 3" numbers the columns, unless case 2 follows it: then it is case 1. */
const numberedAt = (rows: Table, i: number) =>
  numbered(rows[i]) || (rows[i].length <= 5 && isColumnNumbers(rows[i]) && !!rows[i + 1] && numbered(rows[i + 1]) && Number.parseInt(rows[i + 1][0]) === 2)
export const startsData = (rows: Table, i: number) => isDataRow(rows[i]) || numberedAt(rows, i)

export function firstDataRow(rows: Table, end: number, start = 0) {
  while (start < end && !startsData(rows, start)) start++
  return start
}

/** Shared source ranges keep OCR cells and search records on the same rows. */
export function sectionParts({ rows, spanRows }: Extract<Item, { kind: 't' }>) {
  const breaks = [...spanRows].filter((i) => isSectionRow(rows[i]?.[0] ?? '')).sort((a, b) => a - b)
  if (!breaks.length) return []
  let headerStart = 0
  let headerEnd = firstDataRow(rows, breaks[0])
  const parts = []
  if (headerEnd < breaks[0]) {
    parts.push({ title: '', headerStart, headerEnd, start: headerEnd, end: breaks[0] })
  }
  for (const [i, b] of breaks.entries()) {
    let start = b + 1
    const end = breaks[i + 1] ?? rows.length
    // A section can introduce its own header, shared until the next explicit one.
    if (start < end && (isListHeader(rows[start]) || isColumnNumbers(rows[start]))) {
      headerStart = start
      headerEnd = firstDataRow(rows, end, start)
      // Without a numbered boundary, only the explicit header is certain.
      if (headerEnd === end) {
        headerEnd = start + 1
        if (headerEnd < end && isColumnNumbers(rows[headerEnd])) headerEnd++
      }
      start = headerEnd
    }
    parts.push({ title: rows[b][0], headerStart, headerEnd, start, end })
  }
  return parts
}

/** Parse document.xml into sections. A table belongs to the nearest heading above it. */
export function parseDocumentXml(xml: string): Section[] {
  return buildSections(documentXmlToItems(xml))
}

export function documentXmlToItems(xml: string): Item[] {
  // drop the <?xml …?> declaration: some generators write version='1.0' (single quotes) which not every parser accepts
  const doc = new DOMParser().parseFromString(xml.replace(/^﻿?\s*<\?xml[^>]*\?>/, ''), 'application/xml')
  const body = doc.getElementsByTagName('w:body')[0]
  if (!body) throw new Error('File Word không hợp lệ (không có w:body)')

  const items: Item[] = unwrapped(body, 'p', 'tbl').map((b) => {
    if (b.localName === 'tbl') return { kind: 't', ...parseTable(b) }
    const text = textOf(b)
    const h = headingOf(b, text)
    return h ? { kind: 'h', h } : { kind: 'p', text }
  })
  return items
}

/**
 * Judge name of a "THẨM PHÁN …" title, without a note such as "(12 vụ)"; undefined for any other text.
 * OCR often reads other tone marks ("THÁM PHÁN"), so the label is matched without them, and one wrong
 * letter is accepted ("THẲẮM PHÁN"): a missed title gives its cases to the judge above.
 */
export function judgeOf(title: string): string | undefined {
  const text = title.normalize('NFC').replace(/\s+/g, ' ').trim()
  const label = /^(\p{L}+ \p{L}+) ?:? /u.exec(fold(text))
  const name = label && editDistance(label[1], 'tham phan') <= 1 && text.slice(label[0].length).replace(/ ?\([^)]*\)$/, '').replace(/ ?[-–—:] ?\d+ (?:hồ sơ|vụ|án|việc)(?!\p{L}).*$/iu, '').replace(/[ .:;,-]+$/, '')
  // every word starts with a capital: "Thẩm phán đã nghỉ hưu" is not a name
  return name && /^\p{Lu}[\p{L}.]*(?: \p{Lu}[\p{L}.]*){0,7}$/u.test(name) ? titleCase(name) : undefined
}

const JUDGE_HEADING = 'THẨM PHÁN'
const judgeColumn = (header: Table) =>
  (header[0] ?? []).findIndex((_, c) => /tham\s+phan/.test(fold(header.map((r) => r[c] ?? '').join(' ').normalize('NFC'))))
const soleText = (row: string[]) => {
  const values = new Set(row.map((v) => v.trim()).filter(Boolean))
  return values.size === 1 ? [...values][0] : ''
}
/** Judge of a title row. In a scan a letter can pass for a column line and cut the title: "THẨM PHÁN LÊ T," | ".N MẪU". */
const judgeOfRow = (row: string[], scan: boolean) =>
  judgeOf(soleText(row)) ?? (scan && !numbered(row) ? judgeOf(row.map((v) => v.replace(/[^\p{L}\p{M}\s]/gu, '')).join('').trim()) : undefined)
type TableItem = Extract<Item, { kind: 't' }>

/**
 * "THẨM PHÁN NGUYỄN VĂN A" above that judge's cases, as a row or a paragraph, is a group inside one list:
 * drop the title and write the name into a "THẨM PHÁN" column of every case below it, across page breaks.
 */
function assignJudges(source: Item[]): Item[] {
  // the title of a judge's group may use a heading style
  const items = source.map((i): Item => (i.kind === 'h' && judgeOf(i.h.title) ? { kind: 'p', text: i.h.title } : i))
  if (!items.some((i) => (i.kind === 'p' ? !!judgeOf(i.text) : i.kind === 't' && i.rows.some((r) => judgeOfRow(r, !!i.confs))))) return items

  const out: Item[] = []
  let judge = ''
  let sectionsFirst: boolean | undefined // "I. HÌNH SỰ" stands above the judges: a new section ends the judge's group
  let list: { header: Table; width: number; own: number; table?: TableItem; last: number } | undefined
  let textBetween = false
  let fresh = false // the judge was named after the last case, so a new header belongs to that judge
  const newSection = () => {
    sectionsFirst ??= !judge
    if (sectionsFirst) judge = ''
  }

  for (const it of items) {
    if (it.kind === 'h') {
      newSection()
      if (list) list.table = undefined
      out.push(it)
      continue
    }
    if (it.kind === 'p') {
      const name = judgeOf(it.text)
      if (name) {
        judge = name
        fresh = true
        sectionsFirst ??= false
        continue
      }
      textBetween ||= !!it.text.trim()
      out.push(it)
      continue
    }

    const { rows, spanRows, confs } = it
    const isJudgeRow = (r: string[]) => !!judgeOfRow(r, !!confs)
    // Header: the lines above the first case or judge. A later page has one only if it repeats the "STT" line.
    const sameHeader = (r: string[]) => !!list?.header.length && r.join('|') === list.header[0].join('|')
    const isSection = (r: string[], i: number) => spanRows.has(i) && isSectionRow(r[0] ?? '')
    let head = rows.findIndex((r, i) => startsData(rows, i) || isJudgeRow(r) || isSection(r, i))
    if (head < 0) head = Math.min(1, rows.length)
    if (list && head > 0 && !isListHeader(rows[0]) && !sameHeader(rows[0])) head = 0
    const header = rows.slice(0, head)
    const firstCase = rows.find((_, i) => i >= head && numberedAt(rows, i))
    if (list && head > 0 && textBetween && !fresh && /^0*1\.?$/.test(firstCase?.[0]?.trim() ?? '') && list.last >= 1 && !isJudgeRow(rows[head])) {
      // another list with its own title, header and numbering
      judge = ''
      list = undefined
    }
    textBetween = false
    if (!list && !judge && !rows.some(isJudgeRow)) {
      out.push(it)
      continue
    }

    const continues = list?.table && list.width >= (rows[0]?.length ?? 0) && (!head || sameHeader(rows[0]))
    if (!continues) {
      const kept: Table = head ? header : (list?.header ?? [])
      const width = Math.max(rows[0]?.length ?? 0, kept[0]?.length ?? 0)
      list = { header: kept, width, own: judgeColumn(kept.length ? kept : rows.filter(isListHeader).slice(0, 1)), last: list?.last ?? 0 }
      const top = kept.map((r, i) => (list!.own < 0 ? [...r, i ? '' : JUDGE_HEADING] : [...r]))
      list.table = { ...it, rows: top, spanRows: new Set([...spanRows].filter((i) => i < head)), confs: undefined }
      if (confs) list.table.confs = top.map((_, i) => (head ? [...(confs[i] ?? [])] : []))
      out.push(list.table)
    }
    const { table, width, own } = list!
    const target = table!
    for (let i = head; i < rows.length; i++) {
      const r = rows[i]
      const name = judgeOfRow(r, !!confs)
      if (name) {
        judge = name
        fresh = true
        sectionsFirst ??= false
        continue
      }
      const section = isSection(r, i)
      if (section) newSection()
      if (numberedAt(rows, i)) {
        list!.last = Number.parseInt(r[0])
        fresh = false
      }
      const cells = [...r, ...Array(Math.max(0, width - r.length)).fill('')]
      const isCase = isDataRow(r) || r.slice(1).filter((v) => v.trim()).length >= 2 // not a signature or a total
      if (isListHeader(r)) {
        // a second list lower in the same sheet
        if (!fresh && /^0*1\.?$/.test(rows.slice(i + 1).find((x) => numbered(x) || isJudgeRow(x))?.[0]?.trim() ?? '')) judge = ''
        if (own < 0) cells.push(JUDGE_HEADING)
      } else if (own < 0) cells.push(isCase && !section ? judge : '')
      else if (isCase && !section && !cells[own]?.trim()) cells[own] = judge
      if (spanRows.has(i)) target.spanRows.add(target.rows.length)
      if (confs || target.confs) {
        target.confs ??= []
        while (target.confs.length < target.rows.length) target.confs.push([])
        target.confs.push([...(confs?.[i] ?? [])])
      }
      target.rows.push(cells)
    }
  }
  return out
}

const APPENDIX = /^phu luc (?:so )?(\d{1,3}|[ivxl]+)(?![\p{L}\p{N}])[\s.:–—-]*/u

/** "PHỤ LỤC 01 - Sở A", "PHỤ LỤC 02 - Sở B" close above their tables: each is a section, though its table repeats the header.
 * A single appendix keeps the title of its list. */
function appendixTitles(items: Item[]): Map<Item, string> {
  const found: { item: Item; no: string; name: string; scan: boolean }[] = []
  items.forEach((item, i) => {
    if (item.kind !== 'p' || item.text.length > 150) return
    const text = item.text.normalize('NFC').replace(/\s+/g, ' ').trim()
    const m = APPENDIX.exec(fold(text))
    if (!m) return
    const near = items.slice(i + 1).filter((x) => x.kind !== 'p' || x.text).slice(0, 5)
    const t = near.findIndex((x) => x.kind !== 'p')
    const table = near[t]
    const lines = near.slice(0, Math.max(t, 0)).map((x) => (x.kind === 'p' ? x.text.trim() : ''))
    if (table?.kind !== 't' || lines.some((l) => APPENDIX.test(fold(l)))) return
    const own = text.slice(m[0].length)
    const name = /\p{L}/u.test(own) && !/^\W*(?:ban hanh |kem )/.test(fold(own)) ? '' : lines.find((l) => l.length <= 120 && isSectionRow(l))
    found.push({ item, no: m[1], name: name === undefined ? text : name ? `${text.slice(0, m[0].length).replace(/[\s.:–—-]+$/, '')} - ${name}` : text, scan: !!table.confs })
  })
  // the title repeated on every page of the appendix
  const titles = found.filter((a, i) => a.no !== found[i - 1]?.no)
  if (titles.length < 2) return new Map()
  // a scan reads "327" between 31 and 33
  titles.forEach((a, i) => {
    const [before, after] = [Number(titles[i - 1]?.no), Number(titles[i + 1]?.no)]
    if (a.scan && /^\d+$/.test(a.no) && after === before + 2 && Number(a.no) !== before + 1) a.name = a.name.replace(/\d+/, String(before + 1).padStart(2, '0'))
  })
  return new Map(titles.map((a) => [a.item, a.name]))
}

/** Group extracted blocks/items into sections, splitting merged section rows and joining page-split tables. */
export function buildSections(source: Item[]): Section[] {
  const items = assignJudges(source)
  const sections: (Section & { level: number })[] = []
  let current: Section | null = null
  let lastPara = ''
  let listTitle = '' // the last title-like line since the previous table, for lists above the first heading
  const hasHeadings = items.some((i) => i.kind === 'h')
  const appendices = appendixTitles(items)
  // A scan without headings stays one list: its page title is misread in another way on each page.
  let aboveHeadings = hasHeadings || !items.some((i) => i.kind === 't' && i.confs)
  const open = (title: string, level = 0) => {
    sections.push({ title, tables: [], level })
    current = sections[sections.length - 1]
  }
  const tableConfs = (section: Section, index: number) => {
    section.confs ??= []
    while (section.confs.length <= index) section.confs.push([])
    return section.confs[index]
  }
  let pendingHeader: Table | undefined
  let named = false // an appendix has opened the section of the next table
  const addTable = (t: Table, c?: TableConfs, minRows = 2, inSection = false) => {
    const prev = current?.tables.at(-1)
    if (named) inSection = true
    // numbered from 1 again: another list, not the next page of the previous one
    const restarts = aboveHeadings && !inSection && /^0*1\.?$/.test(t.find(numbered)?.[0].trim() ?? '')
    // table split across pages: no header, first cell is a row number, same width → continue previous
    if (current && prev && t.length && !(restarts && listTitle) && numbered(t[0]) && t[0].length === prev[0].length) {
      const index = current.tables.length - 1
      if (c || current.confs?.[index]) {
        const prevC = tableConfs(current, index)
        while (prevC.length < prev.length) prevC.push([])
        for (const row of c ?? t.map(() => [])) prevC.push(row)
      }
      for (const row of t) prev.push(row)
      return
    }
    // a real data table has a header plus at least one row; 1-row tables without a number are letterheads/signatures
    if (t.length < minRows && !(t.length && numbered(t[0]) && /\p{L}/u.test(t[0].slice(1).join('')))) return
    // Above the first heading a table under a title is a section; a scan may misread the quốc hiệu, so there only a numbered list is
    if (aboveHeadings && !inSection && (isListHeader(t[0]) || t.some(numbered) || (!c && lastPara && !isLayoutTable(t)))) {
      if (!prev || listTitle || restarts || t[0].join('|') !== prev[0].join('|')) open(listTitle || (lastPara.length <= 120 ? lastPara : ''))
    } else if (!current) {
      if (hasHeadings || (!isListHeader(t[0]) && !t.some(numbered) && isLayoutTable(t))) return // letterhead (cơ quan / quốc hiệu)
      open(listTitle || (lastPara.length <= 120 ? lastPara : ''))
    }
    named = false
    current!.tables.push(t.slice())
    if (c) tableConfs(current!, current!.tables.length - 1).push(...c)
  }

  for (const it of items) {
    if (it.kind === 'h') {
      pendingHeader = undefined
      aboveHeadings = false
      named = false
      open(it.h.title, it.h.level)
      continue
    }
    if (it.kind === 'p') {
      const appendix = appendices.get(it)
      if (appendix) {
        pendingHeader = undefined
        listTitle = ''
        lastPara = appendix
        named = true
        open(appendix)
        continue
      }
      if (it.text) lastPara = it.text
      if (it.text.length <= 120 && (isSectionRow(it.text) || LETTER.test(it.text))) listTitle = it.text
      continue
    }
    const parts = sectionParts(it)
    const pending = pendingHeader
    pendingHeader = undefined
    if (!parts.length) {
      if (pending && it.rows.length && numbered(it.rows[0]) && (!pending.length || pending[0].length === it.rows[0].length)) {
        addTable([...pending, ...it.rows], it.confs && [...pending.map(() => []), ...it.confs], 1)
      } else {
        addTable(it.rows, it.confs)
      }
      listTitle = ''
      continue
    }
    const prev = (current as Section | null)?.tables.at(-1)
    const n = prev ? firstDataRow(prev, prev.length) : 0
    const previous = pending ?? (prev && prev.slice(0, n === prev.length ? 1 : n))
    for (const { title, headerStart, headerEnd, start, end } of parts) {
      if (title) open(title)
      else if (!current) open(lastPara.length <= 120 ? lastPara : '')
      const hasNumber = start < end && numbered(it.rows[start])
      let header = it.rows.slice(headerStart, headerEnd)
      let headerC = it.confs?.slice(headerStart, headerEnd)
      if ((title || pending) && !header.length && (hasNumber || start === end) && previous?.[0]?.length === it.rows[0].length) {
        header = previous
        headerC = header.map(() => [])
      }
      if (start === end) {
        if (end === it.rows.length) pendingHeader = header
        continue
      }
      addTable(
        [...header, ...it.rows.slice(start, end)],
        it.confs && [...(headerC ?? []), ...it.confs.slice(start, end)],
        hasNumber ? 1 : 2,
        true,
      )
    }
    listTitle = ''
  }

  // Headings without tables are dropped, except siblings of table headings
  // ("Danh sách hồ sơ tạm đình chỉ …: Không có.") so every report yields the same sheets.
  const lead = (t: string) => t.replace(/^[^\p{L}\d]+/u, '').split(/\s+/).slice(0, 2).join(' ').toLowerCase()
  const owners = sections.filter((s) => s.tables.length)
  const result: Section[] = sections
    .filter((s) => s.tables.length || owners.some((o) => o.level === s.level && lead(o.title) === lead(s.title)))
    .map(({ title, tables, confs }) => (confs ? { title, tables, confs } : { title, tables }))
  result.forEach((s, i) => (s.title = s.title.replace(/[\s:]+$/, '') || `Mục ${i + 1}`))
  return result
}

export async function parseDocx(data: ArrayBuffer | Uint8Array): Promise<Section[]> {
  return parseDocumentXml(await readDocumentXml(data))
}

export async function readDocxItems(data: ArrayBuffer | Uint8Array): Promise<Item[]> {
  return documentXmlToItems(await readDocumentXml(data))
}

export async function openDocx(data: ArrayBuffer | Uint8Array): Promise<{ zip: JSZip; xml: string }> {
  const zip = await JSZip.loadAsync(data).catch((cause) => {
    throw new Error('Không đọc được file Word. File có thể bị hỏng hoặc được bảo vệ bằng mật khẩu.', { cause })
  })
  const xml = await zip.file('word/document.xml')?.async('string')
  if (!xml) throw new Error('Không đọc được nội dung Word (chỉ hỗ trợ .docx)')
  return { zip, xml }
}

const readDocumentXml = async (data: ArrayBuffer | Uint8Array) => (await openDocx(data)).xml

// "I. ", "1. ", multi-level "1.1. " / "2.2) "
const NUM_PREFIX = /^\s*(?:(?:([IVXLC]+|\d{1,2})\s*[.)\-:–]\s*)+|[A-Z](?:\.\d{1,2})*\s*[.)]\s+)/

/**
 * Sheet names "1. …", "2. …" without the title's own numbering. Excel (maxLen 31): illegal chars removed and,
 * if a name is too long, the leading words shared by every title ("Danh sách hồ sơ …") are dropped, then it is
 * cut at a word boundary without a dangling number/preposition. Google (maxLen 100) keeps the full title. Unique.
 */
export function sheetNames(titles: string[], maxLen = 31): string[] {
  const excel = maxLen <= 31
  const clean = titles.map((t) => {
    const n = t.replace(NUM_PREFIX, '').replace(/[\s:]+$/, '')
    return (excel ? n.replace(/[\\/?*[\]:]/g, ' ') : n).replace(/\s+/g, ' ').trim().replace(/^'+|'+$/g, '')
  })
  let words = clean.map((t) => t.split(' '))
  if (words.length > 1 && clean.some((t, i) => `${i + 1}. ${t}`.length > maxLen)) {
    let head = 0
    while (words.every((w) => w.length > head + 1 && w[head] === words[0][head])) head++
    words = words.map((w) => w.slice(head))
  }
  const used = new Set<string>()
  return words.map((w, i) => {
    let rest = w.join(' ')
    rest = rest.charAt(0).toLocaleUpperCase('vi') + rest.slice(1)
    let name = `${i + 1}. ${rest}`.trim()
    if (name.length > maxLen) {
      const parts = name.split(' ')
      while (parts.length > 2 && parts.join(' ').length > maxLen) parts.pop()
      while (parts.length > 2 && /^(\d+|trước|sau|từ|đến|ngày|và|của|theo)$/i.test(parts.at(-1)!)) parts.pop()
      name = parts.join(' ').slice(0, maxLen).trim().replace(/'+$/, '') // Excel refuses a quote at the end
    }
    for (let k = 2; used.has(name.toLowerCase()); k++) name = name.slice(0, maxLen - 4) + ` (${k})`
    used.add(name.toLowerCase())
    return name
  })
}

export interface ReportInfo {
  judge?: string // "Họ và tên Thẩm phán: …" (several judges joined by "; ")
  unit?: string // "Đơn vị (1): …"
}

export const titleCase = (s: string) =>
  s === s.toLocaleUpperCase('vi') ? s.toLocaleLowerCase('vi').replace(/(^|\s)\p{L}/gu, (c) => c.toLocaleUpperCase('vi')) : s

/** Letters to insert, delete or replace to turn `a` into `b`. */
export function editDistance(a: string, b: string): number {
  let prev = Array.from({ length: b.length + 1 }, (_, j) => j)
  for (let i = 1; i <= a.length; i++) {
    const row = [i]
    for (let j = 1; j <= b.length; j++) {
      row[j] = Math.min(prev[j] + 1, row[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1))
    }
    prev = row
  }
  return prev[b.length]
}

/** Lower case without Vietnamese diacritics, one char per UTF-16 unit so indices map back to the original. */
export const fold = (s: string) =>
  s
    .split('')
    .map((c) => (c.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[đĐ]/, 'd')[0] ?? c).toLowerCase())
    .join('')

/**
 * Extract judge and unit from plain text lines ("Họ và tên Thẩm phán: X   Đơn vị (1): Y").
 * Labels are matched without diacritics (OCR often reads "Thâm phán"); values keep the original text.
 */
export function reportInfoFromLines(lines: string[]): ReportInfo {
  for (const raw of lines) {
    const text = raw.normalize('NFC').replace(/\s+/g, ' ').trim()
    const m = /ho va ten tham phan\s*:\s*(.*?)\s*(?:[.,;]?\s*don vi[^:]*:\s*(.*))?$/d.exec(fold(text))
    if (!m?.indices) continue
    const at = (g: number) => (m.indices![g] ? text.slice(m.indices![g]![0], m.indices![g]![1]) : undefined)
    const judge = at(1)!.replace(/[\s.,;:]+$/, '')
    const unit = at(2)?.replace(/[\s.]+$/, '')
    return { judge: judge ? titleCase(judge) : undefined, unit: unit || undefined }
  }
  return {}
}

/** Read the report header line "Họ và tên Thẩm phán: X   Đơn vị (1): Y". */
export function reportInfo(xml: string): ReportInfo {
  const doc = new DOMParser().parseFromString(xml.replace(/^﻿?\s*<\?xml[^>]*\?>/, ''), 'application/xml')
  return reportInfoFromLines(Array.from(doc.getElementsByTagName('w:p')).map((p) => textOf(p)))
}

/** .docx → sections + report header info. */
export async function parseDocxFile(data: ArrayBuffer | Uint8Array): Promise<{ sections: Section[]; info: ReportInfo }> {
  const xml = await readDocumentXml(data)
  return { sections: parseDocumentXml(xml), info: reportInfo(xml) }
}
