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

const kids = (el: Element, name?: string) =>
  Array.from(el.childNodes).filter(
    (n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name),
  )
const child = (el: Element | undefined, name: string) => (el ? kids(el, name)[0] : undefined)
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
      else if (ln === 'delText' || ln === 'instrText') continue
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
  for (const tr of kids(tbl, 'tr')) {
    const row: string[] = []
    let own = false // row has at least one cell that is not a vertical-merge continuation
    const cells = kids(tr, 'tc').concat(
      // cells wrapped in content controls
      kids(tr, 'sdt').flatMap((s) => kids(child(s, 'sdtContent') ?? s, 'tc')),
    )
    // gridBefore: leading empty grid columns
    const before = Number(attr(child(child(tr, 'trPr'), 'gridBefore'), 'val') ?? 0)
    for (let i = 0; i < before; i++) row.push('')
    for (const tc of cells) {
      const tcPr = child(tc, 'tcPr')
      const span = Number(attr(child(tcPr, 'gridSpan'), 'val') ?? 1) || 1
      const vm = child(tcPr, 'vMerge')
      const col = row.length
      let text = textOf(tc)
      if (vm && attr(vm, 'val') !== 'restart') text = inData ? (rows[rows.length - 1]?.[col] ?? '') : ''
      else own = true
      row.push(text)
      for (let i = 1; i < span; i++) row.push('')
    }
    inData ||= /^\d+\.?$/.test(row[0] ?? '')
    if (rows.length && (!own || (!inData && row.every((c) => !c)))) continue
    if (cells.length === 1 && Math.max(gridCols, row.length) > 1 && row[0]) spanRows.add(rows.length)
    rows.push(row)
  }
  const width = Math.max(0, ...rows.map((r) => r.length))
  for (const r of rows) while (r.length < width) r.push('')
  return { rows, spanRows }
}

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

const numbered = (row: string[]) => /^\d+\.?$/.test((row[0] ?? '').trim()) && !isColumnNumbers(row)

export function firstDataRow(rows: Table, end: number, start = 0) {
  while (start < end && !numbered(rows[start])) start++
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

  // flatten body, unwrapping content controls (w:sdt)
  const blocks: Element[] = []
  const flat = (el: Element) => {
    for (const c of kids(el)) {
      if (c.localName === 'sdt') flat(child(c, 'sdtContent') ?? c)
      else if (c.localName === 'p' || c.localName === 'tbl') blocks.push(c)
    }
  }
  flat(body)

  const items: Item[] = blocks.map((b) => {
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
  const name = label && editDistance(label[1], 'tham phan') <= 1 && text.slice(label[0].length).replace(/ ?\([^)]*\)$/, '').replace(/[ .:;,-]+$/, '')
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
function assignJudges(items: Item[]): Item[] {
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
    let head = rows.findIndex((r, i) => numbered(r) || isJudgeRow(r) || isSection(r, i))
    if (head < 0) head = Math.min(1, rows.length)
    if (list && head > 0 && !isListHeader(rows[0]) && !sameHeader(rows[0])) head = 0
    const header = rows.slice(0, head)
    const firstCase = rows.slice(head).find(numbered)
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
      if (numbered(r)) {
        list!.last = Number.parseInt(r[0])
        fresh = false
      }
      const cells = [...r, ...Array(Math.max(0, width - r.length)).fill('')]
      const isCase = numbered(r) || r.slice(1).filter((v) => v.trim()).length >= 2 // not a signature or a total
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

/** Group extracted blocks/items into sections, splitting merged section rows and joining page-split tables. */
export function buildSections(source: Item[]): Section[] {
  const items = assignJudges(source)
  const sections: (Section & { level: number })[] = []
  let current: Section | null = null
  let lastPara = ''
  const hasHeadings = items.some((i) => i.kind === 'h')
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
  const addTable = (t: Table, c?: TableConfs, minRows = 2) => {
    const prev = current?.tables.at(-1)
    // table split across pages: no header, first cell is a row number, same width → continue previous
    if (current && prev && t.length && numbered(t[0]) && t[0].length === prev[0].length) {
      const index = current.tables.length - 1
      if (c || current.confs?.[index]) {
        const prevC = tableConfs(current, index)
        while (prevC.length < prev.length) prevC.push([])
        prevC.push(...(c ?? t.map(() => [])))
      }
      prev.push(...t)
      return
    }
    // a real data table has a header plus at least one row; 1-row tables are letterheads/signatures
    if (t.length < minRows) return
    if (!current) {
      if (hasHeadings) return // tables above the first heading: letterhead (cơ quan / quốc hiệu)
      open(lastPara.length <= 120 ? lastPara : '')
    }
    current!.tables.push(t.slice())
    if (c) tableConfs(current!, current!.tables.length - 1).push(...c)
  }

  for (const it of items) {
    if (it.kind === 'h') {
      pendingHeader = undefined
      open(it.h.title, it.h.level)
      continue
    }
    if (it.kind === 'p') {
      if (it.text) lastPara = it.text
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
      )
    }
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

async function readDocumentXml(data: ArrayBuffer | Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(data)
  const xml = await zip.file('word/document.xml')?.async('string')
  if (!xml) throw new Error('Không đọc được nội dung Word (chỉ hỗ trợ .docx)')
  return xml
}

// "I. ", "1. ", multi-level "1.1. " / "2.2) "
const NUM_PREFIX = /^\s*(?:([IVXLC]+|\d{1,2})\s*[.)\-:–]\s*)+/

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
      name = parts.join(' ').slice(0, maxLen).trim()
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
