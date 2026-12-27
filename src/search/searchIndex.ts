import { firstDataRow, fold, isColumnNumbers, isSectionRow, judgeOf, listHeaderIndex, onlyText, sectionParts, type Item, type Section, type Table } from '../docx/parseDocx'
import { headerCount } from '../excel/xlsx'
import { COURT_REPORT, detectRoles, type Template } from '../report/template'

const CELL_SEP = '\x1f'
const COMBINING_MARKS = /[\u0300-\u036f]/g
const NUMERIC_LIKE = /^\d+(?:[/.-]\d+)*(?:\/[a-z0-9-]+)?$/
const STT_HEADER = /^(?:stt|tt)$/

export type SearchFileInput =
  | { path: string; kind: 'items'; items: Item[] }
  | { path: string; kind: 'sections'; sections: Section[] }

export interface TextRange {
  start: number
  end: number
}

export interface QueryTerm {
  raw: string
  folded: string
  accented: string
  quoted: boolean
  numericStart: boolean
  numericEnd: boolean
}

export interface IndexedRecord {
  id: string
  fileId: string
  filePath: string
  fileOrder: number
  recordOrder: number
  kind: 'row' | 'paragraph'
  section: string
  stt: string
  cells: string[]
  colHeaders: string[]
  rawHeader: string[][]
  caseNoCol: number
  foldedRow: string
  accentedRow: string
  foldedCaseNo: string
}

export interface IndexedFile {
  id: string
  path: string
  order: number
  records: IndexedRecord[]
}

export interface SearchIndex {
  files: IndexedFile[]
  template: Template
}

export interface MatchedCell {
  col: number
  header: string
  text: string
  ranges: TextRange[]
}

export interface SearchHit {
  id: string
  fileId: string
  filePath: string
  kind: 'row' | 'paragraph'
  section: string
  stt: string
  cells: string[]
  colHeaders: string[]
  matchedCells: MatchedCell[]
  exactCount: number
  caseNoMatch: boolean
}

export interface SearchOptions {
  limit?: number
  template?: Template
  includeRanges?: boolean
}

export interface SearchResult {
  hits: SearchHit[]
  total: number
  fileCount: number
}

const isCombiningCode = (code: number) => code >= 0x0300 && code <= 0x036f
const isDigitCode = (code: number) => code >= 48 && code <= 57
const isDigitAt = (s: string, index: number) => index >= 0 && index < s.length && isDigitCode(s.charCodeAt(index))
const isWhitespaceChar = (ch: string) => /\s/.test(ch)

/** Normalize NFC before fold because parseDocx.fold iterates UTF-16 units and leaves NFD marks intact. */
export function normalizeFolded(s: string): string {
  return fold(s.normalize('NFC').replace(COMBINING_MARKS, ''))
    .replace(/\s+/g, ' ')
    .trim()
}

export function normalizeAccented(s: string): string {
  return s.normalize('NFC').toLocaleLowerCase('vi').replace(/\s+/g, ' ').trim()
}

/** Build folded text alongside [start, end) ranges in the original string for each folded UTF-16 unit. */
export function normalizeFoldedWithMap(orig: string): { folded: string; starts: number[]; ends: number[] } {
  let folded = ''
  const starts: number[] = []
  const ends: number[] = []
  let pendingWsStart = -1
  let pendingWsEnd = -1
  let i = 0

  while (i < orig.length) {
    const ch = orig[i]
    if (isWhitespaceChar(ch)) {
      let j = i + 1
      while (j < orig.length && isWhitespaceChar(orig[j])) j++
      if (folded.length > 0 && pendingWsStart < 0) {
        pendingWsStart = i
        pendingWsEnd = j
      } else if (pendingWsStart >= 0) {
        pendingWsEnd = j
      }
      i = j
      continue
    }

    if (pendingWsStart >= 0) {
      folded += ' '
      starts.push(pendingWsStart)
      ends.push(pendingWsEnd)
      pendingWsStart = -1
      pendingWsEnd = -1
    }

    const code = orig.charCodeAt(i)
    let j = i + 1
    if (code >= 0xd800 && code <= 0xdbff && j < orig.length) {
      const next = orig.charCodeAt(j)
      if (next >= 0xdc00 && next <= 0xdfff) j++
    }
    while (j < orig.length && isCombiningCode(orig.charCodeAt(j))) j++

    const cluster = orig.slice(i, j)
    const fld = fold(cluster.normalize('NFC').replace(COMBINING_MARKS, ''))
    for (let k = 0; k < fld.length; k++) {
      folded += fld[k]
      starts.push(i)
      ends.push(j)
    }
    i = j
  }

  return { folded, starts, ends }
}

const isNumericLike = (folded: string) => NUMERIC_LIKE.test(folded)

export function parseQuery(rawQuery: string): QueryTerm[] {
  const terms: QueryTerm[] = []
  const seen = new Set<string>()
  const push = (raw: string, quoted: boolean) => {
    const folded = normalizeFolded(raw)
    if (!folded) return
    const accented = normalizeAccented(raw)
    const key = `${quoted ? '1' : '0'}\0${folded}\0${accented}`
    if (seen.has(key)) return
    seen.add(key)
    const words = quoted ? folded.split(' ') : [folded]
    terms.push({
      raw: raw.trim(),
      folded,
      accented,
      quoted,
      numericStart: isNumericLike(words[0]),
      numericEnd: isNumericLike(words[words.length - 1]) && isDigitAt(folded, folded.length - 1),
    })
  }

  let i = 0
  while (i < rawQuery.length) {
    while (i < rawQuery.length && isWhitespaceChar(rawQuery[i])) i++
    if (i >= rawQuery.length) break
    if (rawQuery[i] === '"') {
      const close = rawQuery.indexOf('"', i + 1)
      if (close < 0) {
        push(rawQuery.slice(i + 1), true)
        break
      }
      push(rawQuery.slice(i + 1, close), true)
      i = close + 1
      continue
    }
    let j = i
    while (j < rawQuery.length && !isWhitespaceChar(rawQuery[j]) && rawQuery[j] !== '"') j++
    push(rawQuery.slice(i, j), false)
    i = j
  }
  return terms
}

function hasTermMatch(haystack: string, needle: string, numericStart: boolean, numericEnd: boolean): boolean {
  if (!needle) return false
  let from = 0
  while (from <= haystack.length - needle.length) {
    const pos = haystack.indexOf(needle, from)
    if (pos < 0) return false
    const leftOk = !numericStart || !isDigitAt(haystack, pos - 1)
    const rightOk = !numericEnd || !isDigitAt(haystack, pos + needle.length)
    if (leftOk && rightOk) return true
    from = pos + 1
  }
  return false
}

function findRangesInCell(text: string, terms: QueryTerm[]): TextRange[] {
  if (!text || !terms.length) return []
  const { folded, starts, ends } = normalizeFoldedWithMap(text)
  if (!folded) return []
  const raw: TextRange[] = []
  for (const term of terms) {
    const needle = term.folded
    let from = 0
    while (from <= folded.length - needle.length) {
      const pos = folded.indexOf(needle, from)
      if (pos < 0) break
      const leftOk = !term.numericStart || !isDigitAt(folded, pos - 1)
      const rightOk = !term.numericEnd || !isDigitAt(folded, pos + needle.length)
      if (leftOk && rightOk) {
        raw.push({ start: starts[pos], end: ends[pos + needle.length - 1] })
      }
      from = pos + 1
    }
  }
  if (raw.length <= 1) return raw
  raw.sort((a, b) => a.start - b.start || a.end - b.end)
  const merged: TextRange[] = [raw[0]]
  for (let i = 1; i < raw.length; i++) {
    const last = merged[merged.length - 1]
    if (raw[i].start <= last.end) last.end = Math.max(last.end, raw[i].end)
    else merged.push(raw[i])
  }
  return merged
}

const cleanTitle = (s: string) => s.replace(/\s+/g, ' ').replace(/[\s:]+$/, '').trim()
const isFilledRow = (row: string[]) => row.some((c) => c.trim())
const tableWidth = (rows: Table) => rows.reduce((width, row) => Math.max(width, row.length), 0)
const searchHeaderCount = (rows: Table) => firstDataRow(rows, headerCount(rows), 1)

function buildColHeaders(headerRows: string[][], width: number): string[] {
  if (!headerRows.length) return Array.from({ length: width }, (_, c) => `Cột ${c + 1}`)
  const filledTop = headerRows[0].map((v) => v.replace(/\s+/g, ' ').trim())
  const cols: string[] = []
  for (let c = 0; c < width; c++) {
    const parts: string[] = []
    for (let r = 0; r < headerRows.length; r++) {
      let val = (headerRows[r][c] ?? '').replace(/\s+/g, ' ').trim()
      if (r === 0 && !val && headerRows.length > 1 && (headerRows[1][c] ?? '').trim()) {
        // Carry left merged parent header down when row 0 cell is blank due to gridSpan.
        for (let prev = c - 1; prev >= 0; prev--) {
          if (filledTop[prev]) {
            val = filledTop[prev]
            break
          }
          if (!(headerRows[1][prev] ?? '').trim()) break
        }
      }
      if (val && parts[parts.length - 1] !== val) parts.push(val)
    }
    cols.push(parts.join(' - ') || `Cột ${c + 1}`)
  }
  return cols
}

function detectSttCol(colHeaders: string[]): number {
  if (!colHeaders.length) return -1
  const folded = normalizeFolded(colHeaders[0]).replace(/\./g, '')
  return STT_HEADER.test(folded) ? 0 : -1
}

function extractStt(row: string[], sttCol: number): string {
  if (sttCol >= 0) return (row[sttCol] ?? '').trim()
  const first = (row[0] ?? '').trim()
  return /^\d+\.?$/.test(first) ? first : ''
}

function dedupeMergedExcelHeader(rows: Table, hCount: number): Table {
  if (hCount !== 2 || rows.length < 2) return rows
  const width = Math.max(rows[0].length, rows[1].length)
  const copy = rows.map((r) => [...r])
  const top = copy[0]
  const bot = copy[1]
  for (let c = width - 1; c >= 0; c--) {
    if ((bot[c] ?? '') === (top[c] ?? '')) bot[c] = ''
    else if (c > 0 && (top[c] ?? '') === (top[c - 1] ?? '')) top[c] = ''
  }
  return copy
}

export function indexFile(
  input: SearchFileInput,
  fileId: string,
  fileOrder: number,
  template: Template = COURT_REPORT,
): IndexedFile {
  const records: IndexedRecord[] = []
  let recordOrder = 0

  const addParagraph = (text: string, section: string) => {
    const clean = text.replace(/\r?\n/g, ' ').replace(/\s+/g, ' ').trim()
    if (!clean) return
    const foldedRow = normalizeFolded(clean)
    if (!foldedRow) return
    records.push({
      id: `${fileId}:${recordOrder}`,
      fileId,
      filePath: input.path,
      fileOrder,
      recordOrder: recordOrder++,
      kind: 'paragraph',
      section,
      stt: '',
      cells: [clean],
      colHeaders: ['Nội dung'],
      rawHeader: [],
      caseNoCol: -1,
      foldedRow,
      accentedRow: normalizeAccented(clean),
      foldedCaseNo: '',
    })
  }

  const addTableRows = (
    rows: Table,
    rawHeader: string[][],
    colHeaders: string[],
    sttCol: number,
    caseNoCol: number,
    section: string,
  ) => {
    const width = colHeaders.length
    // Cases listed under "THẨM PHÁN …" are found by that name too.
    let judge = judgeOf(section) ? section : ''
    for (const [ri, rawRow] of rows.entries()) {
      if (!isFilledRow(rawRow)) continue
      const group = onlyText(rawRow)
      if (judgeOf(group)) {
        judge = cleanTitle(group)
        // the name itself is a result only when no case below carries it
        const next = rows.slice(ri + 1).find(isFilledRow)
        if (next && !onlyText(next)) continue
      } else if (group && isSectionRow(group)) judge = ''
      const cells = Array.from({ length: width }, (_, c) => (rawRow[c] ?? '').trim())
      const foldedCells = cells.map(normalizeFolded)
      if (!foldedCells.some(Boolean)) continue
      const foldedRow = [...foldedCells, normalizeFolded(judge)].join(CELL_SEP)
      const accentedRow = [...cells, judge].map(normalizeAccented).join(CELL_SEP)
      records.push({
        id: `${fileId}:${recordOrder}`,
        fileId,
        filePath: input.path,
        fileOrder,
        recordOrder: recordOrder++,
        kind: 'row',
        section: judge || section,
        stt: extractStt(cells, sttCol),
        cells,
        colHeaders,
        rawHeader,
        caseNoCol,
        foldedRow,
        accentedRow,
        foldedCaseNo: caseNoCol >= 0 ? (foldedCells[caseNoCol] ?? '') : '',
      })
    }
  }

  const prepareTableMeta = (headerRows: string[][], width: number) => {
    const colHeaders = buildColHeaders(headerRows, width)
    const sttCol = detectSttCol(colHeaders)
    const caseNoCol = detectRoles(headerRows, template).caseNo
    return { rawHeader: headerRows, colHeaders, sttCol, caseNoCol }
  }

  if (input.kind === 'items') {
    let currentSection = ''
    let lastTableMeta: ReturnType<typeof prepareTableMeta> | null = null
    let lastTableWidth = 0
    let pendingPara: string[] = []
    let lastRowJudge = false // the current judge already has cases

    const flushPara = () => {
      if (!pendingPara.length) return
      addParagraph(pendingPara.join(' '), currentSection)
      pendingPara = []
    }

    for (const item of input.items) {
      if (item.kind === 'h') {
        flushPara()
        lastTableMeta = null
        lastTableWidth = 0
        const title = cleanTitle(item.h.title)
        if (title) {
          addParagraph(title, item.h.level > 1 ? currentSection : '')
          currentSection = title
        }
        continue
      }

      if (item.kind === 'p') {
        const text = item.text.trim()
        if (!text) {
          flushPara()
          continue
        }
        lastTableMeta = null
        lastTableWidth = 0
        if (judgeOf(text)) {
          flushPara()
          currentSection = cleanTitle(text)
        }
        pendingPara.push(text)
        if (!item.joinNext) flushPara()
        continue
      }

      flushPara()
      const rows = item.rows
      if (!rows.length) continue
      const width = tableWidth(rows)
      if (!width) continue

      const parts = sectionParts(item)
      if (parts.length) {
        lastRowJudge = true
        for (const { title, headerStart, headerEnd, start, end } of parts) {
          if (title) currentSection = cleanTitle(title)
          const meta: ReturnType<typeof prepareTableMeta> =
            headerStart === headerEnd && lastTableMeta && lastTableWidth === width
              ? lastTableMeta
              : prepareTableMeta(rows.slice(headerStart, headerEnd), width)
          lastTableMeta = meta
          lastTableWidth = width
          addTableRows(rows.slice(start, end), meta.rawHeader, meta.colHeaders, meta.sttCol, meta.caseNoCol, currentSection)
        }
        continue
      }

      const firstCell = (rows[0]?.[0] ?? '').trim()
      const continuesPrev = Boolean(lastTableMeta && lastTableWidth === width && /^\d+\.?$/.test(firstCell))
      if (continuesPrev && lastTableMeta) {
        addTableRows(rows, lastTableMeta.rawHeader, lastTableMeta.colHeaders, lastTableMeta.sttCol, lastTableMeta.caseNoCol, currentSection)
      } else {
        let hCount = Math.max(0, Math.min(rows.length, item.headerCount ?? searchHeaderCount(rows)))
        if (hCount < rows.length && isColumnNumbers(rows[hCount])) hCount++
        const headerRows = rows.slice(0, hCount)
        const meta = prepareTableMeta(headerRows, width)
        // Another list that starts again at 1 does not belong to the last judge of the list before it.
        if (judgeOf(currentSection) && lastRowJudge && /^0*1\.?$/.test((rows[hCount]?.[0] ?? '').trim())) currentSection = ''
        lastTableMeta = meta
        lastTableWidth = width
        addTableRows(rows.slice(hCount), meta.rawHeader, meta.colHeaders, meta.sttCol, meta.caseNoCol, currentSection)
      }
    }
    flushPara()
  } else {
    for (const sec of input.sections) {
      let sectionTitle = cleanTitle(sec.title)
      for (const rawRows of sec.tables) {
        let start = rawRows.findIndex(isFilledRow)
        if (start < 0) continue

        let exported = false
        const nonEmptyInFirst = rawRows[start].map((v) => v.trim()).filter(Boolean)
        const uniqueFirst = new Set(nonEmptyInFirst)
        if (uniqueFirst.size === 1) {
          let nextStart = start + 1
          while (nextStart < rawRows.length && !isFilledRow(rawRows[nextStart])) nextStart++
          const hasMultiColBelow =
            nextStart < rawRows.length && rawRows[nextStart].filter((v) => v.trim()).length >= 2
          if (hasMultiColBelow) {
            exported = start === 0 && nextStart > 1
            sectionTitle = cleanTitle(nonEmptyInFirst[0])
            start = nextStart
          }
        }

        // Letterhead above the "STT" row is text, not column headings.
        const list = listHeaderIndex(rawRows)
        if (list > start) {
          for (const row of rawRows.slice(start, list)) addParagraph([...new Set(row)].join(' '), '')
          start = list
        }

        const sliced = rawRows.slice(start)
        const group = sliced.findIndex((r, i) => i > 0 && judgeOf(onlyText(r)))
        const hCount = Math.min(group > 0 ? group : sliced.length, searchHeaderCount(sliced))
        const normalized = exported ? dedupeMergedExcelHeader(sliced, hCount) : sliced
        const width = tableWidth(normalized)
        if (!width) continue
        const headerRows = normalized.slice(0, hCount)
        const meta = prepareTableMeta(headerRows, width)
        addTableRows(normalized.slice(hCount), meta.rawHeader, meta.colHeaders, meta.sttCol, meta.caseNoCol, sectionTitle)
      }
    }
  }

  return { id: fileId, path: input.path, order: fileOrder, records }
}

export function createSearchIndex(inputs: SearchFileInput[], template: Template = COURT_REPORT): SearchIndex {
  return {
    files: inputs.map((input, i) => indexFile(input, `f${i + 1}`, i, template)),
    template,
  }
}

export function search(index: SearchIndex, query: string, opts?: SearchOptions): SearchResult {
  const terms = parseQuery(query)
  if (!terms.length) return { hits: [], total: 0, fileCount: 0 }

  const activeTemplate = opts?.template ?? index.template
  const sameTemplate = activeTemplate === index.template
  const roleCache = sameTemplate ? null : new WeakMap<string[][], number>()

  const getCaseNoCol = (rec: IndexedRecord): number => {
    if (rec.kind !== 'row' || !rec.rawHeader.length) return -1
    if (sameTemplate || !roleCache) return rec.caseNoCol
    const cached = roleCache.get(rec.rawHeader)
    if (cached !== undefined) return cached
    const col = detectRoles(rec.rawHeader, activeTemplate).caseNo
    roleCache.set(rec.rawHeader, col)
    return col
  }

  const matches: { rec: IndexedRecord; exactCount: number; caseNoMatch: boolean }[] = []
  const fileIds = new Set<string>()

  for (const file of index.files) {
    for (const rec of file.records) {
      let ok = true
      for (let t = 0; t < terms.length; t++) {
        const term = terms[t]
        if (!hasTermMatch(rec.foldedRow, term.folded, term.numericStart, term.numericEnd)) {
          ok = false
          break
        }
      }
      if (!ok) continue

      let exactCount = 0
      for (let t = 0; t < terms.length; t++) {
        const term = terms[t]
        if (hasTermMatch(rec.accentedRow, term.accented, term.numericStart, term.numericEnd)) {
          exactCount++
        }
      }

      let caseNoMatch = false
      const caseNoCol = getCaseNoCol(rec)
      if (caseNoCol >= 0) {
        const caseNoText = sameTemplate
          ? rec.foldedCaseNo
          : normalizeFolded(rec.cells[caseNoCol] ?? '')
        if (caseNoText) {
          for (let t = 0; t < terms.length; t++) {
            const term = terms[t]
            if (hasTermMatch(caseNoText, term.folded, term.numericStart, term.numericEnd)) {
              caseNoMatch = true
              break
            }
          }
        }
      }

      fileIds.add(rec.fileId)
      matches.push({ rec, exactCount, caseNoMatch })
    }
  }

  matches.sort(
    (a, b) =>
      b.exactCount - a.exactCount ||
      (b.caseNoMatch ? 1 : 0) - (a.caseNoMatch ? 1 : 0) ||
      a.rec.fileOrder - b.rec.fileOrder ||
      a.rec.recordOrder - b.rec.recordOrder,
  )

  const total = matches.length
  const sliced = opts?.limit !== undefined ? matches.slice(0, Math.max(0, opts.limit)) : matches
  const includeRanges = opts?.includeRanges !== false

  const hits: SearchHit[] = sliced.map(({ rec, exactCount, caseNoMatch }) => {
    const matchedCells: MatchedCell[] = []
    if (includeRanges) {
      for (let col = 0; col < rec.cells.length; col++) {
        const text = rec.cells[col]
        const ranges = findRangesInCell(text, terms)
        if (ranges.length) {
          matchedCells.push({
            col,
            header: rec.colHeaders[col] ?? `Cột ${col + 1}`,
            text,
            ranges,
          })
        }
      }
    }
    return {
      id: rec.id,
      fileId: rec.fileId,
      filePath: rec.filePath,
      kind: rec.kind,
      section: rec.section,
      stt: rec.stt,
      cells: rec.cells,
      colHeaders: rec.colHeaders,
      matchedCells,
      exactCount,
      caseNoMatch,
    }
  })

  return { hits, total, fileCount: fileIds.size }
}
