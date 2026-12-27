import { isDataRow } from '../docx/parseDocx'
import { editCell } from '../merge/edit'
import type { Row, SourceFile } from '../merge/merge'

export interface CorrectionRule {
  from: string
  to: string
  wordIndex?: number
}

export interface FindSimilarExcept {
  origin?: Row['origin']
  col?: number
  cellText?: string
}

export interface SimilarMatch {
  origin: Row['origin']
  col: number
  before: string
  after: string
  exact: boolean
}

export const CORRECTIONS_STORAGE_KEY = 'docsheet.corrections.v1'
export const MAX_REMEMBERED_RULES = 200
export const CORRECTIONS_CHANGE_EVENT = 'docsheet-corrections-change'

const WORD_CHAR = '[\\p{L}\\p{M}\\p{N}_]'
const WORD_START_RE = /^[\p{L}\p{M}\p{N}_]/u
const WORD_END_RE = /[\p{L}\p{M}\p{N}_]$/u
const PUNCT_RE = /[^\p{L}\p{M}\p{N}]/u
const DIGIT_RE = /\p{N}/u
const ROW_NUM_RE = /^\d+\.?$/

const escapeRegex = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

function trimMatchingPunct(from: string, to: string): { from: string; to: string } {
  let f = from
  let t = to
  while (f.length > 0 && t.length > 0 && f[0] === t[0] && PUNCT_RE.test(f[0])) {
    f = f.slice(1)
    t = t.slice(1)
  }
  while (f.length > 0 && t.length > 0 && f[f.length - 1] === t[t.length - 1] && PUNCT_RE.test(f[f.length - 1])) {
    f = f.slice(0, -1)
    t = t.slice(0, -1)
  }
  return { from: f.trim(), to: t.trim() }
}

function isValidRule(from: string, to: string): boolean {
  if (!from || !to || from === to) return false
  if (DIGIT_RE.test(from) || DIGIT_RE.test(to)) return false
  return true
}

/** Extract a 1–3 contiguous-word correction rule when word count matches, or undefined. */
export function correctionOf(before: string, after: string): CorrectionRule | undefined {
  const wordsA = before.normalize('NFC').trim().split(/\s+/).filter(Boolean)
  const wordsB = after.normalize('NFC').trim().split(/\s+/).filter(Boolean)
  if (!wordsA.length || wordsA.length !== wordsB.length) return undefined

  let first = -1
  let last = -1
  for (let i = 0; i < wordsA.length; i++) {
    if (wordsA[i] !== wordsB[i]) {
      if (first < 0) first = i
      last = i
    }
  }
  if (first < 0) return undefined
  if (last - first + 1 > 3) return undefined
  for (let i = first; i <= last; i++) {
    if (wordsA[i] === wordsB[i]) return undefined
  }

  const trimmed = trimMatchingPunct(wordsA.slice(first, last + 1).join(' '), wordsB.slice(first, last + 1).join(' '))
  if (!isValidRule(trimmed.from, trimmed.to)) return undefined
  // Only identical cells can replay the position of a repeated name.
  const text = wordsA.join(' ')
  if (text.indexOf(trimmed.from) !== text.lastIndexOf(trimmed.from)) {
    return { ...trimmed, wordIndex: first }
  }
  return trimmed
}

export function headerLengthOf(table: string[][]): number {
  const i = table.findIndex((r) => {
    const stt = (r[0] ?? '').trim()
    if (ROW_NUM_RE.test(stt)) return true
    if (!/^(?:[lI|]\.?)?$/.test(stt)) return false
    // Check for a case number even when OCR misreads 1 and the number is zero-padded.
    return isDataRow(['', ...r.slice(1).map((c) => c.replace(/^\s*0+(?=\d)/, ''))])
  })
  return i < 0 ? Math.min(1, table.length) : i
}

function sameOrigin(a: Row['origin'], b: Row['origin']): boolean {
  return a.file === b.file && a.section === b.section && a.table === b.table && a.row === b.row
}

/** Find unconfirmed OCR data cells matching `rule.from` on Unicode word boundaries without digits in the match span. */
export function findSimilar(
  files: readonly SourceFile[],
  rule: CorrectionRule,
  except?: FindSimilarExcept,
): SimilarMatch[] {
  const from = rule.from.normalize('NFC').trim()
  const to = rule.to.normalize('NFC').trim()
  if (!isValidRule(from, to)) return []

  const core = from.split(/\s+/).map(escapeRegex).join('\\s+')
  const prefix = WORD_START_RE.test(from) ? `(?<!${WORD_CHAR})` : ''
  const suffix = WORD_END_RE.test(from) ? `(?!${WORD_CHAR})` : ''
  const re = new RegExp(`${prefix}${core}${suffix}`, 'gu')
  const exactTarget = (except?.cellText ?? from).normalize('NFC').trim()

  const matches: SimilarMatch[] = []
  for (let fi = 0; fi < files.length; fi++) {
    const file = files[fi]
    for (let si = 0; si < file.sections.length; si++) {
      const section = file.sections[si]
      for (let ti = 0; ti < section.tables.length; ti++) {
        const tableConfs = section.confs?.[ti]
        if (!tableConfs) continue
        const table = section.tables[ti]
        const headerLen = headerLengthOf(table)
        const sttCol = (table[0]?.[0] ?? '').normalize('NFC').trim().toLocaleLowerCase('vi') === 'stt'

        for (let row = headerLen; row < table.length; row++) {
          const cells = table[row]
          const confRow = tableConfs[row]
          if (!cells || !confRow) continue
          const origin: Row['origin'] = { file: fi, section: si, table: ti, row }

          for (let col = 0; col < cells.length; col++) {
            if (sttCol && col === 0) continue
            if (except?.origin && except.col === col && sameOrigin(origin, except.origin)) continue

            const ocr = confRow[col]
            // Only unconfirmed OCR cells: edited cells keep `src` but drop `conf`.
            if (!ocr || !Array.isArray(ocr.src) || ocr.src.length === 0 || ocr.conf === undefined) continue

            const rawText = cells[col] ?? ''
            const text = rawText.normalize('NFC')
            if (!text) continue
            const exact = exactTarget.length > 0 && text.trim() === exactTarget

            re.lastIndex = 0
            const ranges: { start: number; end: number }[] = []
            let m: RegExpExecArray | null
            while ((m = re.exec(text)) !== null) {
              const start = m.index
              const end = start + m[0].length
              // Expand over non-whitespace to avoid touching codes like "12/2026/TLST-HS" or "Hinh-1".
              let spanStart = start
              while (spanStart > 0 && !/\s/u.test(text[spanStart - 1])) spanStart--
              let spanEnd = end
              while (spanEnd < text.length && !/\s/u.test(text[spanEnd])) spanEnd++
              if (DIGIT_RE.test(text.slice(spanStart, spanEnd))) continue
              if (exact && rule.wordIndex !== undefined) {
                const index = text.slice(0, spanStart).match(/\S+/g)?.length ?? 0
                if (index !== rule.wordIndex) continue
              }
              ranges.push({ start, end })
            }
            if (!ranges.length) continue

            let after = ''
            let cursor = 0
            for (const r of ranges) {
              after += text.slice(cursor, r.start) + to
              cursor = r.end
            }
            after += text.slice(cursor)
            if (after === text) continue

            matches.push({
              origin,
              col,
              before: rawText,
              after,
              exact,
            })
          }
        }
      }
    }
  }
  return matches
}

export function applyRule<T extends SourceFile>(
  files: T[],
  targets: readonly Pick<SimilarMatch, 'origin' | 'col' | 'after'>[],
): T[] {
  let next = files
  for (const t of targets) {
    next = editCell(next, t.origin, t.col, t.after)
  }
  return next
}

export function describeMatchCell(
  files: readonly SourceFile[],
  match: SimilarMatch,
): { section: string; stt: string; column: string } {
  const sec = files[match.origin.file]?.sections[match.origin.section]
  const table = sec?.tables[match.origin.table] ?? []
  const headerLen = headerLengthOf(table)
  const column =
    table
      .slice(0, headerLen)
      .map((r) => r[match.col] ?? '')
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim() || `Cột ${match.col + 1}`
  return {
    section: sec?.title ?? '',
    stt: table[match.origin.row]?.[0] ?? '',
    column,
  }
}

function normalizeRulesList(items: unknown[]): CorrectionRule[] {
  const byFrom = new Map<string, CorrectionRule>()
  for (const item of items) {
    if (typeof item !== 'object' || item === null || Array.isArray(item)) continue
    const rec = item as Record<string, unknown>
    if (typeof rec.from !== 'string' || typeof rec.to !== 'string') continue
    const from = rec.from.normalize('NFC').trim()
    const to = rec.to.normalize('NFC').trim()
    if (!isValidRule(from, to)) continue
    byFrom.delete(from)
    byFrom.set(from, { from, to })
  }
  const all = [...byFrom.values()]
  return all.length > MAX_REMEMBERED_RULES ? all.slice(all.length - MAX_REMEMBERED_RULES) : all
}

export function parseRememberedRules(raw: string): CorrectionRule[] {
  try {
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return []
    return normalizeRulesList(parsed)
  } catch {
    return []
  }
}

export function loadRememberedRules(storage?: Storage): CorrectionRule[] {
  let target = storage
  if (!target) {
    try {
      target = typeof localStorage !== 'undefined' ? localStorage : undefined
    } catch {
      return []
    }
  }
  if (!target) return []
  try {
    const raw = target.getItem(CORRECTIONS_STORAGE_KEY)
    if (!raw) return []
    return parseRememberedRules(raw)
  } catch {
    return []
  }
}

export function saveRememberedRules(rules: CorrectionRule[], storage?: Storage, strict = false): CorrectionRule[] {
  const clean = normalizeRulesList(rules)
  try {
    const target = storage ?? localStorage
    if (clean.length) target.setItem(CORRECTIONS_STORAGE_KEY, JSON.stringify(clean))
    else target.removeItem(CORRECTIONS_STORAGE_KEY)
  } catch (e) {
    if (strict) throw e
    return clean
  }
  if (!storage && typeof window !== 'undefined') {
    window.dispatchEvent(new Event(CORRECTIONS_CHANGE_EVENT))
  }
  return clean
}

export function addRememberedRule(rules: CorrectionRule[], rule: CorrectionRule): CorrectionRule[] {
  return normalizeRulesList([...rules, rule])
}

export function removeRememberedRule(rules: CorrectionRule[], from: string): CorrectionRule[] {
  const target = from.normalize('NFC').trim()
  return rules.filter((r) => r.from.normalize('NFC').trim() !== target)
}
