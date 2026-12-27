import { editDistance, fold, titleCase, type ReportInfo } from '../docx/parseDocx'
import { editCell } from '../merge/edit'
import type { SourceFile } from '../merge/merge'
import { headerLengthOf, type SimilarMatch } from './corrections'
import { detectRoles, type Template } from './template'

type OcrFile = SourceFile & { ocr?: { pagesOcred: number } }

export interface JudgeFix {
  from: string
  to: string
  /** same letters, only tone marks differ: a likely misreading. Otherwise one letter differs. */
  marksOnly: boolean
  cells: Pick<SimilarMatch, 'origin' | 'col' | 'after'>[]
  /** a person: another mark can be another name, so the user ticks it */
  person?: boolean
  files: number[] // files whose header line ("Họ và tên Thẩm phán: …") has this name
}

export const JUDGES_STORAGE_KEY = 'docsheet.judges.v1'
export const JUDGES_CHANGE_EVENT = 'docsheet-judges-change'

const clean = (s: string) => s.normalize('NFC').replace(/\s+/g, ' ').replace(/^[ .:;,-]+|[ .:;,-]+$/g, '')
const lower = (s: string) => clean(s).toLocaleLowerCase('vi')
const isName = (s: string) => /^\p{Lu}[\p{L}.]*(?: \p{Lu}[\p{L}.]*){1,7}$/u.test(s)
const isScan = (f: OcrFile) => Boolean(f.ocr?.pagesOcred)

/** One name per line; anything that is not a full name is dropped, repeats are kept once. */
export function parseJudgeNames(text: string): string[] {
  const names = new Map<string, string>()
  for (const line of text.split(/[\n;,]/)) {
    const name = titleCase(clean(line.normalize('NFC').replace(/^\s*\d+[.)]?\s+/, '').replace(/^\s*thẩm phán\s*:?\s*/i, '')))
    if (isName(name) && !names.has(lower(name))) names.set(lower(name), name)
  }
  return [...names.values()]
}

function* judgeCells(file: OcrFile, template: Template) {
  for (const [section, { tables, confs }] of file.sections.entries()) {
    for (const [table, rows] of tables.entries()) {
      const head = headerLengthOf(rows)
      const col = detectRoles(rows.slice(0, head), template).judge
      if (col < 0) continue
      for (let row = head; row < rows.length; row++) {
        const cell = confs?.[table]?.[row]?.[col]
        // an edited cell keeps `src` but drops `conf`: the user already decided
        if (cell?.src && cell.conf === undefined) continue
        yield { section, table, row, col, text: rows[row][col] ?? '' }
      }
    }
  }
}

const infoNames = (info?: ReportInfo) => (info?.judge ?? '').split(/[;,]/).map(clean).filter(Boolean)

/** Judge names of the open files that were not read by OCR. */
export function namesInTextFiles(files: readonly OcrFile[], template: Template): string[] {
  const texts = files.filter((f) => !isScan(f)).flatMap((f) => [...infoNames(f.info), ...[...judgeCells(f, template)].map((c) => clean(c.text))])
  return parseJudgeNames([...new Set(texts)].join('\n'))
}

/** The one known name that `text` is most likely a misreading of; undefined when two names fit equally well. */
export function closestJudge(text: string, known: readonly string[]): { name: string; marksOnly: boolean } | undefined {
  const value = lower(text)
  if (!value || known.some((k) => lower(k) === value)) return undefined
  const plain = fold(value)
  const near = known
    .map((name) => ({ name, letters: editDistance(plain, fold(lower(name))), marks: editDistance(value.normalize('NFD'), lower(name).normalize('NFD')) }))
    .filter((c) => c.letters <= 1)
    .sort((a, b) => a.letters - b.letters || a.marks - b.marks)
  const [best, second] = near
  if (!best || (second && second.letters === best.letters && second.marks === best.marks)) return undefined
  return { name: best.name, marksOnly: best.letters === 0 }
}

/** Names in scanned files that look like a misreading of a known judge, one entry per misread spelling. */
export function findJudgeFixes(files: readonly OcrFile[], known: readonly string[], template: Template): JudgeFix[] {
  if (!known.length) return []
  const fixes = new Map<string, JudgeFix | null>()
  const fixOf = (text: string) => {
    const from = clean(text)
    if (!fixes.has(from)) {
      const best = closestJudge(from, known)
      fixes.set(from, best ? { from, to: best.name, marksOnly: best.marksOnly, cells: [], files: [] } : null)
    }
    return fixes.get(from)
  }
  files.forEach((f, file) => {
    if (!isScan(f)) return
    for (const name of infoNames(f.info)) fixOf(name)?.files.push(file)
    for (const { section, table, row, col, text } of judgeCells(f, template)) {
      const fix = fixOf(text)
      fix?.cells.push({ origin: { file, section, table, row }, col, after: fix.to })
    }
  })
  return [...fixes.values()].filter((f) => f !== null)
}

export function applyJudgeFixes<T extends SourceFile>(files: T[], fixes: readonly JudgeFix[]): T[] {
  let next = files
  for (const fix of fixes) {
    for (const c of fix.cells) next = editCell(next, c.origin, c.col, c.after)
    for (const i of new Set(fix.files)) {
      const f = next[i]
      const judge = infoNames(f.info).map((n) => (n === fix.from ? fix.to : n)).join('; ')
      next = next.with(i, { ...f, info: { ...f.info, judge } })
    }
  }
  return next
}

export function loadJudgeText(): string {
  try {
    return localStorage.getItem(JUDGES_STORAGE_KEY) ?? ''
  } catch {
    return ''
  }
}

/** Throws when the browser refuses to store the list, so that the user is told. */
export function saveJudgeNames(names: string[]) {
  if (names.length) localStorage.setItem(JUDGES_STORAGE_KEY, names.join('\n'))
  else localStorage.removeItem(JUDGES_STORAGE_KEY)
  window.dispatchEvent(new Event(JUDGES_CHANGE_EVENT))
}
