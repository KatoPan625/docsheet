import { fold } from '../docx/parseDocx'
import type { SourceFile } from '../merge/merge'
import { headerLengthOf } from './corrections'
import { applyReferenceFixes, withCaseOf, type ReferenceFix } from './referenceNames'

/** Common surnames that no other surname resembles, each with the ordinary words that differ from it only by marks. */
const SURNAMES: Record<string, string[]> = {
  Nguyễn: [], Trần: [], Lê: [], Bùi: [], Đỗ: ['đo'], Ngô: [], Huỳnh: [], Hoàng: [], Phạm: ['phẩm'], Võ: ['vợ'], Vũ: ['vụ'],
  Hồ: ['hộ', 'họ'], Đặng: ['đang', 'đảng'], Dương: ['dưỡng'], Trương: ['trường', 'trưởng'], Lương: ['lượng'], Trịnh: ['trình'], Đinh: ['đình', 'định'],
}
const plain = (s: string) => fold(s).replace(/^nguyee+n$/, 'nguyen') // OCR reads "NGUYÊỄN"; "Lee" is another name
const BY_LETTERS = new Map(Object.keys(SURNAMES).map((name) => [plain(name), name]))

export const NAME_COLUMN = /ho (va )?ten|duong su|tham phan|nguyen don|bi (don|cao|can)|thu ky/
/** A name at the start of a cell (a new line may continue the name before it), after "NĐ:", a comma or a dash, or after "ông", "bà". */
const NAME = /(?<=^|[:;,]\s{0,3}|\s[-–]\s{0,3}|(?<!\p{L})(?:[NB][ĐD]I?)?(?:ông|Ông|ÔNG|bà|Bà|BÀ)\s{1,3})(?!(?:[NB][ĐD]I?)?(?:Ông|ÔNG|Bà|BÀ) )(\p{Lu}\p{L}*)(?: +\p{Lu}\p{L}*){1,5}/gu

function surnameOf(word: string): string | undefined {
  const name = BY_LETTERS.get(plain(word))
  const lower = word.toLocaleLowerCase('vi')
  if (!name || lower === name.toLocaleLowerCase('vi') || SURNAMES[name].includes(lower)) return undefined
  return lower.startsWith('đ') === name.startsWith('Đ') ? withCaseOf(word, name) : undefined
}

/** Surnames in scanned name columns whose marks were misread: "NGUYÊN VĂN A", "TRÀN THỊ B". */
export function findSurnameFixes(files: readonly SourceFile[]): ReferenceFix[] {
  const fixes: ReferenceFix[] = []
  files.forEach((f, file) => f.sections.forEach((s, section) => s.tables.forEach((rows, table) => {
    const confs = s.confs?.[table]
    if (!confs) return
    const head = headerLengthOf(rows)
    const cols = (rows[0] ?? []).map((_, c) => c).filter((c) => NAME_COLUMN.test(fold(rows.slice(0, head).map((r) => r[c] ?? '').join(' ').normalize('NFC')).replace(/\s+/g, ' ')))
    for (let row = head; row < rows.length; row++) {
      for (const col of cols) {
        // an edited cell keeps `src` but drops `conf`: the user already decided
        const cell = confs[row]?.[col]
        // a judge copied from a heading line has no cell of its own: the row tells that it was scanned
        if (cell ? cell.conf === undefined : !confs[row]?.some((c) => c?.src)) continue
        for (const m of (rows[row][col] ?? '').normalize('NFC').matchAll(NAME)) {
          const [from, word] = m
          const to = surnameOf(word)
          if (!to || /^\S+ +đơn(?!\p{L})/iu.test(from)) continue // "NGUYÊN ĐƠN"
          fixes.push({
            origin: { file, section, table, row }, col, start: m.index, end: m.index + from.length,
            from, to: to + from.slice(word.length), caseNo: rows[row][0] ?? '', marksOnly: true,
          })
        }
      }
    }
  })))
  return fixes
}

/** Only the surname was reviewed, so the cell keeps its confidence and stays in the list of cells to check. */
export function applySurnameFixes<T extends SourceFile>(files: T[], fixes: readonly ReferenceFix[]): T[] {
  // the list may have changed since the fixes were found
  const valid = fixes.filter(({ origin: o, col, start, end, from }) =>
    files[o.file]?.sections[o.section]?.tables[o.table]?.[o.row]?.[col]?.normalize('NFC').slice(start, end) === from)
  return applyReferenceFixes(files, valid).map((f, i) => ({
    ...f,
    sections: f.sections.map((s, j) => (s === files[i].sections[j] ? s : { ...s, confs: files[i].sections[j].confs })),
  }))
}
