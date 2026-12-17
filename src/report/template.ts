/**
 * Report template: how to recognise the columns that matter, and how to normalise case types.
 * Everything report-specific lives here so another report layout can be supported by
 * swapping this object (future: user-defined templates).
 */
export interface Template {
  /** column role → header keywords (lower-case, matched against all header lines of the column) */
  columns: { caseNo: string[]; caseType: string[]; judge: string[] }
  /** case-type label → short code shown in statistics */
  caseTypes: [RegExp, string][]
}

export const COURT_REPORT: Template = {
  columns: {
    caseNo: ['ngày thụ lý', 'số thụ lý', 'thụ lý'],
    caseType: ['loại án', 'loại vụ'],
    judge: ['thẩm phán'],
  },
  caseTypes: [
    [/^(ds|dân sự)$/i, 'DS'],
    [/^(hs|hình sự)$/i, 'HS'],
    [/^(hngđ|hngd|hôn nhân.*)$/i, 'HNGĐ'],
    [/^(kdtm|kinh doanh.*)$/i, 'KDTM'],
    [/^(hc|hành chính)$/i, 'HC'],
    [/^(lđ|ld|lao động)$/i, 'LĐ'],
  ],
}

export interface Roles {
  caseNo: number // -1 when the table has no such column
  caseType: number
  judge: number
}

const norm = (s: string) => s.normalize('NFC').replace(/\s+/g, ' ').trim().toLocaleLowerCase('vi')
const fold = (s: string) =>
  norm(s)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')

/** Find role columns from the header lines (a 2-line header is read top + bottom). */
export function detectRoles(header: string[][], t: Template = COURT_REPORT): Roles {
  const width = Math.max(0, ...header.map((r) => r.length))
  const cols = Array.from({ length: width }, (_, c) => norm(header.map((r) => r[c] ?? '').join(' ')))
  const foldedCols = cols.map(fold)
  const find = (keys: string[]) => {
    for (const k of keys) {
      const i = cols.findIndex((c) => c.includes(k))
      if (i >= 0) return i
    }
    for (const k of keys) {
      const fk = fold(k)
      const i = foldedCols.findIndex((c) => c.includes(fk))
      if (i >= 0) return i
    }
    return -1
  }
  return { caseNo: find(t.columns.caseNo), caseType: find(t.columns.caseType), judge: find(t.columns.judge) }
}

export function caseTypeCode(value: string, t: Template = COURT_REPORT): string {
  const v = value.replace(/\s+/g, ' ').trim()
  if (!v) return ''
  for (const [re, code] of t.caseTypes) if (re.test(v)) return code
  return v
}
