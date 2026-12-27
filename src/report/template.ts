export interface Template {
  /** column role → header keywords (lower-case, matched against all header lines of the column) */
  columns: { caseNo: string[]; caseType: string[]; judge: string[] }
  /** case-type label → short code shown in statistics */
  caseTypes: [RegExp, string][]
  deadlines?: TemplateConfig['deadlines']
}

export interface TemplateConfig {
  name: string
  columns: Template['columns']
  caseTypes: { code: string; labels: string[] }[]
  deadlines?: {
    rules: { code: string; amount: number; unit: 'day' | 'month' }[]
    warnDays: number
    exclude: string[]
  }
}

export const COURT_CONFIG: TemplateConfig = {
  name: 'Báo cáo tòa án',
  columns: {
    caseNo: ['ngày thụ lý', 'số thụ lý', 'thụ lý'],
    caseType: ['loại án', 'loại vụ'],
    judge: ['thẩm phán'],
  },
  caseTypes: [
    { code: 'DS', labels: ['ds', 'dân sự'] },
    { code: 'HS', labels: ['hs', 'hình sự'] },
    { code: 'HNGĐ', labels: ['hngđ', 'hngd', 'hôn nhân*'] },
    { code: 'KDTM', labels: ['kdtm', 'kinh doanh*'] },
    { code: 'HC', labels: ['hc', 'hành chính'] },
    { code: 'LĐ', labels: ['lđ', 'ld', 'lao động'] },
  ],
}

function fields(value: unknown, keys: string[], path: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
      Object.keys(value).length !== keys.length || keys.some((key) => !Object.hasOwn(value, key))) {
    throw new Error(`${path} phải có đúng các trường ${keys.join(', ')}`)
  }
  return value as Record<string, unknown>
}

function text(value: unknown, path: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 256) {
    throw new Error(`${path} phải là chuỗi không trống, tối đa 256 ký tự`)
  }
  return value.trim()
}

function strings(value: unknown, path: string): string[] {
  if (!Array.isArray(value)) throw new Error(`${path} phải là danh sách chuỗi`)
  return value.map((v, i) => text(v, `${path}[${i}]`))
}

function integer(value: unknown, min: number, max: number, path: string): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < min || value > max) {
    throw new Error(`${path} phải là số nguyên từ ${min} đến ${max}`)
  }
  return value
}

function parseDeadlines(value: unknown): NonNullable<TemplateConfig['deadlines']> {
  const d = fields(value, ['rules', 'warnDays', 'exclude'], 'deadlines')
  if (!Array.isArray(d.rules)) throw new Error('deadlines.rules phải là danh sách')
  const codes = new Set<string>()
  return {
    rules: d.rules.map((item, i) => {
      const path = `deadlines.rules[${i}]`
      const rule = fields(item, ['code', 'amount', 'unit'], path)
      const code = text(rule.code, path + '.code')
      if (codes.has(norm(code))) throw new Error(`${path}.code bị trùng`)
      codes.add(norm(code))
      if (rule.unit !== 'day' && rule.unit !== 'month') throw new Error(`${path}.unit phải là day hoặc month`)
      return { code, amount: integer(rule.amount, 1, 3650, path + '.amount'), unit: rule.unit }
    }),
    warnDays: integer(d.warnDays, 0, 365, 'deadlines.warnDays'),
    exclude: strings(d.exclude, 'deadlines.exclude'),
  }
}

export function parseTemplateConfig(json: string): TemplateConfig {
  if (json.length > 100_000) throw new Error('Mẫu vượt quá 100.000 ký tự')
  let value: unknown
  try {
    value = JSON.parse(json)
  } catch {
    throw new Error('JSON của mẫu báo cáo không hợp lệ')
  }
  const keys = ['name', 'columns', 'caseTypes']
  if (value && typeof value === 'object' && Object.hasOwn(value, 'deadlines')) keys.push('deadlines')
  const config = fields(value, keys, 'Mẫu')
  const cols = fields(config.columns, ['caseNo', 'caseType', 'judge'], 'columns')
  if (!Array.isArray(config.caseTypes)) throw new Error('caseTypes phải là danh sách')
  return {
    name: text(config.name, 'name'),
    ...(config.deadlines === undefined ? {} : { deadlines: parseDeadlines(config.deadlines) }),
    columns: {
      caseNo: strings(cols.caseNo, 'columns.caseNo'),
      caseType: strings(cols.caseType, 'columns.caseType'),
      judge: strings(cols.judge, 'columns.judge'),
    },
    caseTypes: config.caseTypes.map((item, i) => {
      const path = `caseTypes[${i}]`
      const entry = fields(item, ['code', 'labels'], path)
      const labels = strings(entry.labels, path + '.labels')
      if (!labels.length || labels.includes('*')) throw new Error(`${path} cần nhãn có nội dung`)
      return { code: text(entry.code, path + '.code'), labels }
    }),
  }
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

export function compileTemplate(config: TemplateConfig): Template {
  const { caseNo, caseType, judge } = config.columns
  const pattern = (label: string) => {
    const prefix = label.endsWith('*')
    const literal = prefix ? label.slice(0, -1) : label
    return literal.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + (prefix ? '.*' : '')
  }
  return {
    ...(config.deadlines && { deadlines: config.deadlines }),
    columns: { caseNo: caseNo.map(norm), caseType: caseType.map(norm), judge: judge.map(norm) },
    caseTypes: config.caseTypes.flatMap(({ code, labels }) =>
      labels.map((label): [RegExp, string] => [new RegExp('^' + pattern(label) + '$', 'i'), code]),
    ),
  }
}

export const COURT_REPORT = compileTemplate(COURT_CONFIG)

/** Find role columns from the header lines (a 2-line header is read top + bottom). */
export function detectRoles(header: string[][], t: Template = COURT_REPORT): Roles {
  const width = Math.max(0, ...header.map((r) => r.length))
  const cols = Array.from({ length: width }, (_, c) => {
    const col = norm(header.map((r) => r[c] ?? '').join(' '))
    return /(?<!\p{L})số(?:,? (?:và )?ngày)? tl(?:st|pt)?(?!\p{L})/u.test(col) ? `${col} (số thụ lý)` : col // "Số TL"
  })
  const foldedCols = cols.map(fold)
  // "Tòa án thụ lý" names who took the case, not its number
  const who = (s: string) => /^(?:toa|co quan|don vi|noi|nguoi|tham phan|can bo|thu ky)\b(?!.*\bso\b(?! tham))/.test(fold(s))
  const find = (keys: string[], number = false) => {
    for (const k of keys) {
      const i = cols.findIndex((c) => c.includes(k) && !(number && who(c) && !who(k)))
      if (i >= 0) return i
    }
    for (const k of keys) {
      const fk = fold(k)
      const i = foldedCols.findIndex((c) => c.includes(fk) && !(number && who(c) && !who(k)))
      if (i >= 0) return i
    }
    return -1
  }
  let caseNo = find(t.columns.caseNo, true)
  // Separate "SỐ THỤ LÝ" and "NGÀY THỤ LÝ" columns: the number identifies a case, not the date.
  if (caseNo >= 0 && !/\bso\b/.test(foldedCols[caseNo])) {
    const number = foldedCols.findIndex((c) => c.includes('so thu ly'))
    if (number >= 0) caseNo = number
  }
  return { caseNo, caseType: find(t.columns.caseType), judge: find(t.columns.judge) }
}

/** The column holding only the acceptance date, when it is separate from the case number; else -1. */
export function caseDateColumn(header: string[][], caseNo: number): number {
  const width = Math.max(0, ...header.map((r) => r.length))
  for (let c = 0; c < width; c++) {
    const text = fold(header.map((r) => r[c] ?? '').join(' ')) // "THỤ LÝ" over "NGÀY" in a 2-line header
    if (c !== caseNo && /\bngay\b/.test(text) && text.includes('thu ly')) return c
  }
  return -1
}

export function caseTypeCode(value: string, t: Template = COURT_REPORT): string {
  const v = value.replace(/\s+/g, ' ').trim()
  if (!v) return ''
  for (const [re, code] of t.caseTypes) if (re.test(v)) return code
  return v
}
