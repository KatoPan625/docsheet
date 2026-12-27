import ExcelJS from 'exceljs'

export function displayValue(cell: ExcelJS.Cell) {
  const source = cell.master
  return source.type === ExcelJS.ValueType.Formula ? source.result : source.value
}

// Excel shows long numbers as 1,23E+11. Keep all 15 stored digits instead: account and ID numbers must not be rounded.
const general = (value: number) => value.toLocaleString('vi-VN', {
  useGrouping: false,
  maximumSignificantDigits: Number.isInteger(value) || Math.abs(value) >= 1e9 ? 15 : 11,
})
const pad = (n: number) => String(n).padStart(2, '0')
const literal = (s: string) => s.replace(/"([^"]*)"|\\(.)/g, (_, quoted, escaped) => quoted ?? escaped)

function dateText(date: Date, format: string, dayFirst: boolean, date1904: boolean) {
  const day = date.getUTCDate()
  const month = date.getUTCMonth() + 1
  const year = String(date.getUTCFullYear()).padStart(4, '0')
  const short = [pad(day), pad(month), year].join('/')
  const pattern = format.replace(/\[\$-[^\]]*\]|;@/gi, '')
  if (!pattern || pattern.toLowerCase() === 'mm-dd-yy') return short
  // Durations are stored as dates counted from the day zero of the workbook.
  const elapsed = /^\[(h+)\]:mm(:ss)?$/i.exec(pattern)
  if (elapsed) {
    const seconds = Math.round((date.getTime() - (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30))) / 1000)
    return String(Math.floor(seconds / 3600)).padStart(elapsed[1].length, '0') + ':' +
      pad(Math.floor(seconds / 60) % 60) + (elapsed[2] ? ':' + pad(seconds % 60) : '')
  }
  const tokens = pattern.match(/"[^"]*"|\\.|am\/pm|d+|m+|y+|h+|s+|./gi) ?? []
  const codes = tokens.map(t => t.toLowerCase())
  const hour = date.getUTCHours()
  const h = codes.includes('am/pm') ? hour % 12 || 12 : hour
  const fields: Record<string, string> = {
    d: String(day), dd: pad(day), yy: year.slice(-2), yyyy: year,
    h: String(h), hh: pad(h), ss: pad(date.getUTCSeconds()), 'am/pm': hour < 12 ? 'AM' : 'PM',
  }
  let hasMonth = false
  let previous = ''
  let result = ''
  for (const [i, code] of codes.entries()) {
    if (code === 'mm' || code === 'm') {
      const minutes = /^hh?$/.test(previous) || codes[i + 2] === 'ss' || codes[i + 1] === 'ss'
      if (!minutes) hasMonth = true
      const n = minutes ? date.getUTCMinutes() : month
      result += code === 'mm' ? pad(n) : String(n)
    } else if (code in fields) result += fields[code]
    else {
      if (!/^["\\]|^[ /:.,-]$/.test(code)) return short
      result += literal(tokens[i])
      continue
    }
    previous = code
  }
  return dayFirst && hasMonth && codes.some(c => c.startsWith('d')) && codes.some(c => c.startsWith('y'))
    ? short + (codes.some(c => c.startsWith('h')) && date.getTime() % 86_400_000 ? ` ${pad(hour)}:${pad(date.getUTCMinutes())}` : '')
    : result
}

// shortcut: Unsupported numeric patterns (scientific, fractions, conditions) use General.
function numberText(value: number, format: string) {
  const parts = ['']
  for (const token of format.match(/"[^"]*"|\\.|\[[^\]]*\]|[_*].|./g) ?? []) {
    if (token === ';') parts.push('')
    else if (!/^[_*]|^\[red\]$/i.test(token)) parts[parts.length - 1] += token.replace(/^\[\$([^-]*)-[^\]]*\]$/, '"$1"')
  }
  const index = value < 0 && parts.length > 1 ? 1 : value === 0 && parts.length > 2 ? 2 : 0
  const pattern = parts[index]
  const mask = pattern.replace(/"[^"]*"|\\./g, s => ' '.repeat(s.length))
  const digits = /[0#][0#,]*(?:\.[0#]+)?,*/.exec(mask)
  if (/[^0#,.% ()+\-₫$€£]/.test(mask) || (digits && /[0#]/.test(mask.slice(digits.index + digits[0].length)))) {
    return general(value)
  }
  if (!digits) return literal(pattern)
  // commas after the last digit scale the number: 0,," triệu"
  const places = digits[0].replace(/,+$/, '')
  const scale = 1000 ** (digits[0].length - places.length)
  const [integer, fraction = ''] = places.split('.')
  const zeros = integer.match(/0/g)?.length ?? 0
  if (zeros > 21 || fraction.length > 20) return general(value)
  // Excel rounds from 15 significant digits: 0.285 is 29%, although 0.285 * 100 is 28.499…
  const n = Number((Math.abs(value) / scale * (mask.includes('%') ? 100 : 1)).toPrecision(15))
  const text = n.toLocaleString('vi-VN', {
    useGrouping: integer.includes(','),
    minimumIntegerDigits: zeros || 1,
    minimumFractionDigits: fraction.lastIndexOf('0') + 1,
    maximumFractionDigits: fraction.length,
  })
  const displayed = zeros ? text : text.replace(/^0(?=,|$)/, '')
  return (value < 0 && !index ? '-' : '') + literal(pattern.slice(0, digits.index)) + displayed +
    literal(pattern.slice(digits.index + digits[0].length))
}

export function cellText(cell: ExcelJS.Cell, dayFirst = false): string {
  const value = displayValue(cell)
  const format = cell.master.numFmt || 'General'
  return valueText(value, format, dayFirst, cell.workbook?.properties?.date1904)
}

function valueText(value: unknown, format: string, dayFirst: boolean, date1904 = false): string {
  if (value == null) return ''
  if (value instanceof Date) return dateText(value, format, dayFirst, date1904)
  if (typeof value === 'number') return format === 'General' ? general(value) : numberText(value, format)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'string') return value
  const cell = value as { error?: string; richText?: { text: string }[]; text?: unknown }
  if (cell.error) return cell.error
  if (cell.richText) return cell.richText.map(run => run.text).join('')
  return valueText(cell.text, format, dayFirst, date1904) // the label of a link can be a number or rich text
}
