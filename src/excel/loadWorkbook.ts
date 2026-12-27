import ExcelJS from 'exceljs'
import JSZip from 'jszip'

const KEEP = 50 // blank cells left after the last value of a row: they can carry the borders of a table

/** Google Sheet and Excel can store thousands of blank formatted cells after each row, enough to freeze the page. */
export function trimBlankCells(xml: string): string {
  const out: string[] = []
  let from = 0
  for (let end = xml.indexOf('</row>'); end >= 0; end = xml.indexOf('</row>', end + 6)) {
    let blanks = 0
    let start = end
    const starts: number[] = []
    while (xml.endsWith('/>', start)) {
      const open = xml.lastIndexOf('<', start - 1)
      if (open < from || !xml.startsWith('<c ', open)) break
      start = open
      starts.push(open)
      blanks++
    }
    if (blanks <= KEEP) continue
    out.push(xml.slice(from, starts[blanks - KEEP - 1]))
    from = end
  }
  if (!out.length) return xml
  out.push(xml.slice(from))
  return out.join('')
}

/** Some programs write <x:row> for <row>, which ExcelJS cannot read. */
export function dropPrefix(xml: string): string {
  const prefix = /^\uFEFF?\s*(?:<\?[^>]*\?>\s*)?<(\w+):/.exec(xml)?.[1]
  if (!prefix || !xml.includes(`xmlns:${prefix}="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`)) return xml
  return xml.replaceAll(`<${prefix}:`, '<').replaceAll(`</${prefix}:`, '</').replaceAll(`xmlns:${prefix}=`, 'xmlns=')
}

/** ExcelJS turns the text or error that a formula returned in a date cell into a broken date: keep only the result. */
const keepTextResults = (xml: string) => xml.replace(/(<c\b[^>]*\bt="(?:str|e)"[^>]*>)<f\b[^>]*?(?:\/>|>[^<]*<\/f>)(?=<v>[^<])/g, '$1')

/** A tab name that Excel does not allow stops ExcelJS, but other programs write them: "10/2026", "Án 'mẫu'", more than 31 characters. */
function safeNames(xml: string): string {
  const seen = new Set<string>()
  const cut = (name: string) => (name.match(/&#?\w+;|./gs) ?? []).slice(0, 31).join('').replace(/^'+|'+$/g, '')
  return xml.replace(/(<sheet\b[^>]*\bname=")([^"]*)/g, (_, start: string, name: string) => {
    const clean = cut(name.replace(/&apos;|&#39;/g, "'").replace(/[*?:/\\[\]]/g, '-'))
    let safe = clean
    for (let n = seen.size + 1; !safe || safe === 'History' || seen.has(safe.toLowerCase()); n++) safe = cut(`${n}. ${clean}`)
    seen.add(safe.toLowerCase())
    return start + safe
  })
}

/** ExcelJS keeps only the first range of a print area with several: without any area, no column is taken for a helper column. */
const dropSplitAreas = (xml: string) => xml.replace(/<definedName\b[^>]*"_xlnm\.Print_Area"[^>]*>([^<]*)<\/definedName>/g,
  (whole, ranges: string) => ranges.replace(/'[^']*'/g, '').includes(',') ? '' : whole)

/** ExcelJS leaves out a sheet whose part is missing, without an error. */
async function checkParts(zip: JSZip) {
  const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? ''
  const sheets = [...rels.matchAll(/<Relationship\b[^>]*>/g)].filter(([r]) => r.includes('/relationships/worksheet"'))
  const paths = sheets.map(([r]) => /\bTarget="([^"]*)"/.exec(r)?.[1] ?? '').map((t) => (t.startsWith('/') ? t.slice(1) : 'xl/' + t))
  const missing = ['xl/workbook.xml', ...paths].find((path) => !zip.file(path))
  if (missing) throw new Error('missing ' + missing)
}

/** Open an .xlsx for its cells. Pictures, charts and table styles are left out: nothing here uses them, and some stop ExcelJS. */
export async function loadWorkbook(data: ArrayBuffer): Promise<ExcelJS.Workbook> {
  try {
    const zip = await JSZip.loadAsync(data)
    await checkParts(zip)
    const extras = zip.file(/^xl\/(drawings\/drawing|tables\/)/)
    extras.forEach((file) => zip.remove(file.name))
    let changed = extras.length > 0
    for (const file of zip.file(/^xl\/(worksheets\/)?[^/]+\.xml$/)) {
      const xml = await file.async('string')
      let next = dropPrefix(xml)
      if (file.name.startsWith('xl/worksheets/')) next = keepTextResults(trimBlankCells(next)).replace(/<drawing [^>]*\/>|<tableParts[^>]*>.*?<\/tableParts>/gs, '')
      if (file.name === 'xl/workbook.xml') next = dropSplitAreas(safeNames(next))
      if (next === xml) continue
      zip.file(file.name, next)
      changed = true
    }
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(changed ? await zip.generateAsync({ type: 'arraybuffer' }) : data)
    return wb
  } catch (cause) {
    throw new Error('Không đọc được file .xlsx. File có thể bị hỏng hoặc được bảo vệ bằng mật khẩu.', { cause })
  }
}
