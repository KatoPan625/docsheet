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

/** Open an .xlsx for its cells. Pictures, charts and table styles are left out: nothing here uses them, and some stop ExcelJS. */
export async function loadWorkbook(data: ArrayBuffer): Promise<ExcelJS.Workbook> {
  try {
    const zip = await JSZip.loadAsync(data)
    const extras = zip.file(/^xl\/(drawings\/drawing|tables\/)/)
    extras.forEach((file) => zip.remove(file.name))
    let changed = extras.length > 0
    for (const file of zip.file(/^xl\/(worksheets\/)?[^/]+\.xml$/)) {
      const xml = await file.async('string')
      let next = dropPrefix(xml)
      if (file.name.startsWith('xl/worksheets/')) next = trimBlankCells(next).replace(/<drawing [^>]*\/>|<tableParts[^>]*>.*?<\/tableParts>/gs, '')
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
