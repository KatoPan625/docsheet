import JSZip from 'jszip'
import type { Item, WordColumns } from './parseDocx'
import { fitWords, wordWidth } from '../excel/textWidth'
import { headerCount, headerMerges, type Merge } from '../excel/xlsx'

const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const pkg = 'http://schemas.openxmlformats.org/package/2006'
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const cm = 1440 / 2.54
/** Page margin in twips, kept between 1 and 3.5 cm. */
export const margin = (pt?: number) => Math.round(Math.min(3.5 * cm, Math.max(cm, pt === undefined ? 2 * cm : pt * 20)))

const styles = `<w:styles xmlns:w="${word}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>
      <w:sz w:val="26"/><w:szCs w:val="26"/>
      <w:lang w:val="vi-VN" w:eastAsia="vi-VN" w:bidi="vi-VN"/>
    </w:rPr>
  </w:style>
  ${[1, 2].map(level => `<w:style w:type="paragraph" w:styleId="Heading${level}">
    <w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:keepNext/><w:outlineLvl w:val="${level - 1}"/></w:pPr>
    <w:rPr><w:b/><w:bCs/></w:rPr>
  </w:style>`).join('')}
</w:styles>`

const sides = ['top', 'left', 'bottom', 'right'] as const
export interface CellStyle {
  bold?: boolean
  align?: 'left' | 'center' | 'right' | 'justify'
  valign?: 'top' | 'center' | 'bottom'
  borders?: Partial<Record<typeof sides[number], boolean>>
}

export type WordTable = Extract<Item, { kind: 't' }> & {
  merges?: Merge[]
  styles?: CellStyle[][]
  fontSize?: number // points, 13 by default
  keepNext?: Set<number> // rows that stay on the page of the row below, or of the next block for the last row
}

function cellProperties(style?: CellStyle) {
  const edges = sides.filter(side => style?.borders?.[side])
    .map(side => `<w:${side} w:val="single" w:sz="4"/>`).join('')
  const vertical = style?.valign ? `<w:vAlign w:val="${style.valign}"/>` : ''
  return (edges ? `<w:tcBorders>${edges}</w:tcBorders>` : '') + vertical
}

function paragraph(text: string, options: CellStyle & {
  center?: boolean, level?: number, cell?: boolean, firstLine?: number, justify?: boolean, fontSize?: number, keepNext?: boolean
} = {}) {
  const { bold, center, level, cell, firstLine, justify, fontSize, keepNext } = options
  const style = level ? `<w:pStyle w:val="Heading${level}"/>` : ''
  const keep = keepNext ? '<w:keepNext/>' : ''
  const alignment = options.align ?? (center ? 'center' : justify ? 'justify' : undefined)
  const align = alignment ? `<w:jc w:val="${alignment === 'justify' ? 'both' : alignment}"/>` : ''
  const spacing = cell ? '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' : '<w:spacing w:after="120"/>'
  const indent = firstLine ? `<w:ind w:firstLine="${Math.round(firstLine * 20)}"/>` : ''
  const size = fontSize ? `<w:sz w:val="${fontSize * 2}"/><w:szCs w:val="${fontSize * 2}"/>` : ''
  const weight = bold ? '<w:b/><w:bCs/>' : ''
  const format = weight || size ? `<w:rPr>${weight}${size}</w:rPr>` : ''
  // The paragraph mark sets the height of the last line too.
  const mark = size && `<w:rPr>${size}</w:rPr>`
  const content = text.replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
    .split(/\r\n?|\n/).map(line => `<w:t xml:space="preserve">${line}</w:t>`).join('<w:br/>')
  return `<w:p><w:pPr>${style}${keep}${spacing}${indent}${align}${mark}</w:pPr><w:r>${format}${content}</w:r></w:p>`
}

// A group title such as "THẨM PHÁN …" below the heading is not repeated on every page.
function defaultHeaders(rows: string[][], spanRows: Set<number>) {
  const group = rows.findIndex((_, i) => i > 0 && spanRows.has(i) && !spanRows.has(i - 1))
  return Math.min(headerCount(rows), group > 0 ? group : Infinity)
}

function table(data: WordTable | WordColumns, width: number) {
  const pair = 'fraction' in data ? data : undefined
  const { rows, spanRows, widths } = 'rows' in data ? data : {
    rows: [['', '']], spanRows: new Set<number>(), widths: [data.fraction, 1 - data.fraction],
  }
  const count = rows.reduce((n, row) => Math.max(n, row.length), widths?.length ?? 0)
  if (!count || !rows.length) return ''
  if (count > 63) throw new Error(`Có bảng ${count} cột, Word chỉ mở được bảng tối đa 63 cột. Hãy dùng Tải Excel.`)
  const weights = Array.from({ length: count }, (_, i) => widths?.[i] || 1)
  // Text here is size 13, often larger than in the source: widen the columns whose words or dates would be cut.
  if (!pair && !('styles' in data) && !('fontSize' in data)) {
    const words = weights.map((_, c) => rows.reduce((max, r, i) => (spanRows.has(i) ? max : Math.max(max, wordWidth(r[c] ?? ''))), 0))
    fitWords(weights, words.map((w) => w && w + 7), width / 20)
  }
  const total = weights.reduce((a, b) => a + b)
  let sum = 0
  let edge = 0
  const columns = weights.map(weight => {
    sum += weight
    const start = edge
    edge = Math.round(width * sum / total)
    return edge - start
  })
  const grid = columns.map(w => `<w:gridCol w:w="${w}"/>`).join('')
  const formats = 'rows' in data ? data.styles : undefined
  const fontSize = 'rows' in data ? data.fontSize : undefined
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map(side => `<w:${side} w:val="${pair || formats ? 'nil' : 'single'}" w:sz="4"/>`).join('')
  const headers = 'rows' in data ? data.headerCount ?? defaultHeaders(rows, spanRows) : 0
  const headerRows = Array.from({ length: headers }, (_, i) => i).filter(i => !spanRows.has(i))
  const explicit = 'rows' in data ? data.merges : undefined
  const merges = explicit ?? headerMerges({ name: '', rows, headerRows })
  const byRow = new Map<number, Merge[]>()
  for (const merge of merges) {
    for (let i = merge.r0; i <= merge.r1; i++) {
      if (!byRow.has(i)) byRow.set(i, [])
      byRow.get(i)!.push(merge)
    }
  }
  const body = rows.map((row, i) => {
    const header = i < headers
    const span = spanRows.has(i)
    const cells = columns.map((w, c) => {
      const m = (explicit || header) && byRow.get(i)?.find(m => c >= m.c0 && c <= m.c1)
      if ((span && c) || (m && c !== m.c0)) return ''
      const size = span ? count : m ? m.c1 - c + 1 : 1
      const horizontal = size > 1 ? `<w:gridSpan w:val="${size}"/>` : ''
      if (size > 1) w = columns.slice(c, c + size).reduce((a, b) => a + b)
      const vertical = m && m.r1 > m.r0 ? `<w:vMerge w:val="${i === m.r0 ? 'restart' : 'continue'}"/>` : ''
      const style = formats?.[i]?.[c]
      const content = pair
        ? (c ? pair.right : pair.left).map(l => paragraph(l.text, { bold: l.bold, center: true, cell: true })).join('')
        : paragraph(m && i > m.r0 ? '' : row[c] ?? '', formats ? { ...style, cell: true, fontSize, keepNext: 'rows' in data && data.keepNext?.has(i) } : { bold: header, center: header, cell: true, fontSize })
      return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${horizontal}${vertical}${cellProperties(style)}</w:tcPr>${content}</w:tc>`
    }).join('')
    return `<w:tr><w:trPr><w:cantSplit/>${header ? '<w:tblHeader/>' : ''}</w:trPr>${cells}</w:tr>`
  }).join('')
  return `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders>
    <w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`
}

interface Paper {
  width?: number
  height?: number
  margins?: { left: number; right: number; top: number; bottom: number }
}

export interface WordSection {
  items: (Item | WordTable)[]
  paper?: Paper
}

function sectionXml({ items, paper: { width = 595.28, height = 841.89, margins } = {} }: WordSection, last: boolean, numbered: boolean) {
  const w = Math.round(width * 20)
  const h = Math.round(height * 20)
  const left = margin(margins?.left)
  const right = margin(margins?.right)
  const available = Math.max(1, w - left - right)
  const blocks: string[] = []
  for (let i = 0; i < items.length; i++) {
    const item = items[i]
    const pair = item.columns
    if (pair) {
      while (items[i + 1]?.columns === pair) i++
      blocks.push(table(pair, available))
    } else if (item.kind === 't') {
      blocks.push(table(item, available))
    } else if (item.kind === 'h') blocks.push(paragraph(item.h.title, { level: item.h.level }))
    else {
      let line = item
      let text = line.text
      const ends: number[] = []
      while (line.joinNext) {
        const next = items[i + 1]
        if (next?.kind !== 'p' || next.columns || !next.text.trim()) break
        if (line.right !== undefined) ends.push(line.right)
        text = text.trimEnd() + ' ' + next.text.trimStart()
        line = next
        i++
      }
      const justify = ends.length >= 2 && Math.max(...ends) - Math.min(...ends) <= 2.5
      blocks.push(paragraph(text, { ...item, justify }))
    }
    if ((pair || item.kind === 't') && blocks.at(-1) && (last || i < items.length - 1)) {
      const keep = 'keepNext' in item && item.keepNext?.has(item.rows.length - 1)
      blocks.push(keep ? '<w:p><w:pPr><w:keepNext/></w:pPr></w:p>' : '<w:p/>')
    }
  }

  const top = margin(margins?.top)
  // Later sections inherit the header; only the first page of the document goes without a number.
  const properties = `<w:sectPr>${numbered ? '<w:headerReference w:type="default" r:id="rId2"/>' : ''}<w:pgSz w:w="${w}" w:h="${h}" w:orient="${w > h ? 'landscape' : 'portrait'}"/>
    <w:pgMar w:top="${top}" w:right="${right}" w:bottom="${margin(margins?.bottom)}" w:left="${left}" w:header="${Math.min(720, Math.round(top / 2))}" w:footer="720" w:gutter="0"/>
    ${numbered ? '<w:titlePg/>' : ''}</w:sectPr>`
  const content = blocks.join('')
  if (last) return `${content}
    ${properties}`
  return `${content}<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr>${properties}</w:pPr></w:p>`
}

export async function itemsToDocx(items: (Item | WordTable)[], paper: Paper = {}): Promise<Blob> {
  return sectionsToDocx([{ items, paper }])
}

export async function sectionsToDocx(sections: WordSection[], { pageNumbers = false } = {}): Promise<Blob> {
  const body = sections.map((section, i) => sectionXml(section, i === sections.length - 1, pageNumbers && !i)).join('')
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<Types xmlns="${pkg}/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="${mime}.main+xml"/>
    <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
    ${pageNumbers ? `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>` : ''}
  </Types>`)
  const relationships = (...targets: [type: string, target: string][]) => `<Relationships xmlns="${pkg}/relationships">
    ${targets.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${rel}/${type}" Target="${target}"/>`).join('')}
  </Relationships>`
  zip.file('_rels/.rels', relationships(['officeDocument', 'word/document.xml']))
  zip.file('word/_rels/document.xml.rels', relationships(['styles', 'styles.xml'], ...(pageNumbers ? [['header', 'header1.xml'] as [string, string]] : [])))
  if (pageNumbers) {
    zip.file('word/header1.xml', `<w:hdr xmlns:w="${word}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr="PAGE"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p></w:hdr>`)
  }
  zip.file('word/styles.xml', styles)
  zip.file('word/document.xml', `<w:document xmlns:w="${word}" xmlns:r="${rel}"><w:body>${body}</w:body></w:document>`)
  return zip.generateAsync({ type: 'blob', mimeType: mime, compression: 'DEFLATE' })
}
