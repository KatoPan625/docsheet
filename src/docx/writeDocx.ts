import JSZip from 'jszip'
import type { Item, WordColumns } from './parseDocx'
import { headerCount, headerMerges } from '../excel/xlsx'

const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const pkg = 'http://schemas.openxmlformats.org/package/2006'
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const cm = 1440 / 2.54
const margin = (pt?: number) => Math.round(Math.min(3.5 * cm, Math.max(cm, pt === undefined ? 2 * cm : pt * 20)))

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

function paragraph(text: string, { bold = false, center = false, level = 0, cell = false, firstLine = 0, justify = false } = {}) {
  const style = level ? `<w:pStyle w:val="Heading${level}"/>` : ''
  const align = center ? '<w:jc w:val="center"/>' : justify ? '<w:jc w:val="both"/>' : ''
  const spacing = cell ? '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' : '<w:spacing w:after="120"/>'
  const indent = firstLine ? `<w:ind w:firstLine="${Math.round(firstLine * 20)}"/>` : ''
  const format = bold ? '<w:rPr><w:b/><w:bCs/></w:rPr>' : ''
  const content = text.replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
    .split(/\r\n?|\n/).map(line => `<w:t xml:space="preserve">${line}</w:t>`).join('<w:br/>')
  return `<w:p><w:pPr>${style}${spacing}${indent}${align}</w:pPr><w:r>${format}${content}</w:r></w:p>`
}

function table(data: Extract<Item, { kind: 't' }> | WordColumns, width: number) {
  const pair = 'fraction' in data ? data : undefined
  const { rows, spanRows, widths } = 'rows' in data ? data : {
    rows: [['', '']], spanRows: new Set<number>(), widths: [data.fraction, 1 - data.fraction],
  }
  const count = rows.reduce((n, row) => Math.max(n, row.length), widths?.length ?? 0)
  if (!count || !rows.length) return ''
  const weights = Array.from({ length: count }, (_, i) => widths?.[i] || 1)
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
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map(side => `<w:${side} w:val="${pair ? 'nil' : 'single'}" w:sz="4"/>`).join('')
  const headers = 'rows' in data ? data.headerCount ?? headerCount(rows) : 0
  const headerRows = Array.from({ length: headers }, (_, i) => i).filter(i => !spanRows.has(i))
  const merges = headerMerges({ name: '', rows, headerRows })
  const body = rows.map((row, i) => {
    const header = i < headers
    const span = spanRows.has(i)
    const cells = columns.map((w, c) => {
      const m = header && merges.find(m => i >= m.r0 && i <= m.r1 && c >= m.c0 && c <= m.c1)
      if ((span && c) || (m && c !== m.c0)) return ''
      const size = span ? count : m ? m.c1 - c + 1 : 1
      const horizontal = size > 1 ? `<w:gridSpan w:val="${size}"/>` : ''
      if (size > 1) w = columns.slice(c, c + size).reduce((a, b) => a + b)
      const vertical = m && m.r1 > m.r0 ? `<w:vMerge w:val="${i === m.r0 ? 'restart' : 'continue'}"/>` : ''
      const content = pair
        ? (c ? pair.right : pair.left).map(l => paragraph(l.text, { bold: l.bold, center: true, cell: true })).join('')
        : paragraph(row[c] ?? '', { bold: header, center: header, cell: true })
      return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${horizontal}${vertical}</w:tcPr>${content}</w:tc>`
    }).join('')
    return `<w:tr><w:trPr><w:cantSplit/>${header ? '<w:tblHeader/>' : ''}</w:trPr>${cells}</w:tr>`
  }).join('')
  return `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders>
    <w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl><w:p/>`
}

interface Paper {
  width?: number
  height?: number
  margins?: { left: number; right: number; top: number; bottom: number }
}

export async function itemsToDocx(items: Item[], { width = 595.28, height = 841.89, margins }: Paper = {}): Promise<Blob> {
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
    } else if (item.kind === 't') blocks.push(table(item, available))
    else if (item.kind === 'h') blocks.push(paragraph(item.h.title, { level: item.h.level }))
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
  }

  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<Types xmlns="${pkg}/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="${mime}.main+xml"/>
    <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  </Types>`)
  const relationship = (type: string, target: string) => `<Relationships xmlns="${pkg}/relationships">
    <Relationship Id="rId1" Type="${rel}/${type}" Target="${target}"/>
  </Relationships>`
  zip.file('_rels/.rels', relationship('officeDocument', 'word/document.xml'))
  zip.file('word/_rels/document.xml.rels', relationship('styles', 'styles.xml'))
  zip.file('word/styles.xml', styles)
  zip.file('word/document.xml', `<w:document xmlns:w="${word}"><w:body>${blocks.join('')}
    <w:sectPr><w:pgSz w:w="${w}" w:h="${h}" w:orient="${w > h ? 'landscape' : 'portrait'}"/>
    <w:pgMar w:top="${margin(margins?.top)}" w:right="${right}" w:bottom="${margin(margins?.bottom)}" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr></w:body></w:document>`)
  return zip.generateAsync({ type: 'blob', mimeType: mime, compression: 'DEFLATE' })
}
