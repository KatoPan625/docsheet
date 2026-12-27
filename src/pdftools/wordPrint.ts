import { wordMargins } from './wordMargins'

const policy = "default-src 'none'; img-src blob: data:; font-src blob: data:; style-src 'unsafe-inline'"

export function filterLinks(root: ParentNode) {
  for (const link of root.querySelectorAll('a[href]')) {
    if (!/^(https?:\/\/|mailto:|#)/i.test(link.getAttribute('href')!)) link.removeAttribute('href')
  }
}

function enabled(parent: Element | undefined, name: string) {
  const flag = parent?.getElementsByTagName('w:' + name)[0]
  return !!flag && !/^(0|off|false)$/.test(flag.getAttribute('w:val') ?? '')
}

export function prepareTables(body: HTMLElement, xml: Document) {
  const source = xml.getElementsByTagName('w:tr')
  const rows = body.querySelectorAll<HTMLTableRowElement>('article tr')
  rows.forEach((row, index) => {
    const props = Array.from(source[index]?.children ?? []).find(c => c.localName === 'trPr')
    if (enabled(props, 'cantSplit')) row.style.breakInside = 'avoid'
    const lines = Array.from(source[index]?.getElementsByTagName('w:p') ?? [])
    if (lines.length && lines.every(p => enabled(p, 'keepNext'))) row.style.breakAfter = 'avoid'
    if (enabled(props, 'tblHeader')) row.closest('table')!.createTHead().append(row)
  })
  for (const table of body.querySelectorAll<HTMLTableElement>('article > table')) {
    const lines = Array.from(table.rows).filter(row => !row.closest('thead'))
    if (lines.length && lines.length < table.rows.length) lines[0].style.breakBefore = 'avoid'
    keepWithLastRow(table)
  }
}

/** Chrome cannot keep two separate tables on one page, so what must stay with the last row, such as signatures, becomes a row too. */
function keepWithLastRow(table: HTMLTableElement) {
  const last = table.rows[table.rows.length - 1]
  if (last?.style.breakAfter !== 'avoid' || !table.nextElementSibling) return
  // Only a table of the same width, with blank lines before it: other text would be squeezed into this table.
  const kept: HTMLElement[] = []
  let next = table.nextElementSibling as HTMLElement | null
  for (let more = true; more && next; next = next.nextElementSibling as HTMLElement | null) {
    const isTable = next.tagName === 'TABLE'
    if (isTable ? next.style.width !== table.style.width : next.textContent!.trim() || next.style.breakAfter !== 'avoid') break
    kept.push(next)
    more = (isTable ? Array.from((next as HTMLTableElement).rows).at(-1) : next)?.style.breakAfter === 'avoid'
  }
  if (kept.at(-1)?.tagName !== 'TABLE') return
  const row = table.insertRow()
  row.style.breakInside = 'avoid'
  const cell = row.insertCell()
  cell.colSpan = Array.from(last.cells).reduce((n, c) => n + c.colSpan, 0)
  cell.style.padding = '0'
  cell.append(...kept)
}

/** Chrome leaves pages almost empty when the rows of a merged group taller than a page may not break. */
export function releaseTallGroups(section: HTMLElement, height: number) {
  for (const cell of section.querySelectorAll<HTMLTableCellElement>('td[rowspan]')) {
    // The repeated heading takes its part of every page.
    if (cell.closest('thead') || cell.offsetHeight + (cell.closest('table')?.tHead?.offsetHeight ?? 0) <= height) continue
    let row = cell.parentElement as HTMLElement | null
    for (let i = 0; row && i < cell.rowSpan; i++, row = row.nextElementSibling as HTMLElement | null) row.style.breakInside = 'auto'
  }
}

export function pageLayout(section: Element, index: number) {
  const size = section.getElementsByTagName('w:pgSz')[0]
  const margins = section.getElementsByTagName('w:pgMar')[0]
  const points = (el: Element, key: string, fallback: number) => {
    const raw = el?.getAttribute('w:' + key)
    return raw && /^\d+$/.test(raw) ? Number(raw) / 20 : fallback
  }
  const landscape = size?.getAttribute('w:orient') === 'landscape'
  const width = points(size, 'w', landscape ? 842 : 595)
  const height = points(size, 'h', landscape ? 595 : 842)
  const [top, right, bottom, left] = ['top', 'right', 'bottom', 'left'].map(k => points(margins, k, 72))
  // With a fraction of a pixel left over, Chrome draws the top border of the next row at the foot of the page.
  const rest = ((height - top - bottom) * 4 / 3 % 1) * 0.75
  const margin = [top, right, bottom + rest, left].map(n => Number(n.toFixed(3)) + 'pt').join(' ')
  const name = 'word' + index
  return { width, name, inner: Math.floor((height - top - bottom) * 4 / 3), rule: `@page ${name} { size: ${width}pt ${height}pt; margin: ${margin};` }
}

type Properties = Record<string, string>
interface Paragraph {
  type?: string
  text?: string
  runProps?: { fontSize?: string }
  keepNext?: boolean
  pageBreakBefore?: boolean
  sectionProps?: object
  styleName?: string
  cssStyle?: Properties
  className?: string
  children?: Paragraph[]
}
interface Style {
  id?: string
  paragraphProps?: Paragraph
  styles: { target: string, values: Properties }[]
}

// docx-preview 0.4.1 emits "null" in border shorthands for missing attributes.
function prepareBorders(part: { _xmlDocument: Document, parseXml(root: Element): void }) {
  const xml = part._xmlDocument
  let changed = false
  for (const group of ['tblBorders', 'tcBorders', 'pBdr']) {
    for (const borders of xml.getElementsByTagName('w:' + group)) {
      for (const edge of borders.children) {
        if (['nil', 'none'].includes(edge.getAttribute('w:val') ?? '')) continue
        for (const [name, value] of [['w:color', 'auto'], ['w:sz', '4']]) {
          if (edge.hasAttribute(name)) continue
          edge.setAttributeNS(borders.namespaceURI, name, value)
          changed = true
        }
      }
    }
  }
  if (changed) part.parseXml(xml.documentElement)
}

function fixSpacing(css?: Properties) {
  const line = Number(css?.['line-height'])
  if (css && line > 0) css['line-height'] = line === 1 ? 'normal' : `calc(${line} * 1lh)`
}

function isEmptyParagraph(item: Paragraph) {
  return item.type === 'paragraph' && item.children?.every(run =>
    run.type === 'run' && run.children?.every(child => child.type === 'text' && !child.text))
}

function prepareStyles(styles: Style[], children: Paragraph[]) {
  const keep = new Set(styles.filter(s => s.paragraphProps?.keepNext).map(s => s.id))
  for (const style of styles) {
    for (const rule of style.styles) {
      // 0.4.1 puts docDefaults on spans, overriding Normal inherited from p.
      if (!style.id && rule.target === 'span') rule.target = 'p'
      fixSpacing(rule.values)
    }
  }
  function visit(item: Paragraph) {
    fixSpacing(item.cssStyle)
    // itemsToDocx also writes empty cells as runs with an empty text node.
    if (isEmptyParagraph(item)) {
      item.cssStyle ??= {}
      if (item.runProps?.fontSize) item.cssStyle['font-size'] = item.runProps.fontSize
      item.cssStyle['min-height'] = '1lh'
    }
    // The browser takes the line height from the paragraph, so text smaller than Normal would keep tall lines.
    const size = item.runProps?.fontSize
    if (item.type === 'paragraph' && size && item.children?.length &&
      item.children.every(run => run.type === 'run' && run.cssStyle?.['font-size'] === size)) {
      item.cssStyle ??= {}
      item.cssStyle['font-size'] = size
    }
    if (item.keepNext ?? keep.has(item.styleName)) {
      item.cssStyle ??= {}
      item.cssStyle['break-after'] = 'avoid'
    }
    item.children?.forEach(visit)
  }
  let index = 0
  for (const item of children) {
    visit(item)
    // Manual page breaks can produce several HTML sections for one Word section.
    item.className = `${item.className ?? ''} word-section-${index}`
    if (item.sectionProps) index++
  }
  // Only collapse body paragraphs after the last content or section/page break.
  for (let i = children.length - 1; i >= 0; i--) {
    const item = children[i]
    if (!isEmptyParagraph(item) || item.sectionProps || item.pageBreakBefore ||
      styles.some(s => s.id && s.id === item.styleName && s.paragraphProps?.pageBreakBefore)) break
    item.className += ' word-trailing-empty'
  }
}

const printCss = `
body { margin: 0; widows: 2; orphans: 2 }
section.docx { display: block; overflow: visible; margin: auto }
section.docx + section.docx { break-before: page }
.docx td { padding: 0 5.4pt }
.docx thead { display: table-header-group; break-inside: avoid }
@media print {
  section.docx article > p.word-trailing-empty { display: none !important }
  section.docx { width: auto !important; min-height: 0 !important; padding: 0 !important }
}`

export async function renderWord(file: File, iframe: HTMLIFrameElement, signal: AbortSignal) {
  if (/\.doc$/i.test(file.name)) throw new Error('File .doc chưa được hỗ trợ. Hãy lưu thành .docx trong Word rồi thử lại.')
  if (!/\.docx$/i.test(file.name)) throw new Error('Hãy chọn một file Word .docx.')
  try {
    const { parseAsync, renderDocument, defaultOptions } = await import('docx-preview')
    // Retain XML for properties omitted by the renderer. Data URLs need no blob URL cleanup.
    const options = {
      keepOrigin: true, useBase64URL: true, inWrapper: false, renderAltChunks: false,
      renderHeaders: false, renderFooters: false, breakPages: true, ignoreLastRenderedPageBreak: true,
    }
    const model = await parseAsync(await file.arrayBuffer(), options)
    signal.throwIfAborted()
    const part = model.documentPart
    const xml: Document = part._xmlDocument
    if (!xml.getElementsByTagName('w:body').length) throw new Error()
    const parts = new Map<string, Document>()
    for (const rel of part.rels ?? []) {
      if (/\/(header|footer)$/.test(rel.type)) {
        const source = model.findPartByRelId(rel.id, part)?._xmlDocument
        if (source) parts.set(rel.id, source)
      }
    }
    prepareBorders(part)
    if (model.stylesPart) prepareBorders(model.stylesPart)
    prepareStyles(model.stylesPart?.styles ?? [], part.body.children)
    const doc = iframe.contentDocument!
    const meta = doc.createElement('meta')
    meta.httpEquiv = 'Content-Security-Policy'
    meta.content = policy
    doc.head.replaceChildren(meta)
    doc.title = file.name.replace(/\.docx$/i, '')
    doc.body.replaceChildren()
    // Images receive their src asynchronously. Keep them under the frame's CSP.
    const nodes = await renderDocument(model, {
      ...options,
      h: element => doc.adoptNode(defaultOptions.h(element)),
    })
    signal.throwIfAborted()
    for (const node of nodes) (node.nodeName === 'STYLE' ? doc.head : doc.body).append(node)
    filterLinks(doc.body)
    doc.addEventListener('click', event => {
      if ((event.target as Element)?.closest?.('a[href]:not([href^="#"])')) event.preventDefault()
    })
    prepareTables(doc.body, xml)
    // Resolve Normal including theme variables before applying it to the page margins.
    const probe = doc.createElement('p')
    doc.querySelector('section.docx')!.append(probe)
    const normal = doc.defaultView!.getComputedStyle(probe)
    doc.documentElement.style.fontFamily = normal.fontFamily
    doc.documentElement.style.fontSize = normal.fontSize
    probe.remove()
    const refs = new Map<string, string>()
    const sections = Array.from(xml.getElementsByTagName('w:sectPr')).filter(el => ['body', 'pPr'].includes(el.parentElement!.localName))
    if (!sections.length) sections.push(xml.documentElement)
    let note = ''
    let width = 0
    const rules = sections.map((section, i) => {
      const layout = pageLayout(section, i)
      const boxes = wordMargins(section, parts, refs)
      if (boxes.note) note = boxes.note
      width = Math.max(width, layout.width)
      return { ...layout, css: layout.rule + boxes.boxes + '}' +
        (boxes.first === null ? '' : `@page ${layout.name}:first { ${boxes.first} }`) }
    })
    let index = 0
    for (const el of doc.querySelectorAll<HTMLElement>('section.docx')) {
      const marker = el.querySelector('article > *')?.className.match(/word-section-(\d+)/)
      if (marker) index = Number(marker[1])
      const rule = rules[index] ?? rules.at(-1)!
      el.style.page = rule.name
      el.style.width = rule.width + 'pt'
    }
    const style = doc.createElement('style')
    style.textContent = printCss + rules.map(r => r.css).join('\n')
    doc.head.append(style)
    await Promise.all(Array.from(doc.querySelectorAll('img'), img => img.decode().catch(() => {})))
    await doc.fonts?.ready
    for (const el of doc.querySelectorAll<HTMLElement>('section.docx')) {
      releaseTallGroups(el, (rules.find(r => r.name === el.style.page) ?? rules[0]).inner)
    }
    return { width: Math.ceil(width * 4 / 3) + 18, note }
  } catch (cause) {
    signal.throwIfAborted()
    throw new Error('Không đọc được file .docx. File có thể bị hỏng hoặc được bảo vệ bằng mật khẩu.', { cause })
  }
}

export function printWord(iframe: HTMLIFrameElement, filename: string) {
  const win = iframe.contentWindow!
  const previous = document.title
  document.title = win.document.title = filename.replace(/\.docx$/i, '')
  const restore = () => {
    document.title = previous
    win.removeEventListener('afterprint', restore)
    window.removeEventListener('afterprint', restore)
  }
  win.addEventListener('afterprint', restore)
  window.addEventListener('afterprint', restore)
  try {
    win.print()
  } catch (error) {
    restore()
    throw error
  }
}

