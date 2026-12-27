import JSZip from 'jszip'
import { fold } from './parseDocx'

/**
 * Set a Word file to the layout of Nghị định 30/2020/NĐ-CP, Phụ lục I. Only formatting changes: the words, tables,
 * pictures and numbering stay as they are.
 */

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const FONT = 'Times New Roman'
const mm = (n: number) => Math.round((n * 1440) / 25.4)

// Allowed: top and bottom 20-25 mm, left 30-35 mm, right 15-20 mm; body 13-14 pt, first line 1 or 1.27 cm,
// at least 6 pt between paragraphs, 1 to 1.5 lines.
const PAGE = { short: 11906, long: 16838, top: mm(20), bottom: mm(20), left: mm(30), right: mm(15) }
const BODY = 14
const INDENT = 720
const GAP = 120

// Word refuses a file whose properties are out of schema order.
const ORDER: Record<string, string[]> = {
  pPr: 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' '),
  rPr: 'ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split(' '),
  sectPr: 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange'.split(' '),
}

const parse = (xml: string) => {
  const doc = new DOMParser().parseFromString(xml.replace(/^\uFEFF?\s*<\?xml[^>]*\?>/, ''), 'application/xml')
  if (doc.getElementsByTagName('parsererror').length) throw new Error('XML')
  return doc
}
const serialize = (doc: Document) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/, '')

const child = (el: Element | undefined, name: string) => el && Array.from(el.children).find((c) => c.nodeName === 'w:' + name)
const children = (el: Element, name: string) => Array.from(el.children).filter((c) => c.nodeName === 'w:' + name)
const attr = (el: Element | undefined, name: string) => el?.getAttribute('w:' + name) ?? undefined
const num = (el: Element | undefined, name: string) => Number(attr(el, name)) || 0

/** The property group of a paragraph, run or section, created as its first child when missing. */
function group(el: Element, name: 'pPr' | 'rPr') {
  let found = child(el, name)
  if (!found) {
    found = el.ownerDocument.createElementNS(W, 'w:' + name)
    if (el.nodeName === 'w:pPr') insert(el, found)
    else el.insertBefore(found, el.firstChild)
  }
  return found
}

function insert(parent: Element, el: Element) {
  const order = ORDER[parent.localName]
  const at = order.indexOf(el.localName)
  parent.insertBefore(el, Array.from(parent.children).find((c) => order.indexOf(c.localName) > at) ?? null)
}

/** Replace one property; no attributes = remove it. */
function set(parent: Element, name: string, attrs?: Record<string, string | number>) {
  for (const old of children(parent, name)) old.remove()
  if (!attrs) return
  const el = parent.ownerDocument.createElementNS(W, 'w:' + name)
  for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W, 'w:' + k, String(v))
  insert(parent, el)
}

/** Runs of a paragraph, without the text boxes anchored in it. */
const runsOf = (p: Element) => Array.from(p.getElementsByTagName('w:r')).filter((r) => nearest(r, 'w:p') === p)
function nearest(el: Element, name: string) {
  let up = el.parentElement
  while (up && up.nodeName !== name) up = up.parentElement
  return up
}
const runText = (r: Element) => children(r, 't').map((t) => t.textContent).join('')
const textOf = (p: Element) => runsOf(p).map(runText).join('')
/** "Nguyễn Văn Mẫu": two to six capitalised words. */
const isName = (s: string) => /^\s*\p{Lu}\p{Ll}*(\s+\p{Lu}\p{Ll}*){1,5}\s*$/u.test(s.normalize('NFC'))
/** Lower case, no diacritics, single spaces. */
const plain = (s: string) => fold(s.normalize('NFC')).replace(/\s+/g, ' ').trim()

const NATION_TEXT = 'cong hoa xa hoi chu nghia viet nam'
const isNation = (t: string) => t === NATION_TEXT
/** Both lines typed as one paragraph with a line break. */
const isTitleBlock = (t: string) => /^cong hoa xa hoi chu nghia viet nam ?doc lap ?[-–—] ?tu do ?[-–—] ?hanh phuc[^\p{L}\d]*$/u.test(t)
const isMotto = (t: string) => /^doc lap ?[-–—] ?tu do ?[-–—] ?hanh phuc$/.test(t)
const isDate = (t: string) => /^(?!hom nay|vao |tu |den )[^,]{2,45}, ?ngay [\d\s.…_/]*thang [\d\s.…_/]*nam [\d\s.…_/]*$/.test(t)
const isChapter = (t: string) => /^((phan|chuong) (thu )?[ivxlc\d]+|(tieu )?muc \d+)[.:]?$/.test(t)
const isType = (t: string) => /^(nghi quyet|quyet dinh|chi thi|quy che|quy dinh|thong cao|thong bao|huong dan|chuong trinh|ke hoach|phuong an|de an|du an|bao cao|bien ban|to trinh|cong dien|giay moi|giay gioi thieu|giay uy quyen)$/.test(t)
const isUpper = (s: string) => /\p{L}/u.test(s) && s === s.toLocaleUpperCase('vi')
const isRecipients = (t: string) => /^noi nhan ?:?$/.test(t)

export async function formatDocx(data: ArrayBuffer | Uint8Array): Promise<{ blob: Blob; notes: string[] }> {
  let zip: JSZip
  let doc: Document
  let styleDoc: Document | undefined
  try {
    zip = await JSZip.loadAsync(data)
    doc = parse(await zip.file('word/document.xml')!.async('string'))
    const styles = await zip.file('word/styles.xml')?.async('string')
    styleDoc = styles ? parse(styles) : undefined
  } catch (cause) {
    throw new Error('Không đọc được file .docx. File có thể bị hỏng hoặc được bảo vệ bằng mật khẩu.', { cause })
  }
  if (Object.keys(zip.files).some((n) => n.startsWith('_xmlsignatures/'))) {
    throw new Error('File đã ký số. Chỉnh định dạng sẽ làm mất hiệu lực chữ ký, nên trang không chỉnh file này.')
  }
  const body = doc.getElementsByTagName('w:body')[0]
  if (!body) throw new Error('Không đọc được nội dung Word (chỉ hỗ trợ .docx)')
  const notes: string[] = []

  /* Styles: the value a paragraph or run really has */
  const styles = new Map(Array.from(styleDoc?.getElementsByTagName('w:style') ?? []).map((s) => [attr(s, 'styleId')!, s]))
  const defaultStyle = [...styles.values()].find((s) => attr(s, 'type') === 'paragraph' && /^(1|true)$/.test(attr(s, 'default') ?? ''))
  const defaults = styleDoc?.getElementsByTagName('w:docDefaults')[0]
  const inherited = (style: Element | undefined, props: 'pPr' | 'rPr', name: string, has: (el: Element) => boolean) => {
    const seen = new Set<Element>()
    for (let s = style; s && !seen.has(s); s = styles.get(attr(child(s, 'basedOn'), 'val') ?? '')) {
      seen.add(s)
      const found = child(child(s, props), name)
      if (found && has(found)) return found
    }
  }
  const lookup = (p: Element, r: Element | null, props: 'pPr' | 'rPr', name: string, has: (el: Element) => boolean = () => true) => {
    const own = child(child(r ?? p, props), name)
    if (own && has(own)) return own
    const runStyle = r && styles.get(attr(child(child(r, 'rPr'), 'rStyle'), 'val') ?? '')
    const paraStyle = styles.get(attr(child(child(p, 'pPr'), 'pStyle'), 'val') ?? '') ?? defaultStyle
    const fromStyle = (runStyle && inherited(runStyle, props, name, has)) || inherited(paraStyle, props, name, has)
    if (fromStyle) return fromStyle
    const base = child(child(child(defaults, props + 'Default'), props), name)
    return base && has(base) ? base : undefined
  }
  const fontOf = (p: Element, r: Element) => {
    const el = lookup(p, r, 'rPr', 'rFonts', (f) => Boolean(attr(f, 'ascii') ?? attr(f, 'hAnsi')))
    return attr(el, 'ascii') ?? attr(el, 'hAnsi') ?? ''
  }

  // Old fonts (.VnTime, VNI-Times) draw Vietnamese with other character codes: a new font would turn the text into rubbish.
  const paragraphs = Array.from(doc.getElementsByTagName('w:p'))
  const oldText = paragraphs.flatMap((p) => runsOf(p).filter((r) => /^(\.Vn|VNI[- ])/i.test(fontOf(p, r))).map(runText)).join('')
  if (/[\u00A1-\u00FF]/.test(oldText) && !/[\u1EA0-\u1EF9]/.test(oldText.normalize('NFC'))) {
    throw new Error('File dùng font cũ (.VnTime hoặc VNI). Hãy chuyển mã sang Unicode trước, ví dụ bằng UniKey, rồi thả lại.')
  }

  /* Font and colour: every run, text boxes included */
  const setFont = (rPr: Element) => set(rPr, 'rFonts', { ascii: FONT, hAnsi: FONT, eastAsia: FONT, cs: FONT })
  const shaded = (el: Element | undefined) => {
    const fill = attr(child(el, 'shd'), 'fill')
    return Boolean(fill && !/^(auto|ffffff)$/i.test(fill))
  }
  for (const p of paragraphs) {
    const cell = nearest(p, 'w:tc')
    const onColour = shaded(child(p, 'pPr')) || shaded(child(cell ?? undefined, 'tcPr'))
    for (const r of runsOf(p)) {
      const symbols = /symbol|wingdings|webdings/i.test(fontOf(p, r)) || /[\uE000-\uF8FF]/.test(runText(r))
      const rPr = group(r, 'rPr')
      if (!symbols) setFont(rPr)
      if (!onColour && !shaded(rPr)) set(rPr, 'color', { val: '000000' }) // white text on a dark cell must stay readable
    }
    setFont(group(group(p, 'pPr'), 'rPr'))
  }

  const setSize = (p: Element, pt: number) => {
    for (const rPr of [group(group(p, 'pPr'), 'rPr'), ...runsOf(p).map((r) => group(r, 'rPr'))]) {
      set(rPr, 'sz', { val: pt * 2 })
      set(rPr, 'szCs', { val: pt * 2 })
    }
  }
  const setStyle = (p: Element, name: 'b' | 'i', on: boolean) => {
    for (const r of runsOf(p)) {
      set(group(r, 'rPr'), name, on ? {} : { val: 0 })
      set(group(r, 'rPr'), name + 'Cs', on ? {} : { val: 0 })
    }
  }
  const setParagraph = (p: Element, change: { align?: string; first?: number; before?: number; after?: number; line?: number }) => {
    const pPr = group(p, 'pPr')
    if (change.align) set(pPr, 'jc', { val: change.align })
    if (change.first !== undefined) set(pPr, 'ind', { left: 0, right: 0, firstLine: change.first })
    if (change.after !== undefined) {
      set(pPr, 'spacing', { before: change.before ?? 0, after: change.after, line: change.line ?? 240, lineRule: 'auto' })
      set(pPr, 'contextualSpacing', { val: 0 }) // else Word drops the gap between paragraphs of one style
    }
  }
  const alignOf = (p: Element) => attr(lookup(p, null, 'pPr', 'jc'), 'val') ?? 'left'
  const lineOf = (p: Element) => {
    const s = lookup(p, null, 'pPr', 'spacing', (el) => el.hasAttribute('w:line'))
    const line = (attr(s, 'lineRule') ?? 'auto') === 'auto' ? num(s, 'line') : 0
    return Math.min(360, Math.max(240, line || 240))
  }

  /* Sections */
  const sections = Array.from(doc.getElementsByTagName('w:sectPr')).filter((s) => s.parentElement?.nodeName !== 'w:sectPrChange')
  if (!sections.length) sections.push(body.appendChild(doc.createElementNS(W, 'w:sectPr')))
  const widths = new Map<Element, number>()
  for (const s of sections) {
    const size = child(s, 'pgSz')
    const wide = attr(size, 'orient') === 'landscape' || num(size, 'w') > num(size, 'h')
    const [w, h] = wide ? [PAGE.long, PAGE.short] : [PAGE.short, PAGE.long]
    const margins = child(s, 'pgMar')
    set(s, 'pgSz', { w, h, ...(wide ? { orient: 'landscape' } : {}) })
    set(s, 'pgMar', {
      top: PAGE.top, right: PAGE.right, bottom: PAGE.bottom, left: PAGE.left,
      header: Math.min(num(margins, 'header') || 567, 567), footer: Math.min(num(margins, 'footer') || 567, 567), gutter: 0,
    })
    widths.set(s, w - PAGE.left - PAGE.right)
  }

  /* Blocks of the page, content controls opened */
  const blocks: Element[] = []
  const collect = (el: Element) => {
    for (const c of Array.from(el.children)) {
      if (c.nodeName === 'w:p' || c.nodeName === 'w:tbl') blocks.push(c)
      else if (c.nodeName === 'w:sdt') collect(child(c, 'sdtContent') ?? c)
      else if (/^w:(ins|smartTag|customXml)$/.test(c.nodeName)) collect(c)
    }
  }
  collect(body)

  const NATION = 5450 // twips of the national title in bold Times New Roman 13
  const nation = (available: number) => (NATION <= available ? 13 : 12)
  /** The heading and signature parts of an official letter. False: not one of them. */
  const formatPart = (p: Element, t: string, size: number) => {
    if (isTitleBlock(t)) {
      setSize(p, size)
      for (const r of runsOf(p)) { // the motto, one size larger, when it is a run of its own
        if (!/\p{Ll}/u.test(runText(r)) || plain(runText(r)).includes('cong hoa')) continue
        for (const name of ['sz', 'szCs']) set(group(r, 'rPr'), name, { val: (size + 1) * 2 })
      }
    } else if (isNation(t)) setSize(p, size)
    else if (isMotto(t) || isDate(t)) setSize(p, size + 1)
    else return false
    if (isDate(t)) setStyle(p, 'i', true)
    else setStyle(p, 'b', true)
    setParagraph(p, { align: isDate(t) && alignOf(p) !== 'center' ? 'right' : 'center', first: 0, after: 0 })
    return true
  }

  const keepRow = (row: Element) => {
    let trPr = child(row, 'trPr')
    if (!trPr) {
      trPr = doc.createElementNS(W, 'w:trPr')
      row.insertBefore(trPr, Array.from(row.children).find((c) => c.nodeName !== 'w:tblPrEx') ?? null)
    }
    if (!child(trPr, 'cantSplit')) trPr.insertBefore(doc.createElementNS(W, 'w:cantSplit'), trPr.firstChild)
  }

  let scaled = 0
  /** True when the table holds the recipients and the signature. */
  const formatTable = (table: Element, available: number): boolean => {
    const cells = Array.from(table.getElementsByTagName('w:p')).map((p) => ({ p, t: plain(textOf(p)), cell: nearest(p, 'w:tc') }))
    // the whole block can be one paragraph with line breaks
    const home = cells.find(({ t }) => t.startsWith(NATION_TEXT))?.cell
    const letterhead = Boolean(home)
    const recipients = cells.find(({ t }) => isRecipients(t))?.cell
    const grid = children(child(table, 'tblGrid') ?? table, 'gridCol')
    const total = grid.reduce((sum, c) => sum + num(c, 'w'), 0)
    const floating = child(child(table, 'tblPr'), 'tblpPr')
    if (total > available && !floating) {
      scaled++
      const shrink = (el: Element | undefined) => {
        if (el && (attr(el, 'type') ?? 'dxa') === 'dxa' && num(el, 'w')) el.setAttributeNS(W, 'w:w', String(Math.floor((num(el, 'w') * available) / total)))
      }
      grid.forEach(shrink)
      shrink(child(child(table, 'tblPr'), 'tblW'))
      child(child(table, 'tblPr'), 'tblInd')?.remove()
      for (const row of children(table, 'tr')) for (const tc of children(row, 'tc')) shrink(child(child(tc, 'tcPr'), 'tcW'))
    }
    if (recipients) for (const row of children(table, 'tr')) keepRow(row) // the signature stays on one page
    if (!letterhead && !recipients) return false // a table of data keeps its sizes: they were chosen to fit the columns
    const homeCell = child(child(home ?? undefined, 'tcPr'), 'tcW')
    // cell widths can also be a share of the page: the grid then has the real ones
    let homeWidth = (attr(homeCell, 'type') === 'dxa' && num(homeCell, 'w')) || (grid.length === 2 && num(grid[1], 'w')) || available / 2
    if (home && grid.length === 2 && homeWidth < (NATION * 12) / 13 + 216 && home.nextElementSibling === null && !floating) {
      // two equal halves would break the national title in two lines
      const sum = Math.min(total, available)
      const right = Math.round(Math.max(sum * 0.6, Math.min((NATION * 12) / 13 + 240, sum * 0.65)))
      const halves = [sum - right, right]
      grid.forEach((c, k) => c.setAttributeNS(W, 'w:w', String(halves[k])))
      for (const row of children(table, 'tr')) children(row, 'tc').forEach((tc, k, all) => {
        const w = child(child(tc, 'tcPr'), 'tcW')
        if (all.length !== 2) return
        w?.setAttributeNS(W, 'w:w', String(halves[k]))
        w?.setAttributeNS(W, 'w:type', 'dxa')
      })
      homeWidth = halves[1]
    }
    const size = letterhead ? nation(homeWidth - 216) : 13
    let listing = false
    for (const { p, t, cell } of cells) {
      if (!t || textOf(p).includes('\t') || formatPart(p, t, size)) continue
      if (cell !== recipients && !lookup(p, null, 'pPr', 'numPr')) set(group(p, 'pPr'), 'jc', { val: 'center' })
      if (letterhead) {
        if (/^so ?:/.test(t)) setSize(p, 13)
        else if (/^v ?\/ ?v /.test(t)) setSize(p, 12)
        else if (isUpper(textOf(p))) setSize(p, size)
        continue
      }
      if (cell !== recipients) {
        setSize(p, BODY)
        if (isUpper(textOf(p)) || isName(textOf(p))) setStyle(p, 'b', true)
      } else if (isRecipients(t)) {
        listing = true
        formatRecipients(p, true)
      } else if (listing) formatRecipients(p, false)
    }
    return Boolean(recipients)
  }
  const formatRecipients = (p: Element, title: boolean) => {
    setSize(p, title ? 12 : 11)
    if (title) {
      setStyle(p, 'b', true)
      setStyle(p, 'i', true)
    }
    setParagraph(p, { align: 'left', ...(lookup(p, null, 'pPr', 'numPr') ? {} : { first: 0 }), after: 0 })
  }

  /** Tabs or spaces typed to indent the first line: the real indent replaces them. */
  const stripTypedIndent = (p: Element) => {
    for (const r of runsOf(p)) {
      for (const c of Array.from(r.children)) {
        if (c.nodeName === 'w:rPr' || c.nodeName === 'w:lastRenderedPageBreak') continue
        if (c.nodeName === 'w:tab') c.remove()
        else if (c.nodeName === 'w:t') {
          c.textContent = c.textContent!.trimStart()
          if (c.textContent) return
        } else return
      }
    }
  }

  // The letterhead typed with tabs instead of a table: its sizes were chosen so that both halves fit on one line.
  const texts = blocks.map((b) => (b.nodeName === 'w:p' ? plain(textOf(b)) : ''))
  const headEnd = texts.slice(0, 15).findLastIndex((t) => isMotto(t) || isDate(t) || t.includes('cong hoa xa hoi chu nghia') || t.includes('doc lap - tu do'))
  let section = 0
  let listing = false
  let prose = false // past the legal grounds that open a decision
  let title = false // the line above is "Chương I", this one is its title
  let afterTable = false
  let ended = false // past "Nơi nhận": what follows is the signature
  blocks.forEach((p, i) => {
    const available = widths.get(sections[Math.min(section, sections.length - 1)])!
    if (child(child(p, 'pPr'), 'sectPr')) section++
    if (p.nodeName === 'w:tbl') {
      ended ||= formatTable(p, available)
      afterTable = true
      return
    }
    const t = texts[i]
    const before = afterTable && t ? GAP : 0
    afterTable = false
    if (!t) return
    if (t.startsWith('phu luc')) ended = false
    const inner = runsOf(p).flatMap((r) => Array.from(r.children)).filter((c) => /^w:(t|tab|br|ptab)$/.test(c.nodeName))
    const start = inner.findIndex((c) => c.nodeName === 'w:t' && c.textContent!.trim())
    const typed = inner.slice(0, start)
    const lead = typed.filter((c) => c.nodeName === 'w:tab').length * 7 + textOf(p).search(/\S/)
    const laidOut = lead > 14 || num(lookup(p, null, 'pPr', 'ind'), 'left') > mm(35) || inner.slice(start).some((c) => c.nodeName !== 'w:t' && attr(c, 'type') !== 'page') || / {5,}/.test(textOf(p).trim())
    if (isRecipients(t)) {
      listing = ended = true
      return formatRecipients(p, true)
    }
    if (listing && /^[-–+]/.test(t) && !laidOut) return formatRecipients(p, false)
    listing = false
    if (isTitleBlock(t) && !/\t| {5,}/.test(textOf(p)) && !typed.some((c) => c.nodeName === 'w:tab')) return void formatPart(p, t, 13)
    if (laidOut) {
      // placed by tabs, spaces or line breaks: moving it would pull it apart
      if (i > headEnd && !ended) setSize(p, BODY)
      return
    }
    if (formatPart(p, t, 13)) return
    if (ended) return // signature typed without a table, notes on how to fill in a form
    setSize(p, BODY)
    const wasTitle = title && isUpper(textOf(p))
    title = isChapter(t)
    if (title || wasTitle || (isType(t) && isUpper(textOf(p)))) {
      setStyle(p, 'b', true)
      return setParagraph(p, { align: 'center', first: 0, before, after: GAP, line: lineOf(p) })
    }
    const align = alignOf(p)
    if (align === 'center' || align === 'right' || align === 'end') {
      const next = blocks[i + 1]
      const sameTitle = next?.nodeName === 'w:p' && texts[i + 1] && alignOf(next) === align // lines of one title stay together
      return setParagraph(p, { first: align === 'center' ? 0 : undefined, before, after: i <= headEnd || sameTitle ? 0 : GAP, line: lineOf(p) })
    }
    if (!prose && /^can cu .*[;.]$/.test(t)) setStyle(p, 'i', true)
    else prose = true
    if (/^dieu \d+[a-z]?\. .{1,120}[^.;:,]$/.test(t)) setStyle(p, 'b', true) // an article with a title, not one that opens with its text
    const list = lookup(p, null, 'pPr', 'numPr')
    const numbered = list && attr(child(list, 'numId'), 'val') !== '0'
    if (!numbered) stripTypedIndent(p)
    setParagraph(p, { align: 'both', first: numbered ? undefined : INDENT, before, after: GAP, line: lineOf(p) })
  })
  if (scaled) notes.push(`Đã thu ${scaled} bảng cho vừa khổ giấy.`)

  if (paragraphs.some((p) => plain(textOf(p)) === 'dang cong san viet nam')) {
    notes.push('Đây có vẻ là văn bản của Đảng, loại có thể thức riêng, không theo Nghị định 30. Hãy đối chiếu trước khi dùng.')
  }

  /* Page number */
  const refs = ['header', 'footer'].flatMap((kind) => Array.from(doc.getElementsByTagName(`w:${kind}Reference`)))
  const relsFile = zip.file('word/_rels/document.xml.rels')
  const rels = relsFile && parse(await relsFile.async('string'))
  const targets = new Map(Array.from(rels?.documentElement.children ?? []).map((el) => [el.getAttribute('Id'), el.getAttribute('Target') ?? '']))
  let keep = false
  for (const ref of refs) {
    const target = targets.get(ref.getAttribute('r:id')) ?? ''
    const xml = await zip.file(target.startsWith('/') ? target.slice(1) : 'word/' + target)?.async('string')
    const part = xml ? parse(xml) : undefined
    const words = Array.from(part?.getElementsByTagName('w:t') ?? [], (t) => t.textContent).join('')
    // a bare page number ("2", "- 2 -") moves to where the rule wants it; anything else stays
    if (!part || /[^\d\s–—-]/.test(words) || ['a:blip', 'v:imagedata', 'w:object', 'w:tbl'].some((n) => part.getElementsByTagName(n).length)) keep = true
  }
  if (keep) notes.push('File đã có đầu trang hoặc chân trang riêng nên trang giữ nguyên phần đó, kể cả số trang.')
  else if (rels) {
    refs.forEach((ref) => ref.remove())
    for (const s of sections) set(s, 'titlePg')
    const types = parse(await zip.file('[Content_Types].xml')!.async('string'))
    const add = (target: Document, name: string, attrs: Record<string, string>) => {
      const el = target.createElementNS(target.documentElement.namespaceURI, name)
      for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v)
      target.documentElement.append(el)
    }
    add(rels, 'Relationship', { Id: 'rIdDocSheetPage', Type: R + '/header', Target: 'docsheet-page.xml' })
    add(types, 'Override', { PartName: '/word/docsheet-page.xml', ContentType: DOCX + '.header+xml' })
    zip.file('word/_rels/document.xml.rels', serialize(rels))
    zip.file('[Content_Types].xml', serialize(types))
    const rPr = `<w:rPr><w:rFonts w:ascii="${FONT}" w:hAnsi="${FONT}" w:cs="${FONT}"/><w:color w:val="000000"/><w:sz w:val="${BODY * 2}"/><w:szCs w:val="${BODY * 2}"/></w:rPr>`
    zip.file('word/docsheet-page.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="${W}"><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rPr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rPr}<w:t>2</w:t></w:r><w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r></w:p></w:hdr>`)
    const ref = doc.createElementNS(W, 'w:headerReference')
    ref.setAttributeNS(W, 'w:type', 'default')
    ref.setAttributeNS(R, 'r:id', 'rIdDocSheetPage')
    insert(sections[0], ref) // later sections take it over
    set(sections[0], 'titlePg', {})
  }

  zip.file('word/document.xml', serialize(doc))
  return { blob: await zip.generateAsync({ type: 'blob', mimeType: DOCX + '.document', compression: 'DEFLATE' }), notes }
}
