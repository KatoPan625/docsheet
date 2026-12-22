export function cssString(value: string): string {
  return '"' + value.replace(/["\\\p{Cc}<>]/gu, c => '\\' + c.charCodeAt(0).toString(16) + ' ') + '"'
}

function counter(instruction: string) {
  switch (instruction.trim().split(/\s/)[0].toUpperCase()) {
    case 'PAGE': return 'counter(page)'
    case 'NUMPAGES': return 'counter(pages)'
    default: return ''
  }
}

const omitted = ['tbl', 'pict', 'drawing', 'object']

function paragraphContent(p: Element) {
  const tokens: string[] = []
  let instruction = ''
  let skipResult = false
  function walk(el: Element) {
    if (omitted.includes(el.localName)) return
    if (el.localName === 'fldSimple') {
      const token = counter(el.getAttribute('w:instr') ?? '')
      if (token) {
        tokens.push(token)
        return
      }
    } else if (el.localName === 'instrText') {
      instruction += el.textContent
    } else if (el.localName === 'fldChar') {
      const type = el.getAttribute('w:fldCharType')
      const token = counter(instruction)
      // The stored result is the page number from the last Word layout.
      if (token && (type === 'separate' || type === 'end')) tokens.push(token)
      skipResult = type === 'separate' && !!token
      instruction = ''
    } else if (!skipResult && el.localName === 't') tokens.push(cssString(el.textContent ?? ''))
    else if (el.localName === 'br') tokens.push(cssString('\n'))
    else if (el.localName === 'tab' && el.parentElement?.localName === 'r') tokens.push('" "')
    for (const child of el.children) walk(child)
  }
  walk(p)
  return tokens.join(' ')
}

export function wordMargins(section: Element, parts: Map<string, Document>, refs = new Map<string, string>()) {
  let note = ''
  let titlePage = false
  for (const el of section.children) {
    if (el.localName === 'titlePg') titlePage = !['0', 'false', 'off'].includes(el.getAttribute('w:val') ?? '')
    if (el.localName === 'headerReference' || el.localName === 'footerReference') {
      refs.set(el.localName + el.getAttribute('w:type'), el.getAttribute('r:id') ?? '')
    }
  }

  function boxes(type: string) {
    const content = new Map<string, string>()
    for (const [part, position] of [['header', 'top'], ['footer', 'bottom']]) {
      const doc = parts.get(refs.get(part + 'Reference' + type) ?? '')
      if (!doc) continue
      if (omitted.some(name => doc.getElementsByTagName('w:' + name).length)) {
        note = 'Đã bỏ qua ảnh và bảng ở đầu trang hoặc chân trang.'
      }
      paragraphs: for (const p of doc.getElementsByTagName('w:p')) {
        for (let parent = p.parentElement; parent; parent = parent.parentElement) {
          if (omitted.includes(parent.localName)) continue paragraphs
        }
        const value = paragraphContent(p)
        if (!value) continue
        const jc = p.getElementsByTagName('w:jc')[0]?.getAttribute('w:val')
        const align = jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left'
        const key = position + '-' + align
        const prev = content.get(key)
        content.set(key, prev ? prev + ' "\\a " ' + value : value)
      }
    }
    return content
  }

  const normal = boxes('default')
  const first = titlePage ? boxes('first') : null
  if (first) {
    for (const key of normal.keys()) if (!first.has(key)) first.set(key, 'none')
  }
  const css = (map: Map<string, string>) => Array.from(map, ([key, value]) =>
    '@' + key + ' { content: ' + value + '; white-space: pre-wrap; }',
  ).join('\n')
  return { boxes: css(normal), first: first && css(first), note }
}
