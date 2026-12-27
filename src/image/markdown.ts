import type { Item } from '../docx/parseDocx'
import { normalizeOcrCellText } from '../pdf/ocrImage'
import { choiceLabel } from './orderImageText'

const escapeInline = (s: string): string => s.replace(/([<*_`])/g, '\\$1')

const escapeParagraphLine = (s: string): string =>
  // Escape inline chars first so a leading '*' becomes '\*' instead of '\\*'.
  escapeInline(s).replace(/^([#>+\-=])/, '\\$1')

const escapeCell = (raw: string): string =>
  raw
    .replace(/\r\n?/g, '\n')
    .trim()
    .replace(/\\/g, '\\\\')
    .replace(/([|<*_`])/g, '\\$1')
    // Replace newlines last so <br> is not escaped.
    .replace(/\n/g, '<br>')

const isTableEmpty = (rows: string[][]): boolean =>
  rows.every((row) => row.every((cell) => !cell?.trim()))

function formatTable(rows: string[][], fix: (s: string) => string): string | null {
  if (isTableEmpty(rows)) return null
  const cols = Math.max(0, ...rows.map((r) => r.length))
  if (cols === 0) return null
  const padRow = (row: string[]) => {
    const cells = Array.from({ length: cols }, (_, i) => {
      return escapeCell(fix(row[i] ?? ''))
    })
    return '| ' + cells.join(' | ') + ' |'
  }
  const sep = '| ' + Array.from({ length: cols }, () => '---').join(' | ') + ' |'
  return [padRow(rows[0]), sep, ...rows.slice(1).map(padRow)].join('\n')
}

export function nextMeaningfulItem(items: Item[], from: number): Item | undefined {
  for (let i = from; i < items.length; i++) {
    const it = items[i]
    if (it.kind === 'p' && !it.text.trim()) continue
    if (it.kind === 'h' && !it.h.title.trim()) continue
    if (it.kind === 't' && isTableEmpty(it.rows)) continue
    return it
  }
  return undefined
}

export function singleRowToText(item: Item): Item[] {
  if (item.kind !== 't') return [item]
  const index = item.rows.findIndex((row) => row.some((s) => s.trim()))
  if (index < 0) return []
  if (item.rows.slice(index + 1).some((row) => row.some((s) => s.trim()))) return [item]

  const row = item.rows[index]
  const scores = item.confs?.[index]?.flatMap((cell, c) =>
    cell?.conf !== undefined && row[c]?.trim() ? [cell.conf] : []) ?? []
  if (scores.length && scores.reduce((sum, score) => sum + score, 0) / scores.length < 60) return []
  return [{ kind: 'p', text: row.map((s) => s.trim()).filter(Boolean).join(' ') }]
}

/** Convert extracted items into GFM Markdown while preserving OCR line breaks. */
export function itemsToMarkdown(input: Item[], { ocr = true, repair = ocr, paragraphs = false, choices = false }: {
  ocr?: boolean
  /** false: the scanned pages of a mixed file are repaired already */
  repair?: boolean
  paragraphs?: boolean
  choices?: boolean
} = {}): string {
  const items = ocr ? input.flatMap(singleRowToText) : input
  const fix = repair ? normalizeOcrCellText : (s: string) => s
  const blocks: string[] = []
  let paraLines: string[] = []

  const flushPara = () => {
    if (!paraLines.length) return
    blocks.push(paraLines.join('  \n'))
    paraLines = []
  }

  for (let i = 0; i < items.length; i++) {
    const item = items[i]
    if (item.kind === 'p') {
      const first = choices && choiceLabel(item.text.trim())
      if (first) {
        const list = [first.text]
        while (i + list.length < items.length) {
          const next = items[i + list.length]
          const label = next.kind === 'p' && choiceLabel(next.text.trim())
          if (!label || label.code !== first.code + list.length) break
          list.push(label.text)
        }
        if (list.length >= 2) {
          flushPara()
          blocks.push(list.map(s => '- ' + escapeInline(fix(s))).join('\n'))
          i += list.length - 1
          continue
        }
      }
      if (paragraphs || !item.text.trim()) flushPara()
      for (const line of item.text.split(/\r?\n/)) {
        const clean = fix(line).trim()
        if (clean) paraLines.push(escapeParagraphLine(clean))
      }
      continue
    }

    if (item.kind === 'h') {
      const title = fix(item.h.title).trim()
      if (!title) continue
      if (item.h.level <= 1) {
        flushPara()
        blocks.push(`## ${escapeInline(title)}`)
      } else if (item.h.level === 2 && (!ocr || nextMeaningfulItem(items, i + 1)?.kind === 't')) {
        flushPara()
        blocks.push(`### ${escapeInline(title)}`)
      } else {
        // OCR labels every "1. …" line as level 2; keep non-table lines as plain paragraphs.
        paraLines.push(escapeParagraphLine(title))
      }
      continue
    }

    const md = formatTable(item.rows, fix)
    if (md) {
      flushPara()
      blocks.push(md)
    }
  }

  flushPara()
  return blocks.join('\n\n')
}
