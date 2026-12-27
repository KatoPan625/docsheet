import { normalizeFolded, type SearchHit } from './searchIndex'
import type { Sheet } from '../excel/xlsx'

const STT_HEADER = /^(?:stt|tt)$/

function isSttHeader(label: string): boolean {
  return STT_HEADER.test(normalizeFolded(label).replace(/\./g, ''))
}

function uniqueHeaders(headers: string[]): string[] {
  const counts = new Map<string, number>()
  const reserved = new Set(headers.map((h) => h.trim()))
  return headers.map((raw) => {
    const base = raw.trim() || 'Cột'
    let n = (counts.get(base) ?? 0) + 1
    while (n > 1 && reserved.has(`${base} (${n})`)) n++
    counts.set(base, n)
    return n === 1 ? base : `${base} (${n})`
  })
}

export function hitsToSheet(hits: SearchHit[]): Sheet {
  const dynamicCols: string[] = []
  const dynamicSet = new Set<string>()
  let hasParagraph = false

  for (const hit of hits) {
    if (hit.kind === 'paragraph') {
      hasParagraph = true
      continue
    }
    const headers = uniqueHeaders(hit.colHeaders)
    const skipCol0 = Boolean(hit.stt && headers.length && isSttHeader(headers[0]))
    for (let c = 0; c < headers.length; c++) {
      if (skipCol0 && c === 0) continue
      const name = headers[c]
      if (!dynamicSet.has(name)) {
        dynamicSet.add(name)
        dynamicCols.push(name)
      }
    }
  }

  if (hasParagraph && !dynamicSet.has('Nội dung')) {
    dynamicCols.push('Nội dung')
  }

  const colIndex = new Map(dynamicCols.map((name, idx) => [name, idx]))
  const headerRow = ['File', 'Mục', 'STT', ...dynamicCols]
  const rows: string[][] = [headerRow]

  for (const hit of hits) {
    const extra = Array.from({ length: dynamicCols.length }, () => '')
    if (hit.kind === 'paragraph') {
      const idx = colIndex.get('Nội dung')
      if (idx !== undefined) extra[idx] = hit.cells[0] ?? ''
    } else {
      const headers = uniqueHeaders(hit.colHeaders)
      const skipCol0 = Boolean(hit.stt && headers.length && isSttHeader(headers[0]))
      for (let c = 0; c < headers.length; c++) {
        if (skipCol0 && c === 0) continue
        const idx = colIndex.get(headers[c])
        if (idx !== undefined) extra[idx] = hit.cells[c] ?? ''
      }
    }
    rows.push([hit.filePath, hit.section, hit.stt, ...extra])
  }

  return {
    name: 'Kết quả tìm kiếm',
    rows,
    headerRows: [0],
  }
}
