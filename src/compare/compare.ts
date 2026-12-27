import { listHeaderIndex, type Table } from '../docx/parseDocx'

export interface CompareSide {
  table: Table
  headerRow: number // 0-based index of the header row; data starts after it
  keyCols: number[]
}

export interface CompareResult {
  header: { a: string[]; b: string[] }
  onlyA: string[][] // rows of A whose key is missing in B
  onlyB: string[][]
  dupA: string[][] // rows sharing a key within A
  dupB: string[][]
  matched: number
  matchedA: string[][] // first row of A for every key also found in B
}

/** The "STT" row above the first numbered row, else the first row with ≥2 non-empty cells (skips a title row). 0-based. */
export function guessHeaderRow(t: Table): number {
  const list = listHeaderIndex(t)
  if (list >= 0) return list
  const i = t.findIndex((r) => r.filter((c) => c.trim()).length >= 2)
  return i < 0 ? 0 : i
}

export function normalizeKey(s: string, stripAccents = false): string {
  let k = s.normalize('NFC').replace(/\s+/g, ' ').trim().toLocaleLowerCase('vi')
  if (stripAccents) k = k.normalize('NFD').replace(/\p{M}/gu, '').replace(/đ/g, 'd')
  return k
}

function keyed(side: CompareSide, stripAccents: boolean) {
  const rows = side.table.slice(side.headerRow + 1)
  const map = new Map<string, string[][]>()
  const ordered: [string, string[]][] = []
  for (const r of rows) {
    const parts = side.keyCols.map((c) => normalizeKey(r[c] ?? '', stripAccents))
    if (parts.every((p) => !p)) continue // blank/separator rows
    const k = parts.join('\u0001')
    ordered.push([k, r])
    const group = map.get(k)
    if (group) group.push(r)
    else map.set(k, [r])
  }
  return { map, ordered }
}

export function compare(a: CompareSide, b: CompareSide, stripAccents = false): CompareResult {
  if (a.keyCols.length !== b.keyCols.length || !a.keyCols.length)
    throw new Error('Hai bên phải chọn cùng số cột khóa (ít nhất 1)')
  const { map: ma, ordered: rowsA } = keyed(a, stripAccents)
  const { map: mb, ordered: rowsB } = keyed(b, stripAccents)
  const only = (rows: [string, string[]][], other: Map<string, string[][]>) =>
    rows.filter(([k]) => !other.has(k)).map(([, row]) => row)
  const dups = (x: Map<string, string[][]>) => [...x.values()].filter((r) => r.length > 1).flat()
  return {
    header: { a: a.table[a.headerRow] ?? [], b: b.table[b.headerRow] ?? [] },
    onlyA: only(rowsA, mb),
    onlyB: only(rowsB, ma),
    dupA: dups(ma),
    dupB: dups(mb),
    matched: [...ma.keys()].filter((k) => mb.has(k)).length,
    matchedA: [...ma].filter(([k]) => mb.has(k)).map(([, rows]) => rows[0]),
  }
}
