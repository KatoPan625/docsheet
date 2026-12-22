import type { Row, SourceFile } from './merge'

export function editCell<T extends SourceFile>(files: T[], origin: Row['origin'], col: number, value: string): T[] {
  if (!Number.isSafeInteger(col) || col < 0) throw new RangeError('Chỉ số cột không hợp lệ')
  const { file, section, table, row } = origin
  const source = files[file]
  const part = source.sections[section]
  const rows = part.tables[table]
  const cells = [...rows[row]]
  while (cells.length < col) cells.push('')
  cells[col] = value
  const updated = { ...part, tables: part.tables.with(table, rows.with(row, cells)) }
  const scores = part.confs?.[table]
  const cell = scores?.[row]?.[col]
  if (scores && cell?.conf !== undefined) {
    updated.confs = part.confs!.with(table, scores.with(row, scores[row].with(col, { src: cell.src })))
  }
  return files.with(file, { ...source, sections: source.sections.with(section, updated) })
}
