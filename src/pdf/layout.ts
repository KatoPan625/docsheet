import {
  ARABIC,
  ROMAN,
  buildSections,
  editDistance,
  fold,
  isDataRow,
  isListHeader,
  reportInfoFromLines,
  type CellOcr,
  type Item,
  type ReportInfo,
  type Section,
  type Table,
  type TableConfs,
  type WordColumns,
} from '../docx/parseDocx'
import { detectRoles } from '../report/template'
import { normalizeOcrCellText } from './ocrImage'

export interface TextBox {
  str: string
  x: number
  y: number
  w: number
  h: number
  bold: boolean
  conf?: number
  para?: number
  trailingSpace?: boolean
  pageEndBreakAfter?: boolean
}

export interface HLine {
  y: number
  x1: number
  x2: number
}

export interface VLine {
  x: number
  y1: number
  y2: number
}

export interface PageLayout {
  fromOcr?: boolean
  width: number
  height: number
  items: TextBox[]
  hLines: HLine[]
  vLines: VLine[]
}

const TOL = 2.5
const MIN_SEG = 4

function clusterCoords(values: number[], tol = TOL): number[] {
  if (!values.length) return []
  const sorted = [...values].sort((a, b) => a - b)
  const out: number[] = []
  let sum = sorted[0]
  let count = 1
  let anchor = sorted[0]
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] - anchor <= tol) {
      sum += sorted[i]
      count++
    } else {
      out.push(sum / count)
      anchor = sorted[i]
      sum = sorted[i]
      count = 1
    }
  }
  out.push(sum / count)
  return out
}

function mergeH(lines: HLine[], tol = TOL): HLine[] {
  const norm = lines
    .map((l) => ({ y: l.y, x1: Math.min(l.x1, l.x2), x2: Math.max(l.x1, l.x2) }))
    .filter((l) => l.x2 - l.x1 >= MIN_SEG)
    .sort((a, b) => a.y - b.y || a.x1 - b.x1)
  if (!norm.length) return []

  const groups: HLine[][] = []
  for (const l of norm) {
    const g = groups.at(-1)
    if (g && Math.abs(l.y - g[0].y) <= tol) g.push(l)
    else groups.push([l])
  }

  const out: HLine[] = []
  for (const g of groups) {
    const y = g.reduce((s, l) => s + l.y, 0) / g.length
    g.sort((a, b) => a.x1 - b.x1)
    let cur = { y, x1: g[0].x1, x2: g[0].x2 }
    for (let i = 1; i < g.length; i++) {
      if (g[i].x1 <= cur.x2 + tol) cur.x2 = Math.max(cur.x2, g[i].x2)
      else {
        out.push(cur)
        cur = { y, x1: g[i].x1, x2: g[i].x2 }
      }
    }
    out.push(cur)
  }
  return out
}

function mergeV(lines: VLine[], tol = TOL): VLine[] {
  const norm = lines
    .map((l) => ({ x: l.x, y1: Math.min(l.y1, l.y2), y2: Math.max(l.y1, l.y2) }))
    .filter((l) => l.y2 - l.y1 >= MIN_SEG)
    .sort((a, b) => a.x - b.x || a.y1 - b.y1)
  if (!norm.length) return []

  const groups: VLine[][] = []
  for (const l of norm) {
    const g = groups.at(-1)
    if (g && Math.abs(l.x - g[0].x) <= tol) g.push(l)
    else groups.push([l])
  }

  const out: VLine[] = []
  for (const g of groups) {
    const x = g.reduce((s, l) => s + l.x, 0) / g.length
    g.sort((a, b) => a.y1 - b.y1)
    let cur = { x, y1: g[0].y1, y2: g[0].y2 }
    for (let i = 1; i < g.length; i++) {
      if (g[i].y1 <= cur.y2 + tol) cur.y2 = Math.max(cur.y2, g[i].y2)
      else {
        out.push(cur)
        cur = { x, y1: g[i].y1, y2: g[i].y2 }
      }
    }
    out.push(cur)
  }
  return out
}

function intersects(h: HLine, v: VLine, tol = TOL): boolean {
  return v.x >= h.x1 - tol && v.x <= h.x2 + tol && h.y >= v.y1 - tol && h.y <= v.y2 + tol
}

interface LineMetric {
  text: string
  left: number
  right: number
  avgH: number
  firstWordW: number
  para?: number
  trailingSpace: boolean
  pageEndBreakAfter: boolean
}

interface CellMetric {
  cellLeft: number
  cellRight: number
  pad: number
  first: LineMetric
  last: LineMetric
}

interface TableCandidate {
  widths: number[]
  pageIndex: number
  top: number
  bottom: number
  left: number
  right: number
  rows: Table
  confs: TableConfs
  spanRows: Set<number>
  headerCount: number
  rowMetrics: (CellMetric | undefined)[][]
}

function weightedLen(s: string): number {
  let w = 0
  for (let i = 0; i < s.length; i++) w += /\s/.test(s[i]) ? 0.5 : 1
  return w || 1
}

function firstTokenWidth(line: TextBox[]): number {
  let started = false
  let startX = 0
  let endX = 0
  let prev: TextBox | null = null
  for (const box of line) {
    const s = box.str
    if (!started) {
      const m = s.match(/^(\s*)(\S+)/)
      if (!m) continue
      started = true
      const leadW = m[1].length ? weightedLen(m[1]) : 0
      const tokW = weightedLen(m[2])
      const totalW = weightedLen(s)
      startX = box.x + (box.w * leadW) / totalW
      if (m[1].length + m[2].length < s.length) {
        return Math.max(0, (box.w * tokW) / totalW)
      }
      endX = box.x + box.w
      prev = box
    } else {
      const gap = prev ? box.x - (prev.x + prev.w) : 0
      const minH = Math.min(prev?.h || 10, box.h || 10)
      if (/^\s/.test(s) || gap > Math.max(1.0, minH * 0.12)) {
        return Math.max(0, endX - startX)
      }
      const m = s.match(/^(\S+)/)
      if (!m) return Math.max(0, endX - startX)
      const tokW = weightedLen(m[1])
      const totalW = weightedLen(s)
      if (m[1].length < s.length) {
        return Math.max(0, box.x + (box.w * tokW) / totalW - startX)
      }
      endX = box.x + box.w
      prev = box
    }
  }
  return Math.max(0, endX - startX)
}

function isLineWrapped(
  prev: LineMetric,
  cur: LineMetric,
  cellLeft: number,
  cellRight: number,
  pad: number,
): boolean {
  const innerW = Math.max(0, cellRight - cellLeft - 2 * pad)
  const leftMargin = prev.left - cellLeft
  const rightMargin = cellRight - prev.right
  const isCentered = leftMargin > pad + 2 && Math.abs(leftMargin - rightMargin) <= 4
  const spaceW = prev.avgH * 0.25
  const avail = isCentered ? innerW - (prev.right - prev.left) : cellRight - pad - prev.right
  return avail < cur.firstWordW + spaceW
}

function joinWrappedPair(prevText: string, prevTrailingSpace: boolean, curText: string): string {
  const curFirst = curText.split(/\s/)[0] ?? ''
  // a year that a narrow cell cuts: "10/10/202" + "6", but not "12/3/20" + "26/4/21"
  const year = /\d\/\d{1,2}\/(\d{1,3})$/.exec(prevText)
  if (year && /^(?:19|20)\d\d$/.test(year[1] + (/^\d+(?![\d/])/.exec(curText)?.[0] ?? ''))) return prevText + curText
  // an amount that a narrow cell cuts: "120.000.00" + "0"
  const group = /(?<![\d.,])\d{1,3}(?:\.\d{3})+\.(\d{1,2})$/.exec(prevText)
  if (group && !prevTrailingSpace && /^\d{1,2}$/.test(curText) && group[1].length + curText.length === 3) return prevText + curText
  if (!prevTrailingSpace) {
    if (/\S[/-]$/.test(prevText)) return prevText + curText
    if (
      !/\s/.test(prevText) &&
      /[/-]/.test(prevText) &&
      /^[A-ZĐ0-9/-]+$/.test(prevText) &&
      /^[A-ZĐ0-9/-]+$/.test(curFirst)
    ) {
      return prevText + curText
    }
  }
  return prevText + ' ' + curText
}

function analyzeCell(
  boxes: TextBox[],
  cellLeft?: number,
  cellRight?: number,
): { text: string; conf?: number; metric?: CellMetric } {
  if (!boxes.length) return { text: '' }
  let confSum = 0
  let confCount = 0
  let minConf = Infinity
  for (const b of boxes) {
    if (b.str.trim() && typeof b.conf === 'number' && Number.isFinite(b.conf)) {
      confSum += b.conf
      confCount++
      if (b.conf < minConf) minConf = b.conf
    }
  }
  const conf = confCount ? Math.round(Math.min(confSum / confCount, minConf + 10)) : undefined
  const sorted = [...boxes].sort((a, b) => a.y + a.h / 2 - (b.y + b.h / 2) || a.x - b.x)
  const lines: TextBox[][] = []
  for (const b of sorted) {
    if (!b.str) continue
    const cy = b.y + b.h / 2
    const last = lines.at(-1)
    if (last) {
      const avgCy = last.reduce((s, i) => s + i.y + i.h / 2, 0) / last.length
      const avgH = last.reduce((s, i) => s + i.h, 0) / last.length
      if (Math.abs(cy - avgCy) <= Math.max(avgH, b.h, 6) * 0.5) {
        last.push(b)
        continue
      }
    }
    lines.push([b])
  }

  const lineInfos: LineMetric[] = []
  for (const line of lines) {
    line.sort((a, b) => a.x - b.x)
    let text = ''
    let prev: TextBox | null = null
    let left = Infinity
    let right = -Infinity
    let hSum = 0
    let hCount = 0
    let para: number | undefined
    let trailingSpace = false
    let pageEndBreakAfter = false
    for (const box of line) {
      if (!prev) {
        text = box.str
      } else {
        const gap = box.x - (prev.x + prev.w)
        // Simulated bold paints the same run again a fraction of a point away.
        if (
          prev.conf === undefined && box.conf === undefined && prev.str === box.str &&
          prev.w === box.w && prev.h === box.h && gap < 0 &&
          box.x - prev.x <= 0.5 && Math.abs(box.y - prev.y) <= 0.5
        ) continue
        const minH = Math.min(prev.h || 10, box.h || 10)
        const hasEdgeSpace = /\s$/.test(text) || /^\s/.test(box.str)
        if (!hasEdgeSpace && gap > Math.max(1.0, minH * 0.12)) text += ' '
        text += box.str
      }
      if (box.str.trim()) {
        if (para === undefined && box.para !== undefined) para = box.para
        trailingSpace = Boolean(box.trailingSpace)
        pageEndBreakAfter = Boolean(box.pageEndBreakAfter)
        const trimLead = box.str.length - box.str.trimStart().length
        const trimTrail = box.str.length - box.str.trimEnd().length
        const len = box.str.length || 1
        const bx1 = box.x + (box.w * trimLead) / len
        const bx2 = box.x + box.w - (box.w * trimTrail) / len
        if (bx1 < left) left = bx1
        if (bx2 > right) right = bx2
        hSum += box.h || 10
        hCount++
      }
      prev = box
    }
    const clean = text.replace(/[ \t\u00a0]+/g, ' ').trim()
    if (clean) {
      lineInfos.push({
        text: clean,
        left,
        right,
        avgH: hCount ? hSum / hCount : 10,
        firstWordW: firstTokenWidth(line),
        para,
        trailingSpace: trailingSpace || /\s$/.test(text),
        pageEndBreakAfter,
      })
    }
  }
  if (!lineInfos.length) return { text: '', conf }
  if (cellLeft === undefined || cellRight === undefined) {
    return { text: lineInfos.map((l) => l.text).join('\n'), conf }
  }

  const minLeftMargin = Math.min(...lineInfos.map((l) => Math.max(0, l.left - cellLeft)))
  const minRightMargin = Math.min(...lineInfos.map((l) => Math.max(0, cellRight - l.right)))
  const pad = Math.min(5.76, Math.max(2, Math.min(minLeftMargin, minRightMargin)))

  let merged = lineInfos[0].text
  for (let i = 1; i < lineInfos.length; i++) {
    const prev = lineInfos[i - 1]
    const cur = lineInfos[i]
    const startsWithDate = /^\d{1,2}\/\d{1,2}\/\d{4}\b/.test(cur.text)
    const wrapped =
      prev.para !== undefined && cur.para !== undefined
        ? prev.para === cur.para
        : !startsWithDate && isLineWrapped(prev, cur, cellLeft, cellRight, pad)
    merged = wrapped ? joinWrappedPair(merged, prev.trailingSpace, cur.text) : `${merged}\n${cur.text}`
  }
  return {
    text: merged,
    conf,
    metric: { cellLeft, cellRight, pad, first: lineInfos[0], last: lineInfos[lineInfos.length - 1] },
  }
}

function joinTextBoxes(boxes: TextBox[], cellLeft?: number, cellRight?: number): string {
  return analyzeCell(boxes, cellLeft, cellRight).text
}

export interface GridCell {
  r0: number
  r1: number
  c0: number
  c1: number
  left: number
  right: number
  top: number
  bottom: number
}

export interface TableGrid {
  left: number
  right: number
  top: number
  bottom: number
  xs: number[]
  ys: number[]
  hs: HLine[]
  vs: VLine[]
  cells: GridCell[]
}

/** Detect bordered table grids and merged cells from horizontal and vertical lines. */
export function findTableGrids(hLines: HLine[], vLines: VLine[]): TableGrid[] {
  const hs = mergeH(hLines)
  const vs = mergeV(vLines)
  if (!hs.length || !vs.length) return []

  const hVisited = new Array<boolean>(hs.length).fill(false)
  const vVisited = new Array<boolean>(vs.length).fill(false)
  const components: { hs: HLine[]; vs: VLine[] }[] = []

  for (let i = 0; i < hs.length; i++) {
    if (hVisited[i]) continue
    const compH: HLine[] = []
    const compV: VLine[] = []
    const queue: ({ kind: 'h'; idx: number } | { kind: 'v'; idx: number })[] = [{ kind: 'h', idx: i }]
    hVisited[i] = true
    while (queue.length) {
      const cur = queue.shift()!
      if (cur.kind === 'h') {
        const h = hs[cur.idx]
        compH.push(h)
        for (let j = 0; j < vs.length; j++) {
          if (!vVisited[j] && intersects(h, vs[j])) {
            vVisited[j] = true
            queue.push({ kind: 'v', idx: j })
          }
        }
      } else {
        const v = vs[cur.idx]
        compV.push(v)
        for (let j = 0; j < hs.length; j++) {
          if (!hVisited[j] && intersects(hs[j], v)) {
            hVisited[j] = true
            queue.push({ kind: 'h', idx: j })
          }
        }
      }
    }
    if (compH.length >= 2 && compV.length >= 2) components.push({ hs: compH, vs: compV })
  }

  const grids: TableGrid[] = []

  for (const comp of components) {
    const xs = clusterCoords(comp.vs.map((v) => v.x))
    const ys = clusterCoords(comp.hs.map((h) => h.y))
    if (xs.length < 2 || ys.length < 2) continue
    const left = xs[0]
    const right = xs[xs.length - 1]
    const top = ys[0]
    const bottom = ys[ys.length - 1]
    if (right - left < 20 || bottom - top < 8) continue

    const R = ys.length - 1
    const C = xs.length - 1

    const hasVBorder = (r: number, cIdx: number): boolean => {
      const x = xs[cIdx]
      const yA = ys[r]
      const yB = ys[r + 1]
      const segLen = yB - yA
      if (segLen <= 0) return false
      let covered = 0
      for (const v of comp.vs) {
        if (Math.abs(v.x - x) > TOL) continue
        const ov = Math.min(v.y2, yB) - Math.max(v.y1, yA)
        if (ov > 0) covered += ov
      }
      return covered >= segLen * 0.5
    }

    const hasHBorder = (rIdx: number, c: number): boolean => {
      const y = ys[rIdx]
      const xA = xs[c]
      const xB = xs[c + 1]
      const segLen = xB - xA
      if (segLen <= 0) return false
      let covered = 0
      for (const h of comp.hs) {
        if (Math.abs(h.y - y) > TOL) continue
        const ov = Math.min(h.x2, xB) - Math.max(h.x1, xA)
        if (ov > 0) covered += ov
      }
      return covered >= segLen * 0.5
    }

    const owner: (GridCell | null)[][] = Array.from({ length: R }, () => new Array<GridCell | null>(C).fill(null))
    const cells: GridCell[] = []
    for (let r = 0; r < R; r++) {
      for (let c = 0; c < C; c++) {
        if (owner[r][c]) continue
        let c1 = c + 1
        while (c1 < C && !hasVBorder(r, c1) && !owner[r][c1]) c1++
        let r1 = r + 1
        while (r1 < R) {
          let openDown = true
          for (let k = c; k < c1; k++) {
            if (owner[r1][k] || hasHBorder(r1, k)) {
              openDown = false
              break
            }
          }
          if (openDown) {
            for (let k = c + 1; k < c1; k++) {
              if (hasVBorder(r1, k)) {
                openDown = false
                break
              }
            }
          }
          if (!openDown) break
          r1++
        }
        const cell: GridCell = {
          r0: r,
          r1,
          c0: c,
          c1,
          left: xs[c],
          right: xs[c1],
          top: ys[r],
          bottom: ys[r1],
        }
        cells.push(cell)
        for (let rr = r; rr < r1; rr++) {
          for (let cc = c; cc < c1; cc++) owner[rr][cc] = cell
        }
      }
    }

    grids.push({ left, right, top, bottom, xs, ys, hs: comp.hs, vs: comp.vs, cells })
  }

  return grids
}

interface CellBox {
  r0: number
  r1: number
  c0: number
  c1: number
  items: TextBox[]
}

function mergeCellOcr(a: CellOcr | undefined, b: CellOcr | undefined): CellOcr | undefined {
  if (!a || !b) return a ?? b
  const src = [...a.src, ...b.src]
  const scores = [a.conf, b.conf].filter((score) => score !== undefined)
  return scores.length ? { src, conf: Math.min(...scores) } : { src }
}

const idPrefix = (v = '') => /^(\p{L}+[-_]?)\d+$/u.exec(v)?.[1]

function extractTables(page: PageLayout, pageIndex: number): { tables: TableCandidate[]; usedItems: Set<number> } {
  const grids = findTableGrids(page.hLines, page.vLines)
  const usedItems = new Set<number>()
  if (!grids.length) return { tables: [], usedItems }
  const fromOcr = page.fromOcr || page.items.some((box) => box.conf !== undefined)

  const tables: TableCandidate[] = []

  for (const grid of grids) {
    const { left, right, top, bottom, xs, ys } = grid
    const R = ys.length - 1
    const C = xs.length - 1
    // A page frame must not claim the text of the ruled table inside it.
    if (R === 1 && C === 1 && grids.some((g) =>
      g.cells.length > 1 && g.left > left && g.right < right && g.top > top && g.bottom < bottom
    )) continue
    const owner: (CellBox | null)[][] = Array.from({ length: R }, () => new Array<CellBox | null>(C).fill(null))
    for (const gc of grid.cells) {
      const cell: CellBox = { r0: gc.r0, r1: gc.r1, c0: gc.c0, c1: gc.c1, items: [] }
      for (let rr = gc.r0; rr < gc.r1; rr++) {
        for (let cc = gc.c0; cc < gc.c1; cc++) owner[rr][cc] = cell
      }
    }

    const findIndex = (coords: number[], val: number): number => {
      if (val < coords[0] - TOL || val > coords[coords.length - 1] + TOL) return -1
      for (let i = 0; i < coords.length - 1; i++) {
        if (val <= coords[i + 1] + (i === coords.length - 2 ? TOL : 0)) return i
      }
      return coords.length - 2
    }

    for (let idx = 0; idx < page.items.length; idx++) {
      if (usedItems.has(idx)) continue
      const item = page.items[idx]
      const cx = item.x + item.w / 2
      const cy = item.y + item.h / 2
      const r = findIndex(ys, cy)
      const c = findIndex(xs, cx)
      if (r >= 0 && c >= 0) {
        owner[r][c]?.items.push(item)
        usedItems.add(idx)
      }
    }

    const rows: Table = []
    const confs: TableConfs = []
    const rowMetrics: (CellMetric | undefined)[][] = []
    const spanRows = new Set<number>()
    let inData = false

    for (let r = 0; r < R; r++) {
      const row: string[] = []
      const rConf: TableConfs[number] = []
      const rMetric: (CellMetric | undefined)[] = []
      let own = false
      const rowCells = new Set<CellBox>()
      for (let c = 0; c < C; c++) {
        const cell = owner[r][c]!
        rowCells.add(cell)
        if (c > cell.c0) {
          row.push('')
          rConf.push(undefined)
          rMetric.push(undefined)
        } else if (r > cell.r0) {
          row.push(inData ? (rows[rows.length - 1]?.[c] ?? '') : '')
          rConf.push(inData ? confs[confs.length - 1]?.[c] : undefined)
          rMetric.push(undefined)
        } else {
          own = true
          const res = analyzeCell(cell.items, xs[cell.c0], xs[cell.c1])
          row.push(res.text)
          const x = xs[cell.c0]
          const y = ys[cell.r0]
          rConf.push(fromOcr ? {
            ...(res.conf === undefined ? {} : { conf: res.conf }),
            src: [{ page: pageIndex, x, y, w: xs[cell.c1] - x, h: ys[cell.r1] - y }],
          } : undefined)
          rMetric.push(res.metric)
        }
      }
      inData ||= /^\d+\.?$/.test(row[0] ?? '') || !!idPrefix(row[0])
      if (rows.length && (!own || (!inData && row.every((v) => !v)))) continue
      if (rowCells.size === 1) {
        const only = [...rowCells][0]
        if (only.c0 === 0 && only.c1 === C && C > 1 && row[0]) spanRows.add(rows.length)
      }
      rows.push(row)
      confs.push(rConf)
      rowMetrics.push(rMetric)
    }

    if (!rows.length) continue
    let headerCount = rows.findIndex((r) => /^\d+\.?$/.test(r[0] ?? ''))
    if (headerCount < 0) headerCount = idPrefix(rows[0][0]) ? 0 : 1
    const widths = xs.slice(1).map((x, i) => (x - xs[i]) / (right - left))
    tables.push({ top, bottom, left, right, rows, confs, spanRows, headerCount, rowMetrics, widths, pageIndex })
  }

  tables.sort((a, b) => a.top - b.top || a.left - b.left)
  return { tables, usedItems }
}

interface TextLine {
  boxes: TextBox[]
  columns?: WordColumns
  firstLine?: number
  left: number
  right: number
  height: number
  split: boolean
  para?: number
  center?: boolean
  joinNext?: boolean
  y: number
  text: string
  bold: boolean
  ocr: boolean // recognized from a scan: bold is only a guess there
}

function groupOutsideLines(items: TextBox[], used: Set<number>): TextLine[] {
  // outside tables, speck noise on a scan is read as short low-confidence "words" ("mm", "Sun") that would
  // otherwise sit in front of "1. Danh sách …" and hide the heading; table cells keep every word
  const speck = (b: TextBox) =>
    b.conf !== undefined && b.conf < 30 && !/\d/.test(b.str) && b.str.replace(/[^\p{L}]/gu, '').length <= 3
  const outside = items.filter((b, i) => !used.has(i) && b.str.trim() && !speck(b))
  if (!outside.length) return []
  const sorted = [...outside].sort((a, b) => a.y + a.h / 2 - (b.y + b.h / 2) || a.x - b.x)
  const groups: TextBox[][] = []
  for (const b of sorted) {
    const cy = b.y + b.h / 2
    const last = groups.at(-1)
    if (last) {
      const avgCy = last.reduce((s, i) => s + i.y + i.h / 2, 0) / last.length
      const avgH = last.reduce((s, i) => s + i.h, 0) / last.length
      if (Math.abs(cy - avgCy) <= Math.max(avgH, b.h, 6) * 0.5) {
        last.push(b)
        continue
      }
    }
    groups.push([b])
  }

  return groups
    .map((g) => {
      const text = joinTextBoxes(g).replace(/\n/g, ' ')
      const nonSpace = g.filter((b) => b.str.trim())
      const bold = nonSpace.length > 0 && nonSpace.every((b) => b.bold)
      const y = g.reduce((s, b) => s + b.y + b.h / 2, 0) / g.length
      const ocr = nonSpace.length > 0 && nonSpace.every((b) => b.conf !== undefined)
      nonSpace.sort((a, b) => a.x - b.x)
      const height = nonSpace.reduce((sum, b) => sum + b.h, 0) / nonSpace.length
      const left = nonSpace[0].x
      const right = Math.max(...nonSpace.map(b => b.x + b.w))
      const split = nonSpace.some((b, i) => i > 0 && b.x - nonSpace[i - 1].x - nonSpace[i - 1].w > 2 * height)
      return { y, text, bold, ocr, left, right, height, split, boxes: nonSpace, para: nonSpace[0].para }
    })
    .filter((l) => l.text.length > 0)
}

const listStart = /^(?:[-–—+*•▪◦●]|\(?(?:\d+|[a-zđ]|[ivxlcdm]+)[.)]|\d+\s)/iu

// Follow a shared gutter even when one column wraps on a different baseline.
function markColumns(lines: TextLine[], left: number, right: number) {
  for (const [i, line] of lines.entries()) {
    if (!line.split || line.columns) continue
    let lo = 0, hi = 0
    for (let j = 1; j < line.boxes.length; j++) {
      const prev = line.boxes[j - 1]
      const x = line.boxes[j].x
      if (x - prev.x - prev.w > hi - lo) {
        lo = prev.x + prev.w
        hi = x
      }
    }
    let end = i
    for (; end < lines.length; end++) {
      const row = lines[end]
      if (end > i && row.y - lines[end - 1].y > 2.5 * line.height) break
      // Intersect gaps across rows. A longer line can move the midpoint.
      if (!row.split && Math.abs(row.left + row.right - left - right) <= row.height) break
      let start = lo, bestLeft = lo, bestRight = lo
      for (let k = 0; k <= row.boxes.length; k++) {
        const box = row.boxes[k]
        const stop = Math.min(box?.x ?? hi, hi)
        if (stop - start > bestRight - bestLeft) {
          bestLeft = start
          bestRight = stop
        }
        if (stop === hi) break
        start = Math.max(start, box.x + box.w)
      }
      if (bestRight - bestLeft < line.height) break
      lo = bestLeft
      hi = bestRight
    }
    if (end - i < 2) continue
    const cut = (lo + hi) / 2
    const columns: WordColumns = { left: [], right: [], fraction: (cut - left) / (right - left) }
    for (const row of lines.slice(i, end)) {
      row.columns = columns
      for (const side of ['left', 'right'] as const) {
        const boxes = row.boxes.filter(b => (b.x < cut) === (side === 'left'))
        if (boxes.length) columns[side].push({ text: joinTextBoxes(boxes), bold: boxes.every(b => b.bold) })
      }
    }
  }
}

function markParagraphs(lines: TextLine[], left: number, right: number) {
  markColumns(lines, left, right)
  const width = right - left
  for (const line of lines) {
    line.center = !line.split && line.left - left > line.height && Math.abs(line.left + line.right - left - right) <= line.height
  }
  for (const [i, line] of lines.entries()) {
    const next = lines[i + 1]
    const h = line.height
    if (!next || line.columns || next.columns || line.center || next.center || line.split || next.split || line.bold !== next.bold) continue
    if (line.para !== next.para || Math.abs(next.height - h) > h * 0.25 || next.y - line.y > 1.8 * h) continue
    if (listStart.test(line.text) || listStart.test(next.text) || /[.!?…:;]$/.test(line.text)) continue
    const indent = line.left - next.left
    if (indent < -h * 0.35 || line.right - line.left < width * 0.55 || right - line.right > 1.5 * h) continue
    if (indent > h * 0.35) line.firstLine = indent
    line.joinNext = true
  }
}

function isPageNumber(line: TextLine, pageHeight: number): boolean {
  const inMargin = line.y < pageHeight * 0.12 || line.y > pageHeight * 0.88
  if (!inMargin) return false
  const t = line.text.trim()
  return (
    /^\d{1,4}$/.test(t) ||
    /^[-–—]\s*\d{1,4}\s*[-–—]$/.test(t) ||
    /^(?:trang|page)\s+\d+(?:\s*(?:\/|trên|of)\s*\d+)?$/i.test(t) ||
    /^\d{1,4}\s*\/\s*\d{1,4}$/.test(t)
  )
}

function removeRepeatedHeaderFooter(pageLines: TextLine[][], pageHeights: number[], firstTable: number): TextLine[][] {
  if (pageLines.length < 2) {
    return pageLines.map((lines, idx) => lines.filter((l) => !isPageNumber(l, pageHeights[idx])))
  }
  const minPages = pageLines.length >= 3 ? pageLines.length - 1 : 2
  const entries: { page: number; text: string; y: number }[] = []
  pageLines.forEach((lines, p) => {
    for (const l of lines) {
      if (l.y < pageHeights[p] * 0.15 || l.y > pageHeights[p] * 0.85) {
        entries.push({ page: p, text: l.text.trim(), y: l.y })
      }
    }
  })

  /** Repeated on nearly every page. The first copy at the top stays: it can be the title of the list, unless that has begun. */
  const repeated = (l: TextLine, page: number) => {
    const t = l.text.trim()
    const pages = new Set<number>()
    for (const e of entries) {
      if (e.text === t && Math.abs(e.y - l.y) <= 3) pages.add(e.page)
    }
    return pages.size >= minPages && (page !== Math.min(...pages) || l.y > pageHeights[page] / 2 || (firstTable >= 0 && page > firstTable))
  }

  return pageLines.map((lines, idx) =>
    lines.filter((l) => !isPageNumber(l, pageHeights[idx]) && !repeated(l, idx)),
  )
}

const normRow = (r: string[]) => r.map((c) => c.replace(/\s+/g, ' ').trim()).join('|')

/** Similarity 0..1 of two strings ignoring case, diacritics and spacing (Levenshtein). */
export function similarity(a: string, b: string): number {
  const x = fold(a).replace(/\s+/g, '')
  const y = fold(b).replace(/\s+/g, '')
  if (!x.length && !y.length) return 1
  let prev = Array.from({ length: y.length + 1 }, (_, j) => j)
  for (let i = 1; i <= x.length; i++) {
    const cur = [i]
    for (let j = 1; j <= y.length; j++)
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (x[i - 1] === y[j - 1] ? 0 : 1))
    prev = cur
  }
  return 1 - prev[y.length] / Math.max(x.length, y.length)
}

/** Header rows repeated on the next page. OCR reads them slightly differently each time, so compare fuzzily. */
function rowsMatch(a: Table, b: Table, count: number, fuzzy: boolean): boolean {
  if (count <= 0 || a.length < count || b.length < count) return false
  for (let i = 0; i < count; i++) {
    if (fuzzy ? similarity(normRow(a[i]), normRow(b[i])) < 0.75 : normRow(a[i]) !== normRow(b[i])) return false
  }
  return true
}

const OCR_NUMBERED = /^\s*(\d{1,2})\s+(?=\p{Lu})/u

function lineToItem(line: TextLine): Item {
  const { text, bold, ocr, center, joinNext } = line
  const paragraph = { kind: 'p' as const, text, bold, center, joinNext, firstLine: line.firstLine, right: line.right }
  if (!text || text.length > 150) return paragraph
  if (ROMAN.test(text)) return { kind: 'h', h: { level: 1, title: text } }
  if ((bold || ocr) && ARABIC.test(text)) return { kind: 'h', h: { level: 2, title: text } }
  // OCR often drops the dot of "1. Danh sách …": accept "1 Danh sách …" and put the dot back
  if (ocr && OCR_NUMBERED.test(text)) return { kind: 'h', h: { level: 2, title: text.replace(OCR_NUMBERED, '$1. ') } }
  return paragraph
}

/** Extract ordered text lines (outside and inside tables) for report header detection. */
export function extractPageLines(pages: PageLayout[]): string[] {
  const lines: string[] = []
  for (const page of pages) {
    const sorted = [...page.items].filter((b) => b.str.trim()).sort((a, b) => a.y + a.h / 2 - (b.y + b.h / 2) || a.x - b.x)
    const groups: TextBox[][] = []
    for (const b of sorted) {
      const cy = b.y + b.h / 2
      const last = groups.at(-1)
      if (last) {
        const avgCy = last.reduce((s, i) => s + i.y + i.h / 2, 0) / last.length
        const avgH = last.reduce((s, i) => s + i.h, 0) / last.length
        if (Math.abs(cy - avgCy) <= Math.max(avgH, b.h, 6) * 0.5) {
          last.push(b)
          continue
        }
      }
      groups.push([b])
    }
    for (const g of groups) {
      const t = joinTextBoxes(g).replace(/\n/g, ' ')
      if (t) lines.push(t)
    }
  }
  return lines
}

/** Convert extracted PDF page layouts into unified Item stream for buildSections. */
export function pagesToItems(pages: PageLayout[]): Item[] {
  return layoutPages(pages).items
}

/** Also misread, with dots or in full: "ST", "S.T.T", "TT.", "Số thứ tự". */
const isSttRow = (row: string[]) => /^(?:s\s*t|(?:so\s*)?tt$|(?:so\s+)?thu\s+tu\b)/.test(fold(row[0] ?? '').replace(/[.:]/g, '').trim())
/** "SIT", "5TT" on a scan. */
const nearStt = (cell = '') => editDistance(fold(cell).trim(), 'stt') <= 1
const rowNumber = (v = '') => (/^\d+\.?$/.test(v) ? Number.parseInt(v) : 0)

/** Row numbers a scan misread ("11" as "là", "40" as "140"), restored when the rows around them leave only one answer. */
export function repairRowNumbers(tables: Pick<TableCandidate, 'rows' | 'confs' | 'headerCount'>[]) {
  let list: string[][] = []
  let starts: number[] = [] // numbers the list may carry on from: 0 below a header, or where the page before stopped
  const close = (below: boolean) => {
    const own = list.map((r) => rowNumber(r[0]))
    const sure = own.map((n, i) => n > 0 && (own[i - 1] === n - 1 || own[i + 1] === n + 1))
    let last = -1
    for (let i = 0; i <= list.length; i++) {
      if (i < list.length && !sure[i]) continue
      const from = last < 0 ? starts : [own[last]]
      const before = i < list.length
        ? from.find((n) => own[i] - n === i - last)
        // at the end nothing confirms the number, unless the scan only lost its first digits ("16" read as "6")
        : from.find((n) => last >= 0 && i - last === 2 && own[last + 1] > 0 && String(n + 1).endsWith(String(own[last + 1])))
      if (before !== undefined) {
        for (let k = last + 1; k < i; k++) if ((list[k][0] ?? '').trim().length <= 3) list[k][0] = String(before + k - last)
      }
      last = i
    }
    const end = rowNumber(list.at(-1)?.[0])
    starts = below ? [0, ...(end ? [end] : [])] : []
    list = []
  }
  let width = 0
  let other = false // under another heading the numbers are codes ("Mã NV")
  for (const t of tables) {
    for (const [i, row] of t.rows.entries()) {
      const ocr = !!t.confs[i]?.some((c) => c)
      if (ocr && /^s\s*t\s*t?$/i.test(row[0]?.trim() ?? '')) row[0] = 'STT' // "ST", "ST T": the narrow column cuts the word
      const header = isSttRow(row) || (ocr && isListHeader([normalizeOcrCellText(row[0])]))
      if (!i) {
        const cell = row[0].trim()
        const same = row.length === width
        // not a misread "STT" ("SIT"), nor a misread number on a next page ("4l", "là")
        const heading: boolean = !header && /\p{L}/u.test(cell) && !nearStt(cell) && !(same && !other && cell.length <= 3)
        if (!same || heading) close(false)
        other = heading || (same && other)
        width = row.length
      }
      if (header) other = false
      if (other) continue
      // below a judge's name the numbers carry on, or start again
      if (header || !ocr || row.slice(1).filter((v) => v.trim()).length < 2) close(header || ocr)
      else list.push(row)
    }
  }
  close(false)
  for (const t of tables) {
    const n = t.rows.findIndex((r) => rowNumber(r[0]))
    if (n >= 0) t.headerCount = n
  }
}

/** Typed and scanned pages in one file: layoutPages repairs the text of the scanned ones, the rest must stay as typed. */
export const isMixed = (pages: PageLayout[]) => pages.some((p) => p.fromOcr) && pages.some((p) => !p.fromOcr)

export function layoutPages(pages: PageLayout[]) {
  const mixed = isMixed(pages)
  let margins: { left: number; right: number; top: number; bottom: number } | undefined
  const pageTables: TableCandidate[][] = []
  const rawLines: TextLine[][] = []

  for (const [index, page] of pages.entries()) {
    const { tables, usedItems } = extractTables(page, index)
    const lines = groupOutsideLines(page.items, usedItems)
    // A split row can combine text and OCR in one cell after the page break.
    if (mixed && page.fromOcr) {
      for (const table of tables) table.rows = table.rows.map((row) => row.map(normalizeOcrCellText))
      for (const line of lines) line.text = normalizeOcrCellText(line.text)
    }
    pageTables.push(tables)
    rawLines.push(lines)
  }

  repairRowNumbers(pageTables.flat())

  const cleanLines = removeRepeatedHeaderFooter(
    rawLines,
    pages.map((p) => p.height),
    pageTables.findIndex((t) => t.length),
  )

  type Block =
    | { kind: 'line'; y: number; line: TextLine }
    | { kind: 'table'; y: number; table: TableCandidate }

  const rawBlocks: (Block | { kind: 'break' })[] = []
  for (let p = 0; p < pages.length; p++) {
    const blocks: Block[] = [
      ...cleanLines[p].map((line): Block => ({ kind: 'line', y: line.y, line })),
      ...pageTables[p].map((table): Block => ({ kind: 'table', y: table.top, table })),
    ]
    blocks.sort((a, b) => a.y - b.y)
    const page = pages[p]
    let left = page.width, right = 0, top = page.height, bottom = 0
    for (const block of blocks) {
      const b = block.kind === 'line' ? block.line : block.table
      left = Math.min(left, b.left)
      right = Math.max(right, b.right)
      top = Math.min(top, 'top' in b ? b.top : b.y - b.height / 2)
      bottom = Math.max(bottom, 'bottom' in b ? b.bottom : b.y + b.height / 2)
    }
    if (!p && blocks.length) margins = { left, right: page.width - right, top, bottom: page.height - bottom }
    let lines: TextLine[] = []
    for (const block of blocks) {
      if (block.kind === 'line') lines.push(block.line)
      else {
        markParagraphs(lines, left, right)
        lines = []
      }
    }
    markParagraphs(lines, left, right)
    if (p) rawBlocks.push({ kind: 'break' })
    rawBlocks.push(...blocks)
  }

  const items: Item[] = []
  let lastTable: {
    rows: Table
    confs: TableConfs
    spanRows: Set<number>
    headerCount: number
    lastRowMetrics: (CellMetric | undefined)[]
  } | null = null

  for (const blk of rawBlocks) {
    if (blk.kind === 'break') {
      items.push({ kind: 'p', text: '' })
      continue
    }
    if (blk.kind === 'line') {
      const item = lineToItem(blk.line)
      if (blk.line.columns) item.columns = blk.line.columns
      if (item.kind !== 'p' || item.text) lastTable = null
      items.push(item)
      continue
    }

    const t = blk.table
    if (
      lastTable &&
      lastTable.rows.length > 0 &&
      t.rows.length > 0 &&
      lastTable.rows[0].length === t.rows[0].length
    ) {
      let startRow = 0
      const fromOcr = t.confs.some((r) => r.some((c) => c !== undefined))
      // Without a numbered list the first row is only a guess at a header.
      const fuzzy = fromOcr && (isSttRow(t.rows[0]) || nearStt(t.rows[0][0]) || t.rows.some((r) => rowNumber(r[0])))
      if (rowsMatch(lastTable.rows, t.rows, lastTable.headerCount, fuzzy)) {
        startRow = lastTable.headerCount
      }
      const nextRows = t.rows.slice(startRow)
      const nextConfs = t.confs.slice(startRow)
      if (nextRows.length) {
        const prevLast = lastTable.rows[lastTable.rows.length - 1]
        const prevLastConf = lastTable.confs[lastTable.confs.length - 1]
        const firstNext = nextRows[0]
        const firstNextConf = nextConfs[0]
        const isFirstSpan = t.spanRows.has(startRow)
        const prevIsData = /^\d+\.?$/.test(prevLast[0] ?? '') || lastTable.rows.length > lastTable.headerCount
        const normCell = (s: string) => s.replace(/\s+/g, ' ').trim()
        // a case number under the one above is another case; one in a note is not
        const top = lastTable.rows.slice(0, lastTable.headerCount)
        const noCol = top.length ? detectRoles(top).caseNo : prevLast.findIndex((v, c) => c > 0 && isDataRow(['', v])) // no heading on a cut scan
        const newCase = noCol > 0 && !firstNext[0].trim() && !!prevLast[noCol]?.trim() && isDataRow(['', firstNext[noCol] ?? ''])
        const isNewRowWithoutStt =
          Boolean(firstNext[1]?.trim() && firstNext[2]?.trim()) || newCase ||
          firstNext.every((v, idx) => !v.trim() || normCell(v) === normCell(prevLast[idx] ?? ''))
        if (!isFirstSpan && prevIsData && !firstNext[0].trim() && firstNext.some((c) => c.trim()) && !isNewRowWithoutStt) {
          const nextFirstMetrics = t.rowMetrics[startRow] ?? []
          for (let c = 0; c < prevLast.length; c++) {
            if (prevLastConf) prevLastConf[c] = mergeCellOcr(prevLastConf[c], firstNextConf?.[c])
            const add = firstNext[c]?.trim()
            if (!add) continue
            const pm = lastTable.lastRowMetrics[c]
            const nm = nextFirstMetrics[c]
            if (prevLast[c] && pm && nm) {
              const pad = Math.min(pm.pad, nm.pad)
              const wrapped = pm.last.pageEndBreakAfter
                ? false
                : isLineWrapped(pm.last, nm.first, pm.cellLeft, pm.cellRight, pad)
              prevLast[c] = wrapped ? joinWrappedPair(prevLast[c], pm.last.trailingSpace, add) : `${prevLast[c]}\n${add}`
              lastTable.lastRowMetrics[c] = { ...pm, last: nm.last }
            } else {
              prevLast[c] = prevLast[c] ? `${prevLast[c]}\n${add}` : add
            }
          }
          for (let r = 1; r < nextRows.length; r++) {
            if (t.spanRows.has(startRow + r)) lastTable.spanRows.add(lastTable.rows.length)
            lastTable.rows.push(nextRows[r])
            lastTable.confs.push(nextConfs[r])
          }
          if (nextRows.length > 1) lastTable.lastRowMetrics = t.rowMetrics[t.rowMetrics.length - 1] ?? []
          continue
        }
        const prefix = idPrefix(firstNext[0])
        if (startRow > 0 || /^\d+\.?$/.test(firstNext[0] ?? '') || newCase || isFirstSpan || (prefix && prefix === idPrefix(prevLast[0]))) {
          for (let r = 0; r < nextRows.length; r++) {
            if (t.spanRows.has(startRow + r)) lastTable.spanRows.add(lastTable.rows.length)
            lastTable.rows.push(nextRows[r])
            lastTable.confs.push(nextConfs[r])
          }
          lastTable.lastRowMetrics = t.rowMetrics[t.rowMetrics.length - 1] ?? []
          continue
        }
      } else {
        continue
      }
    }

    const entry = {
      kind: 't' as const, rows: t.rows, confs: t.confs, spanRows: t.spanRows,
      widths: t.widths, pageIndex: t.pageIndex,
    }
    items.push(entry)
    lastTable = {
      rows: entry.rows,
      confs: entry.confs,
      spanRows: entry.spanRows,
      headerCount: t.headerCount,
      lastRowMetrics: t.rowMetrics[t.rowMetrics.length - 1] ?? [],
    }
  }

  return { items, margins }
}

/** Parse PDF page layouts into sections and report header info. */
export function parsePdfLayout(pages: PageLayout[], fileName?: string): { sections: Section[]; info: ReportInfo } {
  const hasText = pages.some((p) => p.items.some((i) => i.str.trim().length > 0))
  if (!hasText) {
    throw new Error(
      fileName
        ? `${fileName}: PDF dạng ảnh scan, chưa hỗ trợ (cần OCR)`
        : 'PDF dạng ảnh scan, chưa hỗ trợ (cần OCR)',
    )
  }

  const sections = buildSections(layoutPages(pages).items)
  if (!sections.some((s) => s.tables.length > 0)) {
    throw new Error('Không tìm thấy bảng có kẻ khung trong PDF')
  }

  const info = reportInfoFromLines(extractPageLines(pages.slice(0, 2)))
  return { sections, info }
}
