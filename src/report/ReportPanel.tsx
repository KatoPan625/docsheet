import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import type { ReportInfo, Section } from '../docx/parseDocx'
import { baseName, download } from '../download'
import type { Sheet } from '../excel/xlsx'
import type { OcrSummary } from '../extract'
import { editCell } from '../merge/edit'
import { groupFiles } from '../merge/merge'
import { ChevronIcon, ExportButtons, MultiPick, SheetList } from '../ui'
import type { CropSource } from './cellCrop'
import { CellEditor, type CellEditorTarget } from './CellEditor'
import { CorrectionDialog, JudgeDialog, ReferenceDialog } from './CorrectionDialog'
import {
  addRememberedRule,
  applyRule,
  correctionOf,
  CORRECTIONS_CHANGE_EVENT,
  CORRECTIONS_STORAGE_KEY,
  describeMatchCell,
  findSimilar,
  loadRememberedRules,
  removeRememberedRule,
  saveRememberedRules,
  type CorrectionRule,
  type SimilarMatch,
} from './corrections'
import { JudgeList } from './JudgeList'
import { applyJudgeFixes, findJudgeFixes, namesInTextFiles, parseJudgeNames, type JudgeFix } from './judgeNames'
import { findRepeatFixes } from './repeatedValues'
import { applyReferenceFixes, type ReferenceFix } from './referenceNames'
import { applySurnameFixes, findSurnameFixes } from './surnames'
import { ReferenceCheck } from './ReferenceCheck'
import { buildReport, NO_VALUE, type Issue, type SortKey, type View } from './report'
import './review.css'
import { SettingsBackup } from './SettingsBackup'
import { TemplateEditor } from './TemplateEditor'
import { useJudgeNames } from './useJudgeNames'
import { useTemplate } from './useTemplate'

type CellMeta = NonNullable<NonNullable<Sheet['cells']>[number][number]>

export interface Converted {
  id: number
  name: string
  sections: Section[]
  info: ReportInfo
  sheets: Sheet[]
  ocr?: OcrSummary
  error?: string
  note?: string
  file?: File
  source?: CropSource
}

interface CellRef {
  sheetName: string
  row: number
  col: number
}

interface FlaggedCell extends CellRef {
  sheetIdx: number
  meta?: CellMeta
}

const ALL: View = { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: true }
const todayIso = () => new Date().toLocaleDateString('sv-SE')
const MAX_SUGGESTIONS = 5
const ruleKey = (r: Pick<CorrectionRule, 'from' | 'to'>) => `${r.from}\0${r.to}`

interface SessionRuleEntry {
  rule: CorrectionRule
  exactCellText: string
}

interface ReviewTarget {
  key: string
  rule: CorrectionRule
  exactCellText?: string
}

interface UndoState {
  count: number
  previousFiles: Converted[]
  filesSignature: string
  wasDirty: boolean
}

function columnLabelOf(sheet: Sheet, col: number): string {
  const name = [...new Set(sheet.headerRows.map((r) => sheet.rows[r]?.[col] ?? ''))]
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim()
  return name || `Cột ${col + 1}`
}

function findIssueCell(sheets: Sheet[], issue: Issue): CellRef | null {
  const sheet = sheets.find((s) => s.name === issue.sheet)
  if (!sheet?.marks?.length) return null
  for (const m of sheet.marks) {
    if (m.level !== issue.level) continue
    if ((sheet.rows[m.row]?.[0] ?? '') !== issue.stt) continue
    const colLabel = columnLabelOf(sheet, m.col)
    const msgMatch =
      m.msg === issue.msg ||
      (m.msg.startsWith('Trùng số thụ lý với:') &&
        issue.msg.startsWith('Trùng với:') &&
        m.msg.replace('Trùng số thụ lý với:', 'Trùng với:') === issue.msg)
    if (!msgMatch) continue
    if (colLabel !== issue.column && issue.column !== 'Số, ngày thụ lý') continue
    if (sheet.cells?.[m.row]?.[m.col]) {
      return { sheetName: sheet.name, row: m.row, col: m.col }
    }
  }
  return null
}

function collectFlaggedCells(sheets: Sheet[]): FlaggedCell[] {
  const out: FlaggedCell[] = []
  const seen = new Set<string>()
  for (let sheetIdx = 0; sheetIdx < sheets.length; sheetIdx++) {
    const sheet = sheets[sheetIdx]
    if (!sheet.marks?.length || !sheet.cells) continue
    const sorted = [...sheet.marks].sort((a, b) => a.row - b.row || a.col - b.col)
    for (const m of sorted) {
      const meta = sheet.cells[m.row]?.[m.col]
      if (!meta) continue
      const key = `${sheet.name}:${m.row}:${m.col}`
      if (seen.has(key)) continue
      seen.add(key)
      out.push({ sheetName: sheet.name, sheetIdx, row: m.row, col: m.col, meta })
    }
  }
  return out
}

function sameOriginCell(a?: CellMeta, b?: CellMeta): boolean {
  if (!a || !b) return false
  return (
    a.col === b.col &&
    a.origin.file === b.origin.file &&
    a.origin.section === b.origin.section &&
    a.origin.table === b.origin.table &&
    a.origin.row === b.origin.row
  )
}

function pickNextFlagged(
  flagged: FlaggedCell[],
  current: { sheetIdx: number; sheetName: string; row: number; col: number },
  excludeMeta?: CellMeta,
): FlaggedCell | null {
  const others = flagged.filter((c) => {
    if (excludeMeta && c.meta) return !sameOriginCell(c.meta, excludeMeta)
    return !(c.sheetName === current.sheetName && c.row === current.row && c.col === current.col)
  })
  if (!others.length) return null
  const after = others.find(
    (c) =>
      c.sheetIdx > current.sheetIdx ||
      (c.sheetIdx === current.sheetIdx &&
        (c.row > current.row || (c.row === current.row && c.col > current.col))),
  )
  return after ?? others[0]
}

/** Merged report of every loaded file: filter / sort, data check, inline cell edit, template editor, export. */
export function ReportPanel({
  files,
  title: customTitle,
  extraActions,
  onClear,
  onFilesChange,
  onUnsavedChange,
  sessionSaved = false,
}: {
  files: Converted[]
  title?: string
  extraActions?: ReactNode
  onClear: () => void
  onFilesChange?: (next: Converted[]) => void
  onUnsavedChange?: (dirty: boolean) => void
  sessionSaved?: boolean
}) {
  const [view, setView] = useState<View>(() => ({ ...ALL, asOf: todayIso() }))
  const [activeCell, setActiveCell] = useState<CellRef | null>(null)
  const [editSeq, setEditSeq] = useState(0)
  const [hasUnsavedEdits, setHasUnsavedEdits] = useState(false)
  const setUnsavedEdits = (dirty: boolean) => {
    setHasUnsavedEdits(dirty)
    onUnsavedChange?.(dirty)
  }
  const [docxBusy, setDocxBusy] = useState(false)
  const [docxErr, setDocxErr] = useState('')
  const [rememberedRules, setRememberedRules] = useState<CorrectionRule[]>(() => loadRememberedRules())
  const [sessionRules, setSessionRules] = useState<SessionRuleEntry[]>([])
  const [dismissedKeys, setDismissedKeys] = useState<Set<string>>(() => new Set())
  const [reviewTarget, setReviewTarget] = useState<ReviewTarget | null>(null)
  const [reviewSeq, setReviewSeq] = useState(0)
  const [judgeReview, setJudgeReview] = useState<JudgeFix[] | null>(null)
  const [repeatReview, setRepeatReview] = useState<JudgeFix[] | null>(null)
  const [surnameReview, setSurnameReview] = useState<ReferenceFix[] | null>(null)
  const [exportHeld, setExportHeld] = useState(false)
  const heldForRef = useRef('')
  const savedJudges = useJudgeNames()
  const [undoState, setUndoState] = useState<UndoState | null>(null)
  const mountedRef = useRef(true)
  const returnFocusRef = useRef<HTMLElement | null>(null)
  const reviewReturnFocusRef = useRef<HTMLElement | null>(null)
  const { template } = useTemplate()

  useEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
    }
  }, [])

  useEffect(() => {
    const syncRules = () => setRememberedRules(loadRememberedRules())
    const onStorage = (e: StorageEvent) => {
      if (e.key === null || e.key === CORRECTIONS_STORAGE_KEY) syncRules()
    }
    window.addEventListener(CORRECTIONS_CHANGE_EVENT, syncRules)
    window.addEventListener('storage', onStorage)
    return () => {
      window.removeEventListener(CORRECTIONS_CHANGE_EVENT, syncRules)
      window.removeEventListener('storage', onStorage)
    }
  }, [])

  const warnBeforeUnload = hasUnsavedEdits && !sessionSaved
  useEffect(() => {
    if (!warnBeforeUnload) return
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault()
      e.returnValue = ''
    }
    window.addEventListener('beforeunload', onBeforeUnload)
    return () => {
      window.removeEventListener('beforeunload', onBeforeUnload)
    }
  }, [warnBeforeUnload])

  const { groups, warnings, skipped } = useMemo(() => groupFiles(files), [files])
  const report = useMemo(() => buildReport(groups, view, template), [groups, view, template])
  const latestReport = useRef(report)
  useEffect(() => {
    latestReport.current = report
  }, [report])
  const errors = report.issues.filter((i) => i.level === 'error').length
  const warns = report.issues.length - errors
  const filtered = view.judges.length + view.caseTypes.length + view.years.length > 0
  const hasDeadlineRules = Boolean(template.deadlines?.rules.length)
  const title = customTitle ?? (files.length > 1 ? `Tổng hợp ${files.length} file` : baseName(files[0].name))
  const exportTitle = title + (filtered ? ' (đã lọc)' : '')
  const heading = customTitle ?? (files.length > 1 ? `Tổng hợp ${files.length} file` : files[0].name)
  const ocrFiles = files.filter((f) => f.ocr?.pagesOcred)
  const totalOcrPages = ocrFiles.reduce((s, f) => s + (f.ocr?.pagesOcred ?? 0), 0)
  const avgOcrConf = ocrFiles.length
    ? Math.round(
        ocrFiles.reduce((s, f) => s + (f.ocr?.avgConfidence ?? 0) * (f.ocr?.pagesOcred ?? 0), 0) /
          Math.max(1, totalOcrPages),
      )
    : 0

  const flaggedCells = useMemo(() => collectFlaggedCells(report.sheets), [report.sheets])
  const issueTargets = useMemo(
    () => report.issues.map((issue) => findIssueCell(report.sheets, issue)),
    [report.issues, report.sheets],
  )

  const restoreFocus = () => {
    const el = returnFocusRef.current
    returnFocusRef.current = null
    if (el && el.isConnected) requestAnimationFrame(() => el.focus())
  }

  const openCell = (ref: CellRef, trigger?: HTMLElement) => {
    if (trigger) returnFocusRef.current = trigger
    setActiveCell(ref)
    setEditSeq((n) => n + 1)
  }

  const closeEditor = () => {
    setActiveCell(null)
    restoreFocus()
  }

  const activeSheetIdx = activeCell ? report.sheets.findIndex((s) => s.name === activeCell.sheetName) : -1
  const activeSheet = activeSheetIdx >= 0 ? report.sheets[activeSheetIdx] : undefined
  const activeMeta = activeCell && activeSheet ? activeSheet.cells?.[activeCell.row]?.[activeCell.col] : undefined

  const editorTarget: CellEditorTarget | null = useMemo(() => {
    if (!activeCell || !activeSheet || !activeMeta) return null
    const srcFile = files[activeMeta.origin.file]
    return {
      sheetName: activeSheet.name,
      row: activeCell.row,
      col: activeCell.col,
      columnLabel: columnLabelOf(activeSheet, activeCell.col),
      stt: activeSheet.rows[activeCell.row]?.[0] ?? '',
      value: activeSheet.rows[activeCell.row]?.[activeCell.col] ?? '',
      marks: (activeSheet.marks ?? []).filter((m) => m.row === activeCell.row && m.col === activeCell.col),
      ocr: activeMeta.ocr,
      source: srcFile?.source,
    }
  }, [activeCell, activeSheet, activeMeta, files])

  const nextFlaggedCell = useMemo(() => {
    if (!activeCell || activeSheetIdx < 0 || !flaggedCells.length) return null
    return pickNextFlagged(
      flaggedCells,
      { sheetIdx: activeSheetIdx, sheetName: activeCell.sheetName, row: activeCell.row, col: activeCell.col },
      activeMeta,
    )
  }, [activeCell, activeSheetIdx, flaggedCells, activeMeta])

  const filesSignature = files.map((f) => f.id).join(',')
  const activeUndo = undoState && undoState.filesSignature === filesSignature ? undoState : null

  const suggestions = useMemo(() => {
    if (!onFilesChange) return []
    const out: { key: string; rule: CorrectionRule; exactCellText?: string; matches: SimilarMatch[] }[] = []
    const seen = new Set<string>()
    for (const entry of sessionRules) {
      const key = ruleKey(entry.rule)
      if (seen.has(key) || dismissedKeys.has(key)) continue
      seen.add(key)
      const matches = findSimilar(files, entry.rule, { cellText: entry.exactCellText })
      if (matches.length) out.push({ key, rule: entry.rule, exactCellText: entry.exactCellText, matches })
      if (out.length >= MAX_SUGGESTIONS) return out
    }
    for (const rule of rememberedRules) {
      const key = ruleKey(rule)
      if (seen.has(key) || dismissedKeys.has(key)) continue
      seen.add(key)
      const matches = findSimilar(files, rule)
      if (matches.length) out.push({ key, rule, matches })
      if (out.length >= MAX_SUGGESTIONS) return out
    }
    return out
  }, [onFilesChange, sessionRules, rememberedRules, dismissedKeys, files])

  const judgesInFiles = useMemo(() => namesInTextFiles(files, template), [files, template])
  const judgeFixes = useMemo(
    () => (onFilesChange ? findJudgeFixes(files, parseJudgeNames([...savedJudges, ...judgesInFiles].join('\n')), template) : [])
      .filter((f) => !dismissedKeys.has(ruleKey(f))),
    [onFilesChange, files, savedJudges, judgesInFiles, template, dismissedKeys],
  )

  const repeatFixes = useMemo(() => {
    const judges = new Set(judgeFixes.map((f) => f.from))
    return (onFilesChange ? findRepeatFixes(files) : []).filter((f) => !judges.has(f.from) && !dismissedKeys.has(ruleKey(f)))
  }, [onFilesChange, files, judgeFixes, dismissedKeys])

  const surnameFixes = useMemo(
    () => (onFilesChange ? findSurnameFixes(files) : []).filter((f) => !dismissedKeys.has(ruleKey(f))),
    [onFilesChange, files, dismissedKeys],
  )

  const reviewItems = useMemo(() => {
    if (!reviewTarget) return []
    const matches = findSimilar(
      files,
      reviewTarget.rule,
      reviewTarget.exactCellText !== undefined ? { cellText: reviewTarget.exactCellText } : undefined,
    )
    return matches.map((match) => ({ match, ...describeMatchCell(files, match) }))
  }, [files, reviewTarget])

  const restoreReviewFocus = () => {
    const el = reviewReturnFocusRef.current
    reviewReturnFocusRef.current = null
    if (el && el.isConnected) requestAnimationFrame(() => el.focus())
  }

  const openReview = (s: { key: string; rule: CorrectionRule; exactCellText?: string }, trigger?: HTMLElement) => {
    if (trigger) reviewReturnFocusRef.current = trigger
    setReviewTarget({ key: s.key, rule: s.rule, exactCellText: s.exactCellText })
    setReviewSeq((n) => n + 1)
  }

  const closeReview = () => {
    setReviewTarget(null)
    restoreReviewFocus()
  }

  const dismissSuggestion = (key: string) => {
    setDismissedKeys((prev) => {
      const next = new Set(prev)
      next.add(key)
      return next
    })
  }

  const applyFiles = (nextFiles: Converted[], count: number) => {
    onFilesChange?.(nextFiles)
    setUnsavedEdits(true)
    setUndoState({ count, previousFiles: files, filesSignature, wasDirty: hasUnsavedEdits })
  }

  const closeJudgeReview = () => {
    setJudgeReview(null)
    restoreReviewFocus()
  }

  const handleApplyJudges = (selected: JudgeFix[]) => {
    applyFiles(applyJudgeFixes(files, selected), selected.reduce((n, f) => n + f.cells.length + f.files.length, 0))
    // names left unticked are right as they are: do not ask again
    judgeReview?.filter((f) => !selected.includes(f)).forEach((f) => dismissSuggestion(ruleKey(f)))
    closeJudgeReview()
  }

  const closeRepeatReview = () => {
    setRepeatReview(null)
    restoreReviewFocus()
  }

  const handleApplyRepeats = (selected: JudgeFix[]) => {
    const cells = selected.flatMap((f) => f.cells)
    applyFiles(applyRule(files, cells), cells.length)
    repeatReview?.filter((f) => !selected.includes(f)).forEach((f) => dismissSuggestion(ruleKey(f)))
    closeRepeatReview()
  }

  /** The first export of these files stops at surnames nobody has looked at; the next one goes through. */
  const beforeExport = () => {
    if (!surnameFixes.length || heldForRef.current === filesSignature) return true
    heldForRef.current = filesSignature
    reviewReturnFocusRef.current = document.activeElement as HTMLElement | null
    setExportHeld(true)
    setSurnameReview(surnameFixes)
    return false
  }

  const closeSurnameReview = () => {
    setSurnameReview(null)
    setExportHeld(false)
    restoreReviewFocus()
  }

  const handleApplySurnames = (selected: ReferenceFix[]) => {
    const cells = new Set(selected.map((f) => `${Object.values(f.origin).join(':')}:${f.col}`))
    applyFiles(applySurnameFixes(files, selected), cells.size)
    surnameReview?.filter((f) => !selected.includes(f)).forEach((f) => dismissSuggestion(ruleKey(f)))
    closeSurnameReview()
  }

  const handleApplyCorrection = (selected: SimilarMatch[], remember: boolean) => {
    if (!reviewTarget) return
    if (remember) {
      setRememberedRules(saveRememberedRules(addRememberedRule(rememberedRules, reviewTarget.rule)))
    }
    if (selected.length && onFilesChange) {
      applyFiles(applyRule(files, selected), selected.length)
    }
    dismissSuggestion(reviewTarget.key)
    setReviewTarget(null)
    restoreReviewFocus()
  }

  const handleUndo = () => {
    if (!activeUndo || !onFilesChange) return
    onFilesChange(activeUndo.previousFiles)
    setUnsavedEdits(hasUnsavedEdits ? activeUndo.wasDirty : true)
    setUndoState(null)
  }

  const handleSaveCell = (value: string, advance: boolean) => {
    if (!activeMeta || !activeCell || activeSheetIdx < 0 || !onFilesChange) {
      closeEditor()
      return
    }
    const beforeValue =
      files[activeMeta.origin.file]?.sections[activeMeta.origin.section]?.tables[activeMeta.origin.table]?.[
        activeMeta.origin.row
      ]?.[activeMeta.col] ?? ''
    const nextFiles = editCell(files, activeMeta.origin, activeMeta.col, value)
    onFilesChange(nextFiles)
    setUnsavedEdits(true)
    setUndoState(null)

    const rule = correctionOf(beforeValue, value)
    if (rule) {
      const found = findSimilar(nextFiles, rule, {
        origin: activeMeta.origin,
        col: activeMeta.col,
        cellText: beforeValue,
      })
      if (found.length) {
        const key = ruleKey(rule)
        setDismissedKeys((prev) => {
          if (!prev.has(key)) return prev
          const next = new Set(prev)
          next.delete(key)
          return next
        })
        setSessionRules((prev) => [
          ...prev.filter((e) => ruleKey(e.rule) !== key),
          { rule, exactCellText: beforeValue },
        ])
      }
    }

    if (!advance) {
      setActiveCell(null)
      restoreFocus()
      return
    }

    const nextReport = buildReport(groupFiles(nextFiles).groups, view, template)
    const nextFlagged = collectFlaggedCells(nextReport.sheets)
    const next = pickNextFlagged(
      nextFlagged,
      { sheetIdx: activeSheetIdx, sheetName: activeCell.sheetName, row: activeCell.row, col: activeCell.col },
      activeMeta,
    )
    if (next) {
      setActiveCell({ sheetName: next.sheetName, row: next.row, col: next.col })
      setEditSeq((n) => n + 1)
    } else {
      setActiveCell(null)
      restoreFocus()
    }
  }

  const handleSkipCell = () => {
    if (nextFlaggedCell) {
      setActiveCell({ sheetName: nextFlaggedCell.sheetName, row: nextFlaggedCell.row, col: nextFlaggedCell.col })
      setEditSeq((n) => n + 1)
    } else {
      closeEditor()
    }
  }

  const handleClear = () => {
    if (hasUnsavedEdits && !window.confirm('Bạn có thay đổi chưa xuất báo cáo. Vẫn muốn xóa tất cả?')) {
      return
    }
    setUnsavedEdits(false)
    setActiveCell(null)
    setReviewTarget(null)
    setJudgeReview(null)
    setUndoState(null)
    setSessionRules([])
    setDismissedKeys(new Set())
    onClear()
  }

  const downloadWordReport = async () => {
    if (docxBusy || !beforeExport()) return
    setDocxBusy(true)
    setDocxErr('')
    try {
      const { reportToDocx } = await import('./reportDocx')
      const blob = await reportToDocx(exportTitle, report.sheets)
      if (mountedRef.current) {
        // not the name of the source file: saving it there would replace the original
        const same = files.some((f) => f.name.toLowerCase() === `${exportTitle}.docx`.toLowerCase())
        download(blob, `${exportTitle}${same ? ' (báo cáo)' : ''}.docx`)
        // an edit made meanwhile is not in this file
        if (latestReport.current === report) setUnsavedEdits(false)
      }
    } catch (e) {
      if (mountedRef.current) setDocxErr((e as Error).message)
    } finally {
      if (mountedRef.current) setDocxBusy(false)
    }
  }

  const sessionKey = activeCell ? `${editSeq}:${activeCell.sheetName}:${activeCell.row}:${activeCell.col}` : ''

  return (
    <section className="card merged">
      <header className="report-head">
        <div className="report-meta">
          <h3 className="report-title">{heading}</h3>
          <p className="report-count">
            Hiển thị <b>{report.shown}</b> / {report.total} {report.cases ? 'hồ sơ' : 'dòng'}
            {report.uncounted.length > 0 && ` · Không tính vào tổng: ${report.uncounted.map((u) => `${u.name} (${u.rows} dòng)`).join(', ')}`}
            {filtered && (
              <button
                type="button"
                className="link"
                onClick={() => setView({ ...ALL, sort: view.sort, infoCols: view.infoCols, asOf: view.asOf })}
              >
                Bỏ lọc
              </button>
            )}
            {onFilesChange && <span> · Bấm hoặc Enter vào ô để sửa</span>}
          </p>
          {report.cases && hasDeadlineRules && (
            <p className="report-deadlines">
              <span className={report.deadlines.overdue > 0 ? 'error' : undefined}>
                <b>{report.deadlines.overdue}</b> hồ sơ quá hạn
              </span>
              {', '}
              <span className={report.deadlines.soon > 0 ? 'warn' : undefined}>
                <b>{report.deadlines.soon}</b> hồ sơ sắp đến hạn
              </span>
            </p>
          )}
        </div>
        <div className="report-export-bar">
          <ExportButtons
            title={exportTitle}
            sheets={report.sheets}
            afterExcel={
              <span className="md-btn-wrap">
                <button type="button" disabled={docxBusy} onClick={() => void downloadWordReport()}>
                  {docxBusy ? 'Đang tạo báo cáo Word…' : 'Tải báo cáo Word'}
                </button>
                {docxErr && (
                  <span className="error" role="alert">
                    {docxErr}
                  </span>
                )}
              </span>
            }
            onExported={() => setUnsavedEdits(false)}
            beforeExport={beforeExport}
          />
          {extraActions}
          <button type="button" className="link danger" onClick={handleClear}>
            Xóa tất cả
          </button>
        </div>
      </header>

      {totalOcrPages > 0 && (
        <p className="ocr-note">
          Đã nhận dạng chữ (OCR cục bộ) {totalOcrPages} trang scan, độ tin cậy trung bình ~{avgOcrConf}%. Nên rà soát lại số thụ lý, ngày tháng và dấu tiếng Việt.
          {!savedJudges.length && !judgesInFiles.length && ' Lưu danh sách ở mục Tên thẩm phán để được gợi ý sửa tên đọc sai.'}
        </p>
      )}
      {ocrFiles.filter((f) => f.ocr!.avgConfidence < 55).map((f) => (
        <p key={f.name} className="error">
          {f.name}: chữ đọc rất kém ({f.ocr!.avgConfidence}%), đừng dùng kết quả này. Ảnh hoặc trang có thể bị ngược, xoay ngang hay quá mờ: xoay lại cho đúng chiều hoặc chụp lại rồi thả vào lần nữa.
        </p>
      ))}
      {files.filter((f) => f.note).map((f) => (
        <p key={f.id} className="error">
          {f.name}: {f.note}
        </p>
      ))}
      {warnings.map((w) => (
        <p key={w} className="error">
          {w}
        </p>
      ))}

      {(activeUndo || suggestions.length > 0 || judgeFixes.length > 0 || repeatFixes.length > 0 || surnameFixes.length > 0) && (
        <div className="review-suggestions">
          {activeUndo && (
            <div className="review-suggestion-row" role="status">
              <span>Đã sửa {activeUndo.count} ô</span>
              <button type="button" onClick={handleUndo}>
                Hoàn tác
              </button>
            </div>
          )}
          {judgeFixes.length > 0 && (
            <div className="review-suggestion-row">
              <span>{judgeFixes.length} tên thẩm phán có thể đọc sai so với danh sách tên.</span>
              <div className="session-banner-actions">
                <button
                  type="button"
                  onClick={(e) => {
                    reviewReturnFocusRef.current = e.currentTarget
                    setJudgeReview(judgeFixes)
                  }}
                >
                  Xem
                </button>
                <button type="button" className="link" onClick={() => judgeFixes.forEach((f) => dismissSuggestion(ruleKey(f)))}>
                  Bỏ qua
                </button>
              </div>
            </div>
          )}
          {repeatFixes.length > 0 && (
            <div className="review-suggestion-row">
              <span>
                {repeatFixes.reduce((n, f) => n + f.cells.length, 0)} ô gần giống chữ lặp lại trong cùng cột, như “{repeatFixes[0].from}”.
              </span>
              <div className="session-banner-actions">
                <button
                  type="button"
                  onClick={(e) => {
                    reviewReturnFocusRef.current = e.currentTarget
                    setRepeatReview(repeatFixes)
                  }}
                >
                  Xem
                </button>
                <button type="button" className="link" onClick={() => repeatFixes.forEach((f) => dismissSuggestion(ruleKey(f)))}>
                  Bỏ qua
                </button>
              </div>
            </div>
          )}
          {surnameFixes.length > 0 && (
            <div className="review-suggestion-row">
              <span>{surnameFixes.length} họ người có thể đọc sai dấu, như “{surnameFixes[0].from}”.</span>
              <div className="session-banner-actions">
                <button
                  type="button"
                  onClick={(e) => {
                    reviewReturnFocusRef.current = e.currentTarget
                    heldForRef.current = filesSignature
                    setSurnameReview(surnameFixes)
                  }}
                >
                  Xem
                </button>
                <button type="button" className="link" onClick={() => surnameFixes.forEach((f) => dismissSuggestion(ruleKey(f)))}>
                  Bỏ qua
                </button>
              </div>
            </div>
          )}
          {suggestions.map((s) => (
            <div key={s.key} className="review-suggestion-row">
              <span>
                Còn {s.matches.length} ô có “{s.rule.from}”. Xem và sửa thành “{s.rule.to}”?
              </span>
              <div className="session-banner-actions">
                <button type="button" onClick={(e) => openReview(s, e.currentTarget)}>
                  Xem
                </button>
                <button type="button" className="link" onClick={() => dismissSuggestion(s.key)}>
                  Bỏ qua
                </button>
              </div>
            </div>
          ))}
        </div>
      )}
      {onFilesChange && totalOcrPages > 0 && (
        <ReferenceCheck
          files={files}
          onApply={(fixes) => {
            const cells = new Set(fixes.map((f) => `${Object.values(f.origin).join(':')}:${f.col}`))
            applyFiles(applyReferenceFixes(files, fixes), cells.size)
          }}
        />
      )}

      {/* Lists without cases can only be told apart by file. */}
      {(report.cases || files.length > 1 || filtered) && (
        <div className="filters">
          <MultiPick
            label={report.cases ? 'Thẩm phán' : 'File'}
            options={report.options.judges}
            value={view.judges}
            onChange={(judges) => setView({ ...view, judges })}
          />
          {report.cases && (
            <>
              {(report.options.caseTypes.length > 1 || report.options.caseTypes[0] !== NO_VALUE) && (
                <MultiPick
                  label="Loại án"
                  options={report.options.caseTypes}
                  value={view.caseTypes}
                  onChange={(caseTypes) => setView({ ...view, caseTypes })}
                />
              )}
              <MultiPick
                label="Năm thụ lý"
                options={report.options.years}
                value={view.years}
                onChange={(years) => setView({ ...view, years })}
              />
              <label className="check">
                Sắp xếp
                <select value={view.sort} onChange={(e) => setView({ ...view, sort: e.target.value as SortKey })}>
                  <option value="original">Thứ tự gốc</option>
                  <option value="year">Năm thụ lý (cũ đến mới)</option>
                  <option value="judge">Thẩm phán</option>
                  <option value="type">Loại án</option>
                </select>
              </label>
            </>
          )}
          {report.info && (
            <label className="check">
              <input
                type="checkbox"
                checked={view.infoCols}
                onChange={(e) => setView({ ...view, infoCols: e.target.checked })}
              />
              Thêm cột Thẩm phán / Đơn vị
            </label>
          )}
          {report.cases && hasDeadlineRules && (
            <label className="check">
              Tính đến ngày
              <input
                type="date"
                value={view.asOf ?? todayIso()}
                onChange={(e) => setView((prev) => ({ ...prev, asOf: e.target.value || todayIso() }))}
              />
            </label>
          )}
        </div>
      )}

      <div className="settings-group">
        {report.issues.length ? (
          <details className="settings-row issues">
            <summary>
              <span className="summary-main">
                <span>Kiểm tra dữ liệu</span>
                <span className="error">{errors} lỗi</span>
                <span className="warn">{warns} cảnh báo</span>
              </span>
              <ChevronIcon />
            </summary>
            <div className="scroll">
              <table>
                <tbody>
                  <tr className="head">
                    <td>Sheet</td>
                    <td>STT</td>
                    <td>Cột</td>
                    <td>Nội dung</td>
                  </tr>
                  {report.issues.map((i, k) => {
                    const target = issueTargets[k]
                    const clickable = Boolean(target && onFilesChange)
                    return (
                      <tr
                        key={k}
                        className={[i.level === 'error' ? 'mark-error' : 'mark-warn', clickable ? 'clickable' : '']
                          .filter(Boolean)
                          .join(' ')}
                        tabIndex={clickable ? 0 : undefined}
                        role={clickable ? 'button' : undefined}
                        title={clickable ? 'Bấm hoặc Enter để mở ô cần sửa' : undefined}
                        onClick={clickable ? (e) => openCell(target!, e.currentTarget) : undefined}
                        onKeyDown={
                          clickable
                            ? (e) => {
                                if (e.key === 'Enter' || e.key === ' ') {
                                  e.preventDefault()
                                  openCell(target!, e.currentTarget)
                                }
                              }
                            : undefined
                        }
                      >
                        <td>{i.sheet}</td>
                        <td>{i.stt}</td>
                        <td>{i.column}</td>
                        <td>{i.msg}</td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            </div>
          </details>
        ) : (
          <div className="settings-row">
            <div className="settings-row-static">
              <span>Kiểm tra dữ liệu</span>
              <span className="ok">Không phát hiện lỗi dữ liệu</span>
            </div>
          </div>
        )}
        {skipped.length > 0 && (
          <details className="settings-row">
            <summary>
              <span className="summary-main">
                <span>Dòng không đưa vào sheet</span>
                <span className="muted">{skipped.length}</span>
              </span>
              <ChevronIcon />
            </summary>
            <div className="template-body">
              <p className="muted">Ghi chú, dòng tổng, chữ ký nằm cùng bảng với danh sách. Nếu có hồ sơ ở đây, hãy xem lại file gốc.</p>
              <ul className="review-list">
                {skipped.map((s, i) => (
                  <li key={i} className="review-list-item">
                    <span>
                      {s.text} <span className="muted">({s.title}{files.length > 1 && `, ${s.file}`})</span>
                    </span>
                  </li>
                ))}
              </ul>
            </div>
          </details>
        )}
        <TemplateEditor />
        <JudgeList inFiles={judgesInFiles} />
        <SettingsBackup />
        {rememberedRules.length > 0 && (
          <details className="settings-row">
            <summary>
              <span className="summary-main">
                <span>Lỗi đã nhớ</span>
                <span className="muted">{rememberedRules.length}</span>
              </span>
              <ChevronIcon />
            </summary>
            <div className="template-body">
              <ul className="review-list">
                {rememberedRules.map((r) => (
                  <li key={ruleKey(r)} className="review-list-item">
                    <span>
                      “{r.from}” → “{r.to}”
                    </span>
                    <button
                      type="button"
                      className="link danger"
                      aria-label={`Xóa lỗi ${r.from}`}
                      onClick={() => setRememberedRules(saveRememberedRules(removeRememberedRule(rememberedRules, r.from)))}
                    >
                      Xóa
                    </button>
                  </li>
                ))}
              </ul>
              <div>
                <button
                  type="button"
                  className="link danger"
                  onClick={() => setRememberedRules(saveRememberedRules([]))}
                >
                  Xóa hết
                </button>
              </div>
            </div>
          </details>
        )}
      </div>

      <SheetList
        sheets={report.sheets}
        max={500}
        openFirst
        onCellSelect={
          onFilesChange
            ? (sheetName, row, col, el) => openCell({ sheetName, row, col }, el)
            : undefined
        }
      />

      <CellEditor
        target={editorTarget}
        sessionKey={sessionKey}
        hasNextIssue={Boolean(nextFlaggedCell)}
        onSave={(val) => handleSaveCell(val, false)}
        onSaveAndNext={(val) => handleSaveCell(val, true)}
        onSkip={handleSkipCell}
        onClose={closeEditor}
      />
      <CorrectionDialog
        rule={reviewTarget?.rule ?? null}
        items={reviewItems}
        sessionKey={reviewTarget ? `${reviewSeq}:${reviewTarget.key}` : ''}
        onApply={handleApplyCorrection}
        onClose={closeReview}
      />
      <JudgeDialog fixes={judgeReview} onApply={handleApplyJudges} onClose={closeJudgeReview} />
      <JudgeDialog values fixes={repeatReview} onApply={handleApplyRepeats} onClose={closeRepeatReview} />
      {surnameReview && <ReferenceDialog surnames exportHeld={exportHeld} fixes={surnameReview} onApply={handleApplySurnames} onClose={closeSurnameReview} />}
    </section>
  )
}
