import { useMemo, useRef, useState } from 'react'
import { comparePeriods, periodSheets } from './compare/periods'
import type { ReportInfo, Section } from './docx/parseDocx'
import { readReportXlsx } from './excel/reportXlsx'
import { acceptOf, readDocument, type OcrSummary } from './extract'
import { groupFiles } from './merge/merge'
import { useTemplate } from './report/useTemplate'
import { DropZone, ExportButtons, Preview, Spinner } from './ui'
import { useInitialFiles } from './useInitialFiles'

interface PeriodFile {
  id: number
  name: string
  sections: Section[]
  info: ReportInfo
  ocr?: OcrSummary
  error?: string
  note?: string
}

function PeriodSide({
  label,
  files,
  progress,
  onAdd,
  onRemove,
  onClear,
}: {
  label: string
  files: PeriodFile[]
  progress: string[]
  onAdd: (files: File[]) => void
  onRemove: (id: number) => void
  onClear: () => void
}) {
  const hasFiles = files.length > 0
  return (
    <div className="side">
      <div className="side-head">
        <h3>{label}</h3>
        {hasFiles && (
          <button type="button" className="link danger" onClick={onClear}>
            Xóa tất cả
          </button>
        )}
      </div>
      <DropZone
        accept={acceptOf(['docx', 'pdf', 'xlsx'])}
        multiple
        compact={hasFiles}
        onFiles={onAdd}
        label={hasFiles ? 'Thêm file' : `Kéo file cho ${label}`}
        hint="Word, PDF hoặc Excel"
        cta="Chọn file"
      />
      {progress.length > 0 && (
        <div className="progress">
          {progress.map((msg, i) => (
            <p key={i} className="progress-row">
              <Spinner />
              <span>{msg}</span>
            </p>
          ))}
        </div>
      )}
      {hasFiles && (
        <ul className="period-files">
          {files.map((f) => (
            <li key={f.id} className="period-file-item">
              <div className="period-file-info">
                <span className="period-file-name" title={f.name}>
                  {f.name}
                  {f.info.judge && <span className="muted"> · {f.info.judge}</span>}
                  {f.ocr && <span className="muted"> · OCR {f.ocr.avgConfidence}%</span>}
                </span>
                {(f.error ?? f.note) && <span className="error">{f.error ?? f.note}</span>}
              </div>
              <button
                type="button"
                className="link danger"
                aria-label={`Xóa ${f.name} khỏi ${label}`}
                onClick={() => onRemove(f.id)}
              >
                Xóa
              </button>
            </li>
          ))}
        </ul>
      )}
    </div>
  )
}

/** The first of `initialFiles` is the earlier period. */
export function PeriodCompare({ initialFiles }: { initialFiles?: File[] }) {
  const { template } = useTemplate()
  const [beforeFiles, setBeforeFiles] = useState<PeriodFile[]>([])
  const [afterFiles, setAfterFiles] = useState<PeriodFile[]>([])
  const [beforeProgress, setBeforeProgress] = useState<Record<string, string>>({})
  const [afterProgress, setAfterProgress] = useState<Record<string, string>>({})
  const nextIdRef = useRef(1)

  const addTo = async (side: 'before' | 'after', list: File[]) => {
    const setFiles = side === 'before' ? setBeforeFiles : setAfterFiles
    const setProg = side === 'before' ? setBeforeProgress : setAfterProgress

    const loaded = await Promise.all(
      list.map(async (f): Promise<PeriodFile> => {
        const id = nextIdRef.current++
        const key = String(id)
        const ext = f.name.toLowerCase().split('.').pop() ?? ''
        try {
          setProg((prev) => ({ ...prev, [key]: `${f.name}: Đang đọc…` }))
          const res =
            ext === 'xlsx'
              ? await readReportXlsx(await f.arrayBuffer(), template)
              : await readDocument(f, ['docx', 'pdf'], {
                  onProgress: (p) => setProg((prev) => ({ ...prev, [key]: `${f.name}: ${p.detail}` })),
                })
          if (!res.sections.length) {
            return { id, name: f.name, sections: [], info: res.info, ocr: res.ocr, error: 'Không tìm thấy bảng nào' }
          }
          return { id, name: f.name, sections: res.sections, info: res.info, ocr: res.ocr, note: 'note' in res ? res.note : undefined }
        } catch (e) {
          return { id, name: f.name, sections: [], info: {}, error: (e as Error).message }
        } finally {
          setProg((prev) => {
            const next = { ...prev }
            delete next[key]
            return next
          })
        }
      }),
    )
    setFiles((prev) => [...prev, ...loaded])
  }

  useInitialFiles(initialFiles, ([before, after]) => {
    void addTo('before', [before])
    if (after) void addTo('after', [after])
  })
  const reading = Object.keys(beforeProgress).length + Object.keys(afterProgress).length > 0
  const swap = () => {
    setBeforeFiles(afterFiles)
    setAfterFiles(beforeFiles)
  }

  const beforeOk = useMemo(() => beforeFiles.filter((f) => !f.error), [beforeFiles])
  const afterOk = useMemo(() => afterFiles.filter((f) => !f.error), [afterFiles])
  const beforeGrouped = useMemo(() => groupFiles(beforeOk), [beforeOk])
  const afterGrouped = useMemo(() => groupFiles(afterOk), [afterOk])

  const comparison = useMemo(() => {
    if (!beforeOk.length || !afterOk.length) return { result: null, sheets: [], error: '' }
    try {
      const result = comparePeriods(beforeGrouped.groups, afterGrouped.groups, template)
      return { result, sheets: periodSheets(result), error: '' }
    } catch (e) {
      return { result: null, sheets: [], error: (e as Error).message }
    }
  }, [beforeOk.length, afterOk.length, beforeGrouped.groups, afterGrouped.groups, template])

  const warnings = [
    ...beforeGrouped.warnings.map((w) => `Kỳ trước: ${w}`),
    ...afterGrouped.warnings.map((w) => `Kỳ sau: ${w}`),
  ]
  const anyFile = beforeFiles.length > 0 || afterFiles.length > 0

  return (
    <div className="period-compare">
      <h2 className={anyFile || initialFiles?.length ? 'sr-only' : 'tab-title'}>So sánh hai kỳ báo cáo</h2>
      <div className="content-narrow" style={{ width: '100%' }}>
        <div className="sides">
          <PeriodSide
            label="Kỳ trước"
            files={beforeFiles}
            progress={Object.values(beforeProgress)}
            onAdd={(list) => void addTo('before', list)}
            onRemove={(id) => setBeforeFiles((prev) => prev.filter((f) => f.id !== id))}
            onClear={() => setBeforeFiles([])}
          />
          <PeriodSide
            label="Kỳ sau"
            files={afterFiles}
            progress={Object.values(afterProgress)}
            onAdd={(list) => void addTo('after', list)}
            onRemove={(id) => setAfterFiles((prev) => prev.filter((f) => f.id !== id))}
            onClear={() => setAfterFiles([])}
          />
        </div>
        {beforeFiles.length > 0 && afterFiles.length > 0 && (
          <div className="actions">
            <button type="button" disabled={reading} onClick={swap}>Đổi chỗ hai kỳ</button>
          </div>
        )}
        {!anyFile && <p className="foot-note">File được xử lý ngay trên máy bạn.</p>}
        {warnings.map((w, i) => (
          <p key={i} className="error">
            {w}
          </p>
        ))}
        {comparison.error && <p className="error">{comparison.error}</p>}
      </div>

      {comparison.result && (
        <section className="card">
          <header className="report-head">
            <div className="report-meta">
              <h3 className="report-title">Kết quả so sánh hai kỳ</h3>
              <p className="report-count">
                Hồ sơ mới: <b>{comparison.result.added.length}</b> · Không còn trong danh sách:{' '}
                <b>{comparison.result.removed.length}</b> · Chuyển mục: <b>{comparison.result.moved.length}</b> · Đổi
                thẩm phán: <b>{comparison.result.judgeChanged.length}</b> · Giữ nguyên mục: <b>{comparison.result.kept}</b> · Thiếu số thụ lý:{' '}
                <b>{comparison.result.noCaseNo.length}</b>
              </p>
              {comparison.result.sameList && (
                <p className="muted">
                  Mỗi kỳ chỉ có một danh sách, nên coi “{comparison.result.sameList[0]}” và “{comparison.result.sameList[1]}” là cùng một mục.
                </p>
              )}
            </div>
            <div className="report-export-bar">
              <ExportButtons title="So sánh hai kỳ" sheets={comparison.sheets} />
            </div>
          </header>
          {comparison.sheets.map((s) => (
            <details key={s.name} className="sheet-details" open={s.name === 'Tóm tắt' || s.rows.length > 1}>
              <summary>
                <span className="summary-main">
                  <span>
                    Sheet <b>{s.name}</b>
                  </span>
                  <span className="muted">{Math.max(0, s.rows.length - 1)}</span>
                </span>
              </summary>
              <Preview rows={s.rows} max={200} bold={s.headerRows} />
            </details>
          ))}
        </section>
      )}
    </div>
  )
}
