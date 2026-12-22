import { useEffect, useRef, useState, type KeyboardEvent, type PointerEvent } from 'react'
import { detectCorners } from './decodePage'
import { isQuad, type Quad } from './photo'

const DEFAULT_INSET_QUAD: Quad = [
  { x: 0.05, y: 0.05 },
  { x: 0.95, y: 0.05 },
  { x: 0.95, y: 0.95 },
  { x: 0.05, y: 0.95 },
]

const CORNER_LABELS = ['Góc trên trái', 'Góc trên phải', 'Góc dưới phải', 'Góc dưới trái'] as const

const LOUPE_SIZE = 96
const LOUPE_ZOOM = 2.5

function cloneQuad(quad: Quad, keepCurves = false): Quad {
  const copy: Quad = [
    { x: quad[0].x, y: quad[0].y },
    { x: quad[1].x, y: quad[1].y },
    { x: quad[2].x, y: quad[2].y },
    { x: quad[3].x, y: quad[3].y },
  ]
  if (keepCurves && quad.curves) copy.curves = [...quad.curves]
  return copy
}

function clampCoord(value: number): number {
  const clamped = Math.max(0, Math.min(1, value))
  return Math.round(clamped * 1e6) / 1e6
}

/** Move one corner while keeping coordinates in [0, 1] and preserving a convex ordered quad. */
function moveCorner(quad: Quad, index: number, target: { x: number; y: number }): Quad {
  if (index < 0 || index > 3) return quad
  const x = clampCoord(target.x)
  const y = clampCoord(target.y)
  if (x === quad[index].x && y === quad[index].y) return quad
  const next = cloneQuad(quad)
  next[index] = { x, y }
  return isQuad(next) ? next : quad
}

function CloseIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" aria-hidden="true">
      <path d="M4 4l8 8M12 4l-8 8" />
    </svg>
  )
}

export interface CornerEditorProps {
  file: File | null
  imageUrl: string | null
  initialCorners: Quad | null | undefined
  sessionKey: string
  onSave: (corners: Quad | null) => boolean | void
  onClose: () => void
}

function CornerEditorBody({
  file,
  imageUrl,
  initialCorners,
  onSave,
  onClose,
}: {
  file: File
  imageUrl: string
  initialCorners: Quad | null | undefined
  onSave: (corners: Quad | null) => boolean | void
  onClose: () => void
}) {
  const [quad, setQuad] = useState<Quad>(() => cloneQuad(isQuad(initialCorners) ? initialCorners : DEFAULT_INSET_QUAD, true))
  const [dragging, setDragging] = useState<number | null>(null)
  const [detecting, setDetecting] = useState(false)
  const [note, setNote] = useState('')

  const mountedRef = useRef(true)
  const stageRef = useRef<HTMLDivElement | null>(null)
  const imgRef = useRef<HTMLImageElement | null>(null)
  const loupeRef = useRef<HTMLCanvasElement | null>(null)
  const dragRef = useRef<{ index: number; pointerId: number } | null>(null)

  useEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
    }
  }, [])

  useEffect(() => {
    if (dragging === null) return
    const canvas = loupeRef.current
    const img = imgRef.current
    const stage = stageRef.current
    if (!canvas || !img || !stage) return
    const rect = stage.getBoundingClientRect()
    if (rect.width <= 0 || rect.height <= 0 || !img.naturalWidth || !img.naturalHeight) return
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    const pt = quad[dragging]
    const cssScaleX = img.naturalWidth / rect.width
    const cssScaleY = img.naturalHeight / rect.height
    ctx.clearRect(0, 0, LOUPE_SIZE, LOUPE_SIZE)
    ctx.save()
    ctx.translate(LOUPE_SIZE / 2, LOUPE_SIZE / 2)
    ctx.scale(LOUPE_ZOOM / cssScaleX, LOUPE_ZOOM / cssScaleY)
    ctx.drawImage(img, -pt.x * img.naturalWidth, -pt.y * img.naturalHeight)
    ctx.restore()
  }, [dragging, quad])

  const handlePointerDown = (index: number, e: PointerEvent<HTMLButtonElement>) => {
    if (detecting) return
    e.preventDefault()
    e.currentTarget.focus()
    if (typeof e.currentTarget.setPointerCapture === 'function') {
      try {
        e.currentTarget.setPointerCapture(e.pointerId)
      } catch {
        // Ignore capture failures on synthetic pointer events
      }
    }
    dragRef.current = { index, pointerId: e.pointerId }
    setDragging(index)
  }

  const handlePointerMove = (index: number, e: PointerEvent<HTMLButtonElement>) => {
    const active = dragRef.current
    if (!active || active.index !== index || active.pointerId !== e.pointerId) return
    const stage = stageRef.current
    if (!stage) return
    const rect = stage.getBoundingClientRect()
    if (rect.width <= 0 || rect.height <= 0) return
    const x = (e.clientX - rect.left) / rect.width
    const y = (e.clientY - rect.top) / rect.height
    setQuad((prev) => moveCorner(prev, index, { x, y }))
  }

  const endDrag = (index: number, e: PointerEvent<HTMLButtonElement>) => {
    const active = dragRef.current
    if (!active || active.index !== index || active.pointerId !== e.pointerId) return
    if (typeof e.currentTarget.releasePointerCapture === 'function') {
      try {
        e.currentTarget.releasePointerCapture(e.pointerId)
      } catch {
        // Ignore if pointer capture is already released
      }
    }
    dragRef.current = null
    setDragging(null)
  }

  const handleKeyDown = (index: number, e: KeyboardEvent<HTMLButtonElement>) => {
    if (detecting) return
    const step = e.shiftKey ? 0.01 : 0.002
    let dx = 0
    let dy = 0
    if (e.key === 'ArrowLeft') dx = -step
    else if (e.key === 'ArrowRight') dx = step
    else if (e.key === 'ArrowUp') dy = -step
    else if (e.key === 'ArrowDown') dy = step
    else return
    e.preventDefault()
    setQuad((prev) => moveCorner(prev, index, { x: prev[index].x + dx, y: prev[index].y + dy }))
  }

  const handleRedetect = async () => {
    if (detecting) return
    setDetecting(true)
    setNote('')
    try {
      const found = await detectCorners(file)
      if (!mountedRef.current) return
      if (isQuad(found)) {
        setQuad(cloneQuad(found, true))
      } else {
        setNote('Không tự tìm thấy góc giấy.')
      }
    } catch (e) {
      if (mountedRef.current) {
        setNote((e as Error).message || 'Không tự tìm lại được góc.')
      }
    } finally {
      if (mountedRef.current) setDetecting(false)
    }
  }

  const pts = quad.map((p) => `${p.x * 100},${p.y * 100}`).join(' ')
  const holePath =
    `M 0 0 H 100 V 100 H 0 Z ` +
    `M ${quad[0].x * 100} ${quad[0].y * 100} ` +
    `L ${quad[1].x * 100} ${quad[1].y * 100} ` +
    `L ${quad[2].x * 100} ${quad[2].y * 100} ` +
    `L ${quad[3].x * 100} ${quad[3].y * 100} Z`
  const loupeSide = dragging !== null && quad[dragging].x < 0.5 ? 'corner-loupe-right' : 'corner-loupe-left'

  return (
    <div className="corner-dialog-body">
      <header className="cell-dialog-head">
        <h3 id="corner-editor-title">Chỉnh góc: {file.name}</h3>
        <button type="button" className="icon-btn" onClick={onClose} aria-label="Đóng khung chỉnh góc">
          <CloseIcon />
        </button>
      </header>

      <div className="corner-stage-wrap">
        <div ref={stageRef} className="corner-stage">
          <img ref={imgRef} className="corner-img" src={imageUrl} alt="" draggable={false} />
          <svg className="corner-overlay" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
            <path className="corner-shade" fillRule="evenodd" d={holePath} />
            <polygon className="corner-poly" points={pts} vectorEffect="non-scaling-stroke" />
          </svg>
          {quad.map((pt, i) => (
            <button
              key={CORNER_LABELS[i]}
              type="button"
              className={dragging === i ? 'corner-handle dragging' : 'corner-handle'}
              style={{ left: `${pt.x * 100}%`, top: `${pt.y * 100}%` }}
              aria-label={CORNER_LABELS[i]}
              disabled={detecting}
              onPointerDown={(e) => handlePointerDown(i, e)}
              onPointerMove={(e) => handlePointerMove(i, e)}
              onPointerUp={(e) => endDrag(i, e)}
              onPointerCancel={(e) => endDrag(i, e)}
              onKeyDown={(e) => handleKeyDown(i, e)}
            >
              <span className="corner-dot" aria-hidden="true" />
            </button>
          ))}
        </div>
        {dragging !== null && (
          <div className={`corner-loupe ${loupeSide}`} aria-hidden="true">
            <canvas ref={loupeRef} width={LOUPE_SIZE} height={LOUPE_SIZE} />
            <span className="corner-loupe-cross" />
          </div>
        )}
      </div>

      {note && (
        <p className="muted corner-note" role="status">
          {note}
        </p>
      )}

      <div className="corner-dialog-actions">
        <button type="button" className="link" onClick={onClose}>
          Hủy
        </button>
        <div className="corner-dialog-btns">
          <button type="button" disabled={detecting} onClick={() => void handleRedetect()}>
            {detecting ? 'Đang tìm…' : 'Tự tìm lại'}
          </button>
          <button type="button" disabled={detecting} onClick={() => onSave(null)}>
            Dùng cả ảnh
          </button>
          <button type="button" className="primary" disabled={detecting} onClick={() => onSave(cloneQuad(quad, true))}>
            Xong
          </button>
        </div>
      </div>
    </div>
  )
}

export function CornerEditor({
  file,
  imageUrl,
  initialCorners,
  sessionKey,
  onSave,
  onClose,
}: CornerEditorProps) {
  const dialogRef = useRef<HTMLDialogElement | null>(null)
  const open = Boolean(file && imageUrl)

  useEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    if (open) {
      if (!dialog.open) {
        if (typeof dialog.showModal === 'function') dialog.showModal()
        else dialog.setAttribute('open', '')
      }
    } else if (dialog.open) {
      if (typeof dialog.close === 'function') dialog.close()
      else dialog.removeAttribute('open')
    }
  }, [open])

  return (
    <dialog
      ref={dialogRef}
      className="corner-dialog"
      aria-labelledby="corner-editor-title"
      onCancel={(e) => {
        e.preventDefault()
        onClose()
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault()
          onClose()
        }
      }}
    >
      {file && imageUrl && (
        <CornerEditorBody
          key={sessionKey}
          file={file}
          imageUrl={imageUrl}
          initialCorners={initialCorners}
          onSave={onSave}
          onClose={onClose}
        />
      )}
    </dialog>
  )
}
