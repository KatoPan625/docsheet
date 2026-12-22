// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { CornerEditor } from './CornerEditor'
import { isQuad, type Quad } from './photo'

const DEFAULT_INSET_QUAD: Quad = [
  { x: 0.05, y: 0.05 },
  { x: 0.95, y: 0.05 },
  { x: 0.95, y: 0.95 },
  { x: 0.05, y: 0.95 },
]

const CORNER_LABELS = ['Góc trên trái', 'Góc trên phải', 'Góc dưới phải', 'Góc dưới trái'] as const

const mocks = vi.hoisted(() => ({
  detectCorners: vi.fn<(file: File) => Promise<Quad | null>>(),
}))

vi.mock('./decodePage', () => ({
  detectCorners: mocks.detectCorners,
}))

function makeFile(name = 'anh-chup.png'): File {
  return new File(['fake'], name, { type: 'image/png' })
}

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

function getHandle(container: HTMLElement, label: string): HTMLButtonElement {
  const btn = container.querySelector(`button[aria-label="${label}"]`) as HTMLButtonElement | null
  if (!btn) throw new Error(`Không tìm thấy điểm "${label}"`)
  return btn
}

function readHandlePos(btn: HTMLButtonElement): { x: number; y: number } {
  return {
    x: Number.parseFloat(btn.style.left) / 100,
    y: Number.parseFloat(btn.style.top) / 100,
  }
}

function dispatchPointer(
  target: Element,
  type: 'pointerdown' | 'pointermove' | 'pointerup' | 'pointercancel',
  init: { clientX: number; clientY: number; pointerId: number },
) {
  const Ctor = typeof PointerEvent === 'function' ? PointerEvent : MouseEvent
  const event = new Ctor(type, {
    bubbles: true,
    cancelable: true,
    clientX: init.clientX,
    clientY: init.clientY,
  })
  if (!('pointerId' in event) || (event as PointerEvent).pointerId !== init.pointerId) {
    Object.defineProperty(event, 'pointerId', { value: init.pointerId })
  }
  target.dispatchEvent(event)
}

function dispatchKey(target: Element, key: string, shiftKey = false) {
  target.dispatchEvent(new KeyboardEvent('keydown', { key, shiftKey, bubbles: true, cancelable: true }))
}

describe('CornerEditor', () => {
  let container: HTMLDivElement
  let root: Root
  let onSave: ReturnType<typeof vi.fn<(corners: Quad | null) => boolean | void>>
  let onClose: ReturnType<typeof vi.fn<() => void>>

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    mocks.detectCorners.mockReset()
    mocks.detectCorners.mockResolvedValue(null)
    onSave = vi.fn()
    onClose = vi.fn()
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(() => {
    act(() => {
      root.unmount()
    })
    container.remove()
  })

  function renderEditor(initialCorners: Quad | null | undefined, file = makeFile(), sessionKey = '1') {
    act(() => {
      root.render(
        <CornerEditor
          file={file}
          imageUrl="blob:orig-1"
          initialCorners={initialCorners}
          sessionKey={sessionKey}
          onSave={onSave}
          onClose={onClose}
        />,
      )
    })
  }

  it('starts with 5% inset quad when no corners exist and shows one primary button', () => {
    renderEditor(undefined)
    for (const [i, label] of CORNER_LABELS.entries()) {
      const pos = readHandlePos(getHandle(container, label))
      expect(pos.x).toBeCloseTo(DEFAULT_INSET_QUAD[i].x, 5)
      expect(pos.y).toBeCloseTo(DEFAULT_INSET_QUAD[i].y, 5)
    }
    const primaries = container.querySelectorAll('button.primary')
    expect(primaries).toHaveLength(1)
    expect(primaries[0].textContent?.trim()).toBe('Xong')
    expect(container.querySelector('dialog')?.hasAttribute('open')).toBe(true)
  })

  it('drags corners via pointer events, captures pointer, toggles loupe, prevents concave/reversed/collinear quads, and saves', () => {
    renderEditor(null)
    const stage = container.querySelector('.corner-stage') as HTMLDivElement
    vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue({
      left: 100,
      top: 50,
      width: 400,
      height: 200,
      right: 500,
      bottom: 250,
      x: 100,
      y: 50,
      toJSON: () => ({}),
    })

    const topLeft = getHandle(container, 'Góc trên trái')
    const setCapture = vi.fn()
    const releaseCapture = vi.fn()
    Object.defineProperty(topLeft, 'setPointerCapture', { value: setCapture, configurable: true })
    Object.defineProperty(topLeft, 'releasePointerCapture', { value: releaseCapture, configurable: true })

    expect(container.querySelector('.corner-loupe')).toBeNull()

    act(() => {
      dispatchPointer(topLeft, 'pointerdown', { clientX: 120, clientY: 60, pointerId: 7 })
    })
    expect(setCapture).toHaveBeenCalledWith(7)
    expect(container.querySelector('.corner-loupe')).toBeTruthy()

    act(() => {
      dispatchPointer(topLeft, 'pointermove', { clientX: 180, clientY: 90, pointerId: 7 })
    })
    // (180 - 100) / 400 = 0.2, (90 - 50) / 200 = 0.2
    expect(readHandlePos(topLeft)).toEqual({ x: 0.2, y: 0.2 })
    const poly = container.querySelector('polygon.corner-poly')
    expect(poly?.getAttribute('points')).toContain('20,20')

    // Concave: top-left dragged past diagonal keeps previous valid corner
    act(() => {
      dispatchPointer(topLeft, 'pointermove', { clientX: 380, clientY: 190, pointerId: 7 })
    })
    expect(readHandlePos(topLeft)).toEqual({ x: 0.2, y: 0.2 })

    // Reversed order: top-left dragged right of top-right keeps previous valid corner
    act(() => {
      dispatchPointer(topLeft, 'pointermove', { clientX: 490, clientY: 60, pointerId: 7 })
    })
    expect(readHandlePos(topLeft)).toEqual({ x: 0.2, y: 0.2 })

    // Collinear: top-left dragged onto diagonal keeps previous valid corner
    act(() => {
      dispatchPointer(topLeft, 'pointermove', { clientX: 300, clientY: 150, pointerId: 7 })
    })
    expect(readHandlePos(topLeft)).toEqual({ x: 0.2, y: 0.2 })

    // Out-of-bounds move clamps to [0, 1]
    act(() => {
      dispatchPointer(topLeft, 'pointermove', { clientX: 50, clientY: 10, pointerId: 7 })
    })
    expect(readHandlePos(topLeft)).toEqual({ x: 0, y: 0 })

    // Move back inside and release
    act(() => {
      dispatchPointer(topLeft, 'pointermove', { clientX: 180, clientY: 90, pointerId: 7 })
      dispatchPointer(topLeft, 'pointerup', { clientX: 180, clientY: 90, pointerId: 7 })
    })
    expect(releaseCapture).toHaveBeenCalledWith(7)
    expect(container.querySelector('.corner-loupe')).toBeNull()

    act(() => {
      getButton(container, 'Xong').click()
    })
    expect(onSave).toHaveBeenCalledTimes(1)
    const saved = onSave.mock.calls[0][0] as Quad
    expect(isQuad(saved)).toBe(true)
    expect(saved[0]).toEqual({ x: 0.2, y: 0.2 })
  })

  it('moves corners with arrow keys (0.2%) and Shift+arrow (1%) and rejects invalid positions', () => {
    const start: Quad = [
      { x: 0.1, y: 0.1 },
      { x: 0.9, y: 0.1 },
      { x: 0.9, y: 0.9 },
      { x: 0.1, y: 0.9 },
    ]
    renderEditor(start)
    const topLeft = getHandle(container, 'Góc trên trái')

    act(() => {
      dispatchKey(topLeft, 'ArrowRight', false)
    })
    expect(readHandlePos(topLeft).x).toBeCloseTo(0.102, 5)

    act(() => {
      dispatchKey(topLeft, 'ArrowDown', true)
    })
    expect(readHandlePos(topLeft).y).toBeCloseTo(0.11, 5)

    // Move near boundary and verify clamping at 0
    renderEditor(
      [
        { x: 0.004, y: 0.001 },
        { x: 0.9, y: 0.1 },
        { x: 0.9, y: 0.9 },
        { x: 0.1, y: 0.9 },
      ],
      makeFile(),
      'clamp',
    )
    const tlClamp = getHandle(container, 'Góc trên trái')
    act(() => {
      dispatchKey(tlClamp, 'ArrowLeft', true)
      dispatchKey(tlClamp, 'ArrowUp', true)
    })
    expect(readHandlePos(tlClamp)).toEqual({ x: 0, y: 0 })

    // Nearly concave quad rejects moving top-left across diagonal
    const tight: Quad = [
      { x: 0.495, y: 0.495 },
      { x: 0.9, y: 0.1 },
      { x: 0.9, y: 0.9 },
      { x: 0.1, y: 0.9 },
    ]
    renderEditor(tight, makeFile(), 'tight')
    const tlTight = getHandle(container, 'Góc trên trái')
    act(() => {
      dispatchKey(tlTight, 'ArrowRight', true)
    })
    expect(readHandlePos(tlTight)).toEqual({ x: 0.495, y: 0.495 })
  })

  it('supports "Dùng cả ảnh", "Tự tìm lại", "Hủy", and Escape', async () => {
    const file = makeFile('hoa-don.png')
    renderEditor(undefined, file)

    act(() => {
      getButton(container, 'Dùng cả ảnh').click()
    })
    expect(onSave).toHaveBeenCalledWith(null)

    const detected: Quad = [
      { x: 0.12, y: 0.08 },
      { x: 0.88, y: 0.1 },
      { x: 0.9, y: 0.92 },
      { x: 0.09, y: 0.9 },
    ]
    mocks.detectCorners.mockResolvedValueOnce(detected)
    await act(async () => {
      getButton(container, 'Tự tìm lại').click()
    })
    expect(mocks.detectCorners).toHaveBeenCalledWith(file)
    expect(readHandlePos(getHandle(container, 'Góc trên trái'))).toEqual(detected[0])

    mocks.detectCorners.mockResolvedValueOnce(null)
    await act(async () => {
      getButton(container, 'Tự tìm lại').click()
    })
    expect(container.querySelector('.corner-note')?.textContent).toContain('Không tự tìm thấy')

    act(() => {
      getButton(container, 'Hủy').click()
    })
    expect(onClose).toHaveBeenCalledTimes(1)

    const dialog = container.querySelector('dialog') as HTMLDialogElement
    act(() => {
      dialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }))
    })
    expect(onClose).toHaveBeenCalledTimes(2)
  })

  it('preserves curves when saving untouched detected or initial quad, and flattens after dragging or nudging', async () => {
    const file = makeFile('cong.png')
    const curved: Quad = Object.assign(
      [
        { x: 0.12, y: 0.08 },
        { x: 0.88, y: 0.1 },
        { x: 0.9, y: 0.92 },
        { x: 0.09, y: 0.9 },
      ] as [
        { x: number; y: number },
        { x: number; y: number },
        { x: number; y: number },
        { x: number; y: number },
      ],
      { curves: [0.02, -0.01, 0.015, 0] as [number, number, number, number] },
    )

    // 1) Redetect then Save without moving keeps curves (as a cloned array)
    renderEditor(undefined, file, 'redetect-keep')
    mocks.detectCorners.mockResolvedValueOnce(curved)
    await act(async () => {
      getButton(container, 'Tự tìm lại').click()
    })
    act(() => {
      getButton(container, 'Xong').click()
    })
    const savedKeep = onSave.mock.calls[0][0] as Quad
    expect(savedKeep[0]).toEqual(curved[0])
    expect(savedKeep.curves).toEqual([0.02, -0.01, 0.015, 0])
    expect(savedKeep.curves).not.toBe(curved.curves)

    // 2) Redetect then pointer-drag drops curves
    const stage = container.querySelector('.corner-stage') as HTMLDivElement
    vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      width: 400,
      height: 200,
      right: 400,
      bottom: 200,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    })
    const topLeft = getHandle(container, 'Góc trên trái')
    act(() => {
      dispatchPointer(topLeft, 'pointerdown', { clientX: 48, clientY: 16, pointerId: 1 })
      dispatchPointer(topLeft, 'pointermove', { clientX: 80, clientY: 40, pointerId: 1 })
      dispatchPointer(topLeft, 'pointerup', { clientX: 80, clientY: 40, pointerId: 1 })
    })
    act(() => {
      getButton(container, 'Xong').click()
    })
    const savedDrag = onSave.mock.calls[1][0] as Quad
    expect(savedDrag[0]).toEqual({ x: 0.2, y: 0.2 })
    expect(savedDrag.curves).toBeUndefined()

    // 3) Redetect then arrow-key nudge drops curves
    mocks.detectCorners.mockResolvedValueOnce(curved)
    await act(async () => {
      getButton(container, 'Tự tìm lại').click()
    })
    act(() => {
      dispatchKey(topLeft, 'ArrowRight', false)
    })
    act(() => {
      getButton(container, 'Xong').click()
    })
    const savedKey = onSave.mock.calls[2][0] as Quad
    expect(savedKey[0].x).toBeCloseTo(0.122, 5)
    expect(savedKey.curves).toBeUndefined()

    // 4) Opening with initialCorners containing curves and saving untouched preserves curves
    renderEditor(curved, file, 'initial-keep')
    act(() => {
      getButton(container, 'Xong').click()
    })
    const savedInitial = onSave.mock.calls[3][0] as Quad
    expect(savedInitial.curves).toEqual([0.02, -0.01, 0.015, 0])
    expect(savedInitial.curves).not.toBe(curved.curves)
  })
})
