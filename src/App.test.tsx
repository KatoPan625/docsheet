// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import App from './App'
import type { DocResult } from './extract'
import { COURT_CONFIG } from './report/template'
import { CORRUPT_NOTICE, STORAGE_KEY } from './report/templateStorage'

const mocks = vi.hoisted(() => ({
  documentToDocx: vi.fn<(file: File, opts?: unknown) => Promise<{ blob: Blob }>>(),
  reportToDocx: vi.fn<(title: string, sheets: unknown[], opts?: unknown) => Promise<Blob>>(),
  download: vi.fn<(blob: Blob, name: string) => void>(),
  readDocument: vi.fn<(file: File, allowed?: string[], opts?: unknown) => Promise<DocResult>>(),
  readReportXlsx: vi.fn<(data: ArrayBuffer, template?: unknown) => Promise<DocResult>>(),
  documentToMarkdown: vi.fn<(file: File, opts?: unknown) => Promise<{ markdown: string }>>(),
  cropCellBoxes: vi.fn<(source: unknown, boxes: unknown[], signal?: AbortSignal) => Promise<string[]>>(),
}))

vi.mock('./download', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./download')>()
  return { ...actual, download: mocks.download }
})

vi.mock('./extract', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./extract')>()
  return { ...actual, readDocument: mocks.readDocument }
})

vi.mock('./excel/reportXlsx', () => ({
  readReportXlsx: mocks.readReportXlsx,
}))

vi.mock('./extract/documentToDocx', () => ({ documentToDocx: mocks.documentToDocx }))

vi.mock('./report/reportDocx', () => ({ reportToDocx: mocks.reportToDocx }))

vi.mock('./extract/documentToMarkdown', () => ({
  documentToMarkdown: mocks.documentToMarkdown,
}))

vi.mock('./report/cellCrop', () => ({
  cropCellBoxes: mocks.cropCellBoxes,
}))

vi.mock('./google/sheets', () => ({
  googleConfigured: () => false,
  pushToGoogleSheet: vi.fn(),
}))

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

async function selectFiles(input: HTMLInputElement, files: File[]) {
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
    await new Promise((r) => setTimeout(r, 15))
  })
}

async function setInputValue(el: HTMLInputElement | HTMLTextAreaElement, value: string) {
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype
  const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set
  await act(async () => {
    setter?.call(el, value)
    el.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

function makeDocResult(caseNo: string, judge = 'Nguyễn Văn Giả', conf?: number, withSrc = false): DocResult {
  const ocrCell = withSrc
    ? ({ conf, src: [{ page: 0, x: 10, y: 20, w: 80, h: 20 }] } as { conf: number; src: { page: number; x: number; y: number; w: number; h: number }[] })
    : undefined
  return {
    sections: [
      {
        title: 'I. Hình sự',
        tables: [
          [
            ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
            ['1', caseNo, 'HS', judge],
          ],
        ],
        confs: withSrc ? [[[], [undefined, ocrCell, undefined, undefined]]] : undefined,
      },
    ],
    info: { judge },
    ...(withSrc ? { ocr: { pagesOcred: 1, avgConfidence: conf ?? 0 } } : {}),
  }
}

describe('App integrations (H2–H5)', () => {
  let container: HTMLDivElement
  let root: Root
  let confirmSpy: ReturnType<typeof vi.fn<() => boolean>>

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    localStorage.clear()
    mocks.download.mockReset()
    mocks.readDocument.mockReset()
    mocks.readReportXlsx.mockReset()
    mocks.documentToMarkdown.mockReset()
    mocks.documentToDocx.mockReset()
    mocks.reportToDocx.mockReset()
    mocks.reportToDocx.mockResolvedValue(new Blob(['docx']))
    mocks.cropCellBoxes.mockReset()
    mocks.cropCellBoxes.mockResolvedValue(['data:image/png;base64,AAAA'])
    confirmSpy = vi.fn().mockReturnValue(true)
    Object.defineProperty(window, 'confirm', { value: confirmSpy, configurable: true, writable: true })

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })
  })

  afterEach(() => {
    act(() => {
      root.unmount()
    })
    container.remove()
  })

  it('H2: reads .xlsx via readReportXlsx and shows "Tải .md" for single file and tableless .docx', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const xlsxFile = new File(['xlsx'], 'bao-cao-cu.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const docxFile = new File(['docx'], 'cong-van.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })

    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await selectFiles(convertInput, [xlsxFile])
    expect(mocks.readReportXlsx).toHaveBeenCalledTimes(1)
    expect(container.querySelector('section.card.merged')?.textContent).toContain('bao-cao-cu.xlsx')

    // Clear and test single .docx file — "Tải .md" must still be visible inside ReportPanel
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS'))
    mocks.documentToMarkdown.mockResolvedValueOnce({ markdown: '# Công văn mẫu' })
    await selectFiles(convertInput, [docxFile])
    expect(container.textContent).not.toContain('PDF sang Word')
    const mdBtnSingle = getButton(container, 'Tải Markdown')
    await act(async () => {
      mdBtnSingle.click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(mocks.documentToMarkdown).toHaveBeenCalledWith(docxFile, expect.any(Object))
    expect(mocks.download).toHaveBeenCalledTimes(1)
    expect(mocks.download.mock.calls[0][1]).toBe('cong-van.md')

    // Add a tableless .docx — error is shown but "Tải Markdown" still works
    const noTableDocx = new File(['empty'], 'khong-bang.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })
    mocks.readDocument.mockResolvedValueOnce({ sections: [], info: {} })
    mocks.documentToMarkdown.mockRejectedValueOnce(new Error('Lỗi đọc Markdown giả lập'))
    await selectFiles(convertInput, [noTableDocx])
    const errorCard = Array.from(container.querySelectorAll('section.card')).find((c) =>
      c.textContent?.includes('khong-bang.docx'),
    ) as HTMLElement
    expect(errorCard.textContent).toContain('Không tìm thấy bảng nào')
    const mdBtnErr = getButton(errorCard, 'Tải Markdown')
    await act(async () => {
      mdBtnErr.click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(errorCard.textContent).toContain('Lỗi đọc Markdown giả lập')
  })

  it('offers Word beside Markdown for a tableless PDF and allows retry', async () => {
    const input = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const file = new File([], 'mau.PDF')
    mocks.readDocument.mockRejectedValueOnce(new Error('Không tìm thấy bảng'))
    await selectFiles(input, [file])
    expect(getButton(container, 'Tải Markdown')).toBeTruthy()
    const button = getButton(container, 'PDF sang Word')
    const blob = new Blob(['test'])
    let finish!: (value: { blob: Blob }) => void
    mocks.documentToDocx.mockRejectedValueOnce(new Error('Lỗi tạo Word'))
      .mockImplementationOnce(() => new Promise(resolve => { finish = resolve }))
    await act(async () => button.click())
    expect(container.textContent).toContain('Lỗi tạo Word')
    await act(async () => button.click())
    expect(getButton(container, 'Đang tạo Word…').disabled).toBe(true)
    await act(async () => finish({ blob }))
    expect(button.disabled).toBe(false)
    expect(mocks.documentToDocx).toHaveBeenCalledWith(file, expect.any(Object))
    expect(mocks.download).toHaveBeenCalledWith(blob, 'mau.docx')
  })

  it('H3: compares two report periods with multiple files, warnings, previews, and removal', async () => {
    await act(async () => {
      container.querySelector<HTMLButtonElement>('.task-nav button:nth-of-type(2)')!.click()
    })
    await act(async () => {
      getButton(container, 'Hai kỳ báo cáo').click()
    })

    const inputs = Array.from(container.querySelectorAll('.period-compare input[type="file"]')) as HTMLInputElement[]
    expect(inputs).toHaveLength(2)

    mocks.readReportXlsx
      .mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS', 'Trần Thị A'))
      .mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS', 'Lê Văn B'))
    mocks.readDocument.mockResolvedValueOnce({
      sections: [
        {
          title: 'I. Hình sự',
          tables: [
            [
              ['STT', 'Số thụ lý khác', 'Loại án', 'Thẩm phán'],
              ['1', '99/2026/TLST-HS', 'HS', 'Phạm Văn C'],
            ],
          ],
        },
      ],
      info: { judge: 'Phạm Văn C' },
    })

    const beforeFile1 = new File(['b1'], 'ky-truoc-1.xlsx')
    const beforeFile2 = new File(['b2'], 'ky-truoc-2.docx')
    const afterFile = new File(['a1'], 'ky-sau.xlsx')

    await selectFiles(inputs[0], [beforeFile1, beforeFile2])
    await selectFiles(inputs[1], [afterFile])

    expect(container.textContent).toContain('Kỳ trước: ky-truoc-2.docx')
    expect(container.textContent).toContain('Kết quả so sánh hai kỳ')
    expect(container.textContent).toContain('Hồ sơ mới: 1')

    // Remove one file from Kỳ trước — warning disappears and result updates
    const removeB2 = container.querySelector('button[aria-label="Xóa ky-truoc-2.docx khỏi Kỳ trước"]') as HTMLButtonElement
    await act(async () => {
      removeB2.click()
    })
    expect(container.textContent).not.toContain('Kỳ trước: ky-truoc-2.docx')
  })

  it('H4: edits cell from table or issues list, crops source image, clears OCR warning on unchanged save, handles Esc/Ctrl+Enter and confirm on clear', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const pdf1 = new File(['pdf1'], 'scan-1.pdf', { type: 'application/pdf' })
    const pdf2 = new File(['pdf2'], 'scan-2.pdf', { type: 'application/pdf' })

    // conf = 50 triggers low-confidence OCR warning, src enables image crop
    mocks.readDocument
      .mockResolvedValueOnce(makeDocResult('12/2026/TLST-HS', 'Ngô Văn D', 50, true))
      .mockResolvedValueOnce(makeDocResult('13/2026/TLST-HS', 'Đỗ Thị E', 95, true))

    await selectFiles(convertInput, [pdf1, pdf2])

    // Open the flagged row from "Kiểm tra dữ liệu"
    const issueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    expect(issueRow).toBeTruthy()
    await act(async () => {
      issueRow.click()
      await new Promise((r) => setTimeout(r, 15))
    })

    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    expect(dialog.open).toBe(true)
    expect(mocks.cropCellBoxes).toHaveBeenCalledTimes(1)
    expect(dialog.querySelector('img')?.getAttribute('src')).toBe('data:image/png;base64,AAAA')

    // Escape cancels without clearing the warning
    await act(async () => {
      dialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(dialog.open).toBe(false)
    expect(container.querySelector('details.issues')).toBeTruthy()

    // Re-open via Enter on the editable table cell and save unchanged value to confirm/clear OCR warning
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell.focus()
      cell.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
      await new Promise((r) => setTimeout(r, 15))
    })
    expect(dialog.open).toBe(true)
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    expect(container.textContent).toContain('Không phát hiện lỗi dữ liệu')
    expect(document.activeElement).toBe(container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]'))

    // Edit value via Ctrl+Enter and verify per-file card also shows updated value
    const cellAgain = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cellAgain.click()
      await new Promise((r) => setTimeout(r, 10))
    })
    const textarea = dialog.querySelector('textarea') as HTMLTextAreaElement
    await setInputValue(textarea, '12/2026/TLST-DS')
    await act(async () => {
      textarea.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }))
    })
    expect(container.textContent).toContain('12/2026/TLST-DS')
    const singleCard = Array.from(container.querySelectorAll('section.card')).find((c) =>
      c.textContent?.includes('scan-1.pdf') && !c.classList.contains('merged'),
    ) as HTMLElement
    expect(singleCard.textContent).toContain('12/2026/TLST-DS')

    // Clear all prompts confirm when there are unsaved edits
    confirmSpy.mockReturnValueOnce(false)
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(confirmSpy).toHaveBeenCalledTimes(1)
    expect(container.querySelector('section.card.merged')).toBeTruthy()
  })

  it('H5: recovers from corrupt localStorage template, saves/resets/exports/imports template config', async () => {
    act(() => {
      root.unmount()
    })
    localStorage.setItem(STORAGE_KEY, '{invalid-json')
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })

    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('05/2026/TLST-HS'))
    await selectFiles(convertInput, [new File(['x'], 'mau.docx')])

    expect(container.textContent).toContain(CORRUPT_NOTICE)
    expect(container.textContent).toContain(COURT_CONFIG.name)

    const templateDetails = container.querySelector('details.template-box') as HTMLDetailsElement
    const nameInput = templateDetails.querySelector('input[type="text"]') as HTMLInputElement
    await setInputValue(nameInput, 'Mẫu Tòa án tùy chỉnh')
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    expect(localStorage.getItem(STORAGE_KEY)).toContain('Mẫu Tòa án tùy chỉnh')
    expect(container.textContent).not.toContain(CORRUPT_NOTICE)

    await act(async () => {
      getButton(templateDetails, 'Xuất mẫu (.json)').click()
    })
    expect(mocks.download).toHaveBeenCalledTimes(1)
    expect(mocks.download.mock.calls[0][1]).toBe('Mẫu Tòa án tùy chỉnh.json')

    await act(async () => {
      getButton(templateDetails, 'Khôi phục mặc định').click()
    })
    expect(localStorage.getItem(STORAGE_KEY)).toBeNull()
    expect(container.textContent).toContain(COURT_CONFIG.name)

    // Import valid JSON template
    const importInput = templateDetails.querySelector('input[type="file"]') as HTMLInputElement
    const customConfig = { ...COURT_CONFIG, name: 'Mẫu nhập từ file' }
    await selectFiles(importInput, [new File([JSON.stringify(customConfig)], 'custom.json', { type: 'application/json' })])
    expect(container.textContent).toContain('Mẫu nhập từ file')
  })

  it('K: CellEditor supports "Lưu và xem ô tiếp", "Lưu", "Bỏ qua" with dirty confirm, Ctrl+Enter, and last-issue mode', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const pdf1 = new File(['pdf1'], 'scan-a.pdf', { type: 'application/pdf' })
    const pdf2 = new File(['pdf2'], 'scan-b.pdf', { type: 'application/pdf' })
    const pdf3 = new File(['pdf3'], 'scan-c.pdf', { type: 'application/pdf' })

    // All three have low-confidence OCR warning on col 1 (Số thụ lý)
    mocks.readDocument
      .mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS', 'An', 40, true))
      .mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS', 'Bình', 45, true))
      .mockResolvedValueOnce(makeDocResult('03/2026/TLST-HS', 'Chi', 50, true))

    await selectFiles(convertInput, [pdf1, pdf2, pdf3])

    // Open row 1 (STT 1) from "Kiểm tra dữ liệu"
    const firstIssueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    await act(async () => {
      firstIssueRow.click()
      await new Promise((r) => setTimeout(r, 15))
    })

    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    expect(dialog.open).toBe(true)
    const saveNextBtn = getButton(dialog, 'Lưu và xem ô tiếp')
    expect(saveNextBtn.classList.contains('primary')).toBe(true)
    expect(getButton(dialog, 'Lưu')).toBeTruthy()
    expect(getButton(dialog, 'Bỏ qua')).toBeTruthy()
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('01/2026/TLST-HS')

    // 1. Skip when unchanged — advances to row 2 without confirm
    await act(async () => {
      getButton(dialog, 'Bỏ qua').click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(confirmSpy).not.toHaveBeenCalled()
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-HS')

    // 2. Modify draft and click Skip: cancel keeps draft & stays on row 2
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '02/2026/TLST-DS')
    confirmSpy.mockReturnValueOnce(false)
    await act(async () => {
      getButton(dialog, 'Bỏ qua').click()
    })
    expect(confirmSpy).toHaveBeenCalledTimes(1)
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-DS')

    // Confirm Skip discards draft and moves to row 3
    confirmSpy.mockReturnValueOnce(true)
    await act(async () => {
      getButton(dialog, 'Bỏ qua').click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(confirmSpy).toHaveBeenCalledTimes(2)
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('03/2026/TLST-HS')
    expect(container.textContent).not.toContain('02/2026/TLST-DS')

    // 3. Ctrl+Enter saves row 3 with an invalid date (still flagged!) and wraps to row 1 (does NOT stay on row 3)
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '31/02/2026')
    await act(async () => {
      (dialog.querySelector('textarea') as HTMLTextAreaElement).dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }),
      )
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(container.textContent).toContain('31/02/2026')
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('01/2026/TLST-HS')

    // 4. "Lưu và xem ô tiếp" saves row 1 (clears warning) and moves to row 2
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '01/2026/TLST-DS')
    await act(async () => {
      getButton(dialog, 'Lưu và xem ô tiếp').click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(container.textContent).toContain('01/2026/TLST-DS')
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-HS')

    // 5. Save row 2 (clears warning) -> only row 3 remains flagged
    await act(async () => {
      getButton(dialog, 'Lưu và xem ô tiếp').click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('31/02/2026')
    // Last flagged cell: only primary "Lưu" remains (no "Lưu và xem ô tiếp", no "Bỏ qua")
    const labels = Array.from(dialog.querySelectorAll('button')).map((b) => b.textContent?.trim())
    expect(labels).not.toContain('Lưu và xem ô tiếp')
    expect(labels).not.toContain('Bỏ qua')
    expect(getButton(dialog, 'Lưu').classList.contains('primary')).toBe(true)

    // Ctrl+Enter on the last flagged cell saves and closes
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '03/2026/TLST-HS')
    await act(async () => {
      (dialog.querySelector('textarea') as HTMLTextAreaElement).dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }),
      )
    })
    expect(dialog.open).toBe(false)
    expect(container.textContent).toContain('Không phát hiện lỗi dữ liệu')
  })

  it('U1: manages deadline rules, suggests exclude phrase, validates errors, preserves/exports/imports, and omits empty deadlines', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('01/2026/TLST-DS'))
    await selectFiles(convertInput, [new File(['x'], 'mau.docx')])

    const templateDetails = container.querySelector('details.template-box') as HTMLDetailsElement
    const deadlineBox = templateDetails.querySelector('fieldset.template-deadlines') as HTMLFieldSetElement
    expect(deadlineBox.textContent).toContain('Hạn xử lý')
    expect(deadlineBox.textContent).toContain('Tính từ ngày thụ lý. Hãy nhập thời hạn theo quy định đơn vị bạn áp dụng.')

    const warnInput = Array.from(deadlineBox.querySelectorAll('label')).find((l) =>
      l.textContent?.includes('Cảnh báo trước (ngày)'),
    )?.querySelector('input') as HTMLInputElement
    const excludeInput = deadlineBox.querySelector('textarea') as HTMLTextAreaElement
    expect(warnInput.value).toBe('30')
    expect(excludeInput.value).toBe('')
    expect(deadlineBox.querySelectorAll('.template-deadline-row')).toHaveLength(0)

    // First rule suggests "tạm đình chỉ" and leaves amount empty
    await act(async () => {
      getButton(deadlineBox, 'Thêm thời hạn').click()
    })
    expect(deadlineBox.querySelectorAll('.template-deadline-row')).toHaveLength(1)
    expect(excludeInput.value).toBe('tạm đình chỉ')
    const amount1 = deadlineBox.querySelector('input[aria-label="Số thời hạn dòng 1"]') as HTMLInputElement
    expect(amount1.value).toBe('')

    // Empty amount fails validation in place and does not persist
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    expect(templateDetails.querySelector('p[role="alert"]')?.textContent).toBeTruthy()
    expect(localStorage.getItem(STORAGE_KEY)).toBeNull()

    // Duplicate code fails validation
    await setInputValue(amount1, '3')
    await act(async () => {
      getButton(deadlineBox, 'Thêm thời hạn').click()
    })
    const code2 = deadlineBox.querySelector('select[aria-label="Mã loại án thời hạn dòng 2"]') as HTMLSelectElement
    const amount2 = deadlineBox.querySelector('input[aria-label="Số thời hạn dòng 2"]') as HTMLInputElement
    await act(async () => {
      code2.value = 'DS'
      code2.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await setInputValue(amount2, '10')
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    expect(templateDetails.querySelector('p[role="alert"]')?.textContent).toContain('trùng')
    expect(localStorage.getItem(STORAGE_KEY)).toBeNull()

    // Remove second rule, set unit to month, save valid config
    await act(async () => {
      (deadlineBox.querySelector('button[aria-label="Xóa thời hạn dòng 2"]') as HTMLButtonElement).click()
    })
    const unit1 = deadlineBox.querySelector('select[aria-label="Đơn vị thời hạn dòng 1"]') as HTMLSelectElement
    await act(async () => {
      unit1.value = 'month'
      unit1.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    const saved1 = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}')
    expect(saved1.deadlines).toEqual({
      rules: [{ code: 'DS', amount: 3, unit: 'month' }],
      warnDays: 30,
      exclude: ['tạm đình chỉ'],
    })

    // Editing template name keeps deadlines intact
    const nameInput = templateDetails.querySelector('input[type="text"]') as HTMLInputElement
    await setInputValue(nameInput, 'Mẫu có hạn')
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    const saved2 = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}')
    expect(saved2.name).toBe('Mẫu có hạn')
    expect(saved2.deadlines).toEqual(saved1.deadlines)

    // Export JSON includes deadlines
    await act(async () => {
      getButton(templateDetails, 'Xuất mẫu (.json)').click()
    })
    expect(mocks.download).toHaveBeenCalledTimes(1)
    const exportedJson = JSON.parse(await mocks.download.mock.calls[0][0].text())
    expect(exportedJson.deadlines).toEqual(saved1.deadlines)

    // Removing all rules omits deadlines field on save (re-query after TemplateForm remounts on save)
    const deadlineBoxAfter = templateDetails.querySelector('fieldset.template-deadlines') as HTMLFieldSetElement
    await act(async () => {
      (deadlineBoxAfter.querySelector('button[aria-label="Xóa thời hạn dòng 1"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    const savedEmpty = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}')
    expect(Object.hasOwn(savedEmpty, 'deadlines')).toBe(false)

    // Import JSON restores deadlines
    const importInput = templateDetails.querySelector('input[type="file"]') as HTMLInputElement
    await selectFiles(importInput, [new File([JSON.stringify(exportedJson)], 'han.json', { type: 'application/json' })])
    expect(JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}').deadlines).toEqual(saved1.deadlines)
  })

  it('U2: shows asOf date and deadline summary only when rules exist, keeps asOf on clear filter, and opens issue cell', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce({
      sections: [
        {
          title: 'I. Dân sự',
          tables: [
            [
              ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
              ['1', '1/2024 ngày 31/01/2024', 'DS', 'Nguyễn Văn Giả'],
              ['2', '2/2024 ngày 20/02/2024', 'HS', 'Trần Thị Giả'],
            ],
          ],
        },
      ],
      info: {},
    })
    await selectFiles(convertInput, [new File(['x'], 'han.docx')])

    // No rules: no asOf control and no deadline summary
    expect(container.textContent).not.toContain('Tính đến ngày')
    expect(container.textContent).not.toContain('hồ sơ quá hạn')

    // Save template with DS 1 month, HS 5 days, warnDays 10
    act(() => {
      root.unmount()
    })
    localStorage.setItem(
      STORAGE_KEY,
      JSON.stringify({
        ...COURT_CONFIG,
        deadlines: {
          rules: [
            { code: 'DS', amount: 1, unit: 'month' },
            { code: 'HS', amount: 5, unit: 'day' },
          ],
          warnDays: 10,
          exclude: ['tạm đình chỉ'],
        },
      }),
    )
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })

    const input2 = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce({
      sections: [
        {
          title: 'I. Dân sự',
          tables: [
            [
              ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
              ['1', '1/2024 ngày 31/01/2024', 'DS', 'Nguyễn Văn Giả'],
              ['2', '2/2024 ngày 20/02/2024', 'HS', 'Trần Thị Giả'],
            ],
          ],
        },
      ],
      info: {},
    })
    await selectFiles(input2, [new File(['x'], 'han.docx')])

    const dateInput = Array.from(container.querySelectorAll('.filters label')).find((l) =>
      l.textContent?.includes('Tính đến ngày'),
    )?.querySelector('input[type="date"]') as HTMLInputElement
    expect(dateInput).toBeTruthy()
    expect(dateInput.value).toBe(new Date().toLocaleDateString('sv-SE'))

    // Change asOf to 2024-03-01 -> DS due 29/02/2024 (overdue 1), HS due 25/02/2024 (overdue 5)
    await setInputValue(dateInput, '2024-03-01')
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('2 hồ sơ quá hạn, 0 hồ sơ sắp đến hạn')

    // Change asOf to 2024-02-26 -> HS overdue 1, DS soon (3 days left)
    await setInputValue(dateInput, '2024-02-26')
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('1 hồ sơ quá hạn, 1 hồ sơ sắp đến hạn')

    // Filter by case type DS, then click "Bỏ lọc" — asOf must stay 2024-02-26
    const dsCheckbox = Array.from(container.querySelectorAll('details.pick label')).find(
      (l) => l.textContent?.trim() === 'DS',
    )?.querySelector('input') as HTMLInputElement
    await act(async () => {
      dsCheckbox.click()
    })
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('0 hồ sơ quá hạn, 1 hồ sơ sắp đến hạn')
    await act(async () => {
      getButton(container, 'Bỏ lọc').click()
    })
    expect(dateInput.value).toBe('2024-02-26')
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('1 hồ sơ quá hạn, 1 hồ sơ sắp đến hạn')

    // Deadline issue row is clickable by Enter and opens CellEditor on Số thụ lý
    const issueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    expect(issueRow.textContent).toContain('Còn 3 ngày đến hạn (29/02/2024)')
    await act(async () => {
      issueRow.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    expect(dialog.open).toBe(true)
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('1/2024 ngày 31/01/2024')
    await act(async () => {
      dialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })

    // Clearing the date resets to today
    await setInputValue(dateInput, '')
    expect(dateInput.value).toBe(new Date().toLocaleDateString('sv-SE'))
  })

  it('U3: exports summary Word report without asOf, shows busy/error states, and manages beforeunload', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await selectFiles(convertInput, [new File(['x'], 'tong-hop.docx')])

    // Only one primary button in the report export bar
    const wordBtn = getButton(container, 'Tải báo cáo Word')
    const excelBtn = getButton(container, 'Tải Excel')
    expect(excelBtn.classList.contains('primary')).toBe(true)
    expect(wordBtn.classList.contains('primary')).toBe(false)
    expect(excelBtn.nextElementSibling?.contains(wordBtn)).toBe(true)

    // No unsaved edits yet -> beforeunload is not prevented
    const fireBeforeUnload = () => {
      const ev = new Event('beforeunload', { cancelable: true })
      window.dispatchEvent(ev)
      return ev.defaultPrevented
    }
    expect(fireBeforeUnload()).toBe(false)

    // Edit a cell -> beforeunload warns
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell.click()
    })
    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '09/2026/TLST-HS')
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)

    // Word export failure shows error and keeps beforeunload active
    mocks.reportToDocx.mockRejectedValueOnce(new Error('Lỗi xuất báo cáo Word'))
    await act(async () => {
      wordBtn.click()
    })
    expect(container.querySelector('.report-export-bar [role="alert"]')?.textContent).toContain('Lỗi xuất báo cáo Word')
    expect(fireBeforeUnload()).toBe(true)

    // Retry Word export -> shows busy state, does not pass asOf, clears beforeunload on success
    let finishDocx!: (blob: Blob) => void
    mocks.reportToDocx.mockImplementationOnce(() => new Promise((resolve) => { finishDocx = resolve }))
    await act(async () => {
      wordBtn.click()
    })
    expect(getButton(container, 'Đang tạo báo cáo Word…').disabled).toBe(true)
    expect(mocks.reportToDocx).toHaveBeenLastCalledWith('tong-hop', expect.any(Array))
    expect(mocks.reportToDocx.mock.lastCall).toHaveLength(2)

    const blob = new Blob(['word'])
    await act(async () => {
      finishDocx(blob)
    })
    expect(mocks.download).toHaveBeenCalledWith(blob, 'tong-hop.docx')
    expect(getButton(container, 'Tải báo cáo Word').disabled).toBe(false)
    expect(fireBeforeUnload()).toBe(false)

    // Edit again and clear all -> removes beforeunload
    const cell2 = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell2.click()
    })
    const dialog2 = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog2.querySelector('textarea') as HTMLTextAreaElement, '10/2026/TLST-HS')
    await act(async () => {
      getButton(dialog2, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(fireBeforeUnload()).toBe(false)

    // Edit again and unmount -> removes beforeunload
    const input3 = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('11/2026/TLST-HS'))
    await selectFiles(input3, [new File(['x'], 'unmount.docx')])
    const cell3 = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell3.click()
    })
    const dialog3 = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog3.querySelector('textarea') as HTMLTextAreaElement, '12/2026/TLST-HS')
    await act(async () => {
      getButton(dialog3, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)
    act(() => {
      root.unmount()
    })
    expect(fireBeforeUnload()).toBe(false)
    root = createRoot(container)
  })
})
