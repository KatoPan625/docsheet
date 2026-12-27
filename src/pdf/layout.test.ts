import { describe, expect, it } from 'vitest'
import { parsePdfLayout, repairRowNumbers, type HLine, type PageLayout, type TextBox, type VLine } from './layout'

function makeGrid(xs: number[], ys: number[]): { hLines: HLine[]; vLines: VLine[] } {
  const x0 = xs[0]
  const x1 = xs[xs.length - 1]
  const y0 = ys[0]
  const y1 = ys[ys.length - 1]
  return {
    hLines: ys.map((y) => ({ y, x1: x0, x2: x1 })),
    vLines: xs.map((x) => ({ x, y1: y0, y2: y1 })),
  }
}

const box = (str: string, x: number, y: number, bold = false, w = Math.max(8, str.length * 5), h = 10): TextBox => ({
  str,
  x,
  y,
  w,
  h,
  bold,
})

describe('parsePdfLayout', () => {
  it('extracts two bordered tables under roman headings', () => {
    const g1 = makeGrid([50, 150, 300], [100, 125, 150])
    const g2 = makeGrid([50, 150, 300], [210, 235, 260])
    const page: PageLayout = {
      width: 595,
      height: 842,
      hLines: [...g1.hLines, ...g2.hLines],
      vLines: [...g1.vLines, ...g2.vLines],
      items: [
        box('Họ và tên Thẩm phán: NGUYỄN VĂN AN   Đơn vị (1): TAND KV1.', 50, 40),
        box('I. Hình sự', 50, 75, true),
        box('STT', 60, 108, true),
        box('Vụ án', 160, 108, true),
        box('1', 60, 133),
        box('Vụ A', 160, 133),
        box('II. Hành chính', 50, 185, true),
        box('STT', 60, 218, true),
        box('Vụ án', 160, 218, true),
        box('1', 60, 243),
        box('Vụ B', 160, 243),
      ],
    }

    const res = parsePdfLayout([page], 'bao-cao.pdf')
    expect(res.info).toEqual({ judge: 'Nguyễn Văn An', unit: 'TAND KV1' })
    expect(res.sections.map((s) => s.title)).toEqual(['I. Hình sự', 'II. Hành chính'])
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Vụ án'],
      ['1', 'Vụ A'],
    ])
    expect(res.sections[1].tables[0]).toEqual([
      ['STT', 'Vụ án'],
      ['1', 'Vụ B'],
    ])
  })

  it('splits a large table at merged section rows ("I. HÌNH SỰ") and repeats header', () => {
    // 3 columns: [50, 100, 220, 360], 6 rows: [80, 105, 130, 155, 180, 205]
    // Row 1 (y 105..130) and Row 3 (y 155..180) are full-width merged section rows (no inner vertical borders).
    const ys = [80, 105, 130, 155, 180, 205]
    const hLines: HLine[] = ys.map((y) => ({ y, x1: 50, x2: 360 }))
    const vLines: VLine[] = [
      { x: 50, y1: 80, y2: 205 },
      { x: 360, y1: 80, y2: 205 },
      // inner verticals only on rows 0, 2, 4
      ...[100, 220].flatMap((x) => [
        { x, y1: 80, y2: 105 },
        { x, y1: 130, y2: 155 },
        { x, y1: 180, y2: 205 },
      ]),
    ]

    const page: PageLayout = {
      width: 595,
      height: 842,
      hLines,
      vLines,
      items: [
        box('STT', 60, 88, true),
        box('Họ tên', 110, 88, true),
        box('Ghi chú', 230, 88, true),
        box('I. HÌNH SỰ', 60, 113, true),
        box('1', 60, 138),
        box('An', 110, 138),
        box('x', 230, 138),
        box('II. HÀNH CHÍNH', 60, 163, true),
        box('1', 60, 188),
        box('Bình', 110, 188),
        box('y', 230, 188),
      ],
    }

    const res = parsePdfLayout([page])
    expect(res.sections.map((s) => s.title)).toEqual(['I. HÌNH SỰ', 'II. HÀNH CHÍNH'])
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Họ tên', 'Ghi chú'],
      ['1', 'An', 'x'],
    ])
    expect(res.sections[1].tables[0]).toEqual([
      ['STT', 'Họ tên', 'Ghi chú'],
      ['1', 'Bình', 'y'],
    ])
  })

  it('joins a table spanning across page 1 and page 2 (with or without repeated header)', () => {
    const g1 = makeGrid([50, 100, 260], [100, 125, 150])
    const g2 = makeGrid([50, 100, 260], [60, 85, 110])

    const p1: PageLayout = {
      width: 595,
      height: 842,
      ...g1,
      items: [
        box('I. Dân sự', 50, 75, true),
        box('STT', 60, 108, true),
        box('Tên vụ', 110, 108, true),
        box('1', 60, 133),
        box('Vụ 1', 110, 133),
      ],
    }
    const p2: PageLayout = {
      width: 595,
      height: 842,
      ...g2,
      items: [
        // repeated header on page 2 + row 2
        box('STT', 60, 68, true),
        box('Tên vụ', 110, 68, true),
        box('2', 60, 93),
        box('Vụ 2', 110, 93),
      ],
    }

    const res = parsePdfLayout([p1, p2])
    expect(res.sections).toHaveLength(1)
    expect(res.sections[0].tables).toHaveLength(1)
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Tên vụ'],
      ['1', 'Vụ 1'],
      ['2', 'Vụ 2'],
    ])
  })

  it('copies vertically merged cells down in data rows and keeps "" in 2-row merged headers', () => {
    // 3 columns, 4 rows:
    // Row 0..1: header; col 2 merged vertically across row 0..1
    // Row 2..3: data; col 2 merged vertically across row 2..3
    const hLines: HLine[] = [
      { y: 80, x1: 50, x2: 320 },
      { y: 105, x1: 50, x2: 220 }, // missing horizontal border in col 2 (x: 220..320)
      { y: 130, x1: 50, x2: 320 },
      { y: 155, x1: 50, x2: 220 }, // missing horizontal border in col 2 (x: 220..320)
      { y: 180, x1: 50, x2: 320 },
    ]
    const vLines: VLine[] = [50, 100, 220, 320].map((x) => ({ x, y1: 80, y2: 180 }))

    const page: PageLayout = {
      width: 595,
      height: 842,
      hLines,
      vLines,
      items: [
        box('STT', 60, 88, true),
        box('Họ tên', 110, 88, true),
        box('THẨM PHÁN', 230, 100, true),
        box('Chi tiết', 110, 113, true),
        box('1', 60, 138),
        box('Nguyễn A', 110, 138),
        box('Thẩm phán X', 230, 150),
        box('2', 60, 163),
        box('Trần B', 110, 163),
      ],
    }

    const res = parsePdfLayout([page])
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Họ tên', 'THẨM PHÁN'],
      ['', 'Chi tiết', ''],
      ['1', 'Nguyễn A', 'Thẩm phán X'],
      ['2', 'Trần B', 'Thẩm phán X'],
    ])
  })

  it('drops repeated headers/footers and page numbers', () => {
    const g1 = makeGrid([50, 150, 300], [120, 145, 170])
    const g2 = makeGrid([50, 150, 300], [120, 145, 170])

    const p1: PageLayout = {
      width: 595,
      height: 842,
      ...g1,
      items: [
        box('BÁO CÁO ĐỊNH KỲ', 200, 30),
        box('1. Danh sách chính', 50, 95, true),
        box('STT', 60, 128, true),
        box('Tên', 160, 128, true),
        box('1', 60, 153),
        box('An', 160, 153),
        box('1', 290, 800),
      ],
    }
    const p2: PageLayout = {
      width: 595,
      height: 842,
      ...g2,
      items: [
        box('BÁO CÁO ĐỊNH KỲ', 200, 30),
        box('2. Danh sách phụ', 50, 95, true),
        box('STT', 60, 128, true),
        box('Tên', 160, 128, true),
        box('1', 60, 153),
        box('Bình', 160, 153),
        box('Trang 2/2', 280, 800),
      ],
    }

    const res = parsePdfLayout([p1, p2])
    expect(res.sections.map((s) => s.title)).toEqual(['1. Danh sách chính', '2. Danh sách phụ'])
  })

  it('merges double borders within tolerance without creating empty columns', () => {
    // Double border on x=100 (99.2 and 100.8) and y=125 (124.3 and 125.7)
    const page: PageLayout = {
      width: 595,
      height: 842,
      hLines: [
        { y: 100, x1: 50, x2: 260 },
        { y: 124.3, x1: 50, x2: 260 },
        { y: 125.7, x1: 50, x2: 260 },
        { y: 150, x1: 50, x2: 260 },
      ],
      vLines: [
        { x: 50, y1: 100, y2: 150 },
        { x: 99.2, y1: 100, y2: 150 },
        { x: 100.8, y1: 100, y2: 150 },
        { x: 260, y1: 100, y2: 150 },
      ],
      items: [
        box('I. Kiểm tra', 50, 75, true),
        box('STT', 60, 108, true),
        box('Nội dung', 110, 108, true),
        box('1', 60, 133),
        box('OK', 110, 133),
      ],
    }

    const res = parsePdfLayout([page])
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Nội dung'],
      ['1', 'OK'],
    ])
  })

  it('throws scan error when PDF has no text items', () => {
    const emptyPage: PageLayout = { width: 595, height: 842, items: [], hLines: [], vLines: [] }
    expect(() => parsePdfLayout([emptyPage], 'scan.pdf')).toThrow('scan.pdf: PDF dạng ảnh scan, chưa hỗ trợ (cần OCR)')
  })

  it('throws clear error when PDF has text but no bordered tables', () => {
    const textOnly: PageLayout = {
      width: 595,
      height: 842,
      items: [box('Văn bản không có bảng kẻ khung', 50, 100)],
      hLines: [],
      vLines: [],
    }
    expect(() => parsePdfLayout([textOnly], 'notable.pdf')).toThrow('Không tìm thấy bảng có kẻ khung trong PDF')
  })

  it('rejoins wrapped uppercase case codes without merging dates or lowercase hyphens', () => {
    const g = makeGrid([50, 135, 350], [100, 125, 190])
    const page: PageLayout = {
      width: 595,
      height: 842,
      ...g,
      items: [
        box('I. Dân sự', 50, 75, true),
        box('Số thụ lý', 56, 108, true),
        box('Ghi chú', 145, 108, true),
        box('512/2019/TLS', 56, 132, false, 68),
        box('T-DS', 56, 146, false, 20),
        box('17/11/2026', 56, 160, false, 45),
        box('Xét xử', 56, 174, false, 30),
        box('xây dựng-', 145, 132, false, 45),
        box('dịch vụ', 145, 146, false, 35),
      ],
    }

    const res = parsePdfLayout([page])
    expect(res.sections[0].tables[0][1]).toEqual([
      '512/2019/TLST-DS\n17/11/2026\nXét xử',
      'xây dựng-\ndịch vụ',
    ])
  })

  it('rejoins a year or an amount that a narrow cell cuts, but not a number on the next line', () => {
    const cell = (first: string, second: string) => {
      const items = [box('I. Dân sự', 50, 75, true), box('Số thụ lý', 56, 108, true), box('Ghi chú', 145, 108, true),
        box(first, 56, 132, false, 74), box(second, 56, 146, false, 6), box('Mẫu', 145, 132, false, 45)]
      return parsePdfLayout([{ width: 595, height: 842, ...makeGrid([50, 135, 350], [100, 125, 190]), items }]).sections[0].tables[0][1][0]
    }
    expect(cell('9045 10/10/202', '6')).toBe('9045 10/10/2026')
    expect(cell('9045 10/10/2026', '6')).toBe('9045 10/10/2026 6')
    expect(cell('Ngày 12/3/20', '26/4/21')).toBe('Ngày 12/3/20 26/4/21')
    expect(cell('120.000.00', '0')).toBe('120.000.000')
    expect(cell('120.000.000', '5')).toBe('120.000.000 5')
    expect(cell('ngày 30.9', '26')).toBe('ngày 30.9 26')
  })

  it('joins 3 auto-wrapped lines in a narrow cell while keeping 1 real paragraph break', () => {
    const g = makeGrid([50, 150, 230], [100, 125, 195])
    const page: PageLayout = {
      width: 595,
      height: 842,
      ...g,
      items: [
        box('I. Dân sự', 50, 75, true),
        box('Thẩm phán', 56, 108, true),
        box('Mã số', 156, 108, true),
        box('Nguyễn Thị Minh', 56, 132, false, 84),
        box('Hoài thẩm phán', 56, 146, false, 84),
        box('TAND', 56, 160, false, 26),
        box('Ghi chú thêm', 56, 174, false, 64),
        box('123/TLST-', 156, 132, false, 66),
        box('DS', 156, 146, false, 16),
      ],
    }

    const res = parsePdfLayout([page])
    expect(res.sections[0].tables[0][1]).toEqual([
      'Nguyễn Thị Minh Hoài thẩm phán TAND\nGhi chú thêm',
      '123/TLST-DS',
    ])
  })

  it('merges a row split across a repeated-header page break while keeping new rows without STT separate', () => {
    const g1 = makeGrid([50, 90, 180, 240, 380, 450], [80, 105, 130])
    const g2 = makeGrid([50, 90, 180, 240, 380, 450], [60, 85, 110, 135])

    const p1: PageLayout = {
      width: 595,
      height: 842,
      ...g1,
      items: [
        box('I. Dân sự', 50, 55, true),
        box('STT', 55, 88, true),
        box('Số TL', 95, 88, true),
        box('Loại', 185, 88, true),
        box('Nội dung', 245, 88, true),
        box('Thẩm phán', 385, 88, true),
        box('1', 55, 113),
        box('10/2025/TLST-DS', 95, 113),
        { ...box('DS', 185, 113), conf: 0 },
        { ...box('Phần đầu', 245, 113), conf: 92 },
        box('An', 385, 113),
      ],
    }
    const p2: PageLayout = {
      width: 595,
      height: 842,
      ...g2,
      items: [
        box('STT', 55, 68, true),
        box('Số TL', 95, 68, true),
        box('Loại', 185, 68, true),
        box('Nội dung', 245, 68, true),
        box('Thẩm phán', 385, 68, true),
        // Continuation of row 1 split across page break
        { ...box('phần đuôi', 245, 93), conf: 68 },
        // Separate new row that happens to have blank STT
        box('11/2025/TLST-DS', 95, 118),
        box('DS', 185, 118),
        box('Vụ mới', 245, 118),
        box('An', 385, 118),
      ],
    }

    const res = parsePdfLayout([p1, p2])
    expect(res.sections[0].tables[0]).toEqual([
      ['STT', 'Số TL', 'Loại', 'Nội dung', 'Thẩm phán'],
      ['1', '10/2025/TLST-DS', 'DS', 'Phần đầu\nphần đuôi', 'An'],
      ['', '11/2025/TLST-DS', 'DS', 'Vụ mới', 'An'],
    ])
    const scores = res.sections[0].confs![0]
    expect(scores[2][0]).toStrictEqual({ src: [{ page: 1, x: 50, y: 110, w: 40, h: 25 }] })
    expect(scores[1][2]).toStrictEqual({
      conf: 0,
      src: [
        { page: 0, x: 180, y: 105, w: 60, h: 25 },
        { page: 1, x: 180, y: 85, w: 60, h: 25 },
      ],
    })
    expect(scores[1][3]).toEqual({
      conf: 68,
      src: [
        { page: 0, x: 240, y: 105, w: 140, h: 25 },
        { page: 1, x: 240, y: 85, w: 140, h: 25 },
      ],
    })

    const missingStart = { ...p1, items: p1.items.filter((b) => b.str !== 'Phần đầu') }
    const merged = parsePdfLayout([missingStart, p2]).sections[0].confs![0][1][3]
    expect(merged).toStrictEqual({ conf: 68, src: scores[1][3]!.src })

    const textPage = { ...p2, items: p2.items.map((b) => ({ ...b, conf: undefined })) }
    expect(parsePdfLayout([textPage]).sections[0].confs![0][2][0]).toBeUndefined()
  })
})

describe('parsePdfLayout on OCR pages', () => {
  const ocr = (str: string, x: number, y: number, conf = 90): TextBox => ({ ...box(str, x, y), conf })

  it('restores misread row numbers right below a judge name', () => {
    const c = { conf: 90, src: [] }
    const rows = [['STT', 'Số', 'Loại'], ['Thẩm phán A', '', ''], ['l', '11/2026', 'DS'], ['2', '12/2026', 'DS'], ['Thẩm phán B', '', ''], ['s', '13/2026', 'DS'], ['4', '14/2026', 'DS'], ['5', '15/2026', 'DS']]
    repairRowNumbers([{ rows, confs: rows.map((r) => r.map(() => c)), headerCount: 1 }])
    expect(rows.map((r) => r[0])).toEqual(['STT', 'Thẩm phán A', 'l', '2', 'Thẩm phán B', '3', '4', '5'])
  })

  it('finds numbered headings without bold or dot, skips specks and joins a table whose header OCR reads differently', () => {
    const g1 = makeGrid([50, 150, 300], [100, 125, 150])
    const g2 = makeGrid([50, 150, 300], [40, 65, 90])
    const g3 = makeGrid([50, 150, 300], [150, 175, 200])
    const p1: PageLayout = {
      width: 595,
      height: 842,
      ...g1,
      items: [
        ocr('mm', 25, 75, 10),
        ocr('1', 50, 75, 40),
        ocr('Danh', 60, 75),
        ocr('sách', 90, 75),
        ocr('A', 120, 75),
        ocr('STT', 60, 108),
        ocr('Họ tên', 160, 108),
        ocr('1', 60, 133),
        ocr('Vụ A', 160, 133),
      ],
    }
    const p2: PageLayout = {
      width: 595,
      height: 842,
      hLines: [...g2.hLines, ...g3.hLines],
      vLines: [...g2.vLines, ...g3.vLines],
      items: [
        ocr('S TT', 60, 48),
        ocr('Ho tèn', 160, 48),
        ocr('2', 60, 73),
        ocr('Vụ B', 160, 73),
        ocr('2.', 50, 125),
        ocr('Danh', 64, 125),
        ocr('sách', 90, 125),
        ocr('B', 120, 125),
        ocr('STT', 60, 158),
        ocr('Họ tên', 160, 158),
        ocr('1', 60, 183),
        ocr('Vụ C', 160, 183),
      ],
    }

    const res = parsePdfLayout([p1, p2])
    expect(res.sections.map((s) => s.title)).toEqual(['1. Danh sách A', '2. Danh sách B'])
    expect(res.sections[0].tables).toHaveLength(1)
    expect(res.sections[0].tables[0].map((r) => r[1])).toEqual(['Họ tên', 'Vụ A', 'Vụ B'])
    expect(res.sections[1].tables[0].map((r) => r[1])).toEqual(['Họ tên', 'Vụ C'])
  })
})
