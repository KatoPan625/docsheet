// @vitest-environment happy-dom
import { expect, it } from 'vitest'
import { reportInfo } from '../docx/parseDocx'
import { groupFiles } from '../merge/merge'
import { badDates, buildReport, type View } from './report'
import { caseTypeCode, detectRoles } from './template'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const para = (t: string) => `<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:body></w:document>`

it('reads judge and unit from the report header line', () => {
  expect(reportInfo(para('Họ và tên Thẩm phán: Nguyễn Văn Mẫu        Đơn vị (1): Tòa án nhân dân Khu vực 1'))).toEqual({
    judge: 'Nguyễn Văn Mẫu',
    unit: 'Tòa án nhân dân Khu vực 1',
  })
  expect(reportInfo(para('Họ và tên Thẩm phán: Trần Thị Thử. Đơn vị (1): TAND KV1 – Tỉnh A.'))).toEqual({
    judge: 'Trần Thị Thử',
    unit: 'TAND KV1 – Tỉnh A',
  })
  expect(reportInfo(para('Họ và tên Thẩm phán: LÊ VĂN HOA'))).toEqual({ judge: 'Lê Văn Hoa', unit: undefined })
  expect(reportInfo(para('Không có dòng này'))).toEqual({})
})

it('detects role columns over a 2-line header and normalises case types', () => {
  expect(detectRoles([['STT', 'Số\nngày thụ lý', 'Loại án (2)', 'Tên vụ, việc', 'THẨM PHÁN']])).toEqual({ caseNo: 1, caseType: 2, judge: 4 })
  expect(detectRoles([['STT', 'Tên']])).toEqual({ caseNo: -1, caseType: -1, judge: -1 })
  expect(['Dân sự', 'DS', 'KDTM', 'Hôn nhân gia đình', 'XYZ'].map((v) => caseTypeCode(v))).toEqual(['DS', 'DS', 'KDTM', 'HNGĐ', 'XYZ'])
})

it('flags impossible dates only', () => {
  expect(badDates('ngày 16/4/2026, 29/02/2024')).toEqual([])
  expect(badDates('ngày 31/02/2026 và 15/13/2026, 01/01/1900')).toEqual(['31/02/2026', '15/13/2026', '01/01/1900'])
})

const H = ['STT', 'Số, ngày thụ lý', 'Loại án', 'Tên vụ', 'THẨM PHÁN']
const NO_B = '12/2025/TLST-DS\nngày 01/02/2025'
const { groups } = groupFiles([
  {
    name: 'A.docx',
    info: { judge: 'Trần An', unit: 'KV1' },
    sections: [
      {
        title: '1. Giải quyết',
        tables: [[H, ['1', '12/2025/TLST-DS ngày 01/02/2025', 'DS', 'a', 'Trần An'], ['2', '', 'HS', 'b', '']]],
      },
      { title: '2. Tạm đình chỉ', tables: [[H, ['1', '5/2020/TLST-DS ngày 31/02/2020', 'Dân sự', 'c', 'Trần An']]] },
    ],
  },
  {
    name: 'B.docx',
    info: { judge: 'Lê Bình', unit: 'KV2' },
    sections: [{ title: '1. Giải quyết', tables: [[H, ['1', NO_B, 'KDTM', 'd', 'Lê Bình']]] }],
  },
])
const view: View = { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: true }

it('builds section sheets + statistics and flags problems', () => {
  const r = buildReport(groups, view)
  expect(r.sheets.map((s) => s.name)).toEqual(['1. Giải quyết', '2. Tạm đình chỉ', 'Thống kê'])
  expect(r.total).toBe(4)
  // title, blank, header, 3 rows; info columns appended
  expect(r.sheets[0].rows[2]).toEqual([...H, 'Thẩm phán (theo báo cáo)', 'Đơn vị'])
  expect(r.sheets[0].rows[5]).toEqual(['3', NO_B, 'KDTM', 'd', 'Lê Bình', 'Lê Bình', 'KV2'])
  const msgs = r.issues.map((i) => `${i.sheet}|${i.stt}|${i.level}|${i.msg.split(':')[0]}`)
  expect(msgs).toContain('1. Giải quyết|2|error|Thiếu số, ngày thụ lý')
  expect(msgs).toContain('1. Giải quyết|2|warn|Ô thẩm phán trống (theo báo cáo')
  expect(msgs).toContain('2. Tạm đình chỉ|1|error|Ngày không hợp lệ')
  expect(msgs.filter((m) => m.includes('Trùng'))).toHaveLength(2) // same case in A and B
  const stats = r.sheets[2].rows
  expect(stats).toContainEqual(['Trần An', '2', '1', '3'])
  expect(stats).toContainEqual(['Lê Bình', '1', '0', '1'])
  expect(stats).toContainEqual(['DS', '1', '1', '2']) // "Dân sự" counted as DS
  expect(stats.filter((s) => s[0] === 'Tổng cộng')[0]).toEqual(['Tổng cộng', '3', '1', '4'])
})

it('filters and sorts before numbering', () => {
  const r = buildReport(groups, { ...view, judges: ['Lê Bình'] })
  expect(r.shown).toBe(1)
  expect(r.sheets[0].rows.slice(3)).toEqual([['1', NO_B, 'KDTM', 'd', 'Lê Bình', 'Lê Bình', 'KV2']])
  const byType = buildReport(groups, { ...view, sort: 'type', infoCols: false })
  expect(byType.sheets[0].rows.slice(3).map((x) => x[2])).toEqual(['DS', 'HS', 'KDTM'])
  expect(byType.sheets[0].rows.slice(3).map((x) => x[0])).toEqual(['1', '2', '3'])
  expect(r.options.years).toEqual(['2020', '2025', '(trống)'])
})

it('report signed by several judges: statistics use each row judge cell', () => {
  const { groups: g2 } = groupFiles([
    {
      name: 'C.docx',
      info: { judge: 'Ngô Minh Khang; Phan Thị Bích' },
      sections: [{ title: 'M', tables: [[H, ['1', '1/2025/TLST', 'DS', 'x', 'Ngô Minh Khang'], ['2', '2/2025/TLST', 'DS', 'y', 'Phan Thị Bích']]] }],
    },
  ])
  expect(buildReport(g2, view).options.judges).toEqual(['Ngô Minh Khang', 'Phan Thị Bích'])
})
