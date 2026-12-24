import { IMAGE_EXTS } from './image/decodeImage'
import type { CollectedFile } from './search/searchFiles'

export type FileKind = 'word' | 'excel' | 'pdf' | 'image'
export type TaskId = 'convert' | 'format' | 'toPdf' | 'documents' | 'pages' | 'searchable' | 'lists' | 'periods' | 'search' | 'images'

export const HOME_EXTS = ['docx', 'xlsx', 'pdf', ...IMAGE_EXTS]

export function kindOf(name: string): FileKind {
  const ext = name.toLowerCase().split('.').pop() ?? ''
  return ext === 'docx' ? 'word' : ext === 'xlsx' ? 'excel' : ext === 'pdf' ? 'pdf' : 'image'
}

interface Task {
  id: TaskId
  accept: FileKind[]
  max?: number
  label: (kinds: Set<FileKind>) => string
  detail: (kinds: Set<FileKind>) => string
  icon: string // path data on a 24 px grid
}

const onlyExcel = (kinds: Set<FileKind>) => kinds.size === 1 && kinds.has('excel')
const COMPARE_ICON = 'M4 5h6v14H4zM14 5h6v14h-6M6 9h2M6 12h2M16 9h2M16 12h2'
const PAGE_ICON = 'M6 3h8l4 4v14H6zM14 3v4h4'

const TASKS: Task[] = [
  {
    id: 'convert', accept: ['word', 'excel', 'pdf'],
    label: (k) => (onlyExcel(k) ? 'Lọc, gộp, thống kê' : 'Chuyển sang Excel'),
    detail: (k) => (onlyExcel(k) ? 'Kiểm tra dữ liệu, sửa rồi tải lại' : 'Lấy bảng, gộp file, kiểm tra và thống kê'),
    icon: 'M4 5h16v14H4zM4 10h16M4 14.5h16M10 5v14',
  },
  {
    id: 'format', accept: ['word'], max: 1,
    label: () => 'Chỉnh định dạng Word',
    detail: () => 'Font, cỡ chữ, lề, giãn dòng theo Nghị định 30',
    icon: 'M4 5h16M4 9.5h10M4 14h16M4 18.5h10',
  },
  {
    id: 'toPdf', accept: ['word', 'excel'], max: 1,
    label: () => 'Chuyển sang PDF',
    detail: (k) => (k.has('excel') ? 'Xem trước rồi lưu PDF hoặc Word' : 'Xem trước rồi lưu PDF'),
    icon: `${PAGE_ICON}M9 12h6M9 16h6`,
  },
  {
    id: 'documents', accept: ['word', 'pdf'],
    label: (k) => (k.has('pdf') ? 'Chuyển sang Word, Markdown' : 'Chuyển sang Markdown'),
    detail: () => 'Giữ đoạn văn và bảng, kể cả bản scan',
    icon: `${PAGE_ICON}M9 11l1.2 6 1.8-4 1.8 4 1.2-6`,
  },
  {
    id: 'pages', accept: ['pdf'],
    label: () => 'Tách, gộp, xoay trang',
    detail: () => 'Sắp xếp trang rồi tải PDF mới',
    icon: 'M4 4h9v12H4zM11 8h9v12h-9z',
  },
  {
    id: 'searchable', accept: ['pdf'], max: 1,
    label: () => 'Tìm được chữ trong PDF scan',
    detail: () => 'Bấm Ctrl+F và chép chữ được',
    icon: `${PAGE_ICON}M14 13.5a2.5 2.5 0 1 1-5 0 2.5 2.5 0 0 1 5 0M13.4 15.4L15.5 17.5`,
  },
  {
    id: 'lists', accept: ['word', 'excel', 'pdf'], max: 2,
    label: () => 'So sánh hai danh sách',
    detail: () => 'Ai khớp, ai thiếu, ai trùng',
    icon: COMPARE_ICON,
  },
  {
    id: 'periods', accept: ['word', 'excel', 'pdf'], max: 2,
    label: () => 'So sánh hai kỳ báo cáo',
    detail: () => 'Hồ sơ mới, đã hết, đổi thẩm phán',
    icon: COMPARE_ICON,
  },
  {
    id: 'search', accept: ['word', 'excel', 'pdf'],
    label: () => 'Tìm hồ sơ',
    detail: () => 'Tìm tên, số thụ lý trong các file này',
    icon: 'M16.5 10.5a6 6 0 1 1-12 0 6 6 0 0 1 12 0M15 15l5 5',
  },
  {
    id: 'images', accept: ['image'],
    label: () => 'Đọc ảnh chụp',
    detail: () => 'Lấy chữ, lấy bảng hoặc ghép thành PDF',
    icon: 'M4 8h4l1.5-2.5h5L16 8h4v11H4zM15 13a3 3 0 1 1-6 0 3 3 0 0 1 6 0',
  },
]

export interface TaskChoice {
  id: TaskId
  label: string
  detail: string
  icon: string
  files: CollectedFile[] // only the files this task can read
  tooMany?: number // the most files it takes, when there are more
}

/** What can be done with these files, most common first. */
export function tasksFor(files: CollectedFile[]): TaskChoice[] {
  return TASKS.flatMap((t) => {
    const usable = files.filter((f) => t.accept.includes(kindOf(f.file.name)))
    if (!usable.length) return []
    const kinds = new Set(usable.map((f) => kindOf(f.file.name)))
    const tooMany = t.max && usable.length > t.max ? t.max : undefined
    return [{ id: t.id, label: t.label(kinds), detail: t.detail(kinds), icon: t.icon, files: usable, tooMany }]
  })
}

const KIND_NAMES: Record<FileKind, string> = { word: 'file Word', excel: 'file Excel', pdf: 'file PDF', image: 'ảnh' }

/** "2 file Word, 1 ảnh" */
export function describeFiles(files: CollectedFile[]): string {
  return (Object.keys(KIND_NAMES) as FileKind[])
    .map((k) => ({ k, n: files.filter((f) => kindOf(f.file.name) === k).length }))
    .filter(({ n }) => n)
    .map(({ k, n }) => `${n} ${KIND_NAMES[k]}`)
    .join(', ')
}
