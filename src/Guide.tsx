import type { ReactNode } from 'react'

interface Row {
  want: string
  files: string
  steps: ReactNode[]
}

const JOBS: Row[] = [
  {
    want: 'Chuyển danh sách sang Excel, gộp nhiều file',
    files: 'Word, PDF, Excel',
    steps: ['Thả tất cả file cùng lúc', <>Bấm <b>Chuyển sang Excel</b></>, <>Xem lại, bấm <b>Tải Excel</b></>],
  },
  {
    want: 'Soát bản scan',
    files: 'PDF scan',
    steps: [<>Bấm <b>Chuyển sang Excel</b>, đợi đọc chữ xong</>, <>Mở <b>Kiểm tra dữ liệu</b></>, 'Bấm từng dòng, so với ảnh gốc rồi sửa'],
  },
  {
    want: 'Chỉnh định dạng Word theo Nghị định 30',
    files: 'Một hoặc nhiều file Word',
    steps: [<>Bấm <b>Chỉnh định dạng Word</b></>, 'Xem lại bản đã chỉnh', <>Bấm <b>Tải Word</b>, hoặc <b>Tải tất cả (.zip)</b> khi thả nhiều file</>],
  },
  {
    want: 'Chuyển sang PDF',
    files: 'Một file Word hoặc Excel',
    steps: [<>Bấm <b>Chuyển sang PDF</b></>, <>Bấm <b>Lưu thành PDF</b></>],
  },
  {
    want: 'Chuyển PDF sang Word để sửa',
    files: 'PDF, kể cả bản scan',
    steps: [<>Bấm <b>Chuyển sang Word, Markdown</b></>, <>Bấm <b>PDF sang Word</b></>],
  },
  {
    want: 'Tách, gộp, xoay trang PDF',
    files: 'Một hay nhiều PDF',
    steps: [<>Bấm <b>Tách, gộp, xoay trang</b></>, 'Sắp xếp hoặc chọn trang', <>Bấm <b>Tải PDF</b> hoặc <b>Tách trang đã chọn</b></>],
  },
  {
    want: 'Tìm ai thiếu, ai trùng giữa hai danh sách',
    files: 'Hai file',
    steps: [<>Bấm <b>So sánh hai danh sách</b></>, 'Chọn cột khóa, ví dụ Họ tên', <>Bấm <b>So sánh</b></>],
  },
  {
    want: 'Xem hồ sơ mới, hồ sơ đã hết so với kỳ trước',
    files: 'File kỳ trước và kỳ sau',
    steps: [<>Bấm <b>So sánh hai kỳ báo cáo</b></>, <>Ngược kỳ thì bấm <b>Đổi chỗ hai kỳ</b></>],
  },
  {
    want: 'Tìm một người trong nhiều file',
    files: 'Cả thư mục',
    steps: [<>Bấm <b>Chọn thư mục</b></>, <>Bấm <b>Tìm hồ sơ</b></>, 'Gõ tên hoặc số thụ lý'],
  },
  {
    want: 'Đọc chữ, lấy bảng trong ảnh chụp',
    files: 'Ảnh JPG, PNG, WebP, BMP',
    steps: [<>Bấm <b>Đọc ảnh chụp</b></>, <>Bấm <b>Đọc chữ</b> hoặc <b>Lấy bảng ra Excel</b></>],
  },
]

const PROBLEMS: Row[] = [
  { want: 'Không thấy việc cần làm', files: 'File .doc, .xls cũ', steps: ['Mở bằng Word hoặc Excel, lưu thành .docx hoặc .xlsx rồi thả lại'] },
  { want: 'Đọc sai dấu, sai số', files: 'Bản scan, ảnh', steps: ['Soát lại số thụ lý, ngày tháng và tên trước khi dùng', 'Nên scan 300 dpi, đặt giấy thẳng'] },
  { want: 'Không mở được file', files: 'PDF có mật khẩu', steps: ['Gỡ mật khẩu bằng phần mềm đọc PDF rồi thả lại'] },
]

const rows = (list: Row[]) =>
  list.map(({ want, files, steps }) => (
    <tr key={want}>
      <th scope="row">{want}</th>
      <td>{files}</td>
      <td>
        {steps.length > 1 ? <ol>{steps.map((step, i) => <li key={i}>{step}</li>)}</ol> : steps[0]}
      </td>
    </tr>
  ))

/** One table for first-time users; HUONG-DAN.md holds the details. */
export function Guide() {
  return (
    <section className="guide" aria-labelledby="guide-title">
      <h3 id="guide-title">Hướng dẫn cách làm</h3>
      <p>Thả file vào khung ở trên, bấm việc cần làm, xem lại rồi tải về. File gốc không bị sửa.</p>
      <table className="guide-table">
        <thead>
          <tr>
            <th scope="col">Bạn muốn</th>
            <th scope="col">Thả file</th>
            <th scope="col">Cách làm</th>
          </tr>
        </thead>
        <tbody>{rows(JOBS)}</tbody>
        <tbody>
          <tr className="guide-group">
            <th scope="rowgroup" colSpan={3}>Khi gặp trục trặc</th>
          </tr>
          {rows(PROBLEMS)}
        </tbody>
      </table>
    </section>
  )
}
