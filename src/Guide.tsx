import { ChevronIcon } from './ui'

const TABLES: { title: string; head: [string, string]; rows: [string, string][] }[] = [
  {
    title: 'Bắt đầu: ba bước',
    head: ['Bước', 'Cách làm'],
    rows: [
      ['1. Thả file', 'Kéo file hoặc cả thư mục vào khung, hoặc bấm Chọn file. Thả nhiều file cùng lúc cũng được.'],
      ['2. Bấm việc cần làm', 'Trang tự nhận loại file và chỉ hiện việc làm được với file đó.'],
      ['3. Xem lại rồi tải về', 'Bấm Chọn việc khác ở đầu trang để làm việc khác với cùng file, bấm Quay lại để mở lại việc đang dở. File gốc không bị sửa.'],
    ],
  },
  {
    title: 'Tôi có file này thì làm được gì?',
    head: ['File', 'Việc làm được'],
    rows: [
      ['Excel (.xlsx)', 'Lọc, gộp, thống kê; chuyển sang PDF hoặc Word; so sánh; tìm hồ sơ'],
      ['Word (.docx)', 'Chuyển sang Excel, PDF, Markdown; so sánh; tìm hồ sơ'],
      ['PDF, kể cả bản scan', 'Chuyển sang Excel, Word, Markdown; tách, gộp, xoay trang; làm cho tìm được chữ; so sánh; tìm hồ sơ'],
      ['Ảnh chụp (JPG, PNG, WebP, BMP)', 'Đọc chữ; lấy bảng ra Excel; ghép ảnh thành PDF'],
      ['File .doc, .xls cũ', 'Mở bằng Word hoặc Excel, lưu thành .docx hoặc .xlsx rồi thả lại'],
    ],
  },
  {
    title: 'Tôi muốn làm việc này thì bấm gì?',
    head: ['Muốn', 'Thả file, rồi bấm'],
    rows: [
      ['Gộp nhiều danh sách thành một file Excel', 'Thả tất cả file → Chuyển sang Excel → Tải Excel'],
      ['Soát bản scan', 'Chuyển sang Excel → mở Kiểm tra dữ liệu → bấm từng dòng, so với ảnh gốc rồi sửa'],
      ['Xem ai thiếu, ai trùng giữa hai danh sách', 'Thả hai file → So sánh hai danh sách → chọn cột khóa (như Họ tên) → So sánh'],
      ['Xem hồ sơ mới, hồ sơ đã hết so với kỳ trước', 'Thả file kỳ trước và kỳ sau → So sánh hai kỳ báo cáo. Ngược kỳ thì bấm Đổi chỗ hai kỳ'],
      ['Tìm một người trong nhiều file', 'Bấm Chọn thư mục → Tìm hồ sơ → gõ tên hoặc số thụ lý'],
      ['Lấy vài trang của file PDF', 'Tách, gộp, xoay trang → chọn trang → Tách trang đã chọn'],
      ['Đưa lên Google Sheet', 'Chuyển sang Excel → Đẩy lên Google Sheet → đăng nhập Google'],
      ['Để dở, hôm sau làm tiếp', 'Chuyển sang Excel → đánh dấu Lưu phiên trên máy này. Lần sau mở trang, bấm Mở lại'],
    ],
  },
  {
    title: 'Khi gặp trục trặc',
    head: ['Hiện tượng', 'Cách xử lý'],
    rows: [
      ['Không thấy việc cần làm', 'Xem lại loại file ở bảng trên. Hai việc so sánh nhận tối đa hai file, hãy bỏ bớt.'],
      ['Bản scan đọc lâu', 'Trang đang nhận dạng chữ ngay trên máy bạn. Cứ để trang mở đến khi xong.'],
      ['Đọc sai dấu, sai số', 'Luôn soát lại số thụ lý, ngày tháng và tên trước khi dùng. Nên scan 300 dpi, không nghiêng.'],
      ['Báo có thể thiếu hồ sơ', 'Mở Kiểm tra dữ liệu, so chỗ STT bị nhảy với bản gốc.'],
      ['File PDF có mật khẩu', 'Gỡ mật khẩu bằng phần mềm đọc PDF rồi thả lại.'],
    ],
  },
]

/** Short tables for first-time users; HUONG-DAN.md holds the details. */
export function Guide() {
  return (
    <section className="guide" aria-label="Hướng dẫn">
      <h3>Hướng dẫn</h3>
      {TABLES.map((t, i) => (
        <details key={t.title} className="settings-row" open={i === 0}>
          <summary>
            <span className="summary-main">{t.title}</span>
            <ChevronIcon />
          </summary>
          <table className="guide-table">
            <thead>
              <tr>
                <th scope="col">{t.head[0]}</th>
                <th scope="col">{t.head[1]}</th>
              </tr>
            </thead>
            <tbody>
              {t.rows.map(([what, how]) => (
                <tr key={what}>
                  <th scope="row">{what}</th>
                  <td>{how}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </details>
      ))}
    </section>
  )
}
