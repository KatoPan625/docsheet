# DocSheet

Website chuyển các bảng trong file Word (`.docx`) và file PDF (`.pdf`, bao gồm cả PDF có lớp chữ và PDF dạng ảnh scan) sang Excel (mỗi mục = 1 sheet), so sánh danh sách giữa 2 file và đẩy kết quả lên Google Sheet.

File (kể cả OCR tiếng Việt cho PDF ảnh scan) được xử lý **hoàn toàn ngay trong trình duyệt**, không upload lên máy chủ và không gọi CDN bên ngoài. Dữ liệu chỉ rời máy khi bấm "Đẩy lên Google Sheet" (gửi thẳng tới Google Drive của người dùng).

## Chạy trên máy

```powershell
npm install
npm run dev
```

Mở http://localhost:5173. Kiểm thử: `npm test`. Build: `npm run build` (ra thư mục `dist/`).

## Cách tách mục

- Đoạn văn tiêu đề dạng số La Mã (`I. Hình sự`, `II - Hành chính`) hoặc style Heading 1 → mở sheet mới, tên sheet = tên mục (bỏ phần "I.").
- Nếu không có số La Mã: đoạn in đậm đánh số `1.`, `2.` (hoặc đánh số tự động của Word) được dùng làm mục.
- Dòng gộp ô trong bảng (vd dòng "I. HÌNH SỰ" trải hết chiều ngang) → tách bảng thành các sheet, lặp lại dòng tiêu đề cột ở mỗi sheet.
- Nhiều bảng trong cùng một mục → xếp chồng trên cùng sheet, cách 1 dòng trống.
- Ô gộp dọc được điền lại giá trị ở các dòng bên dưới.

## Gộp nhiều file

Khi thả từ 2 file trở lên, thẻ **Tổng hợp** gộp các mục cùng tên của mọi file vào cùng một sheet:
- Tiêu đề cột lấy từ file đầu tiên có bảng; cảnh báo nếu file khác có cột khác.
- Đánh lại STT liên tục.
- Bỏ dòng mẫu trống (STT "0", hoặc chỉ có STT / tên thẩm phán).
- Mục ghi "Không có" vẫn có sheet (chỉ có tiêu đề cột).

## Báo cáo tổng hợp (thẻ viền xanh)

- **Lọc / sắp xếp** trước khi xuất: theo Thẩm phán, Loại án, Năm thụ lý; STT đánh lại sau khi lọc.
- **Cột Thẩm phán / Đơn vị** lấy từ dòng "Họ và tên Thẩm phán: … Đơn vị (1): …" của từng báo cáo (tắt được).
- **Kiểm tra dữ liệu**: thiếu số thụ lý (lỗi), ngày không tồn tại như 31/02 (lỗi), trùng số thụ lý giữa các mục/file (lỗi), ô thẩm phán trống (cảnh báo). Ô bị đánh dấu được tô màu và có ghi chú trong Excel/Google Sheet.
- **Sheet "Thống kê"**: số hồ sơ theo Thẩm phán, Loại án, Năm thụ lý × từng mục, có dòng tổng.
- Báo cáo có nhiều thẩm phán ("A; B") → thống kê theo tên ở cột THẨM PHÁN của từng dòng.

## Mở rộng

- Định dạng đầu vào mới: thêm một reader trong `src/extract/index.ts` trả về `{ sections, info }` (PDF có lớp chữ tại `src/pdf/parsePdf.ts`; nhận dạng ảnh scan bằng `tesseract.js` cục bộ tại `src/pdf/ocrPdf.ts` và `src/pdf/ocrImage.ts`).
- Mẫu báo cáo khác: nhận diện cột và mã loại án nằm trong `src/report/template.ts` (`COURT_REPORT`).

## Cài đặt Google Sheet (làm 1 lần)

1. Vào https://console.cloud.google.com → tạo project mới.
2. **APIs & Services → Library** → bật **Google Sheets API**.
3. **APIs & Services → OAuth consent screen** (Google Auth Platform):
   - User type: **External**, điền tên app và email.
   - Data access / Scopes: thêm `.../auth/drive.file`.
   - Audience: để ở chế độ **Testing**, thêm email của những người được dùng (tối đa 100).
4. **Clients → Create client** → loại **Web application**:
   - Authorized JavaScript origins: `http://localhost:5173` và domain website (vd `https://ten-app.vercel.app`).
5. Copy **Client ID** (dạng `xxx.apps.googleusercontent.com`, không phải secret).
6. Tạo file `.env.local` ở thư mục dự án:
   ```
   VITE_GOOGLE_CLIENT_ID=xxx.apps.googleusercontent.com
   ```
   Khởi động lại `npm run dev`. Trên Vercel: Project → Settings → Environment Variables, thêm cùng biến rồi deploy lại.

Quyền `drive.file` chỉ cho website thấy các file do chính nó tạo, không đọc được file khác trong Drive.

## Bản đang chạy

- Website: https://docsheet-vn.vercel.app (project Vercel `docsheet`; địa chỉ cũ bang-word-excel.vercel.app vẫn chạy)
- Chính sách bảo mật: https://docsheet-vn.vercel.app/privacy.html
- OAuth app: In production, chỉ dùng scope `drive.file`; authorized domain `docsheet-vn.vercel.app`.
- `.vercelignore` chặn `samples/` (tài liệu thật) và `.env*` khỏi bản upload.

Cập nhật bản production sau khi sửa code:

```powershell
npx vercel deploy --prod --yes
```

## Deploy lên Vercel

```powershell
npx vercel
```

Vercel tự nhận Vite (build `npm run build`, output `dist`). Sau khi có domain, thêm domain đó vào Authorized JavaScript origins ở bước 4.

## Giới hạn

- Chỉ đọc `.docx` và `.pdf` có bảng kẻ khung (file `.doc` cũ: mở bằng Word → Save As `.docx`).
- PDF ảnh scan được OCR tiếng Việt ngay trong trình duyệt (khoảng 2–3 giây/trang). Nên scan **300 dpi, thang xám, sạch**: với bản như vậy, số mục, số dòng và cột Thẩm phán đọc đúng, còn sai sót chủ yếu ở dấu tiếng Việt (vd "kiến" → "kiên"). Bản scan nhiều đốm bẩn hoặc độ phân giải thấp (200 dpi) có thể đọc sai cả cấu trúc bảng. Ô có độ tin cậy thấp được tô màu trong mục Kiểm tra dữ liệu để rà lại.
- Bảng không kẻ khung trong bản scan không nhận ra được ("Không tìm thấy bảng có kẻ khung").
- So sánh từng cặp mục/sheet một (chưa gộp cả file).
- Nhận diện mục dựa trên quy ước phổ biến; file có cấu trúc khác cần chỉnh `src/docx/parseDocx.ts`.
