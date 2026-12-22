# DocSheet

Ứng dụng web xử lý bảng biểu và tài liệu ngay trong trình duyệt: chuyển Word (`.docx`), PDF (kể cả PDF ảnh scan), Excel báo cáo (`.xlsx`) và ảnh chụp sang Excel / Google Sheet; sửa ô trực tiếp kèm ảnh cắt từ bản gốc; tùy chỉnh mẫu báo cáo; xuất Markdown (`.md`); so sánh hai danh sách hoặc hai kỳ báo cáo; gộp, tách, xoay trang PDF.

Mọi file (kể cả OCR tiếng Việt) được xử lý **hoàn toàn ngay trong trình duyệt**, không upload lên máy chủ và không gọi CDN bên ngoài. Dữ liệu chỉ rời máy khi bấm "Đẩy lên Google Sheet" (gửi thẳng tới Google Drive của người dùng).

## Chạy ngoại tuyến & cài như ứng dụng (PWA)

- Sau lần mở đầu tiên trên HTTPS (hoặc bản build production), Service Worker (`public/sw.js`) lưu sẵn giao diện và bộ dữ liệu OCR tiếng Việt cục bộ để ứng dụng **chạy được ngoại tuyến**.
- Có thể cài DocSheet như ứng dụng trên máy tính/điện thoại (manifest `public/manifest.webmanifest`, icon 192×192 và 512×512).
- Khi cần đẩy lên Google Sheet vẫn cần kết nối mạng.

## Chạy trên máy

```powershell
npm install
npm run dev
```

Mở http://localhost:5173. Kiểm thử: `npm test`. Kiểm tra kiểu: `npx tsc -b`. Lint: `npm run lint`. Build: `npm run build` (ra thư mục `dist/`).

## Chức năng và cách dùng

Xem [HUONG-DAN.md](HUONG-DAN.md).

## Cách tách mục

- Đoạn văn tiêu đề dạng số La Mã (`I. Hình sự`, `II - Hành chính`) hoặc style Heading 1 → mở sheet mới, tên sheet = tên mục (bỏ phần "I.").
- Nếu không có số La Mã: đoạn in đậm đánh số `1.`, `2.` (hoặc đánh số tự động của Word) được dùng làm mục.
- Dòng gộp ô trong bảng (vd dòng "I. HÌNH SỰ" trải hết chiều ngang) → tách bảng thành các sheet, lặp lại dòng tiêu đề cột ở mỗi sheet.
- Nhiều bảng trong cùng một mục → xếp chồng trên cùng sheet, cách 1 dòng trống.
- Ô gộp dọc được điền lại giá trị ở các dòng bên dưới.

## Mở rộng

- Định dạng đầu vào mới: thêm một reader trong `src/extract/index.ts` trả về `{ sections, info }` (PDF có lớp chữ tại `src/pdf/parsePdf.ts`; nhận dạng ảnh scan bằng `tesseract.js` cục bộ tại `src/pdf/ocrPdf.ts` và `src/pdf/ocrImage.ts`).
- Mẫu báo cáo mặc định: nằm trong `src/report/template.ts` (`COURT_CONFIG`).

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

- Chỉ đọc `.docx`, `.pdf` có bảng kẻ khung và `.xlsx` dạng báo cáo (file `.doc` cũ: mở bằng Word → Save As `.docx`).
- PDF ảnh scan và ảnh chụp được OCR tiếng Việt ngay trong trình duyệt (khoảng 2–3 giây/trang). Nên dùng bản **300 dpi, thang xám, sạch** để đạt độ chính xác tốt nhất. Ô có độ tin cậy thấp được tô màu trong mục Kiểm tra dữ liệu để rà lại.
- Bảng không kẻ khung trong bản scan hoặc ảnh không nhận ra được ("Không tìm thấy bảng có kẻ khung").
- Chế độ **Hai danh sách** so sánh từng cặp mục/sheet một; để so sánh toàn bộ nhiều file theo kỳ hãy dùng chế độ **Hai kỳ báo cáo**.
- Tab ảnh chưa hỗ trợ định dạng `.heic`/`.heif` (cần đổi sang JPG trước khi đưa vào).
- OCR cục bộ đọc kém với chữ viết tay, ảnh mờ, tối hoặc nghiêng nhiều; cần rà soát lại nội dung trước khi sử dụng.
- Tab Công cụ PDF không mở PDF có mật khẩu; chữ ký số và mục lục/biểu mẫu của PDF gốc có thể không còn sau khi ghép hoặc tách.
- Việc cắt ảnh gốc khi sửa ô chỉ khả dụng cho nguồn PDF và ảnh chụp (các file `.docx`/`.xlsx` không có tọa độ ảnh gốc).
