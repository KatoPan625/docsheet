# DocSheet

Chuyển danh sách vụ án trong file Word, PDF, bản scan và ảnh chụp thành Excel hoặc Google Sheet, xử lý ngay trong trình duyệt và không tải file lên máy chủ.

[![React 19 + TypeScript 7](https://img.shields.io/badge/React_19-TypeScript_7-3178c6?style=flat)](package.json)
[![Website](https://img.shields.io/website?url=https%3A%2F%2Fdocsheet-vn.vercel.app&style=flat&label=website)](https://docsheet-vn.vercel.app)
[![License: MIT](https://img.shields.io/badge/license-MIT-lightgrey?style=flat)](LICENSE)

[Mở DocSheet](https://docsheet-vn.vercel.app) · [Hướng dẫn sử dụng](HUONG-DAN.md) · [Chính sách bảo mật](https://docsheet-vn.vercel.app/privacy.html)

![Hai file Word mẫu được gộp thành các sheet Hình sự, Dân sự, Hành chính và Thống kê, có nút tải Excel](docs/demo.png)

Ảnh chụp với hai file mẫu bịa trong `samples/generated/`.

## Kiến trúc

DocSheet là trang tĩnh, không có backend và không có cơ sở dữ liệu phía máy chủ. Vercel chỉ gửi mã nguồn đã build; mọi bước đọc file chạy trên máy người dùng.

```mermaid
flowchart TB
  files["Word, Excel, PDF, ảnh"]
  vercel["Vercel<br/>file tĩnh + CSP"]

  subgraph browser["Trình duyệt"]
    ui["Giao diện React<br/>nhận loại file, chọn việc"]
    readers["Bộ đọc file<br/>docx, xlsx, pdf"]
    ocr["OCR tiếng Việt<br/>tối đa 6 worker"]
    review["Gộp, kiểm tra,<br/>sửa, so sánh"]
    writers["Bộ ghi file<br/>xlsx, docx, md, pdf"]
    store[("localStorage<br/>IndexedDB")]
    sw["Service Worker<br/>bộ nhớ đệm"]
  end

  sheets["Google Sheets API"]

  vercel --> sw --> ui
  files --> ui --> readers --> review --> writers
  readers -- "trang scan" --> ocr --> review
  review <-. "cài đặt, phiên" .-> store
  review -- "khi người dùng bấm" --> sheets
```

1. Người dùng thả file. [`tasks.ts`](src/tasks.ts) nhận loại file theo đuôi và liệt kê những việc làm được.
2. [`readDocument`](src/extract/index.ts) chọn bộ đọc theo đuôi file. Mọi bộ đọc trả về cùng một cấu trúc `DocResult`, gồm các mục và bảng.
3. Trang PDF có ảnh và dưới 10 ký tự chữ được coi là bản scan và chuyển qua OCR. Trang có lớp chữ thì đọc thẳng.
4. Bảng được gộp theo mục, kiểm tra và sửa trên màn hình. Lỗi đọc sai chỉ được gợi ý; người dùng duyệt rồi mới áp dụng và hoàn tác được.
5. Kết quả được tạo thành file tải về. Dữ liệu chỉ rời máy khi người dùng bấm **Đẩy lên Google Sheet**.

## Quyết định kỹ thuật và đánh đổi

| Quyết định | Lựa chọn | Lý do và đánh đổi |
|---|---|---|
| Nơi xử lý | Toàn bộ trong trình duyệt | Hồ sơ vụ án không qua máy chủ. Đổi lại, tốc độ phụ thuộc máy người dùng. |
| OCR | `tesseract.js`, worker và dữ liệu tiếng Việt đặt cùng tên miền | Không gọi CDN hay dịch vụ OCR ngoài. Số worker bằng nửa số luồng CPU, tối đa 6, tự tắt sau 60 giây rảnh. Đọc kém với chữ viết tay và ảnh mờ. |
| Đầu vào | Mỗi đuôi file một bộ đọc, chung kết quả `DocResult` | Thêm định dạng mới mà không sửa phần gộp, kiểm tra và xuất. Thông tin riêng của từng định dạng bị lược bớt. |
| Lưu trữ | Cài đặt trong `localStorage`; phiên làm việc trong IndexedDB, mặc định tắt, hết hạn sau 7 ngày | Không cần tài khoản. Dữ liệu không tự đồng bộ giữa các máy; cài đặt chuyển bằng file xuất. |
| Quyền truy cập | Google scope `drive.file`, token chỉ giữ trong bộ nhớ trang; CSP chỉ cho kết nối tới trang và Google | Trang chỉ thấy bảng tính do chính nó tạo. Mỗi dịch vụ ngoài mới phải khai báo trong [`vercel.json`](vercel.json). |

## Công nghệ và cấu trúc

| Lớp | Công nghệ và vai trò |
|---|---|
| Giao diện | React 19, TypeScript 7 |
| Build | Vite 8, kèm plugin chép dữ liệu OCR và tạo Service Worker |
| Word | JSZip đọc và ghi OOXML; `docx-preview` để xem trước |
| Excel | ExcelJS |
| PDF | `pdfjs-dist` để đọc, `@cantoo/pdf-lib` để tách, gộp, xoay và thêm lớp chữ |
| OCR | `tesseract.js` 7, dữ liệu `@tesseract.js-data/vie` |
| Kiểm tra | Vitest 5 với happy-dom, oxlint |
| Triển khai | Vercel, trang tĩnh |

```text
.
├── public/            Service Worker, manifest, trang chính sách bảo mật
├── samples/generated/ File Word mẫu với dữ liệu bịa
├── src/
│   ├── extract/       Chọn bộ đọc; xuất Word và Markdown
│   ├── docx/          Đọc, ghi và chỉnh định dạng Word
│   ├── excel/         Đọc, ghi Excel; Excel sang Word
│   ├── pdf/           Lớp chữ, đường kẻ bảng và OCR
│   ├── image/         Ảnh chụp: chỉnh góc, đọc chữ, ghép PDF
│   ├── merge/         Gộp nhiều file theo mục
│   ├── report/        Kiểm tra, sửa lỗi, mẫu báo cáo, lưu phiên
│   ├── compare/       So sánh hai danh sách, hai kỳ báo cáo
│   ├── search/        Tìm hồ sơ trong nhiều file
│   ├── pdftools/      Tách, gộp trang; PDF tìm được chữ; in ra PDF
│   ├── google/        Đăng nhập và ghi Google Sheet
│   └── tasks.ts       Danh sách việc theo loại file
├── tools/             Công cụ Windows chuyển Word hàng loạt
├── vercel.json        CSP và header bảo mật
└── vite.config.ts     Cấu hình build
```

## Chạy trên máy

Cần Node.js `^22.13`, `^24` hoặc `>=26` và npm. Không cần cơ sở dữ liệu.

```powershell
git clone https://github.com/KatoPan625/docsheet.git
cd docsheet
npm ci
npm run dev
```

Mở http://localhost:5173 và thử với file trong `samples/generated/`. Chỉ cần cấu hình thêm nếu muốn dùng nút đẩy lên Google Sheet.

<details>
<summary>Biến môi trường</summary>

Chép `.env.example` thành `.env.local`, điền giá trị rồi khởi động lại `npm run dev`.

| Biến | Bắt buộc | Mặc định | Mô tả |
|---|---|---|---|
| `VITE_GOOGLE_CLIENT_ID` | Không | trống | OAuth Client ID, dạng `xxx.apps.googleusercontent.com`. Giá trị này công khai trong bản build; không điền client secret. |

</details>

<details>
<summary>Tạo Google Client ID (làm một lần)</summary>

1. Vào https://console.cloud.google.com và tạo project.
2. **APIs & Services → Library**: bật **Google Sheets API**.
3. **OAuth consent screen**: chọn **External**, điền tên ứng dụng và email, thêm scope `https://www.googleapis.com/auth/drive.file`. Ở chế độ **Testing**, thêm email của những người được dùng.
4. **Clients → Create client → Web application**: thêm `http://localhost:5173` và tên miền của trang vào **Authorized JavaScript origins**.
5. Chép **Client ID** vào `VITE_GOOGLE_CLIENT_ID`.

</details>

<details>
<summary>Triển khai lên Vercel</summary>

```powershell
npx vercel deploy --prod --yes
```

Vercel chạy `npm run build` và lấy thư mục `dist/`. Thêm `VITE_GOOGLE_CLIENT_ID` trong **Project → Settings → Environment Variables**, và thêm tên miền vào **Authorized JavaScript origins**.

Dev server không gửi CSP trong `vercel.json`. Khi thêm kết nối ra ngoài, hãy thử trên một bản triển khai.

</details>

## Giao diện lập trình và lệnh

DocSheet không có HTTP API. Các điểm vào chính là hàm TypeScript và lệnh dưới đây.

| Hàm hoặc lệnh | Mục đích | Tham số chính |
|---|---|---|
| [`readDocument`](src/extract/index.ts) | Đọc `.docx`, `.xlsx`, `.pdf` thành các mục và bảng | `file`, `allowed`, `{ onProgress, ocr }` |
| [`documentToMarkdown`](src/extract/documentToMarkdown.ts), [`documentToDocx`](src/extract/documentToDocx.ts) | Chuyển tài liệu sang Markdown hoặc Word | `file` |
| [`sheetsToXlsx`](src/excel/xlsx.ts) | Tạo file Excel | `sheets` |
| [`pushToGoogleSheet`](src/google/sheets.ts) | Tạo bảng tính trong Drive của người dùng | `title`, `sheets` |
| [`formatDocx`](src/docx/formatDocx.ts) | Chỉnh Word theo thể thức Nghị định 30/2020 | `data` |
| `npm run dev` | Chạy bản phát triển, cổng 5173 | |
| `npm run build`, `npm run preview` | Build vào `dist/`, xem thử bản build | |
| `tools\Word sang PDF.cmd` | Chuyển `.docx`, `.doc`, `.rtf` sang PDF bằng Word trên máy | đường dẫn, `-Recurse`, `-Overwrite` |
| `tools\Doc sang Docx.cmd` | Chuyển `.doc`, `.rtf` sang `.docx` bằng Word trên máy | đường dẫn, `-Recurse`, `-Overwrite` |

<details>
<summary>Ví dụ: đọc một file Word</summary>

```ts
import { readDocument } from './extract'

const result = await readDocument(file) // samples/generated/mau-dong-gop-trong-bang.docx
```

```json
{
  "sections": [
    {
      "title": "I. HÌNH SỰ",
      "tables": [[["STT", "Công việc", "Thẩm phán"], ["1", "Vụ 01", "Nguyễn Văn An"]]]
    },
    {
      "title": "II. DÂN SỰ",
      "tables": [[["STT", "Công việc", "Thẩm phán"], ["1", "Vụ 07", "Phạm Dũng"]]]
    }
  ],
  "info": {}
}
```

Với bản scan, kết quả có thêm `ocr: { pagesOcred, avgConfidence }`.

</details>

<details>
<summary>Cách tách mục thành sheet</summary>

- Tiêu đề số La Mã (`I. Hình sự`) hoặc style Heading 1 mở sheet mới; tên sheet bỏ phần `I.`.
- Nếu không có số La Mã, đoạn in đậm đánh số `1.`, `2.` được dùng làm mục.
- Dòng gộp hết chiều ngang bảng, như `I. HÌNH SỰ`, tách bảng thành nhiều sheet và lặp lại dòng tiêu đề cột.
- Nhiều bảng trong một mục nằm chung sheet, cách nhau một dòng trống.
- Ô gộp dọc được điền lại giá trị ở các dòng bên dưới.

</details>

<details>
<summary>Mở rộng</summary>

- Định dạng đầu vào mới: thêm một bộ đọc trả về `DocResult` vào `readers` trong [`src/extract/index.ts`](src/extract/index.ts).
- Mẫu báo cáo mặc định: `COURT_CONFIG` trong [`src/report/template.ts`](src/report/template.ts).

</details>

## Kiểm tra, giới hạn và giấy phép

```powershell
npx vitest run --dir src
npx tsc -b
npm run lint
npm run build
```

Giới hạn đã biết:

- Bản scan và ảnh tách được bảng có kẻ khung, và danh sách đánh số không kẻ khung nếu ảnh thẳng. OCR đọc kém với chữ viết tay, ảnh mờ hoặc nghiêng nhiều, nên cần rà lại trước khi dùng.
- Trang không đọc `.doc`, `.xls`, `.heic` và PDF có mật khẩu. File `.doc` chuyển trước bằng `tools\Doc sang Docx.cmd`.
- Khi mất mạng, bản production vẫn mở được sau lần truy cập đầu. OCR ngoại tuyến cần đã chạy OCR ít nhất một lần khi có mạng; Google Sheet luôn cần mạng.

Giấy phép: [MIT](LICENSE).
