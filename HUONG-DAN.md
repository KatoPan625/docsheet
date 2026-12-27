# Hướng dẫn dùng DocSheet

Trang web: https://docsheet-vn.vercel.app

Trên trang web, file được xử lý ngay trong trình duyệt, không tải lên máy chủ. Dữ liệu chỉ rời máy khi bạn bấm **Đẩy lên Google Sheet**, và khi đó đi thẳng tới Google Drive của bạn.

## Bắt đầu: ba bước

| Bước | Cách làm |
|---|---|
| 1. Thả file | Kéo file hoặc cả thư mục vào khung, hoặc bấm **Chọn file**. Thả nhiều file cùng lúc cũng được |
| 2. Bấm việc cần làm | Trang tự nhận loại file và chỉ hiện việc làm được với file đó |
| 3. Xem lại rồi tải về | Bấm **Chọn việc khác** ở đầu trang để làm việc khác với cùng file, bấm **Quay lại** để mở lại việc đang dở. File gốc không bị sửa |

## Có file này thì làm được gì

| File | Việc làm được |
|---|---|
| Excel (`.xlsx`) | Lọc, gộp, thống kê; chuyển sang PDF hoặc Word; so sánh; tìm hồ sơ |
| Word (`.docx`), kể cả file chứa ảnh scan | Chuyển sang Excel; file có chữ gõ thì thêm PDF, Markdown; chỉnh định dạng theo Nghị định 30; so sánh; tìm hồ sơ |
| PDF, kể cả bản scan | Chuyển sang Excel, Word, Markdown; tách, gộp, xoay trang; làm cho tìm được chữ; so sánh; tìm hồ sơ |
| Ảnh chụp (JPG, PNG, WebP, BMP) | Đọc chữ; lấy bảng ra Excel; ghép ảnh thành PDF |
| `.doc`, `.xls` cũ | Lưu thành `.docx`, `.xlsx` rồi thả lại. Nhiều file `.doc`: dùng `tools\Doc sang Docx.cmd` |

Thả lẫn nhiều loại file cũng được: mỗi việc chỉ dùng những file nó đọc được và ghi rõ dùng mấy file. Khi thả riêng file Excel, việc **Chuyển sang Excel** có tên **Lọc, gộp, thống kê**. Bản rút gọn, gộp thành một bảng, nằm ở cuối trang chủ, mục **Hướng dẫn cách làm**.

## Bảng chức năng

Cột đầu là tên việc cần bấm sau khi thả file.

| Việc | Chức năng | Cách dùng | Kết quả |
|---|---|---|---|
| Chuyển sang Excel | Chuyển bảng Word, PDF sang Excel | Thả file `.docx`, `.pdf` (kể cả bản scan và file Word chứa ảnh scan), bấm **Tải Excel** | `.xlsx`, mỗi mục một sheet; danh sách án có thêm sheet Thống kê |
| Chuyển sang Excel | Danh sách khác, không phải án (nhân sự, tiêu chí, bảng hỏi đáp) | Thả file, bấm **Tải Excel** hoặc **Đẩy lên Google Sheet** | Mỗi bảng một sheet, giữ STT như trong file; gộp nhiều file thì STT được đếm tiếp. Không có bộ lọc án và sheet Thống kê |
| Chuyển sang Excel | Gộp nhiều báo cáo | Thả nhiều file cùng lúc, gồm cả `.xlsx` cũ | Các mục cùng tên gộp vào một sheet, STT đánh lại |
| Chuyển sang Excel | Danh sách chia theo thẩm phán | Tự nhận các dòng **THẨM PHÁN …** xen giữa bảng | Một sheet duy nhất, có thêm cột Thẩm phán để lọc và thống kê |
| Chuyển sang Excel | Dùng ngay trong Excel | Tự có trong file tải về | Dòng tiêu đề đứng yên khi cuộn, có nút lọc ở mỗi cột, in vừa khổ A4 ngang |
| Chuyển sang Excel | Xem dòng bị để ngoài | Mở mục **Dòng không đưa vào sheet** (chỉ hiện khi có) | Ghi chú, dòng tổng, chữ ký nằm cùng bảng với danh sách. Nếu thấy hồ sơ ở đây thì xem lại file gốc |
| Chuyển sang Excel | Excel ghi một hồ sơ trên nhiều dòng | Tự nhận khi các dòng dưới để trống STT và số thụ lý | Gộp thành một dòng khi các dòng chỉ khác phần đương sự (tên, năm sinh, địa chỉ, hình phạt…). Mỗi đương sự giữ một hàng trong ô, ngang nhau ở các cột. Khác thẩm phán, loại án, ngày, số hoặc nội dung khác thì vẫn là hồ sơ riêng |
| Chuyển sang Excel | Lọc và sắp xếp | Chọn Thẩm phán, Loại án, Năm thụ lý hoặc Sắp xếp trước khi tải | File chỉ gồm hồ sơ đang hiển thị |
| Chuyển sang Excel | Kiểm tra dữ liệu | Mở mục **Kiểm tra dữ liệu** | Danh sách ô thiếu số thụ lý, ngày sai, trùng số, OCR kém chắc chắn |
| Chuyển sang Excel; Đọc ảnh chụp | Sửa ô kèm ảnh gốc | Bấm vào một ô hoặc một dòng lỗi, sửa, bấm **Lưu và xem ô tiếp** | Báo cáo và thống kê tính lại ngay |
| Chuyển sang Excel; Đọc ảnh chụp | Sửa hàng loạt lỗi đọc giống nhau | Sửa một ô, bấm **Xem** ở dòng "Còn … ô có …", chọn các ô cần sửa | Các ô đã chọn được sửa cùng lúc, có **Hoàn tác** |
| Chuyển sang Excel; Đọc ảnh chụp | Gợi ý sửa tên thẩm phán đọc sai | Lưu danh sách ở mục **Tên thẩm phán**, bấm **Xem** ở dòng báo tên có thể đọc sai, chọn tên cần sửa | Mọi hồ sơ của tên đó được sửa cùng lúc, có **Hoàn tác** |
| Chuyển sang Excel; Đọc ảnh chụp | Gợi ý sửa ô khác chữ lặp lại trong cột | Bấm **Xem** ở dòng "… ô gần giống chữ lặp lại trong cùng cột", bỏ chọn chỗ không cần sửa | "Do đạc/bán vẽ" được sửa thành "Đo đạc/bản vẽ" như các ô khác, có **Hoàn tác** |
| Chuyển sang Excel; Đọc ảnh chụp | Gợi ý sửa họ đọc sai dấu | Bấm **Xem** ở dòng "… họ người có thể đọc sai dấu", bỏ chọn chỗ không cần sửa | Họ như "NGUYÊN", "TRÀN" được sửa thành "NGUYỄN", "TRẦN", có **Hoàn tác** |
| Chuyển sang Excel; Đọc ảnh chụp | Đối chiếu tên với file cũ | Mở bản scan, bấm **Đối chiếu với file cũ**, chọn file `.docx`, `.xlsx` cũ, tích chỗ cần sửa | Tên đương sự đọc sai dấu được sửa theo file cũ, có **Hoàn tác** |
| Chuyển sang Excel; Đọc ảnh chụp | Báo khi có thể thiếu hồ sơ | Mở **Kiểm tra dữ liệu** | Cảnh báo tại hồ sơ đứng sau chỗ STT gốc bị nhảy |
| Chuyển sang Excel; Đọc ảnh chụp | Chuyển cài đặt sang máy khác | Mở mục **Chuyển cài đặt sang máy khác**, bấm **Xuất cài đặt**; ở máy kia mở một file bất kỳ rồi bấm **Nhập cài đặt** | File `.json` gồm mẫu báo cáo, tên thẩm phán và lỗi đã nhớ |
| Chuyển sang Excel | Lưu phiên làm việc | Đánh dấu **Lưu phiên trên máy này**; lần sau bấm **Mở lại** | File và phần đã sửa còn nguyên trong 7 ngày |
| Chuyển sang Word, Markdown | Chuyển Word, PDF sang Markdown | Bấm **Tải Markdown** ở file cần chuyển | `.md` có tiêu đề, đoạn văn và bảng |
| Chuyển sang Word, Markdown | Chuyển PDF sang Word | Thả file `.pdf` (kể cả bản scan), bấm **PDF sang Word** | `.docx` sửa được, có đoạn văn và bảng thật |
| Chuyển sang Excel | Đẩy lên Google Sheet | Bấm **Đẩy lên Google Sheet**, đăng nhập Google | Một Google Sheet mới trong Drive của bạn. Sửa hay thêm file sau đó thì phải đẩy lại; link **Mở bản đã đẩy trước đó** chỉ mở bản cũ |
| Chuyển sang Excel; Đọc ảnh chụp | Cảnh báo quá hạn | Mở **Mẫu báo cáo**, thêm thời hạn cho từng loại án ở **Hạn xử lý**, bấm **Lưu** | Số hồ sơ quá hạn, sắp đến hạn và ô được tô màu |
| Chuyển sang Excel; Đọc ảnh chụp | Báo cáo Word | Bấm **Tải báo cáo Word** | `.docx` khổ ngang gồm bảng thống kê và danh sách từng mục. Word chỉ mở được bảng tối đa 63 cột: bảng rộng hơn được bỏ cột trống, nếu vẫn quá thì dùng **Tải Excel** |
| Chuyển sang Excel; Đọc ảnh chụp | Mẫu báo cáo riêng | Mở mục **Mẫu báo cáo**, sửa từ khóa tìm cột và mã loại án, bấm **Lưu** | Áp dụng cho các báo cáo trên máy này; xuất và nhập được `.json` |
| So sánh hai danh sách | So hai danh sách | Thả hai file, chọn cột khóa, bấm **So sánh** | Người khớp, thiếu, trùng ở mỗi bên |
| So sánh hai kỳ báo cáo | So hai kỳ | Thả hai file; ngược kỳ thì bấm **Đổi chỗ hai kỳ**; kỳ có nhiều file thì thêm vào từng bên | Hồ sơ mới, không còn trong danh sách, chuyển mục, đổi thẩm phán |
| Đọc ảnh chụp | Gộp ảnh thành PDF | Thả ảnh, sắp thứ tự bằng nút mũi tên, bấm **Tải PDF** | Một PDF khổ A4, mỗi ảnh một trang |
| Đọc ảnh chụp | Đọc chữ trong ảnh | Thả ảnh, bấm **Đọc chữ**, sửa nếu cần, bấm **Tải Markdown** hoặc **Chép** | Một file `.md` theo thứ tự ảnh |
| Đọc ảnh chụp | Lấy bảng trong ảnh | Thả ảnh các trang theo thứ tự, bấm **Lấy bảng ra Excel** | Báo cáo như việc Chuyển sang Excel; bảng tràn trang được nối lại |
| Đọc ảnh chụp | Nắn thẳng ảnh chụp giấy tờ | Tự chạy khi thêm ảnh; bấm **Chỉnh góc** nếu máy cắt sai | Giấy được cắt khỏi nền, nắn thẳng, khử bóng trước khi đọc. Không thấy mép giấy (ảnh chụp màn hình máy tính, giấy phủ kín khung) thì nắn theo khung bảng và khử vân sọc |
| Tách, gộp, xoay trang | Tách, gộp, xoay, xóa trang | Thả một hay nhiều PDF, sắp xếp trang, bấm **Tải PDF** hoặc **Tách trang đã chọn** | PDF mới, file gốc không đổi |
| Chỉnh định dạng Word | Chỉnh file Word theo Nghị định 30/2020/NĐ-CP | Thả một hoặc nhiều file `.docx`, xem lại bản đã chỉnh, bấm **Tải Word** hoặc **Tải tất cả (.zip)** | File mới có đuôi tên `(đã chỉnh)`; câu chữ và số liệu giữ nguyên |
| Chuyển sang PDF | Chuyển Word, Excel sang PDF trên web | Thả một file `.docx` hoặc `.xlsx`, bấm **Lưu thành PDF** | Lưu PDF trong hộp thoại in. Với Excel, có thể chọn **Tải Word** |
| Tìm được chữ trong PDF scan | Làm PDF scan tìm được chữ | Thả file, bấm **Tạo PDF tìm được chữ** rồi **Tải PDF** | PDF nhìn y như cũ, bấm Ctrl+F và chép chữ được |
| Tìm hồ sơ | Tìm hồ sơ trong nhiều file | Thả file hoặc bấm **Chọn thư mục**, gõ số thụ lý hoặc tên | Hồ sơ nằm ở file nào, mục nào, dòng nào; tải được Excel |
| Công cụ trên máy | Chuyển Word sang PDF hàng loạt | Bấm đúp `tools\Word sang PDF.cmd`, chọn thư mục | PDF cùng tên, nằm cạnh file Word |
| Công cụ trên máy | Chuyển `.doc`, `.rtf` cũ sang `.docx` hàng loạt | Bấm đúp `tools\Doc sang Docx.cmd`, chọn thư mục | File `.docx` cùng tên, nằm cạnh file cũ |

## Vài thao tác thường dùng

### Rà một bản scan

1. Thả PDF scan, bấm **Chuyển sang Excel** và đợi nhận dạng xong.
2. Mở **Kiểm tra dữ liệu**, bấm dòng đầu tiên.
3. So chữ trong ô với ảnh gốc phía trên, sửa nếu sai, bấm **Lưu và xem ô tiếp** (hoặc Ctrl+Enter).
4. Hết ô cần xem thì bấm **Tải Excel**.

Khi bạn sửa một lỗi đọc sai mà còn ô khác giống vậy, trang sẽ đề nghị sửa cùng lúc. Trang không tự sửa: ô nào giống hệt được chọn sẵn, ô còn lại bạn tự chọn. Chữ có số như số thụ lý, ngày tháng không bao giờ được đề nghị. Đánh dấu **Nhớ lỗi này cho lần sau** nếu muốn dùng lại; xem và xóa ở mục **Lỗi đã nhớ**.

Với tên thẩm phán, hãy lưu danh sách tên một lần ở mục **Tên thẩm phán** (mỗi dòng một tên). Có sẵn file Word hoặc Excel đúng tên thì mở file đó, bấm **Thêm … tên từ file đang mở** rồi **Lưu**. Sau đó, tên trong bản scan chỉ lệch dấu hoặc lệch một chữ cái so với danh sách sẽ được gợi ý sửa. Tên lệch dấu được chọn sẵn, tên lệch chữ cái thì bạn tự chọn. Hãy so với bản gốc: hai người khác nhau có thể chỉ khác dấu, như Hùng và Hưng. Danh sách chỉ lưu trong trình duyệt của máy đó.

Họ phổ biến bị đọc sai dấu trong cột tên người được gợi ý sửa mà không cần lưu gì trước. Nếu bạn bấm xuất khi chưa xem, trang mở danh sách này trước: duyệt hoặc bấm **Hủy**, rồi bấm xuất lại. Trang chỉ sửa phần họ: tên đệm và tên vẫn phải tự soát, nên ô kém chắc chắn vẫn nằm trong **Kiểm tra dữ liệu**.

Với tên đương sự, nếu có file Word hoặc Excel cũ của các hồ sơ đó, bấm **Đối chiếu với file cũ**. Hồ sơ được khớp theo số và ngày thụ lý. Chỗ chỉ khác dấu được chọn sẵn, chỗ khác cả chữ cái thì bạn tự chọn. Hãy so với bản gốc vì file cũ cũng có thể gõ sai. Hồ sơ mới, không có trong file cũ, vẫn phải tự soát.

Khi một cột lặp lại cùng một chữ nhiều lần (nhóm vướng mắc, tên cơ quan, tình trạng), ô chỉ lệch dấu hoặc lệch một chữ cái so với chữ đó được gợi ý sửa. Ô lệch dấu được chọn sẵn, ô lệch chữ cái thì bạn tự chọn. Mã và số khác nhau không được gợi ý.

File có từ hai phụ lục trở lên (PHỤ LỤC 01, PHỤ LỤC 02…) thì mỗi phụ lục thành một sheet riêng. Nếu các phụ lục chỉ chia lại hồ sơ của danh sách chính, trang không tính chúng vào tổng số và không báo trùng với danh sách chính.

Báo cáo đánh lại STT từ 1, nên hãy xem **Kiểm tra dữ liệu**: nếu STT trong file gốc nhảy (41 sang 43) hoặc không bắt đầu từ 1, trang sẽ báo có thể thiếu hồ sơ.

Nếu không bật lưu phiên, các sửa đổi chỉ nằm trên trang đang mở. Khi đóng tab mà chưa tải báo cáo, trình duyệt sẽ hỏi lại; vẫn đóng thì mất phần đã sửa.

### Tìm một hồ sơ trong cả thư mục

1. Bấm **Chọn thư mục** hoặc kéo thư mục vào trang, rồi bấm **Tìm hồ sơ**. Trang đọc file Word, PDF, Excel, kể cả trong thư mục con.
2. Gõ số thụ lý, tên hoặc ngày. Gõ không dấu vẫn tìm được. Gõ nhiều từ thì kết quả phải có đủ các từ đó trong cùng một dòng.
3. Bấm vào kết quả để xem cả dòng, hoặc **Tải Excel** để lấy toàn bộ kết quả.

Số được tìm trọn vẹn: gõ `900` sẽ không ra `9001`. Muốn tìm đúng cả cụm thì đặt trong ngoặc kép, như `"Nguyễn Văn A"`.

File scan chưa được đọc ngay vì chậm: bấm **Đọc bản scan (chậm)** khi cần. Kết quả tìm không được lưu lại, đóng trang là hết.

### Đọc ảnh chụp bằng điện thoại

1. Thả ảnh, bấm **Đọc ảnh chụp**. Dòng dưới tên ảnh cho biết **Đã nắn thẳng** hay **Giữ nguyên ảnh**, và ảnh nhỏ bên trái là kết quả sau khi cắt. Ảnh hỏng được ghi rõ **Không đọc được ảnh này**: **Đọc chữ** và **Tải PDF** bỏ qua ảnh đó, còn **Lấy bảng ra Excel** yêu cầu chụp lại hoặc bỏ ảnh đó trước, để không nối nhầm hồ sơ của hai trang.
2. Nếu cắt sai hoặc máy không tìm thấy tờ giấy, bấm **Chỉnh góc**, kéo bốn điểm vào bốn góc giấy rồi bấm **Xong**. Bấm **Dùng cả ảnh** nếu không muốn cắt.
3. Bấm **Đọc chữ**, **Lấy bảng ra Excel** hoặc **Tải PDF**. Cả ba đều dùng ảnh đã nắn. Ảnh ghi **Giữ nguyên ảnh** vẫn được nắn theo khung bảng khi đọc chữ và lấy bảng, chỉ file PDF giữ ảnh gốc.

Bảng đang hiện trên màn hình thì nên **chụp màn hình** (trên máy tính bấm Windows + Shift + S) thay vì dùng điện thoại chụp lại màn hình: ảnh chụp lại có vân sọc, chữ nhỏ dễ đọc sai dấu. Còn file Word, Excel gốc thì thả thẳng file đó là chính xác nhất.

Nên chụp cho thấy đủ bốn mép giấy trên nền khác màu giấy, giữ chắc tay và đủ sáng. Ảnh nhòe thì nên chụp lại, vì nắn thẳng không làm rõ được chữ nhòe.

### Làm dở, hôm sau làm tiếp

1. Trong **Chuyển sang Excel**, đánh dấu **Lưu phiên trên máy này** và đợi dòng **Đã lưu lúc**.
2. Lần sau mở trang trên cùng máy, cùng trình duyệt, bấm **Mở lại** ở đầu trang.

File và phần đã sửa nằm trong trình duyệt của máy đó, tự xóa sau 7 ngày. Bỏ đánh dấu hoặc bấm **Xóa** là xóa ngay. Đừng bật trên máy dùng chung. Việc **Đọc ảnh chụp** chưa lưu phiên được.

### Theo dõi hạn xử lý

1. Mở **Mẫu báo cáo**, bấm **Thêm thời hạn** ở phần **Hạn xử lý**, chọn mã loại án và nhập số ngày hoặc tháng. Trang không điền sẵn thời hạn nào, bạn nhập theo quy định đơn vị mình áp dụng.
2. Kiểm tra **Cảnh báo trước** (mặc định 30 ngày) và **Không tính với mục có chữ** (gợi ý sẵn "tạm đình chỉ"), rồi bấm **Lưu**.
3. Xem hồ sơ quá hạn trong **Kiểm tra dữ liệu**. Đổi **Tính đến ngày** nếu muốn tính tại một ngày khác hôm nay.

Hạn được cộng thẳng từ ngày ghi trong ô số thụ lý, không trừ thời gian gia hạn hay tạm đình chỉ. Đây là công cụ nhắc việc, không thay cho việc tính hạn theo luật.

### Chỉnh định dạng Word

Thả một file `.docx`, bấm **Chỉnh định dạng Word**, xem lại rồi bấm **Tải Word**. Khi thả nhiều file, trang chỉnh lần lượt từng file: bấm **Xem** để xem lại, **Tải** để lấy một file, **Tải tất cả (.zip)** để lấy hết; file nào không chỉnh được thì có ghi lý do. Trang chỉnh theo Phụ lục I Nghị định 30/2020/NĐ-CP:

| Phần | Được chỉnh thành |
|---|---|
| Trang | A4, lề trên và dưới 2 cm, trái 3 cm, phải 1,5 cm; trang ngang vẫn để ngang |
| Chữ | Times New Roman, màu đen (chữ trên nền màu giữ nguyên màu) |
| Lời văn | Cỡ 14, canh đều hai bên, thụt đầu dòng 1,27 cm, cách đoạn 6 pt, giãn dòng từ 1 đến 1,5 |
| Quốc hiệu, Tiêu ngữ, ngày tháng | Cỡ 13 và 14, hoặc 12 và 13 khi cột hẹp; ngày tháng in nghiêng |
| Chương, Mục, Điều | Đậm; Chương và Mục canh giữa |
| Nơi nhận | Cỡ 12 nghiêng đậm, danh sách bên dưới cỡ 11 |
| Số trang | Giữa lề trên, từ trang 2 |
| Bảng số liệu | Giữ cỡ chữ; thu lại nếu rộng hơn trang |

Trang không sửa câu chữ, không thêm số 0 vào ngày tháng, không vẽ đường kẻ. Đầu trang, chân trang có chữ riêng được giữ nguyên. Biểu mẫu tố tụng và văn bản của Đảng có quy định riêng: hãy đối chiếu với mẫu. File đã ký số hoặc dùng font cũ (.VnTime, VNI) thì trang báo và không chỉnh. File `.doc` cũ cần chuyển thành `.docx` trước, xem mục dưới.

### Chuyển nhiều file `.doc` cũ sang `.docx`

Trang web không đọc được `.doc`. Trên máy Windows có cài Word, bấm đúp `tools\Doc sang Docx.cmd` rồi chọn thư mục, hoặc kéo file, thư mục thả lên nó, đợi đến dòng **Tóm tắt**. File `.doc` gốc không đổi. File `.docx` cùng tên đã có sẵn thì được bỏ qua. Thư mục con không được quét. Muốn chép sang máy khác, chép kèm `word-sang-pdf.ps1`.

### Chuyển Word, Excel sang PDF

Có hai cách:

| | Trên web | Công cụ trên máy Windows |
|---|---|---|
| Giống bản Word | Gần giống, chỗ ngắt trang có thể lệch | Đúng như Word xuất ra |
| Cần cài Word | Không | Có |
| Số file | Từng file `.docx` hoặc `.xlsx` | Cả thư mục, nhận cả `.doc`, `.rtf` |
| Hợp với | Xem nhanh, gửi nội bộ | Văn bản để nộp, ký, lưu |

**Trên web:** thả một file `.docx` hoặc `.xlsx`, bấm **Chuyển sang PDF**, xem trước rồi bấm **Lưu thành PDF**. Trong hộp thoại in, chọn lưu dưới dạng PDF. Nếu thấy ngày giờ hoặc địa chỉ trang ở mép giấy, bỏ chọn Đầu trang và chân trang. Nên dùng Chrome hoặc Edge.

Với Excel, bấm **Tải Word** để lưu bản `.docx` đang xem. Mỗi sheet có nội dung bắt đầu ở trang mới, giữ thứ tự và ô gộp của bảng. Trang bỏ qua sheet, dòng và cột ẩn.

Bản in dùng lề và hướng giấy đã đặt trong Excel, lặp lại tiêu đề bảng ở mỗi trang, đánh số trang từ trang 2 và giữ phần ký tên cùng trang với dòng cuối. Khổ giấy luôn là A4. Bảng rộng hơn khổ dọc tự chuyển sang khổ ngang. Nếu các cột đều rộng bằng nhau, như Google Sheet mới tạo, độ rộng được chia lại theo chữ. Tên sheet chỉ được in khi sheet không có tiêu đề riêng.

Nếu file có đặt vùng in, cột nằm ngoài vùng in được bỏ và trang có báo tên cột. Dòng nằm dưới vùng in vẫn được giữ, vì đó thường là hồ sơ thêm sau.

 Mỗi bảng tối đa 63 cột hiện. Chữ cỡ 13; sheet quá dài (hơn khoảng 10 trang), quá nhiều cột hoặc tiêu đề bảng quá cao thì tự giảm dần, thấp nhất là cỡ 9, và trang có báo. Không giữ biểu đồ, ảnh, màu nền hoặc cỡ chữ gốc. File `.xls` cần lưu thành `.xlsx` trong Excel trước.

**Trên máy:** bấm đúp `tools\Word sang PDF.cmd` rồi chọn thư mục, hoặc kéo file, thư mục Word thả lên nó, đợi đến dòng **Tóm tắt**. File gốc không đổi. PDF đã có sẵn thì được bỏ qua: muốn tạo lại, hãy xóa PDF cũ trước. Thư mục con không được quét. Muốn chép sang máy khác, chép cả hai file `Word sang PDF.cmd` và `word-sang-pdf.ps1`.

### Tách vài trang khỏi PDF

Thả file PDF, bấm **Tách, gộp, xoay trang**, gõ khoảng trang như `1-3, 5, 8-` rồi bấm **Chọn**, sau đó bấm **Tách trang đã chọn**. `8-` nghĩa là từ trang 8 đến hết.

### Cài như ứng dụng và dùng khi mất mạng

Mở trang bằng Chrome hoặc Edge, bấm biểu tượng cài đặt ở thanh địa chỉ. Để nhận dạng chữ được cả khi mất mạng, hãy đọc thử một ảnh lúc còn mạng. Đẩy lên Google Sheet luôn cần mạng.

Tab mở từ trước vẫn chạy bản cũ. Khi trang báo **DocSheet đã có bản mới**, hãy tải kết quả đang làm về máy rồi bấm **Tải lại trang**. Nếu ảnh hoặc file vẫn đọc sai như trước, hãy đóng hết các tab DocSheet rồi mở lại.

## Để nhận dạng chữ chính xác hơn

- Bản scan: 300 dpi, thang xám, sạch, không nghiêng nhiều.
- Ảnh chụp màn hình: phóng to trang lên 150–200% trước khi chụp.
- Luôn soát lại số, ngày tháng, công thức, ký hiệu như `*` và dấu tiếng Việt.

## Giới hạn

- Không đọc được `.doc` cũ (chuyển sang `.docx` trước), `.heic` (đổi sang JPG) và PDF có mật khẩu.
- Bảng trong ảnh và bản scan nên có đường kẻ khung. Danh sách không kẻ khung chỉ đọc được khi ảnh thẳng, cột đầu là số thứ tự và chữ trong mỗi dòng canh lên trên.
- Ảnh phải đúng chiều: ảnh bị ngược hoặc xoay ngang đọc ra chữ sai, trang sẽ báo đỏ khi chữ đọc rất kém.
- File Word chuyển từ PDF giữ chữ, bảng và bố cục chính; hình ảnh, con dấu, chữ ký, màu và phông gốc không được giữ. Bản scan phải soát lại chữ.
- File Word chứa ảnh scan: chỉ đọc ảnh rộng từ 8 cm, cao từ 3 cm trở lên, và bảng lấy từ ảnh được xếp sau bảng gõ bằng chữ. Ảnh đã xoay hoặc cắt bớt ngay trong Word được đọc theo ảnh gốc. Ảnh dạng TIFF, EMF thì lưu file thành PDF rồi thả lại. Tìm hồ sơ và chuyển sang Markdown chưa đọc chữ trong ảnh.
- Chữ viết tay, ảnh mờ, bản scan nhiều đốm đọc kém.
- Chữ ký số, mục lục và biểu mẫu của PDF gốc có thể mất sau khi tách hoặc gộp. Thêm lớp chữ cho PDF scan cũng làm chữ ký số không còn hợp lệ.
- Mỗi ô tối đa 32.767 ký tự khi tải Excel, 50.000 ký tự khi đẩy lên Google Sheet; mỗi Google Sheet tối đa 10 triệu ô. Vượt mức thì trang báo rõ ô nào, không tự cắt bớt.
- Mất mạng giữa lúc đẩy lên Google Sheet thì link có tên **Mở bản chưa đủ dữ liệu**: hãy xóa bản đó rồi đẩy lại.
- So sánh hai kỳ dựa vào số thụ lý, nên báo cáo phải có cột này. Đổi thẩm phán chỉ được báo khi cả hai kỳ đều ghi tên một thẩm phán cho hồ sơ đó; với bản scan, tên đọc sai dấu cũng có thể bị báo là đổi.
- File có cả danh sách án và danh sách khác (nhân sự, bảng tổng hợp) thì chỉ danh sách án được tính vào tổng số hồ sơ. Danh sách không tính được ghi tên cạnh dòng **Hiển thị … hồ sơ**: nếu đó thật ra là danh sách án, hãy cộng thêm số dòng ghi ở đó.
- Cảnh báo thiếu hồ sơ dựa vào STT trong file gốc, nên không phát hiện được khi hồ sơ cuối danh sách bị mất. Hãy so tổng số hồ sơ với bản gốc.
