# Bóc Gỡ Mã Độc Office (Word / Excel / PowerPoint)

Công cụ hỗ trợ **quét, bóc tách và làm sạch mã độc Macro** trong các tệp Microsoft Office (`.docm`, `.dotm`, `.doc`, `.xlsm`, `.xltm`, `.xlsb`, `.xls`, `.xla`, `.xlam`, `.pptm`, `.potm`) trên Windows, giúp loại bỏ triệt để VBA Macro, Excel 4.0 XLM Macro, Shellcode, `customUI`, `activeX`, `MACROBUTTON`, OLE Embeddings và ngăn chặn chuỗi lây nhiễm qua `Normal.dotm` mà vẫn giữ nguyên nội dung văn bản, bảng tính gốc.

## Trong lúc bóc tách cả nghìn file
Nếu thời gian chờ quá lâu, và bạn có chút hứng thú với văn học thì nên ghé qua trang: https://benkiacaudinhcong.lovestoblog.com/ để đọc blog 

## Cấu trúc dự án

- `boc_tach_ma_doc_word_v10.ps1`: Mã nguồn PowerShell (v10) tích hợp giao diện WPF và tiến trình Worker chạy ngầm, hỗ trợ đóng gói sang `.exe` qua PS2EXE.
- `BocTachMaDocWord.exe`: Tệp thực thi Windows đã được đóng gói sẵn để chạy trực tiếp.
- `icon.ico`: Biểu tượng ứng dụng.

## Phạm vi định dạng hỗ trợ

Công cụ cung cấp 4 chế độ phạm vi bóc tách:

1. **Tất cả Office (mặc định):**
   - Word: `.docm` / `.dotm` / `.doc` → `.docx` / `.dotx`
   - Excel: `.xlsm` / `.xltm` / `.xlsb` / `.xls` / `.xla` / `.xlam` → `.xlsx` / `.xltx`
   - PowerPoint: `.pptm` / `.potm` / `.ppsm` / `.ppam` → `.pptx` / `.potx`
2. **Excel toàn diện:** `.xlsm`, `.xltm`, `.xlsb`, `.xls`, `.xla`, `.xlam` → `.xlsx`
3. **Word toàn diện:** `.docm` → `.docx` và `.dotm` → `.dotx`
4. **Word + Excel:** `.docm`, `.xlsm`, `.xlsb`, `.xls` → `.docx`, `.xlsx`

## Cơ chế hoạt động (V10 Siêu Nhẹ & Trực Tiếp)

1. **Bóc tách trực tiếp cấp cấu trúc OOXML ZIP/XML (Word `Clean-WordFile` & Excel `Clean-ExcelFile`):**
   - Xử lý trực tiếp tệp nén OOXML (`.docm`, `.dotm`, `.xlsm`, `.xltm`, `.xlam`) bằng .NET mà không cần gọi ứng dụng Office, tốc độ hàng trăm tệp mỗi giây.
   - Loại bỏ triệt để mã độc VBA (`word/vbaProject.bin`, `xl/vbaProject.bin`, `vbaData.xml`, chữ ký số `vbaProjectSignature.bin`).
   - Loại bỏ macro bảng tính Excel 4.0 (XLM Macro Sheets trong `xl/macrosheets/`) và các định danh tự động thực thi (`Auto_Open`, `Auto_Close`,...).
   - Loại bỏ các vùng chứa mã độc nhúng OLE (`word/embeddings/`, `xl/embeddings/`), ActiveX controls (`activeX/`), `customUI`, `printerSettings`.
   - Đối với Word: Loại bỏ `MACROBUTTON`, `w:docPartObj`, `<w:object>`, xóa sạch font chữ nhúng trong `word/fonts/` và thẻ nhúng font trong `word/fontTable.xml` (giúp tệp siêu nhẹ ~20-40 KB).
   - Tái tạo tệp ZIP mới với mức nén tối ưu (`CompressionLevel.Optimal`), loại bỏ 100% dữ liệu rác/overlay đính kèm đuôi tệp.
2. **Chuyển đổi an toàn cho định dạng nhị phân cũ qua Office COM:**
   - Đối với tệp binary cũ (`.doc`, `.xls`, `.xlsb`, `.xla`), mở tệp ở chế độ ReadOnly với `AutomationSecurity = 3` (vô hiệu hóa macro), lưu sang định dạng chuẩn (`.docx` / `.xlsx`), sau đó chạy tiếp bộ lọc làm sạch trực tiếp để loại bỏ hoàn toàn mã độc ẩn.

## Tính năng chính

- **Giao diện WPF trực quan:** Chọn nhanh thư mục nguồn chứa tệp nghi nhiễm và thư mục đích lưu tệp sạch (mặc định tạo thư mục `_FILE_SẠCH` bên trong thư mục nguồn).
- **Đánh dấu trạng thái tệp theo thời gian thực:** Danh sách tệp hiển thị rõ ràng tiến độ từng tệp: `[ĐÃ BÓC TÁCH]` (đã làm sạch thành công), `[LỖI]` (tệp lỗi), `[ĐÃ XÓA GỐC]` (đã dọn dẹp file gốc vào Thùng rác).
- **Tùy chọn an toàn xóa file gốc sau khi bóc tách:**
  - Sau khi hoàn tất bóc tách, hộp thoại sẽ tự động gợi ý tùy chọn xóa các file gốc chứa macro đã làm sạch thành công.
  - Cung cấp nút bấm riêng **"Xóa file gốc đã bóc tách (Thùng rác)"** cho phép người dùng chủ động kiểm tra thư mục sạch trước rồi mới bấm xóa.
  - **Cơ chế an toàn tối đa:** Chỉ xóa file gốc khi kiểm tra thấy tệp sạch tương ứng đã tồn tại và có dung lượng hợp lệ (> 0 byte).
  - Tệp gốc được chuyển vào **Thùng rác (Recycle Bin)** của Windows (thay vì xóa vĩnh viễn), cho phép người dùng khôi phục lại bất kỳ lúc nào nếu cần.
- **Tùy chọn quét linh hoạt:**
  - Quét cả thư mục con.
  - Bỏ qua các tệp đã bóc tách trước đó.
  - Giữ nguyên cấu trúc thư mục gốc ở thư mục đích.
- **Xử lý nền mượt mà:** Chạy tiến trình `-Worker` riêng biệt, hiển thị thanh tiến trình, tốc độ xử lý (`file/s`), thời gian ước tính còn lại (ETA) và nhật ký theo thời gian thực.
- **An toàn & minh bạch:** Xuất tệp nhật ký chi tiết (`boc_tach_log_YYYYMMDD_HHMMSS.txt`) vào thư mục đích; có nút **Dừng** ngắt Worker và các tiến trình Office khi cần.

## Yêu cầu hệ thống

- Hệ điều hành **Windows**.
- Chạy trực tiếp `BocTachMaDocWord.exe` hoặc chạy script `boc_tach_ma_doc_word_v10.ps1` bằng PowerShell.

## Hướng dẫn sử dụng

1. Mở `BocTachMaDocWord.exe` (hoặc chạy `boc_tach_ma_doc_word_v10.ps1`).
2. Chọn **Thư mục file nghi nhiễm** và **Thư mục lưu file sạch**.
3. Chọn **Phạm vi bóc tách** (mặc định quét toàn bộ Office hoặc chọn riêng Excel).
4. Bấm **Quét file** để kiểm tra danh sách tệp cần xử lý.
5. Bấm **Bóc tách tất cả** và xác nhận để bắt đầu làm sạch.
6. Khi xử lý, danh sách file sẽ hiển thị trạng thái `[ĐÃ BÓC TÁCH]` hoặc `[LỖI]` trực tiếp.
7. Sau khi hoàn tất:
   - Hộp thoại thông báo sẽ hiển thị kết quả và hỏi bạn có muốn xóa các file gốc đã bóc tách hay không (chọn **Yes** để xóa ngay).
   - Hoặc bạn có thể bấm **Mở thư mục sạch** để kiểm tra file trước, sau đó bấm nút **Xóa file gốc đã bóc tách (Thùng rác)** bất cứ lúc nào.
   - Các file gốc được chuyển an toàn vào Thùng rác (Recycle Bin) của Windows.

> **Lưu ý:** Luôn chạy bóc tách từ tệp macro **GỐC**. Không chạy lại từ thư mục `_FILE_SẠCH`.

## Liên hệ hỗ trợ

- **Anh Thái** — Phòng Tham mưu, CATP Quảng Ninh.
