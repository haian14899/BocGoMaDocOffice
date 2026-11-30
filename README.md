# Bóc Gỡ Mã Độc Office (Word / Excel / PowerPoint)

Công cụ hỗ trợ **quét, bóc tách và làm sạch mã độc Macro** trong các tệp Microsoft Office (`.docm`, `.dotm`, `.xlsm`, `.xltm`, `.pptm`, `.potm`) trên Windows, giúp loại bỏ triệt để VBA Macro, Shellcode, `customUI`, `activeX`, `MACROBUTTON` và ngăn chặn chuỗi lây nhiễm qua `Normal.dotm` mà vẫn giữ nguyên nội dung văn bản gốc.
## Trong lúc bóc tách cả nghìn file
Nếu thời gian chờ quá lâu, và bạn có chút hứng thú với văn học thì nên ghé qua trang: https://benkiacaudinhcong.lovestoblog.com/ để đọc blog 

## Cấu trúc dự án

- `BocTachMaDocWord.exe`: Tệp thực thi Windows đã được đóng gói sẵn để chạy trực tiếp.
- `icon.ico`: Biểu tượng ứng dụng.

## Phạm vi định dạng hỗ trợ

Công cụ cung cấp 3 chế độ phạm vi bóc tách:

1. **Word (mặc định):** `.docm` → `.docx` và `.dotm` → `.dotx`
2. **Word + Excel + PowerPoint:** `.docm` / `.dotm` / `.xlsm` / `.xltm` / `.pptm` / `.potm` → `.docx` / `.dotx` / `.xlsx` / `.xltx` / `.pptx` / `.potx`
3. **Chỉ Word `.docm`:** `.docm` → `.docx`

## Cơ chế hoạt động (V10)

1. **Chuyển đổi an toàn qua Office COM:**
   - Mở tệp bằng `Word.Application`, `Excel.Application`, `PowerPoint.Application` ở chế độ ẩn (`Visible = $false`).
   - Đặt `AutomationSecurity = 3` (vô hiệu hóa toàn bộ macro khi mở) và tắt tự động cập nhật liên kết (`UpdateLinksAtOpen = $false`).
   - Lưu lại sang định dạng chuẩn không chứa macro (`.docx`, `.xlsx`, `.pptx`, ...).
2. **Làm sạch sâu cấu trúc XML/ZIP đối với tệp Word (`Clean-ProcessedDocx`):**
   - Loại bỏ các trường `MACROBUTTON` (`w:fldChar`, `w:fldSimple`, `w:instrText`) và `w:docPartObj` trong `word/*.xml` (bao gồm cả header/footer).
   - Xóa thẻ `w:attachedTemplate` trong `word/settings.xml`.
   - Xóa các thành phần `customUI`, `vbaProject`, `vbaData`, `activeX` cùng các quan hệ (`.rels`) và khai báo (`[Content_Types].xml`) liên quan.
   - Kiểm tra sự tồn tại của `word/document.xml` để đảm bảo tệp sau khi làm sạch vẫn hợp lệ.

## Tính năng chính

- **Giao diện WPF trực quan:** Chọn nhanh thư mục nguồn chứa tệp nghi nhiễm và thư mục đích lưu tệp sạch (mặc định tạo thư mục `_DOCX_SẠCH` bên trong thư mục nguồn).
- **Tùy chọn linh hoạt:**
  - Quét cả thư mục con.
  - Bỏ qua các tệp đã bóc tách trước đó.
  - Giữ nguyên cấu trúc thư mục gốc ở thư mục đích.
- **Xử lý nền mượt mà:** Chạy tiến trình `-Worker` riêng biệt, hiển thị thanh tiến trình, tốc độ xử lý (`file/s`), thời gian ước tính còn lại (ETA) và nhật ký theo thời gian thực.
- **An toàn & minh bạch:** Xuất tệp nhật ký chi tiết (`boc_tach_log_YYYYMMDD_HHMMSS.txt`) vào thư mục đích để tiện theo dõi và chẩn đoán lỗi; có nút **Dừng** để ngắt Worker và tiến trình `WINWORD` khi cần.

## Yêu cầu hệ thống

- Hệ điều hành **Windows**.
- Đã cài đặt **Microsoft Office** (Word, và Excel/PowerPoint nếu chọn chế độ xử lý đa định dạng).
- Chạy trực tiếp `BocTachMaDocWord.exe` hoặc chạy script `boc_tach_ma_doc_word_v10.ps1` bằng PowerShell.

## Hướng dẫn sử dụng

1. Mở `BocTachMaDocWord.exe` (hoặc chạy `boc_tach_ma_doc_word_v10.ps1`).
2. Chọn **Thư mục file nghi nhiễm** và **Thư mục lưu file sạch**.
3. Chọn **Phạm vi bóc tách** và các tùy chọn quét phù hợp.
4. Bấm **Quét file** để kiểm tra danh sách tệp cần xử lý.
5. Bấm **Bóc tách tất cả** và xác nhận để bắt đầu làm sạch.
6. Sau khi hoàn tất, bấm **Mở thư mục sạch** để kiểm tra kết quả.

> **Lưu ý:** Luôn chạy bóc tách từ tệp `.docm` (hoặc tệp macro) **gốc**, không chạy lại từ thư mục `_DOCX_SẠCH`.

## Liên hệ hỗ trợ

- **Anh Thái** — Phòng Tham mưu, CATP Quảng Ninh.
