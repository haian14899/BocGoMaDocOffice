# Bóc Gỡ Mã Độc Office (Word / Excel / PowerPoint)

> ### ⚡ HƯỚNG DẪN TẢI VÀ SỬ DỤNG NHANH TỪ GITHUB
> 1. **Tải về:** Bấm vào nút màu xanh **`Code`** ở đầu trang GitHub này ➔ chọn **`Download ZIP`** (hoặc tải trực tiếp tệp `BocTachMaDocWord.exe` trong danh sách file).
> 2. **Giải nén:** Giải nén tệp `.zip` vừa tải về vào một thư mục trên máy tính.
> 3. **Chạy ứng dụng:** Nhấp đúp vào **`BocTachMaDocWord.exe`** (chạy ngay lập tức, không cần cài đặt, máy không có MS Office vẫn chạy bình thường).
> 4. **Bóc tách:** Chọn thư mục chứa file nghi nhiễm ➔ Bấm **`Bóc tách tất cả`**. File sạch sẽ tự động lưu vào thư mục `_FILE_SẠCH`.

---

> [!CAUTION]
> ### 🚨 CẢNH BÁO QUAN TRỌNG: DÀNH CHO MÁY TÍNH BỊ NHIỄM MÃ ĐỘC NẶNG
> Nếu máy tính của bạn đã bị **nhiễm sâu** (mỗi khi mở một file Word/Excel bất kỳ thì các file khác tự động bị lây lan macro lạ, file mẫu `Normal.dotm` bị chỉnh sửa liên tục, hoặc virus đã cài backdoor/tiến trình chạy ngầm trong hệ thống), **quy trình xử lý an toàn và triệt để nhất là:**
> 1. **Sao lưu toàn bộ thư mục dữ liệu** ra USB hoặc ổ cứng di động (tuyệt đối **KHÔNG MỞ** bất kỳ file tài liệu nào trong lúc này).
> 2. **Cài đặt lại toàn bộ hệ điều hành (Format và Cài lại Windows sạch sẽ)** để tiêu diệt 100% virus, rootkit, macro lây nhiễm ngầm trong registry và hệ thống.
> 3. Sau khi cài lại Windows mới, tải công cụ này về và tiến hành **quét, bóc tách toàn bộ file `.docm`, `.xlsm`, `.xls`...** sang dạng sạch (`.docx`, `.xlsx`), sau đó xóa triệt để các file gốc chứa macro.
> 
> *Lưu ý: Nếu không cài lại Windows khi đã bị nhiễm nặng, mã độc còn ẩn nấp trong hệ điều hành sẽ lập tức lây nhiễm ngược trở lại ngay cả khi file vừa được bóc tách làm sạch!*

---

## Giới thiệu tổng quan
Công cụ hỗ trợ **quét, bóc tách và làm sạch mã độc Macro** trong các tệp Microsoft Office (`.docm`, `.dotm`, `.doc`, `.xlsm`, `.xltm`, `.xlsb`, `.xls`, `.xla`, `.xlam`, `.pptm`, `.potm`) trên Windows, giúp loại bỏ triệt để VBA Macro, Excel 4.0 XLM Macro, Shellcode, `customUI`, `activeX`, `MACROBUTTON`, OLE Embeddings và chặn đứng chuỗi lây nhiễm qua `Normal.dotm` mà vẫn giữ nguyên 100% nội dung văn bản, bảng tính gốc.

## Trong lúc bóc tách cả nghìn file
Nếu thời gian chờ quá lâu, và bạn có chút hứng thú với văn học thì nên ghé qua trang: https://benkiacaudinhcong.lovestoblog.com/ để đọc blog 

## Cấu trúc dự án

- `BocTachMaDocWord.exe`: Tệp thực thi Windows đã được đóng gói sẵn để chạy trực tiếp (Portable, không cần cài đặt).
- `boc_tach_ma_doc_word_v10.ps1`: Mã nguồn PowerShell (v10) tích hợp giao diện WPF và tiến trình Worker xử lý nền.
- `icon.ico`: Biểu tượng ứng dụng.

---

## 🔍 Sự khác biệt giữa phiên bản đầu tiên và phiên bản hiện tại

### Tại sao ở phiên bản đầu tiên chạy thử 1 file thì được, nhưng copy sang máy khác lại không chạy được?

* **Ở phiên bản đầu tiên (Phụ thuộc MS Office COM):**
  - Công cụ mượn ứng dụng Microsoft Word cài trên máy để mở file ngầm (`New-Object -ComObject Word.Application`).
  - **Trên máy thử ban đầu chạy được** vì môi trường Office đó đã mở file trước, file được tạo tại chỗ (Local Trust) nên Word cho phép mở.
  - **Khi copy sang máy khác bị lỗi ngay** vì:
    1. **Cơ chế Protected View (Mark-of-the-Web):** File copy qua USB/mạng bị Windows gắn cờ `Zone.Identifier = 3` (Untrusted). Word trên máy mới lập tức đưa file vào chế độ bảo vệ *Protected View*. Vì Word chạy ngầm không có cửa sổ để người dùng bấm "Enable Editing", Word từ chối mở file.
    2. **Lỗi "The file appears to be corrupted":** Các file chứa mã độc thường cố tình làm sai lệch header `vbaProject.bin`. Word trên máy mới có thiết lập bảo mật khắt khe hơn sẽ coi file bị hỏng và chặn đứng.
    3. **Treo ngầm do hộp thoại bản quyền/cảnh báo:** Nếu máy khác chưa kích hoạt bản quyền Office hoặc hiện popup cảnh báo cập nhật, tiến trình ngầm sẽ bị treo mãi mãi.

### Bảng so sánh chi tiết:

| Tiêu chí | Phiên bản đầu tiên | Phiên bản hiện tại (V10 Siêu Nhẹ) |
| :--- | :--- | :--- |
| **Cơ chế bóc tách** | Mượn Word/Excel COM (`WINWORD.EXE`, `EXCEL.EXE`) chạy ngầm | **Bóc tách trực tiếp cấp cấu trúc OOXML ZIP/XML bằng .NET** (`Clean-WordFile`, `Clean-ExcelFile`) |
| **Phụ thuộc Office** | Bắt buộc máy phải cài MS Office bản quyền đầy đủ | **Hoàn toàn độc lập** (máy không cài Office vẫn chạy cực tốt) |
| **Khả năng chạy đa máy** | Kém (thường xuyên lỗi Protected View, Trust Center, modal popup) | **Chạy mượt 100% trên mọi máy Windows** (Windows 7/8/10/11) |
| **Tốc độ xử lý** | Chậm (2 – 5 giây/file vì phải khởi động Word) | **Siêu nhanh** (~50ms/file, hàng chục file trong 1 giây) |
| **Dung lượng file sạch** | Nặng (vẫn lưu lại OLE payload, font nhúng, overlay) | **Siêu nhẹ (~20-40 KB)**, xóa sạch 100% rác và đối tượng ẩn |
| **Đánh dấu & Dọn dẹp** | Không đánh dấu trạng thái, không có tùy chọn xóa gốc | **Đánh dấu realtime** (`[ĐÃ BÓC TÁCH]`, `[LỖI]`, `[ĐÃ XÓA GỐC]`) và **xóa an toàn qua Thùng rác** |

---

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

## Hướng dẫn sử dụng chi tiết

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
