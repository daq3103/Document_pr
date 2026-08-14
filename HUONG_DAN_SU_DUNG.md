# HƯỚNG DẪN SỬ DỤNG PHẦN MỀM TRÍCH XUẤT DỮ LIỆU PDF SANG EXCEL

Hệ thống hỗ trợ tự động đọc, trích xuất thông tin các **Quyết định hành chính (đất đai, thu hồi, hủy GCN...)** từ file PDF, gửi qua Trí tuệ nhân tạo (AI LLM) để phân tích và tự động tổng hợp ra file Excel, đồng thời tự động đổi tên và phân loại file PDF đã xử lý.

---

## 💻 BƯỚC 0: CÀI ĐẶT PYTHON (CHỈ DÀNH CHO MÁY CHƯA CÓ PYTHON)

Nếu máy tính của bạn là máy mới và **chưa từng cài đặt Python**, hãy làm theo 3 bước cực kỳ đơn giản sau:

1. **Tải bộ cài Python**:
   * Truy cập trang chủ Python: [https://www.python.org/downloads/]
   * Nhấp vào nút màu vàng **Download Python 3.12** (hoặc phiên bản Python 3.x mới nhất) để tải về.

2. **Cài đặt (⚠️ CỰC KỲ QUAN TRỌNG)**:
   * Mở file vừa tải về (ví dụ `python-3.12.x-amd64.exe`).
   * **BẮT BUỘC TÍCH VÀO Ô: `Add python.exe to PATH`** ở góc dưới cùng của cửa sổ cài đặt.
   * Sau đó nhấp vào **Install Now** và chờ máy cài xong trong khoảng 1 phút rồi bấm **Close**.

3. **Kiểm tra**:
   * Mở cửa sổ lệnh `cmd`, gõ `python --version` rồi nhấn **Enter**.
   * Nếu hiển thị dạng `Python 3.12.x` là bạn đã cài đặt thành công!

---

## 📌 BƯỚC 1: MỞ CỬA SỔ LỆNH TẠI THƯ MỤC DỰ ÁN

Để phần mềm chạy được trên **bất kỳ máy tính nào (ổ C, D, E... hay Desktop)**:

1. Mở thư mục chứa code dự án trên máy tính của bạn.
2. Nhấp chuột phải vào vùng trống trong thư mục dự án (hoặc thanh địa chỉ phía trên).
3. Chọn **Open in Terminal** (hoặc gõ `cmd` vào thanh địa chỉ rồi nhấn **Enter**).
   *(Cửa sổ cmd đen sẽ tự động mở ra ngay tại vị trí thư mục dự án của bạn)*.

---

## 🛠️ BƯỚC 2: CÀI ĐẶT THƯ VIỆN (CHỈ CẦN LÀM 1 LẦN ĐẦU TIÊN)

Nếu đây là **lần đầu tiên** bạn chạy phần mềm trên máy tính mới, hãy copy câu lệnh dưới đây, dán vào cửa sổ lệnh vừa mở rồi nhấn **Enter**:

```bash
pip install -r requirements.txt
```

*(Các lần chạy sau bạn có thể bỏ qua bước này)*.

---

## 🚀 BƯỚC 3: CÂU LỆNH CHẠY PHẦN MỀM

*(Lưu ý: Mặc định phần mềm đã tự cấu hình Model AI `inclusionai/ling-2.6-flash`, OpenRouter API và tự động đổi tên file. Bạn chỉ cần điền đường dẫn thư mục chứa file PDF của bạn!)*

### 🟢 Cách 1: Chạy trích xuất HÀNG LOẠT (Tất cả file trong thư mục)

```bash
python pdf_extraction_pipeline.py --input-folder "Đường_dẫn_thư_mục_PDF_cần_xử_lý" --output-xlsx output_result.xlsx --processed-dir "Đường_dẫn_thư_mục_lưu_PDF_đã_xử_lý"
```

#### 📌 Ví dụ thực tế:
Nếu thư mục chứa file PDF cần đọc là `D:\code\document_project\291-300` và thư mục lưu file đã xử lý là `D:\code\document_project\da_xu_ly`:

```bash
python pdf_extraction_pipeline.py --input-folder "D:\code\document_project\291-300" --output-xlsx output_result.xlsx --processed-dir "D:\code\document_project\da_xu_ly"
```

---

### 🟡 Cách 2: Chạy THỬ NHIỆM một vài file đầu tiên (Ví dụ: Chạy thử 3 file)

Nếu bạn muốn chạy thử nghiệm 3 file đầu tiên để kiểm tra trước, thêm `--limit 3` vào cuối lệnh:

```bash
python pdf_extraction_pipeline.py --input-folder "D:\code\document_project\291-300" --output-xlsx output_test.xlsx --processed-dir "D:\code\document_project\da_xu_ly" --limit 3
```

---

## 🚫 CÁC TRƯỜNG HỢP FILE KHÔNG ĐƯỢC XỬ LÝ (BỎ QUA TỰ ĐỘNG)

Để đảm bảo tốc độ tối đa và tránh tốn thời gian/chi phí không cần thiết, phần mềm sẽ **tự động bỏ qua và ghi chú trong Excel (`review_required = TRUE`)** đối với các loại file sau:

1. **File PDF dạng quét (Scanned / Ảnh chụp thuần không có lớp chữ - `non_text_pdf`)**:
   * Các file PDF được tạo bằng cách chụp ảnh hoặc quét từ máy scan nhưng **không được OCR sẵn thành chữ**.
   * Hệ thống sẽ tự động phát hiện lớp chữ rỗng (0 byte chữ) và **bỏ qua ngay lập tức**, không chạy OCR toàn trang để tiết kiệm thời gian.
   * *Ghi chú trong Excel*: Cột lý do ghi `non_text_pdf`.

2. **File PDF rỗng / File không có nội dung chữ (`empty_text`)**:
   * Các file PDF bị lỗi, file trắng không có nội dung văn bản.
   * *Ghi chú trong Excel*: Cột lý do ghi `empty_text`.

3. **File PDF hỏng / Không mở được (`file_corrupted`)**:
   * Các file PDF bị lỗi định dạng, bị hỏng dữ liệu trong quá trình tải xuống hoặc sao chép.
   * Hệ thống sẽ ghi nhận lỗi vào nhật ký và chuyển sang xử lý tiếp file tiếp theo mà không làm ngắt chương trình.

---

## 📊 BƯỚC 3: XEM KẾT QUẢ

Sau khi chương trình chạy xong, bạn sẽ thu được 2 kết quả chính:

1. **File Excel kết quả (`output_result.xlsx`)**:
   * Nằm ngay trong thư mục dự án của bạn.
   * Chứa đầy đủ các cột thông tin: *Số quyết định, Ngày phát hành, Tỉnh/Thành phố, Chủ sử dụng, Địa chỉ đất, Số thửa, Số tờ, Diện tích, Lý do hủy/thu hồi, Tình trạng,...* và đường dẫn đến file PDF tương ứng.

2. **Thư mục lưu trữ PDF đã xử lý (`da_xu_ly/`)**:
   * Toàn bộ các file PDF đã đọc xong sẽ tự động chuyển vào thư mục lưu trữ mà bạn đã chọn.
   * Tên từng file PDF đã được đổi lại chuẩn xác theo Số QĐ và Tỉnh để tiện tra cứu sau này.
