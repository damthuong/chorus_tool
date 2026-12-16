# Product Context & Trải Nghiệm Người Dùng (UX)

## 1. Hình thức & Thẩm mỹ Ứng dụng (`customtkinter` + tư duy `taste-skill`)
- **Desktop App (Windows GUI)** xây dựng bằng `customtkinter`, gồm **2 Tab** rõ ràng trên một cửa sổ chính.
- **Định hướng thẩm mỹ áp dụng từ `taste-skill`:**
  - **Một hệ thống thiết kế duy nhất (hỗ trợ 3 Theme chọn ngay trong app):**
    1. **Sáng sạch** (mặc định — nền `#F8FAFC`, bề mặt `#FFFFFF`, nhấn xanh dương `#1D4ED8`).
    2. **Tối sân khấu · Xanh dương** (nền `#0F172A`, thẻ `#1E293B`, nhấn `#3B82F6`).
    3. **Tối sân khấu · Tím Studio** (nền `#111116`, thẻ `#1B1B24`, nhấn `#6366F1`).
    - Lựa chọn theme lưu trong `%APPDATA%\ToolSlide\user_settings.json` và đổi mượt ngay không mất dữ liệu đang soạn.
  - **Căn mép trái–phải đồng đều (Equal Edges):** Header, thanh chuyển Tab, khung làm việc và dải thao tác đáy căn thẳng cùng một lề chuẩn; nút phụ có viền mảnh `1px` rõ ràng dễ nhận biết.
  - **Nội dung ngắn gọn, tập trung (Plain Copy):** Nhãn điều khiển súc tích, không lạm dụng icon trang trí hay hộp thoại rườm rà.
  - **Tương tác tinh tế:** Hiệu ứng hover/active gọn gàng khi chọn dòng trong danh sách file, vô hiệu hóa nút thông minh khi chưa đủ điều kiện chạy.

## 2. Luồng sử dụng Tab 1 — Ghép PowerPoint
Giao diện đơn giản, trực tiếp, không rườm rà:
1. Nhấn vào nút **Chọn các file PowerPoint** để chọn **1 loạt toàn bộ các file** muốn ghép trong một lần.
2. Các file được hiển thị trong danh sách **đúng theo thứ tự đã chọn** (kèm số thứ tự rõ ràng).
3. Sau khi chọn, người dùng có thể:
   - **Thay đổi thứ tự trực tiếp** bằng cách **kéo thả dòng (`⋮⋮`) lên/xuống** hoặc bấm nút icon **`▲` / `▼`** ngay trên từng dòng file.
   - **Thêm file** vào danh sách.
   - **Xóa từng file** bằng nút **`✕`** ngay trên dòng (hoặc bấm **`Xóa hết`** ở góc phải).
4. Ở dải đáy cố định, người dùng **chỉ cần đặt tên (tiêu đề) cho file đích** (mặc định gợi ý lưu cùng thư mục file đầu tiên, có nút đổi thư mục nếu muốn).
5. Nhấn **Ghép PowerPoint** → ứng dụng ghép theo đúng thứ tự danh sách, **luôn giữ 100% theme và background nguồn** (không hiển thị các tùy chọn chọn theme gây rối).
6. Dải preview hiển thị thumbnail nguyên slide đầu tiên của từng file; người dùng có thể bấm chọn 1 thumbnail để áp nền chung cho toàn bộ slide sau khi ghép (bấm lại để bỏ chọn), hoặc bấm **`+ Nền từ file khác`** để lấy nền từ một file PowerPoint (`.pptx`/`.ppt`/`.pptm`) hay file ảnh (`.png`/`.jpg`) nằm ngoài danh sách bài hát cần ghép.

## 3. Luồng sử dụng Tab 2 — Xóa Hợp Âm & Xuất Word
1. **Quản lý danh sách từng bài hát (luồng chính đã chốt):**
   - Thanh danh sách bài (`Bài 1`, `Bài 2`, ...) có nút **`+ Thêm bài`**, đổi thứ tự lên/xuống và **Xóa bài** — không cần nhớ cú pháp `---` hay `#`.
   - Khi chọn một bài: nhập **Tiêu đề bài** (cỡ 24 in đậm căn giữa) và dán đoạn text có hợp âm vào ô bên trái.
   - *(Tùy chọn phụ)* Hỗ trợ nút tách nhanh nếu người dùng lỡ dán nhiều bài cách nhau bằng `---`.
2. Bố cục 2 cột cân đối 50/50 thẳng mép cho bài đang chọn:
   - **Cột trái:** Ô dán đoạn text nhạc có hợp âm, kèm nút *Dán*, *Mở .txt*, *Xóa*.
   - **Cột phải:** Ô **Xem trước trực tiếp (Live Preview)** hiển thị ngay kết quả đã xóa hợp âm kèm mô phỏng trực quan và cảnh báo ước lượng nếu bài có nguy cơ tràn khỏi 1 trang. Khi chọn **2 cột**, khung Live Preview hiển thị **Tiêu đề căn giữa phía trên** và **2 cột trái–phải song song** khớp đúng điểm ngắt cột khi xuất Word.
3. **Phân trang & Tùy chỉnh vừa 1 trang cho từng bài:**
   - **Mỗi bài hát trong danh sách nằm trong 1 trang Word riêng** khi xuất gộp thành **1 file Word duy nhất**.
   - Nếu bài đang chọn quá dài có nguy cơ bị tràn trang, người dùng chỉnh ngay cho riêng bài đó:
     - **Tùy chỉnh cỡ chữ & font (chọn list hoặc nhập tay):** Mặc định Tiêu đề `24 pt`, Lời/Cấu trúc `20 pt`, hỗ trợ chọn nhanh hoặc gõ tay bất kỳ cỡ chữ (`8–48 pt`) và tên font cài trên máy.
     - **Bật chia làm 2 cột** (vẫn giữ Tiêu đề căn giữa ngang toàn trang, phần lời chia 2 cột trái–phải ngang hàng tuyệt đối từ dòng đầu tiên; chế độ **Tự động** ưu tiên chia cân theo khổ và tự cân lại theo dòng nếu gặp đoạn quá dài; có nút gọn **`◀ / ▶`** dịch điểm chia **từng dòng một** khi cần tinh chỉnh tay, bấm nút giữa để về **Tự động**).
4. Các quy tắc hiển thị & xuất Word mặc định:
   - **Tiêu đề từng bài:** Cỡ **24** (tùy chỉnh được), **in đậm**, **căn giữa**.
   - **Cấu trúc bài hát** (`Bright`, `Bridge`, `Chorus`, `Điệp khúc`, `ĐK`, `Verse`, `Phiên khúc`, `Pre-Chorus`, `Intro`, `Outro`, `Tag`, `Ending`, `Coda`...): **In đậm + viết nghiêng**, cùng cỡ chữ lời (mặc định **20**), lề trái.
   - **Lời bài hát:** Cỡ mặc định **20** (tùy chỉnh được), **lề trái**, chữ thường.
5. Ở dải đáy cố định, người dùng đặt tên file Word đầu ra và bấm **Xuất file Word (.docx)**.
