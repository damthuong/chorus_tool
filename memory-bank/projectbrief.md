# Project Brief: `tool_slide`

## Mục tiêu
Xây dựng một ứng dụng Desktop trên Windows bằng Python giúp tự động hóa 2 tác vụ chuẩn bị slide và lời bài hát:

1. **Ghép nhiều file PowerPoint (`.pptx`) thành 1 file PowerPoint chính:**
   - Chọn hàng loạt các file PowerPoint cần ghép.
   - Cho phép xem, sắp xếp lại thứ tự, thêm hoặc xóa file trong danh sách.
   - Đặt tên (tiêu đề) cho file PowerPoint đầu ra.
   - Ghép theo đúng thứ tự danh sách và **giữ nguyên 100% theme, background gốc** của từng file nguồn.

2. **Làm sạch hợp âm từ đoạn text nhạc & xuất thành file Word (`.docx`) hoàn chỉnh:**
   - Nhận 1 hoặc **nhiều bài hát** có kèm hợp âm (ví dụ: `Hãy[Am] tôn vinh Ngài` → `Hãy tôn vinh Ngài`), **gộp chung thành 1 file Word duy nhất**.
   - Tự động xóa hợp âm mà không làm hỏng bố cục đoạn/khổ bài hát.
   - **Mỗi bài hát được sắp xếp gọn trong 1 trang Word**; người dùng có thể **tùy chỉnh cỡ chữ** (nếu bài dài bị tràn trang) hoặc **chia làm 2 cột**.
   - Xuất ra file `.docx` theo đúng quy chuẩn trình bày mặc định:
     - Tiêu đề từng bài: cỡ **24**, in đậm, căn giữa.
     - Các phần cấu trúc (`Bright`, `Bridge`, `Chorus`, `Điệp khúc`...): in đậm + viết nghiêng, cỡ **20**, lề trái.
     - Nội dung lời bài hát: cỡ **20**, lề trái.

## Phạm vi bàn giao
- Giai đoạn 1: Hoàn thiện kế hoạch, Memory Bank và Rules (hiện tại).
- Giai đoạn 2 (khi người dùng xác nhận triển khai): Code ứng dụng Desktop GUI, chạy kiểm thử.
- Giai đoạn 3 (sau khi người dùng xác nhận ổn): Đóng gói thành file `.exe` độc lập cho Windows.
