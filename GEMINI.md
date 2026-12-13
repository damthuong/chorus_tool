---
description: Quy tắc làm việc cốt lõi và hướng dẫn sử dụng Memory Bank cho dự án tool_slide
---

# Quy Tắc Dự Án `tool_slide`

## 1. Quy Trình Làm Việc (Bắt Buộc)
- **Đọc Memory Bank trước khi làm việc:** Đầu mỗi phiên mới, luôn đọc các file trong `memory-bank/` (tối thiểu `activeContext.md`, `progress.md`, `productContext.md`, `systemPatterns.md`) trước khi đề xuất hay sửa đổi bất kỳ nội dung nào.
- **Lên kế hoạch trước, chỉ code khi có lệnh:** Nếu người dùng yêu cầu lên kế hoạch hoặc thảo luận, **tuyệt đối chỉ lập/cập nhật kế hoạch**, không tự ý tạo file code, cài thư viện hay tạo `.venv` cho đến khi người dùng ra lệnh bắt đầu triển khai rõ ràng.
- **Cập nhật Memory Bank:** Sau mỗi bước thay đổi kế hoạch hoặc hoàn thành một giai đoạn code, cập nhật lại `memory-bank/activeContext.md` và `memory-bank/progress.md`.
- **Ngôn ngữ phản hồi:** Trả lời bằng tiếng Việt ngắn gọn, rõ ràng, đi thẳng vào trọng tâm.

## 2. Nguyên Tắc Thiết Kế & Code (Khi Được Phép Triển Khai)
- Tuân thủ đầy đủ các quy chuẩn đã chốt trong `.agents/rules/project-conventions.md`.
- **Bảo toàn tính năng sẵn có (Không gây lỗi hồi quy):** Khi người dùng yêu cầu **thêm, sửa hoặc xóa một tính năng**, tuyệt đối **không được làm ảnh hưởng hay thay đổi hành vi của các tính năng sẵn có trước đó**. Phải cô lập thay đổi trong đúng module/tab liên quan và chạy kiểm thử lại toàn bộ tính năng hiện hữu sau khi sửa.
- Không tự ý thêm các tùy chọn phức tạp làm rối giao diện nếu người dùng đã yêu cầu tối giản.
- Giữ code tương thích với việc đóng gói thành `.exe` bằng `PyInstaller` ở giai đoạn cuối (chỉ đóng gói sau khi người dùng kiểm thử và xác nhận ổn).
