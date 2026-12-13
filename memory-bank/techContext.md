# Tech Context — Môi Trường & Thư Viện

## 1. Môi trường máy đã kiểm chứng
- **Hệ điều hành:** Windows (PowerShell 5.1)
- **Thư mục dự án:** `d:\CODE\python\tool_slide`
- **Python:** `Python 3.10.0`
- **Microsoft Office:** Có sẵn Microsoft PowerPoint Office 16 tại `C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE` (đảm bảo điều kiện chạy `pywin32` COM Automation).

## 2. Thư viện dự kiến sử dụng (`requirements.txt`)
- `customtkinter>=5.2.2`: Giao diện Desktop hiện đại cho Windows.
- `pywin32>=306`: Điều khiển Microsoft PowerPoint qua COM Automation.
- `python-docx>=1.1.0`: Tạo và định dạng file Microsoft Word (`.docx`).
- `pytest>=8.0.0`: Chạy unit test & kiểm thử tích hợp.
- `pyinstaller`: Đóng gói thành file `.exe` ở giai đoạn cuối (sau khi người dùng xác nhận ứng dụng đã ổn).
