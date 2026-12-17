# Tech Context — Môi Trường & Thư Viện

## 1. Môi trường phát triển & chạy ứng dụng
- **Hệ điều hành:** Windows 10/11 (Windows PowerShell 5.1)
- **Thư mục dự án:** `d:\CODE\python\tool_slide`
- **Python:** `Python 3.10.0` (môi trường ảo `.venv`)
- **Microsoft Office:** Microsoft PowerPoint & Microsoft Word Office 16 (yêu cầu cho `pywin32` COM Automation và test End-to-End).

## 2. Thư viện chính (`requirements.txt`)
- `customtkinter>=5.2.2`: Giao diện Desktop 3 tab, 3 theme.
- `pywin32>=306`: Điều khiển PowerPoint/Word qua COM Automation.
- `python-docx>=1.1.0`: Tạo và định dạng file Microsoft Word (`.docx`).
- `Pillow>=10.0.0`: Xử lý ảnh nền, render Live Slide Stage 16:9, đo kích thước font Word A4 và tạo bộ icon.
- `certifi>=2024.0.0`: Kho chứng chỉ SSL chuẩn cho tính năng tự kiểm tra & cập nhật từ GitHub trên Windows.
- `pytest>=8.0.0,<9.0.0`: Bộ kiểm thử tự động (55 test).
- `pyinstaller`: Đóng gói thành `dist/ToolSlide.exe` qua `build_exe.py` (tích hợp bản vá CPython 3.10.0 `bpo-45392`).
