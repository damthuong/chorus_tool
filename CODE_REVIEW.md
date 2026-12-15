# Báo Cáo Review Code — `tool_slide`

**Ngày review:** 2026-12-15  
**Kết quả kiểm thử:** `22/22 passed` (chạy qua `.\.venv\Scripts\python.exe -m pytest -v`)

---

## 1. Điểm mạnh hiện tại
- **Kiến trúc tách biệt & cô lập tốt:** `core/` độc lập hoàn toàn với `ui/`; tính năng Ghép PowerPoint (`ppt_*`) không phụ thuộc chéo với Xóa Hợp Âm & Xuất Word (`chord_*`, `word_exporter.py`).
- **Core Word & Hợp âm ổn định:** [chord_cleaner.py](file:///d:/CODE/python/tool_slide/core/chord_cleaner.py) và [word_exporter.py](file:///d:/CODE/python/tool_slide/core/word_exporter.py) xử lý tốt font tiếng Việt (`w:rFonts`), phân trang từng bài và Continuous Section Break 2 cột.
- **Tối ưu giao diện tốt:** Tái sử dụng widget dòng/card/pill ([ppt_tab.py](file:///d:/CODE/python/tool_slide/ui/ppt_tab.py#L824-L898), [chord_tab.py](file:///d:/CODE/python/tool_slide/ui/chord_tab.py#L571-L601)) giúp tránh nháy UI; xử lý an toàn handle ảnh Tk trong `_configure_preview_card_image`.
- **Bộ kiểm thử bao phủ tốt:** Có unit test, COM end-to-end test và UI smoke test (`22/22 pass`).

---

## 2. Xác nhận hành vi chọn nền từ Preview
Khi chọn một thumbnail slide đầu tiên rồi bấm **Ghép PowerPoint**, **toàn bộ các slide** trong file đích sẽ được áp chung ảnh nền của slide 1 đó (đã xóa text ở shape cấp 1, giữ nguyên nội dung/chữ gốc từng slide).

**Các trường hợp ngoại lệ hiện có:**
1. Slide 1 được chọn có chữ nằm trong **Group** hoặc **Table** → chữ đó chưa bị xóa nên sẽ dính vào ảnh nền trên mọi slide.
2. Slide đích có hình nền phủ toàn màn hình nằm trong **Group** → code bỏ qua Group khi dọn nền cũ nên nền cũ vẫn che mất nền mới.
3. Màu chữ của từng slide không tự đổi theo độ sáng/tối của nền mới.
4. Các file khác tỷ lệ khung hình (4:3 vs 16:9) → ảnh nền bị kéo giãn theo kích thước slide đích.

---

## 3. Danh sách vấn đề phát hiện

### A. Rủi ro cao / Bug
| # | Vấn đề | Vị trí | Ảnh hưởng |
|---|---|---|---|
| 1 | `merge_presentations` tự mở PowerPoint COM riêng thay vì dùng `run_in_ppt_worker` | [ppt_merger.py](file:///d:/CODE/python/tool_slide/core/ppt_merger.py#L343-L432) | Xung đột nếu preview đang chạy song song (`RPC_E_DISCONNECTED`), mất lợi ích warm worker, dễ treo `POWERPNT.EXE`. |
| 2 | File tạm `.__tmp_merge_*.pptx` không được xóa khi ghép lỗi | [ppt_merger.py](file:///d:/CODE/python/tool_slide/core/ppt_merger.py#L324) | Sót file rác trên đĩa nếu `same_as_source=True` và xảy ra exception. |
| 3 | `_clear_slide_text_shapes` không đệ quy vào Group / Table | [ppt_preview.py](file:///d:/CODE/python/tool_slide/core/ppt_preview.py#L478-L486) | Dính chữ trong Group/Table vào ảnh nền trích xuất. |
| 4 | `_apply_background_image` vừa set `Background.Fill` vừa `AddPicture` 1920px vào từng slide | [ppt_merger.py](file:///d:/CODE/python/tool_slide/core/ppt_merger.py#L264-L299) | File đích phình dung lượng khi nhiều slide; có thể xóa nhầm ảnh minh họa full-slide không có chữ; kéo giãn nếu khác tỷ lệ khung hình. |
| 5 | Worker thread gọi `self.after(0, ...)` không kiểm tra `winfo_exists()` / `TclError`; `_close_app()` chặn UI thread khi chờ COM shutdown | [ppt_tab.py](file:///d:/CODE/python/tool_slide/ui/ppt_tab.py#L622-L632), [ppt_tab.py](file:///d:/CODE/python/tool_slide/ui/ppt_tab.py#L1022-L1032), [app.py](file:///d:/CODE/python/tool_slide/ui/app.py#L96-L98) | Lỗi Tk hoặc đơ tối đa 5s nếu đóng app lúc đang render/ghép. |
| 6 | `SlidePreviewDialog._show_slide` ghi đè `_main_img_ref` trước khi `configure(image=...)` | [ppt_tab.py](file:///d:/CODE/python/tool_slide/ui/ppt_tab.py#L199-L200) | Tiềm ẩn lỗi Tk `pyimage doesn't exist` khi chuyển slide. |

### B. Mức trung bình (Edge cases & UX)
- **Mất ảnh nền riêng của slide nguồn (chế độ ghép mặc định):** [ppt_merger.py](file:///d:/CODE/python/tool_slide/core/ppt_merger.py#L94-L115) chỉ khôi phục `Solid` (`Type == 1`) và `Gradient` (`Type == 3`), bỏ qua `Picture` (`Type == 6`) khi `FollowMasterBackground == 0`.
- **Chưa kiểm tra ký tự cấm trong tên file đầu ra:** [ppt_tab.py](file:///d:/CODE/python/tool_slide/ui/ppt_tab.py#L979-L987) và [chord_tab.py](file:///d:/CODE/python/tool_slide/ui/chord_tab.py#L806-L813) chưa chặn `\ / : * ? " < > |`.
- **Reconfigure tag thừa trên mỗi phím gõ (Tab 2):** [chord_tab.py](file:///d:/CODE/python/tool_slide/ui/chord_tab.py#L731) gọi `_configure_preview_tags()` trong `_update_preview()` dù font không đổi.
- **Chạy `pytest.exe` trực tiếp lỗi `ModuleNotFoundError: No module named 'core'`:** Thiếu `pytest.ini` / `pyproject.toml` với `pythonpath = .`.

### C. Dọn dẹp & Bảo trì
- **~600 dòng code Slide Master cũ không còn dùng trên UI:** [ppt_preview.py](file:///d:/CODE/python/tool_slide/core/ppt_preview.py#L21-L464) và [ppt_merger.py](file:///d:/CODE/python/tool_slide/core/ppt_merger.py#L13-L262).
- **Cache ảnh không tự dọn:** `%TEMP%/tool_slide_cache/first_slide_preview` tích tụ dần các file PNG `1920×1080`.
- **Tài liệu chưa đồng bộ:** [productContext.md](file:///d:/CODE/python/tool_slide/memory-bank/productContext.md#L21) vẫn ghi thumbnail chỉ để tham khảo.
- **Đóng gói `.exe` sau này:** Code tương thích tốt với `PyInstaller`, chỉ cần thêm `--collect-all customtkinter`.

---

## 4. Kế hoạch sửa đề xuất (Phân theo mức độ ảnh hưởng)

### Nhóm 1 — An toàn tuyệt đối (không đổi logic chạy / không ảnh hưởng Tab 2) — **ĐÃ HOÀN THÀNH**
- [x] Chuyển `merge_presentations` sang dùng `run_in_ppt_worker` + dọn `working_out` trong `finally` nếu lỗi.
- [x] Xóa đệ quy text trong `Group` và `Table` ở `_clear_slide_text_shapes`.
- [x] Bảo vệ `self.after()` bằng kiểm tra `winfo_exists()` / bắt `TclError`; ẩn cửa sổ tức thì lúc thoát.
- [x] Sửa thứ tự gán `self._main_img_ref` trong `SlidePreviewDialog._show_slide`.
- [x] Kiểm tra ký tự cấm Windows trong tên file đầu ra ở cả Tab 1 và Tab 2.
- [x] Chỉ gọi `_configure_preview_tags()` ở Tab 2 khi khởi tạo hoặc khi đổi font.
- [x] Thêm `pytest.ini` với `pythonpath = .`.

### Nhóm 2 — Cần cân nhắc trước khi sửa (có thay đổi nhẹ hành vi)
- [ ] Quyết định giữ hay xóa ~600 dòng code Slide Master cũ (`MasterOverrideSpec`, `extract_slide_masters`).
- [ ] Xử lý khác tỷ lệ khung hình (giữ nguyên kéo giãn hay đổi sang crop-to-fill).
- [ ] Xử lý Group nền full-slide trên slide đích (chỉ xóa nếu cả Group không có text).
