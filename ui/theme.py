"""Shared design tokens supporting 3 curated themes (Light Blue, Dark Blue, Dark Indigo)."""

from __future__ import annotations

THEME_ORDER = ("light_blue", "dark_blue", "dark_indigo")
THEME_LABELS = {
    "light_blue": "Daylight",
    "dark_blue": "Stage Dark",
    "dark_indigo": "Midnight Studio",
}
LABEL_TO_THEME_ID = {label: key for key, label in THEME_LABELS.items()}

THEMES: dict[str, dict[str, str]] = {
    "light_blue": {
        "APPEARANCE_MODE": "light",
        "BG_APP": "#F8FAFC",
        "BG_SURFACE": "#FFFFFF",
        "BG_SUBTLE": "#F1F5F9",
        "BG_HOVER": "#E2E8F0",
        "BG_SELECTED": "#DBEAFE",
        "BG_ROW_SELECTED": "#EFF6FF",
        "BG_EDITOR": "#FFFFFF",
        "BG_PREVIEW": "#F8FAFC",
        "BORDER": "#CBD5E1",
        "BORDER_LIGHT": "#E2E8F0",
        "TEXT_PRIMARY": "#0F172A",
        "TEXT_SECONDARY": "#475569",
        "TEXT_MUTED": "#64748B",
        "ACCENT": "#1D4ED8",
        "ACCENT_HOVER": "#1E40AF",
        "ACCENT_TEXT": "#FFFFFF",
        "SUCCESS": "#15803D",
        "SUCCESS_BG": "#DCFCE7",
        "SUCCESS_HOVER": "#BBF7D0",
        "SUCCESS_BORDER": "#86EFAC",
        "WARNING": "#B45309",
        "WARNING_BG": "#FEF3C7",
        "WARNING_HOVER": "#FDE68A",
        "WARNING_BORDER": "#F59E0B",
        "DANGER": "#B91C1C",
        "DANGER_HOVER": "#991B1B",
        "DANGER_BG": "#FEE2E2",
        "DANGER_BORDER": "#FCA5A5",
    },
    "dark_blue": {
        "APPEARANCE_MODE": "dark",
        "BG_APP": "#0F172A",
        "BG_SURFACE": "#1E293B",
        "BG_SUBTLE": "#263449",
        "BG_HOVER": "#334155",
        "BG_SELECTED": "#1E3A5F",
        "BG_ROW_SELECTED": "#172B47",
        "BG_EDITOR": "#0B1220",
        "BG_PREVIEW": "#162133",
        "BORDER": "#3B4D66",
        "BORDER_LIGHT": "#283548",
        "TEXT_PRIMARY": "#F8FAFC",
        "TEXT_SECONDARY": "#CBD5E1",
        "TEXT_MUTED": "#94A3B8",
        "ACCENT": "#3B82F6",
        "ACCENT_HOVER": "#2563EB",
        "ACCENT_TEXT": "#FFFFFF",
        "SUCCESS": "#86EFAC",
        "SUCCESS_BG": "#14532D",
        "SUCCESS_HOVER": "#166534",
        "SUCCESS_BORDER": "#16A34A",
        "WARNING": "#FDE68A",
        "WARNING_BG": "#451A03",
        "WARNING_HOVER": "#78350F",
        "WARNING_BORDER": "#D97706",
        "DANGER": "#FCA5A5",
        "DANGER_HOVER": "#F87171",
        "DANGER_BG": "#450A0A",
        "DANGER_BORDER": "#991B1B",
    },
    "dark_indigo": {
        "APPEARANCE_MODE": "dark",
        "BG_APP": "#111116",
        "BG_SURFACE": "#1B1B24",
        "BG_SUBTLE": "#252533",
        "BG_HOVER": "#323244",
        "BG_SELECTED": "#272343",
        "BG_ROW_SELECTED": "#211D38",
        "BG_EDITOR": "#0D0D12",
        "BG_PREVIEW": "#16161F",
        "BORDER": "#3B3B50",
        "BORDER_LIGHT": "#272736",
        "TEXT_PRIMARY": "#F4F4F5",
        "TEXT_SECONDARY": "#C4C4D4",
        "TEXT_MUTED": "#8E8EA3",
        "ACCENT": "#6366F1",
        "ACCENT_HOVER": "#4F46E5",
        "ACCENT_TEXT": "#FFFFFF",
        "SUCCESS": "#86EFAC",
        "SUCCESS_BG": "#14532D",
        "SUCCESS_HOVER": "#166534",
        "SUCCESS_BORDER": "#16A34A",
        "WARNING": "#FDE68A",
        "WARNING_BG": "#451A03",
        "WARNING_HOVER": "#78350F",
        "WARNING_BORDER": "#D97706",
        "DANGER": "#FCA5A5",
        "DANGER_HOVER": "#F87171",
        "DANGER_BG": "#450A0A",
        "DANGER_BORDER": "#991B1B",
    },
}

CURRENT_THEME_ID = "light_blue"
APPEARANCE_MODE = "light"

BG_APP = "#F8FAFC"
BG_SURFACE = "#FFFFFF"
BG_SUBTLE = "#F1F5F9"
BG_HOVER = "#E2E8F0"
BG_SELECTED = "#DBEAFE"
BG_ROW_SELECTED = "#EFF6FF"
BG_EDITOR = "#FFFFFF"
BG_PREVIEW = "#F8FAFC"

BORDER = "#CBD5E1"
BORDER_LIGHT = "#E2E8F0"

TEXT_PRIMARY = "#0F172A"
TEXT_SECONDARY = "#475569"
TEXT_MUTED = "#64748B"

ACCENT = "#1D4ED8"
ACCENT_HOVER = "#1E40AF"
ACCENT_TEXT = "#FFFFFF"

SUCCESS = "#15803D"
SUCCESS_BG = "#DCFCE7"
SUCCESS_HOVER = "#BBF7D0"
SUCCESS_BORDER = "#86EFAC"
WARNING = "#B45309"
WARNING_BG = "#FEF3C7"
WARNING_HOVER = "#FDE68A"
WARNING_BORDER = "#F59E0B"
DANGER = "#B91C1C"
DANGER_HOVER = "#991B1B"
DANGER_BG = "#FEE2E2"
DANGER_BORDER = "#FCA5A5"

FONT_UI = "Segoe UI"
FONT_WORD_PREVIEW = "Times New Roman"

EDGE_PAD = 22
GAP = 10
RADIUS = 8


def apply_theme(theme_id: str) -> str:
    """Switch module-level design tokens to the requested theme and return its normalized id."""
    global CURRENT_THEME_ID
    normalized = theme_id if theme_id in THEMES else "light_blue"
    CURRENT_THEME_ID = normalized
    palette = THEMES[normalized]
    module_globals = globals()
    for token_name, value in palette.items():
        module_globals[token_name] = value
    return normalized


def next_theme_id(current_id: str | None = None) -> str:
    """Return the next theme id in THEME_ORDER for quick cycling."""
    cur = current_id if current_id in THEME_ORDER else CURRENT_THEME_ID
    idx = THEME_ORDER.index(cur)
    return THEME_ORDER[(idx + 1) % len(THEME_ORDER)]


def status_color(kind: str) -> str:
    """Resolve a semantic status kind ('neutral', 'accent', 'success', 'warning', 'danger') to current theme hex."""
    if kind == "accent":
        return ACCENT
    if kind == "success":
        return SUCCESS
    if kind == "warning":
        return WARNING
    if kind == "danger":
        return DANGER
    return TEXT_SECONDARY


def install_autohide_scrollable_frame_scrollbar(
    scroll_frame, orientation: str = "vertical"
) -> None:
    """Show a CTkScrollableFrame's scrollbar only when its content actually overflows."""
    canvas = getattr(scroll_frame, "_parent_canvas", None)
    scrollbar = getattr(scroll_frame, "_scrollbar", None)
    if canvas is None or scrollbar is None:
        return

    def _on_scroll(first: str, last: str) -> None:
        scrollbar.set(first, last)
        try:
            span = float(last) - float(first)
            needs_scroll = 0.0 < span < 0.999
        except (TypeError, ValueError):
            needs_scroll = False
        if needs_scroll:
            if not scrollbar.winfo_ismapped():
                scrollbar.grid()
        else:
            if scrollbar.winfo_ismapped():
                scrollbar.grid_remove()

    if orientation == "horizontal":
        canvas.configure(xscrollcommand=_on_scroll)
    else:
        canvas.configure(yscrollcommand=_on_scroll)
    scrollbar.grid_remove()


def sync_scrollable_frame_theme(
    scroll_frame, *, fg_color: str, border_color: str | None = None
) -> None:
    """Retheme a CTkScrollableFrame including its underlying Tk canvas and scrollbar."""
    kwargs = {
        "fg_color": fg_color,
        "scrollbar_button_color": BORDER,
        "scrollbar_button_hover_color": TEXT_MUTED,
    }
    if border_color is not None:
        kwargs["border_color"] = border_color
    scroll_frame.configure(**kwargs)
    parent_canvas = getattr(scroll_frame, "_parent_canvas", None)
    if parent_canvas is not None:
        try:
            parent_canvas.configure(bg=fg_color)
        except Exception:
            pass
    parent_frame = getattr(scroll_frame, "_parent_frame", None)
    if parent_frame is not None:
        try:
            if border_color is not None:
                parent_frame.configure(fg_color=fg_color, border_color=border_color)
            else:
                parent_frame.configure(fg_color=fg_color)
        except Exception:
            pass


def sync_segmented_button_theme(seg) -> None:
    """Retheme a CTkSegmentedButton including internal child buttons' corner bg_color."""
    seg.configure(
        fg_color=BG_SUBTLE,
        selected_color=BG_SURFACE,
        selected_hover_color=BG_SURFACE,
        unselected_color=BG_SUBTLE,
        unselected_hover_color=BG_HOVER,
        text_color=TEXT_PRIMARY,
    )
    buttons_dict = getattr(seg, "_buttons_dict", None)
    if isinstance(buttons_dict, dict):
        for btn in buttons_dict.values():
            try:
                btn.configure(bg_color=BG_SUBTLE)
            except Exception:
                pass


def _propagate_bg_no_draw(parent, bg_color: str) -> None:
    """Update _bg_color and Tk canvas bg on descendants without triggering redundant _draw() calls."""
    import customtkinter as ctk

    for child in parent.winfo_children():
        if not isinstance(child, ctk.CTkBaseClass):
            continue
        child._bg_color = bg_color
        canvas = getattr(child, "_canvas", None)
        if canvas is not None:
            try:
                canvas.configure(bg=bg_color)
            except Exception:
                pass
        if isinstance(child, ctk.CTkFrame) and getattr(child, "_fg_color", None) == "transparent":
            try:
                child._draw(no_color_updates=False)
            except Exception:
                pass
            _propagate_bg_no_draw(child, bg_color)


def retheme_frame_fast(
    frame, *, fg_color: str, border_color: str | None = None, bg_color: str | None = None
) -> None:
    """Retheme a CTkFrame in a single _draw() pass without cascading redundant child redraws."""
    if bg_color is not None:
        frame._bg_color = bg_color
    frame._fg_color = frame._check_color_type(fg_color, transparency=True)
    if border_color is not None:
        frame._border_color = frame._check_color_type(border_color)
    if fg_color != "transparent":
        _propagate_bg_no_draw(frame, fg_color)
    elif bg_color is not None:
        _propagate_bg_no_draw(frame, bg_color)
    frame._draw(no_color_updates=False)


def install_autohide_text_scrollbar(text_widgets, scrollbar):
    """Show a vertical CTkScrollbar only when at least one paired tk.Text overflows."""
    widgets = tuple(text_widgets) if isinstance(text_widgets, (list, tuple)) else (text_widgets,)
    spans: dict[int, tuple[float, float]] = {i: (0.0, 1.0) for i in range(len(widgets))}

    def _sync_visibility() -> None:
        needs_scroll = any(0.0 < (last - first) < 0.999 for first, last in spans.values())
        if needs_scroll:
            if not scrollbar.winfo_ismapped():
                scrollbar.grid()
        else:
            if scrollbar.winfo_ismapped():
                scrollbar.grid_remove()

    def _make_handler(idx: int):
        def _on_yscroll(first: str, last: str) -> None:
            try:
                f_val, l_val = float(first), float(last)
            except (TypeError, ValueError):
                f_val, l_val = 0.0, 1.0
            spans[idx] = (f_val, l_val)
            # Forward the tightest span so thumb size matches the tallest overflowing column
            active_first, active_last = min(spans.values(), key=lambda pair: pair[1] - pair[0])
            scrollbar.set(active_first, active_last)
            _sync_visibility()

        return _on_yscroll

    for idx, widget in enumerate(widgets):
        widget.configure(yscrollcommand=_make_handler(idx))
    scrollbar.grid_remove()
    return _sync_visibility


def center_toplevel_on_parent(window, master, width: int, height: int) -> None:
    """Position a dialog centered over its parent window, clamped inside the screen."""
    try:
        parent = master.winfo_toplevel()
        parent.update_idletasks()
        px = parent.winfo_rootx()
        py = parent.winfo_rooty()
        pw = parent.winfo_width()
        ph = parent.winfo_height()
        if pw > 1 and ph > 1:
            x = px + (pw - width) // 2
            y = py + (ph - height) // 2
        else:
            x = (window.winfo_screenwidth() - width) // 2
            y = (window.winfo_screenheight() - height) // 2
        max_x = max(0, window.winfo_screenwidth() - width)
        max_y = max(0, window.winfo_screenheight() - height)
        x = max(0, min(x, max_x))
        y = max(0, min(y, max_y))
        window.geometry(f"{width}x{height}+{x}+{y}")
    except Exception:
        window.geometry(f"{width}x{height}")


def format_file_save_error(
    exc: Exception, target_path=None, app_label: str = "ứng dụng khác"
) -> str:
    """Translate OS/COM file-locking errors into clear, actionable Vietnamese messages."""
    raw = str(exc or "").strip()
    low = raw.lower()
    fname = getattr(target_path, "name", None) or (str(target_path) if target_path else "đầu ra")

    is_locked = (
        isinstance(exc, PermissionError)
        or getattr(exc, "errno", None) == 13
        or "permission denied" in low
        or "access is denied" in low
        or "being used by another process" in low
        or "sharing violation" in low
        or "read-only" in low
        or "0x80030020" in low
        or "0x80070020" in low
    )
    if is_locked:
        return (
            f"Không thể ghi đè file '{fname}' vì file đang được mở trong {app_label} "
            f"(hoặc ứng dụng khác).\n\n"
            f"Vui lòng đóng file đó rồi xuất lại, hoặc đổi sang tên file khác."
        )

    if isinstance(exc, FileNotFoundError) or getattr(exc, "errno", None) == 2:
        return (
            f"Không tìm thấy thư mục lưu cho file '{fname}'. "
            f"Vui lòng kiểm tra hoặc chọn lại thư mục lưu."
        )

    return raw or f"Không thể lưu file '{fname}'."
