from __future__ import annotations

import gc
from pathlib import Path
import weakref

from PIL import Image

import core.ppt_preview as preview
from ui.ppt_tab import _configure_preview_card_image


class _FakeSlide:
    def __init__(self, color):
        self.color = color
        self.export_calls = 0
        self.Shapes = type("Shapes", (), {"Count": 0})()

    def Export(self, path, _format, width, height):
        self.export_calls += 1
        Image.new("RGB", (width, height), self.color).save(path)


class _FakeSlides:
    Count = 1

    def __init__(self, slide):
        self.slide = slide

    def __call__(self, index):
        assert index == 1
        return self.slide


class _FakePresentation:
    def __init__(self, slide):
        self.PageSetup = type("PageSetup", (), {"SlideWidth": 960.0, "SlideHeight": 540.0})()
        self.Slides = _FakeSlides(slide)
        self.closed = False

    def Close(self):
        self.closed = True


class _FakePowerPoint:
    def __init__(self):
        self.slides: dict[str, _FakeSlide] = {}
        self.opens: list[str] = []
        self.Presentations = self

    def Open(self, path, **_kwargs):
        self.opens.append(path)
        slide = self.slides.setdefault(path, _FakeSlide((20, 83, 45)))
        return _FakePresentation(slide)


def test_first_slide_preview_exports_page_one_and_reuses_cache(tmp_path: Path, monkeypatch):
    source = tmp_path / "source.pptx"
    source.write_bytes(b"deck bytes")
    ppt = _FakePowerPoint()
    monkeypatch.setattr(preview, "run_in_ppt_worker", lambda job: job(ppt))
    cache = tmp_path / "cache"

    first = preview.render_first_slide_previews([source], cache, width=320)

    assert len(first) == 1
    assert first[0].thumbnail_path is not None
    assert first[0].background_path is not None
    assert first[0].error == ""
    assert len(ppt.opens) == 1
    assert Path(ppt.opens[0]).name.startswith(".__first_slide_source_")
    assert source.read_bytes() == b"deck bytes"
    assert not Path(ppt.opens[0]).exists()
    with Image.open(first[0].thumbnail_path) as image:
        assert image.size == (320, 180)
        assert image.getpixel((0, 0)) == (20, 83, 45)
    with Image.open(first[0].background_path) as image:
        assert image.size == (1920, 1080)

    monkeypatch.setattr(
        preview,
        "run_in_ppt_worker",
        lambda _job: (_ for _ in ()).throw(AssertionError("cache should skip PowerPoint")),
    )
    second = preview.render_first_slide_previews([source], cache, width=320)
    assert second[0].thumbnail_path == first[0].thumbnail_path
    assert second[0].background_path == first[0].background_path


def test_first_slide_preview_reports_file_error_without_dropping_other_cards(tmp_path: Path, monkeypatch):
    good = tmp_path / "good.pptx"
    bad = tmp_path / "bad.pptx"
    good.write_bytes(b"good")
    bad.write_bytes(b"bad")
    ppt = _FakePowerPoint()
    original_open = ppt.Open

    def open_with_one_bad_file(path, **kwargs):
        if Path(path).name.startswith(".__first_slide_bad_"):
            raise OSError("unreadable presentation")
        return original_open(path, **kwargs)

    ppt.Open = open_with_one_bad_file
    monkeypatch.setattr(preview, "run_in_ppt_worker", lambda job: job(ppt))

    results = preview.render_first_slide_previews([good, bad], tmp_path / "cache")

    assert results[0].thumbnail_path is not None
    assert results[1].thumbnail_path is None
    assert "unreadable presentation" in results[1].error


def test_clearing_preview_keeps_previous_tk_image_alive_until_reconfigured():
    class FakeImage:
        pass

    class FakeLabel:
        def __init__(self, old_image_ref):
            self.old_image_ref = old_image_ref
            self.text = ""
            self.configurations = []

        def configure(self, **kwargs):
            gc.collect()
            assert self.old_image_ref() is not None
            self.configurations.append(kwargs)
            if "image" in kwargs:
                self.image_name = kwargs["image"]
            if "text" in kwargs:
                self.text = kwargs["text"]

    old_image = FakeImage()
    old_image_ref = weakref.ref(old_image)
    card = {"image_ref": old_image, "image": FakeLabel(old_image_ref)}
    del old_image

    _configure_preview_card_image(card, None, "Đang tạo preview...")
    gc.collect()

    assert card["image_ref"] is None
    assert card["image"].image_name == ""
    assert card["image"].text == "Đang tạo preview..."
    assert card["image"].configurations == [
        {"image": ""},
        {"text": "Đang tạo preview..."},
    ]
    assert old_image_ref() is None


def test_clear_slide_text_shapes_clears_grouped_and_table_text():
    class FakeTextRange:
        def __init__(self, text: str):
            self.Text = text

    class FakeTextFrame:
        def __init__(self, text: str):
            self.HasText = bool(text)
            self.TextRange = FakeTextRange(text)

    class FakeShape:
        def __init__(self, text: str = "", *, shape_type: int = 1, group_items=None, table=None):
            self.Type = shape_type
            self.HasTextFrame = bool(text)
            if text:
                self.TextFrame = FakeTextFrame(text)
            self.HasTable = table is not None
            if table is not None:
                self.Table = table
            if group_items is not None:
                self.GroupItems = _Collection(group_items)

    class _Collection:
        def __init__(self, items):
            self._items = items
            self.Count = len(items)

        def __call__(self, index):
            return self._items[index - 1]

    class FakeTable:
        def __init__(self, cells):
            self._cells = cells
            self.Rows = type("Rows", (), {"Count": len(cells)})()
            self.Columns = type("Cols", (), {"Count": len(cells[0])})()

        def Cell(self, r, c):
            return type("Cell", (), {"Shape": self._cells[r - 1][c - 1]})()

    plain = FakeShape("Tiêu đề")
    grouped_leaf = FakeShape("Chữ trong group")
    nested_group = FakeShape(shape_type=6, group_items=[grouped_leaf])
    outer_group = FakeShape(shape_type=6, group_items=[nested_group])
    cell_shape = FakeShape("Chữ trong bảng")
    table_shape = FakeShape(table=FakeTable([[cell_shape]]))

    fake_slide = type("Slide", (), {"Shapes": _Collection([plain, outer_group, table_shape])})()
    preview._clear_slide_text_shapes(fake_slide)

    assert plain.TextFrame.TextRange.Text == ""
    assert grouped_leaf.TextFrame.TextRange.Text == ""
    assert cell_shape.TextFrame.TextRange.Text == ""
