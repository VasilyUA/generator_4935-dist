"""Розпізнавання сканів: порівняння з описками, сторінки документів, кеш і
справжнє розпізнавання українського тексту (пропускається, якщо бібліотек
чи моделі немає)."""

import os
from types import SimpleNamespace

import numpy as np
import pytest
from docx import Document
from docx.shared import Inches
from PIL import Image, ImageDraw, ImageFont

import content.ocr_engine as ocr
from content.ocr_engine import OcrBox, OcrPage, fold, fold_word

_FONT_PATH = "C:/Windows/Fonts/arial.ttf"


def _ocr_or_skip():
    reason = ocr.ocr_unavailable_reason()
    if reason:
        pytest.skip(reason)
    if not os.path.exists(_FONT_PATH):
        pytest.skip("немає шрифту Arial для тестового зображення")


def _text_image(lines, size=(1800, 140 * 5)):
    image = Image.new("RGB", size, "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype(_FONT_PATH, 48)
    for index, line in enumerate(lines):
        draw.text((60, 40 + index * 120), line, fill="black", font=font)
    return image


def test_fold_equates_typical_recognition_slips():
    assert fold("Військової піхоти") == fold("Вийськовой пихоти")
    assert fold("Подвір'я Ґанок Європа") == fold("подвиря ганок европа")
    assert fold_word("Щука") == fold_word("Шука")  # Щ на скані читається й як Ш
    assert fold("PAПOPT") == "рапорт"  # латинські двійники
    assert fold_word("Перший,") == "перший"
    assert fold_word("Іван-Франко") == "иван-франко"


def test_docx_images_come_in_document_order_without_small_ones(tmp_path):
    big_second = tmp_path / "b.png"
    big_first = tmp_path / "a.png"
    logo = tmp_path / "logo.png"
    Image.new("RGB", (800, 600), "white").save(big_first)
    Image.new("RGB", (900, 700), "white").save(big_second)
    Image.new("RGB", (60, 60), "white").save(logo)
    document = Document()
    document.add_picture(str(logo), width=Inches(0.5))
    document.add_picture(str(big_second), width=Inches(5))
    document.add_picture(str(big_first), width=Inches(5))
    path = str(tmp_path / "рапорт.docx")
    document.save(path)

    pages = ocr.document_page_images(path)

    assert [(number, image.size) for number, image in pages] == [(0, (900, 700)), (1, (800, 600))]


def test_photo_is_turned_by_its_exif_orientation(tmp_path):
    path = str(tmp_path / "фото.jpg")
    exif = Image.Exif()
    exif[0x0112] = 6  # повернуто на 90 градусів
    Image.new("RGB", (400, 300), "white").save(path, exif=exif)

    [(number, image)] = ocr.document_page_images(path)

    assert number == 0 and image.size == (300, 400)


def test_cached_page_is_read_back_and_not_recognized_again(tmp_path, monkeypatch):
    path = str(tmp_path / "фото.png")
    Image.new("RGB", (400, 300), "white").save(path)
    cache_dir = str(tmp_path / ".ocr")
    page = OcrPage(400, 300, [OcrBox("РАПОРТ", 1, 2, 3, 4, 0.9)], [OcrBox("РАПОРТ", 1, 2, 3, 4, 0.9)], 90)
    calls = []
    monkeypatch.setattr(ocr, "recognize_page", lambda image: calls.append(image.size) or page)

    first = ocr.recognize_document(path, cache_dir=cache_dir)
    second = ocr.recognize_document(path, cache_dir=cache_dir)
    only_first_page = ocr.recognize_document(path, cache_dir=cache_dir, page_numbers=[0])

    assert len(calls) == 1
    assert first == second == only_first_page == [(0, page)]


def test_fully_cached_document_is_not_even_rendered(tmp_path, monkeypatch):
    """Усі сторінки вже в кеші - сторінки документа не відтворюються (PDF -
    300 dpi, це теж секунди)."""
    path = str(tmp_path / "фото.png")
    Image.new("RGB", (400, 300), "white").save(path)
    cache_dir = str(tmp_path / ".ocr")
    page = OcrPage(400, 300, [], [], 0)
    monkeypatch.setattr(ocr, "recognize_page", lambda _image: page)
    ocr.recognize_document(path, cache_dir=cache_dir)

    def no_render(*_args, **_kwargs):
        raise AssertionError("сторінки не мали відтворюватися")

    monkeypatch.setattr(ocr, "document_page_images", no_render)

    assert ocr.recognize_document(path, cache_dir=cache_dir) == [(0, page)]


def test_cache_of_another_model_is_ignored(tmp_path):
    page = OcrPage(10, 10, [], [], 0)
    ocr.store_page(str(tmp_path), "abc", 0, page)
    assert ocr.cached_page(str(tmp_path), "abc", 0) == page

    monkey_model = ocr.REC_MODEL_FILE_NAME
    try:
        ocr.REC_MODEL_FILE_NAME = "інша_модель.onnx"
        assert ocr.cached_page(str(tmp_path), "abc", 0) is None
    finally:
        ocr.REC_MODEL_FILE_NAME = monkey_model


def test_lines_of_a_batch_go_to_the_model_one_at_a_time():
    """Пакет рядків - у модель по одному (onnxruntime рахує пакет у кілька
    разів довше), а відповідь - як для всього пакета разом."""
    sizes = []

    def infer_argmax(batch):
        sizes.append(len(batch))
        return batch.argmax(axis=-1), batch.max(axis=-1)

    session = SimpleNamespace(infer_argmax=infer_argmax)
    engine = SimpleNamespace(_load_rec_model=lambda: SimpleNamespace(session=session))
    batch = np.random.rand(3, 4, 5).astype(np.float32)

    ocr._one_line_at_a_time(engine)
    indices, scores = session.infer_argmax(batch)

    assert sizes == [1, 1, 1]
    assert (indices == batch.argmax(axis=-1)).all() and (scores == batch.max(axis=-1)).all()


def test_recognizes_ukrainian_text():
    _ocr_or_skip()
    image = _text_image(["РАПОРТ", "1. ПРИБУЛИ до складу сил та засобів", "солдат ПЕРШИЙ Перший Перший 14.12.2026",
                         "Змін не відбулося"])

    page = ocr.recognize_page(image)
    text = fold(page.text)

    assert page.rotation == 0
    assert "рапорт" in text and "прибули до складу" in text and "змин не видбулося" in text
    assert "14.12.2026" in page.text
    assert any(fold_word(word.text) == "перший" for word in page.words)


def test_page_is_recognized_after_a_table_cell():
    """RapidOCR запам'ятовує параметри виклику: після клітинки скан-відомості
    (без пошуку рядків) сторінка того самого запуску теж має розпізнатися."""
    _ocr_or_skip()
    import cv2
    cell = cv2.cvtColor(np.array(_text_image(["воп"], size=(200, 90))), cv2.COLOR_RGB2BGR)
    ocr.recognize_cell(cell)

    page = ocr.recognize_page(_text_image(["РАПОРТ", "ПРИБУЛИ ПЕРШИЙ Перший Перший"]))

    assert "рапорт" in fold(" ".join(line.text for line in page.lines))


def test_page_photographed_sideways_is_turned_back():
    _ocr_or_skip()
    image = _text_image(["РАПОРТ", "1. ПРИБУЛИ до складу сил та засобів", "2. ВИБУЛИ зі складу сил та засобів",
                         "Змін не відбулося"]).rotate(90, expand=True)

    page = ocr.recognize_page(image)

    assert page.rotation in (90, 270)
    assert "вибули зи складу" in fold(page.text)
