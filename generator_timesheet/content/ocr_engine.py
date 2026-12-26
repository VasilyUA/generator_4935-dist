"""Розпізнавання тексту на сканах і фото українською - локально, без мережі.

RapidOCR (onnxruntime) з моделлю PaddleOCR PP-OCRv5 "eslav" (ocr_models/,
Apache-2.0; у словнику моделі є і ї є ґ '). Модель пошуку тексту йде в пакеті
rapidocr. Обидва шляхи задаються явно, тож нічого не завантажується з мережі.
Бібліотеки ставить START.bat (requirements.txt); якщо їх чи моделі немає,
ocr_unavailable_reason() каже чому, і скани йдуть у "Не перевірено".

Перевірено на реальних сканах рапортів і відомостей (12-15.12.2026): ПІБ і
дати читаються точно, але бувають описки і->и, ї->й - тому порівнюємо через
fold(). Сторінка - секунди, тож результат кешується за вмістом файлу (index -
у constants.OCR_CACHE_DIR, без теки - у теці .ocr поруч з файлом): повторна
звірка миттєва."""

import hashlib
import io
import json
import logging
import os
import posixpath
import re
import time
import zipfile
from dataclasses import dataclass

OCR_MODELS_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "ocr_models")
REC_MODEL_FILE_NAME = "eslav_PP-OCRv5_rec_mobile.onnx"
CACHE_DIR_NAME = ".ocr"
# Змінюється разом з форматом кешу чи налаштуваннями розпізнавання - тоді
# старі записи кешу ігноруються.
_CACHE_VERSION = 2
_RENDER_DPI = 300
IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp")
# Картинки, менші за це з обох боків, у Word - емблеми, підписи, печатки.
_MIN_DOCX_IMAGE_SIDE = 300
# Сторінка вважається прочитаною, якщо впевнено розпізнано стільки літер у
# кириличних словах; інакше пробуємо її повернути (фото боком чи догори
# дриґом).
_GOOD_PAGE_LETTERS = 60
_ROTATIONS = (0, 90, 270, 180)

_LATIN_TO_CYRILLIC = str.maketrans({
    "a": "а", "A": "А", "B": "В", "c": "с", "C": "С", "e": "е", "E": "Е", "H": "Н", "i": "і", "I": "І",
    "k": "к", "K": "К", "M": "М", "o": "о", "O": "О", "p": "р", "P": "Р", "T": "Т", "x": "х", "X": "Х",
    "y": "у", "Y": "У", "’": "'", "ʼ": "'", "`": "'", "‘": "'",
})
# Описки моделі (і->и, ї->й, щ->ш - на реальному скані прізвище на Щ
# прочитано з Ш) та російські й білоруські літери її словника.
_FOLD = str.maketrans({"і": "и", "ы": "и", "ї": "й", "є": "е", "э": "е", "ё": "е", "ґ": "г", "ў": "у", "щ": "ш",
                       "'": None})
_CYRILLIC_WORD_RE = re.compile(r"[а-яіїєґ']{3,}")


class OcrUnavailable(Exception):
    """Розпізнавання недоступне (немає бібліотек, моделі чи Visual C++ Runtime)."""


@dataclass(frozen=True)
class OcrBox:
    """Слово чи рядок тексту з рамкою (пікселі сторінки) і впевненістю 0..1."""
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    score: float

    @property
    def cx(self):
        return (self.x0 + self.x1) / 2

    @property
    def cy(self):
        return (self.y0 + self.y1) / 2

    @property
    def height(self):
        return max(self.y1 - self.y0, 8.0)


@dataclass
class OcrPage:
    """Розпізнана сторінка. rotation - на скільки градусів проти годинникової
    стрілки повернуто зображення перед розпізнаванням (координати - для
    повернутого зображення)."""
    width: int
    height: int
    lines: list
    words: list
    rotation: int = 0

    @property
    def text(self):
        return "\n".join(line.text for line in self.lines)


def fold(text):
    """Текст для порівнянь: латинські двійники -> кирилиця, нижній регістр,
    і/и, ї/й, є/е, ґ/г, щ/ш прирівняно, без апострофів."""
    return str(text or "").translate(_LATIN_TO_CYRILLIC).lower().translate(_FOLD)


def fold_word(text):
    """fold() лише з літер і дефіса - для порівняння окремих слів (ПІБ)."""
    return re.sub(r"[^а-я\-]", "", fold(text)).strip("-")


# ---------------------------------------------------------------- двигун

_engine = None
_unavailable_reason = None
_BELOW_NORMAL_PRIORITY_CLASS = 0x4000


def _lower_process_priority():
    """Пріоритет процесу - нижче звичайного (Windows). Розпізнавання займає
    всі ядра, і без цього комп'ютер підвисав для інших програм; коли інші
    програми процесор не займають, розпізнавання йде так само швидко."""
    if os.name != "nt":
        return
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        kernel32.SetPriorityClass(kernel32.GetCurrentProcess(), _BELOW_NORMAL_PRIORITY_CLASS)
    except (AttributeError, OSError):
        pass


def _one_line_at_a_time(engine):
    """Рядки пакета (rec_batch_num, 6) - у модель розпізнавання по одному.
    onnxruntime на звичайному процесорі рахує пакет із 6 рядків у 2,5-4 рази
    довше, ніж ті самі рядки по одному (заміряно на цій моделі). Рядки
    вирівнюються до ширини пакета, як і раніше, тож результат той самий.
    Інша версія rapidocr без цих внутрішніх частин - просто повільніше."""
    try:
        session = engine._load_rec_model().session
        run = session.infer_argmax
    except AttributeError:
        return
    import numpy as np

    def infer_argmax(batch):
        if len(batch) <= 1:
            return run(batch)
        parts = [run(batch[index:index + 1]) for index in range(len(batch))]
        return np.concatenate([part[0] for part in parts]), np.concatenate([part[1] for part in parts])

    session.infer_argmax = infer_argmax


def _create_engine():
    model_path = os.path.join(OCR_MODELS_DIR, REC_MODEL_FILE_NAME)
    if not os.path.isfile(model_path):
        raise OcrUnavailable(f"немає моделі розпізнавання {model_path} (оновіть програму через START.bat)")
    try:
        import rapidocr
        from rapidocr import RapidOCR
        from rapidocr.utils.typings import LangRec, ModelType, OCRVersion
    except ImportError as e:
        message = str(e)
        if "DLL" in message:
            raise OcrUnavailable(
                "не завантажуються бібліотеки розпізнавання - потрібен Microsoft Visual C++ Redistributable "
                f"(START.bat запропонує встановити): {message}"
            ) from e
        raise OcrUnavailable(f"не встановлено бібліотеки розпізнавання (запустіть START.bat): {message}") from e
    logging.getLogger("RapidOCR").setLevel(logging.ERROR)
    _lower_process_priority()
    bundled = os.path.join(os.path.dirname(rapidocr.__file__), "models")
    engine = RapidOCR(params={
        "Global.log_level": "error",
        "Global.use_cls": False,
        "Det.model_path": os.path.join(bundled, "PP-OCRv6_det_small.onnx"),
        "Cls.model_path": os.path.join(bundled, "ch_ppocr_mobile_v2.0_cls_mobile.onnx"),
        "Rec.model_path": model_path,
        "Rec.lang_type": LangRec.ESLAV,
        "Rec.ocr_version": OCRVersion.PPOCRV5,
        "Rec.model_type": ModelType.MOBILE,
    })
    _one_line_at_a_time(engine)
    return engine


def _get_engine():
    global _engine, _unavailable_reason
    if _engine is not None:
        return _engine
    if _unavailable_reason is not None:
        raise OcrUnavailable(_unavailable_reason)
    try:
        _engine = _create_engine()
    except OcrUnavailable as e:
        _unavailable_reason = str(e)
        raise
    except Exception as e:  # onnxruntime кидає власні типи помилок
        _unavailable_reason = f"не вдалося запустити розпізнавання: {e}"
        raise OcrUnavailable(_unavailable_reason) from e
    return _engine


def ocr_unavailable_reason():
    """None, якщо розпізнавання працює, інакше причина (українською)."""
    try:
        _get_engine()
    except OcrUnavailable as e:
        return str(e)
    return None


# ---------------------------------------------------------------- зображення сторінок


def _open_image(data_or_path):
    from PIL import Image, ImageOps
    image = Image.open(data_or_path)
    image = ImageOps.exif_transpose(image)
    return image.convert("RGB")


def _docx_media_in_order(archive):
    """word/media/* у порядку появи в документі (за r:embed), далі решта."""
    names = set(archive.namelist())
    targets = {}
    if "word/_rels/document.xml.rels" in names:
        rels = archive.read("word/_rels/document.xml.rels").decode("utf-8", "ignore")
        for tag in re.findall(r"<Relationship\b[^>]*>", rels):
            rel_id = re.search(r'\bId="([^"]+)"', tag)
            target = re.search(r'\bTarget="([^"]+)"', tag)
            if rel_id and target:
                path = target.group(1)
                path = path.lstrip("/") if path.startswith("/") else posixpath.normpath(posixpath.join("word", path))
                targets[rel_id.group(1)] = path
    ordered = []
    if "word/document.xml" in names:
        document = archive.read("word/document.xml").decode("utf-8", "ignore")
        for rel_id in re.findall(r'r:(?:embed|id)="([^"]+)"', document):
            path = targets.get(rel_id)
            if path in names and path.startswith("word/media/") and path not in ordered:
                ordered.append(path)
    rest = sorted(name for name in names if name.startswith("word/media/") and name not in ordered)
    return ordered + rest


def document_page_images(path, page_numbers=None):
    """[(номер сторінки, PIL.Image RGB)] документа: сторінки PDF (300 dpi),
    картинки Word у порядку документа (без дрібних - емблем, підписів), кадри
    фото чи TIFF. page_numbers - лише ці сторінки (None - усі)."""
    extension = os.path.splitext(path)[1].lower()
    wanted = None if page_numbers is None else set(page_numbers)
    pages = []
    if extension == ".pdf":
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(path)
        try:
            for number in range(len(pdf)):
                if wanted is None or number in wanted:
                    pages.append((number, pdf[number].render(scale=_RENDER_DPI / 72).to_pil().convert("RGB")))
        finally:
            pdf.close()
    elif extension == ".docx":
        with zipfile.ZipFile(path) as archive:
            number = 0
            for name in _docx_media_in_order(archive):
                if os.path.splitext(name)[1].lower() not in IMAGE_EXTENSIONS:
                    continue
                try:
                    image = _open_image(io.BytesIO(archive.read(name)))
                except Exception:  # пошкоджена чи непідтримана картинка
                    continue
                if image.width < _MIN_DOCX_IMAGE_SIDE and image.height < _MIN_DOCX_IMAGE_SIDE:
                    continue
                if wanted is None or number in wanted:
                    pages.append((number, image))
                number += 1
    elif extension in IMAGE_EXTENSIONS:
        from PIL import Image, ImageOps
        with Image.open(path) as source:
            for number in range(getattr(source, "n_frames", 1)):
                source.seek(number)
                if wanted is None or number in wanted:
                    pages.append((number, ImageOps.exif_transpose(source.copy()).convert("RGB")))
    return pages


def rotated(image, rotation):
    """Зображення, повернуте так само, як перед розпізнаванням (OcrPage.rotation)."""
    return image.rotate(rotation, expand=True) if rotation else image


# ---------------------------------------------------------------- розпізнавання


def _to_bgr(image):
    import numpy as np
    return np.ascontiguousarray(np.array(image.convert("RGB"))[:, :, ::-1])


def _boxes(result):
    lines, words = [], []
    if result.txts is None:
        return lines, words
    for box, text, score in zip(result.boxes, result.txts, result.scores):
        xs = [float(point[0]) for point in box]
        ys = [float(point[1]) for point in box]
        lines.append(OcrBox(str(text), min(xs), min(ys), max(xs), max(ys), float(score)))
    for line_words in result.word_results or ():
        for item in line_words or ():
            if len(item) < 3 or item[2] is None:
                continue
            text, score, box = item[0], item[1], item[2]
            xs = [float(point[0]) for point in box]
            ys = [float(point[1]) for point in box]
            for part in str(text).split():
                words.append(OcrBox(part, min(xs), min(ys), max(xs), max(ys), float(score)))
    lines.sort(key=lambda line: (line.cy, line.x0))
    return lines, words


def _letters(lines):
    """Скільки літер у впевнено розпізнаних кириличних словах - міра того,
    що сторінку прочитано (а не повернуто боком)."""
    return sum(len(word) for line in lines if line.score >= 0.7
               for word in _CYRILLIC_WORD_RE.findall(line.text.translate(_LATIN_TO_CYRILLIC).lower()))


def _vertical_share(lines):
    """Частка "стоячих" рядків (вищих, ніж ширших). Фото боком rapidocr однаково
    читає - повертає кожен такий рядок окремо, - але порядок рядків тоді
    перемішаний (реальний випадок: фото рапорту в Word)."""
    long_lines = [line for line in lines if len(line.text) >= 4]
    if not long_lines:
        return 0.0
    return sum(1 for line in long_lines if (line.y1 - line.y0) > 1.5 * (line.x1 - line.x0)) / len(long_lines)


def _page_score(lines):
    return _letters(lines) * (1.0 - _vertical_share(lines))


def recognize_page(image):
    """OcrPage сторінки (PIL.Image). Якщо прочитано мало чи рядки стоять
    боком, пробує повороти на 90, 270 і 180 градусів і бере найкращий."""
    engine = _get_engine()
    best = None
    for rotation in _ROTATIONS:
        candidate = rotated(image, rotation)
        lines, words = _boxes(engine(_to_bgr(candidate), use_det=True, use_cls=False, use_rec=True,
                                     return_word_box=True))
        page = OcrPage(candidate.width, candidate.height, lines, words, rotation)
        score = _page_score(lines)
        if best is None or score > best[0]:
            best = (score, page)
        if score >= _GOOD_PAGE_LETTERS and _vertical_share(lines) < 0.3:
            break
    return best[1]


def recognize_cell(image_bgr):
    """Текст однієї клітинки (numpy BGR) без пошуку рядків: (текст, впевненість).

    Режим (use_det тощо) - явно в кожному виклику і тут, і в recognize_page:
    RapidOCR запам'ятовує передані параметри до наступного виклику. Колись
    після клітинок скан-відомості наступні сторінки того самого запуску вже не
    розпізнавались ("'TextRecOutput' object has no attribute 'boxes'")."""
    result = _get_engine()(image_bgr, use_det=False, use_cls=False, use_rec=True, return_word_box=False)
    if not result.txts:
        return "", 0.0
    return "".join(result.txts), float(result.scores[0]) if result.scores else 0.0


# ---------------------------------------------------------------- кеш


def file_digest(path):
    digest = hashlib.sha256()
    with open(path, "rb") as source:
        for chunk in iter(lambda: source.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _cache_file(cache_dir, digest, page_number):
    return os.path.join(cache_dir, f"{digest[:40]}-{page_number}.json")


def _page_to_json(page):
    pack = lambda box: [box.text, box.x0, box.y0, box.x1, box.y1, box.score]  # noqa: E731
    return {"version": _CACHE_VERSION, "model": REC_MODEL_FILE_NAME, "width": page.width, "height": page.height,
            "rotation": page.rotation, "lines": [pack(line) for line in page.lines],
            "words": [pack(word) for word in page.words]}


def _page_from_json(data):
    if data.get("version") != _CACHE_VERSION or data.get("model") != REC_MODEL_FILE_NAME:
        return None
    unpack = lambda item: OcrBox(str(item[0]), *map(float, item[1:6]))  # noqa: E731
    return OcrPage(int(data["width"]), int(data["height"]), [unpack(item) for item in data["lines"]],
                   [unpack(item) for item in data["words"]], int(data.get("rotation", 0)))


def cached_page(cache_dir, digest, page_number):
    if not cache_dir:
        return None
    try:
        with open(_cache_file(cache_dir, digest, page_number), encoding="utf-8") as source:
            return _page_from_json(json.load(source))
    except (OSError, ValueError, KeyError, TypeError, IndexError):
        return None


def store_page(cache_dir, digest, page_number, page):
    if not cache_dir:
        return
    try:
        os.makedirs(cache_dir, exist_ok=True)
        with open(_cache_file(cache_dir, digest, page_number), "w", encoding="utf-8") as target:
            json.dump(_page_to_json(page), target, ensure_ascii=False)
    except OSError:
        pass  # кеш - лише прискорення


def recognize_document(path, cache_dir=None, page_numbers=None):
    """[(номер сторінки, OcrPage)] документа (document_page_images). Кожна
    сторінка спершу шукається в кеші cache_dir (за вмістом файлу), а нова -
    розпізнається й записується туди. Кидає OcrUnavailable, якщо
    розпізнавання недоступне, а в кеші сторінки немає."""
    digest = file_digest(path) if cache_dir else None
    whole_document = page_numbers is None
    if cache_dir and whole_document:
        # Номери сторінок з кешу: без них довелося б спершу відтворити всі
        # сторінки (PDF - 300 dpi), навіть якщо кожна вже розпізнана.
        page_numbers = _cached_page_numbers(cache_dir, digest)
    result = []
    pending = []
    if cache_dir and page_numbers is not None:
        for number in page_numbers:
            page = cached_page(cache_dir, digest, number)
            if page is None:
                pending.append(number)
            else:
                result.append((number, page))
        if not pending:
            return sorted(result, key=lambda item: item[0])
    for number, image in document_page_images(path, pending or page_numbers):
        page = cached_page(cache_dir, digest, number) if cache_dir else None
        if page is None:
            page = recognize_page(image)
            store_page(cache_dir, digest, number, page)
        result.append((number, page))
    result.sort(key=lambda item: item[0])
    if cache_dir and whole_document and page_numbers is None:
        _store_page_numbers(cache_dir, digest, [number for number, _page in result])
    return result


def _cached_page_numbers(cache_dir, digest):
    try:
        with open(_cache_file(cache_dir, digest, "pages"), encoding="utf-8") as source:
            data = json.load(source)
        if data.get("version") == _CACHE_VERSION:
            return [int(number) for number in data["pages"]]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    return None


def _store_page_numbers(cache_dir, digest, numbers):
    try:
        os.makedirs(cache_dir, exist_ok=True)
        with open(_cache_file(cache_dir, digest, "pages"), "w", encoding="utf-8") as target:
            json.dump({"version": _CACHE_VERSION, "pages": numbers}, target)
    except OSError:
        pass  # кеш - лише прискорення


def prune_cache(cache_dir, max_age_days):
    """Видаляє з cache_dir записи кешу, старші за max_age_days днів (за часом
    запису), щоб тека не росла без кінця."""
    if not cache_dir or not os.path.isdir(cache_dir):
        return
    limit = time.time() - max_age_days * 24 * 60 * 60
    for entry in os.scandir(cache_dir):
        try:
            if entry.is_file() and entry.name.endswith(".json") and entry.stat().st_mtime < limit:
                os.remove(entry.path)
        except OSError:
            pass


def cache_dir_for(document_path):
    """Тека кешу розпізнавання для файлу: <тека файлу>/.ocr."""
    return os.path.join(os.path.dirname(os.path.abspath(document_path)), CACHE_DIR_NAME)
