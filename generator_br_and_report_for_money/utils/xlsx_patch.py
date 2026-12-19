"""Точкові зміни книги .xlsx прямо в її XML, без перезбереження всієї книги.

Реальний ОБЛІК.xlsx - "жива" книга Excel: формули, умовне форматування,
автофільтр, закріплені області, сотні імен, зовнішні посилання, надбудова Excel
(webextension), позначка документа (docMetadata). openpyxl під час збереження
частину з цього губить, а зовнішні посилання перезберігає так, що Excel просить
відновити файл. Тут змінюються лише XML аркуша (а коли вставляється колонка -
ще посилання на нього у формулах інших аркушів та в іменах книги), решта файлів
архіву переписується байт у байт.

Нові значення пишуться вбудованим текстом (inlineStr), тож спільна таблиця
рядків (sharedStrings.xml) не змінюється - Excel сам перенесе їх туди, коли
збереже книгу."""
import os
import posixpath
import re
import tempfile
import zipfile

from lxml import etree
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_M = "{%s}" % _MAIN_NS
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_CALC_CHAIN_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"
_SHARED_STRINGS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
_WORKBOOK = "xl/workbook.xml"
_WORKBOOK_RELS = "xl/_rels/workbook.xml.rels"
_CONTENT_TYPES = "[Content_Types].xml"
MAX_COLUMN = 16384

# Частини аркуша, прив'язані до клітинок поза його XML (малюнки, примітки,
# таблиці, елементи керування), і частини книги з посиланнями на діапазони
# (діаграми, зведені таблиці) - зсунути їх тут не можна, тож колонку в таку книгу
# не вставляємо (XlsxPatchError), а той, хто викликає, дописує її в кінець.
_UNSUPPORTED_SHEET_PARTS = ("drawing", "legacyDrawing", "tableParts", "oleObjects", "controls")
_UNSUPPORTED_BOOK_PARTS = ("xl/charts/", "xl/pivotCache/", "xl/pivotTables/", "xl/tables/")

# Атрибути з діапазонами клітинок самого аркуша (зсуваються при вставці колонки).
_RANGE_ATTRIBUTES = {
    "dimension": "ref", "mergeCell": "ref", "hyperlink": "ref", "ignoredError": "sqref",
    "protectedRange": "sqref", "conditionalFormatting": "sqref", "dataValidation": "sqref",
    "sortState": "ref", "sortCondition": "ref", "selection": "sqref",
}
_MAIN_FORMULA_TAGS = {"formula", "formula1", "formula2"}

_CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COLUMN_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})$")
_ROW_RE = re.compile(r"^\$?\d+$")


class XlsxPatchError(Exception):
    """Книгу не можна змінити цим способом (немає аркуша, непідтримувана будова тощо)."""


# ------------------------------------------------------------------ посилання


def column_of(reference):
    """Номер колонки (з 1) посилання на клітинку ("AT5", "$B$2")."""
    match = _CELL_RE.match(reference)
    if not match:
        raise XlsxPatchError(f"не посилання на клітинку: {reference!r}")
    return column_index_from_string(match.group(2).upper())


def _shifted_letters(letters, column):
    index = column_index_from_string(letters.upper())
    return get_column_letter(min(index + 1, MAX_COLUMN)) if index >= column else letters


def _shift_cell(part, column):
    match = _CELL_RE.match(part)
    if not match:
        return None
    return match.group(1) + _shifted_letters(match.group(2), column) + match.group(3) + match.group(4)


def shift_reference(reference, column):
    """Посилання без імені аркуша (A1, $A$1:B2, A:C, 1:3) після вставки колонки
    column (номер з 1): колонки від column і правіше - на одну праворуч.
    None - це не посилання на клітинки (ім'я, помилка тощо)."""
    parts = reference.split(":")
    if len(parts) == 1:
        return _shift_cell(reference, column)
    if len(parts) != 2:
        return None
    first, last = parts
    cells = _shift_cell(first, column), _shift_cell(last, column)
    if None not in cells:
        return ":".join(cells)
    columns = _COLUMN_RE.match(first), _COLUMN_RE.match(last)
    if None not in columns:
        return ":".join(match.group(1) + _shifted_letters(match.group(2), column) for match in columns)
    if _ROW_RE.match(first) and _ROW_RE.match(last):
        return reference
    return None


def shift_sqref(sqref, column):
    """Діапазони через пробіл (атрибут sqref) після вставки колонки column."""
    return " ".join(shift_reference(part, column) or part for part in sqref.split())


def _sheet_of_prefix(prefix):
    """Ім'я аркуша з префікса посилання ('Мій аркуш' чи Аркуш) або None, якщо
    посилання веде в іншу книгу ([1]Аркуш) чи на кілька аркушів (А:Б)."""
    if len(prefix) >= 2 and prefix[0] == prefix[-1] == "'":
        prefix = prefix[1:-1].replace("''", "'")
    if "[" in prefix or ":" in prefix:
        return None
    return prefix


def shift_formula(formula, column, sheet_name, formula_sheet=None):
    """Формула (без "=") після вставки колонки column в аркуш sheet_name.
    formula_sheet - аркуш, у якому стоїть формула (посилання без імені аркуша -
    на нього); None - формула імені книги (там аркуш вказано завжди)."""
    if not formula:
        return formula
    try:
        tokenizer = Tokenizer("=" + formula)
    except Exception:
        return formula
    target = sheet_name.casefold()
    changed = False
    for token in tokenizer.items:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        prefix, bang, reference = token.value.rpartition("!")
        sheet = _sheet_of_prefix(prefix) if bang else formula_sheet
        if sheet is None or sheet.casefold() != target:
            continue
        shifted = shift_reference(reference, column)
        if shifted is not None and shifted != reference:
            token.value = prefix + bang + shifted
            changed = True
    return tokenizer.render()[1:] if changed else formula


def _absolute(reference):
    """A1:AS495 -> $A$1:$AS$495."""
    return ":".join(re.sub(r"^\$?([A-Za-z]+)\$?(\d+)$", r"$\1$\2", part) for part in reference.split(":"))


# ------------------------------------------------------------------ книга


def _part_path(target):
    return target[1:] if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))


def _local_name(element):
    return etree.QName(element).localname if isinstance(element.tag, str) else None


def _text_of(element):
    """Текст <si>/<is>: <t> або частини <r><t> (без фонетичних <rPh>)."""
    direct = element.find(_M + "t")
    if direct is not None:
        return direct.text or ""
    return "".join(run.findtext(_M + "t") or "" for run in element.findall(_M + "r"))


class XlsxBook:
    """Книга .xlsx/.xlsm, відкрита для точкових змін; save() - атомарно на місці."""

    def __init__(self, path):
        self.path = path
        try:
            with zipfile.ZipFile(path) as archive:
                self._infos = archive.infolist()
                self._data = {info.filename: archive.read(info.filename) for info in self._infos}
        except zipfile.BadZipFile as error:
            raise XlsxPatchError(f"{path} - не книга .xlsx") from error
        if _WORKBOOK not in self._data or _WORKBOOK_RELS not in self._data:
            raise XlsxPatchError(f"{path} - не книга .xlsx")
        self._trees, self._dirty, self._deleted, self._sheets = {}, set(), set(), {}
        relations = {rel.get("Id"): rel for rel in self._tree(_WORKBOOK_RELS)}
        self.sheet_names, self._sheet_paths = [], {}
        for sheet in self._tree(_WORKBOOK).find(_M + "sheets"):
            relation = relations.get(sheet.get("{%s}id" % _REL_NS))
            if relation is None:
                continue
            self.sheet_names.append(sheet.get("name"))
            self._sheet_paths[sheet.get("name")] = _part_path(relation.get("Target"))
        strings_path = next((_part_path(rel.get("Target")) for rel in relations.values()
                             if rel.get("Type") == _SHARED_STRINGS_TYPE), None)
        self.shared_strings = ([_text_of(item) for item in self._tree(strings_path)]
                               if strings_path in self._data else [])

    def _tree(self, path):
        if path not in self._trees:
            try:
                self._trees[path] = etree.fromstring(self._data[path])
            except (KeyError, etree.XMLSyntaxError) as error:
                raise XlsxPatchError(f"не прочитано {path}: {error}") from error
        return self._trees[path]

    def _touch(self, path):
        self._dirty.add(path)

    @property
    def changed(self):
        return bool(self._dirty or self._deleted)

    def sheet(self, name):
        if name not in self._sheet_paths:
            raise XlsxPatchError(f"у книзі немає аркуша «{name}»")
        if name not in self._sheets:
            self._sheets[name] = XlsxSheet(self, name, self._sheet_paths[name])
        return self._sheets[name]

    def _shift_other_sheets(self, sheet_name, column):
        """Формули інших аркушів, що посилаються на sheet_name. Без попереднього
        пошуку назви в байтах: кирилицю у формулах буває записано кодами
        символів (&#1058;...), тож переглядається кожен аркуш."""
        for name, path in self._sheet_paths.items():
            if name == sheet_name or b"!" not in self._data.get(path, b""):
                continue
            if _shift_formulas(self._tree(path), column, sheet_name, name):
                self._touch(path)

    def _shift_defined_names(self, sheet_name, column):
        names = self._tree(_WORKBOOK).find(_M + "definedNames")
        for name in names if names is not None else ():
            if not isinstance(name.tag, str) or not name.text or sheet_name.casefold() not in name.text.casefold():
                continue
            shifted = shift_formula(name.text, column, sheet_name)
            if shifted != name.text:
                name.text = shifted
                self._touch(_WORKBOOK)

    def _update_filter_database(self, sheet_name, reference):
        """Приховане ім'я _xlnm._FilterDatabase аркуша - за новим діапазоном автофільтра."""
        index = str(self.sheet_names.index(sheet_name))
        names = self._tree(_WORKBOOK).find(_M + "definedNames")
        for name in names if names is not None else ():
            if name.get("name") == "_xlnm._FilterDatabase" and name.get("localSheetId") == index and name.text:
                prefix, bang, _old = name.text.rpartition("!")
                name.text = prefix + bang + _absolute(reference)
                self._touch(_WORKBOOK)

    def _drop_calc_chain(self):
        """Ланцюжок обчислень (calcChain.xml) зберігає адреси клітинок з формулами;
        після вставки колонки він застарів - Excel складе новий сам."""
        relations = self._tree(_WORKBOOK_RELS)
        for relation in list(relations):
            if relation.get("Type") != _CALC_CHAIN_TYPE:
                continue
            path = _part_path(relation.get("Target"))
            relations.remove(relation)
            self._touch(_WORKBOOK_RELS)
            self._deleted.add(path)
            if _CONTENT_TYPES in self._data:
                types = self._tree(_CONTENT_TYPES)
                for override in list(types):
                    if override.get("PartName") == "/" + path:
                        types.remove(override)
                        self._touch(_CONTENT_TYPES)

    def check_column_insert_supported(self, sheet_name):
        sheet = self.sheet(sheet_name)
        present = {_local_name(child) for child in sheet.root}
        blocked = [name for name in _UNSUPPORTED_SHEET_PARTS if name in present]
        blocked += sorted({part for part in _UNSUPPORTED_BOOK_PARTS for name in self._data if name.startswith(part)})
        if blocked:
            raise XlsxPatchError(f"аркуш «{sheet_name}» має {', '.join(blocked)} - колонку не вставлено")

    def save(self):
        """Зберігає зміни на місці: новий архів поруч і заміна ним старого. Файл
        відкритий в Excel - PermissionError (старий файл лишається цілим)."""
        if not self.changed:
            return
        contents = {path: etree.tostring(self._trees[path], xml_declaration=True, encoding="UTF-8", standalone=True)
                    for path in self._dirty}
        directory = os.path.dirname(os.path.abspath(self.path))
        handle, temp_path = tempfile.mkstemp(prefix="~", suffix=".tmp", dir=directory)
        os.close(handle)
        try:
            with zipfile.ZipFile(temp_path, "w") as archive:
                for info in self._infos:
                    if info.filename in self._deleted:
                        continue
                    copy = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    copy.compress_type = info.compress_type
                    copy.external_attr = info.external_attr
                    copy.create_system = info.create_system
                    archive.writestr(copy, contents.get(info.filename, self._data[info.filename]))
            os.replace(temp_path, self.path)
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        self._data.update(contents)
        self._dirty.clear()


def _shift_formulas(root, column, sheet_name, formula_sheet):
    """Формули клітинок, умовного форматування й перевірки даних аркуша root
    (formula_sheet - його ім'я) після вставки колонки column в аркуш sheet_name.
    Повертає, чи щось змінилось."""
    changed = False
    for element in root.iter():
        name = _local_name(element)
        namespace = etree.QName(element).namespace if name else None
        is_formula = (namespace == _MAIN_NS and (name == "f" or name in _MAIN_FORMULA_TAGS)) or (
            namespace == _XM_NS and name == "f")
        if is_formula and element.text:
            shifted = shift_formula(element.text, column, sheet_name, formula_sheet)
            if shifted != element.text:
                element.text = shifted
                changed = True
    return changed


# ------------------------------------------------------------------ аркуш


class XlsxSheet:
    def __init__(self, book, name, path):
        self.book, self.name, self.path = book, name, path
        self.root = book._tree(path)
        self._data = self.root.find(_M + "sheetData")
        if self._data is None:
            raise XlsxPatchError(f"аркуш «{name}» без даних")
        self._rows = {}
        for row in self._data.findall(_M + "row"):
            if row.get("r") is None:
                raise XlsxPatchError(f"аркуш «{name}»: рядок без номера")
            self._rows[int(row.get("r"))] = row

    # -------------------------------------------------------------- читання

    def _cells(self, row_index):
        row = self._rows.get(row_index)
        return {column_of(cell.get("r")): cell for cell in row.findall(_M + "c")} if row is not None else {}

    def _value(self, cell):
        kind = cell.get("t")
        if kind == "inlineStr":
            inline = cell.find(_M + "is")
            return _text_of(inline) if inline is not None else None
        value = cell.findtext(_M + "v")
        if value is None:
            return None
        if kind == "s":
            index = int(value)
            return self.book.shared_strings[index] if index < len(self.book.shared_strings) else None
        return value

    def text(self, row_index, column):
        """Значення клітинки текстом (числа - як у файлі) чи None."""
        cell = self._cells(row_index).get(column)
        return self._value(cell) if cell is not None else None

    def row_texts(self, row_index):
        """{колонка: текст} непорожніх клітинок рядка."""
        texts = {column: self._value(cell) for column, cell in self._cells(row_index).items()}
        return {column: text for column, text in texts.items() if text not in (None, "")}

    def column_texts(self, column, first_row=2):
        """{рядок: текст} непорожніх клітинок колонки, від first_row."""
        result = {}
        for row_index in sorted(self._rows):
            if row_index >= first_row:
                text = self.text(row_index, column)
                if text not in (None, ""):
                    result[row_index] = text
        return result

    def values(self):
        """{(рядок, колонка): текст} усіх непорожніх клітинок аркуша."""
        return {(row_index, column): text for row_index in self._rows
                for column, text in self.row_texts(row_index).items()}

    def has_formula(self, row_index, column):
        cell = self._cells(row_index).get(column)
        return cell is not None and cell.find(_M + "f") is not None

    def style(self, row_index, column):
        cell = self._cells(row_index).get(column)
        return cell.get("s") if cell is not None else None

    def last_used_column(self):
        """Остання колонка, де хоч одна клітинка має значення чи формулу."""
        last = 0
        for row in self._rows.values():
            for cell in row.findall(_M + "c"):
                if any(cell.find(_M + tag) is not None for tag in ("v", "is", "f")):
                    last = max(last, column_of(cell.get("r")))
        return last

    # -------------------------------------------------------------- запис

    def _row(self, row_index):
        row = self._rows.get(row_index)
        if row is None:
            row = etree.SubElement(self._data, _M + "row")
            row.set("r", str(row_index))
            following = next((self._rows[index] for index in sorted(self._rows) if index > row_index), None)
            if following is not None:
                following.addprevious(row)
            self._rows[row_index] = row
        return row

    def _cell(self, row_index, column):
        row = self._row(row_index)
        reference = f"{get_column_letter(column)}{row_index}"
        for cell in row.findall(_M + "c"):
            current = column_of(cell.get("r"))
            if current == column:
                return cell
            if current > column:
                new = etree.SubElement(row, _M + "c")
                new.set("r", reference)
                cell.addprevious(new)
                return new
        new = etree.SubElement(row, _M + "c")
        new.set("r", reference)
        return new

    def set_text(self, row_index, column, text, style=None):
        """Текст у клітинку (порожній - клітинка без значення). style - стиль
        (атрибут s) для клітинки, що ще не має свого. Формулу не перезаписує
        (XlsxPatchError)."""
        cell = self._cell(row_index, column)
        if cell.find(_M + "f") is not None:
            raise XlsxPatchError(f"«{self.name}»!{cell.get('r')} - формула, не перезаписую")
        for child in list(cell):
            cell.remove(child)
        for attribute in ("t", "vm", "cm"):
            cell.attrib.pop(attribute, None)
        if style is not None and cell.get("s") is None:
            cell.set("s", style)
        if text:
            cell.set("t", "inlineStr")
            node = etree.SubElement(etree.SubElement(cell, _M + "is"), _M + "t")
            node.text = text
            if text != text.strip() or "\n" in text:
                node.set(_XML_SPACE, "preserve")
        self.book._touch(self.path)

    def copy_column_styles(self, source_column, column, first_row=2):
        """Порожні клітинки колонки column - зі стилем клітинок source_column
        (рамки, шрифт), як робить Excel для щойно вставленої колонки."""
        for row_index in sorted(self._rows):
            if row_index < first_row:
                continue
            style = self.style(row_index, source_column)
            if style is not None and column not in self._cells(row_index):
                self._cell(row_index, column).set("s", style)
                self.book._touch(self.path)

    def set_column_width(self, column, width):
        cols = self.root.find(_M + "cols")
        if cols is None:
            cols = etree.SubElement(self.root, _M + "cols")
            self._data.addprevious(cols)
        covering = next((col for col in cols if int(col.get("min")) <= column <= int(col.get("max"))), None)
        if covering is None:
            following = next((col for col in cols if int(col.get("min")) > column), None)
            covering = etree.SubElement(cols, _M + "col")
            if following is not None:
                following.addprevious(covering)
        else:
            low, high = int(covering.get("min")), int(covering.get("max"))
            for start, end, before in ((low, column - 1, True), (column + 1, high, False)):
                if start <= end:
                    piece = etree.SubElement(cols, _M + "col")
                    for key, value in covering.attrib.items():
                        piece.set(key, value)
                    piece.set("min", str(start))
                    piece.set("max", str(end))
                    (covering.addprevious if before else covering.addnext)(piece)
        covering.set("min", str(column))
        covering.set("max", str(column))
        covering.set("width", str(width))
        covering.set("customWidth", "1")
        self.book._touch(self.path)

    def include_column(self, column):
        """Нова колонка справа від усіх - у межах аркуша (dimension) і
        автофільтра, якщо він закінчувався якраз перед нею."""
        dimension = self.root.find(_M + "dimension")
        if dimension is not None and dimension.get("ref"):
            first, _, last = dimension.get("ref").partition(":")
            last = last or first
            match = _CELL_RE.match(last)
            if match and column_of(last) < column:
                dimension.set("ref", f"{first}:{get_column_letter(column)}{match.group(4)}")
                self.book._touch(self.path)
        auto_filter = self.root.find(_M + "autoFilter")
        if auto_filter is not None and ":" in (auto_filter.get("ref") or ""):
            first, last = auto_filter.get("ref").split(":")
            match = _CELL_RE.match(last)
            if match and column_of(last) == column - 1:
                reference = f"{first}:{get_column_letter(column)}{match.group(4)}"
                auto_filter.set("ref", reference)
                self.book._update_filter_database(self.name, reference)
                self.book._touch(self.path)

    def insert_column(self, column):
        """Вставляє порожню колонку column (номер з 1); колонки від неї - праворуч
        разом з формулами (цього й інших аркушів), іменами книги, умовним
        форматуванням, перевіркою даних, об'єднаними клітинками, автофільтром,
        закріпленими областями й ширинами колонок."""
        self.book.check_column_insert_supported(self.name)
        auto_filter = self.root.find(_M + "autoFilter")
        if auto_filter is not None and auto_filter.get("ref"):
            start = column_of(auto_filter.get("ref").split(":")[0])
            for filter_column in auto_filter.findall(_M + "filterColumn"):
                col_id = int(filter_column.get("colId"))
                if start < column <= start + col_id:
                    filter_column.set("colId", str(col_id + 1))
            auto_filter.set("ref", shift_sqref(auto_filter.get("ref"), column))
        for element in self.root.iter():
            name = _local_name(element)
            if name is None:
                continue
            if name == "row":
                element.attrib.pop("spans", None)
            elif name == "c" and element.get("r"):
                element.set("r", shift_reference(element.get("r"), column) or element.get("r"))
            elif name == "f" and etree.QName(element).namespace == _MAIN_NS and element.get("ref"):
                element.set("ref", shift_sqref(element.get("ref"), column))
            elif name == "sqref" and etree.QName(element).namespace == _XM_NS and element.text:
                element.text = shift_sqref(element.text, column)
            attribute = _RANGE_ATTRIBUTES.get(name)
            if attribute and element.get(attribute):
                element.set(attribute, shift_sqref(element.get(attribute), column))
            if name == "selection" and element.get("activeCell"):
                element.set("activeCell", shift_reference(element.get("activeCell"), column) or element.get("activeCell"))
        _shift_formulas(self.root, column, self.name, self.name)
        self._shift_frozen_panes(column)
        self._shift_column_widths(column)
        self.book._shift_other_sheets(self.name, column)
        self.book._shift_defined_names(self.name, column)
        self.book._drop_calc_chain()
        self.book._touch(self.path)

    def _shift_frozen_panes(self, column):
        """Колонку вставлено всередину закріпленої області - вона ширшає на одну."""
        for pane in self.root.iter(_M + "pane"):
            split = pane.get("xSplit")
            if pane.get("state") not in ("frozen", "frozenSplit") or not split:
                continue
            frozen = int(float(split))
            if column <= frozen:
                pane.set("xSplit", str(frozen + 1))
                if pane.get("topLeftCell"):
                    pane.set("topLeftCell", shift_reference(pane.get("topLeftCell"), column) or pane.get("topLeftCell"))

    def _shift_column_widths(self, column):
        """Ширини (<col min max>): діапазон, що перетинає column, ширшає на
        одну (нова колонка - як ліва сусідня, як в Excel), правіші - зсуваються."""
        cols = self.root.find(_M + "cols")
        for col in list(cols) if cols is not None else ():
            low, high = int(col.get("min")), int(col.get("max"))
            low += low >= column
            high += high >= column
            if low > MAX_COLUMN:
                cols.remove(col)
                continue
            col.set("min", str(low))
            col.set("max", str(min(high, MAX_COLUMN)))
