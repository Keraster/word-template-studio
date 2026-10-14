"""Word/Excel merge engine. Original packages and inputs are never overwritten."""
from __future__ import annotations

from bisect import bisect_right
from contextlib import nullcontext
from dataclasses import dataclass, field
from datetime import date, datetime, time
from io import BytesIO
from pathlib import Path
import re
import shutil
import tempfile
import threading
from typing import Callable
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
TOKEN = re.compile(r"\{\{[^\S\r\n]*([^{}\r\n\x00]+?)[^\S\r\n]*\}\}")
BUILTINS = {"№", "Дата сегодня"}
MAX_PACKAGE = 250 * 1024 * 1024


class ValidationError(ValueError):
    pass


@dataclass
class Settings:
    template: str = ""
    excel: str = ""
    sheet: str = ""
    header_row: int = 1
    output: str = ""
    filename: str = "Документ {{№}}"
    folder: str = ""
    format: str = "DOCX"
    raster_pdf: bool = False
    allow_empty: bool = False
    bindings: dict[str, dict[str, str]] = field(default_factory=dict)


@dataclass
class Table:
    headers: list[str]
    rows: list[tuple[int, dict[str, str]]]


@dataclass
class Plan:
    settings: Settings
    template: "Template"
    records: list[dict[str, str]]
    paths: list[tuple[Path, str]]


@dataclass
class Result:
    files: list[Path] = field(default_factory=list)
    completed: int = 0
    cancelled: bool = False


def fields(text: str) -> set[str]:
    return {match.group(1).strip() for match in TOKEN.finditer(text)}


def substitute(text: str, values: dict[str, str]) -> str:
    return TOKEN.sub(lambda match: values[match.group(1).strip()], text)


def _paragraph_nodes(paragraph):
    """Each text node belongs only to its nearest paragraph (nested text boxes)."""
    for node in paragraph.iter():
        if node.tag not in {f"{{{W}}}t", f"{{{W}}}br", f"{{{W}}}tab"}:
            continue
        ancestors = list(node.iterancestors())
        nearest = next((a for a in ancestors if a.tag == f"{{{W}}}p"), None)
        if nearest is paragraph and not any(a.tag == f"{{{W}}}del" for a in ancestors):
            yield node


def _paragraph_text(nodes):
    return "".join((n.text or "") if n.tag == f"{{{W}}}t" else "\0" for n in nodes)


def _set_text(node, value):
    """Keep the source run's formatting, adding native Word line breaks/tabs."""
    pieces = re.split(r"([\n\t])", value.replace("\r\n", "\n").replace("\r", "\n"))
    node.text = pieces[0]
    node.set(XML_SPACE, "preserve")
    previous = node
    for piece in pieces[1:]:
        if piece in {"\n", "\t"}:
            new = etree.Element(f"{{{W}}}{'br' if piece == chr(10) else 'tab'}")
        else:
            new = etree.Element(f"{{{W}}}t")
            new.text = piece
            new.set(XML_SPACE, "preserve")
        previous.addnext(new)
        previous = new


class Template:
    def __init__(self, path: str | Path):
        path = Path(path)
        if path.suffix.lower() != ".docx" or not path.is_file():
            raise ValidationError("Выберите существующий шаблон .docx. Файлы .doc нужно сначала сохранить как .docx в Word.")
        if path.stat().st_size > MAX_PACKAGE:
            raise ValidationError("Шаблон слишком большой (более 250 МБ).")
        self.data = path.read_bytes()
        self.parts: dict[str, bytes] = {}
        self.fields: set[str] = set()
        try:
            with ZipFile(BytesIO(self.data)) as archive:
                if sum(i.file_size for i in archive.infolist()) > MAX_PACKAGE:
                    raise ValidationError("Распакованный шаблон превышает 250 МБ.")
                main = archive.read("word/document.xml")
                if self._parse(main).tag != f"{{{W}}}document":
                    raise ValidationError("Сохраните шаблон в обычном формате «Документ Word (*.docx)», без Strict Open XML.")
                for name in archive.namelist():
                    if name.startswith("word/") and name.endswith(".xml"):
                        raw = archive.read(name)
                        root = self._parse(raw)
                        found = set()
                        for p in root.iter(f"{{{W}}}p"):
                            found.update(fields(_paragraph_text(list(_paragraph_nodes(p)))))
                        if found:
                            self.parts[name] = raw
                            self.fields.update(found)
        except ValidationError:
            raise
        except Exception as exc:
            raise ValidationError(f"Не удалось прочитать шаблон Word: {exc}") from exc

    @staticmethod
    def _parse(raw):
        return etree.fromstring(raw, etree.XMLParser(resolve_entities=False, no_network=True))

    def write(self, output: Path, values: dict[str, str]):
        missing = self.fields - values.keys()
        if missing:
            raise ValidationError("Не заполнены поля: " + ", ".join(sorted(missing)))
        modified = {}
        for name, raw in self.parts.items():
            root = self._parse(raw)
            for paragraph in root.iter(f"{{{W}}}p"):
                nodes = list(_paragraph_nodes(paragraph))
                text = _paragraph_text(nodes)
                starts = []
                pos = 0
                for node in nodes:
                    starts.append(pos)
                    pos += len(node.text or "") if node.tag == f"{{{W}}}t" else 1
                # Reverse order keeps original offsets valid for earlier tokens.
                for match in reversed(list(TOKEN.finditer(text))):
                    a = bisect_right(starts, match.start()) - 1
                    b = bisect_right(starts, match.end() - 1) - 1
                    before = (nodes[a].text or "")[:match.start() - starts[a]]
                    after = (nodes[b].text or "")[match.end() - starts[b]:]
                    value = values[match.group(1).strip()]
                    nodes[a].text = before + value + (after if a == b else "")
                    if a != b:
                        for j in range(a + 1, b):
                            nodes[j].text = ""
                        nodes[b].text = after
                for node in nodes:
                    if node.tag == f"{{{W}}}t":
                        _set_text(node, node.text or "")
            modified[name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with ZipFile(BytesIO(self.data)) as source, ZipFile(output, "w") as dest:
            for info in source.infolist():
                dest.writestr(info, modified.get(info.filename, source.read(info.filename)))


def cell_text(value, number_format="General") -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y" if value.time() == time() else "%d.%m.%Y %H:%M")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, bool):
        return "Да" if value else "Нет"
    if isinstance(value, (int, float)):
        if re.fullmatch(r"0+", number_format) and float(value).is_integer():
            return str(int(value)).zfill(len(number_format))
        percent = re.fullmatch(r"0(?:\.(0+))?%", number_format)
        if percent:
            return f"{value * 100:.{len(percent.group(1) or '')}f}%".replace(".", ",")
        if re.fullmatch(r"0\.0+", number_format):
            return f"{value:.{len(number_format) - 2}f}".replace(".", ",")
        return str(int(value)) if float(value).is_integer() else str(value).replace(".", ",")
    return str(value)


def sheet_names(path: str) -> list[str]:
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        return book.sheetnames
    finally:
        book.close()


def read_table(path: str, sheet: str = "", header_row: int = 1) -> Table:
    if not Path(path).is_file() or Path(path).suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValidationError("Выберите таблицу Excel .xlsx или .xlsm.")
    if not isinstance(header_row, int) or not 1 <= header_row <= 1048576:
        raise ValidationError("Номер строки заголовков должен быть от 1 до 1048576.")
    book = load_workbook(path, read_only=True, data_only=True)
    formulas = None
    try:
        formulas = load_workbook(path, read_only=True, data_only=False)
        if sheet and sheet not in book.sheetnames:
            raise ValidationError(f"Лист «{sheet}» не найден. Выберите другой лист.")
        ws = book[sheet] if sheet else book.active
        fs = formulas[ws.title]
        iterator = ws.iter_rows(min_row=header_row)
        header = next(iterator, ())
        names = [cell_text(c.value).strip() for c in header]
        nonempty = [n for n in names if n]
        if not nonempty:
            raise ValidationError("В выбранной строке нет заголовков столбцов.")
        if len(set(nonempty)) != len(nonempty):
            raise ValidationError("Названия столбцов повторяются. Сделайте заголовки уникальными.")
        rows = []
        fit = fs.iter_rows(min_row=header_row + 1)
        for row_number, (row, formula_row) in enumerate(zip(iterator, fit), header_row + 1):
            record = {}
            for name, cell, formula in zip(names, row, formula_row):
                if not name:
                    if cell.value is not None or formula.value is not None:
                        raise ValidationError(f"У столбца {cell.column_letter} нет заголовка, но есть данные (строка {row_number}).")
                    continue
                if formula.data_type == "f" and cell.value is None:
                    raise ValidationError(f"У формулы {cell.coordinate} нет сохранённого результата. Откройте Excel, пересчитайте книгу и сохраните.")
                if cell.data_type == "e":
                    raise ValidationError(f"Ошибка Excel в ячейке {cell.coordinate}: {cell.value}")
                record[name] = cell_text(cell.value, cell.number_format)
            if any(record.values()):
                rows.append((row_number, record))
        if not rows:
            raise ValidationError("Под заголовками нет строк с данными.")
        return Table(nonempty, rows)
    finally:
        book.close()
        if formulas is not None:
            formulas.close()


def safe_name(value: str, fallback="Без названия") -> str:
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value).strip(" .")[:120].rstrip(" .")
    if not value:
        value = fallback
    if re.fullmatch(r"(?i)(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", value):
        value = "_" + value
    return value


def prepare(settings: Settings, first_only=False) -> Plan:
    if settings.format not in {"DOCX", "PDF", "DOCX + PDF"}:
        raise ValidationError("Выберите формат DOCX, PDF или DOCX + PDF.")
    template = Template(settings.template)
    table = read_table(settings.excel, settings.sheet, settings.header_row)
    if not settings.output.strip():
        raise ValidationError("Выберите папку результатов.")
    output = Path(settings.output).expanduser().resolve()
    if output.exists() and not output.is_dir():
        raise ValidationError("Путь результатов должен быть папкой.")
    if not settings.filename.strip():
        raise ValidationError("Укажите шаблон имени файла.")
    # A plain existing column is accepted as shorthand, like the PPTX tool.
    folder_pattern = settings.folder
    if folder_pattern in table.headers:
        folder_pattern = "{{" + folder_pattern + "}}"
    required = template.fields | fields(settings.filename) | fields(folder_pattern)
    records, paths = [], []
    today = date.today().strftime("%d.%m.%Y")
    rows = table.rows[:1] if first_only else table.rows
    for index, (excel_row, row) in enumerate(rows, 1):
        values = {"№": str(index), "Дата сегодня": today}
        for name in required:
            binding = settings.bindings.get(name)
            if binding and binding.get("kind") == "constant":
                values[name] = str(binding.get("value", ""))
            elif binding and binding.get("kind") == "column":
                column = binding.get("value", "")
                if column not in row:
                    raise ValidationError(f"Поле «{name}»: столбец «{column}» не найден в Excel.")
                values[name] = row[column]
            elif name in row:
                values[name] = row[name]
            elif name not in BUILTINS:
                raise ValidationError(f"Поле «{name}» не связано со столбцом. Настройте вкладку «Поля».")
            if not settings.allow_empty and not values[name].strip():
                raise ValidationError(f"Пустое поле «{name}» в строке Excel {excel_row}. Заполните ячейку или разрешите пустые значения.")
        filename = substitute(settings.filename, values)
        filename = re.sub(r"(?i)\.(docx|pdf)$", "", filename)
        stem = safe_name(filename)
        # Split the pattern before replacement: slashes inside cell values are sanitized.
        chunks = [safe_name(substitute(p, values), "Без категории") for p in re.split(r"[/\\]+", folder_pattern) if p.strip()]
        folder = output.joinpath(*chunks)
        if not folder.resolve().is_relative_to(output):
            raise ValidationError("Папка результата выходит за выбранную папку.")
        if len(str(folder / (stem + "_99999.docx"))) > 240:
            raise ValidationError("Слишком длинный путь результата. Сократите имя файла, подпапки или путь сохранения.")
        records.append(values)
        paths.append((folder, stem))
    return Plan(settings, template, records, paths)


class WordPDF:
    def __enter__(self):
        import pythoncom
        from win32com.client import DispatchEx
        self.app = None
        pythoncom.CoInitialize()
        try:
            self.app = DispatchEx("Word.Application")
            self.app.Visible = False
            self.app.DisplayAlerts = 0
            self.app.AutomationSecurity = 3
            self.old_links = self.app.Options.UpdateLinksAtOpen
            self.app.Options.UpdateLinksAtOpen = False
        except Exception as exc:
            if self.app is not None:
                self.app.Quit(0)
            pythoncom.CoUninitialize()
            raise ValidationError("Для PDF нужен установленный и активированный Microsoft Word. Можно выбрать формат DOCX.\n" + str(exc)) from exc
        return self

    def export(self, source: Path, target: Path, raster=False):
        doc = None
        try:
            doc = self.app.Documents.Open(FileName=str(source.resolve()), ConfirmConversions=False,
                ReadOnly=True, AddToRecentFiles=False, Visible=False, OpenAndRepair=False,
                NoEncodingDialog=True, PasswordDocument="", WritePasswordDocument="")
            doc.ExportAsFixedFormat(OutputFileName=str(target.resolve()), ExportFormat=17,
                OpenAfterExport=False, OptimizeFor=0, DocStructureTags=True)
        finally:
            if doc is not None:
                doc.Close(SaveChanges=0)
        if raster:
            import pymupdf
            raster_path = target.with_suffix(".raster.pdf")
            with pymupdf.open(target) as src, pymupdf.open() as dest:
                for page in src:
                    pix = page.get_pixmap(dpi=200, alpha=False)
                    dest.new_page(width=page.rect.width, height=page.rect.height).insert_image(page.rect, pixmap=pix)
                dest.save(raster_path, deflate=True)
            raster_path.replace(target)

    def __exit__(self, *args):
        import pythoncom
        try:
            try:
                self.app.Options.UpdateLinksAtOpen = self.old_links
            finally:
                self.app.Quit(SaveChanges=0)
        finally:
            pythoncom.CoUninitialize()


def generate(plan: Plan, progress: Callable = lambda *args: None,
             cancel: threading.Event | None = None) -> Result:
    result = Result()
    if cancel and cancel.is_set():
        result.cancelled = True
        return result
    extensions = [ext for ext in ("docx", "pdf") if ext.upper() in plan.settings.format]
    want_pdf = "pdf" in extensions
    try:
        with (WordPDF() if want_pdf else nullcontext()) as converter, tempfile.TemporaryDirectory(prefix="wordstudio-") as temp:
            temp = Path(temp)
            for index, (values, (folder, stem)) in enumerate(zip(plan.records, plan.paths), 1):
                if cancel and cancel.is_set():
                    result.cancelled = True
                    break
                progress(index - 1, len(plan.records), f"Подготовка документа {index} из {len(plan.records)}…")
                source = temp / "document.docx"
                pdf = temp / "document.pdf"
                plan.template.write(source, values)
                if converter:
                    converter.export(source, pdf, plan.settings.raster_pdf)
                folder.mkdir(parents=True, exist_ok=True)
                n = 1
                while True:
                    suffix = "" if n == 1 else f"_{n}"
                    targets = [folder / f"{stem}{suffix}.{ext}" for ext in extensions]
                    if any(p.exists() for p in targets):
                        n += 1
                        continue
                    published = []
                    try:
                        for ext, target in zip(extensions, targets):
                            with target.open("xb") as dest:
                                published.append(target)
                                with (source if ext == "docx" else pdf).open("rb") as src:
                                    shutil.copyfileobj(src, dest)
                    except Exception as exc:
                        for target in published:
                            target.unlink(missing_ok=True)
                        if isinstance(exc, FileExistsError):
                            n += 1
                            continue
                        raise
                    break
                result.files.extend(targets)
                result.completed += 1
                progress(index, len(plan.records), "Создано: " + " | ".join(str(p) for p in targets))
    except Exception as exc:
        raise ValidationError(f"Создано документов: {result.completed}. Готовые файлы сохранены.\n{exc}") from exc
    return result
