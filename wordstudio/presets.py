"""Local presets; bundles include the template but never the Excel source."""
from __future__ import annotations

from dataclasses import asdict, fields
import json
import os
from pathlib import Path
import tempfile
from uuid import uuid4
from zipfile import ZipFile, ZIP_DEFLATED

from .engine import MAX_PACKAGE, Settings, Template, ValidationError


def data_directory() -> Path:
    return Path(os.environ.get("APPDATA", str(Path.home()))) / "WordTemplateStudio"


def atomic_write(path: Path, data: bytes):
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix=".save-", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)


def decode_settings(raw: dict) -> Settings:
    if not isinstance(raw, dict):
        raise ValidationError("Некорректные настройки пресета.")
    allowed = {f.name for f in fields(Settings)}
    result = Settings(**{k: v for k, v in raw.items() if k in allowed})
    for key in ("template", "excel", "sheet", "output", "filename", "folder", "format"):
        if not isinstance(getattr(result, key), str):
            raise ValidationError(f"Некорректное поле пресета: {key}")
    if type(result.header_row) is not int or not 1 <= result.header_row <= 1048576:
        raise ValidationError("Некорректная строка заголовков в пресете.")
    if type(result.allow_empty) is not bool or type(result.raster_pdf) is not bool:
        raise ValidationError("Некорректные параметры пресета.")
    if result.format not in {"DOCX", "PDF", "DOCX + PDF"} or not isinstance(result.bindings, dict):
        raise ValidationError("Некорректный формат или поля пресета.")
    for key, binding in result.bindings.items():
        if not isinstance(key, str) or not isinstance(binding, dict):
            raise ValidationError("Некорректное сопоставление полей.")
        if binding.get("kind") not in {"column", "constant"} or not isinstance(binding.get("value"), str):
            raise ValidationError(f"Некорректное сопоставление поля «{key}».")
    return result


class PresetStore:
    def __init__(self, root: Path | None = None):
        self.root = (root or data_directory()) / "presets"
        self.root.mkdir(parents=True, exist_ok=True)
        self.warnings: list[str] = []

    def _record(self, preset_id):
        if not isinstance(preset_id, str) or len(preset_id) != 32 or any(c not in "0123456789abcdef" for c in preset_id):
            raise ValidationError("Некорректный идентификатор пресета.")
        return self.root / f"{preset_id}.json"

    def list(self):
        result = []
        self.warnings.clear()
        for path in self.root.glob("*.json"):
            try:
                record = json.loads(path.read_text(encoding="utf-8"))
                if record.get("version") != 1 or not isinstance(record.get("name"), str):
                    raise ValueError("неподдерживаемый формат")
                self._record(path.stem)
                result.append((path.stem, record["name"]))
            except (OSError, ValueError, TypeError, AttributeError) as exc:
                self.warnings.append(f"Не прочитан пресет {path.name}: {exc}")
        return sorted(result, key=lambda x: x[1].casefold())

    def load(self, preset_id):
        raw = json.loads(self._record(preset_id).read_text(encoding="utf-8"))
        if raw.get("version") != 1:
            raise ValidationError("Версия пресета не поддерживается.")
        settings = decode_settings(raw["settings"])
        return raw["name"], settings

    def save(self, name: str, settings: Settings, preset_id: str | None = None):
        name = name.strip()
        if not name or len(name) > 100:
            raise ValidationError("Название пресета должно содержать от 1 до 100 символов.")
        settings = decode_settings(asdict(settings))
        preset_id = preset_id or uuid4().hex
        record_path = self._record(preset_id)
        if any(other != preset_id and title.casefold() == name.casefold() for other, title in self.list()):
            raise ValidationError("Пресет с таким названием уже существует. Укажите другое название.")
        template = Template(settings.template)
        # New template revision first, then atomically publish the JSON pointer.
        copied = self.root / f"{preset_id}-{uuid4().hex}.docx"
        atomic_write(copied, template.data)
        settings.template = str(copied)
        record = {"version": 1, "name": name, "settings": asdict(settings)}
        try:
            atomic_write(record_path, json.dumps(record, ensure_ascii=False, indent=2).encode("utf-8"))
        except Exception:
            copied.unlink(missing_ok=True)
            raise
        for old in self.root.glob(f"{preset_id}-*.docx"):
            if old != copied:
                try:
                    old.unlink()
                except OSError:
                    pass  # An open template is harmless and can be cleaned up next save.
        return preset_id, settings

    def rename(self, preset_id, name):
        _, settings = self.load(preset_id)
        return self.save(name, settings, preset_id)

    def delete(self, preset_id):
        self._record(preset_id).unlink()
        for path in self.root.glob(f"{preset_id}-*.docx"):
            try:
                path.unlink()
            except OSError:
                pass

    def export(self, preset_id, destination: Path):
        name, settings = self.load(preset_id)
        template = Template(settings.template)
        raw = asdict(settings)
        raw["template"] = "template.docx"
        from io import BytesIO
        buffer = BytesIO()
        with ZipFile(buffer, "w", ZIP_DEFLATED) as archive:
            archive.writestr("preset.json", json.dumps({"version": 1, "name": name, "settings": raw}, ensure_ascii=False))
            archive.writestr("template.docx", template.data)
        atomic_write(destination, buffer.getvalue())

    def import_bundle(self, source: Path):
        if source.stat().st_size > MAX_PACKAGE:
            raise ValidationError("Файл пресета слишком большой.")
        with ZipFile(source) as archive:
            if sum(i.file_size for i in archive.infolist()) > MAX_PACKAGE:
                raise ValidationError("Распакованный пресет слишком большой.")
            raw = json.loads(archive.read("preset.json"))
            if raw.get("version") != 1:
                raise ValidationError("Версия пресета не поддерживается.")
            settings = decode_settings(raw["settings"])
            name = str(raw["name"])[:90].strip() or "Импортированный пресет"
            names = {n.casefold() for _, n in self.list()}
            original, counter = name, 2
            while name.casefold() in names:
                name = f"{original} ({counter})"
                counter += 1
            with tempfile.TemporaryDirectory(prefix="wordstudio-import-") as temp:
                path = Path(temp) / "template.docx"
                path.write_bytes(archive.read("template.docx"))
                settings.template = str(path)
                preset_id, _ = self.save(name, settings)
        return preset_id
