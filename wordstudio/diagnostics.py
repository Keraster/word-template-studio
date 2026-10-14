"""End-to-end verification for a source checkout or the packaged executable."""
from dataclasses import asdict
import json
from pathlib import Path
import shutil
import sys
import traceback
from zipfile import ZipFile

from .engine import Settings, Template, generate, prepare
from .presets import PresetStore


def self_test(output: Path, with_word=False):
    output.mkdir(parents=True, exist_ok=True)
    report = {"ok": False, "checks": [], "frozen": bool(getattr(sys, "frozen", False))}
    try:
        assets = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1])) / "examples"
        local = output / "input"
        local.mkdir(exist_ok=True)
        for filename in ("Шаблон.docx", "Данные.xlsx"):
            shutil.copy2(assets / filename, local / filename)
        settings = Settings(template=str(local / "Шаблон.docx"), excel=str(local / "Данные.xlsx"), sheet="Участники",
            output=str(output / "docx"), filename="Справка {{ФИО}}", folder="{{Направление}}/{{Группа}}")
        store = PresetStore(output / "appdata")
        pid, saved = store.save("Демонстрация", settings)
        bundle = output / "example.wordpreset"
        store.export(pid, bundle)
        other = store.import_bundle(bundle)
        settings = store.load(other)[1]
        report["checks"].append("preset save/load/export/import")
        result = generate(prepare(settings))
        assert result.completed == 2 and len(result.files) == 2
        for path in result.files:
            assert not Template(path).fields, path
        report["checks"].append("DOCX batch: all placeholders replaced")
        again = generate(prepare(settings))
        assert all(p.stem.endswith("_2") for p in again.files)
        report["checks"].append("existing results preserved")
        if with_word:
            import pymupdf
            settings.output = str(output / "pdf")
            settings.format = "DOCX + PDF"
            result = generate(prepare(settings))
            assert len(result.files) == 4
            for pdf in (p for p in result.files if p.suffix == ".pdf"):
                with pymupdf.open(pdf) as doc:
                    text = "".join(page.get_text() for page in doc)
                    assert "{{" not in text and "участии" in text, text
                    assert len(doc) == 1
            report["checks"].append("Microsoft Word: DOCX + searchable PDF")
            settings.output = str(output / "raster")
            settings.format = "PDF"
            settings.raster_pdf = True
            result = generate(prepare(settings, first_only=True))
            assert len(result.files) == 1
            with pymupdf.open(result.files[0]) as doc:
                assert not "".join(page.get_text().strip() for page in doc)
                assert doc[0].get_images()
            report["checks"].append("Microsoft Word: raster PDF without selectable text")
        from .app import App
        app = App(output / "gui-state")
        app.withdraw()
        app.update()
        app._apply(settings)
        assert asdict(app.settings()) == asdict(settings)
        app.destroy()
        report["checks"].append("Tkinter GUI initialized with settings")
        report["ok"] = True
    except Exception:
        report["error"] = traceback.format_exc()
    (output / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if report["ok"] else 1
