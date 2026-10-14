from dataclasses import asdict
from datetime import datetime
from io import BytesIO
from pathlib import Path
import tempfile
import threading
import unittest
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree
from openpyxl import Workbook

from wordstudio.engine import (W, Settings, Template, ValidationError, cell_text,
                               fields, generate, prepare, read_table, safe_name)
from wordstudio.presets import PresetStore


def fixture_docx(path, content=None):
    content = content or '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>{{Ф</w:t></w:r><w:r><w:t>ИО}}</w:t></w:r><w:r><w:t> / {{Группа}}</w:t></w:r></w:p>'
    with ZipFile(path, 'w', ZIP_DEFLATED) as archive:
        archive.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        archive.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        archive.writestr('word/document.xml', f'<w:document xmlns:w="{W}"><w:body>{content}<w:sectPr/></w:body></w:document>')
        archive.writestr('word/header1.xml', f'<w:hdr xmlns:w="{W}"><w:p><w:r><w:t>{{{{Группа}}}}</w:t></w:r></w:p></w:hdr>')
        archive.writestr('word/media/untouched.bin', b'unchanged-content')


def fixture_xlsx(path, rows=None):
    book = Workbook()
    sheet = book.active
    sheet.title = 'Данные'
    for row in rows or [['ФИО', 'Группа'], ['Иванов Иван', 'А'], ['Петров Пётр', 'Б']]:
        sheet.append(row)
    book.save(path)
    book.close()


class MergeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.docx = self.root / 'template.docx'
        self.xlsx = self.root / 'data.xlsx'
        fixture_docx(self.docx)
        fixture_xlsx(self.xlsx)
        self.settings = Settings(template=str(self.docx), excel=str(self.xlsx), output=str(self.root / 'out'), filename='Документ {{ФИО}}', folder='{{Группа}}')

    def test_split_runs_and_header_preserve_format_and_other_parts(self):
        template = Template(self.docx)
        self.assertEqual(template.fields, {'ФИО', 'Группа'})
        output = self.root / 'filled.docx'
        template.write(output, {'ФИО': 'Олег & <текст>', 'Группа': 'А'})
        with ZipFile(output) as archive:
            xml = etree.fromstring(archive.read('word/document.xml'))
            self.assertEqual(''.join(xml.itertext()), 'Олег & <текст> / А')
            self.assertIsNotNone(xml.find(f'.//{{{W}}}b'))
            self.assertIn('А'.encode(), archive.read('word/header1.xml'))
            self.assertEqual(archive.read('word/media/untouched.bin'), b'unchanged-content')
        self.assertEqual(Template(self.docx).fields, {'ФИО', 'Группа'})

    def test_multiple_tokens_same_run_and_line_breaks(self):
        fixture_docx(self.docx, '<w:p><w:r><w:t>До {{ФИО}}/{{ФИО}} после {{Группа}}</w:t></w:r></w:p>')
        output = BytesIO()
        Template(self.docx).write(output, {'ФИО': 'A\nB\tC', 'Группа': 'X'})
        with ZipFile(output) as archive:
            root = etree.fromstring(archive.read('word/document.xml'))
            self.assertEqual(len(root.findall(f'.//{{{W}}}br')), 2)
            self.assertEqual(len(root.findall(f'.//{{{W}}}tab')), 2)
            self.assertEqual(''.join(root.itertext()), 'До ABC/ABC после X')

    def test_nested_text_box_not_double_processed(self):
        fixture_docx(self.docx, '<w:p><w:r><w:t>Внешний {{Группа}}</w:t></w:r><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>{{ФИО}}</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>')
        output = BytesIO()
        Template(self.docx).write(output, {'ФИО': '{{literal}}', 'Группа': 'A'})
        with ZipFile(output) as archive:
            text = ''.join(etree.fromstring(archive.read('word/document.xml')).itertext())
            self.assertEqual(text, 'Внешний A{{literal}}')

    def test_table_and_footer_tokens(self):
        fixture_docx(self.docx, '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{ФИО}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        with ZipFile(self.docx, 'a') as archive:
            archive.writestr('word/footer1.xml', f'<w:ftr xmlns:w="{W}"><w:p><w:r><w:t>{{{{Дата}}}}</w:t></w:r></w:p></w:ftr>')
        self.assertEqual(Template(self.docx).fields, {'ФИО', 'Группа', 'Дата'})

    def test_break_does_not_join_a_placeholder(self):
        self.assertEqual(fields('{{First\0Last}}'), set())
        fixture_docx(self.docx, '<w:p><w:r><w:t>{{Ф</w:t><w:br/><w:t>ИО}}</w:t></w:r></w:p>')
        self.assertNotIn('ФИО', Template(self.docx).fields)

    def test_batch_collisions_and_no_overwrite(self):
        original = self.docx.read_bytes()
        result = generate(prepare(self.settings))
        second = generate(prepare(self.settings))
        self.assertEqual(result.completed, 2)
        self.assertEqual(second.completed, 2)
        self.assertTrue(second.files[0].stem.endswith('_2'))
        self.assertEqual(original, self.docx.read_bytes())
        self.assertEqual(result.files[0].parent.name, 'А')

    def test_cancel_keeps_completed_results(self):
        cancel = threading.Event()
        def progress(done, total, message):
            if done == 1:
                cancel.set()
        result = generate(prepare(self.settings), progress, cancel)
        self.assertEqual(result.completed, 1)
        self.assertTrue(result.cancelled)
        self.assertTrue(result.files[0].exists())

    def test_mapping_constants_and_builtins(self):
        fixture_xlsx(self.xlsx, [['Имя'], ['Олег']])
        self.settings.bindings = {'ФИО': {'kind': 'column', 'value': 'Имя'}, 'Группа': {'kind': 'constant', 'value': 'ОПП'}}
        self.settings.filename = '{{№}} {{Дата сегодня}}'
        plan = prepare(self.settings)
        self.assertEqual(plan.records[0]['ФИО'], 'Олег')
        self.assertEqual(plan.records[0]['Группа'], 'ОПП')
        self.assertEqual(plan.records[0]['№'], '1')

    def test_all_rows_are_validated_before_any_output(self):
        fixture_xlsx(self.xlsx, [['ФИО', 'Группа'], ['Иван', 'А'], ['Пётр', None]])
        with self.assertRaisesRegex(ValidationError, 'строке Excel 3'):
            prepare(self.settings)
        self.assertFalse(Path(self.settings.output).exists())
        self.settings.allow_empty = True
        self.assertEqual(len(prepare(self.settings).records), 2)

    def test_missing_column_and_unknown_pattern_field(self):
        self.settings.filename = '{{Нет поля}}'
        with self.assertRaisesRegex(ValidationError, 'не связано'):
            prepare(self.settings)

    def test_cell_slashes_cannot_create_subfolders(self):
        fixture_xlsx(self.xlsx, [['ФИО', 'Группа'], ['Иван', '../outside/a']])
        plan = prepare(self.settings)
        self.assertEqual(plan.paths[0][0].parent, Path(self.settings.output).resolve())
        self.assertEqual(safe_name('CON'), '_CON')
        self.assertEqual(safe_name('..'), 'Без названия')

    def test_formula_without_cache_and_duplicate_headers(self):
        fixture_xlsx(self.xlsx, [['ФИО', 'Группа'], ['Иван', '=1+1']])
        with self.assertRaisesRegex(ValidationError, 'сохранённого результата'):
            read_table(str(self.xlsx))
        fixture_xlsx(self.xlsx, [['ФИО', 'ФИО'], ['Иван', 'А']])
        with self.assertRaisesRegex(ValidationError, 'повторяются'):
            read_table(str(self.xlsx))

    def test_excel_sheet_header_and_formats(self):
        fixture_xlsx(self.xlsx, [['Описание'], ['ФИО', 'Группа'], ['Иван', 'А']])
        self.assertEqual(read_table(str(self.xlsx), 'Данные', 2).rows[0][0], 3)
        self.assertEqual(cell_text(7, '0000'), '0007')
        self.assertEqual(cell_text(0.125, '0.0%'), '12,5%')
        self.assertEqual(cell_text(datetime(2026, 10, 14)), '14.10.2026')

    def test_preset_lifecycle_and_portable_template(self):
        store = PresetStore(self.root / 'appdata')
        pid, saved = store.save('Приказ', self.settings)
        self.assertNotEqual(saved.template, str(self.docx))
        self.docx.unlink()
        name, loaded = store.load(pid)
        self.assertEqual(name, 'Приказ')
        self.assertEqual(len(prepare(loaded).records), 2)
        bundle = self.root / 'preset.wordpreset'
        store.export(pid, bundle)
        with ZipFile(bundle) as archive:
            self.assertEqual(set(archive.namelist()), {'preset.json', 'template.docx'})
        imported = store.import_bundle(bundle)
        self.assertEqual(store.load(imported)[0], 'Приказ (2)')
        renamed, _ = store.rename(imported, 'Копия')
        self.assertEqual(renamed, imported)
        loaded.filename = 'Изменённый {{№}}'
        store.save('Приказ', loaded, pid)
        self.assertEqual(store.load(pid)[1].filename, loaded.filename)
        self.assertEqual(len(list(store.root.glob(f'{pid}-*.docx'))), 1)
        store.delete(pid)
        self.assertEqual(store.list(), [(imported, 'Копия')])

    def test_duplicate_preset_name_and_path_rejection(self):
        store = PresetStore(self.root / 'appdata')
        store.save('Приказ', self.settings)
        with self.assertRaisesRegex(ValidationError, 'уже существует'):
            store.save('приказ', self.settings)
        with self.assertRaises(ValidationError):
            store.delete('../outside')


if __name__ == '__main__':
    unittest.main()
