"""Exercise real Tk callbacks and the worker queue, using isolated application data."""
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import patch

from wordstudio.app import App


class AppWorkflowTests(unittest.TestCase):
    def test_example_mapping_preset_restart_preview_and_batch(self):
        with tempfile.TemporaryDirectory() as tmp:
            app = App(Path(tmp))
            errors = []
            app._error = lambda exc: errors.append(str(exc))
            try:
                app.update()
                app.withdraw()
                app.load_example()
                self.wait_worker(app)
                self.assertFalse(errors, errors)
                self.assertEqual(len(app.table.rows), 2)
                self.assertIn('ФИО', app.detected)
                field_id = str(app.detected.index('Организация'))
                app.field_tree.selection_set(field_id)
                app._select_binding()
                app.binding_mode.set('Постоянный текст')
                app.binding_value.set('Тестовый учебный центр')
                self.assertEqual(app.settings().bindings['Организация']['value'], 'Тестовый учебный центр')
                with patch('wordstudio.app.simpledialog.askstring', return_value='Учебный пресет'):
                    self.assertTrue(app.save_preset(True))
                preset_id = app.preset_id
                app.validate_job()
                self.wait_worker(app)
                self.assertEqual(len(app.preview_tree.get_children()), 2)
                app.run_job(True)
                self.wait_worker(app)
                self.assertEqual(len(app.last_files), 1)
                first = app.last_files[0]
                app.run_job()
                self.wait_worker(app)
                self.assertEqual(len(app.last_files), 2)
                self.assertTrue(first.exists())
                self.assertFalse(errors, errors)
                self.assertFalse(app.generate_button.instate(['disabled']))
                self.assertTrue(app.cancel_button.instate(['disabled']))
                for size in ('1040x800', '940x700'):
                    app.deiconify()
                    app.geometry(size)
                    app.notebook.select(app.tabs['Документы'])
                    app.update()
                    # Small windows retain access to the entire form by scrolling.
                    self.assertGreater(app.document_canvas.winfo_height(), 200)
                    self.assertLessEqual(app.document_panel.winfo_reqwidth(), app.document_canvas.winfo_width())
                    app.document_canvas.yview_moveto(1)
                    app.update()
                    self.assertAlmostEqual(app.document_canvas.yview()[1], 1.0, places=2)
            finally:
                self.close_app(app)
            restarted = App(Path(tmp))
            try:
                restarted.withdraw()
                restarted._restore()
                self.assertEqual(restarted.preset_id, preset_id)
                self.assertEqual(restarted.settings().bindings['Организация']['value'], 'Тестовый учебный центр')
                self.assertTrue(Path(restarted.settings().template).is_file())
            finally:
                self.close_app(restarted)

    @staticmethod
    def close_app(app):
        for callback in app.tk.call('after', 'info'):
            app.after_cancel(callback)
        app.destroy()

    def wait_worker(self, app):
        until = time.monotonic() + 20
        while app.busy and time.monotonic() < until:
            app.update()
            time.sleep(0.015)
        app.update()
        self.assertFalse(app.busy, 'Worker did not finish')


if __name__ == '__main__':
    unittest.main()
