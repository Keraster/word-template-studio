from __future__ import annotations

from dataclasses import asdict
import json
import os
from pathlib import Path
import queue
import shutil
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import traceback

from . import __version__
from .engine import Settings, Template, ValidationError, fields, generate, prepare, read_table, sheet_names
from .presets import PresetStore, atomic_write, data_directory


HELP = """1. Подготовьте шаблон в Word и сохраните его как .docx.
Вместо изменяемых данных напишите {{ФИО}}, {{Должность}}, {{Дата}} и другие поля. Поле должно целиком находиться в одном абзаце или ячейке таблицы. Оформление подставленного текста берётся от начала поля.

2. Подготовьте Excel (.xlsx или .xlsm).
Названия столбцов должны быть уникальными. Выберите лист и строку заголовков. Каждая непустая строка ниже заголовков станет отдельным документом. Скрытые и отфильтрованные строки тоже обрабатываются.

3. Укажите файлы и нажмите «Найти поля».
При одинаковых названиях поля связываются автоматически. На вкладке «Поля» можно выбрать другой столбец или постоянный текст. Специальные поля {{№}} и {{Дата сегодня}} доступны без столбцов Excel.

4. Настройте имена и папки.
Пример имени: Приказ {{ФИО}}. Пример подпапок: {{Отдел}}/{{Группа}}. Символы, запрещённые в Windows, заменяются на подчёркивание. Совпавшие имена получают суффиксы _2, _3 и так далее. Существующие файлы не перезаписываются.

5. Нажмите «Создать пресет».
Пресет хранит копию Word-шаблона, путь к Excel, лист, строку заголовков, сопоставления, папку, имя файла и параметры экспорта. Данные Excel не копируются. Кнопка «Сохранить» обновляет выбранный пресет. Через «Управление» можно переименовать, удалить, импортировать или экспортировать пресет вместе с шаблоном.

6. Проверьте и создайте документы.
«Проверить» проверяет все строки и показывает план. «Пробный документ» создаёт результат только для первой строки. «Создать документы» запускает всю таблицу. Отмена срабатывает после текущего документа; уже готовые файлы остаются.

Для DOCX установка Word не требуется. Для PDF необходим установленный и активированный Microsoft Word. Параметр «PDF как изображение» делает текст невыделяемым (200 dpi) и увеличивает размер файла.

Поддерживаются текст, таблицы, колонтитулы, сноски и обычные текстовые блоки Word. Старые .doc, защищённые паролем файлы, Strict Open XML и поля слияния Word не поддерживаются. Метки внутри изображений и диаграмм не заменяются.

Если Excel содержит формулы, предварительно пересчитайте книгу и сохраните её в Excel. Программа использует сохранённые результаты. Даты выводятся как ДД.ММ.ГГГГ, числовые маски 0000, 0.00 и 0.0% поддерживаются; для сложного отображения подготовьте текстовые столбцы.

Исходные файлы не изменяются. Пресеты и настройки хранятся локально в %APPDATA%\\WordTemplateStudio. Программа не отправляет документы в интернет.
"""


class App(tk.Tk):
    def __init__(self, data_root: Path | None = None):
        super().__init__()
        self.title(f"Word Template Studio · {__version__}")
        self.geometry("1040x800")
        self.minsize(940, 700)
        self.configure(bg="#f3f5f8")
        self.store = PresetStore(data_root)
        self.state_path = (data_root or data_directory()) / "state.json"
        self.preset_id = None
        self.preset_items = []
        self.bindings = {}
        self.table = None
        self.detected = []
        self.binding_selected = None
        self.binding_loading = False
        self.events = queue.Queue()
        self.cancel = threading.Event()
        self.busy = False
        self.close_pending = False
        self.disabled_widgets = []
        self.last_output = ""
        self.last_files = []
        self.vars = {name: tk.StringVar(value=str(value)) for name, value in asdict(Settings()).items()
                     if name not in {"bindings", "raster_pdf", "allow_empty"}}
        self.vars["raster_pdf"] = tk.BooleanVar(value=False)
        self.vars["allow_empty"] = tk.BooleanVar(value=False)
        self.preset_var = tk.StringVar(value="Без пресета")
        self.status = tk.StringVar(value="Выберите шаблон Word и таблицу Excel.")
        self.field_summary = tk.StringVar(value="Нажмите «Найти поля», чтобы настроить заполнение.")
        self.preview_summary = tk.StringVar(value="Проверьте настройки перед созданием документов.")
        self._style()
        self._build()
        self._refresh_presets()
        self.baseline = self._fingerprint()
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.report_callback_exception = self._callback_error
        self.after(80, self._poll)
        self.after(100, self._restore)

    def _style(self):
        self.option_add("*Font", "{Segoe UI} 10")
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), background="#f3f5f8", foreground="#172b46")
        style.configure("TButton", padding=(11, 7), background="#e5eaf1", borderwidth=0)
        style.map("TButton", background=[("active", "#d8e3ef")], foreground=[("disabled", "#8b95a4")])
        style.configure("Primary.TButton", background="#2165cc", foreground="white")
        style.map("Primary.TButton", background=[("active", "#174ea4"), ("disabled", "#a8bbd5")])
        style.configure("Title.TLabel", font=("Segoe UI", 21, "bold"))
        style.configure("Hint.TLabel", foreground="#627187")
        style.configure("Section.TLabelframe.Label", font=("Segoe UI", 11, "bold"))
        style.configure("TEntry", fieldbackground="white", padding=5)
        style.configure("TCombobox", fieldbackground="white", padding=5)
        style.configure("TNotebook", borderwidth=0)
        style.configure("TNotebook.Tab", padding=(20, 10))
        style.map("TNotebook.Tab", background=[("selected", "white")])
        style.configure("Treeview", rowheight=30, fieldbackground="white", background="white")
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), padding=8)
        style.map("Treeview", background=[("selected", "#2165cc")], foreground=[("selected", "white")])

    def _build(self):
        root = ttk.Frame(self, padding=(22, 16))
        root.pack(fill="both", expand=True)
        head = ttk.Frame(root)
        head.pack(fill="x")
        ttk.Label(head, text="Word Template Studio", style="Title.TLabel").pack(side="left")
        ttk.Button(head, text="Как пользоваться", command=self.show_help).pack(side="right")
        ttk.Button(head, text="Загрузить пример", command=self.load_example).pack(side="right", padx=8)
        ttk.Label(root, text="Шаблон Word + данные Excel → готовые документы", style="Hint.TLabel").pack(anchor="w", pady=(2, 14))
        presets = ttk.Frame(root)
        presets.pack(fill="x", pady=(0, 14))
        ttk.Label(presets, text="Пресет").pack(side="left", padx=(0, 10))
        self.preset_combo = ttk.Combobox(presets, textvariable=self.preset_var, state="readonly", width=29)
        self.preset_combo.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.preset_combo.bind("<<ComboboxSelected>>", self._choose_preset)
        ttk.Button(presets, text="Создать пресет", command=lambda: self.save_preset(True)).pack(side="left", padx=(0, 8))
        ttk.Button(presets, text="Сохранить", command=self.save_preset).pack(side="left", padx=(0, 8))
        menu = ttk.Menubutton(presets, text="Управление ▾")
        self.preset_menu = tk.Menu(menu, tearoff=False)
        for label, command in [("Новая настройка", self.new_settings), ("Переименовать пресет", self.rename_preset),
                               ("Удалить пресет", self.delete_preset), ("Экспортировать пресет…", self.export_preset),
                               ("Импортировать пресет…", self.import_preset)]:
            self.preset_menu.add_command(label=label, command=command)
        menu.configure(menu=self.preset_menu)
        menu.pack(side="right")
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)
        self.tabs = {}
        for title in ("Документы", "Поля", "Проверка", "Журнал"):
            tab = ttk.Frame(self.notebook, padding=16)
            self.notebook.add(tab, text=title)
            self.tabs[title] = tab
        self._documents_tab()
        self._fields_tab()
        self._preview_tab()
        self.log = tk.Text(self.tabs["Журнал"], wrap="word", height=10, bg="white", fg="#26394e", relief="flat", padx=12, pady=10, state="disabled")
        scrollbar = ttk.Scrollbar(self.tabs["Журнал"], command=self.log.yview)
        scrollbar.pack(side="right", fill="y")
        self.log.configure(yscrollcommand=scrollbar.set)
        self.log.pack(fill="both", expand=True)
        bottom = ttk.Frame(root)
        bottom.pack(fill="x", pady=(14, 8))
        ttk.Button(bottom, text="Проверить", command=self.validate_job).pack(side="left")
        ttk.Button(bottom, text="Пробный документ", command=lambda: self.run_job(True)).pack(side="left", padx=8)
        ttk.Button(bottom, text="Папка результатов", command=self.open_output).pack(side="left")
        self.generate_button = ttk.Button(bottom, text="Создать документы", style="Primary.TButton", command=self.run_job)
        self.generate_button.pack(side="right")
        self.cancel_button = ttk.Button(bottom, text="Отмена", command=self.cancel_job, state="disabled")
        self.cancel_button.pack(side="right", padx=8)
        self.progress = ttk.Progressbar(root, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 7))
        ttk.Label(root, textvariable=self.status, wraplength=950).pack(anchor="w")

    def _path_row(self, parent, title, key, choose, extra=None):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text=title, width=17).pack(side="left")
        ttk.Entry(row, textvariable=self.vars[key]).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(row, text="Выбрать…", command=choose).pack(side="left")
        if extra:
            ttk.Button(row, text="Открыть", command=extra).pack(side="left", padx=(8, 0))

    def _documents_tab(self):
        holder = self.tabs["Документы"]
        self.document_canvas = tk.Canvas(holder, bg="#f3f5f8", highlightthickness=0)
        scrollbar = ttk.Scrollbar(holder, command=self.document_canvas.yview)
        scrollbar.pack(side="right", fill="y")
        self.document_canvas.configure(yscrollcommand=scrollbar.set)
        self.document_canvas.pack(side="left", fill="both", expand=True)
        tab = ttk.Frame(self.document_canvas)
        self.document_panel = tab
        window = self.document_canvas.create_window(0, 0, window=tab, anchor="nw")
        tab.bind("<Configure>", lambda event: self.document_canvas.configure(scrollregion=self.document_canvas.bbox("all")))
        self.document_canvas.bind("<Configure>", lambda event: self.document_canvas.itemconfigure(window, width=event.width))
        def wheel(event):
            widget = event.widget
            while widget is not None:
                if widget is holder:
                    if tab.winfo_height() > self.document_canvas.winfo_height():
                        self.document_canvas.yview_scroll(-int(event.delta / 120), "units")
                    return
                widget = getattr(widget, "master", None)
        self.bind("<MouseWheel>", wheel, add="+")
        source = ttk.Labelframe(tab, text="1. Источники", padding=12, style="Section.TLabelframe")
        source.pack(fill="x", pady=(0, 12))
        self._path_row(source, "Шаблон Word", "template", self.browse_template, lambda: self.open_path(self.vars["template"].get()))
        self._path_row(source, "Данные Excel", "excel", self.browse_excel)
        row = ttk.Frame(source)
        row.pack(fill="x", pady=(6, 4))
        ttk.Label(row, text="Лист", width=17).pack(side="left")
        self.sheet_combo = ttk.Combobox(row, textvariable=self.vars["sheet"], state="readonly", width=23)
        self.sheet_combo.pack(side="left")
        ttk.Button(row, text="Обновить листы", command=self.refresh_sheets).pack(side="left", padx=8)
        ttk.Label(row, text="Строка заголовков").pack(side="left", padx=(8, 8))
        ttk.Spinbox(row, from_=1, to=1048576, textvariable=self.vars["header_row"], width=6).pack(side="left")
        ttk.Button(source, text="Найти поля →", command=self.inspect_fields).pack(anchor="e", pady=(6, 0))
        output = ttk.Labelframe(tab, text="2. Результаты", padding=12, style="Section.TLabelframe")
        output.pack(fill="x")
        self._path_row(output, "Папка сохранения", "output", self.browse_output)
        for title, key in (("Имя файла", "filename"), ("Подпапки", "folder")):
            row = ttk.Frame(output)
            row.pack(fill="x", pady=4)
            ttk.Label(row, text=title, width=17).pack(side="left")
            ttk.Entry(row, textvariable=self.vars[key]).pack(side="left", fill="x", expand=True)
        ttk.Label(output, text="Например: Приказ {{ФИО}}  ·  Подпапки: {{Отдел}}/{{Группа}}  ·  {{№}} — номер документа", style="Hint.TLabel").pack(anchor="w", pady=(2, 8))
        row = ttk.Frame(output)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text="Формат", width=17).pack(side="left")
        ttk.Combobox(row, textvariable=self.vars["format"], values=("DOCX", "PDF", "DOCX + PDF"), state="readonly", width=17).pack(side="left")
        ttk.Checkbutton(row, text="PDF как изображение", variable=self.vars["raster_pdf"]).pack(side="left", padx=14)
        ttk.Checkbutton(output, text="Разрешать пустые значения", variable=self.vars["allow_empty"]).pack(anchor="w", pady=(4, 0))
        ttk.Label(tab, text="DOCX создаётся без Word. Для PDF нужен Microsoft Word. Исходные файлы остаются без изменений.", style="Hint.TLabel", wraplength=890).pack(anchor="w", pady=(12, 0))

    def _tree(self, parent, columns, widths):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        for title, width in zip(columns, widths):
            tree.heading(title, text=title)
            tree.column(title, width=width, minwidth=60)
        sy = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        sx = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        return tree

    def _fields_tab(self):
        tab = self.tabs["Поля"]
        top = ttk.Frame(tab)
        top.pack(fill="x", pady=(0, 12))
        ttk.Label(top, textvariable=self.field_summary).pack(side="left")
        ttk.Button(top, text="Обновить поля", command=self.inspect_fields).pack(side="right")
        self.field_tree = self._tree(tab, ("Поле в шаблоне", "Источник", "Первая строка Excel"), (220, 270, 370))
        self.field_tree.bind("<<TreeviewSelect>>", self._select_binding)
        editor = ttk.Labelframe(tab, text="Настройка выбранного поля", padding=12)
        editor.pack(fill="x", pady=(12, 0))
        self.binding_name = tk.StringVar(value="Выберите поле в списке")
        ttk.Label(editor, textvariable=self.binding_name, font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 8))
        row = ttk.Frame(editor)
        row.pack(fill="x")
        self.binding_mode = tk.StringVar(value="Автоматически")
        self.binding_value = tk.StringVar()
        ttk.Combobox(row, textvariable=self.binding_mode, state="readonly", values=("Автоматически", "Столбец Excel", "Постоянный текст"), width=21).pack(side="left", padx=(0, 8))
        self.binding_entry = ttk.Combobox(row, textvariable=self.binding_value, width=45)
        self.binding_entry.pack(side="left", fill="x", expand=True)
        ttk.Label(editor, text="Изменения применяются сразу. Сохраните пресет, чтобы использовать их в следующий раз.", style="Hint.TLabel").pack(anchor="w", pady=(8, 0))
        self.binding_mode.trace_add("write", self._change_binding)
        self.binding_value.trace_add("write", self._change_binding)

    def _preview_tab(self):
        tab = self.tabs["Проверка"]
        ttk.Label(tab, textvariable=self.preview_summary, wraplength=890).pack(anchor="w", pady=(0, 12))
        self.preview_tree = self._tree(tab, ("№", "Имя файла", "Папка"), (50, 300, 500))
        ttk.Label(tab, text="План показывает первые 200 документов. Проверяются все строки. Расширения и суффиксы совпавших имён добавляются при создании.", style="Hint.TLabel", wraplength=890).pack(anchor="w", pady=(12, 0))

    def settings(self):
        raw = {key: var.get() for key, var in self.vars.items()}
        try:
            raw["header_row"] = int(raw["header_row"])
        except ValueError:
            raise ValidationError("Укажите целый номер строки заголовков.")
        raw["bindings"] = json.loads(json.dumps(self.bindings))
        return Settings(**raw)

    def _fingerprint(self):
        return json.dumps({"vars": {k: v.get() for k, v in self.vars.items()}, "bindings": self.bindings}, sort_keys=True, ensure_ascii=False)

    def _apply(self, settings):
        for key, value in asdict(settings).items():
            if key != "bindings":
                self.vars[key].set(value)
        self.bindings = settings.bindings.copy()
        self.table = None
        self.detected = []
        self.binding_selected = None
        self.field_tree.delete(*self.field_tree.get_children())
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.field_summary.set("Нажмите «Найти поля», чтобы проверить текущую таблицу.")
        self.preview_summary.set("Проверьте настройки перед созданием документов.")
        self.sheet_combo.configure(values=[settings.sheet] if settings.sheet else [])
        self.baseline = self._fingerprint()

    def _refresh_presets(self):
        self.preset_items = self.store.list()
        self.preset_combo.configure(values=["Без пресета"] + [name for _, name in self.preset_items])
        names = dict(self.preset_items)
        self.preset_var.set(names.get(self.preset_id, "Без пресета"))

    def _remember(self):
        atomic_write(self.state_path, json.dumps({"last_preset": self.preset_id}).encode())

    def _restore(self):
        try:
            if self.state_path.exists():
                preset_id = json.loads(self.state_path.read_text()).get("last_preset")
                if preset_id and preset_id in dict(self.preset_items):
                    _, settings = self.store.load(preset_id)
                    self.preset_id = preset_id
                    self._apply(settings)
                    self._refresh_presets()
                    self.status.set("Пресет загружен. Проверьте файлы и нажмите «Найти поля».")
        except Exception as exc:
            self._log(f"Не удалось восстановить последний пресет: {exc}")
        for warning in self.store.warnings:
            self._log(warning)

    def _discard(self):
        if self._fingerprint() == self.baseline:
            return True
        answer = messagebox.askyesnocancel("Несохранённые настройки", "Сохранить изменения в пресет?", parent=self)
        if answer is None:
            return False
        return self.save_preset() if answer else True

    def _choose_preset(self, event=None):
        index = self.preset_combo.current()
        target = self.preset_items[index - 1][0] if index > 0 else None
        if not self._discard():
            self._refresh_presets()
            return
        settings = self.store.load(target)[1] if target else Settings()
        self.preset_id = target
        self._apply(settings)
        self._refresh_presets()
        self._remember()
        self.status.set("Настройки загружены. Нажмите «Найти поля» для сопоставления.")

    def new_settings(self):
        if self._discard():
            self.preset_id = None
            self._apply(Settings())
            self._refresh_presets()
            self.notebook.select(self.tabs["Документы"])

    def save_preset(self, save_as=False):
        try:
            settings = self.settings()
            pid = None if save_as else self.preset_id
            name = dict(self.preset_items).get(pid)
            if not name:
                name = simpledialog.askstring("Создать пресет", "Название пресета", parent=self)
                if name is None:
                    return False
            pid, saved = self.store.save(name, settings, pid)
            self.preset_id = pid
            self.vars["template"].set(saved.template)
            self.baseline = self._fingerprint()
            self._refresh_presets()
            self._remember()
            self.status.set(f"Пресет «{name}» сохранён вместе с копией шаблона.")
            return True
        except Exception as exc:
            self._error(exc)
            return False

    def rename_preset(self):
        if not self.preset_id:
            raise ValidationError("Сначала выберите сохранённый пресет.")
        name = simpledialog.askstring("Переименовать пресет", "Новое название", initialvalue=self.preset_var.get(), parent=self)
        if name:
            pid, saved = self.store.save(name, self.settings(), self.preset_id)
            self.vars["template"].set(saved.template)
            self.baseline = self._fingerprint()
            self._refresh_presets()
            self.status.set(f"Пресет «{name}» сохранён.")

    def delete_preset(self):
        if not self.preset_id:
            raise ValidationError("Сначала выберите сохранённый пресет.")
        if messagebox.askyesno("Удалить пресет", f"Удалить «{self.preset_var.get()}» и его сохранённую копию шаблона?\nИсходный Word-файл и результаты останутся.", parent=self):
            self.store.delete(self.preset_id)
            self.preset_id = None
            self._apply(Settings())
            self._refresh_presets()
            self._remember()

    def export_preset(self):
        if not self.preset_id:
            raise ValidationError("Сначала создайте или выберите пресет.")
        if self._fingerprint() != self.baseline and not self.save_preset():
            return
        destination = filedialog.asksaveasfilename(title="Экспорт пресета с шаблоном Word", defaultextension=".wordpreset", filetypes=[("Пресет Word", "*.wordpreset")], parent=self)
        if destination:
            self.store.export(self.preset_id, Path(destination))
            self.status.set("Пресет экспортирован с шаблоном. Таблица Excel в файл не включена.")

    def import_preset(self):
        if not self._discard():
            return
        source = filedialog.askopenfilename(title="Импорт пресета", filetypes=[("Пресет Word", "*.wordpreset")], parent=self)
        if source:
            self.preset_id = self.store.import_bundle(Path(source))
            self._apply(self.store.load(self.preset_id)[1])
            self._refresh_presets()
            self._remember()
            self.status.set("Пресет импортирован. Проверьте путь к Excel и папку результатов.")

    def browse_template(self):
        path = filedialog.askopenfilename(title="Шаблон Word", filetypes=[("Документ Word", "*.docx")], parent=self)
        if path:
            self.vars["template"].set(path)
            if not self.vars["output"].get():
                self.vars["output"].set(str(Path(path).parent / "Готовые документы"))

    def browse_excel(self):
        path = filedialog.askopenfilename(title="Данные Excel", filetypes=[("Книга Excel", "*.xlsx *.xlsm")], parent=self)
        if path:
            self.vars["excel"].set(path)
            self.vars["sheet"].set("")
            self.refresh_sheets()

    def browse_output(self):
        path = filedialog.askdirectory(title="Папка результатов", parent=self)
        if path:
            self.vars["output"].set(path)

    def refresh_sheets(self):
        path = self.vars["excel"].get()
        self._start(lambda: ("sheets", sheet_names(path)), "Чтение листов Excel…")

    def inspect_fields(self):
        settings = self.settings()
        def work():
            template = Template(settings.template)
            table = read_table(settings.excel, settings.sheet, settings.header_row)
            detected = template.fields | fields(settings.filename) | fields(settings.folder)
            if settings.folder in table.headers:
                detected.add(settings.folder)
            return "fields", (sorted(detected, key=str.casefold), table)
        self._start(work, "Поиск полей и чтение Excel…")

    def _show_fields(self, data):
        self.detected, self.table = data
        self.binding_selected = None
        self.field_tree.delete(*self.field_tree.get_children())
        for index, name in enumerate(self.detected):
            self.field_tree.insert("", "end", iid=str(index), values=(name, *self._binding_display(name)))
        self.field_summary.set(f"Полей: {len(self.detected)}  ·  Столбцов: {len(self.table.headers)}  ·  Документов: {len(self.table.rows)}")
        self.binding_entry.configure(values=self.table.headers)
        self.notebook.select(self.tabs["Поля"])
        if self.detected:
            self.field_tree.selection_set("0")
        self.status.set("Поля найдены. Настройте источники и сохраните пресет.")

    def _binding_display(self, name):
        binding = self.bindings.get(name, {})
        row = self.table.rows[0][1] if self.table else {}
        if binding.get("kind") == "constant":
            return "Постоянный текст", binding.get("value", "")
        column = binding.get("value", name)
        if column in row:
            return f"Excel: {column}", row[column]
        if not binding and name in {"№", "Дата сегодня"}:
            from datetime import date
            return "Автоматически", "1" if name == "№" else date.today().strftime("%d.%m.%Y")
        return "Не связан", "Выберите столбец или постоянный текст"

    def _select_binding(self, event=None):
        selection = self.field_tree.selection()
        if not selection or self.busy:
            return
        self.binding_selected = self.detected[int(selection[0])]
        binding = self.bindings.get(self.binding_selected, {})
        self.binding_loading = True
        self.binding_name.set("{{" + self.binding_selected + "}}")
        self.binding_mode.set({"constant": "Постоянный текст", "column": "Столбец Excel"}.get(binding.get("kind"), "Автоматически"))
        self.binding_value.set(binding.get("value", ""))
        self.binding_entry.configure(state="disabled" if self.binding_mode.get() == "Автоматически" else "normal")
        self.binding_loading = False

    def _change_binding(self, *args):
        if self.binding_loading or self.binding_selected is None or self.busy:
            return
        mode = self.binding_mode.get()
        if mode == "Автоматически":
            self.bindings.pop(self.binding_selected, None)
        else:
            self.bindings[self.binding_selected] = {"kind": "column" if mode == "Столбец Excel" else "constant", "value": self.binding_value.get()}
        self.binding_entry.configure(state="disabled" if mode == "Автоматически" else "normal")
        index = str(self.detected.index(self.binding_selected))
        self.field_tree.item(index, values=(self.binding_selected, *self._binding_display(self.binding_selected)))

    def validate_job(self):
        settings = self.settings()
        self._start(lambda: ("plan", prepare(settings)), "Проверка всех строк…")

    def _show_plan(self, plan):
        self.preview_tree.delete(*self.preview_tree.get_children())
        for index, (folder, stem) in enumerate(plan.paths[:200], 1):
            self.preview_tree.insert("", "end", values=(index, stem, str(folder)))
        self.preview_summary.set(f"Проверка пройдена. Документов: {len(plan.records)}. Формат: {plan.settings.format}.")
        self.notebook.select(self.tabs["Проверка"])
        self.status.set("Все строки проверены. Можно создать пробный документ или запустить всю таблицу.")

    def run_job(self, first_only=False):
        settings = self.settings()
        self.last_output = settings.output
        self._log("\nПробный документ" if first_only else "\nСоздание документов")
        def work():
            plan = prepare(settings, first_only=first_only)
            result = generate(plan, lambda done, total, msg: self.events.put(("progress", (done, total, msg))), self.cancel)
            return "result", result
        self._start(work, "Проверка и подготовка документов…")

    def _start(self, work, status):
        if self.busy:
            return
        self.busy = True
        self.cancel.clear()
        self.progress.configure(value=0)
        self.status.set(status)
        self.disabled_widgets = []
        def disable(parent):
            for widget in parent.winfo_children():
                if isinstance(widget, (ttk.Button, ttk.Menubutton, ttk.Entry, ttk.Combobox, ttk.Spinbox, ttk.Checkbutton)) and widget is not self.cancel_button:
                    self.disabled_widgets.append((widget, widget.state()))
                    widget.state(["disabled"])
                disable(widget)
        disable(self)
        self.cancel_button.state(["!disabled"])
        def worker():
            try:
                self.events.put(work())
            except Exception as exc:
                self.events.put(("error", (str(exc), traceback.format_exc())))
        threading.Thread(target=worker, daemon=True).start()

    def _finish(self):
        self.busy = False
        for widget, state in self.disabled_widgets:
            widget.state(["!disabled", "!readonly"])
            widget.state(state)
        self.cancel_button.state(["disabled"])

    def _poll(self):
        try:
            while True:
                kind, data = self.events.get_nowait()
                if kind == "progress":
                    done, total, text = data
                    self.progress.configure(value=100 * done / max(1, total))
                    self.status.set(text if len(text) < 140 else f"Готово документов: {done} из {total}")
                    if text.startswith("Создано:"):
                        self._log(text)
                    continue
                self._finish()
                if kind == "fields":
                    self._show_fields(data)
                elif kind == "sheets":
                    self.sheet_combo.configure(values=data)
                    if self.vars["sheet"].get() not in data:
                        self.vars["sheet"].set(data[0] if data else "")
                    self.status.set("Листы Excel загружены.")
                elif kind == "plan":
                    self._show_plan(data)
                elif kind == "result":
                    self.last_files = data.files
                    text = f"{'Остановлено' if data.cancelled else 'Готово'}. Документов: {data.completed}, файлов: {len(data.files)}."
                    self.status.set(text)
                    self._log(text)
                    self.notebook.select(self.tabs["Журнал"])
                elif kind == "error":
                    self._log(data[1])
                    self._error(data[0])
                if self.close_pending:
                    self.close_pending = False
                    if self._close():
                        return
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(80, self._poll)

    def cancel_job(self):
        self.cancel.set()
        self.status.set("Остановка после текущего документа…")
        self.cancel_button.state(["disabled"])

    def _log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _error(self, exc):
        self.status.set("Проверьте настройки: " + str(exc).splitlines()[0][:120])
        messagebox.showerror("Word Template Studio", str(exc), parent=self)

    def _callback_error(self, kind, value, tb):
        self._log("".join(traceback.format_exception(kind, value, tb)))
        self._error(value)

    def open_path(self, path):
        if not path or not Path(path).exists():
            raise ValidationError("Файл или папка ещё не существует.")
        os.startfile(str(Path(path).resolve()))

    def open_output(self):
        self.open_path(self.last_output or self.vars["output"].get())

    def load_example(self):
        if not self._discard():
            return
        source = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent)) / "examples"
        target = self.state_path.parent / "examples"
        target.mkdir(parents=True, exist_ok=True)
        for name in ("Шаблон.docx", "Данные.xlsx"):
            destination = target / name
            if not destination.exists():
                shutil.copy2(source / name, destination)
        self.preset_id = None
        self._apply(Settings(template=str(target / "Шаблон.docx"), excel=str(target / "Данные.xlsx"),
            sheet="Участники", output=str(target / "Результаты"), filename="Справка {{ФИО}}", folder="{{Направление}}/{{Группа}}"))
        self._refresh_presets()
        self.inspect_fields()

    def show_help(self):
        window = tk.Toplevel(self)
        window.title("Как пользоваться Word Template Studio")
        window.geometry("800x650")
        text = tk.Text(window, wrap="word", padx=20, pady=20, bg="white", relief="flat")
        scroll = ttk.Scrollbar(window, command=text.yview)
        scroll.pack(side="right", fill="y")
        text.configure(yscrollcommand=scroll.set)
        text.pack(fill="both", expand=True)
        text.insert("1.0", HELP)
        text.configure(state="disabled")

    def _close(self):
        if self.busy:
            if messagebox.askyesno("Идёт обработка", "Остановить после текущего документа и закрыть программу?", parent=self):
                self.close_pending = True
                self.cancel_job()
            return False
        if self._discard():
            self.destroy()
            return True
        return False


def main():
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass
    app = App()
    app.mainloop()
