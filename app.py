from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from dataclasses import asdict, dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from aggregator import (
    ExportResult,
    FileMapping,
    PreviewResult,
    ValidationError,
    export_files,
    inspect_inputs,
    list_sheets,
    parse_column,
    parse_first_row,
    sanitize_base_name,
)

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    DND_FILES = None
    TkinterDnD = None


SOURCE_FILE_TYPES = [
    ("Файлы Excel и CSV", "*.xlsx *.xls *.xlsm *.csv"),
    ("Все файлы", "*.*"),
]

FIRST_SHEET_LABEL = "— первый лист —"

ENCODING_CHOICES = [
    ("Авто (UTF-8 / Windows-1251)", ""),
    ("UTF-8", "utf-8"),
    ("UTF-8 с BOM", "utf-8-sig"),
    ("Windows-1251", "cp1251"),
]
_ENCODING_LABELS = {code: label for label, code in ENCODING_CHOICES}
_ENCODING_CODES = {label: code for label, code in ENCODING_CHOICES}

SETTINGS_FILE_NAME = "aggregator-settings.json"


@dataclass
class FileOptions:
    """Настройки расположения данных одного файла, как их вводит пользователь."""

    code_column: str = "A"
    name_column: str = "C"
    first_row: str = "1"
    sheet: str = ""
    encoding: str = ""


@dataclass
class ProductEntry:
    path: Path
    options: FileOptions | None = None  # None — использовать общие настройки


def settings_path() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / SETTINGS_FILE_NAME
    return Path(__file__).resolve().parent / SETTINGS_FILE_NAME


def encoding_label(code: str) -> str:
    return _ENCODING_LABELS.get(code, ENCODING_CHOICES[0][0])


def encoding_code(label: str) -> str:
    return _ENCODING_CODES.get(label, "")


def sheet_label(name: str) -> str:
    return name if name else FIRST_SHEET_LABEL


def sheet_name(label: str) -> str:
    return "" if label == FIRST_SHEET_LABEL else label


class AggregatorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.product_files: list[ProductEntry] = []
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self.busy = False

        self.set_file = tk.StringVar()
        self.set_options = FileOptions()
        self.default_options = FileOptions()
        self.set_code_column = tk.StringVar(value=self.set_options.code_column)
        self.set_name_column = tk.StringVar(value=self.set_options.name_column)
        self.set_first_row = tk.StringVar(value=self.set_options.first_row)
        self.set_sheet = tk.StringVar(value=FIRST_SHEET_LABEL)
        self.set_encoding = tk.StringVar(value=encoding_label(""))
        self.default_code_column = tk.StringVar(value=self.default_options.code_column)
        self.default_name_column = tk.StringVar(value=self.default_options.name_column)
        self.default_first_row = tk.StringVar(value=self.default_options.first_row)
        self.output_directory = tk.StringVar(value=self._default_output_directory())
        self.base_name = tk.StringVar(value="Агрегация наборов")
        self.status = tk.StringVar(value="Готово к работе")

        self._configure_window()
        self._configure_styles()
        self._build_ui()
        self._configure_drag_and_drop()
        self._load_settings()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._poll_job = self.root.after(100, self._poll_events)

    @staticmethod
    def _default_output_directory() -> str:
        documents = Path.home() / "Documents"
        return str(documents if documents.is_dir() else Path.home())

    def _configure_window(self) -> None:
        self.root.title("Агрегатор наборов для Контур")
        self.root.geometry("940x820")
        self.root.minsize(820, 720)
        self.root.update_idletasks()
        x = max(0, (self.root.winfo_screenwidth() - 940) // 2)
        y = max(0, (self.root.winfo_screenheight() - 820) // 2)
        self.root.geometry(f"940x820+{x}+{y}")

    def _configure_styles(self) -> None:
        self.colors = {
            "bg": "#17191D",
            "panel": "#21252B",
            "control": "#2A3038",
            "control_hover": "#343C46",
            "text": "#F0F2F5",
            "muted": "#AAB2BD",
            "accent": "#4F8CFF",
            "accent_hover": "#679DFF",
            "border": "#3A424D",
        }
        self.root.configure(background=self.colors["bg"])
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(
            ".",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            font=("Segoe UI", 10),
        )
        style.configure("TFrame", background=self.colors["bg"])
        style.configure("TLabel", background=self.colors["bg"], foreground=self.colors["text"])
        style.configure(
            "Muted.TLabel", background=self.colors["bg"], foreground=self.colors["muted"]
        )
        style.configure(
            "Title.TLabel",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 20),
        )
        style.configure(
            "TLabelframe",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            bordercolor=self.colors["border"],
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "TLabelframe.Label",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 10),
        )
        style.configure(
            "TEntry",
            fieldbackground=self.colors["control"],
            foreground=self.colors["text"],
            insertcolor=self.colors["text"],
            bordercolor=self.colors["border"],
            lightcolor=self.colors["control"],
            darkcolor=self.colors["control"],
            padding=7,
        )
        style.map(
            "TEntry",
            bordercolor=[("focus", self.colors["accent"])],
            fieldbackground=[("disabled", self.colors["panel"])],
        )
        style.configure(
            "TCombobox",
            fieldbackground=self.colors["control"],
            foreground=self.colors["text"],
            background=self.colors["control"],
            arrowcolor=self.colors["text"],
            bordercolor=self.colors["border"],
            lightcolor=self.colors["control"],
            darkcolor=self.colors["control"],
            padding=5,
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", self.colors["control"])],
            foreground=[("readonly", self.colors["text"])],
            selectbackground=[("readonly", self.colors["control"])],
            selectforeground=[("readonly", self.colors["text"])],
            bordercolor=[("focus", self.colors["accent"])],
        )
        self.root.option_add("*TCombobox*Listbox.background", self.colors["control"])
        self.root.option_add("*TCombobox*Listbox.foreground", self.colors["text"])
        self.root.option_add("*TCombobox*Listbox.selectBackground", self.colors["accent"])
        self.root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")
        style.configure(
            "TButton",
            background=self.colors["control"],
            foreground=self.colors["text"],
            borderwidth=0,
            padding=(12, 8),
        )
        style.map(
            "TButton",
            background=[
                ("pressed", self.colors["accent"]),
                ("active", self.colors["control_hover"]),
                ("disabled", self.colors["panel"]),
            ],
            foreground=[("disabled", self.colors["muted"])],
        )
        style.configure(
            "Accent.TButton",
            background=self.colors["accent"],
            foreground="#FFFFFF",
            font=("Segoe UI Semibold", 10),
            padding=(18, 10),
        )
        style.map(
            "Accent.TButton",
            background=[
                ("pressed", "#3678E8"),
                ("active", self.colors["accent_hover"]),
                ("disabled", self.colors["panel"]),
            ],
        )
        style.configure(
            "Horizontal.TProgressbar",
            background=self.colors["accent"],
            troughcolor=self.colors["control"],
            bordercolor=self.colors["bg"],
            lightcolor=self.colors["accent"],
            darkcolor=self.colors["accent"],
        )

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=18)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(3, weight=1)

        ttk.Label(container, text="Агрегатор наборов", style="Title.TLabel").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Label(
            container,
            text="Формирование файла для Контур и кодов для ввода в оборот",
            style="Muted.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 16))

        set_frame = ttk.LabelFrame(container, text="1. Файл наборов", padding=12)
        set_frame.grid(row=2, column=0, sticky="ew", pady=(0, 12))
        set_frame.columnconfigure(0, weight=1)
        self.set_entry = ttk.Entry(set_frame, textvariable=self.set_file)
        self.set_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(set_frame, text="Выбрать файл", command=self._browse_set_file).grid(
            row=0, column=1
        )
        set_columns = ttk.Frame(set_frame)
        set_columns.grid(row=1, column=0, columnspan=2, sticky="w", pady=(12, 0))
        ttk.Label(set_columns, text="Столбец кода").pack(side="left")
        ttk.Entry(set_columns, textvariable=self.set_code_column, width=6).pack(
            side="left", padx=(6, 14)
        )
        ttk.Label(set_columns, text="Столбец названия").pack(side="left")
        ttk.Entry(set_columns, textvariable=self.set_name_column, width=6).pack(
            side="left", padx=(6, 14)
        )
        ttk.Label(set_columns, text="Первая строка").pack(side="left")
        ttk.Entry(set_columns, textvariable=self.set_first_row, width=5).pack(
            side="left", padx=(6, 14)
        )
        ttk.Label(set_columns, text="Лист").pack(side="left")
        self.set_sheet_combo = ttk.Combobox(
            set_columns,
            textvariable=self.set_sheet,
            values=[FIRST_SHEET_LABEL],
            state="readonly",
            width=18,
        )
        self.set_sheet_combo.pack(side="left", padx=(6, 14))
        ttk.Label(set_columns, text="Кодировка CSV").pack(side="left")
        self.set_encoding_combo = ttk.Combobox(
            set_columns,
            textvariable=self.set_encoding,
            values=[label for label, _code in ENCODING_CHOICES],
            state="readonly",
            width=24,
        )
        self.set_encoding_combo.pack(side="left", padx=(6, 0))

        products_frame = ttk.LabelFrame(container, text="2. Файлы с кодами товаров", padding=12)
        products_frame.grid(row=3, column=0, sticky="nsew", pady=(0, 12))
        products_frame.columnconfigure(0, weight=1)
        products_frame.rowconfigure(1, weight=1)
        toolbar = ttk.Frame(products_frame)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Button(toolbar, text="Добавить файлы", command=self._add_product_files).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(toolbar, text="Удалить", command=self._remove_selected).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(toolbar, text="Вверх", command=lambda: self._move_selected(-1)).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(toolbar, text="Вниз", command=lambda: self._move_selected(1)).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(
            toolbar, text="Настроить файл…", command=self._edit_selected_options
        ).pack(side="left", padx=(0, 6))
        ttk.Button(toolbar, text="Очистить", command=self._clear_products).pack(side="left")

        list_frame = ttk.Frame(products_frame)
        list_frame.grid(row=1, column=0, sticky="nsew")
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        self.products_list = tk.Listbox(
            list_frame,
            height=7,
            selectmode=tk.EXTENDED,
            exportselection=False,
            activestyle="none",
            background=self.colors["control"],
            foreground=self.colors["text"],
            selectbackground=self.colors["accent"],
            selectforeground="#FFFFFF",
            highlightbackground=self.colors["border"],
            highlightcolor=self.colors["accent"],
            highlightthickness=1,
            borderwidth=0,
            font=("Segoe UI", 10),
        )
        self.products_list.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.products_list.yview
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.products_list.configure(yscrollcommand=scrollbar.set)
        self.products_list.bind("<Delete>", lambda _event: self._remove_selected())
        self.products_list.bind("<Double-Button-1>", lambda _event: self._edit_selected_options())
        self.products_list.bind("<<ListboxSelect>>", self._show_selected_path)

        default_columns = ttk.Frame(products_frame)
        default_columns.grid(row=2, column=0, sticky="w", pady=(12, 0))
        ttk.Label(default_columns, text="Общие настройки: столбец кода").pack(side="left")
        ttk.Entry(default_columns, textvariable=self.default_code_column, width=6).pack(
            side="left", padx=(6, 14)
        )
        ttk.Label(default_columns, text="столбец названия").pack(side="left")
        ttk.Entry(default_columns, textvariable=self.default_name_column, width=6).pack(
            side="left", padx=(6, 14)
        )
        ttk.Label(default_columns, text="первая строка").pack(side="left")
        ttk.Entry(default_columns, textvariable=self.default_first_row, width=5).pack(
            side="left", padx=(6, 0)
        )
        hint = "Порядок файлов — порядок товаров в наборе. «*» — файл с индивидуальными настройками (двойной щелчок)."
        self.products_hint = tk.StringVar(value=hint)
        if DND_FILES is not None:
            self.products_hint.set(hint + " Файлы можно перетаскивать мышью в окно.")
        ttk.Label(
            products_frame,
            textvariable=self.products_hint,
            style="Muted.TLabel",
        ).grid(row=3, column=0, sticky="w", pady=(8, 0))

        output_frame = ttk.LabelFrame(container, text="3. Сохранение", padding=12)
        output_frame.grid(row=4, column=0, sticky="ew", pady=(0, 12))
        output_frame.columnconfigure(0, weight=1)
        ttk.Entry(output_frame, textvariable=self.output_directory).grid(
            row=0, column=0, sticky="ew", padx=(0, 8)
        )
        ttk.Button(output_frame, text="Выбрать папку", command=self._browse_output).grid(
            row=0, column=1, padx=(0, 6)
        )
        ttk.Button(output_frame, text="Открыть папку", command=self._open_output).grid(
            row=0, column=2
        )
        name_row = ttk.Frame(output_frame)
        name_row.grid(row=1, column=0, columnspan=3, sticky="w", pady=(12, 0))
        ttk.Label(name_row, text="Общее имя файлов").pack(side="left")
        ttk.Entry(name_row, textvariable=self.base_name, width=36).pack(
            side="left", padx=(8, 0)
        )

        actions = ttk.Frame(container)
        actions.grid(row=5, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(actions, mode="indeterminate", length=160)
        self.progress.grid(row=0, column=0, sticky="ew", padx=(0, 12))
        self.preview_button = ttk.Button(
            actions,
            text="Проверить данные",
            command=self._start_preview,
        )
        self.preview_button.grid(row=0, column=1, padx=(0, 8))
        self.generate_button = ttk.Button(
            actions,
            text="Сформировать Excel",
            command=self._start_export,
            style="Accent.TButton",
        )
        self.generate_button.grid(row=0, column=2)
        ttk.Label(
            container,
            textvariable=self.status,
            style="Muted.TLabel",
            wraplength=880,
        ).grid(row=6, column=0, sticky="w", pady=(10, 0))

    # ----- Drag-and-drop -----

    def _configure_drag_and_drop(self) -> None:
        if DND_FILES is None:
            return
        try:
            for widget, handler in (
                (self.set_entry, self._drop_set_file),
                (self.products_list, self._drop_product_files),
            ):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", handler)
        except tk.TclError:
            # Корневое окно создано без TkinterDnD: работаем без drag-and-drop.
            base = self.products_hint.get().split(" Файлы можно перетаскивать")[0]
            self.products_hint.set(base)

    @staticmethod
    def _dropped_paths(data: str, root: tk.Tk) -> list[Path]:
        paths = []
        for item in root.tk.splitlist(data):
            path = Path(item)
            if path.is_file():
                paths.append(path)
        return paths

    def _drop_set_file(self, event: object) -> None:
        paths = self._dropped_paths(event.data, self.root)
        if paths:
            self._apply_set_file(paths[0])

    def _drop_product_files(self, event: object) -> None:
        paths = self._dropped_paths(event.data, self.root)
        added = self._add_product_paths(paths)
        if added:
            self.status.set(f"Добавлено файлов: {added}. Всего: {len(self.product_files)}")

    # ----- Настройки -----

    def _options_to_json(self, options: FileOptions) -> dict:
        return asdict(options)

    @staticmethod
    def _options_from_json(data: object) -> FileOptions:
        options = FileOptions()
        if isinstance(data, dict):
            for field in ("code_column", "name_column", "first_row", "sheet", "encoding"):
                value = data.get(field)
                if isinstance(value, str):
                    setattr(options, field, value)
        return options

    def _collect_settings_dict(self) -> dict:
        self._sync_set_options()
        self._sync_default_options()
        return {
            "version": 1,
            "set_file": self.set_file.get(),
            "set_options": self._options_to_json(self.set_options),
            "default_options": self._options_to_json(self.default_options),
            "product_files": [
                {
                    "path": str(entry.path),
                    "options": (
                        self._options_to_json(entry.options)
                        if entry.options is not None
                        else None
                    ),
                }
                for entry in self.product_files
            ],
            "output_directory": self.output_directory.get(),
            "base_name": self.base_name.get(),
        }

    def _save_settings(self) -> None:
        try:
            settings_path().write_text(
                json.dumps(self._collect_settings_dict(), ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError:
            pass

    def _load_settings(self) -> None:
        try:
            raw = settings_path().read_text(encoding="utf-8")
            data = json.loads(raw)
        except (OSError, ValueError):
            return
        if not isinstance(data, dict):
            return

        set_file = data.get("set_file")
        if isinstance(set_file, str) and set_file:
            self.set_file.set(set_file)
            self._refresh_sheet_choices(set_file)
        self.set_options = self._options_from_json(data.get("set_options"))
        self.set_code_column.set(self.set_options.code_column)
        self.set_name_column.set(self.set_options.name_column)
        self.set_first_row.set(self.set_options.first_row)
        if self.set_options.sheet:
            self.set_sheet.set(sheet_label(self.set_options.sheet))
        self.set_encoding.set(encoding_label(self.set_options.encoding))

        self.default_options = self._options_from_json(data.get("default_options"))
        self.default_code_column.set(self.default_options.code_column)
        self.default_name_column.set(self.default_options.name_column)
        self.default_first_row.set(self.default_options.first_row)

        product_files = data.get("product_files")
        if isinstance(product_files, list):
            for item in product_files:
                if not isinstance(item, dict) or not isinstance(item.get("path"), str):
                    continue
                options = item.get("options")
                self.product_files.append(
                    ProductEntry(
                        path=Path(item["path"]),
                        options=(
                            self._options_from_json(options)
                            if options is not None
                            else None
                        ),
                    )
                )
            self._refresh_product_list()

        output_directory = data.get("output_directory")
        if isinstance(output_directory, str) and output_directory:
            self.output_directory.set(output_directory)
        base_name = data.get("base_name")
        if isinstance(base_name, str) and base_name.strip():
            self.base_name.set(base_name)

        if self.set_file.get() or self.product_files:
            self.status.set("Восстановлены настройки прошлого сеанса")

    def _on_close(self) -> None:
        self._save_settings()
        if self._poll_job is not None:
            self.root.after_cancel(self._poll_job)
            self._poll_job = None
        self.root.destroy()

    def _sync_set_options(self) -> None:
        self.set_options = FileOptions(
            code_column=self.set_code_column.get(),
            name_column=self.set_name_column.get(),
            first_row=self.set_first_row.get(),
            sheet=sheet_name(self.set_sheet.get()),
            encoding=encoding_code(self.set_encoding.get()),
        )

    def _sync_default_options(self) -> None:
        self.default_options = FileOptions(
            code_column=self.default_code_column.get(),
            name_column=self.default_name_column.get(),
            first_row=self.default_first_row.get(),
        )

    # ----- Файл наборов -----

    def _browse_set_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Выберите файл наборов", filetypes=SOURCE_FILE_TYPES
        )
        if path:
            self._apply_set_file(Path(path))

    def _apply_set_file(self, path: Path) -> None:
        self.set_file.set(str(path))
        self.output_directory.set(str(path.parent))
        self._refresh_sheet_choices(str(path))
        self.status.set("Файл наборов выбран")

    def _refresh_sheet_choices(self, path: str) -> None:
        values = [FIRST_SHEET_LABEL]
        try:
            values += list_sheets(Path(path))
        except ValidationError:
            pass
        self.set_sheet_combo.configure(values=values)
        current = self.set_sheet.get()
        if current not in values:
            self.set_sheet.set(FIRST_SHEET_LABEL)

    # ----- Файлы товаров -----

    def _add_product_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Выберите файлы с кодами товаров", filetypes=SOURCE_FILE_TYPES
        )
        added = self._add_product_paths([Path(raw_path) for raw_path in paths])
        if added:
            self.status.set(f"Добавлено файлов: {added}. Всего: {len(self.product_files)}")

    def _add_product_paths(self, paths: list[Path]) -> int:
        known = {entry.path for entry in self.product_files}
        added = 0
        for path in paths:
            if path not in known:
                self.product_files.append(ProductEntry(path=path))
                known.add(path)
                added += 1
        if added:
            self._refresh_product_list()
        return added

    def _refresh_product_list(self) -> None:
        self.products_list.delete(0, tk.END)
        for index, entry in enumerate(self.product_files, start=1):
            marker = " *" if entry.options is not None else ""
            self.products_list.insert(tk.END, f"{index}. {entry.path.name}{marker}")

    def _selected_indices(self) -> tuple[int, ...]:
        return tuple(int(index) for index in self.products_list.curselection())

    def _remove_selected(self) -> None:
        indices = self._selected_indices()
        if not indices:
            self.status.set("Выберите файл в списке товаров")
            return
        for index in reversed(indices):
            del self.product_files[index]
        self._refresh_product_list()
        self.status.set(f"Файлов товаров осталось: {len(self.product_files)}")

    def _clear_products(self) -> None:
        self.product_files.clear()
        self._refresh_product_list()
        self.status.set("Список файлов товаров очищен")

    def _move_selected(self, direction: int) -> None:
        indices = self._selected_indices()
        if len(indices) != 1:
            self.status.set("Для перемещения выберите один файл")
            return
        index = indices[0]
        new_index = index + direction
        if new_index < 0 or new_index >= len(self.product_files):
            return
        self.product_files[index], self.product_files[new_index] = (
            self.product_files[new_index],
            self.product_files[index],
        )
        self._refresh_product_list()
        self.products_list.selection_set(new_index)
        self.products_list.see(new_index)

    def _show_selected_path(self, _event: object = None) -> None:
        indices = self._selected_indices()
        if len(indices) == 1:
            self.status.set(str(self.product_files[indices[0]].path))

    def _edit_selected_options(self) -> None:
        indices = self._selected_indices()
        if len(indices) != 1:
            self.status.set("Для настройки выберите один файл")
            return
        index = indices[0]
        entry = self.product_files[index]
        self._sync_default_options()
        FileOptionsDialog(self, entry)
        self._refresh_product_list()
        self.products_list.selection_set(index)
        self.products_list.see(index)

    # ----- Папка сохранения -----

    def _browse_output(self) -> None:
        path = filedialog.askdirectory(title="Выберите папку для итоговых файлов")
        if path:
            self.output_directory.set(path)

    def _open_output(self) -> None:
        path = Path(self.output_directory.get().strip())
        if not path.is_dir():
            messagebox.showerror("Папка не найдена", f"Папка не существует:\n{path}")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except OSError as exc:
            messagebox.showerror("Не удалось открыть папку", str(exc))

    # ----- Сбор настроек -----

    @staticmethod
    def _mapping_from(path: Path, options: FileOptions) -> FileMapping:
        return FileMapping(
            path=path,
            code_column=parse_column(options.code_column),
            name_column=parse_column(options.name_column),
            first_row=parse_first_row(options.first_row),
            sheet=options.sheet or None,
            encoding=options.encoding or None,
        )

    def _collect_settings(self) -> tuple[FileMapping, list[FileMapping], Path, str]:
        if not self.set_file.get().strip():
            raise ValidationError("Выберите файл наборов.")
        if not self.product_files:
            raise ValidationError("Добавьте хотя бы один файл с кодами товаров.")
        output_text = self.output_directory.get().strip()
        if not output_text:
            raise ValidationError("Выберите папку для сохранения.")

        self._sync_set_options()
        self._sync_default_options()
        set_mapping = self._mapping_from(
            Path(self.set_file.get().strip()), self.set_options
        )
        product_mappings = [
            self._mapping_from(
                entry.path,
                entry.options if entry.options is not None else self.default_options,
            )
            for entry in self.product_files
        ]
        return (
            set_mapping,
            product_mappings,
            Path(output_text),
            sanitize_base_name(self.base_name.get()),
        )

    # ----- Предварительная проверка -----

    def _start_preview(self) -> None:
        if self.busy:
            return
        try:
            set_mapping, product_mappings, _output, _name = self._collect_settings()
        except ValidationError as exc:
            messagebox.showerror("Проверьте настройки", str(exc))
            return

        self._set_busy(True)
        self.status.set("Чтение и проверка кодов…")
        worker = threading.Thread(
            target=self._preview_worker,
            args=(set_mapping, product_mappings),
            daemon=True,
        )
        worker.start()

    def _preview_worker(
        self, set_mapping: FileMapping, product_mappings: list[FileMapping]
    ) -> None:
        try:
            result = inspect_inputs(set_mapping, product_mappings)
            self.events.put(("preview", result))
        except Exception as exc:
            traceback.print_exc()
            self.events.put(("error", exc))

    def _show_preview(self, result: PreviewResult) -> None:
        lines: list[str] = []
        if result.sets.error is not None:
            lines.append(f"Наборы: {result.sets.label} — ошибка: {result.sets.error}")
        else:
            lines.append(f"Наборы: {result.sets.label} — {result.sets.rows_count} кодов")
        lines.append("")
        lines.append("Товары:")
        for product in result.products:
            if product.error is not None:
                lines.append(f"  • {product.label} — ошибка: {product.error}")
            else:
                lines.append(f"  • {product.label} — {product.rows_count} кодов")
        if (
            result.sets.rows_count is not None
            and all(product.error is None for product in result.products)
            and result.products
        ):
            total = result.sets.rows_count * len(result.products)
            lines.append("")
            lines.append(f"Строк в файле Контур: {total}")
        lines.append("")
        if result.ok:
            lines.append("Ошибок не найдено. Можно формировать файлы.")
        else:
            lines.append("Проблемы:")
            for issue in result.issues:
                lines.append(f"  • {issue}")
            errors = [result.sets.error] + [p.error for p in result.products]
            if not result.issues and any(errors):
                lines.append("  • Исправьте ошибки чтения файлов выше.")

        dialog = tk.Toplevel(self.root)
        dialog.title("Предварительная проверка")
        dialog.configure(background=self.colors["bg"])
        dialog.transient(self.root)
        dialog.geometry("640x420")
        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        text = tk.Text(
            frame,
            wrap="word",
            background=self.colors["control"],
            foreground=self.colors["text"],
            insertbackground=self.colors["text"],
            highlightbackground=self.colors["border"],
            highlightthickness=1,
            borderwidth=0,
            font=("Segoe UI", 10),
        )
        text.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        text.configure(yscrollcommand=scroll.set)
        text.insert("1.0", "\n".join(lines))
        text.configure(state="disabled")
        ttk.Button(frame, text="Закрыть", command=dialog.destroy).grid(
            row=1, column=0, columnspan=2, sticky="e", pady=(12, 0)
        )

    # ----- Экспорт -----

    def _start_export(self) -> None:
        if self.busy:
            return
        try:
            settings = self._collect_settings()
        except ValidationError as exc:
            messagebox.showerror("Проверьте настройки", str(exc))
            return

        set_mapping, product_mappings, output_directory, base_name = settings
        expected_paths = [
            output_directory / f"{base_name} — Контур.xlsx",
            output_directory / f"{base_name} — ввод в оборот.xlsx",
        ]
        existing = [path.name for path in expected_paths if path.exists()]
        overwrite = False
        if existing:
            overwrite = messagebox.askyesno(
                "Перезаписать файлы?",
                "Следующие файлы уже существуют:\n\n"
                + "\n".join(existing)
                + "\n\nПерезаписать их?",
            )
            if not overwrite:
                return

        self._set_busy(True)
        self.status.set("Чтение кодов, проверка и формирование файлов…")
        worker = threading.Thread(
            target=self._export_worker,
            args=(set_mapping, product_mappings, output_directory, base_name, overwrite),
            daemon=True,
        )
        worker.start()

    def _export_worker(
        self,
        set_mapping: FileMapping,
        product_mappings: list[FileMapping],
        output_directory: Path,
        base_name: str,
        overwrite: bool,
    ) -> None:
        try:
            result = export_files(
                set_mapping=set_mapping,
                component_mappings=product_mappings,
                output_directory=output_directory,
                base_name=base_name,
                overwrite=overwrite,
            )
            self.events.put(("success", result))
        except Exception as exc:
            if not isinstance(exc, (ValidationError, FileExistsError)):
                traceback.print_exc()
            self.events.put(("error", exc))

    def _poll_events(self) -> None:
        try:
            while True:
                event, payload = self.events.get_nowait()
                self._set_busy(False)
                if event == "success":
                    result = payload
                    if not isinstance(result, ExportResult):
                        raise TypeError("Неожиданный результат экспорта")
                    self._save_settings()
                    self.status.set(
                        f"Готово: {result.sets_count} наборов, "
                        f"{result.product_rows_count} строк с товарами"
                    )
                    messagebox.showinfo(
                        "Файлы готовы",
                        f"Создано наборов: {result.sets_count}\n"
                        f"Строк с товарами: {result.product_rows_count}\n\n"
                        f"{result.kontur_path.name}\n{result.turnover_path.name}\n\n"
                        f"Папка: {result.kontur_path.parent}",
                    )
                elif event == "preview":
                    result = payload
                    if not isinstance(result, PreviewResult):
                        raise TypeError("Неожиданный результат проверки")
                    self.status.set(
                        "Проверка завершена: ошибок не найдено"
                        if result.ok
                        else "Проверка завершена: есть проблемы"
                    )
                    self._show_preview(result)
                else:
                    error = payload
                    self.status.set("Ошибка при формировании файлов")
                    messagebox.showerror("Не удалось выполнить операцию", str(error))
        except queue.Empty:
            pass
        self._poll_job = self.root.after(100, self._poll_events)

    def _set_busy(self, busy: bool) -> None:
        self.busy = busy
        state = "disabled" if busy else "normal"
        self.generate_button.configure(state=state)
        self.preview_button.configure(state=state)
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()


class FileOptionsDialog:
    """Модальный диалог индивидуальных настроек одного файла товаров."""

    def __init__(self, app: AggregatorApp, entry: ProductEntry) -> None:
        self.app = app
        self.entry = entry
        base = entry.options if entry.options is not None else app.default_options

        self.dialog = tk.Toplevel(app.root)
        self.dialog.title(f"Настройки файла — {entry.path.name}")
        self.dialog.configure(background=app.colors["bg"])
        self.dialog.transient(app.root)
        self.dialog.resizable(False, False)

        frame = ttk.Frame(self.dialog, padding=16)
        frame.pack(fill="both", expand=True)

        self.code_column = tk.StringVar(value=base.code_column)
        self.name_column = tk.StringVar(value=base.name_column)
        self.first_row = tk.StringVar(value=base.first_row)
        self.sheet = tk.StringVar(value=sheet_label(base.sheet))
        self.encoding = tk.StringVar(value=encoding_label(base.encoding))

        rows = [
            ("Столбец кода", ttk.Entry(frame, textvariable=self.code_column, width=8)),
            ("Столбец названия", ttk.Entry(frame, textvariable=self.name_column, width=8)),
            ("Первая строка данных", ttk.Entry(frame, textvariable=self.first_row, width=8)),
        ]
        sheet_values = [FIRST_SHEET_LABEL]
        try:
            sheet_values += list_sheets(entry.path)
        except ValidationError:
            pass
        self.sheet_combo = ttk.Combobox(
            frame,
            textvariable=self.sheet,
            values=sheet_values,
            state="readonly",
            width=30,
        )
        if self.sheet.get() not in sheet_values:
            self.sheet.set(FIRST_SHEET_LABEL)
        rows.append(("Лист", self.sheet_combo))
        self.encoding_combo = ttk.Combobox(
            frame,
            textvariable=self.encoding,
            values=[label for label, _code in ENCODING_CHOICES],
            state="readonly",
            width=30,
        )
        rows.append(("Кодировка (для CSV)", self.encoding_combo))

        for row_index, (label, widget) in enumerate(rows):
            ttk.Label(frame, text=label).grid(
                row=row_index, column=0, sticky="w", pady=4, padx=(0, 12)
            )
            widget.grid(row=row_index, column=1, sticky="w", pady=4)

        ttk.Label(
            frame,
            text="Кодировка и лист учитываются только для файлов соответствующего типа.",
            style="Muted.TLabel",
            wraplength=340,
        ).grid(row=len(rows), column=0, columnspan=2, sticky="w", pady=(8, 0))

        buttons = ttk.Frame(frame)
        buttons.grid(row=len(rows) + 1, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(buttons, text="Сбросить к общим", command=self._reset).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Отмена", command=self.dialog.destroy).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(
            buttons, text="Сохранить", command=self._save, style="Accent.TButton"
        ).pack(side="left")

        self.dialog.grab_set()
        self.dialog.wait_window()

    def _save(self) -> None:
        try:
            parse_column(self.code_column.get())
            parse_column(self.name_column.get())
            parse_first_row(self.first_row.get())
        except ValidationError as exc:
            messagebox.showerror("Проверьте настройки", str(exc), parent=self.dialog)
            return
        self.entry.options = FileOptions(
            code_column=self.code_column.get().strip() or "A",
            name_column=self.name_column.get().strip() or "C",
            first_row=self.first_row.get().strip() or "1",
            sheet=sheet_name(self.sheet.get()),
            encoding=encoding_code(self.encoding.get()),
        )
        self.app.status.set(f"Для файла {self.entry.path.name} заданы индивидуальные настройки")
        self.dialog.destroy()

    def _reset(self) -> None:
        self.entry.options = None
        self.app.status.set(
            f"Файл {self.entry.path.name} снова использует общие настройки"
        )
        self.dialog.destroy()


def main() -> None:
    if TkinterDnD is not None:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    AggregatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
