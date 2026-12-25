from __future__ import annotations

import csv
import os
import re
import tempfile
import xlrd
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Iterable, Sequence

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string


class ValidationError(ValueError):
    """Ошибка исходных данных или настроек, понятная пользователю."""


@dataclass(frozen=True)
class FileMapping:
    """Расположение данных в одном исходном файле Excel/CSV.

    Номера столбцов и строк однобазовые: A = 1, первая строка = 1.
    sheet — имя листа книги; None — первый лист. Игнорируется для CSV.
    encoding — кодировка CSV ("utf-8", "utf-8-sig", "cp1251", …);
    None — автоопределение (UTF-8 с/без BOM, затем Windows-1251).
    Игнорируется для Excel.
    """

    path: Path
    code_column: int = 1
    name_column: int = 3
    first_row: int = 1
    sheet: str | None = None
    encoding: str | None = None


@dataclass(frozen=True)
class CodeRow:
    code: str
    name: str
    source_row: int


@dataclass(frozen=True)
class ExportResult:
    kontur_path: Path
    turnover_path: Path
    sets_count: int
    product_rows_count: int


@dataclass(frozen=True)
class FilePreview:
    """Результат чтения одного файла при предварительной проверке."""

    label: str
    rows_count: int | None
    error: str | None


@dataclass(frozen=True)
class PreviewResult:
    """Сводка предварительной проверки входных файлов без экспорта."""

    sets: FilePreview
    products: tuple[FilePreview, ...]
    issues: tuple[str, ...]

    @property
    def ok(self) -> bool:
        return (
            self.sets.error is None
            and not self.issues
            and all(product.error is None for product in self.products)
        )


@dataclass(frozen=True)
class _SourceRows:
    label: str
    rows: list[CodeRow]


_CRYPTO_TAIL = re.compile(r"(?:_x001D_|\x1D)(?:91|92|93).*$", re.IGNORECASE | re.DOTALL)
_INVALID_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1F]')
_OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")


def parse_column(value: str | int) -> int:
    """Преобразует A, B, … или 1, 2, … в однобазовый номер столбца."""

    if isinstance(value, int):
        result = value
    else:
        text = value.strip().upper()
        if not text:
            raise ValidationError("Укажите столбец.")
        if text.isdigit():
            result = int(text)
        else:
            try:
                result = column_index_from_string(text)
            except ValueError as exc:
                raise ValidationError(
                    f"Некорректный столбец «{value}». Используйте букву (A, B, C) или номер."
                ) from exc
    if result < 1 or result > 16384:
        raise ValidationError("Номер столбца должен быть от 1 до 16384.")
    return result


def parse_first_row(value: str | int) -> int:
    try:
        result = int(value)
    except (TypeError, ValueError) as exc:
        raise ValidationError("Первая строка данных должна быть целым числом.") from exc
    if result < 1:
        raise ValidationError("Первая строка данных не может быть меньше 1.")
    return result


def sanitize_base_name(value: str) -> str:
    result = _INVALID_FILENAME.sub("_", value).strip().rstrip(".")
    if not result:
        raise ValidationError("Укажите имя для итоговых файлов.")
    return result


def code_without_crypto(code: str) -> str:
    """Удаляет GS и криптохвост AI 91/92/93, не меняя остальную часть кода."""

    return _CRYPTO_TAIL.sub("", code)


def _is_empty(value: object) -> bool:
    return value is None or value == ""


def _cell(values: Sequence[object], index: int) -> object:
    return values[index] if index < len(values) else None


def _select_sheet(sheet_names: Sequence[str], requested: str | None, label: str) -> str:
    if requested is None:
        return sheet_names[0]
    if requested in sheet_names:
        return requested
    available = ", ".join(sheet_names)
    raise ValidationError(
        f"{label}: лист «{requested}» не найден. Доступные листы: {available}."
    )


def list_sheets(path: Path) -> list[str]:
    """Возвращает имена листов книги XLSX/XLSM/XLS. Для CSV — пустой список."""

    path = Path(path)
    if not path.is_file():
        raise ValidationError(f"Файл не найден: {path}")
    data = path.read_bytes()
    try:
        if data.startswith(b"PK"):
            workbook = openpyxl.load_workbook(BytesIO(data), read_only=True)
            try:
                return list(workbook.sheetnames)
            finally:
                workbook.close()
        if data.startswith(_OLE_SIGNATURE):
            return list(xlrd.open_workbook(file_contents=data).sheet_names())
        return []
    except Exception as exc:
        raise ValidationError(f"Не удалось прочитать {path.name}: {exc}") from exc


def _read_ooxml(data: bytes, mapping: FileMapping) -> list[tuple[int, object, object]]:
    workbook = openpyxl.load_workbook(
        BytesIO(data), read_only=True, data_only=False
    )
    try:
        sheet_name = _select_sheet(
            workbook.sheetnames, mapping.sheet, Path(mapping.path).name
        )
        sheet = workbook[sheet_name]
        result = []
        for row_number, values in enumerate(
            sheet.iter_rows(min_row=mapping.first_row, values_only=True),
            start=mapping.first_row,
        ):
            result.append(
                (
                    row_number,
                    _cell(values, mapping.code_column - 1),
                    _cell(values, mapping.name_column - 1),
                )
            )
        return result
    finally:
        workbook.close()


def _read_legacy_xls(data: bytes, mapping: FileMapping) -> list[tuple[int, object, object]]:
    try:
        workbook = xlrd.open_workbook(file_contents=data)
    except xlrd.XLRDError as exc:
        raise ValidationError(f"Не удалось прочитать старый XLS: {exc}") from exc
    sheet = workbook.sheet_by_name(
        _select_sheet(workbook.sheet_names(), mapping.sheet, Path(mapping.path).name)
    )
    result = []
    for row_index in range(mapping.first_row - 1, sheet.nrows):
        code = (
            sheet.cell_value(row_index, mapping.code_column - 1)
            if mapping.code_column <= sheet.ncols
            else None
        )
        name = (
            sheet.cell_value(row_index, mapping.name_column - 1)
            if mapping.name_column <= sheet.ncols
            else None
        )
        result.append((row_index + 1, code, name))
    return result


def _decode_csv_text(data: bytes, encoding: str | None, label: str) -> str:
    if encoding:
        try:
            return data.decode(encoding)
        except LookupError as exc:
            raise ValidationError(
                f"{label}: неизвестная кодировка «{encoding}»."
            ) from exc
        except UnicodeDecodeError as exc:
            raise ValidationError(
                f"{label}: файл не читается в кодировке {encoding}. "
                "Выберите другую кодировку в настройках файла."
            ) from exc
    for candidate in ("utf-8-sig", "cp1251"):
        try:
            return data.decode(candidate)
        except UnicodeDecodeError:
            continue
    raise ValidationError(f"{label}: не удалось определить кодировку файла.")


def _read_csv(data: bytes, mapping: FileMapping) -> list[tuple[int, object, object]]:
    label = Path(mapping.path).name
    text = _decode_csv_text(data, mapping.encoding, label)
    if not text.strip():
        return []
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=";,\t")
        reader = csv.reader(text.splitlines(), dialect)
    except csv.Error:
        reader = csv.reader(text.splitlines(), delimiter=";")
    result = []
    for row_number, values in enumerate(reader, start=1):
        if row_number < mapping.first_row:
            continue
        result.append(
            (
                row_number,
                _cell(values, mapping.code_column - 1),
                _cell(values, mapping.name_column - 1),
            )
        )
    return result


def read_code_rows(mapping: FileMapping) -> list[CodeRow]:
    """Читает коды и названия из XLSX/XLSM/XLS/CSV.

    Формат определяется по сигнатуре содержимого, а не по расширению:
    ZIP-сигнатура — OOXML, OLE — старый XLS, остальное — текстовый CSV.
    """

    path = Path(mapping.path)
    if not path.is_file():
        raise ValidationError(f"Файл не найден: {path}")
    if mapping.code_column < 1 or mapping.name_column < 1 or mapping.first_row < 1:
        raise ValidationError(f"Некорректные настройки столбцов для файла {path.name}.")

    data = path.read_bytes()
    try:
        if data.startswith(b"PK"):
            raw_rows = _read_ooxml(data, mapping)
        elif data.startswith(_OLE_SIGNATURE):
            raw_rows = _read_legacy_xls(data, mapping)
        else:
            raw_rows = _read_csv(data, mapping)
    except ValidationError:
        raise
    except Exception as exc:
        raise ValidationError(f"Не удалось прочитать {path.name}: {exc}") from exc

    rows: list[CodeRow] = []
    for row_number, code, name in raw_rows:
        if _is_empty(code) and _is_empty(name):
            continue
        if _is_empty(code):
            raise ValidationError(f"{path.name}, строка {row_number}: пустой код.")
        if _is_empty(name):
            raise ValidationError(f"{path.name}, строка {row_number}: пустое название.")
        if not isinstance(code, str):
            raise ValidationError(
                f"{path.name}, строка {row_number}: код должен быть сохранён как текст, "
                "иначе могут потеряться ведущие нули."
            )
        if not isinstance(name, str) or not name.strip():
            raise ValidationError(
                f"{path.name}, строка {row_number}: название должно быть непустым текстом."
            )
        if code != code.strip():
            raise ValidationError(
                f"{path.name}, строка {row_number}: удалите пробелы по краям кода."
            )
        if code.startswith("="):
            raise ValidationError(
                f"{path.name}, строка {row_number}: формулы в столбце кодов не поддерживаются."
            )
        rows.append(CodeRow(code=code, name=name, source_row=row_number))

    if not rows:
        raise ValidationError(f"{path.name}: не найдено данных с указанными настройками.")
    return rows


def _validate_global_uniqueness(sources: Iterable[_SourceRows]) -> None:
    seen: dict[str, tuple[str, int]] = {}
    for source in sources:
        local_seen: dict[str, int] = {}
        for row in source.rows:
            if row.code in local_seen:
                raise ValidationError(
                    f"{source.label}: код из строки {row.source_row} повторяет код "
                    f"из строки {local_seen[row.code]}."
                )
            local_seen[row.code] = row.source_row
            if row.code in seen:
                other_label, other_row = seen[row.code]
                raise ValidationError(
                    f"Один и тот же код найден в файлах {other_label} (строка {other_row}) "
                    f"и {source.label} (строка {row.source_row})."
                )
            seen[row.code] = (source.label, row.source_row)


def _find_input_issues(
    set_source: _SourceRows, component_sources: Sequence[_SourceRows]
) -> list[str]:
    """Собирает все проблемы входных данных, не прерываясь на первой."""

    if not component_sources:
        return ["Добавьте хотя бы один файл с товарами."]
    issues: list[str] = []
    expected = len(set_source.rows)
    for source in component_sources:
        actual = len(source.rows)
        if actual != expected:
            issues.append(
                f"Количество кодов не совпадает: в файле наборов {expected}, "
                f"а в файле {source.label} — {actual}."
            )
    try:
        _validate_global_uniqueness([set_source, *component_sources])
    except ValidationError as exc:
        issues.append(str(exc))

    short_seen: dict[str, int] = {}
    for row in set_source.rows:
        short_code = code_without_crypto(row.code)
        if not short_code:
            issues.append(
                f"{set_source.label}, строка {row.source_row}: пустой код без криптохвоста."
            )
            continue
        if short_code in short_seen:
            issues.append(
                f"После удаления криптохвоста коды наборов в строках "
                f"{short_seen[short_code]} и {row.source_row} совпали."
            )
        else:
            short_seen[short_code] = row.source_row
    return issues


def _validate_inputs(
    set_source: _SourceRows, component_sources: Sequence[_SourceRows]
) -> None:
    issues = _find_input_issues(set_source, component_sources)
    if issues:
        raise ValidationError(issues[0])


def inspect_inputs(
    set_mapping: FileMapping, component_mappings: Sequence[FileMapping]
) -> PreviewResult:
    """Читает входные файлы и собирает количество кодов и все ошибки.

    Ничего не записывает и не выбрасывает исключений при ошибках данных.
    """

    set_rows: list[CodeRow] | None = None
    set_error: str | None = None
    try:
        set_rows = read_code_rows(set_mapping)
    except (ValidationError, OSError) as exc:
        set_error = str(exc)
    sets_preview = FilePreview(
        label=Path(set_mapping.path).name,
        rows_count=len(set_rows) if set_rows is not None else None,
        error=set_error,
    )

    product_previews: list[FilePreview] = []
    component_sources: list[_SourceRows] = []
    for mapping in component_mappings:
        label = Path(mapping.path).name
        try:
            rows = read_code_rows(mapping)
        except (ValidationError, OSError) as exc:
            product_previews.append(
                FilePreview(label=label, rows_count=None, error=str(exc))
            )
        else:
            product_previews.append(
                FilePreview(label=label, rows_count=len(rows), error=None)
            )
            component_sources.append(_SourceRows(label, rows))

    issues: list[str] = []
    if not component_mappings:
        issues.append("Добавьте хотя бы один файл с товарами.")
    elif set_rows is not None and len(component_sources) == len(product_previews):
        issues = _find_input_issues(
            _SourceRows(sets_preview.label, set_rows), component_sources
        )
    return PreviewResult(
        sets=sets_preview,
        products=tuple(product_previews),
        issues=tuple(issues),
    )


def _new_workbook(sheet_name: str, headers: Sequence[str]) -> tuple[Workbook, object]:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    sheet.append(list(headers))
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center")
    sheet.freeze_panes = "A2"
    return workbook, sheet


def _format_text_column(sheet: object, column: str, width: float) -> None:
    sheet.column_dimensions[column].width = width
    for cell in sheet[column]:
        # Явно сохраняем даже строки, начинающиеся с "=", как текст, а не формулы.
        cell.data_type = "s"
        cell.number_format = "@"
        cell.alignment = Alignment(vertical="top")


def build_kontur_workbook(
    set_rows: Sequence[CodeRow], components: Sequence[Sequence[CodeRow]]
) -> Workbook:
    workbook, sheet = _new_workbook(
        "template",
        [
            "Название набора",
            "Код идентификации набора",
            "Наименование товара",
            "Код маркировки",
        ],
    )
    for index, set_row in enumerate(set_rows):
        for component in components:
            product = component[index]
            sheet.append([set_row.name, set_row.code, product.name, product.code])

    _format_text_column(sheet, "A", 110)
    _format_text_column(sheet, "B", 43)
    _format_text_column(sheet, "C", 95)
    _format_text_column(sheet, "D", 43)
    return workbook


def build_turnover_workbook(set_rows: Sequence[CodeRow]) -> Workbook:
    workbook, sheet = _new_workbook(
        "Коды наборов", ["Код идентификации набора"]
    )
    for row in set_rows:
        sheet.append([code_without_crypto(row.code)])
    _format_text_column(sheet, "A", 36)
    return workbook


def export_files(
    set_mapping: FileMapping,
    component_mappings: Sequence[FileMapping],
    output_directory: Path,
    base_name: str = "Агрегация наборов",
    overwrite: bool = False,
) -> ExportResult:
    """Формирует оба XLSX. Коды не пересчитываются и не проходят через LibreOffice."""

    set_source = _SourceRows(Path(set_mapping.path).name, read_code_rows(set_mapping))
    component_sources = [
        _SourceRows(Path(mapping.path).name, read_code_rows(mapping))
        for mapping in component_mappings
    ]
    _validate_inputs(set_source, component_sources)

    safe_name = sanitize_base_name(base_name)
    output_directory = Path(output_directory)
    output_directory.mkdir(parents=True, exist_ok=True)
    kontur_path = output_directory / f"{safe_name} — Контур.xlsx"
    turnover_path = output_directory / f"{safe_name} — ввод в оборот.xlsx"
    existing = [path.name for path in (kontur_path, turnover_path) if path.exists()]
    if existing and not overwrite:
        raise FileExistsError(", ".join(existing))

    kontur_workbook = build_kontur_workbook(
        set_source.rows, [source.rows for source in component_sources]
    )
    turnover_workbook = build_turnover_workbook(set_source.rows)

    temporary_paths: list[Path] = []
    try:
        for workbook, final_path in (
            (kontur_workbook, kontur_path),
            (turnover_workbook, turnover_path),
        ):
            descriptor, temporary_name = tempfile.mkstemp(
                prefix=".aggregation_", suffix=".xlsx", dir=output_directory
            )
            os.close(descriptor)
            temporary_path = Path(temporary_name)
            temporary_paths.append(temporary_path)
            workbook.save(temporary_path)
            workbook.close()
        os.replace(temporary_paths[0], kontur_path)
        os.replace(temporary_paths[1], turnover_path)
    finally:
        for temporary_path in temporary_paths:
            if temporary_path.exists():
                temporary_path.unlink()

    return ExportResult(
        kontur_path=kontur_path,
        turnover_path=turnover_path,
        sets_count=len(set_source.rows),
        product_rows_count=len(set_source.rows) * len(component_sources),
    )
