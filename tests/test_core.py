from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl import Workbook

from aggregator import (
    FileMapping,
    ValidationError,
    code_without_crypto,
    export_files,
    inspect_inputs,
    list_sheets,
    parse_column,
    parse_first_row,
)


def write_source(path: Path, rows: list[tuple[str, str]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    for code, name in rows:
        sheet.append([code, "04650000000000", name])
    workbook.save(path)
    workbook.close()


def write_source_two_sheets(
    path: Path, filler_rows: list[tuple[str, str]], data_rows: list[tuple[str, str]]
) -> None:
    workbook = Workbook()
    filler = workbook.active
    filler.title = "Черновик"
    for code, name in filler_rows:
        filler.append([code, "04650000000000", name])
    data = workbook.create_sheet("Данные")
    for code, name in data_rows:
        data.append([code, "04650000000000", name])
    workbook.save(path)
    workbook.close()


def read_rows(path: Path) -> list[tuple[object, ...]]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = workbook[workbook.sheetnames[0]]
        return list(sheet.iter_rows(values_only=True))
    finally:
        workbook.close()


class CoreTests(unittest.TestCase):
    def test_column_and_row_parsing(self) -> None:
        self.assertEqual(parse_column("A"), 1)
        self.assertEqual(parse_column(" c "), 3)
        self.assertEqual(parse_column("12"), 12)
        self.assertEqual(parse_first_row("2"), 2)
        with self.assertRaises(ValidationError):
            parse_column("not-a-column")
        with self.assertRaises(ValidationError):
            parse_first_row(0)

    def test_crypto_tail_removal(self) -> None:
        self.assertEqual(
            code_without_crypto("0104650650852670215!JuKM_x001D_93Bh2A"),
            "0104650650852670215!JuKM",
        )
        self.assertEqual(
            code_without_crypto("0104650650852670215!JuKM_x001d_93Bh2A"),
            "0104650650852670215!JuKM",
        )
        self.assertEqual(
            code_without_crypto("0104650650852670215!JuKM\x1d93Bh2A"),
            "0104650650852670215!JuKM",
        )
        self.assertEqual(
            code_without_crypto("0104650650852670215!JuKM"),
            "0104650650852670215!JuKM",
        )

    def test_names_starting_with_equals_stay_text(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "sets.xlsx"
            product_path = root / "products.xlsx"
            write_source(
                set_path,
                [("0100000000000000215S001_x001D_93A001", "=Набор")],
            )
            write_source(
                product_path,
                [("0100000000000001215P001_x001D_93B001", "=Товар")],
            )
            result = export_files(
                FileMapping(set_path), [FileMapping(product_path)], root / "out"
            )
            workbook = openpyxl.load_workbook(result.kontur_path, data_only=False)
            try:
                sheet = workbook["template"]
                self.assertEqual(sheet["A2"].value, "=Набор")
                self.assertEqual(sheet["C2"].value, "=Товар")
                self.assertEqual(sheet["A2"].data_type, "s")
                self.assertEqual(sheet["C2"].data_type, "s")
            finally:
                workbook.close()

    def test_end_to_end_with_ooxml_disguised_as_xls(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "набор.xls"
            gel_path = root / "gel.xls"
            conditioner_path = root / "conditioner.xls"
            output = root / "output"

            set_rows = [
                (f"0104650650852670215!A{i:03d}_x001D_93T{i:03d}", "Набор тестовый")
                for i in range(2)
            ]
            gel_rows = [
                (f"0104620219555922215!G{i:03d}_x001D_93G{i:03d}", "Гель")
                for i in range(2)
            ]
            conditioner_rows = [
                (f"0104620219555489215!C{i:03d}_x001D_93C{i:03d}", "Кондиционер")
                for i in range(2)
            ]
            write_source(set_path, set_rows)
            write_source(gel_path, gel_rows)
            write_source(conditioner_path, conditioner_rows)

            result = export_files(
                FileMapping(set_path),
                [FileMapping(gel_path), FileMapping(conditioner_path)],
                output,
                base_name="Тест",
            )

            self.assertEqual(result.sets_count, 2)
            self.assertEqual(result.product_rows_count, 4)
            kontur_rows = read_rows(result.kontur_path)
            self.assertEqual(len(kontur_rows), 5)
            self.assertEqual(
                kontur_rows[0],
                (
                    "Название набора",
                    "Код идентификации набора",
                    "Наименование товара",
                    "Код маркировки",
                ),
            )
            self.assertEqual(
                kontur_rows[1],
                ("Набор тестовый", set_rows[0][0], "Гель", gel_rows[0][0]),
            )
            self.assertEqual(
                kontur_rows[2],
                (
                    "Набор тестовый",
                    set_rows[0][0],
                    "Кондиционер",
                    conditioner_rows[0][0],
                ),
            )
            self.assertEqual(kontur_rows[3][1], set_rows[1][0])

            turnover_rows = read_rows(result.turnover_path)
            self.assertEqual(turnover_rows[0], ("Код идентификации набора",))
            self.assertEqual(
                [row[0] for row in turnover_rows[1:]],
                ["0104650650852670215!A000", "0104650650852670215!A001"],
            )
            self.assertTrue(
                all("_x001D_" not in row[0] for row in turnover_rows[1:])
            )

    def test_mismatched_counts_are_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "sets.xlsx"
            product_path = root / "products.xlsx"
            write_source(
                set_path,
                [
                    ("0100000000000000215S001_x001D_93A001", "Набор 1"),
                    ("0100000000000000215S002_x001D_93A002", "Набор 2"),
                ],
            )
            write_source(
                product_path,
                [("0100000000000001215P001_x001D_93B001", "Товар 1")],
            )
            with self.assertRaisesRegex(ValidationError, "Количество кодов"):
                export_files(
                    FileMapping(set_path), [FileMapping(product_path)], root / "out"
                )

    def test_duplicate_codes_are_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "sets.xlsx"
            product_path = root / "products.xlsx"
            duplicate = "0100000000000000215S001_x001D_93A001"
            write_source(set_path, [(duplicate, "Набор 1"), (duplicate, "Набор 2")])
            write_source(
                product_path,
                [
                    ("0100000000000001215P001_x001D_93B001", "Товар 1"),
                    ("0100000000000001215P002_x001D_93B002", "Товар 2"),
                ],
            )
            with self.assertRaisesRegex(ValidationError, "повторяет"):
                export_files(
                    FileMapping(set_path), [FileMapping(product_path)], root / "out"
                )

    def test_sheet_selection_by_name(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "sets.xlsx"
            product_path = root / "products.xlsx"
            write_source_two_sheets(
                set_path,
                filler_rows=[("черновик", "Черновик")],
                data_rows=[("0100000000000000215S001_x001D_93A001", "Набор 1")],
            )
            write_source(
                product_path,
                [("0100000000000001215P001_x001D_93B001", "Товар 1")],
            )

            self.assertEqual(list_sheets(set_path), ["Черновик", "Данные"])

            result = export_files(
                FileMapping(set_path, sheet="Данные"),
                [FileMapping(product_path)],
                root / "out",
            )
            kontur_rows = read_rows(result.kontur_path)
            self.assertEqual(kontur_rows[1][0], "Набор 1")

            with self.assertRaisesRegex(ValidationError, "не найден"):
                export_files(
                    FileMapping(set_path, sheet="Нет такого"),
                    [FileMapping(product_path)],
                    root / "out2",
                )

    def test_csv_support(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "sets.csv"
            product_path = root / "products.csv"
            set_path.write_bytes(
                "Код;GTIN;Название\n"
                "0100000000000000215S001_x001D_93A001;04650000000000;Набор 1\n"
                "0100000000000000215S002_x001D_93A002;04650000000000;Набор 2\n".encode(
                    "utf-8-sig"
                )
            )
            product_path.write_bytes(
                "0100000000000001215P001_x001D_93B001;04650000000000;Товар 1\n"
                "0100000000000001215P002_x001D_93B002;04650000000000;Товар 2\n".encode(
                    "cp1251"
                )
            )

            result = export_files(
                FileMapping(set_path, first_row=2),
                [FileMapping(product_path, encoding="cp1251")],
                root / "out",
            )
            self.assertEqual(result.sets_count, 2)
            kontur_rows = read_rows(result.kontur_path)
            self.assertEqual(kontur_rows[1][0], "Набор 1")
            self.assertEqual(kontur_rows[2][2], "Товар 2")

            with self.assertRaisesRegex(ValidationError, "кодировке utf-8"):
                export_files(
                    FileMapping(set_path, first_row=2),
                    [FileMapping(product_path, encoding="utf-8")],
                    root / "out2",
                )

    def test_inspect_inputs(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            set_path = root / "sets.xlsx"
            gel_path = root / "gel.xlsx"
            balm_path = root / "balm.xlsx"
            write_source(
                set_path,
                [
                    ("0100000000000000215S001_x001D_93A001", "Набор 1"),
                    ("0100000000000000215S002_x001D_93A002", "Набор 2"),
                ],
            )
            write_source(
                gel_path,
                [
                    ("0100000000000001215P001_x001D_93B001", "Гель 1"),
                    ("0100000000000001215P002_x001D_93B002", "Гель 2"),
                ],
            )
            write_source(
                balm_path,
                [("0100000000000002215C001_x001D_93C001", "Бальзам 1")],
            )

            preview = inspect_inputs(
                FileMapping(set_path),
                [FileMapping(gel_path), FileMapping(balm_path), FileMapping(root / "нет.xlsx")],
            )
            self.assertFalse(preview.ok)
            self.assertEqual(preview.sets.rows_count, 2)
            self.assertEqual(preview.products[0].rows_count, 2)
            self.assertEqual(preview.products[1].rows_count, 1)
            self.assertIsNotNone(preview.products[2].error)
            self.assertIn("нет.xlsx", preview.products[2].error)
            self.assertEqual(preview.issues, ())

            preview = inspect_inputs(
                FileMapping(set_path), [FileMapping(gel_path), FileMapping(balm_path)]
            )
            self.assertFalse(preview.ok)
            self.assertTrue(any("Количество кодов" in issue for issue in preview.issues))

            preview = inspect_inputs(FileMapping(set_path), [FileMapping(gel_path)])
            self.assertTrue(preview.ok)
            self.assertEqual(preview.issues, ())
            self.assertIsNone(preview.sets.error)

            preview = inspect_inputs(FileMapping(set_path), [])
            self.assertFalse(preview.ok)
            self.assertTrue(any("хотя бы один файл" in issue for issue in preview.issues))


if __name__ == "__main__":
    unittest.main()
