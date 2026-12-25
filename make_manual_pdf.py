"""Собирает MANUAL.pdf — мануал по окну программы для сотрудников.

Запуск: python make_manual_pdf.py
Рядом создаётся MANUAL.pdf. Скриншот окна подставляется из screenshot.png,
если файл лежит рядом со скриптом (без него мануал тоже собирается).
"""

from __future__ import annotations

from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.fonts import addMapping
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Image,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

FONTS_DIR = Path("C:/Windows/Fonts")
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_PATH = BASE_DIR / "MANUAL.pdf"
SCREENSHOT_PATH = BASE_DIR / "screenshot.png"

ACCENT = colors.HexColor("#4F8CFF")
BORDER = colors.HexColor("#C9D2DE")
TEXT = colors.HexColor("#1A1D21")
MUTED = colors.HexColor("#5A6472")

pdfmetrics.registerFont(TTFont("Segoe", str(FONTS_DIR / "segoeui.ttf")))
pdfmetrics.registerFont(TTFont("Segoe-Bold", str(FONTS_DIR / "segoeuib.ttf")))
pdfmetrics.registerFont(TTFont("Segoe-Italic", str(FONTS_DIR / "segoeuii.ttf")))
pdfmetrics.registerFont(TTFont("Segoe-BoldItalic", str(FONTS_DIR / "segoeuiz.ttf")))
addMapping("Segoe", 0, 0, "Segoe")
addMapping("Segoe", 1, 0, "Segoe-Bold")
addMapping("Segoe", 0, 1, "Segoe-Italic")
addMapping("Segoe", 1, 1, "Segoe-BoldItalic")

styles = {
    "title": ParagraphStyle(
        "title", fontName="Segoe-Bold", fontSize=22, leading=27, textColor=TEXT
    ),
    "subtitle": ParagraphStyle(
        "subtitle", fontName="Segoe", fontSize=11, leading=15, textColor=MUTED
    ),
    "h2": ParagraphStyle(
        "h2",
        fontName="Segoe-Bold",
        fontSize=14,
        leading=18,
        textColor=ACCENT,
        spaceBefore=14,
        spaceAfter=6,
    ),
    "body": ParagraphStyle(
        "body", fontName="Segoe", fontSize=10.5, leading=15, textColor=TEXT
    ),
    "bullet": ParagraphStyle(
        "bullet",
        fontName="Segoe",
        fontSize=10.5,
        leading=15,
        textColor=TEXT,
        leftIndent=14,
        bulletIndent=4,
    ),
    "cell": ParagraphStyle(
        "cell", fontName="Segoe", fontSize=10, leading=13.5, textColor=TEXT
    ),
    "cell_header": ParagraphStyle(
        "cell_header", fontName="Segoe-Bold", fontSize=10, leading=13.5,
        textColor=colors.white,
    ),
    "caption": ParagraphStyle(
        "caption",
        fontName="Segoe-Italic",
        fontSize=9.5,
        leading=13,
        textColor=MUTED,
        alignment=TA_CENTER,
    ),
}


def para(text: str, style: str = "body") -> Paragraph:
    return Paragraph(text, styles[style])


def bullet(text: str) -> Paragraph:
    return Paragraph(text, styles["bullet"], bulletText="•")


def elements_table(rows: list[tuple[str, str]]) -> Table:
    data = [
        [Paragraph("Элемент", styles["cell_header"]), Paragraph("Что делает", styles["cell_header"])]
    ]
    for name, description in rows:
        data.append(
            [Paragraph(f"<b>{name}</b>", styles["cell"]), Paragraph(description, styles["cell"])]
        )
    table = Table(data, colWidths=[52 * mm, 122 * mm])
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), ACCENT),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F6FC")]),
                ("GRID", (0, 0), (-1, -1), 0.5, BORDER),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    return table


def build_story() -> list:
    story = [
        para("Агрегатор наборов для Контур", "title"),
        Spacer(1, 2 * mm),
        para("Мануал по окну программы: какая кнопка для чего", "subtitle"),
        Spacer(1, 5 * mm),
        para(
            "Окно разделено на три пронумерованных блока — они повторяют порядок работы: "
            "выбрать наборы → добавить товары → сохранить результат. "
            "Внизу — кнопки запуска и строка состояния."
        ),
    ]

    if SCREENSHOT_PATH.is_file():
        try:
            from PIL import Image as PILImage  # type: ignore

            with PILImage.open(SCREENSHOT_PATH) as picture:
                width_px, height_px = picture.size
        except Exception:
            width_px, height_px = 938, 839
        width = 150 * mm
        story += [
            Spacer(1, 4 * mm),
            Image(
                str(SCREENSHOT_PATH),
                width=width,
                height=width * height_px / width_px,
            ),
            para("Общий вид окна программы", "caption"),
        ]

    story += [
        para("1. Файл наборов", "h2"),
        para("Здесь выбирается один файл с кодами наборов."),
        Spacer(1, 2 * mm),
        elements_table(
            [
                (
                    "Поле с путём",
                    "Путь к выбранному файлу. Можно вставить путь вручную или перетащить "
                    "файл мышью прямо в это поле.",
                ),
                (
                    "Выбрать файл",
                    "Открывает диалог выбора файла (.xlsx, .xlsm, .xls, .csv). После выбора "
                    "папка файла автоматически подставляется в блок «3. Сохранение».",
                ),
                ("Столбец кода", "Столбец с кодом маркировки набора: буква (A) или номер (1)."),
                ("Столбец названия", "Столбец с названием набора (обычно C)."),
                (
                    "Первая строка",
                    "С какой строки начинаются данные: 1 — если заголовка нет, 2 — если "
                    "первая строка занята шапкой.",
                ),
                (
                    "Лист",
                    "Лист книги Excel. По умолчанию «— первый лист —»; после выбора файла "
                    "список заполняется именами листов.",
                ),
                (
                    "Кодировка CSV",
                    "Только для CSV-файлов. «Авто» — сначала UTF-8, затем Windows-1251. "
                    "Для Excel ни на что не влияет.",
                ),
            ]
        ),
        para("2. Файлы с кодами товаров", "h2"),
        para(
            "Список файлов с кодами товаров, которые войдут в каждый набор. "
            "<b>Порядок файлов в списке = порядок товаров внутри набора</b> в итоговом файле."
        ),
        Spacer(1, 2 * mm),
        elements_table(
            [
                (
                    "Добавить файлы",
                    "Открывает диалог выбора; можно выбрать сразу несколько файлов. "
                    "Файлы также можно перетаскивать мышью прямо в список.",
                ),
                ("Удалить", "Убирает выделенные файлы из списка (работает и клавиша Delete)."),
                (
                    "Вверх / Вниз",
                    "Двигает выделенный файл по списку, меняя порядок товаров в наборе.",
                ),
                (
                    "Настроить файл…",
                    "Открывает диалог индивидуальных настроек выделенного файла. "
                    "То же самое делает двойной щелчок по строке.",
                ),
                ("Очистить", "Удаляет все файлы из списка."),
            ]
        ),
        Spacer(1, 3 * mm),
        para(
            "Под списком — <b>общие настройки</b> (столбец кода, столбец названия, первая "
            "строка). Они применяются ко всем файлам товаров, у которых нет индивидуальных "
            "настроек."
        ),
        para(
            "Звёздочка <b>«*»</b> после имени файла означает, что у него заданы "
            "индивидуальные настройки."
        ),
        para("Диалог «Настроить файл…»", "h2"),
        para(
            "Индивидуальные настройки одного файла товаров, если он отличается от остальных:"
        ),
        Spacer(1, 1 * mm),
        bullet("<b>Столбец кода</b>, <b>Столбец названия</b>, <b>Первая строка данных</b> — своё расположение данных;"),
        bullet("<b>Лист</b> — свой лист книги (список листов этого файла);"),
        bullet("<b>Кодировка (для CSV)</b> — своя кодировка;"),
        bullet("<b>Сохранить</b> — применить настройки (файл получит пометку «*»);"),
        bullet("<b>Сбросить к общим</b> — вернуть файл к общим настройкам, пометка снимается;"),
        bullet("<b>Отмена</b> — закрыть без изменений."),
        para("3. Сохранение", "h2"),
        elements_table(
            [
                (
                    "Поле с путём",
                    "Папка для итоговых файлов. Подставляется автоматически при выборе "
                    "файла наборов, можно изменить.",
                ),
                ("Выбрать папку", "Открывает диалог выбора папки."),
                (
                    "Открыть папку",
                    "Открывает указанную папку в Проводнике — удобно забрать готовые файлы.",
                ),
                (
                    "Общее имя файлов",
                    "Основа имён результатов. Для имени «Агрегация наборов» получатся "
                    "«Агрегация наборов — Контур.xlsx» и «Агрегация наборов — ввод в оборот.xlsx».",
                ),
            ]
        ),
        para("Нижняя панель", "h2"),
        elements_table(
            [
                ("Полоса прогресса", "Движется, пока программа читает файлы и формирует результат."),
                (
                    "Проверить данные",
                    "Читает все файлы и показывает отчёт: сколько кодов найдено в каждом "
                    "файле, сколько строк получится в файле Контур и все найденные проблемы "
                    "(несовпадение количества, дубли, ошибки чтения). <b>Ничего не "
                    "записывает</b> — безопасно нажимать в любой момент.",
                ),
                (
                    "Сформировать Excel",
                    "Запускает формирование двух итоговых файлов. Если файлы с такими "
                    "именами уже есть, программа спросит разрешение на перезапись.",
                ),
            ]
        ),
        para("Строка состояния", "h2"),
        para("Самая нижняя строка окна. Показывает, что происходит прямо сейчас:"),
        Spacer(1, 1 * mm),
        bullet("«Готово к работе» — программа ждёт;"),
        bullet("«Восстановлены настройки прошлого сеанса» — при запуске поднялись сохранённые настройки (см. ниже);"),
        bullet("полный путь к файлу — при выделении строки в списке товаров;"),
        bullet("«Готово: N наборов, M строк с товарами» — после успешного формирования;"),
        bullet("текст ошибки или подсказка (например, «Для перемещения выберите один файл»)."),
        para("Сохранение настроек между запусками", "h2"),
        para(
            "При закрытии окна и после каждого успешного формирования программа запоминает "
            "всё: выбранные файлы, столбцы, листы, кодировки, папку и имя — в файл "
            "aggregator-settings.json рядом с программой. При следующем запуске всё уже "
            "заполнено. Чтобы начать с чистого листа, удалите этот файл."
        ),
        para("Типичный сценарий", "h2"),
        bullet("<b>1.</b> «Выбрать файл» наборов, проверить столбцы (обычно A и C, первая строка 1)."),
        bullet("<b>2.</b> «Добавить файлы» товаров, расставить их кнопками «Вверх»/«Вниз» в нужном порядке."),
        bullet("<b>3.</b> Нажать «Проверить данные» и убедиться, что кодов везде поровну и ошибок нет."),
        bullet("<b>4.</b> Нажать «Сформировать Excel», затем «Открыть папку» и забрать результат."),
    ]
    return story


def add_page_number(canvas, doc) -> None:
    canvas.saveState()
    canvas.setFont("Segoe", 9)
    canvas.setFillColor(MUTED)
    canvas.drawCentredString(A4[0] / 2, 10 * mm, f"Страница {doc.page}")
    canvas.restoreState()


def main() -> None:
    document = SimpleDocTemplate(
        str(OUTPUT_PATH),
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=16 * mm,
        title="Агрегатор наборов для Контур — мануал по окну программы",
        author="Агрегатор наборов",
    )
    document.build(build_story(), onFirstPage=add_page_number, onLaterPages=add_page_number)
    print(f"Создан файл: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
