#!/usr/bin/env python3
"""Сборка отчёта по практике в один файл .docx.

Берёт Markdown-файлы из папки report/ (в алфавитном порядке — поэтому имена
начинаются с цифр) и собирает из них документ, оформленный по требованиям
КНИТУ-КАИ (шаблон отчёта по практике) и ГОСТ 7.32-2017:

  * лист A4, печать на одной стороне;
  * поля: левое 30 мм, правое 15 мм, верхнее и нижнее 20 мм;
  * шрифт Times New Roman 14 пт, чёрный;
  * междустрочный интервал 1,5;
  * абзацный отступ 1,25 см, выравнивание по ширине;
  * полужирный — только для заголовков, курсив — для терминов и пометок;
  * нумерация страниц внизу по центру, титульный лист не нумеруется.

Заголовки Markdown (#, ##, ###) становятся стилями Word «Заголовок 1–3».
Содержание собирается полем Word, но внутрь поля сразу записаны строки
с номерами страниц, которые рассчитывает сборщик, — поэтому номера видны
сразу и не превращаются в единицы в просмотрщиках, не умеющих пересчитывать
поля. В Word поле остаётся живым и обновляется по правой кнопке мыши.

Поддерживается: заголовки, абзацы, списки (-, *), нумерованные пункты (1.),
таблицы (| a | b |), рисунки (![подпись](путь)), пометки (> ...),
выделение (**жирный**, *курсив*, `моноширинный`), команда [[СОДЕРЖАНИЕ]]
для вставки содержания.

Запуск:
    python scripts/build_docx.py                 # собрать всё из report/
    python scripts/build_docx.py --out мой.docx  # свой путь для результата
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import (
        WD_ALIGN_PARAGRAPH,
        WD_TAB_ALIGNMENT,
        WD_TAB_LEADER,
    )
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor
except ImportError:  # pragma: no cover - подсказка вместо трейсбека
    sys.exit(
        "Не найдена библиотека python-docx.\n"
        "Установите её:  pip install python-docx"
    )

ROOT = Path(__file__).resolve().parent.parent
REPORT_DIR = ROOT / "report"
BUILD_DIR = ROOT / "build"

FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(14)
TABLE_FONT_SIZE = Pt(12)
BODY_FONT_SIZE = Pt(14)   # размер основного текста — для форм с подписями
INDENT_MM = Mm(12.5)  # абзацный отступ 1,25 см

# рисунок: ![](путь), ![80](путь) или ![](80)(путь) — число задаёт ширину в мм
IMAGE_RE = re.compile(
    r"^!\[(?P<caption>[^\]]*)\]\s*(?:\((?P<width>\d+(?:[.,]\d+)?)\)\s*)?"
    r"\((?P<path>[^)]+)\)\s*$"
)
NO_BREAK_MARKER = "<!-- без разрыва -->"
FORM_MARKER = "[[БЕЗ РАМОК]]"   # таблица без границ — формы с подписями
DEFAULT_IMAGE_WIDTH_MM = 115.0  # ширина рисунка по умолчанию


# ---------------------------------------------------------------- оформление
def _set_font(run, *, bold=False, italic=False, size=FONT_SIZE, name=FONT_NAME):
    run.font.name = name
    run.font.size = size
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    # чтобы кириллица тоже шла нужным шрифтом
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:cs"), name)


def _style_font(style, size=FONT_SIZE, bold=False):
    style.font.name = FONT_NAME
    style.font.size = size
    style.font.bold = bold
    style.font.italic = False
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT_NAME)


def _setup_styles(doc):
    """Базовый стиль и заголовки 1–3 по требованиям отчёта."""
    normal = doc.styles["Normal"]
    _style_font(normal)
    pf = normal.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    for level, align, before, after in (
        (1, WD_ALIGN_PARAGRAPH.CENTER, Pt(0), Pt(12)),
        (2, WD_ALIGN_PARAGRAPH.LEFT, Pt(12), Pt(6)),
        (3, WD_ALIGN_PARAGRAPH.LEFT, Pt(6), Pt(3)),
    ):
        style = doc.styles[f"Heading {level}"]
        _style_font(style, bold=True)
        spf = style.paragraph_format
        spf.line_spacing = 1.5
        spf.alignment = align
        spf.space_before = before
        spf.space_after = after
        spf.first_line_indent = Mm(0) if level == 1 else INDENT_MM
        spf.keep_with_next = True


def _setup_page(doc):
    """Поля, формат листа и нумерация страниц."""
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.left_margin = Mm(30)
        section.right_margin = Mm(15)
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
        # номер на титульном листе не ставится
        section.different_first_page_header_footer = True

        footer_p = section.footer.paragraphs[0]
        footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_number(footer_p)


def _add_field(paragraph, instruction, placeholder=""):
    """Вставляет поле Word (например PAGE или TOC)."""
    run = paragraph.add_run()
    _set_font(run)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    if placeholder:
        text_run = paragraph.add_run(placeholder)
        _set_font(text_run)
    end_run = paragraph.add_run()
    _set_font(end_run)
    end_run._r.append(end)
    return paragraph


def _add_page_number(paragraph):
    _add_field(paragraph, "PAGE")


def _add_toc(doc, entries):
    """Содержание: поле Word с готовым, уже посчитанным содержимым.

    Внутри поля лежат обычные строки с номерами страниц, которые рассчитал
    сборщик. Поэтому содержание выглядит правильно сразу — в Word и в любом
    просмотрщике, который не умеет пересчитывать поля (именно там вместо
    номеров появлялись единицы). В Word поле остаётся живым: правая кнопка →
    «Обновить поле» пересоберёт его по фактической разбивке на страницы.
    """
    if not entries:
        return
    right = Mm(TEXT_WIDTH_MM)
    lines = []
    for level, title, page in entries:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.5
        pf.first_line_indent = Mm(0)          # в содержании отступа нет
        pf.left_indent = Mm(7 * (level - 1))  # подразделы — со сдвигом
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.tab_stops.add_tab_stop(right, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        run = p.add_run(f"{title}\t{page}")
        _set_font(run)
        lines.append(p)

    # начало поля — в первом абзаце, конец — в последнем, как пишет сам Word
    first_p = lines[0]._p
    head_runs = [
        _field_run("begin"),
        _field_run("instr", 'TOC \\o "1-3" \\z \\u'),
        _field_run("separate"),
    ]
    ppr = first_p.find(qn("w:pPr"))
    where = list(first_p).index(ppr) + 1 if ppr is not None else 0
    for offset, element in enumerate(head_runs):
        first_p.insert(where + offset, element)

    tail_run = lines[-1].add_run()
    _set_font(tail_run)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    tail_run._r.append(end)


def _field_run(kind: str, instruction: str = ""):
    """Отдельный run для начала поля: сначала w:rPr, потом содержимое."""
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attr), FONT_NAME)
    rpr.append(fonts)
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), str(int(FONT_SIZE.pt * 2)))
    rpr.append(size)
    r.append(rpr)
    if kind == "instr":
        element = OxmlElement("w:instrText")
        element.set(qn("xml:space"), "preserve")
        element.text = instruction
    else:
        element = OxmlElement("w:fldChar")
        element.set(qn("w:fldCharType"), kind)
    r.append(element)
    return r


def _ask_word_to_update_fields(doc):
    """Просит Word пересчитать поля при открытии — содержание станет точным."""
    settings = doc.settings.element
    update = OxmlElement("w:updateFields")
    update.set(qn("w:val"), "true")
    settings.append(update)


# ------------------------------------------------------------ разбор Markdown
def _add_rich_text(paragraph, text, *, bold=False, italic=False, size=FONT_SIZE):
    """Раскладывает строку с **жирным**, *курсивом* и `кодом` по ранам."""
    tokens = re.split(r"(\*\*.+?\*\*|\*[^*]+\*|`[^`]+`)", text)
    for token in tokens:
        if not token:
            continue
        if token.startswith("**") and token.endswith("**"):
            _set_font(paragraph.add_run(token[2:-2]), bold=True, italic=italic, size=size)
        elif token.startswith("*") and token.endswith("*"):
            _set_font(paragraph.add_run(token[1:-1]), bold=bold, italic=True, size=size)
        elif token.startswith("`") and token.endswith("`"):
            _set_font(paragraph.add_run(token[1:-1]), bold=bold, italic=italic,
                      size=size, name="Courier New")
        else:
            _set_font(paragraph.add_run(token), bold=bold, italic=italic, size=size)


def _body_paragraph(doc, text, *, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    italic=False, bold=False):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.5
    if indent:
        p.paragraph_format.first_line_indent = INDENT_MM
    _add_rich_text(p, text, bold=bold, italic=italic)
    return p


def _add_heading(doc, text, level):
    """Заголовок стиля Word — попадает в автоматическое содержание."""
    p = doc.add_paragraph(style=f"Heading {level}")
    if level == 1:
        _set_font(p.add_run(text.upper()), bold=True)
    else:
        _set_font(p.add_run(text), bold=True)
    return p


def _column_widths_mm(rows):
    """Ширины колонок пропорционально длине текста в них, но не уже 14 мм."""
    cols = max(len(r) for r in rows)
    weights = []
    for c in range(cols):
        lengths = [len(r[c]) for r in rows if c < len(r)]
        # средняя и максимальная длина: короткие колонки не сжимаем в ноль
        avg = sum(lengths) / len(lengths) if lengths else 1
        weights.append(max(6.0, (avg + max(lengths, default=0)) / 2))
    total = sum(weights)
    min_width = 14.0
    free = TEXT_WIDTH_MM - min_width * cols
    return [min_width + free * w / total for w in weights]


def _remove_borders(table):
    """Убирает все границы таблицы — нужно для форм с подписями."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "none")
        element.set(qn("w:sz"), "0")
        borders.append(element)
    tbl_pr.append(borders)


def _add_table(doc, rows, borderless=False):
    table = doc.add_table(rows=0, cols=len(rows[0]))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    if borderless:
        _remove_borders(table)
    else:
        table.style = "Table Grid"
    widths = _column_widths_mm(rows)
    size = BODY_FONT_SIZE if borderless else TABLE_FONT_SIZE
    for index, row_cells in enumerate(rows):
        cells = table.add_row().cells
        for col, (cell, value) in enumerate(zip(cells, row_cells)):
            cell.width = Mm(widths[min(col, len(widths) - 1)])
            paragraph = cell.paragraphs[0]
            paragraph.text = ""
            paragraph.paragraph_format.line_spacing = 1.5 if borderless else 1.0
            paragraph.paragraph_format.space_before = Pt(0 if borderless else 2)
            paragraph.paragraph_format.space_after = Pt(0 if borderless else 2)
            paragraph.paragraph_format.first_line_indent = Mm(0)
            paragraph.alignment = (WD_ALIGN_PARAGRAPH.CENTER if borderless
                                   else WD_ALIGN_PARAGRAPH.LEFT)
            _add_rich_text(paragraph, value, size=size,
                           bold=(index == 0 and not borderless))
    spacer = doc.add_paragraph()
    spacer.paragraph_format.line_spacing = 1.5
    if borderless:
        spacer.paragraph_format.space_after = Pt(0)


def _image_width_mm(match) -> float:
    """Ширина рисунка в мм: из записи ![](80)(путь) или ![80](путь)."""
    groups = match.groupdict()
    raw = (groups.get("width") or groups.get("caption") or "").strip().replace(",", ".")
    try:
        value = float(raw)
    except ValueError:
        return DEFAULT_IMAGE_WIDTH_MM
    return value if 20.0 <= value <= TEXT_WIDTH_MM else DEFAULT_IMAGE_WIDTH_MM


def _add_image(doc, path: Path, caption: str, width_mm: float = DEFAULT_IMAGE_WIDTH_MM):
    if not path.is_file():
        _body_paragraph(doc, f"[не найден файл изображения: {path.name}]", indent=False)
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(path), width=Mm(width_mm))
    if caption:
        c = doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.line_spacing = 1.5
        _add_rich_text(c, caption, size=TABLE_FONT_SIZE)


def _parse_table(block):
    """Строки вида | a | b | — в список строк таблицы."""
    rows = []
    for line in block:
        raw = line.strip().strip("|")
        cells = [c.strip() for c in raw.split("|")]
        # строка-разделитель |---|---| пропускается
        if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            rows.append(cells)
    return rows


def _split_blocks(text: str):
    """Делит текст на блоки, разделённые пустыми строками."""
    blocks, current = [], []
    for line in text.splitlines():
        if line.strip():
            current.append(line.rstrip())
        elif current:
            blocks.append(current)
            current = []
    if current:
        blocks.append(current)
    return blocks


def _join(block):
    """Склеивает перенесённые строки в один абзац."""
    return " ".join(part.strip() for part in block).strip()


def render_markdown(doc, text: str, base_dir: Path, toc_entries=()):
    """Превращает Markdown-текст в абзацы, заголовки, таблицы и рисунки."""
    for block in _split_blocks(text):
        first = block[0].strip()

        if first in ("---", "***"):
            continue

        if first == "[[СОДЕРЖАНИЕ]]":
            _add_toc(doc, toc_entries)
            continue

        if first == FORM_MARKER:
            rows = _parse_table(block[1:])
            if rows:
                _add_table(doc, rows, borderless=True)
            continue

        if first.startswith("|"):
            rows = _parse_table(block)
            if rows:
                _add_table(doc, rows)
            continue

        if (match := IMAGE_RE.match(first)):
            image_path = Path(match["path"])
            if not image_path.is_absolute():
                image_path = (base_dir / image_path).resolve()
            _add_image(doc, image_path, "", _image_width_mm(match))
            continue

        for prefix, level in (("### ", 3), ("## ", 2), ("# ", 1)):
            if first.startswith(prefix):
                title = _join([first[len(prefix):]] + block[1:])
                _add_heading(doc, title, level)
                break
        else:
            level = None
        if level:
            continue

        if first.startswith("::центр::") or first.startswith("::справа::"):
            align = (WD_ALIGN_PARAGRAPH.CENTER if first.startswith("::центр::")
                     else WD_ALIGN_PARAGRAPH.RIGHT)
            cleaned = [re.sub(r"^::(центр|справа)::", "", line.strip())
                       for line in block]
            _body_paragraph(doc, _join(cleaned), indent=False, align=align)
            continue

        if first.startswith(">"):
            cleaned = [re.sub(r"^>\s*", "", line.strip()) for line in block]
            _body_paragraph(doc, _join(cleaned), indent=False, italic=True)
            continue

        if re.match(r"^[-*]\s+", first) or re.match(r"^\d+[.)]\s+", first):
            # каждый пункт списка — свой абзац, переносы внутри склеиваем
            items, current = [], []
            for line in block:
                stripped = line.strip()
                if re.match(r"^[-*]\s+", stripped) or re.match(r"^\d+[.)]\s+", stripped):
                    if current:
                        items.append(current)
                    current = [stripped]
                else:
                    current.append(stripped)
            if current:
                items.append(current)
            for item in items:
                joined = _join(item)
                if re.match(r"^[-*]\s+", joined):
                    joined = "• " + re.sub(r"^[-*]\s+", "", joined)
                _body_paragraph(doc, joined)
            continue

        joined = _join(block)
        if re.match(r"^\*?(Рисунок|Таблица)\s+\d", joined):
            # подпись к иллюстрации или таблице — по центру, без отступа
            _body_paragraph(doc, joined, indent=False,
                            align=WD_ALIGN_PARAGRAPH.CENTER)
            continue

        _body_paragraph(doc, joined)


# -------------------------------------------------------------------- сборка
def collect_files(source_dir: Path) -> list[Path]:
    """Разделы отчёта: все .md по порядку имён, кроме служебных README."""
    return sorted(
        p for p in source_dir.glob("*.md")
        if p.is_file() and p.stem.lower() != "readme"
    )


def build(files: list[Path], output: Path) -> Path:
    doc = Document()
    _setup_styles(doc)
    _setup_page(doc)
    _ask_word_to_update_fields(doc)

    toc_entries = heading_pages(files)
    for path in files:
        text = path.read_text(encoding="utf-8")
        no_break = text.lstrip().startswith(NO_BREAK_MARKER)
        if no_break:
            text = text.replace(NO_BREAK_MARKER, "", 1)
        if doc.paragraphs and not no_break:
            doc.add_page_break()
        render_markdown(doc, text, path.parent, toc_entries)

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    return output


# ------------------------------------------------------- оценка объёма отчёта
# Геометрия листа по требованиям отчёта: A4, поля 30/15/20/20 мм.
TEXT_WIDTH_MM = 165.0    # 210 − 30 − 15
TEXT_HEIGHT_MM = 257.0   # 297 − 20 − 20
CHARS_PER_PAGE = 1800.0  # норма нормоконтроля: знаков с пробелами на лист
LINE_HEIGHT_MM = 7.4     # Times New Roman 14 пт, полуторный интервал (21 пт)


def _image_height_mm(path: Path, width_mm: float = DEFAULT_IMAGE_WIDTH_MM) -> float:
    """Высота рисунка на листе по его пропорциям."""
    try:
        from docx.image.image import Image as DocxImage
        with open(path, "rb") as fh:
            img = DocxImage.from_blob(fh.read())
        return width_mm * img.height / img.width
    except Exception:
        return width_mm * 0.64  # пропорция схем из проекта по умолчанию


def _table_height_mm(rows) -> float:
    """Приблизительная высота таблицы: строки по самой длинной ячейке."""
    if not rows:
        return 0.0
    widths = _column_widths_mm(rows)
    height = 3.0
    for row in rows:
        lines = 1
        for col, cell in enumerate(row):
            width = widths[min(col, len(widths) - 1)]
            chars_per_line = max(8.0, (width - 4.0) / 1.95)  # 12 пт в таблице
            lines = max(lines, -(-len(cell) // int(chars_per_line)))
        height += lines * 5.0 + 1.5
    return height


def _block_height_mm(block, base_dir: Path) -> float:
    """Высота одного блока разметки на листе, мм."""
    first = block[0].strip()
    joined = _join(block)

    if first == "[[СОДЕРЖАНИЕ]]":
        return 11 * LINE_HEIGHT_MM          # одиннадцать строк содержания
    if first == FORM_MARKER:
        return _table_height_mm(_parse_table(block[1:])) * 1.4
    if first.startswith("|"):
        return _table_height_mm(_parse_table(block))
    if (match := IMAGE_RE.match(first)):
        img = Path(match["path"])
        if not img.is_absolute():
            img = (base_dir / img).resolve()
        return _image_height_mm(img, _image_width_mm(match)) + 2 * LINE_HEIGHT_MM
    if first.startswith("### "):
        return 1.2 * LINE_HEIGHT_MM + 3.0
    if first.startswith("## "):
        # подзаголовок обычно умещается в одну строку
        return (1.0 + len(first) // 60) * LINE_HEIGHT_MM + 6.0
    if first.startswith("# "):
        return 1.5 * LINE_HEIGHT_MM + 14.0
    # абзац: знаки с пробелами плюс абзацный отступ
    return ((len(joined) + 12) / CHARS_PER_PAGE) * TEXT_HEIGHT_MM + 1.0


def heading_pages(files: list[Path]) -> list[tuple[int, str, int]]:
    """На какой странице начинается каждый заголовок.

    Считает по той же модели, что и estimate_pages(): файл без пометки
    «без разрыва» начинается с нового листа, внутри листа блоки идут
    подряд, пока не наберётся TEXT_HEIGHT_MM. Титульный лист — страница 1,
    хотя номер на нём не печатается.
    """
    entries: list[tuple[int, str, int]] = []
    page = 1          # лист, на котором начинается текущий файл
    height = 0.0      # сколько на нём уже занято, мм
    for path in files:
        text = path.read_text(encoding="utf-8")
        no_break = text.lstrip().startswith(NO_BREAK_MARKER)
        if no_break:
            text = text.replace(NO_BREAK_MARKER, "", 1)
        if not no_break and height:
            page += -(-int(height) // int(TEXT_HEIGHT_MM))
            height = 0.0
        for block in _split_blocks(text):
            first = block[0].strip()
            level = 0
            for prefix, value in (("### ", 3), ("## ", 2), ("# ", 1)):
                if first.startswith(prefix):
                    level = value
                    title = _strip_markup(_join([first[len(prefix):]] + block[1:]))
                    break
            if level:
                entries.append((level, title, page + int(height // TEXT_HEIGHT_MM)))
            height += _block_height_mm(block, path.parent)
    return entries


def _strip_markup(text: str) -> str:
    """Убирает **жирный** и *курсив* — в содержании нужен чистый текст."""
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"\*([^*]+)\*", r"\1", text)
    return text.strip()


def estimate_pages(files: list[Path]) -> float:
    """Оценка числа страниц с учётом разрывов между разделами.

    Файл начинается с нового листа, если в нём нет пометки «без разрыва».
    """
    total = 0
    current = 0.0
    for path in files:
        text = path.read_text(encoding="utf-8")
        no_break = text.lstrip().startswith(NO_BREAK_MARKER)
        if no_break:
            text = text.replace(NO_BREAK_MARKER, "", 1)
        if not no_break and current:
            total += -(-int(current) // int(TEXT_HEIGHT_MM))
            current = 0.0
        for block in _split_blocks(text):
            current += _block_height_mm(block, path.parent)
    if current:
        total += -(-int(current) // int(TEXT_HEIGHT_MM))
    return float(total)


def report_by_file(files: list[Path]) -> list[tuple[str, float]]:
    """Высота каждого файла в миллиметрах — для отладки объёма."""
    result = []
    for path in files:
        text = path.read_text(encoding="utf-8")
        no_break = text.lstrip().startswith(NO_BREAK_MARKER)
        if no_break:
            text = text.replace(NO_BREAK_MARKER, "", 1)
        height = sum(_block_height_mm(b, path.parent) for b in _split_blocks(text))
        name = path.name + (" (без разрыва)" if no_break else "")
        result.append((name, height))
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description="Сборка отчёта в .docx")
    parser.add_argument("--src", default=str(REPORT_DIR),
                        help="папка с Markdown-разделами (по умолчанию report/)")
    parser.add_argument("--out", default=str(BUILD_DIR / "otchet.docx"),
                        help="куда сохранить результат")
    args = parser.parse_args()

    source_dir = Path(args.src)
    files = collect_files(source_dir)
    if not files:
        print(f"В папке {source_dir} нет ни одного .md — нечего собирать.")
        return 1

    output = build(files, Path(args.out))
    print("Собрано из разделов:")
    for path in files:
        print(f"  • {path.relative_to(ROOT) if path.is_relative_to(ROOT) else path}")
    pages = estimate_pages(files)
    print(f"\nГотовый файл: {output}")
    print(f"Оценка объёма: {pages:.1f} стр. "
          f"(A4, Times New Roman 14 пт, полуторный интервал, поля 30/15/20/20)")
    print("\nСодержание (номера страниц рассчитаны при сборке):")
    for level, title, page in heading_pages(files):
        print(f"  {'    ' * (level - 1)}{title} … {page}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
