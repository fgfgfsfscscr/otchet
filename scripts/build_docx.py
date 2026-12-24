#!/usr/bin/env python3
"""Сборка отчёта по практике в один файл .docx.

Берёт Markdown-файлы из папки report/ (в алфавитном порядке — поэтому имена
начинаются с цифр) и собирает из них документ с оформлением по ГОСТ 7.32-2017:

  * формат A4;
  * поля: левое 30 мм, правое 15 мм, верхнее и нижнее 20 мм;
  * шрифт Times New Roman 14 пт;
  * междустрочный интервал 1,5;
  * абзацный отступ 1,25 см, выравнивание по ширине;
  * нумерация страниц внизу по центру, титульный лист не нумеруется.

Поддерживается: заголовки (#, ##, ###), обычные абзацы, списки (-, *),
нумерованные пункты (1.), таблицы (| a | b |), картинки (![подпись](путь)),
цитаты и пометки (> ...), выделение (**жирный**, *курсив*, `моноширинный`).

Запуск:
    python scripts/build_docx.py                # собрать всё из report/
    python scripts/build_docx.py --out мой.docx # свой путь для результата
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt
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
INDENT_MM = Mm(12.5)  # абзацный отступ 1,25 см

IMAGE_RE = re.compile(r"^!\[(?P<caption>[^\]]*)]\((?P<path>[^)]+)\)\s*$")
BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
ITALIC_RE = re.compile(r"(?<!\*)\*([^*]+)\*(?!\*)")
CODE_RE = re.compile(r"`([^`]+)`")


# ---------------------------------------------------------------- оформление
def _set_font(run, *, bold=False, italic=False, size=FONT_SIZE, name=FONT_NAME):
    run.font.name = name
    run.font.size = size
    run.bold = bold
    run.italic = italic
    # чтобы кириллица тоже шла нужным шрифтом
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run._element.rPr.rFonts.set(qn("w:cs"), name)


def _setup_page(doc):
    """Поля, формат листа и нумерация страниц."""
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.left_margin = Mm(30)
        section.right_margin = Mm(15)
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
        # титульный лист не нумеруем
        section.different_first_page_header_footer = True

        footer_p = section.footer.paragraphs[0]
        footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_number(footer_p)


def _add_page_number(paragraph):
    """Вставляет в абзац поле PAGE (номер страницы)."""
    run = paragraph.add_run()
    _set_font(run)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)


def _setup_base_style(doc):
    style = doc.styles["Normal"]
    style.font.name = FONT_NAME
    style.font.size = FONT_SIZE
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)
    style.element.rPr.rFonts.set(qn("w:cs"), FONT_NAME)
    pf = style.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


# ------------------------------------------------------------ разбор Markdown
def _add_rich_text(paragraph, text):
    """Раскладывает строку с **жирным**, *курсивом* и `кодом` по ранам."""
    tokens = re.split(r"(\*\*.+?\*\*|\*[^*]+\*|`[^`]+`)", text)
    for token in tokens:
        if not token:
            continue
        if token.startswith("**") and token.endswith("**"):
            run = paragraph.add_run(token[2:-2])
            _set_font(run, bold=True)
        elif token.startswith("*") and token.endswith("*"):
            run = paragraph.add_run(token[1:-1])
            _set_font(run, italic=True)
        elif token.startswith("`") and token.endswith("`"):
            run = paragraph.add_run(token[1:-1])
            _set_font(run, name="Courier New")
        else:
            run = paragraph.add_run(token)
            _set_font(run)


def _body_paragraph(doc, text, *, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    italic=False):
    p = doc.add_paragraph()
    p.alignment = align
    if indent:
        p.paragraph_format.first_line_indent = INDENT_MM
    if italic:
        run = p.add_run(text)
        _set_font(run, italic=True)
    else:
        _add_rich_text(p, text)
    return p


def _add_heading(doc, text, level):
    p = doc.add_paragraph()
    if level == 1:
        # заголовок раздела — по центру, прописными, как в ГОСТ
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text.upper())
        _set_font(run, bold=True)
    else:
        # подзаголовки — с абзацного отступа, обычным регистром
        p.paragraph_format.first_line_indent = INDENT_MM
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(text)
        _set_font(run, bold=True)
    p.paragraph_format.keep_with_next = True
    return p


def _add_table(doc, rows):
    table = doc.add_table(rows=0, cols=len(rows[0]))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row_cells in rows:
        cells = table.add_row().cells
        for cell, value in zip(cells, row_cells):
            cell.paragraphs[0].text = ""
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.line_spacing = 1.0
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = paragraph.add_run(value)
            _set_font(run, size=Pt(12), bold=(row_cells is rows[0]))
    _body_paragraph(doc, "", indent=False)  # отбивка после таблицы


def _add_image(doc, path: Path, caption: str):
    if not path.is_file():
        _body_paragraph(doc, f"[не найден файл изображения: {path}]", indent=False)
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Mm(150))
    if caption:
        c = doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = c.add_run(caption)
        _set_font(run, size=Pt(12))


def _parse_table(lines, start):
    """Собирает подряд идущие строки вида | a | b | в список строк."""
    rows = []
    i = start
    while i < len(lines) and lines[i].strip().startswith("|"):
        raw = lines[i].strip().strip("|")
        cells = [c.strip() for c in raw.split("|")]
        # строка-разделитель |---|---| пропускается
        if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            rows.append(cells)
        i += 1
    return rows, i


def render_markdown(doc, text: str, base_dir: Path):
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        if stripped in ("---", "***"):
            i += 1
            continue

        if stripped.startswith("|"):
            rows, i = _parse_table(lines, i)
            if rows:
                _add_table(doc, rows)
            continue

        if match := IMAGE_RE.match(stripped):
            image_path = Path(match["path"])
            if not image_path.is_absolute():
                image_path = (base_dir / image_path).resolve()
            _add_image(doc, image_path, match["caption"])
            i += 1
            continue

        if stripped.startswith("### "):
            _add_heading(doc, stripped[4:], 3)
        elif stripped.startswith("## "):
            _add_heading(doc, stripped[3:], 2)
        elif stripped.startswith("# "):
            _add_heading(doc, stripped[2:], 1)
        elif stripped.startswith("> "):
            _body_paragraph(doc, stripped[2:], indent=False, italic=True)
        elif re.match(r"^[-*]\s+", stripped):
            _body_paragraph(doc, "• " + re.sub(r"^[-*]\s+", "", stripped))
        elif re.match(r"^\d+[.)]\s+", stripped):
            _body_paragraph(doc, stripped)
        else:
            _body_paragraph(doc, stripped)
        i += 1


# -------------------------------------------------------------------- сборка
def collect_files(source_dir: Path) -> list[Path]:
    """Разделы отчёта: все .md по порядку имён, кроме служебных README."""
    return sorted(
        p for p in source_dir.glob("*.md")
        if p.is_file() and p.stem.lower() != "readme"
    )


def build(files: list[Path], output: Path) -> Path:
    doc = Document()
    _setup_base_style(doc)
    _setup_page(doc)

    for number, path in enumerate(files):
        text = path.read_text(encoding="utf-8")
        if number:
            doc.add_page_break()
        render_markdown(doc, text, path.parent)

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    return output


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
    print(f"\nГотовый файл: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
