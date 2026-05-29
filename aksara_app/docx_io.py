from __future__ import annotations

from html import escape
from pathlib import Path
from uuid import uuid4

from PySide6.QtCore import Qt
from PySide6.QtGui import QTextBlock, QTextCharFormat, QTextCursor, QTextFrame, QTextImageFormat, QTextListFormat, QTextTable
from PySide6.QtWidgets import QTextEdit


class DocxDependencyError(RuntimeError):
    """Raised when python-docx is not installed."""


def _require_docx():
    try:
        from docx import Document
        from docx.enum.section import WD_ORIENTATION
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
        from docx.oxml.ns import qn
        from docx.shared import Inches, Mm, Pt, RGBColor
        from docx.table import Table
        from docx.text.paragraph import Paragraph
    except ModuleNotFoundError as exc:
        raise DocxDependencyError(
            "Fitur DOCX membutuhkan dependency python-docx. Jalankan: pip install -r requirements.txt"
        ) from exc

    return {
        "Document": Document,
        "Inches": Inches,
        "Mm": Mm,
        "Paragraph": Paragraph,
        "Pt": Pt,
        "RGBColor": RGBColor,
        "Table": Table,
        "WD_ALIGN_PARAGRAPH": WD_ALIGN_PARAGRAPH,
        "WD_COLOR_INDEX": WD_COLOR_INDEX,
        "WD_ORIENTATION": WD_ORIENTATION,
        "qn": qn,
    }


def load_docx_into_editor(path: Path, editor: QTextEdit, cache_dir: Path) -> None:
    api = _require_docx()
    document = api["Document"](str(path))

    cache_dir.mkdir(parents=True, exist_ok=True)
    html_parts = [
        '<!DOCTYPE html><html><head><meta charset="utf-8"></head>',
        '<body style="font-family:Times New Roman, serif; font-size:12pt; color:#1f1f1f;">',
    ]

    for child in document.element.body.iterchildren():
        if child.tag.endswith("}p"):
            paragraph = api["Paragraph"](child, document)
            html_parts.append(_paragraph_to_html(paragraph, document, cache_dir, api))
        elif child.tag.endswith("}tbl"):
            table = api["Table"](child, document)
            html_parts.append(_table_to_html(table, document, cache_dir, api))

    html_parts.append("</body></html>")
    editor.setHtml("".join(html_parts))


def save_editor_to_docx(
    path: Path,
    editor: QTextEdit,
    page_settings: dict | None = None,
    header_text: str = "",
    footer_text: str = "",
    watermark_text: str = "",
) -> None:
    api = _require_docx()
    document = api["Document"]()
    _configure_document(document, api, page_settings, header_text, footer_text, watermark_text)

    root = editor.document().rootFrame()
    wrote_anything = _write_frame_contents(document, root, api)
    if not wrote_anything:
        document.add_paragraph("")

    document.save(str(path))


def _configure_document(
    document,
    api,
    page_settings: dict | None = None,
    header_text: str = "",
    footer_text: str = "",
    watermark_text: str = "",
) -> None:
    section = document.sections[0]
    if page_settings:
        section.orientation = (
            api["WD_ORIENTATION"].LANDSCAPE
            if page_settings.get("orientation") == "Landscape"
            else api["WD_ORIENTATION"].PORTRAIT
        )
        section.page_width = api["Mm"](float(page_settings.get("width_mm", 210.0)))
        section.page_height = api["Mm"](float(page_settings.get("height_mm", 297.0)))
        section.left_margin = api["Mm"](float(page_settings.get("left_mm", 25.4)))
        section.right_margin = api["Mm"](float(page_settings.get("right_mm", 25.4)))
        section.top_margin = api["Mm"](float(page_settings.get("top_mm", 25.4)))
        section.bottom_margin = api["Mm"](float(page_settings.get("bottom_mm", 25.4)))
    else:
        section.top_margin = api["Inches"](1.0)
        section.bottom_margin = api["Inches"](1.0)
        section.left_margin = api["Inches"](1.0)
        section.right_margin = api["Inches"](1.0)

    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = api["Pt"](12)
    normal._element.rPr.rFonts.set(api["qn"]("w:eastAsia"), "Times New Roman")

    if header_text:
        paragraph = section.header.paragraphs[0]
        paragraph.text = header_text
        paragraph.alignment = api["WD_ALIGN_PARAGRAPH"].CENTER
    if footer_text:
        paragraph = section.footer.paragraphs[0]
        paragraph.text = footer_text
        paragraph.alignment = api["WD_ALIGN_PARAGRAPH"].CENTER
    if watermark_text:
        paragraph = section.header.add_paragraph()
        paragraph.alignment = api["WD_ALIGN_PARAGRAPH"].CENTER
        run = paragraph.add_run(watermark_text)
        run.font.name = "Times New Roman"
        run.font.size = api["Pt"](36)
        run.font.color.rgb = api["RGBColor"](170, 140, 112)


def _write_frame_contents(container, frame: QTextFrame, api) -> bool:
    wrote_anything = False
    iterator = frame.begin()
    while not iterator.atEnd():
        child_frame = iterator.currentFrame()
        block = iterator.currentBlock()

        if child_frame is not None:
            if isinstance(child_frame, QTextTable):
                _write_table(container, child_frame, api)
                wrote_anything = True
        elif block.isValid():
            _write_block(container, block, api)
            wrote_anything = True

        iterator += 1
    return wrote_anything


def _write_table(container, qt_table: QTextTable, api) -> None:
    rows = max(1, qt_table.rows())
    cols = max(1, qt_table.columns())
    table = container.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"

    for row in range(rows):
        for col in range(cols):
            qt_cell = qt_table.cellAt(row, col)
            docx_cell = table.cell(row, col)
            _write_cell(docx_cell, qt_cell, api)


def _write_cell(docx_cell, qt_cell, api) -> None:
    if docx_cell.paragraphs:
        _clear_paragraph(docx_cell.paragraphs[0])

    first_paragraph = True
    iterator = qt_cell.begin()
    while not iterator.atEnd():
        block = iterator.currentBlock()
        frame = iterator.currentFrame()

        if block.isValid():
            if first_paragraph and docx_cell.paragraphs:
                paragraph = docx_cell.paragraphs[0]
                _apply_block_style(paragraph, block, api)
                _write_block_runs(paragraph, block, api)
            else:
                _write_block(docx_cell, block, api)
            first_paragraph = False
        elif frame is not None and isinstance(frame, QTextTable):
            _write_table(docx_cell, frame, api)
            first_paragraph = False

        iterator += 1


def _write_block(container, block: QTextBlock, api) -> None:
    style = _list_style_for_block(block)
    paragraph = container.add_paragraph(style=style) if style else container.add_paragraph()
    _apply_block_style(paragraph, block, api)
    _write_block_runs(paragraph, block, api)


def _write_block_runs(paragraph, block: QTextBlock, api) -> None:
    iterator = block.begin()
    wrote_text = False
    while not iterator.atEnd():
        fragment = iterator.fragment()
        if fragment.isValid():
            char_format = fragment.charFormat()
            if char_format.isImageFormat():
                _write_image_run(paragraph, char_format.toImageFormat(), api)
                wrote_text = True
            else:
                text = fragment.text()
                if text:
                    run = paragraph.add_run(text)
                    _apply_char_style(run, char_format, api)
                    wrote_text = True
        iterator += 1

    if not wrote_text and not block.text():
        paragraph.add_run("")


def _write_image_run(paragraph, image_format: QTextImageFormat, api) -> None:
    name = image_format.name()
    if name.startswith("file:///"):
        name = name.removeprefix("file:///")
    image_path = Path(name)
    if not image_path.exists():
        paragraph.add_run("[Gambar tidak ditemukan]")
        return

    run = paragraph.add_run()
    width = image_format.width()
    width_arg = None
    if width and width > 0:
        width_arg = api["Inches"](min(float(width) / 96, 6.5))

    if width_arg is not None:
        run.add_picture(str(image_path), width=width_arg)
    else:
        run.add_picture(str(image_path))


def _apply_block_style(paragraph, block: QTextBlock, api) -> None:
    block_format = block.blockFormat()
    alignment = block_format.alignment()
    wd_align = api["WD_ALIGN_PARAGRAPH"]

    if alignment & Qt.AlignmentFlag.AlignHCenter:
        paragraph.alignment = wd_align.CENTER
    elif alignment & Qt.AlignmentFlag.AlignRight:
        paragraph.alignment = wd_align.RIGHT
    elif alignment & Qt.AlignmentFlag.AlignJustify:
        paragraph.alignment = wd_align.JUSTIFY
    else:
        paragraph.alignment = wd_align.LEFT

    indent = block_format.indent()
    if indent > 0:
        paragraph.paragraph_format.left_indent = api["Inches"](0.25 * indent)

    line_height = block_format.lineHeight()
    if line_height > 0:
        paragraph.paragraph_format.line_spacing = line_height / 100


def _apply_char_style(run, char_format: QTextCharFormat, api) -> None:
    font = char_format.font()
    if char_format.fontWeight() >= 700:
        run.bold = True
    if char_format.fontItalic():
        run.italic = True
    if char_format.fontUnderline():
        run.underline = True
    if char_format.fontStrikeOut():
        run.font.strike = True

    size = char_format.fontPointSize()
    if size and size > 0:
        run.font.size = api["Pt"](size)

    family = font.family() or "Times New Roman"
    if family:
        run.font.name = family
        run._element.rPr.rFonts.set(api["qn"]("w:eastAsia"), family)

    foreground = char_format.foreground()
    if foreground.style() != Qt.BrushStyle.NoBrush:
        color = foreground.color()
        if color.isValid():
            run.font.color.rgb = api["RGBColor"](color.red(), color.green(), color.blue())

    background = char_format.background()
    if background.style() != Qt.BrushStyle.NoBrush:
        color = background.color()
        if color.isValid() and color.alpha() > 0:
            run.font.highlight_color = _nearest_highlight(color, api)


def _nearest_highlight(color, api):
    wd_color = api["WD_COLOR_INDEX"]
    candidates = [
        (wd_color.YELLOW, (255, 255, 0)),
        (wd_color.BRIGHT_GREEN, (0, 255, 0)),
        (wd_color.TURQUOISE, (0, 255, 255)),
        (wd_color.PINK, (255, 0, 255)),
        (wd_color.BLUE, (0, 0, 255)),
        (wd_color.RED, (255, 0, 0)),
        (wd_color.DARK_YELLOW, (128, 128, 0)),
        (wd_color.GRAY_25, (192, 192, 192)),
        (wd_color.GRAY_50, (128, 128, 128)),
    ]

    def distance(rgb):
        return sum((component - target) ** 2 for component, target in zip((color.red(), color.green(), color.blue()), rgb))

    return min(candidates, key=lambda item: distance(item[1]))[0]


def _list_style_for_block(block: QTextBlock) -> str | None:
    text_list = block.textList()
    if text_list is None:
        return None

    style = text_list.format().style()
    if style in (
        QTextListFormat.Style.ListDecimal,
        QTextListFormat.Style.ListLowerAlpha,
        QTextListFormat.Style.ListUpperAlpha,
        QTextListFormat.Style.ListLowerRoman,
        QTextListFormat.Style.ListUpperRoman,
    ):
        return "List Number"
    return "List Bullet"


def _clear_paragraph(paragraph) -> None:
    paragraph._p.clear_content()


def _paragraph_to_html(paragraph, document, cache_dir: Path, api) -> str:
    content = "".join(_run_to_html(run, document, cache_dir, api) for run in paragraph.runs)
    if not content:
        content = "&nbsp;"

    styles = ["margin:0 0 8px 0"]
    alignment = paragraph.alignment
    if alignment is not None:
        wd_align = api["WD_ALIGN_PARAGRAPH"]
        if alignment == wd_align.CENTER:
            styles.append("text-align:center")
        elif alignment == wd_align.RIGHT:
            styles.append("text-align:right")
        elif alignment == wd_align.JUSTIFY:
            styles.append("text-align:justify")

    style_attr = "; ".join(styles)
    style_name = paragraph.style.name if paragraph.style is not None else ""
    if "Bullet" in style_name:
        return f'<ul style="{style_attr}"><li>{content}</li></ul>'
    if "Number" in style_name:
        return f'<ol style="{style_attr}"><li>{content}</li></ol>'
    return f'<p style="{style_attr}">{content}</p>'


def _table_to_html(table, document, cache_dir: Path, api) -> str:
    rows = ['<table style="border-collapse:collapse; width:100%; margin:8px 0;">']
    for row in table.rows:
        rows.append("<tr>")
        for cell in row.cells:
            cell_parts = []
            for paragraph in cell.paragraphs:
                cell_parts.append(_paragraph_to_html(paragraph, document, cache_dir, api))
            rows.append(
                '<td style="border:1px solid #8a8a8a; padding:6px; vertical-align:top;">'
                + "".join(cell_parts)
                + "</td>"
            )
        rows.append("</tr>")
    rows.append("</table>")
    return "".join(rows)


def _run_to_html(run, document, cache_dir: Path, api) -> str:
    parts = []
    text = escape(run.text).replace("\n", "<br>")
    if text:
        styles = []
        font = run.font
        if font.name:
            styles.append(f"font-family:{escape(font.name)}")
        if font.size:
            styles.append(f"font-size:{font.size.pt:g}pt")
        if font.color and font.color.rgb:
            styles.append(f"color:#{font.color.rgb}")
        if font.highlight_color:
            styles.append(f"background-color:{_highlight_to_hex(font.highlight_color, api)}")

        open_tags = []
        close_tags = []
        if run.bold:
            open_tags.append("<strong>")
            close_tags.insert(0, "</strong>")
        if run.italic:
            open_tags.append("<em>")
            close_tags.insert(0, "</em>")
        if run.underline:
            open_tags.append("<u>")
            close_tags.insert(0, "</u>")
        if font.strike:
            open_tags.append("<s>")
            close_tags.insert(0, "</s>")

        span_open = f'<span style="{"; ".join(styles)}">' if styles else ""
        span_close = "</span>" if styles else ""
        parts.append("".join(open_tags) + span_open + text + span_close + "".join(close_tags))

    parts.extend(_run_images_to_html(run, document, cache_dir, api))
    return "".join(parts)


def _run_images_to_html(run, document, cache_dir: Path, api) -> list[str]:
    html_images = []
    qn = api["qn"]
    try:
        blips = run.element.xpath(".//a:blip")
    except Exception:
        return html_images

    for blip in blips:
        relationship_id = blip.get(qn("r:embed"))
        if not relationship_id:
            continue
        image_part = document.part.related_parts.get(relationship_id)
        if image_part is None:
            continue

        extension = image_part.content_type.split("/")[-1].replace("jpeg", "jpg")
        image_path = cache_dir / f"docx-image-{uuid4().hex}.{extension}"
        image_path.write_bytes(image_part.blob)
        html_images.append(f'<img src="{image_path.as_posix()}" style="max-width:100%; height:auto;">')

    return html_images


def _highlight_to_hex(highlight, api) -> str:
    wd_color = api["WD_COLOR_INDEX"]
    mapping = {
        wd_color.YELLOW: "#ffff00",
        wd_color.BRIGHT_GREEN: "#00ff00",
        wd_color.TURQUOISE: "#00ffff",
        wd_color.PINK: "#ff00ff",
        wd_color.BLUE: "#0000ff",
        wd_color.RED: "#ff0000",
        wd_color.DARK_BLUE: "#000080",
        wd_color.TEAL: "#008080",
        wd_color.GREEN: "#008000",
        wd_color.VIOLET: "#800080",
        wd_color.DARK_RED: "#800000",
        wd_color.DARK_YELLOW: "#808000",
        wd_color.GRAY_50: "#808080",
        wd_color.GRAY_25: "#c0c0c0",
        wd_color.BLACK: "#000000",
    }
    return mapping.get(highlight, "#ffff00")
