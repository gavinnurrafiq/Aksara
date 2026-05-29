from __future__ import annotations

import json
import re
import sys
import difflib
from dataclasses import dataclass
from html import escape
from pathlib import Path

from PySide6.QtCore import QDateTime, QMarginsF, QRectF, QSize, QSizeF, Qt, QTimer, Signal
from PySide6.QtGui import (
    QAction,
    QActionGroup,
    QColor,
    QFont,
    QIcon,
    QKeySequence,
    QLinearGradient,
    QPageLayout,
    QPageSize,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextImageFormat,
    QTextLength,
    QTextListFormat,
    QTextTable,
    QTextTableFormat,
)
from PySide6.QtPrintSupport import QPrintDialog, QPrintPreviewDialog, QPrinter
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFontComboBox,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSlider,
    QStatusBar,
    QTabWidget,
    QTextEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from .docx_io import DocxDependencyError, load_docx_into_editor, save_editor_to_docx


SOURCE_DIR = Path(__file__).resolve().parents[1]
if getattr(sys, "frozen", False):
    BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
    ROOT_DIR = Path.home() / "Documents"
    APP_DATA_DIR = Path.home() / "AppData" / "Local" / "Aksara"
else:
    BUNDLE_DIR = SOURCE_DIR
    ROOT_DIR = SOURCE_DIR
    APP_DATA_DIR = SOURCE_DIR

LOGO_PATH = BUNDLE_DIR / "assets" / "aksara-logo.png"
DOCX_CACHE_DIR = APP_DATA_DIR / ".aksara_cache"
AUTOSAVE_DIR = APP_DATA_DIR / ".aksara_autosave"
STATE_PATH = APP_DATA_DIR / ".aksara_state.json"
TITLE_BAR_COLOR = "#4a2b18"
TITLE_BAR_TEXT_COLOR = "#fff8ef"
WINDOW_BORDER_COLOR = "#8a512e"
DEFAULT_FONT_FAMILY = "Times New Roman"
DEFAULT_FONT_SIZE = 12
LIGHT_PAGE_COLOR = "#ffffff"

INDONESIAN_WORDS = {
    "aku", "akan", "anda", "atau", "aksara", "agar", "ada", "adalah", "bagian", "bisa", "buat", "buka",
    "dalam", "dan", "dari", "dengan", "di", "dokumen", "fitur", "halaman", "ini", "itu", "jadi", "jika",
    "kami", "kata", "ke", "kita", "layout", "lebih", "maka", "mereka", "menjadi", "menggunakan", "pada",
    "pola", "saya", "sebagai", "sebuah", "semua", "teks", "untuk", "yang", "warna", "word", "processing",
}

TEMPLATES = {
    "Surat Resmi": (
        "Nama Instansi\n"
        "Alamat instansi\n\n"
        "Nomor: ...\n"
        "Lampiran: ...\n"
        "Perihal: ...\n\n"
        "Kepada Yth.\n"
        "Nama penerima\n"
        "Di tempat\n\n"
        "Dengan hormat,\n\n"
        "Isi surat ditulis di sini.\n\n"
        "Hormat kami,\n\n\n"
        "Nama pengirim"
    ),
    "Laporan": (
        "Judul Laporan\n\n"
        "Ringkasan\n"
        "Tuliskan ringkasan laporan di sini.\n\n"
        "Latar Belakang\n"
        "Tuliskan latar belakang.\n\n"
        "Pembahasan\n"
        "Tuliskan pembahasan utama.\n\n"
        "Kesimpulan\n"
        "Tuliskan kesimpulan."
    ),
    "Proposal": (
        "Judul Proposal\n\n"
        "Pendahuluan\n\n"
        "Tujuan\n\n"
        "Rencana Kegiatan\n\n"
        "Anggaran\n\n"
        "Penutup"
    ),
    "Undangan": (
        "Undangan\n\n"
        "Kepada Yth.\n\n"
        "Kami mengundang Bapak/Ibu/Saudara/i untuk hadir pada:\n\n"
        "Hari/Tanggal:\n"
        "Waktu:\n"
        "Tempat:\n\n"
        "Atas perhatian dan kehadirannya, kami ucapkan terima kasih."
    ),
    "Esai": (
        "Judul Esai\n\n"
        "Pendahuluan\n"
        "Tuliskan pembuka esai.\n\n"
        "Argumen Utama\n"
        "Kembangkan gagasan utama.\n\n"
        "Penutup\n"
        "Tutup esai dengan kesimpulan."
    ),
}


@dataclass
class PageSettings:
    paper: str = "A4"
    orientation: str = "Portrait"
    top_cm: float = 2.54
    bottom_cm: float = 2.54
    left_cm: float = 2.54
    right_cm: float = 2.54

    def paper_size(self) -> tuple[float, float]:
        sizes_mm = {
            "A4": (210.0, 297.0),
            "A5": (148.0, 210.0),
            "Letter": (215.9, 279.4),
            "Legal": (215.9, 355.6),
        }
        width, height = sizes_mm.get(self.paper, sizes_mm["A4"])
        if self.orientation == "Landscape":
            width, height = max(width, height), min(width, height)
        else:
            width, height = min(width, height), max(width, height)
        return width, height

    def margins_mm(self) -> tuple[float, float, float, float]:
        return (self.left_cm * 10, self.top_cm * 10, self.right_cm * 10, self.bottom_cm * 10)

    def as_dict(self) -> dict[str, float | str]:
        width_mm, height_mm = self.paper_size()
        left_mm, top_mm, right_mm, bottom_mm = self.margins_mm()
        return {
            "paper": self.paper,
            "orientation": self.orientation,
            "width_mm": width_mm,
            "height_mm": height_mm,
            "left_mm": left_mm,
            "top_mm": top_mm,
            "right_mm": right_mm,
            "bottom_mm": bottom_mm,
        }


APP_STYLE = """
QMainWindow {
    background: #e8d8c3;
}
QWidget#ribbonShell {
    background: #efe0cb;
    border-bottom: 1px solid #b88958;
}
QFrame#wordTitleBar {
    background: transparent;
    min-height: 34px;
}
QLabel#appTitle {
    color: #ffffff;
    font-size: 13px;
    font-weight: 600;
}
QLabel#ribbonDocumentTitle {
    color: #f8ead8;
    font-size: 12px;
}
QTabWidget#ribbonTabs {
    background: #efe0cb;
}
QTabWidget#ribbonTabs::pane {
    border: 0;
    border-top: 1px solid #c9a172;
    background: #efe0cb;
}
QTabWidget#ribbonTabs::tab-bar {
    left: 8px;
}
QTabWidget#ribbonTabs QTabBar {
    background: #efe0cb;
}
QTabBar::tab {
    background: #efe0cb;
    color: #3b2416;
    padding: 7px 18px;
    border: 0;
}
QTabBar::tab:selected {
    background: #fff8ef;
    color: #6f3f21;
    border-bottom: 2px solid #8a512e;
}
QWidget#ribbonPage {
    background: #fff8ef;
}
QFrame#ribbonGroup {
    background: rgba(255, 248, 239, 0.94);
    border-right: 1px solid #d8b68d;
}
QLabel#ribbonGroupTitle {
    color: #7b563b;
    font-size: 10px;
}
QToolButton {
    color: #2f1d12;
    background: #f6e3c8;
    border: 1px solid #c79a68;
    border-radius: 4px;
    padding: 4px 6px;
}
QToolButton:hover {
    background: #fff1dc;
    border-color: #8a512e;
}
QToolButton:checked {
    background: #e7c294;
    border-color: #9d6135;
}
QToolButton:pressed {
    background: #d8ad78;
    border-color: #704225;
}
QToolButton:disabled {
    background: #ead7bd;
    color: #9a7a5f;
    border-color: #d6b58e;
}
QWidget#workArea {
    background: transparent;
}
QLabel#documentTitle {
    color: #3b2416;
    font-size: 16px;
    font-weight: 600;
}
QLabel#documentPath {
    color: #7a5a3f;
    font-size: 12px;
}
QFrame#editorFrame {
    background: #ffffff;
    border: 1px solid #b98958;
    border-radius: 0;
}
QFrame#taskPane {
    background: rgba(255, 248, 239, 0.96);
    border: 1px solid #b98958;
    border-radius: 4px;
}
QLabel#paneTitle {
    color: #3b2416;
    font-size: 15px;
    font-weight: 700;
}
QLabel#paneHint {
    color: #7a5a3f;
    font-size: 11px;
}
QListWidget {
    background: #fffdf8;
    color: #2f1d12;
    border: 1px solid #d8b68d;
    border-radius: 3px;
}
QListWidget::item {
    padding: 5px;
}
QListWidget::item:selected {
    background: #e7c294;
    color: #2f1d12;
}
QScrollBar:vertical {
    background: #efe0cb;
    width: 14px;
    margin: 0;
    border-left: 1px solid #d8b68d;
}
QScrollBar::handle:vertical {
    background: #9d6135;
    min-height: 34px;
    border-radius: 6px;
    margin: 2px;
}
QScrollBar::handle:vertical:hover {
    background: #704225;
}
QScrollBar::add-line:vertical,
QScrollBar::sub-line:vertical {
    height: 0;
}
QScrollBar::add-page:vertical,
QScrollBar::sub-page:vertical {
    background: transparent;
}
QTextEdit#documentEditor {
    background: #ffffff;
    color: #24160d;
    border: 0;
    padding: 28px 42px;
    selection-background-color: #7a4326;
    selection-color: #ffffff;
}
QComboBox,
QFontComboBox,
QLineEdit {
    background: #ffffff;
    color: #2f1d12;
    border: 1px solid #a9784e;
    border-radius: 2px;
    padding: 3px 6px;
    selection-background-color: #7a4326;
}
QComboBox::drop-down {
    border: 0;
    width: 18px;
}
QPushButton {
    background: #704225;
    color: #ffffff;
    border: 1px solid #4f2c18;
    border-radius: 2px;
    padding: 6px 11px;
}
QPushButton:hover {
    background: #875533;
}
QCheckBox {
    color: #3b2416;
}
QStatusBar {
    background: #5a341f;
    color: #ffffff;
}
QStatusBar QLabel {
    color: #ffffff;
}
QSlider::groove:horizontal {
    height: 4px;
    background: #c8a77d;
    border-radius: 2px;
}
QSlider::handle:horizontal {
    width: 14px;
    height: 14px;
    margin: -5px 0;
    border-radius: 7px;
    background: #f0c27a;
}
QWidget#batikPanel QLabel {
    color: #fff2dd;
}
QLabel#brandName {
    font-size: 31px;
    font-weight: 700;
}
QLabel#brandTagline {
    color: #ead0ae;
    font-size: 12px;
}
QFrame#sideCard {
    background: rgba(255, 243, 222, 0.12);
    border: 1px solid rgba(255, 232, 198, 0.22);
    border-radius: 8px;
}
QLabel#sideCardTitle {
    color: #f7d7a3;
    font-size: 11px;
    font-weight: 700;
    letter-spacing: 0;
}
QLabel#sideCardValue {
    color: #fff7ea;
    font-size: 13px;
}
QDialog {
    background: #efe0cb;
    color: #3b2416;
}
QDialog QLabel,
QDialog QCheckBox {
    color: #3b2416;
}
QDialog QComboBox,
QDialog QLineEdit,
QDialog QDoubleSpinBox {
    background: #fff8ef;
    color: #2f1d12;
    border: 1px solid #a9784e;
    border-radius: 2px;
    padding: 4px 7px;
    selection-background-color: #7a4326;
    selection-color: #ffffff;
}
QDialog QComboBox::drop-down,
QDialog QDoubleSpinBox::up-button,
QDialog QDoubleSpinBox::down-button {
    border: 0;
    width: 18px;
}
QDialog QComboBox QAbstractItemView,
QComboBox QAbstractItemView {
    background: #fff8ef;
    color: #2f1d12;
    border: 1px solid #a9784e;
    selection-background-color: #e7c294;
    selection-color: #2f1d12;
    outline: 0;
}
QToolTip {
    background: #2f1d12;
    color: #ffffff;
    border: 1px solid #b98958;
}
"""


DARK_MODE_STYLE = """
QMainWindow,
QWidget#ribbonShell {
    background: #2a180f;
}
QTabWidget#ribbonTabs,
QTabWidget#ribbonTabs QTabBar,
QTabWidget#ribbonTabs::pane,
QTabBar::tab {
    background: #3a2416;
    color: #f8ead8;
}
QTabBar::tab:selected,
QWidget#ribbonPage,
QFrame#ribbonGroup {
    background: #4a2c1a;
    color: #fff8ef;
}
QLabel#documentTitle,
QLabel#documentPath,
QLabel#ribbonGroupTitle,
QLabel#paneTitle,
QLabel#paneHint {
    color: #fff1df;
}
QFrame#taskPane {
    background: rgba(58, 36, 22, 0.96);
    border-color: #8a512e;
}
QListWidget,
QLineEdit,
QComboBox,
QFontComboBox {
    background: #fff8ef;
    color: #2f1d12;
}
QToolButton {
    background: #5a341f;
    color: #fff1df;
    border-color: #9d6135;
}
QToolButton:hover {
    background: #704225;
    border-color: #f0c27a;
}
QToolButton:checked {
    background: #8a512e;
    border-color: #f0c27a;
}
QToolButton:disabled {
    background: #3a2416;
    color: #9a7a5f;
    border-color: #5f3b24;
}
"""


def _draw_kawung_pattern(
    painter: QPainter,
    rect: QRectF,
    color: QColor,
    spacing: int = 52,
    scale: float = 1.0,
) -> None:
    painter.save()
    painter.setPen(QPen(color, max(1, int(1.4 * scale))))
    painter.setBrush(Qt.BrushStyle.NoBrush)

    start_x = int(rect.left()) - spacing
    start_y = int(rect.top()) - spacing
    end_x = int(rect.right()) + spacing
    end_y = int(rect.bottom()) + spacing

    for y in range(start_y, end_y, spacing):
        for x in range(start_x, end_x, spacing):
            painter.save()
            painter.translate(x, y)
            painter.rotate(45)
            for angle in (0, 90, 180, 270):
                painter.save()
                painter.rotate(angle)
                painter.drawEllipse(QRectF(7 * scale, -11 * scale, 30 * scale, 22 * scale))
                painter.restore()
            diamond = QPainterPath()
            diamond.moveTo(0, -7 * scale)
            diamond.lineTo(7 * scale, 0)
            diamond.lineTo(0, 7 * scale)
            diamond.lineTo(-7 * scale, 0)
            diamond.closeSubpath()
            painter.drawPath(diamond)
            painter.restore()

    painter.restore()


def make_icon(kind: str) -> QIcon:
    pixmap = QPixmap(64, 64)
    pixmap.fill(Qt.GlobalColor.transparent)

    painter = QPainter(pixmap)
    painter.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.TextAntialiasing)
    ink = QColor("#3b2416")
    accent = QColor("#9d6135")
    gold = QColor("#d9a35d")
    red = QColor("#b0342b")

    def pen(color: QColor = ink, width: int = 4) -> None:
        painter.setPen(QPen(color, width, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))

    def text_icon(text: str, underline: bool = False, italic: bool = False, strike: bool = False) -> None:
        painter.setPen(ink)
        font = QFont("Segoe UI", 30, QFont.Weight.Bold)
        font.setItalic(italic)
        painter.setFont(font)
        painter.drawText(QRectF(5, 4, 54, 42), Qt.AlignmentFlag.AlignCenter, text)
        pen(accent, 4)
        if underline:
            painter.drawLine(17, 51, 47, 51)
        if strike:
            painter.drawLine(14, 34, 50, 34)

    def draw_page(x: int = 15, y: int = 8, w: int = 34, h: int = 48) -> None:
        path = QPainterPath()
        path.moveTo(x, y)
        path.lineTo(x + w - 10, y)
        path.lineTo(x + w, y + 10)
        path.lineTo(x + w, y + h)
        path.lineTo(x, y + h)
        path.closeSubpath()
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawPath(path)
        fold = QPainterPath()
        fold.moveTo(x + w - 10, y)
        fold.lineTo(x + w - 10, y + 10)
        fold.lineTo(x + w, y + 10)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawPath(fold)

    def draw_floppy(x: int = 12, y: int = 10) -> None:
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRoundedRect(QRectF(x, y, 40, 44), 3, 3)
        painter.setBrush(QColor("#d9a35d"))
        painter.drawRect(QRectF(x + 7, y + 4, 23, 14))
        painter.setBrush(QColor("#ffffff"))
        painter.drawRoundedRect(QRectF(x + 9, y + 27, 22, 17), 2, 2)
        pen(accent, 2)
        painter.drawLine(x + 14, y + 34, x + 31, y + 34)

    if kind == "new":
        draw_page()
        pen(accent, 4)
        painter.drawLine(32, 24, 32, 42)
        painter.drawLine(23, 33, 41, 33)
    elif kind == "open":
        painter.setBrush(QColor("#efd1a7"))
        pen(ink, 3)
        folder = QPainterPath()
        folder.moveTo(9, 21)
        folder.lineTo(24, 21)
        folder.lineTo(28, 16)
        folder.lineTo(39, 16)
        folder.lineTo(45, 22)
        folder.lineTo(55, 22)
        folder.lineTo(50, 51)
        folder.lineTo(12, 51)
        folder.closeSubpath()
        painter.drawPath(folder)
        pen(accent, 3)
        painter.drawLine(15, 31, 49, 31)
    elif kind == "save":
        draw_floppy()
    elif kind == "save-as":
        draw_floppy(10, 10)
        pen(accent, 4)
        painter.drawLine(38, 48, 54, 32)
        pen(gold, 5)
        painter.drawLine(35, 51, 39, 47)
    elif kind == "pdf":
        draw_page()
        painter.setBrush(red)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawRoundedRect(QRectF(13, 35, 38, 15), 3, 3)
        painter.setPen(QColor("#ffffff"))
        painter.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        painter.drawText(QRectF(13, 35, 38, 15), Qt.AlignmentFlag.AlignCenter, "PDF")
    elif kind == "print":
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRect(QRectF(18, 8, 28, 17))
        painter.setBrush(QColor("#d8b68d"))
        painter.drawRoundedRect(QRectF(12, 23, 40, 23), 4, 4)
        painter.setBrush(QColor("#ffffff"))
        painter.drawRect(QRectF(18, 35, 28, 19))
        pen(accent, 2)
        painter.drawLine(23, 42, 41, 42)
        painter.drawLine(23, 48, 37, 48)
    elif kind == "preview":
        draw_page(12, 8, 30, 43)
        pen(accent, 4)
        painter.drawEllipse(QRectF(31, 31, 17, 17))
        painter.drawLine(44, 44, 55, 55)
    elif kind == "undo":
        pen(ink, 4)
        painter.drawArc(QRectF(17, 17, 34, 30), 35 * 16, 245 * 16)
        arrow = QPainterPath()
        arrow.moveTo(17, 31)
        arrow.lineTo(8, 22)
        arrow.lineTo(20, 19)
        painter.drawPath(arrow)
    elif kind == "redo":
        pen(ink, 4)
        painter.drawArc(QRectF(13, 17, 34, 30), -100 * 16, 245 * 16)
        arrow = QPainterPath()
        arrow.moveTo(47, 31)
        arrow.lineTo(56, 22)
        arrow.lineTo(44, 19)
        painter.drawPath(arrow)
    elif kind == "cut":
        pen(ink, 3)
        painter.drawEllipse(QRectF(11, 13, 15, 15))
        painter.drawEllipse(QRectF(11, 39, 15, 15))
        painter.drawLine(25, 25, 52, 48)
        painter.drawLine(25, 42, 52, 18)
    elif kind == "copy":
        painter.setBrush(QColor("#fff8ef"))
        pen(accent, 3)
        painter.drawRect(QRectF(18, 12, 29, 37))
        pen(ink, 3)
        painter.drawRect(QRectF(12, 18, 29, 37))
    elif kind == "paste":
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRoundedRect(QRectF(14, 15, 36, 40), 3, 3)
        painter.setBrush(QColor("#d9a35d"))
        painter.drawRoundedRect(QRectF(23, 8, 18, 13), 4, 4)
        pen(accent, 2)
        painter.drawLine(22, 31, 42, 31)
        painter.drawLine(22, 39, 40, 39)
    elif kind == "paste-text":
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRoundedRect(QRectF(14, 15, 36, 40), 3, 3)
        painter.setBrush(QColor("#d9a35d"))
        painter.drawRoundedRect(QRectF(23, 8, 18, 13), 4, 4)
        painter.setPen(ink)
        painter.setFont(QFont("Times New Roman", 22, QFont.Weight.Bold))
        painter.drawText(QRectF(16, 23, 33, 28), Qt.AlignmentFlag.AlignCenter, "T")
    elif kind == "format-painter":
        painter.setBrush(QColor("#d9a35d"))
        pen(ink, 3)
        painter.drawRect(QRectF(14, 13, 25, 12))
        painter.drawLine(37, 19, 50, 19)
        painter.drawRoundedRect(QRectF(43, 19, 8, 19), 3, 3)
        painter.setBrush(QColor("#9d6135"))
        painter.drawRoundedRect(QRectF(38, 38, 18, 13), 4, 4)
    elif kind == "style":
        painter.setPen(ink)
        painter.setFont(QFont("Times New Roman", 29, QFont.Weight.Bold))
        painter.drawText(QRectF(8, 7, 31, 35), Qt.AlignmentFlag.AlignCenter, "A")
        painter.setFont(QFont("Times New Roman", 17, QFont.Weight.Bold))
        painter.setPen(accent)
        painter.drawText(QRectF(31, 22, 24, 25), Qt.AlignmentFlag.AlignCenter, "a")
        pen(gold, 4)
        painter.drawLine(14, 53, 50, 53)
    elif kind == "find":
        pen(ink, 4)
        painter.drawEllipse(QRectF(13, 12, 28, 28))
        painter.drawLine(36, 36, 52, 52)
        pen(accent, 3)
        painter.drawLine(22, 26, 32, 26)
    elif kind == "bold":
        text_icon("B")
    elif kind == "italic":
        text_icon("I", italic=True)
    elif kind == "underline":
        text_icon("U", underline=True)
    elif kind == "strike":
        text_icon("S", strike=True)
    elif kind == "text-color":
        text_icon("A")
        pen(red, 4)
        painter.drawLine(17, 55, 47, 55)
    elif kind == "highlight":
        pen(ink, 3)
        marker = QPainterPath()
        marker.moveTo(19, 13)
        marker.lineTo(42, 36)
        marker.lineTo(34, 44)
        marker.lineTo(11, 21)
        marker.closeSubpath()
        painter.setBrush(QColor("#f0c27a"))
        painter.drawPath(marker)
        pen(accent, 5)
        painter.drawLine(17, 52, 50, 52)
    elif kind.startswith("align-"):
        starts = {"align-left": [13, 13, 13, 13], "align-center": [18, 13, 18, 13], "align-right": [23, 13, 23, 13], "align-justify": [13, 13, 13, 13]}[kind]
        widths = [38, 30, 38, 30] if kind != "align-justify" else [38, 38, 38, 38]
        pen(ink, 4)
        for i, (x, width) in enumerate(zip(starts, widths)):
            y = 17 + i * 10
            painter.drawLine(x, y, x + width, y)
    elif kind == "bullet":
        pen(ink, 4)
        for y in (18, 32, 46):
            painter.drawEllipse(QRectF(12, y - 3, 6, 6))
            painter.drawLine(25, y, 51, y)
    elif kind == "number":
        painter.setPen(ink)
        painter.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        for idx, y in enumerate((13, 28, 43), 1):
            painter.drawText(QRectF(9, y - 5, 12, 12), Qt.AlignmentFlag.AlignCenter, str(idx))
            pen(ink, 4)
            painter.drawLine(27, y, 52, y)
    elif kind in ("indent", "outdent"):
        pen(ink, 4)
        for y in (16, 28, 40, 52):
            painter.drawLine(23, y, 52, y)
        pen(accent, 4)
        if kind == "indent":
            painter.drawLine(10, 25, 20, 32)
            painter.drawLine(20, 32, 10, 39)
        else:
            painter.drawLine(20, 25, 10, 32)
            painter.drawLine(10, 32, 20, 39)
    elif kind == "image":
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRect(QRectF(10, 14, 44, 36))
        painter.setBrush(gold)
        painter.drawEllipse(QRectF(39, 20, 8, 8))
        mountain = QPainterPath()
        mountain.moveTo(14, 48)
        mountain.lineTo(28, 32)
        mountain.lineTo(36, 41)
        mountain.lineTo(43, 34)
        mountain.lineTo(52, 48)
        painter.setBrush(QColor("#9d6135"))
        painter.drawPath(mountain)
    elif kind == "table":
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRect(QRectF(11, 13, 42, 38))
        pen(accent, 2)
        painter.drawLine(11, 26, 53, 26)
        painter.drawLine(11, 39, 53, 39)
        painter.drawLine(25, 13, 25, 51)
        painter.drawLine(39, 13, 39, 51)
    elif kind == "date":
        painter.setBrush(QColor("#fff8ef"))
        pen(ink, 3)
        painter.drawRoundedRect(QRectF(13, 13, 38, 39), 3, 3)
        painter.setBrush(QColor("#d9a35d"))
        painter.drawRect(QRectF(13, 13, 38, 11))
        pen(accent, 2)
        for x in (22, 32, 42):
            painter.drawLine(x, 30, x, 44)
        painter.drawLine(20, 36, 45, 36)
    elif kind == "page-setup":
        draw_page(13, 8, 34, 48)
        pen(accent, 3)
        painter.drawLine(20, 21, 40, 21)
        painter.drawLine(20, 29, 40, 29)
        painter.drawLine(20, 37, 34, 37)
        painter.setBrush(QColor("#d9a35d"))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawEllipse(QRectF(42, 41, 10, 10))
        painter.drawEllipse(QRectF(11, 7, 8, 8))
    else:
        text_icon(kind[:2].upper())

    painter.end()
    return QIcon(pixmap)


class BatikWorkspace(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._batik_x = 0.0
        self._batik_y = 0.0
        self._dark_mode = False
        self._batik_timer = QTimer(self)
        self._batik_timer.setInterval(45)
        self._batik_timer.timeout.connect(self._advance_batik)
        self._batik_timer.start()

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        gradient = QLinearGradient(0, 0, self.width(), self.height())
        if self._dark_mode:
            gradient.setColorAt(0, QColor("#2a180f"))
            gradient.setColorAt(0.55, QColor("#3a2416"))
            gradient.setColorAt(1, QColor("#4a2c1a"))
        else:
            gradient.setColorAt(0, QColor("#efe1cc"))
            gradient.setColorAt(0.55, QColor("#e2c8a8"))
            gradient.setColorAt(1, QColor("#d6b58e"))
        painter.fillRect(self.rect(), gradient)

        pattern_color = QColor("#7d4f2c")
        pattern_color.setAlpha(54 if self._dark_mode else 34)
        self._draw_animated_batik(painter, pattern_color, spacing=72, scale=1.25)

        glow = QLinearGradient(0, 0, self.width(), self.height())
        glow.setColorAt(0, QColor(255, 248, 239, 0))
        glow.setColorAt(0.5, QColor(255, 248, 239, 28))
        glow.setColorAt(1, QColor(255, 248, 239, 0))
        painter.fillRect(QRectF(0, 0, self.width(), self.height()), glow)

        painter.setPen(QPen(QColor(255, 248, 239, 38), 1))
        line_offset = int(self._batik_x * 2) % 46
        for x in range(-self.height() - line_offset, self.width() + self.height(), 46):
            painter.drawLine(x, self.height(), x + self.height(), 0)

        painter.end()

    def set_batik_animation_enabled(self, enabled: bool) -> None:
        if enabled:
            self._batik_timer.start()
        else:
            self._batik_timer.stop()

    def set_dark_mode(self, enabled: bool) -> None:
        self._dark_mode = enabled
        self.update()

    def _advance_batik(self) -> None:
        if not self.isVisible():
            return
        self._batik_x = (self._batik_x + 0.28) % 7200
        self._batik_y = (self._batik_y + 0.12) % 7200
        self.update()

    def _draw_animated_batik(self, painter: QPainter, color: QColor, spacing: int, scale: float) -> None:
        painter.save()
        painter.translate(-(self._batik_x % spacing), -(self._batik_y % spacing))
        rect = QRectF(-spacing * 2, -spacing * 2, self.width() + spacing * 4, self.height() + spacing * 4)
        _draw_kawung_pattern(painter, rect, color, spacing=spacing, scale=scale)
        painter.restore()


class BatikTitleBar(QFrame):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._batik_x = 0.0
        self._batik_y = 0.0
        self._dark_mode = False
        self._batik_timer = QTimer(self)
        self._batik_timer.setInterval(38)
        self._batik_timer.timeout.connect(self._advance_batik)
        self._batik_timer.start()

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        gradient = QLinearGradient(0, 0, self.width(), 0)
        if self._dark_mode:
            gradient.setColorAt(0, QColor("#1f120b"))
            gradient.setColorAt(0.48, QColor("#392114"))
            gradient.setColorAt(1, QColor("#51301c"))
        else:
            gradient.setColorAt(0, QColor("#4a2b18"))
            gradient.setColorAt(0.48, QColor("#6f3f21"))
            gradient.setColorAt(1, QColor("#8a512e"))
        painter.fillRect(self.rect(), gradient)

        pattern_color = QColor("#f0c27a")
        pattern_color.setAlpha(42)
        self._draw_animated_batik(painter, pattern_color, spacing=46, scale=0.74)

        shimmer_x = int(self._batik_x * 4) % (max(1, self.width()) + 180) - 180
        shimmer = QLinearGradient(shimmer_x, 0, shimmer_x + 180, 0)
        shimmer.setColorAt(0, QColor(255, 220, 158, 0))
        shimmer.setColorAt(0.5, QColor(255, 220, 158, 42))
        shimmer.setColorAt(1, QColor(255, 220, 158, 0))
        painter.fillRect(self.rect(), shimmer)
        painter.end()

    def set_batik_animation_enabled(self, enabled: bool) -> None:
        if enabled:
            self._batik_timer.start()
        else:
            self._batik_timer.stop()

    def set_dark_mode(self, enabled: bool) -> None:
        self._dark_mode = enabled
        self.update()

    def _advance_batik(self) -> None:
        if not self.isVisible():
            return
        self._batik_x = (self._batik_x + 0.45) % 4600
        self._batik_y = (self._batik_y + 0.08) % 4600
        self.update()

    def _draw_animated_batik(self, painter: QPainter, color: QColor, spacing: int, scale: float) -> None:
        painter.save()
        painter.translate(-(self._batik_x % spacing), -(self._batik_y % spacing))
        rect = QRectF(-spacing * 2, -spacing * 2, self.width() + spacing * 4, self.height() + spacing * 4)
        _draw_kawung_pattern(painter, rect, color, spacing=spacing, scale=scale)
        painter.restore()


class BatikRibbonPage(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._batik_x = 0.0
        self._batik_y = 0.0
        self._dark_mode = False
        self._batik_timer = QTimer(self)
        self._batik_timer.setInterval(55)
        self._batik_timer.timeout.connect(self._advance_batik)
        self._batik_timer.start()

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor("#3a2416") if self._dark_mode else QColor("#fff8ef"))

        pattern_color = QColor("#9d6135")
        pattern_color.setAlpha(44 if self._dark_mode else 24)
        self._draw_animated_batik(painter, pattern_color, spacing=64, scale=0.9)
        painter.end()

    def set_batik_animation_enabled(self, enabled: bool) -> None:
        if enabled:
            self._batik_timer.start()
        else:
            self._batik_timer.stop()

    def set_dark_mode(self, enabled: bool) -> None:
        self._dark_mode = enabled
        self.update()

    def _advance_batik(self) -> None:
        if not self.isVisible():
            return
        self._batik_x = (self._batik_x + 0.18) % 6400
        self._batik_y = (self._batik_y + 0.06) % 6400
        self.update()

    def _draw_animated_batik(self, painter: QPainter, color: QColor, spacing: int, scale: float) -> None:
        painter.save()
        painter.translate(-(self._batik_x % spacing), -(self._batik_y % spacing))
        rect = QRectF(-spacing * 2, -spacing * 2, self.width() + spacing * 4, self.height() + spacing * 4)
        _draw_kawung_pattern(painter, rect, color, spacing=spacing, scale=scale)
        painter.restore()


def _to_windows_colorref(hex_color: str) -> int:
    color = QColor(hex_color)
    return color.red() | (color.green() << 8) | (color.blue() << 16)


def apply_windows_title_bar_colors(window: QWidget) -> None:
    if sys.platform != "win32":
        return

    try:
        import ctypes
        from ctypes import wintypes
    except ImportError:
        return

    try:
        hwnd = wintypes.HWND(int(window.winId()))
        dwmapi = ctypes.windll.dwmapi

        attributes = {
            34: _to_windows_colorref(WINDOW_BORDER_COLOR),
            35: _to_windows_colorref(TITLE_BAR_COLOR),
            36: _to_windows_colorref(TITLE_BAR_TEXT_COLOR),
        }
        for attribute, value in attributes.items():
            color = ctypes.c_int(value)
            dwmapi.DwmSetWindowAttribute(hwnd, attribute, ctypes.byref(color), ctypes.sizeof(color))
    except Exception:
        return


class AksaraTextEdit(QTextEdit):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.watermark_text = ""
        self.page_color = LIGHT_PAGE_COLOR
        self.setObjectName("documentEditor")
        self.setAcceptRichText(True)
        self.setAutoFormatting(QTextEdit.AutoFormattingFlag.AutoAll)
        self.setTabStopDistance(36)
        self.document().setDocumentMargin(28)
        self.setLineWrapMode(QTextEdit.LineWrapMode.WidgetWidth)

        default_font = QFont(DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE)
        self.document().setDefaultFont(default_font)
        self.setFont(default_font)

    def set_watermark(self, text: str) -> None:
        self.watermark_text = text.strip()
        self.viewport().update()

    def set_page_color(self, color: QColor) -> None:
        if not color.isValid():
            return
        self.page_color = color.name()
        self.setStyleSheet(
            f"QTextEdit#documentEditor {{ background: {self.page_color}; color: #24160d; border: 0; "
            "padding: 28px 42px; selection-background-color: #7a4326; selection-color: #ffffff; }}"
        )

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        super().paintEvent(event)
        if not self.watermark_text:
            return

        painter = QPainter(self.viewport())
        painter.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.TextAntialiasing)
        painter.translate(self.viewport().width() / 2, self.viewport().height() / 2)
        painter.rotate(-28)
        color = QColor("#7a4326")
        color.setAlpha(34)
        painter.setPen(color)
        painter.setFont(QFont(DEFAULT_FONT_FAMILY, 54, QFont.Weight.Bold))
        painter.drawText(QRectF(-360, -80, 720, 160), Qt.AlignmentFlag.AlignCenter, self.watermark_text)
        painter.end()


class ScrollProgressIndicator(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._progress = 0.0
        self._dark_mode = False
        self.setFixedWidth(54)
        self.setMinimumHeight(220)
        self.setToolTip("Scroll progress")

    def set_scroll_progress(self, progress: float) -> None:
        progress = max(0.0, min(1.0, progress))
        if abs(self._progress - progress) < 0.001:
            return
        self._progress = progress
        self.update()

    def set_dark_mode(self, enabled: bool) -> None:
        self._dark_mode = enabled
        self.update()

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.TextAntialiasing)

        text_color = QColor("#fff1df" if self._dark_mode else "#3b2416")
        track_color = QColor("#5a341f" if self._dark_mode else "#f4dfc2")
        border_color = QColor("#c9955f" if self._dark_mode else "#b98958")
        fill_color = QColor("#f0c27a" if self._dark_mode else "#8a512e")
        marker_color = QColor("#704225" if self._dark_mode else "#fff8ef")

        painter.setPen(text_color)
        painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        painter.drawText(QRectF(0, 0, self.width(), 18), Qt.AlignmentFlag.AlignCenter, "Scroll")

        track = QRectF(self.width() / 2 - 4, 28, 8, max(40, self.height() - 64))
        painter.setPen(QPen(border_color, 1))
        painter.setBrush(track_color)
        painter.drawRoundedRect(track, 4, 4)

        fill_height = track.height() * self._progress
        fill = QRectF(track.left(), track.bottom() - fill_height, track.width(), fill_height)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(fill_color)
        painter.drawRoundedRect(fill, 4, 4)

        painter.setPen(QPen(border_color, 1))
        painter.setFont(QFont("Segoe UI", 7))
        for tick in (0, 25, 50, 75, 100):
            y = track.bottom() - (track.height() * tick / 100)
            painter.drawLine(int(track.right() + 5), int(y), int(track.right() + 14), int(y))
            painter.drawText(QRectF(track.right() + 16, y - 7, 30, 14), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, str(tick))

        marker_y = track.bottom() - (track.height() * self._progress)
        bubble = QRectF(3, max(20, min(self.height() - 32, marker_y - 12)), 34, 24)
        painter.setPen(QPen(fill_color, 1))
        painter.setBrush(marker_color)
        painter.drawRoundedRect(bubble, 6, 6)
        painter.setPen(text_color)
        painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        painter.drawText(bubble, Qt.AlignmentFlag.AlignCenter, f"{round(self._progress * 100)}%")
        painter.end()


class BatikPanel(QWidget):
    def __init__(self, logo_path: Path, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("batikPanel")
        self.setMinimumWidth(225)
        self.setMaximumWidth(270)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 24, 22, 24)
        layout.setSpacing(16)

        logo_label = QLabel()
        logo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo = QPixmap(str(logo_path))
        if not logo.isNull():
            logo_label.setPixmap(
                logo.scaled(142, 142, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            )
        layout.addWidget(logo_label)

        name = QLabel("Aksara")
        name.setObjectName("brandName")
        name.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(name)

        tagline = QLabel("Ruang tulis bertema coklat dan batik")
        tagline.setObjectName("brandTagline")
        tagline.setWordWrap(True)
        tagline.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(tagline)

        layout.addSpacing(8)

        self.file_value = self._make_info_card(layout, "DOKUMEN", "Belum disimpan")
        self.count_value = self._make_info_card(layout, "STATISTIK", "0 kata / 0 karakter")
        self.state_value = self._make_info_card(layout, "STATUS", "Siap menulis")

        layout.addStretch(1)

        footer = QLabel("Batik kawung")
        footer.setObjectName("brandTagline")
        footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(footer)

    def set_document_info(self, file_name: str, words: int, chars: int, modified: bool) -> None:
        self.file_value.setText(file_name)
        self.count_value.setText(f"{words} kata / {chars} karakter")
        if modified:
            self.state_value.setText("Belum disimpan")
        elif file_name == "Dokumen Baru":
            self.state_value.setText("Siap menulis")
        else:
            self.state_value.setText("Tersimpan")

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        gradient = QLinearGradient(0, 0, self.width(), self.height())
        gradient.setColorAt(0, QColor("#3b2416"))
        gradient.setColorAt(0.55, QColor("#5c3922"))
        gradient.setColorAt(1, QColor("#7d4f2c"))
        painter.fillRect(self.rect(), gradient)

        painter.save()
        painter.setPen(QColor(241, 199, 136, 56))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        spacing = 58
        for y in range(-spacing, self.height() + spacing, spacing):
            for x in range(-spacing, self.width() + spacing, spacing):
                self._draw_kawung(painter, x, y)
        painter.restore()

        painter.end()
        super().paintEvent(event)

    def _make_info_card(self, layout: QVBoxLayout, title: str, value: str) -> QLabel:
        card = QFrame()
        card.setObjectName("sideCard")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(12, 10, 12, 10)
        card_layout.setSpacing(4)

        title_label = QLabel(title)
        title_label.setObjectName("sideCardTitle")
        card_layout.addWidget(title_label)

        value_label = QLabel(value)
        value_label.setObjectName("sideCardValue")
        value_label.setWordWrap(True)
        card_layout.addWidget(value_label)

        layout.addWidget(card)
        return value_label

    def _draw_kawung(self, painter: QPainter, x: int, y: int) -> None:
        painter.save()
        painter.translate(x, y)
        painter.rotate(45)
        for angle in (0, 90, 180, 270):
            painter.save()
            painter.rotate(angle)
            painter.drawEllipse(QRectF(8, -13, 34, 26))
            painter.restore()
        path = QPainterPath()
        path.moveTo(0, -8)
        path.lineTo(8, 0)
        path.lineTo(0, 8)
        path.lineTo(-8, 0)
        path.closeSubpath()
        painter.drawPath(path)
        painter.restore()


class BatikStrip(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedWidth(24)

    def paintEvent(self, event) -> None:  # noqa: N802 - Qt override
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor("#6b4327"))
        painter.setPen(QColor(237, 190, 118, 110))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        for y in range(-24, self.height() + 32, 34):
            painter.drawEllipse(QRectF(3, y, 18, 28))
            painter.drawEllipse(QRectF(3, y + 14, 18, 28))
        painter.end()


class FindReplaceDialog(QDialog):
    find_requested = Signal(str, bool)
    replace_requested = Signal(str, str, bool)
    replace_all_requested = Signal(str, str, bool)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Cari dan Ganti")
        self.setModal(False)
        self.setMinimumWidth(390)

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.find_edit = QLineEdit()
        self.replace_edit = QLineEdit()
        self.case_check = QCheckBox("Case sensitive")

        form.addRow("Cari", self.find_edit)
        form.addRow("Ganti", self.replace_edit)
        form.addRow("", self.case_check)
        layout.addLayout(form)

        buttons = QHBoxLayout()
        find_button = QPushButton("Cari Berikutnya")
        replace_button = QPushButton("Ganti")
        replace_all_button = QPushButton("Ganti Semua")
        close_button = QPushButton("Tutup")
        buttons.addWidget(find_button)
        buttons.addWidget(replace_button)
        buttons.addWidget(replace_all_button)
        buttons.addStretch(1)
        buttons.addWidget(close_button)
        layout.addLayout(buttons)

        self.find_edit.returnPressed.connect(self._emit_find)
        find_button.clicked.connect(self._emit_find)
        replace_button.clicked.connect(self._emit_replace)
        replace_all_button.clicked.connect(self._emit_replace_all)
        close_button.clicked.connect(self.close)

    def _emit_find(self) -> None:
        term = self.find_edit.text()
        if term:
            self.find_requested.emit(term, self.case_check.isChecked())

    def _emit_replace(self) -> None:
        term = self.find_edit.text()
        if term:
            self.replace_requested.emit(term, self.replace_edit.text(), self.case_check.isChecked())

    def _emit_replace_all(self) -> None:
        term = self.find_edit.text()
        if term:
            self.replace_all_requested.emit(term, self.replace_edit.text(), self.case_check.isChecked())


class PageSetupDialog(QDialog):
    def __init__(self, settings: PageSettings, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Page Setup")
        self.setModal(True)
        self.setMinimumWidth(360)

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.paper_combo = QComboBox()
        self.paper_combo.addItems(["A4", "A5", "Letter", "Legal"])
        self.paper_combo.setCurrentText(settings.paper)
        form.addRow("Paper", self.paper_combo)

        self.orientation_combo = QComboBox()
        self.orientation_combo.addItems(["Portrait", "Landscape"])
        self.orientation_combo.setCurrentText(settings.orientation)
        form.addRow("Orientation", self.orientation_combo)

        self.top_spin = self._margin_spin(settings.top_cm)
        self.bottom_spin = self._margin_spin(settings.bottom_cm)
        self.left_spin = self._margin_spin(settings.left_cm)
        self.right_spin = self._margin_spin(settings.right_cm)
        form.addRow("Top margin (cm)", self.top_spin)
        form.addRow("Bottom margin (cm)", self.bottom_spin)
        form.addRow("Left margin (cm)", self.left_spin)
        form.addRow("Right margin (cm)", self.right_spin)
        layout.addLayout(form)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        ok_button = QPushButton("OK")
        cancel_button = QPushButton("Batal")
        buttons.addWidget(ok_button)
        buttons.addWidget(cancel_button)
        layout.addLayout(buttons)

        ok_button.clicked.connect(self.accept)
        cancel_button.clicked.connect(self.reject)

    def selected_settings(self) -> PageSettings:
        return PageSettings(
            paper=self.paper_combo.currentText(),
            orientation=self.orientation_combo.currentText(),
            top_cm=self.top_spin.value(),
            bottom_cm=self.bottom_spin.value(),
            left_cm=self.left_spin.value(),
            right_cm=self.right_spin.value(),
        )

    def _margin_spin(self, value: float) -> QDoubleSpinBox:
        spin = QDoubleSpinBox()
        spin.setRange(0.5, 6.0)
        spin.setDecimals(2)
        spin.setSingleStep(0.25)
        spin.setValue(value)
        return spin


class HeaderFooterDialog(QDialog):
    def __init__(self, header: str, footer: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Header & Footer")
        self.setModal(True)
        self.setMinimumWidth(430)

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.header_edit = QLineEdit(header)
        self.footer_edit = QLineEdit(footer)
        form.addRow("Header", self.header_edit)
        form.addRow("Footer", self.footer_edit)
        layout.addLayout(form)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        ok_button = QPushButton("OK")
        cancel_button = QPushButton("Batal")
        buttons.addWidget(ok_button)
        buttons.addWidget(cancel_button)
        layout.addLayout(buttons)
        ok_button.clicked.connect(self.accept)
        cancel_button.clicked.connect(self.reject)

    def values(self) -> tuple[str, str]:
        return self.header_edit.text().strip(), self.footer_edit.text().strip()


class FindSidebar(QFrame):
    find_next_requested = Signal(str, bool)
    find_previous_requested = Signal(str, bool)
    replace_requested = Signal(str, str, bool)
    replace_all_requested = Signal(str, str, bool)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("taskPane")
        self.setMinimumWidth(250)
        self.setMaximumWidth(310)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        title_row = QHBoxLayout()
        title = QLabel("Find")
        title.setObjectName("paneTitle")
        close_button = QPushButton("X")
        close_button.setFixedWidth(30)
        close_button.clicked.connect(self.hide)
        title_row.addWidget(title)
        title_row.addStretch(1)
        title_row.addWidget(close_button)
        layout.addLayout(title_row)

        self.find_edit = QLineEdit()
        self.find_edit.setPlaceholderText("Cari teks")
        self.replace_edit = QLineEdit()
        self.replace_edit.setPlaceholderText("Ganti dengan")
        self.case_check = QCheckBox("Case sensitive")
        self.result_label = QLabel("0 hasil")
        self.result_label.setObjectName("paneHint")

        layout.addWidget(self.find_edit)
        layout.addWidget(self.replace_edit)
        layout.addWidget(self.case_check)

        nav_row = QHBoxLayout()
        previous_button = QPushButton("Prev")
        next_button = QPushButton("Next")
        nav_row.addWidget(previous_button)
        nav_row.addWidget(next_button)
        layout.addLayout(nav_row)

        replace_row = QHBoxLayout()
        replace_button = QPushButton("Replace")
        replace_all_button = QPushButton("All")
        replace_row.addWidget(replace_button)
        replace_row.addWidget(replace_all_button)
        layout.addLayout(replace_row)
        layout.addWidget(self.result_label)
        layout.addStretch(1)

        self.find_edit.returnPressed.connect(self._find_next)
        self.find_edit.textChanged.connect(lambda: self.result_label.setText("Tekan Next untuk mencari"))
        next_button.clicked.connect(self._find_next)
        previous_button.clicked.connect(self._find_previous)
        replace_button.clicked.connect(self._replace)
        replace_all_button.clicked.connect(self._replace_all)

    def search_term(self) -> str:
        return self.find_edit.text()

    def set_result_count(self, count: int) -> None:
        self.result_label.setText(f"{count} hasil")

    def _find_next(self) -> None:
        if self.find_edit.text():
            self.find_next_requested.emit(self.find_edit.text(), self.case_check.isChecked())

    def _find_previous(self) -> None:
        if self.find_edit.text():
            self.find_previous_requested.emit(self.find_edit.text(), self.case_check.isChecked())

    def _replace(self) -> None:
        if self.find_edit.text():
            self.replace_requested.emit(self.find_edit.text(), self.replace_edit.text(), self.case_check.isChecked())

    def _replace_all(self) -> None:
        if self.find_edit.text():
            self.replace_all_requested.emit(self.find_edit.text(), self.replace_edit.text(), self.case_check.isChecked())


class NavigationPane(QFrame):
    heading_selected = Signal(int)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("taskPane")
        self.setMinimumWidth(230)
        self.setMaximumWidth(285)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        title_row = QHBoxLayout()
        title = QLabel("Navigation")
        title.setObjectName("paneTitle")
        close_button = QPushButton("X")
        close_button.setFixedWidth(30)
        close_button.clicked.connect(self.hide)
        title_row.addWidget(title)
        title_row.addStretch(1)
        title_row.addWidget(close_button)
        layout.addLayout(title_row)

        self.list_widget = QListWidget()
        self.list_widget.itemActivated.connect(self._emit_heading)
        self.list_widget.itemClicked.connect(self._emit_heading)
        layout.addWidget(self.list_widget, 1)

    def set_headings(self, headings: list[tuple[str, int]]) -> None:
        self.list_widget.clear()
        for text, position in headings:
            item = QListWidgetItem(text)
            item.setData(Qt.ItemDataRole.UserRole, position)
            self.list_widget.addItem(item)

    def _emit_heading(self, item: QListWidgetItem) -> None:
        self.heading_selected.emit(int(item.data(Qt.ItemDataRole.UserRole)))


class AksaraMainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.current_file: Path | None = None
        self._updating_format = False
        self._find_dialog: FindReplaceDialog | None = None
        self._zoom_percent = 100
        self.page_settings = PageSettings()
        self._copied_char_format: QTextCharFormat | None = None
        self._copied_block_format: QTextBlockFormat | None = None
        self.recent_documents: list[str] = self._load_state().get("recent_documents", [])
        self.autosave_enabled = True
        self.batik_animation_enabled = True
        self.dark_mode_enabled = False
        self.spellcheck_enabled = True
        self.header_text = ""
        self.footer_text = ""
        self.watermark_text = ""
        self.page_background = LIGHT_PAGE_COLOR
        self.custom_dictionary = set(self._load_state().get("custom_dictionary", []))

        self.setWindowTitle("Aksara")
        if LOGO_PATH.exists():
            self.setWindowIcon(QIcon(str(LOGO_PATH)))
        self.resize(1240, 820)
        self.setMinimumSize(920, 620)
        self.setStyleSheet(APP_STYLE)

        self._build_central_area()
        self._create_actions()
        self._create_ribbon()
        self._create_statusbar()
        self._connect_editor()
        self._apply_default_document_format()
        self._apply_page_settings_to_document()
        self._update_page_setup_label()
        self.editor.document().setModified(False)
        self._update_document_title()
        self._update_counts()
        self._refresh_recent_documents()
        self._update_navigation_pane()
        self._update_spellcheck()
        apply_windows_title_bar_colors(self)

        self.autosave_timer = QTimer(self)
        self.autosave_timer.setInterval(120000)
        self.autosave_timer.timeout.connect(self._auto_save_tick)
        self.autosave_timer.start()

    def showEvent(self, event) -> None:  # noqa: N802 - Qt override
        super().showEvent(event)
        apply_windows_title_bar_colors(self)

    def _build_central_area(self) -> None:
        root = BatikWorkspace()
        root.setObjectName("workArea")
        root_layout = QVBoxLayout(root)
        root_layout.setContentsMargins(24, 16, 24, 18)
        root_layout.setSpacing(10)

        work_area = QWidget()
        work_area.setObjectName("workArea")
        work_layout = QVBoxLayout(work_area)
        work_layout.setContentsMargins(0, 0, 0, 0)
        work_layout.setSpacing(10)

        header = QHBoxLayout()
        header.setContentsMargins(2, 0, 2, 0)
        header.setSpacing(2)
        self.title_label = QLabel()
        self.title_label.setObjectName("documentTitle")
        self.path_label = QLabel()
        self.path_label.setObjectName("documentPath")
        header.addWidget(self.title_label)
        header.addStretch(1)
        header.addWidget(self.path_label)
        work_layout.addLayout(header)

        editor_frame = QFrame()
        editor_frame.setObjectName("editorFrame")
        editor_frame.setMinimumWidth(720)
        editor_frame.setMaximumWidth(920)
        editor_layout = QVBoxLayout(editor_frame)
        editor_layout.setContentsMargins(0, 0, 0, 0)
        editor_layout.setSpacing(0)

        self.editor = AksaraTextEdit()
        self.editor.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        editor_layout.addWidget(self.editor)
        self.scroll_indicator = ScrollProgressIndicator()

        page_row = QHBoxLayout()
        page_row.setContentsMargins(0, 8, 0, 0)
        page_row.addStretch(1)
        page_row.addWidget(editor_frame, 1)
        page_row.addWidget(self.scroll_indicator)
        page_row.addStretch(1)
        work_layout.addLayout(page_row, 1)

        self.navigation_pane = NavigationPane()
        self.navigation_pane.hide()
        self.navigation_pane.heading_selected.connect(self._jump_to_position)

        self.find_sidebar = FindSidebar()
        self.find_sidebar.hide()
        self.find_sidebar.find_next_requested.connect(self.find_text)
        self.find_sidebar.find_previous_requested.connect(self.find_previous_text)
        self.find_sidebar.replace_requested.connect(self.replace_text)
        self.find_sidebar.replace_all_requested.connect(self.replace_all_text)

        body_layout = QHBoxLayout()
        body_layout.setContentsMargins(0, 0, 0, 0)
        body_layout.setSpacing(12)
        body_layout.addWidget(self.navigation_pane)
        body_layout.addWidget(work_area, 1)
        body_layout.addWidget(self.find_sidebar)

        root_layout.addLayout(body_layout, 1)
        self.setCentralWidget(root)

    def _create_actions(self) -> None:
        self.new_action = self._action(
            "Baru",
            "Ctrl+N",
            self.new_document,
            make_icon("new"),
            "Buat dokumen baru",
        )
        self.open_action = self._action(
            "Buka",
            "Ctrl+O",
            self.open_document,
            make_icon("open"),
            "Buka dokumen",
        )
        self.save_action = self._action(
            "Simpan",
            "Ctrl+S",
            self.save_document,
            make_icon("save"),
            "Simpan dokumen",
        )
        self.save_as_action = self._action(
            "Simpan Sebagai",
            "Ctrl+Shift+S",
            self.save_document_as,
            make_icon("save-as"),
            "Simpan dengan nama baru",
        )
        self.export_pdf_action = self._action(
            "PDF",
            "Ctrl+E",
            self.export_pdf,
            make_icon("pdf"),
            "Export ke PDF",
        )
        self.print_action = self._action(
            "Cetak",
            "Ctrl+P",
            self.print_document,
            make_icon("print"),
            "Cetak dokumen",
        )
        self.preview_action = self._action(
            "Pratinjau",
            "Ctrl+Shift+P",
            self.preview_print,
            make_icon("preview"),
            "Print preview",
        )

        self.undo_action = self._action(
            "Undo",
            QKeySequence.StandardKey.Undo,
            self.editor.undo,
            make_icon("undo"),
            "Undo",
        )
        self.redo_action = self._action(
            "Redo",
            QKeySequence.StandardKey.Redo,
            self.editor.redo,
            make_icon("redo"),
            "Redo",
        )
        self.cut_action = self._action("Cut", "Ctrl+X", self.editor.cut, make_icon("cut"), "Cut")
        self.copy_action = self._action("Copy", "Ctrl+C", self.editor.copy, make_icon("copy"), "Copy")
        self.paste_action = self._action("Paste", "Ctrl+V", self.editor.paste, make_icon("paste"), "Paste")
        self.paste_plain_action = self._action(
            "Paste Text", "Ctrl+Shift+V", self.paste_plain_text, make_icon("paste-text"), "Paste plain text"
        )
        self.format_painter_action = self._action(
            "Format Painter", "Ctrl+Shift+F", self.copy_format, make_icon("format-painter"), "Salin format"
        )
        self.select_all_action = self._action("Select All", "Ctrl+A", self.editor.selectAll, make_icon("style"), "Pilih semua")
        self.find_action = self._action("Cari", "Ctrl+F", self.open_find_dialog, make_icon("find"), "Cari dan ganti")

        self.bold_action = self._action("Bold", "Ctrl+B", self.toggle_bold, make_icon("bold"), "Bold", True)
        self.italic_action = self._action("Italic", "Ctrl+I", self.toggle_italic, make_icon("italic"), "Italic", True)
        self.underline_action = self._action(
            "Underline", "Ctrl+U", self.toggle_underline, make_icon("underline"), "Underline", True
        )
        self.strike_action = self._action("Strike", "Ctrl+Shift+X", self.toggle_strike, make_icon("strike"), "Strike", True)
        self.text_color_action = self._action("Warna", "Ctrl+Shift+C", self.pick_text_color, make_icon("text-color"), "Warna teks")
        self.highlight_action = self._action(
            "Sorot", "Ctrl+Shift+H", self.pick_highlight_color, make_icon("highlight"), "Warna sorot"
        )

        self.alignment_group = QActionGroup(self)
        self.align_left_action = self._action("Kiri", "Ctrl+L", self.align_left, make_icon("align-left"), "Rata kiri", True)
        self.align_center_action = self._action("Tengah", "Ctrl+Shift+E", self.align_center, make_icon("align-center"), "Rata tengah", True)
        self.align_right_action = self._action("Kanan", "Ctrl+R", self.align_right, make_icon("align-right"), "Rata kanan", True)
        self.align_justify_action = self._action(
            "Justify", "Ctrl+J", self.align_justify, make_icon("align-justify"), "Rata kanan kiri", True
        )
        for action in (
            self.align_left_action,
            self.align_center_action,
            self.align_right_action,
            self.align_justify_action,
        ):
            self.alignment_group.addAction(action)

        self.bullet_action = self._action("Bullet", "Ctrl+Shift+8", self.make_bullet_list, make_icon("bullet"), "Bullet list")
        self.number_action = self._action("Numbered", "Ctrl+Shift+7", self.make_numbered_list, make_icon("number"), "Numbered list")
        self.outdent_action = self._action("Outdent", "Ctrl+[", self.outdent_block, make_icon("outdent"), "Outdent")
        self.indent_action = self._action("Indent", "Ctrl+]", self.indent_block, make_icon("indent"), "Indent")

        self.insert_image_action = self._action("Gambar", "Ctrl+Shift+I", self.insert_image, make_icon("image"), "Insert gambar")
        self.insert_table_action = self._action("Tabel", "Ctrl+T", self.insert_table, make_icon("table"), "Insert tabel")
        self.insert_date_action = self._action("Tanggal", "Ctrl+D", self.insert_datetime, make_icon("date"), "Insert tanggal dan jam")
        self.page_setup_action = self._action(
            "Page Setup", "Ctrl+Shift+M", self.open_page_setup, make_icon("page-setup"), "Atur ukuran halaman, orientasi, dan margin"
        )
        self.export_html_action = self._action("HTML", "", self.export_html, make_icon("html"), "Export HTML")
        self.export_markdown_action = self._action("Markdown", "", self.export_markdown, make_icon("md"), "Export Markdown")
        self.header_footer_action = self._action("Header/Footer", "", self.open_header_footer, make_icon("hf"), "Atur header dan footer")
        self.watermark_action = self._action("Watermark", "", self.set_watermark, make_icon("wm"), "Atur watermark")
        self.page_color_action = self._action("Page Color", "", self.pick_page_color, make_icon("pc"), "Warna halaman")
        self.stats_action = self._action("Word Count", "", self.show_word_count_detail, make_icon("wc"), "Statistik dokumen")
        self.toggle_navigation_action = self._action(
            "Navigation", "Ctrl+Shift+N", self.toggle_navigation_pane, make_icon("nav"), "Tampilkan navigation pane", True
        )
        self.toggle_dark_mode_action = self._action(
            "Dark Brown", "", self.toggle_dark_mode, make_icon("dk"), "Mode coklat gelap", True
        )
        self.toggle_batik_action = self._action(
            "Batik Motion", "", self.toggle_batik_animation, make_icon("bt"), "Hidupkan/matikan animasi batik", True
        )
        self.toggle_batik_action.setChecked(True)
        self.toggle_spellcheck_action = self._action(
            "Spellcheck", "", self.toggle_spellcheck, make_icon("sp"), "Spellcheck Bahasa Indonesia", True
        )
        self.toggle_spellcheck_action.setChecked(True)
        self.toggle_autosave_action = self._action(
            "Auto Save", "", self.toggle_autosave, make_icon("as"), "Auto save dokumen", True
        )
        self.toggle_autosave_action.setChecked(True)
        self.suggest_spelling_action = self._action("Suggest", "", self.show_spelling_suggestions, make_icon("sg"), "Saran ejaan")
        self.add_row_action = self._action("Add Row", "", self.add_table_row, make_icon("tr"), "Tambah baris tabel")
        self.add_column_action = self._action("Add Column", "", self.add_table_column, make_icon("tc"), "Tambah kolom tabel")
        self.delete_row_action = self._action("Del Row", "", self.delete_table_row, make_icon("dr"), "Hapus baris tabel")
        self.delete_column_action = self._action("Del Column", "", self.delete_table_column, make_icon("dc"), "Hapus kolom tabel")
        self.merge_cells_action = self._action("Merge", "", self.merge_table_cells, make_icon("mg"), "Merge cell tabel")
        self.table_style_action = self._action("Table Style", "", self.style_current_table, make_icon("ts"), "Style tabel")

        self.undo_action.setEnabled(False)
        self.redo_action.setEnabled(False)
        self.cut_action.setEnabled(False)
        self.copy_action.setEnabled(False)

    def _create_ribbon(self) -> None:
        shell = QWidget()
        shell.setObjectName("ribbonShell")
        shell_layout = QVBoxLayout(shell)
        shell_layout.setContentsMargins(0, 0, 0, 0)
        shell_layout.setSpacing(0)

        title_bar = BatikTitleBar()
        title_bar.setObjectName("wordTitleBar")
        title_layout = QHBoxLayout(title_bar)
        title_layout.setContentsMargins(10, 4, 12, 4)
        title_layout.setSpacing(8)

        logo_label = QLabel()
        logo = QPixmap(str(LOGO_PATH))
        if not logo.isNull():
            logo_label.setPixmap(
                logo.scaled(24, 24, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            )
        title_layout.addWidget(logo_label)

        app_title = QLabel("Aksara")
        app_title.setObjectName("appTitle")
        title_layout.addWidget(app_title)
        title_layout.addStretch(1)

        self.ribbon_doc_label = QLabel()
        self.ribbon_doc_label.setObjectName("ribbonDocumentTitle")
        title_layout.addWidget(self.ribbon_doc_label)
        shell_layout.addWidget(title_bar)

        tabs = QTabWidget()
        tabs.setObjectName("ribbonTabs")
        tabs.setDocumentMode(True)
        tabs.setTabPosition(QTabWidget.TabPosition.North)
        tabs.addTab(self._build_file_tab(), "File")
        tabs.addTab(self._build_home_tab(), "Home")
        tabs.addTab(self._build_insert_tab(), "Insert")
        tabs.addTab(self._build_layout_tab(), "Layout")
        tabs.addTab(self._build_review_tab(), "Review")
        tabs.addTab(self._build_view_tab(), "View")
        tabs.setCurrentIndex(1)
        shell_layout.addWidget(tabs)

        self.setMenuWidget(shell)

    def _build_file_tab(self) -> QWidget:
        page, row = self._ribbon_page()
        document_group, document_row = self._ribbon_group("Document")
        for action in (
            self.new_action,
            self.open_action,
            self.save_action,
            self.save_as_action,
            self.export_pdf_action,
            self.export_html_action,
            self.export_markdown_action,
            self.print_action,
            self.preview_action,
            self.toggle_autosave_action,
        ):
            document_row.addWidget(self._ribbon_button(action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(document_group)

        template_group, template_row = self._ribbon_group("Templates")
        template_controls = QVBoxLayout()
        template_controls.setContentsMargins(0, 0, 0, 0)
        self.template_box = QComboBox()
        self.template_box.setFixedWidth(165)
        self.template_box.addItem("Pilih template")
        self.template_box.addItems(TEMPLATES.keys())
        self.template_box.activated.connect(self.apply_template)
        template_controls.addWidget(self.template_box)
        template_row.addLayout(template_controls)
        row.addWidget(template_group)

        recent_group, recent_row = self._ribbon_group("Recent")
        self.recent_layout = QVBoxLayout()
        self.recent_layout.setContentsMargins(0, 0, 0, 0)
        self.recent_layout.setSpacing(2)
        recent_row.addLayout(self.recent_layout)
        row.addWidget(recent_group)

        row.addStretch(1)
        return page

    def _build_home_tab(self) -> QWidget:
        page, row = self._ribbon_page()

        clipboard_group, clipboard_row = self._ribbon_group("Clipboard")
        for action in (
            self.paste_action,
            self.paste_plain_action,
            self.cut_action,
            self.copy_action,
            self.format_painter_action,
            self.select_all_action,
        ):
            clipboard_row.addWidget(self._ribbon_button(action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(clipboard_group)

        font_group, font_row = self._ribbon_group("Font")
        font_controls = QVBoxLayout()
        font_controls.setContentsMargins(0, 0, 0, 0)
        font_controls.setSpacing(5)

        font_line = QHBoxLayout()
        font_line.setSpacing(5)
        self.font_box = QFontComboBox()
        self.font_box.setMaximumWidth(190)
        self.font_box.setCurrentFont(QFont(DEFAULT_FONT_FAMILY))
        self.font_box.currentFontChanged.connect(self.set_font_family)
        font_line.addWidget(self.font_box)

        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.setFixedWidth(62)
        self.size_box.addItems(["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "36", "48", "64", "72"])
        self.size_box.setCurrentText(str(DEFAULT_FONT_SIZE))
        self.size_box.currentTextChanged.connect(self.set_font_size)
        font_line.addWidget(self.size_box)
        font_controls.addLayout(font_line)

        format_line = QHBoxLayout()
        format_line.setSpacing(2)
        for action in (
            self.bold_action,
            self.italic_action,
            self.underline_action,
            self.strike_action,
            self.text_color_action,
            self.highlight_action,
        ):
            format_line.addWidget(self._ribbon_button(action))
        font_controls.addLayout(format_line)
        font_row.addLayout(font_controls)
        row.addWidget(font_group)

        paragraph_group, paragraph_row = self._ribbon_group("Paragraph")
        paragraph_controls = QVBoxLayout()
        paragraph_controls.setContentsMargins(0, 0, 0, 0)
        paragraph_controls.setSpacing(5)

        align_line = QHBoxLayout()
        align_line.setSpacing(2)
        for action in (
            self.align_left_action,
            self.align_center_action,
            self.align_right_action,
            self.align_justify_action,
        ):
            align_line.addWidget(self._ribbon_button(action))
        paragraph_controls.addLayout(align_line)

        list_line = QHBoxLayout()
        list_line.setSpacing(2)
        for action in (self.bullet_action, self.number_action, self.outdent_action, self.indent_action):
            list_line.addWidget(self._ribbon_button(action))
        self.line_spacing_box = QComboBox()
        self.line_spacing_box.setFixedWidth(78)
        self.line_spacing_box.addItems(["1.0x", "1.15x", "1.5x", "2.0x"])
        self.line_spacing_box.setCurrentText("1.15x")
        self.line_spacing_box.currentTextChanged.connect(self.set_line_spacing)
        list_line.addWidget(self.line_spacing_box)
        paragraph_controls.addLayout(list_line)
        paragraph_row.addLayout(paragraph_controls)
        row.addWidget(paragraph_group)

        styles_group, styles_row = self._ribbon_group("Styles")
        styles_controls = QVBoxLayout()
        styles_controls.setContentsMargins(0, 0, 0, 0)
        styles_controls.setSpacing(5)
        self.style_box = QComboBox()
        self.style_box.setFixedWidth(170)
        self.style_box.addItems(["Normal", "Title", "Subtitle", "Heading 1", "Heading 2", "Quote"])
        self.style_box.activated.connect(self.apply_selected_style)
        styles_controls.addWidget(self.style_box)
        styles_controls.addWidget(self._ribbon_button(self.format_painter_action))
        styles_row.addLayout(styles_controls)
        row.addWidget(styles_group)

        editing_group, editing_row = self._ribbon_group("Editing")
        for action in (self.undo_action, self.redo_action, self.find_action):
            editing_row.addWidget(self._ribbon_button(action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(editing_group)

        row.addStretch(1)
        return page

    def _build_insert_tab(self) -> QWidget:
        page, row = self._ribbon_page()
        insert_group, insert_row = self._ribbon_group("Insert")
        for action in (
            self.insert_image_action,
            self.insert_table_action,
            self.insert_date_action,
            self.header_footer_action,
        ):
            insert_row.addWidget(self._ribbon_button(action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(insert_group)

        table_group, table_row = self._ribbon_group("Table Tools")
        for action in (
            self.add_row_action,
            self.add_column_action,
            self.delete_row_action,
            self.delete_column_action,
            self.merge_cells_action,
            self.table_style_action,
        ):
            table_row.addWidget(self._ribbon_button(action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(table_group)

        row.addStretch(1)
        return page

    def _build_layout_tab(self) -> QWidget:
        page, row = self._ribbon_page()
        setup_group, setup_row = self._ribbon_group("Page Setup")
        setup_row.addWidget(self._ribbon_button(self.page_setup_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        setup_row.addWidget(self._ribbon_button(self.watermark_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        setup_row.addWidget(self._ribbon_button(self.page_color_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        self.page_info_label = QLabel()
        self.page_info_label.setObjectName("ribbonGroupTitle")
        setup_row.addWidget(self.page_info_label)
        row.addWidget(setup_group)
        row.addStretch(1)
        return page

    def _build_review_tab(self) -> QWidget:
        page, row = self._ribbon_page()
        review_group, review_row = self._ribbon_group("Proofing")
        for action in (
            self.find_action,
            self.stats_action,
            self.toggle_spellcheck_action,
            self.suggest_spelling_action,
        ):
            review_row.addWidget(self._ribbon_button(action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(review_group)
        row.addStretch(1)
        return page

    def _build_view_tab(self) -> QWidget:
        page, row = self._ribbon_page()
        panes_group, panes_row = self._ribbon_group("Panes")
        panes_row.addWidget(self._ribbon_button(self.toggle_navigation_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        panes_row.addWidget(self._ribbon_button(self.find_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(panes_group)

        theme_group, theme_row = self._ribbon_group("Theme")
        theme_row.addWidget(self._ribbon_button(self.toggle_dark_mode_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        theme_row.addWidget(self._ribbon_button(self.toggle_batik_action, Qt.ToolButtonStyle.ToolButtonTextUnderIcon))
        row.addWidget(theme_group)

        zoom_group, zoom_row = self._ribbon_group("Zoom")
        self.zoom_preset_box = QComboBox()
        self.zoom_preset_box.setFixedWidth(130)
        self.zoom_preset_box.addItems(["Page Width", "100%", "125%", "150%"])
        self.zoom_preset_box.activated.connect(self.apply_zoom_preset)
        zoom_row.addWidget(self.zoom_preset_box)
        row.addWidget(zoom_group)

        row.addStretch(1)
        return page

    def _ribbon_page(self) -> tuple[QWidget, QHBoxLayout]:
        page = BatikRibbonPage()
        page.setObjectName("ribbonPage")
        row = QHBoxLayout(page)
        row.setContentsMargins(8, 7, 8, 7)
        row.setSpacing(0)
        return page, row

    def _ribbon_group(self, title: str) -> tuple[QFrame, QHBoxLayout]:
        frame = QFrame()
        frame.setObjectName("ribbonGroup")
        outer = QVBoxLayout(frame)
        outer.setContentsMargins(8, 3, 8, 3)
        outer.setSpacing(3)

        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(4)
        outer.addLayout(row, 1)

        label = QLabel(title)
        label.setObjectName("ribbonGroupTitle")
        label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        outer.addWidget(label)
        return frame, row

    def _ribbon_button(self, action: QAction, style: Qt.ToolButtonStyle = Qt.ToolButtonStyle.ToolButtonIconOnly) -> QToolButton:
        button = QToolButton()
        button.setDefaultAction(action)
        button.setAutoRaise(False)
        button.setToolButtonStyle(style)
        button.setIconSize(QSize(22, 22))
        button.setFixedHeight(48 if style == Qt.ToolButtonStyle.ToolButtonTextUnderIcon else 26)
        return button

    def _create_statusbar(self) -> None:
        status = QStatusBar()
        self.setStatusBar(status)

        self.position_label = QLabel("Baris 1, Kolom 1")
        self.word_count_label = QLabel("Kata: 0 | Karakter: 0")
        self.scroll_label = QLabel("Scroll: 0%")
        self.zoom_label = QLabel("100%")

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal)
        self.zoom_slider.setRange(70, 180)
        self.zoom_slider.setSingleStep(10)
        self.zoom_slider.setPageStep(10)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(130)
        self.zoom_slider.valueChanged.connect(self.set_zoom)
        self.status_zoom_preset = QComboBox()
        self.status_zoom_preset.addItems(["Page Width", "100%", "125%", "150%"])
        self.status_zoom_preset.setFixedWidth(105)
        self.status_zoom_preset.activated.connect(self.apply_zoom_preset)

        status.showMessage("Siap")
        status.addPermanentWidget(self.position_label)
        status.addPermanentWidget(self.word_count_label)
        status.addPermanentWidget(self.scroll_label)
        status.addPermanentWidget(QLabel("Zoom"))
        status.addPermanentWidget(self.status_zoom_preset)
        status.addPermanentWidget(self.zoom_slider)
        status.addPermanentWidget(self.zoom_label)

    def _connect_editor(self) -> None:
        doc = self.editor.document()
        self.editor.textChanged.connect(self._handle_text_changed)
        self.editor.cursorPositionChanged.connect(self._update_cursor_state)
        self.editor.currentCharFormatChanged.connect(self._update_format_controls)
        doc.modificationChanged.connect(self._handle_modification_changed)
        self.editor.undoAvailable.connect(self.undo_action.setEnabled)
        self.editor.redoAvailable.connect(self.redo_action.setEnabled)
        self.editor.copyAvailable.connect(self.cut_action.setEnabled)
        self.editor.copyAvailable.connect(self.copy_action.setEnabled)
        scroll_bar = self.editor.verticalScrollBar()
        scroll_bar.valueChanged.connect(self._update_scroll_progress)
        scroll_bar.rangeChanged.connect(lambda minimum, maximum: self._update_scroll_progress())
        self._update_scroll_progress()

    def _action(
        self,
        text: str,
        shortcut: str | QKeySequence.StandardKey,
        slot,
        icon: QIcon | None = None,
        tooltip: str | None = None,
        checkable: bool = False,
    ) -> QAction:
        action = QAction(icon or QIcon(), text, self)
        action.setCheckable(checkable)
        action.setToolTip(tooltip or text)
        action.setStatusTip(tooltip or text)
        if shortcut:
            action.setShortcut(shortcut)
        action.triggered.connect(slot)
        return action

    def _load_state(self) -> dict:
        try:
            return json.loads(STATE_PATH.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return {}

    def _save_state(self) -> None:
        state = {
            "recent_documents": self.recent_documents[:8],
            "custom_dictionary": sorted(self.custom_dictionary),
        }
        try:
            STATE_PATH.parent.mkdir(parents=True, exist_ok=True)
            STATE_PATH.write_text(json.dumps(state, indent=2), encoding="utf-8")
        except OSError:
            pass

    def _add_recent_document(self, path: Path) -> None:
        resolved = str(path.resolve())
        self.recent_documents = [item for item in self.recent_documents if item != resolved]
        self.recent_documents.insert(0, resolved)
        self.recent_documents = self.recent_documents[:8]
        self._save_state()
        self._refresh_recent_documents()

    def _refresh_recent_documents(self) -> None:
        if not hasattr(self, "recent_layout"):
            return
        while self.recent_layout.count():
            item = self.recent_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

        existing = [Path(path) for path in self.recent_documents if Path(path).exists()]
        if not existing:
            label = QLabel("Belum ada")
            label.setObjectName("ribbonGroupTitle")
            self.recent_layout.addWidget(label)
            return

        for path in existing[:5]:
            button = QPushButton(path.stem[:22])
            button.setToolTip(str(path))
            button.clicked.connect(lambda checked=False, p=path: self.open_recent_document(p))
            self.recent_layout.addWidget(button)

    def open_recent_document(self, path: Path) -> None:
        if not self._maybe_save_changes():
            return
        self.open_file(path)

    def new_document(self) -> None:
        if not self._maybe_save_changes():
            return
        self.editor.clear()
        self.current_file = None
        self._apply_default_document_format()
        self._apply_page_settings_to_document()
        self.editor.document().setModified(False)
        self._update_document_title()
        self._update_navigation_pane()
        self._update_spellcheck()
        self.statusBar().showMessage("Dokumen baru dibuat", 3000)

    def apply_template(self, index: int) -> None:
        if index <= 0:
            return
        template_name = self.template_box.itemText(index)
        text = TEMPLATES.get(template_name)
        if not text:
            return
        if self.editor.document().isModified() and self.editor.toPlainText().strip():
            result = QMessageBox.question(
                self,
                "Gunakan Template",
                "Template akan mengganti isi dokumen saat ini.",
                QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel,
            )
            if result != QMessageBox.StandardButton.Ok:
                self.template_box.setCurrentIndex(0)
                return
        self.editor.setPlainText(text)
        self.current_file = None
        self._apply_default_document_format()
        self.editor.document().setModified(True)
        self._update_document_title()
        self.template_box.setCurrentIndex(0)
        self.statusBar().showMessage(f"Template diterapkan: {template_name}", 3000)

    def open_document(self) -> None:
        if not self._maybe_save_changes():
            return
        file_name, _ = QFileDialog.getOpenFileName(
            self,
            "Buka Dokumen",
            str(ROOT_DIR),
            "Word Document (*.docx);;Plain Text (*.txt);;Semua File (*.*)",
        )
        if file_name:
            self.open_file(file_name)

    def open_file(self, file_path: str | Path) -> bool:
        path = Path(file_path)
        try:
            if path.suffix.lower() == ".txt":
                text = path.read_text(encoding="utf-8-sig")
                self.editor.setPlainText(text)
            else:
                load_docx_into_editor(path, self.editor, DOCX_CACHE_DIR)
            self.current_file = path
            self.editor.document().setModified(False)
            self._update_document_title()
            self._update_counts()
            self._add_recent_document(path)
            self._update_navigation_pane()
            self._update_spellcheck()
            self.statusBar().showMessage(f"Dibuka: {path.name}", 4000)
            return True
        except DocxDependencyError as exc:
            self._show_error("Dependency DOCX belum tersedia", str(exc))
            return False
        except OSError as exc:
            self._show_error("Gagal membuka dokumen", str(exc))
            return False
        except Exception as exc:
            self._show_error("Gagal membuka dokumen", str(exc))
            return False

    def save_document(self) -> bool:
        if self.current_file is None:
            return self.save_document_as()
        return self._save_to_path(self.current_file)

    def save_document_as(self) -> bool:
        file_name, selected_filter = QFileDialog.getSaveFileName(
            self,
            "Simpan Dokumen",
            str(self.current_file or ROOT_DIR / "dokumen.docx"),
            "Word Document (*.docx);;Plain Text (*.txt)",
        )
        if not file_name:
            return False

        path = Path(file_name)
        if path.suffix == "":
            if selected_filter.startswith("Plain"):
                path = path.with_suffix(".txt")
            else:
                path = path.with_suffix(".docx")
        return self._save_to_path(path)

    def _save_to_path(self, path: Path) -> bool:
        try:
            path = self._write_document_file(path)
            self.current_file = path
            self.editor.document().setModified(False)
            self._update_document_title()
            self._update_counts()
            self._add_recent_document(path)
            self.statusBar().showMessage(f"Disimpan: {path.name}", 4000)
            return True
        except DocxDependencyError as exc:
            self._show_error("Dependency DOCX belum tersedia", str(exc))
            return False
        except OSError as exc:
            self._show_error("Gagal menyimpan dokumen", str(exc))
            return False
        except Exception as exc:
            self._show_error("Gagal menyimpan dokumen", str(exc))
            return False

    def _write_document_file(self, path: Path) -> Path:
        if path.suffix.lower() == ".txt":
            path.write_text(self.editor.toPlainText(), encoding="utf-8")
            return path

        if path.suffix.lower() != ".docx":
            path = path.with_suffix(".docx")
        save_editor_to_docx(
            path,
            self.editor,
            self.page_settings.as_dict(),
            header_text=self.header_text,
            footer_text=self.footer_text,
            watermark_text=self.watermark_text,
        )
        return path

    def _auto_save_tick(self) -> None:
        if not self.autosave_enabled or not self.editor.document().isModified():
            return
        try:
            if self.current_file:
                self._write_document_file(self.current_file)
                self.editor.document().setModified(False)
                self.statusBar().showMessage("Autosaved", 2500)
            else:
                AUTOSAVE_DIR.mkdir(parents=True, exist_ok=True)
                autosave_path = AUTOSAVE_DIR / "dokumen-autosave.docx"
                self._write_document_file(autosave_path)
                self.statusBar().showMessage(f"Autosave dibuat: {autosave_path.name}", 3000)
        except Exception as exc:
            self.statusBar().showMessage(f"Autosave gagal: {exc}", 4000)

    def export_pdf(self) -> None:
        file_name, _ = QFileDialog.getSaveFileName(
            self,
            "Export PDF",
            str((self.current_file or ROOT_DIR / "dokumen").with_suffix(".pdf")),
            "PDF (*.pdf)",
        )
        if not file_name:
            return

        path = Path(file_name)
        if path.suffix.lower() != ".pdf":
            path = path.with_suffix(".pdf")

        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self._configure_printer_page(printer)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(str(path))
        self.editor.document().print_(printer)
        self.statusBar().showMessage(f"PDF dibuat: {path.name}", 5000)

    def export_html(self) -> None:
        file_name, _ = QFileDialog.getSaveFileName(
            self,
            "Export HTML",
            str((self.current_file or ROOT_DIR / "dokumen").with_suffix(".html")),
            "HTML (*.html)",
        )
        if not file_name:
            return
        path = Path(file_name)
        if path.suffix.lower() != ".html":
            path = path.with_suffix(".html")
        body = self.editor.document().toHtml()
        watermark = f"\n<!-- Watermark: {escape(self.watermark_text)} -->" if self.watermark_text else ""
        path.write_text(body + watermark, encoding="utf-8")
        self.statusBar().showMessage(f"HTML dibuat: {path.name}", 4000)

    def export_markdown(self) -> None:
        file_name, _ = QFileDialog.getSaveFileName(
            self,
            "Export Markdown",
            str((self.current_file or ROOT_DIR / "dokumen").with_suffix(".md")),
            "Markdown (*.md)",
        )
        if not file_name:
            return
        path = Path(file_name)
        if path.suffix.lower() != ".md":
            path = path.with_suffix(".md")

        if hasattr(self.editor.document(), "toMarkdown"):
            markdown = self.editor.document().toMarkdown()
        else:
            markdown = self.editor.toPlainText()
        path.write_text(markdown, encoding="utf-8")
        self.statusBar().showMessage(f"Markdown dibuat: {path.name}", 4000)

    def print_document(self) -> None:
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self._configure_printer_page(printer)
        dialog = QPrintDialog(printer, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.editor.print_(printer)

    def preview_print(self) -> None:
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self._configure_printer_page(printer)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(self.editor.print_)
        preview.exec()

    def toggle_bold(self, checked: bool) -> None:
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Bold if checked else QFont.Weight.Normal)
        self._merge_char_format(fmt)

    def toggle_italic(self, checked: bool) -> None:
        fmt = QTextCharFormat()
        fmt.setFontItalic(checked)
        self._merge_char_format(fmt)

    def toggle_underline(self, checked: bool) -> None:
        fmt = QTextCharFormat()
        fmt.setFontUnderline(checked)
        self._merge_char_format(fmt)

    def toggle_strike(self, checked: bool) -> None:
        fmt = QTextCharFormat()
        fmt.setFontStrikeOut(checked)
        self._merge_char_format(fmt)

    def set_font_family(self, font: QFont) -> None:
        if self._updating_format:
            return
        fmt = QTextCharFormat()
        if hasattr(fmt, "setFontFamilies"):
            fmt.setFontFamilies([font.family()])
        else:
            fmt.setFontFamily(font.family())
        self._merge_char_format(fmt)

    def set_font_size(self, size_text: str) -> None:
        if self._updating_format:
            return
        try:
            size = float(size_text)
        except ValueError:
            return
        if size <= 0:
            return
        fmt = QTextCharFormat()
        fmt.setFontPointSize(size)
        self._merge_char_format(fmt)

    def set_line_spacing(self, spacing_text: str) -> None:
        if self._updating_format:
            return
        try:
            spacing = float(spacing_text.replace("x", ""))
        except ValueError:
            return

        cursor = self.editor.textCursor()
        block_fmt = QTextBlockFormat()
        block_fmt.setLineHeight(int(spacing * 100), QTextBlockFormat.LineHeightTypes.ProportionalHeight)
        cursor.mergeBlockFormat(block_fmt)
        self.editor.setTextCursor(cursor)

    def pick_text_color(self) -> None:
        color = QColorDialog.getColor(QColor("#2c1a10"), self, "Warna Teks")
        if color.isValid():
            fmt = QTextCharFormat()
            fmt.setForeground(color)
            self._merge_char_format(fmt)

    def pick_highlight_color(self) -> None:
        color = QColorDialog.getColor(QColor("#f2d78a"), self, "Warna Sorot")
        if color.isValid():
            fmt = QTextCharFormat()
            fmt.setBackground(color)
            self._merge_char_format(fmt)

    def align_left(self) -> None:
        self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft)

    def align_center(self) -> None:
        self.editor.setAlignment(Qt.AlignmentFlag.AlignHCenter)

    def align_right(self) -> None:
        self.editor.setAlignment(Qt.AlignmentFlag.AlignRight)

    def align_justify(self) -> None:
        self.editor.setAlignment(Qt.AlignmentFlag.AlignJustify)

    def make_bullet_list(self) -> None:
        self._make_list(QTextListFormat.Style.ListDisc)

    def make_numbered_list(self) -> None:
        self._make_list(QTextListFormat.Style.ListDecimal)

    def indent_block(self) -> None:
        cursor = self.editor.textCursor()
        block_fmt = cursor.blockFormat()
        block_fmt.setIndent(block_fmt.indent() + 1)
        cursor.mergeBlockFormat(block_fmt)
        self.editor.setTextCursor(cursor)

    def outdent_block(self) -> None:
        cursor = self.editor.textCursor()
        block_fmt = cursor.blockFormat()
        block_fmt.setIndent(max(0, block_fmt.indent() - 1))
        cursor.mergeBlockFormat(block_fmt)
        self.editor.setTextCursor(cursor)

    def insert_image(self) -> None:
        file_name, _ = QFileDialog.getOpenFileName(
            self,
            "Insert Gambar",
            str(ROOT_DIR),
            "Images (*.png *.jpg *.jpeg *.bmp *.gif *.webp);;Semua File (*.*)",
        )
        if not file_name:
            return

        image_format = QTextImageFormat()
        image_format.setName(file_name)
        image_format.setQuality(100)
        self.editor.textCursor().insertImage(image_format)

    def insert_table(self) -> None:
        rows, ok = QInputDialog.getInt(self, "Insert Tabel", "Jumlah baris", 3, 1, 100)
        if not ok:
            return
        columns, ok = QInputDialog.getInt(self, "Insert Tabel", "Jumlah kolom", 3, 1, 20)
        if not ok:
            return

        table_format = QTextTableFormat()
        table_format.setBorder(0.8)
        table_format.setBorderBrush(QColor("#8b5a2b"))
        table_format.setCellPadding(8)
        table_format.setCellSpacing(0)
        table_format.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
        table_format.setColumnWidthConstraints(
            [QTextLength(QTextLength.Type.PercentageLength, 100 / columns) for _ in range(columns)]
        )
        self.editor.textCursor().insertTable(rows, columns, table_format)

    def _current_table(self) -> QTextTable | None:
        table = self.editor.textCursor().currentTable()
        if table is None:
            self.statusBar().showMessage("Kursor belum berada di dalam tabel", 3000)
        return table

    def add_table_row(self) -> None:
        table = self._current_table()
        if table is None:
            return
        cell = table.cellAt(self.editor.textCursor())
        table.insertRows(cell.row() + 1, 1)

    def add_table_column(self) -> None:
        table = self._current_table()
        if table is None:
            return
        cell = table.cellAt(self.editor.textCursor())
        table.insertColumns(cell.column() + 1, 1)

    def delete_table_row(self) -> None:
        table = self._current_table()
        if table is None or table.rows() <= 1:
            return
        cell = table.cellAt(self.editor.textCursor())
        table.removeRows(cell.row(), 1)

    def delete_table_column(self) -> None:
        table = self._current_table()
        if table is None or table.columns() <= 1:
            return
        cell = table.cellAt(self.editor.textCursor())
        table.removeColumns(cell.column(), 1)

    def merge_table_cells(self) -> None:
        table = self._current_table()
        if table is None:
            return
        cell = table.cellAt(self.editor.textCursor())
        if cell.column() + 1 < table.columns():
            table.mergeCells(cell.row(), cell.column(), 1, 2)
            self.statusBar().showMessage("Cell digabung", 2500)
        else:
            self.statusBar().showMessage("Tidak ada cell di kanan untuk digabung", 3000)

    def style_current_table(self) -> None:
        table = self._current_table()
        if table is None:
            return
        table_format = table.format()
        table_format.setBorder(1.2)
        table_format.setBorderBrush(QColor("#704225"))
        table_format.setCellPadding(10)
        table_format.setCellSpacing(0)
        table_format.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
        table.setFormat(table_format)
        self.statusBar().showMessage("Style tabel diterapkan", 2500)

    def insert_datetime(self) -> None:
        stamp = QDateTime.currentDateTime().toString("dd MMM yyyy HH:mm")
        self.editor.textCursor().insertText(stamp)

    def paste_plain_text(self) -> None:
        text = QApplication.clipboard().text()
        if text:
            self.editor.textCursor().insertText(text)
            self.statusBar().showMessage("Plain text ditempel", 2500)

    def copy_format(self) -> None:
        cursor = self.editor.textCursor()
        if self._copied_char_format is not None and cursor.hasSelection():
            cursor.mergeCharFormat(self._copied_char_format)
            cursor.mergeBlockFormat(self._copied_block_format)
            self.editor.mergeCurrentCharFormat(self._copied_char_format)
            self.statusBar().showMessage("Format diterapkan", 2500)
            return

        self._copied_char_format = QTextCharFormat(cursor.charFormat())
        self._copied_block_format = QTextBlockFormat(cursor.blockFormat())
        self.statusBar().showMessage("Format disalin. Pilih teks lalu klik Format Painter lagi.", 4500)

    def apply_selected_style(self, index: int | None = None) -> None:
        style_name = self.style_box.currentText()
        cursor = self.editor.textCursor()
        cursor.beginEditBlock()

        char_format = QTextCharFormat()
        block_format = QTextBlockFormat()
        if hasattr(char_format, "setFontFamilies"):
            char_format.setFontFamilies([DEFAULT_FONT_FAMILY])
        else:
            char_format.setFontFamily(DEFAULT_FONT_FAMILY)
        char_format.setForeground(QColor("#24160d"))
        block_format.setAlignment(Qt.AlignmentFlag.AlignLeft)
        block_format.setTopMargin(0)
        block_format.setBottomMargin(8)
        block_format.setTextIndent(0)
        block_format.setIndent(0)

        if style_name == "Title":
            char_format.setFontPointSize(24)
            char_format.setFontWeight(QFont.Weight.Bold)
            block_format.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            block_format.setBottomMargin(14)
        elif style_name == "Subtitle":
            char_format.setFontPointSize(14)
            char_format.setFontItalic(True)
            char_format.setForeground(QColor("#6f3f21"))
            block_format.setAlignment(Qt.AlignmentFlag.AlignHCenter)
            block_format.setBottomMargin(12)
        elif style_name == "Heading 1":
            char_format.setFontPointSize(18)
            char_format.setFontWeight(QFont.Weight.Bold)
            char_format.setForeground(QColor("#5a341f"))
            block_format.setTopMargin(12)
            block_format.setBottomMargin(8)
        elif style_name == "Heading 2":
            char_format.setFontPointSize(15)
            char_format.setFontWeight(QFont.Weight.Bold)
            char_format.setForeground(QColor("#704225"))
            block_format.setTopMargin(10)
            block_format.setBottomMargin(6)
        elif style_name == "Quote":
            char_format.setFontPointSize(DEFAULT_FONT_SIZE)
            char_format.setFontItalic(True)
            char_format.setForeground(QColor("#6f513a"))
            block_format.setLeftMargin(32)
            block_format.setRightMargin(22)
            block_format.setTopMargin(8)
            block_format.setBottomMargin(8)
        else:
            char_format.setFontPointSize(DEFAULT_FONT_SIZE)
            char_format.setFontWeight(QFont.Weight.Normal)
            char_format.setFontItalic(False)
            char_format.setFontUnderline(False)
            char_format.setFontStrikeOut(False)

        cursor.mergeBlockFormat(block_format)
        if cursor.hasSelection():
            cursor.mergeCharFormat(char_format)
        else:
            self.editor.mergeCurrentCharFormat(char_format)
        cursor.endEditBlock()
        self.editor.setTextCursor(cursor)
        self._update_format_controls(self.editor.currentCharFormat())
        self.statusBar().showMessage(f"Style diterapkan: {style_name}", 2500)

    def open_page_setup(self) -> None:
        dialog = PageSetupDialog(self.page_settings, self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        self.page_settings = dialog.selected_settings()
        self._apply_page_settings_to_document()
        self._update_page_setup_label()
        self.editor.document().setModified(True)
        self.statusBar().showMessage("Page setup diperbarui", 3000)

    def open_header_footer(self) -> None:
        dialog = HeaderFooterDialog(self.header_text, self.footer_text, self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        self.header_text, self.footer_text = dialog.values()
        self.editor.document().setModified(True)
        self.statusBar().showMessage("Header/footer diperbarui", 3000)

    def set_watermark(self) -> None:
        text, ok = QInputDialog.getText(self, "Watermark", "Teks watermark", text=self.watermark_text or "DRAFT")
        if not ok:
            return
        self.watermark_text = text.strip()
        self.editor.set_watermark(self.watermark_text)
        self.editor.document().setModified(True)
        self.statusBar().showMessage("Watermark diperbarui", 3000)

    def pick_page_color(self) -> None:
        color = QColorDialog.getColor(QColor(self.page_background), self, "Warna Halaman")
        if not color.isValid():
            return
        self.page_background = color.name()
        self.editor.set_page_color(color)
        self.editor.document().setModified(True)
        self.statusBar().showMessage("Warna halaman diperbarui", 3000)

    def show_word_count_detail(self) -> None:
        text = self.editor.toPlainText()
        words = re.findall(r"\S+", text)
        chars = len(text)
        chars_no_spaces = len(re.sub(r"\s+", "", text))
        paragraphs = sum(1 for block in text.splitlines() if block.strip())
        estimated_pages = max(1, round(max(1, len(words)) / 350))
        reading_minutes = max(1, round(max(1, len(words)) / 200))
        QMessageBox.information(
            self,
            "Word Count",
            "\n".join(
                [
                    f"Kata: {len(words)}",
                    f"Karakter: {chars}",
                    f"Karakter tanpa spasi: {chars_no_spaces}",
                    f"Paragraf: {paragraphs}",
                    f"Perkiraan halaman: {estimated_pages}",
                    f"Perkiraan waktu baca: {reading_minutes} menit",
                ]
            ),
        )

    def toggle_navigation_pane(self, checked: bool) -> None:
        self.navigation_pane.setVisible(checked)
        if checked:
            self._update_navigation_pane()

    def toggle_autosave(self, checked: bool) -> None:
        self.autosave_enabled = checked
        if checked:
            self.autosave_timer.start()
            self.statusBar().showMessage("Auto Save aktif", 2500)
        else:
            self.autosave_timer.stop()
            self.statusBar().showMessage("Auto Save nonaktif", 2500)

    def toggle_batik_animation(self, checked: bool) -> None:
        self.batik_animation_enabled = checked
        for widget in [self.centralWidget(), *self.findChildren(BatikTitleBar), *self.findChildren(BatikRibbonPage)]:
            if hasattr(widget, "set_batik_animation_enabled"):
                widget.set_batik_animation_enabled(checked)
        self.statusBar().showMessage("Animasi batik aktif" if checked else "Animasi batik nonaktif", 2500)

    def toggle_dark_mode(self, checked: bool) -> None:
        self.dark_mode_enabled = checked
        self.setStyleSheet(APP_STYLE + (DARK_MODE_STYLE if checked else ""))
        for widget in [
            self.centralWidget(),
            self.scroll_indicator,
            *self.findChildren(BatikTitleBar),
            *self.findChildren(BatikRibbonPage),
        ]:
            if hasattr(widget, "set_dark_mode"):
                widget.set_dark_mode(checked)
        apply_windows_title_bar_colors(self)
        self.statusBar().showMessage("Dark brown mode aktif" if checked else "Dark brown mode nonaktif", 2500)

    def toggle_spellcheck(self, checked: bool) -> None:
        self.spellcheck_enabled = checked
        self._update_spellcheck()
        self.statusBar().showMessage("Spellcheck aktif" if checked else "Spellcheck nonaktif", 2500)

    def show_spelling_suggestions(self) -> None:
        word = self._current_word()
        if not word:
            self.statusBar().showMessage("Tidak ada kata di kursor", 2500)
            return
        suggestions = difflib.get_close_matches(word.lower(), sorted(INDONESIAN_WORDS | self.custom_dictionary), n=5)
        if suggestions:
            QMessageBox.information(self, "Saran Ejaan", f"{word}: " + ", ".join(suggestions))
        else:
            result = QMessageBox.question(
                self,
                "Saran Ejaan",
                f"Tidak ada saran untuk '{word}'. Tambahkan ke kamus?",
                QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
            )
            if result == QMessageBox.StandardButton.Ok:
                self.custom_dictionary.add(word.lower())
                self._save_state()
                self._update_spellcheck()

    def open_find_dialog(self) -> None:
        self.find_sidebar.show()
        self.find_sidebar.raise_()
        selected = self.editor.textCursor().selectedText()
        if selected:
            self.find_sidebar.find_edit.setText(selected)
        self.find_sidebar.find_edit.setFocus()

    def find_text(self, term: str, case_sensitive: bool = False) -> bool:
        flags = QTextDocument.FindFlag.FindCaseSensitively if case_sensitive else QTextDocument.FindFlag(0)
        self._update_find_result_count(term, case_sensitive)
        if self.editor.find(term, flags):
            return True

        cursor = self.editor.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        self.editor.setTextCursor(cursor)
        if self.editor.find(term, flags):
            return True

        self.statusBar().showMessage(f"Tidak ditemukan: {term}", 3500)
        return False

    def find_previous_text(self, term: str, case_sensitive: bool = False) -> bool:
        flags = QTextDocument.FindFlag.FindBackward
        if case_sensitive:
            flags |= QTextDocument.FindFlag.FindCaseSensitively
        self._update_find_result_count(term, case_sensitive)
        if self.editor.find(term, flags):
            return True
        cursor = self.editor.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.End)
        self.editor.setTextCursor(cursor)
        if self.editor.find(term, flags):
            return True
        self.statusBar().showMessage(f"Tidak ditemukan: {term}", 3500)
        return False

    def replace_text(self, term: str, replacement: str, case_sensitive: bool = False) -> None:
        cursor = self.editor.textCursor()
        selected = cursor.selectedText()
        matches = selected == term if case_sensitive else selected.lower() == term.lower()
        if not matches and not self.find_text(term, case_sensitive):
            return
        self.editor.textCursor().insertText(replacement)

    def replace_all_text(self, term: str, replacement: str, case_sensitive: bool = False) -> None:
        flags = QTextDocument.FindFlag.FindCaseSensitively if case_sensitive else QTextDocument.FindFlag(0)
        edit_cursor = QTextCursor(self.editor.document())
        edit_cursor.beginEditBlock()
        cursor = self.editor.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        self.editor.setTextCursor(cursor)

        count = 0
        while self.editor.find(term, flags):
            self.editor.textCursor().insertText(replacement)
            count += 1

        edit_cursor.endEditBlock()
        self._update_find_result_count(term, case_sensitive)
        self.statusBar().showMessage(f"{count} penggantian", 3500)

    def _update_find_result_count(self, term: str, case_sensitive: bool) -> None:
        if not hasattr(self, "find_sidebar") or not term:
            return
        text = self.editor.toPlainText()
        if case_sensitive:
            count = text.count(term)
        else:
            count = text.lower().count(term.lower())
        self.find_sidebar.set_result_count(count)

    def set_zoom(self, value: int) -> None:
        step_delta = (value - self._zoom_percent) // 10
        if step_delta:
            self.editor.zoomIn(step_delta)
        self._zoom_percent = value
        self.zoom_label.setText(f"{value}%")

    def apply_zoom_preset(self, index: int) -> None:
        sender = self.sender()
        preset = sender.currentText() if isinstance(sender, QComboBox) else "100%"
        if preset == "Page Width":
            viewport_width = max(1, self.editor.viewport().width())
            target = max(70, min(180, int(viewport_width / 8.2)))
        else:
            target = int(preset.rstrip("%"))
        self.zoom_slider.setValue(target)
        if hasattr(self, "zoom_preset_box") and self.zoom_preset_box.currentText() != preset:
            self.zoom_preset_box.setCurrentText(preset)
        if hasattr(self, "status_zoom_preset") and self.status_zoom_preset.currentText() != preset:
            self.status_zoom_preset.setCurrentText(preset)

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt override
        if self._maybe_save_changes():
            event.accept()
        else:
            event.ignore()

    def _maybe_save_changes(self) -> bool:
        if not self.editor.document().isModified():
            return True

        result = QMessageBox.question(
            self,
            "Simpan Perubahan",
            "Dokumen memiliki perubahan yang belum disimpan.",
            QMessageBox.StandardButton.Save
            | QMessageBox.StandardButton.Discard
            | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Save,
        )
        if result == QMessageBox.StandardButton.Save:
            return self.save_document()
        if result == QMessageBox.StandardButton.Discard:
            return True
        return False

    def _merge_char_format(self, fmt: QTextCharFormat) -> None:
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            self.editor.mergeCurrentCharFormat(fmt)
            return
        cursor.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)

    def _make_list(self, style: QTextListFormat.Style) -> None:
        cursor = self.editor.textCursor()
        cursor.beginEditBlock()
        list_format = QTextListFormat()
        list_format.setStyle(style)
        list_format.setIndent(max(1, cursor.blockFormat().indent() + 1))
        cursor.createList(list_format)
        cursor.endEditBlock()

    def _handle_text_changed(self) -> None:
        self._update_counts()
        self._update_navigation_pane()
        self._update_spellcheck()

    def _handle_modification_changed(self, modified: bool) -> None:
        self._update_document_title()
        self._update_counts()
        if modified:
            self.statusBar().showMessage("Perubahan belum disimpan", 2500)

    def _update_cursor_state(self) -> None:
        self._update_counts()
        self._update_alignment_controls()

    def _update_counts(self) -> None:
        text = self.editor.toPlainText()
        words = len(re.findall(r"\S+", text))
        chars = len(text)
        cursor = self.editor.textCursor()
        line = cursor.blockNumber() + 1
        column = cursor.positionInBlock() + 1

        self.position_label.setText(f"Baris {line}, Kolom {column}")
        self.word_count_label.setText(f"Kata: {words} | Karakter: {chars}")
        self._update_scroll_progress()

    def _update_scroll_progress(self) -> None:
        if not hasattr(self, "editor") or not hasattr(self, "scroll_indicator"):
            return
        scroll_bar = self.editor.verticalScrollBar()
        maximum = scroll_bar.maximum()
        progress = 0.0 if maximum <= 0 else scroll_bar.value() / maximum
        self.scroll_indicator.set_scroll_progress(progress)
        if hasattr(self, "scroll_label"):
            self.scroll_label.setText(f"Scroll: {round(progress * 100)}%")

    def _update_document_title(self) -> None:
        file_name = self.current_file.name if self.current_file else "Dokumen Baru"
        modified = self.editor.document().isModified()
        marker = "*" if modified else ""
        self.setWindowTitle(f"{marker}{file_name} - Aksara")
        self.title_label.setText(f"{marker}{file_name}")
        if hasattr(self, "ribbon_doc_label"):
            self.ribbon_doc_label.setText(f"{marker}{file_name}")
        if self.current_file:
            self.path_label.setText(str(self.current_file))
        else:
            self.path_label.setText("Belum disimpan")

    def _update_format_controls(self, fmt: QTextCharFormat) -> None:
        self._updating_format = True
        try:
            font = fmt.font()
            if font.family():
                self.font_box.setCurrentFont(font)
            if font.pointSizeF() > 0:
                self.size_box.setCurrentText(str(int(font.pointSizeF())))

            self.bold_action.setChecked(fmt.fontWeight() >= QFont.Weight.Bold)
            self.italic_action.setChecked(fmt.fontItalic())
            self.underline_action.setChecked(fmt.fontUnderline())
            self.strike_action.setChecked(fmt.fontStrikeOut())
            self._update_alignment_controls()
        finally:
            self._updating_format = False

    def _update_alignment_controls(self) -> None:
        alignment = self.editor.alignment()
        self.align_center_action.setChecked(bool(alignment & Qt.AlignmentFlag.AlignHCenter))
        self.align_right_action.setChecked(bool(alignment & Qt.AlignmentFlag.AlignRight))
        self.align_justify_action.setChecked(bool(alignment & Qt.AlignmentFlag.AlignJustify))
        left = not (
            alignment
            & (
                Qt.AlignmentFlag.AlignHCenter
                | Qt.AlignmentFlag.AlignRight
                | Qt.AlignmentFlag.AlignJustify
            )
        )
        self.align_left_action.setChecked(bool(left))

    def _apply_default_document_format(self) -> None:
        default_font = QFont(DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE)
        self.editor.document().setDefaultFont(default_font)
        self.editor.setFont(default_font)

        char_format = QTextCharFormat()
        if hasattr(char_format, "setFontFamilies"):
            char_format.setFontFamilies([DEFAULT_FONT_FAMILY])
        else:
            char_format.setFontFamily(DEFAULT_FONT_FAMILY)
        char_format.setFontPointSize(DEFAULT_FONT_SIZE)
        self.editor.setCurrentCharFormat(char_format)

        if hasattr(self, "font_box"):
            self._updating_format = True
            try:
                self.font_box.setCurrentFont(default_font)
                self.size_box.setCurrentText(str(DEFAULT_FONT_SIZE))
            finally:
                self._updating_format = False

    def _apply_page_settings_to_document(self) -> None:
        width_mm, height_mm = self.page_settings.paper_size()
        width_pt = width_mm * 72 / 25.4
        height_pt = height_mm * 72 / 25.4
        self.editor.document().setPageSize(QSizeF(width_pt, height_pt))

    def _update_page_setup_label(self) -> None:
        if not hasattr(self, "page_info_label"):
            return
        self.page_info_label.setText(
            f"{self.page_settings.paper}\n"
            f"{self.page_settings.orientation}\n"
            f"Margin {self.page_settings.left_cm:g}/{self.page_settings.top_cm:g} cm"
        )

    def _configure_printer_page(self, printer: QPrinter) -> None:
        paper_id = {
            "A4": QPageSize.PageSizeId.A4,
            "A5": QPageSize.PageSizeId.A5,
            "Letter": QPageSize.PageSizeId.Letter,
            "Legal": QPageSize.PageSizeId.Legal,
        }.get(self.page_settings.paper, QPageSize.PageSizeId.A4)

        orientation = (
            QPageLayout.Orientation.Landscape
            if self.page_settings.orientation == "Landscape"
            else QPageLayout.Orientation.Portrait
        )
        left_mm, top_mm, right_mm, bottom_mm = self.page_settings.margins_mm()

        printer.setPageSize(QPageSize(paper_id))
        printer.setPageOrientation(orientation)
        printer.setPageMargins(
            QMarginsF(left_mm, top_mm, right_mm, bottom_mm),
            QPageLayout.Unit.Millimeter,
        )

    def _update_navigation_pane(self) -> None:
        if not hasattr(self, "navigation_pane"):
            return
        headings: list[tuple[str, int]] = []
        block = self.editor.document().begin()
        while block.isValid():
            text = block.text().strip()
            if text and self._looks_like_heading(block, text):
                headings.append((text[:70], block.position()))
            block = block.next()
        self.navigation_pane.set_headings(headings)

    def _looks_like_heading(self, block, text: str) -> bool:
        if len(text) > 90:
            return False
        cursor = QTextCursor(block)
        fmt = cursor.charFormat()
        if fmt.fontPointSize() >= 14 or fmt.fontWeight() >= QFont.Weight.Bold:
            return True
        return text.isupper() or text.endswith(":")

    def _jump_to_position(self, position: int) -> None:
        cursor = self.editor.textCursor()
        cursor.setPosition(position)
        self.editor.setTextCursor(cursor)
        self.editor.setFocus()

    def _current_word(self) -> str:
        cursor = self.editor.textCursor()
        cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        return cursor.selectedText().strip()

    def _update_spellcheck(self) -> None:
        if not hasattr(self, "editor"):
            return
        if not self.spellcheck_enabled:
            self.editor.setExtraSelections([])
            return

        text = self.editor.toPlainText()
        dictionary = INDONESIAN_WORDS | self.custom_dictionary
        selections = []
        underline = QTextCharFormat()
        underline.setUnderlineColor(QColor("#c62828"))
        underline.setUnderlineStyle(QTextCharFormat.UnderlineStyle.SpellCheckUnderline)

        for match in re.finditer(r"\b[^\W\d_]{4,}\b", text, flags=re.UNICODE):
            word = match.group(0)
            lower = word.lower()
            if lower in dictionary or word[:1].isupper():
                continue
            selection = QTextEdit.ExtraSelection()
            cursor = QTextCursor(self.editor.document())
            cursor.setPosition(match.start())
            cursor.setPosition(match.end(), QTextCursor.MoveMode.KeepAnchor)
            selection.cursor = cursor
            selection.format = underline
            selections.append(selection)
            if len(selections) >= 250:
                break
        self.editor.setExtraSelections(selections)

    def _show_error(self, title: str, message: str) -> None:
        QMessageBox.critical(self, title, message)


def main(argv: list[str] | None = None) -> int:
    app = QApplication(argv or sys.argv)
    app.setApplicationName("Aksara")
    app.setOrganizationName("Aksara")
    if LOGO_PATH.exists():
        app.setWindowIcon(QIcon(str(LOGO_PATH)))

    window = AksaraMainWindow()
    args = list(argv or sys.argv)
    if len(args) > 1:
        window.open_file(args[1])
    window.show()
    return app.exec()
