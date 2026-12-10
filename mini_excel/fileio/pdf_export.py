"""Exportation PDF, aperçu avant impression et impression PySide6 d'une feuille."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

from PySide6.QtCore import QMarginsF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPageLayout, QPainter, QPen
from PySide6.QtPrintSupport import QPrintDialog, QPrintPreviewDialog, QPrinter

from mini_excel.core.cell import FormulaError
from mini_excel.core.style import CellStyle
from mini_excel.core.workbook import col_index_to_letter
from mini_excel.core.worksheet import Worksheet


@dataclass(slots=True)
class PrintSettings:
    """Paramètres de mise en page pour l'export PDF et l'impression."""

    landscape: bool = False
    margin_top_mm: float = 12.0
    margin_bottom_mm: float = 12.0
    margin_left_mm: float = 12.0
    margin_right_mm: float = 12.0
    fit_to_page_width: bool = True
    show_gridlines: bool = True
    show_headers: bool = True


def configure_printer(printer: QPrinter, settings: PrintSettings) -> None:
    """Applique l'orientation et les marges à un objet QPrinter."""
    orientation = (
        QPageLayout.Orientation.Landscape
        if settings.landscape
        else QPageLayout.Orientation.Portrait
    )
    printer.setPageOrientation(orientation)
    printer.setPageMargins(
        QMarginsF(
            settings.margin_left_mm,
            settings.margin_top_mm,
            settings.margin_right_mm,
            settings.margin_bottom_mm,
        ),
        QPageLayout.Unit.Millimeter,
    )


def _paginate_spans(sizes: list[int], page_capacity: float, header_size: int) -> list[tuple[int, int]]:
    """Découpe des colonnes ou lignes en tranches tenant dans une page."""
    if not sizes:
        return [(0, -1)]
    pages: list[tuple[int, int]] = []
    start = 0
    acc = float(header_size)
    for idx, sz in enumerate(sizes):
        if idx > start and acc + sz > page_capacity:
            pages.append((start, idx - 1))
            start = idx
            acc = float(header_size) + sz
        else:
            acc += sz
    pages.append((start, len(sizes) - 1))
    return pages


def render_sheet_to_printer(
    sheet: Worksheet,
    printer: QPrinter,
    settings: PrintSettings | None = None,
) -> None:
    """Dessine une feuille sur le périphérique QPrinter (PDF, aperçu ou imprimante)."""
    opts = settings or PrintSettings()
    configure_printer(printer, opts)

    max_row, max_col = sheet.used_bounds()
    used_rows = max(max_row + 1, 1)
    used_cols = max(max_col + 1, 1)

    col_widths = [
        sheet.col_widths.get(c, Worksheet.DEFAULT_COL_WIDTH) for c in range(used_cols)
    ]
    row_heights = [
        sheet.row_heights.get(r, Worksheet.DEFAULT_ROW_HEIGHT) for r in range(used_rows)
    ]

    row_header_w = 40 if opts.show_headers else 0
    col_header_h = 24 if opts.show_headers else 0
    title_h = 26

    page_rect = printer.pageRect(QPrinter.Unit.DevicePixel)
    total_table_w = float(row_header_w + sum(col_widths))

    scale = 1.0
    if opts.fit_to_page_width and total_table_w > 0:
        if total_table_w > page_rect.width():
            scale = page_rect.width() / total_table_w

    avail_w = page_rect.width() / scale
    avail_h = (page_rect.height() - title_h * scale) / scale

    col_pages = (
        [(0, used_cols - 1)]
        if opts.fit_to_page_width
        else _paginate_spans(col_widths, avail_w, row_header_w)
    )
    row_pages = _paginate_spans(row_heights, avail_h, col_header_h)

    painter = QPainter(printer)
    if not painter.isActive():
        raise RuntimeError("Impossible d'initialiser le moteur de rendu d'impression.")

    try:
        first_page = True
        total_pages = len(row_pages) * len(col_pages)
        page_num = 0

        for r_start, r_end in row_pages:
            for c_start, c_end in col_pages:
                page_num += 1
                if not first_page:
                    printer.newPage()
                first_page = False

                painter.save()
                # Titre de page
                title_font = QFont("Sans Serif", 9)
                title_font.setBold(True)
                painter.setFont(title_font)
                painter.setPen(QColor("#334155"))
                painter.drawText(
                    QRectF(0, 0, page_rect.width(), title_h),
                    Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                    f"{sheet.name}  —  Page {page_num}/{total_pages}",
                )

                painter.translate(0, title_h)
                painter.scale(scale, scale)

                y_cursor = 0.0
                # En-têtes de colonnes
                if opts.show_headers:
                    x_cursor = float(row_header_w)
                    painter.setFont(title_font)
                    if row_header_w > 0:
                        corner = QRectF(0, 0, row_header_w, col_header_h)
                        painter.fillRect(corner, QColor("#f1f5f9"))
                        painter.setPen(QColor("#cbd5e1"))
                        painter.drawRect(corner)
                    for c in range(c_start, c_end + 1):
                        cw = col_widths[c]
                        hdr_rect = QRectF(x_cursor, 0, cw, col_header_h)
                        painter.fillRect(hdr_rect, QColor("#f1f5f9"))
                        painter.setPen(QColor("#cbd5e1"))
                        painter.drawRect(hdr_rect)
                        painter.setPen(QColor("#334155"))
                        painter.drawText(
                            hdr_rect,
                            Qt.AlignmentFlag.AlignCenter,
                            col_index_to_letter(c),
                        )
                        x_cursor += cw
                    y_cursor += col_header_h

                # Lignes de données
                for r in range(r_start, r_end + 1):
                    rh = row_heights[r]
                    x_cursor = 0.0
                    if opts.show_headers:
                        rh_rect = QRectF(0, y_cursor, row_header_w, rh)
                        painter.fillRect(rh_rect, QColor("#f1f5f9"))
                        painter.setPen(QColor("#cbd5e1"))
                        painter.drawRect(rh_rect)
                        painter.setFont(title_font)
                        painter.setPen(QColor("#334155"))
                        painter.drawText(rh_rect, Qt.AlignmentFlag.AlignCenter, str(r + 1))
                        x_cursor += row_header_w

                    for c in range(c_start, c_end + 1):
                        cw = col_widths[c]
                        cell_rect = QRectF(x_cursor, y_cursor, cw, rh)
                        cell = sheet.get_cell(r, c)
                        style = CellStyle.from_dict(cell.style if cell else None)

                        if style.bg_color:
                            painter.fillRect(cell_rect, QColor(style.bg_color))

                        if opts.show_gridlines:
                            painter.setPen(QPen(QColor("#e2e8f0"), 1))
                            painter.drawRect(cell_rect)

                        if cell is not None and not cell.is_empty():
                            font = QFont(style.font_family or "Sans Serif", style.font_size or 9)
                            font.setBold(style.bold)
                            font.setItalic(style.italic)
                            font.setUnderline(style.underline)
                            painter.setFont(font)

                            if isinstance(cell.value, FormulaError):
                                painter.setPen(QColor("#dc2626"))
                            elif style.text_color:
                                painter.setPen(QColor(style.text_color))
                            else:
                                painter.setPen(QColor("#0f172a"))

                            if style.h_align == "left":
                                h_flag = Qt.AlignmentFlag.AlignLeft
                            elif style.h_align == "center":
                                h_flag = Qt.AlignmentFlag.AlignHCenter
                            elif style.h_align == "right":
                                h_flag = Qt.AlignmentFlag.AlignRight
                            elif isinstance(cell.value, (bool, FormulaError)):
                                h_flag = Qt.AlignmentFlag.AlignHCenter
                            elif isinstance(cell.value, (int, float, date)):
                                h_flag = Qt.AlignmentFlag.AlignRight
                            else:
                                h_flag = Qt.AlignmentFlag.AlignLeft

                            if style.v_align == "top":
                                v_flag = Qt.AlignmentFlag.AlignTop
                            elif style.v_align == "bottom":
                                v_flag = Qt.AlignmentFlag.AlignBottom
                            else:
                                v_flag = Qt.AlignmentFlag.AlignVCenter

                            text_rect = cell_rect.adjusted(4, 1, -4, -1)
                            painter.drawText(text_rect, int(h_flag | v_flag), cell.display_text())

                        # Bordures personnalisées
                        for side_name, spec in style.borders.items():
                            width = 2 if spec.get("style") == "medium" else 1
                            pen_style = (
                                Qt.PenStyle.DashLine
                                if spec.get("style") == "dashed"
                                else Qt.PenStyle.SolidLine
                            )
                            painter.setPen(
                                QPen(QColor(spec.get("color", "#1e293b")), width, pen_style)
                            )
                            if side_name == "top":
                                painter.drawLine(cell_rect.topLeft(), cell_rect.topRight())
                            elif side_name == "bottom":
                                painter.drawLine(cell_rect.bottomLeft(), cell_rect.bottomRight())
                            elif side_name == "left":
                                painter.drawLine(cell_rect.topLeft(), cell_rect.bottomLeft())
                            elif side_name == "right":
                                painter.drawLine(cell_rect.topRight(), cell_rect.bottomRight())

                        x_cursor += cw
                    y_cursor += rh

                painter.restore()
    finally:
        painter.end()


def export_sheet_to_pdf(
    sheet: Worksheet,
    path: str | Path,
    settings: PrintSettings | None = None,
) -> Path:
    """Exporte une feuille au format PDF."""
    target = Path(path)
    if target.suffix.lower() != ".pdf":
        target = target.with_suffix(".pdf")
    target.parent.mkdir(parents=True, exist_ok=True)

    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(target))
    render_sheet_to_printer(sheet, printer, settings)
    return target


def preview_sheet_print(
    sheet: Worksheet,
    settings: PrintSettings,
    parent: Any = None,
) -> None:
    """Ouvre la boîte d'aperçu avant impression PySide6."""
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    configure_printer(printer, settings)
    preview = QPrintPreviewDialog(printer, parent)
    preview.setWindowTitle(f"Aperçu avant impression — {sheet.name}")
    preview.paintRequested.connect(
        lambda p: render_sheet_to_printer(sheet, p, settings)
    )
    preview.exec()


def print_sheet_dialog(
    sheet: Worksheet,
    settings: PrintSettings,
    parent: Any = None,
) -> bool:
    """Ouvre la boîte de dialogue d'impression système."""
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    configure_printer(printer, settings)
    dialog = QPrintDialog(printer, parent)
    dialog.setWindowTitle(f"Imprimer — {sheet.name}")
    if dialog.exec() == QPrintDialog.DialogCode.Accepted:
        render_sheet_to_printer(sheet, printer, settings)
        return True
    return False
