"""Impaginazione in PDF delle colonne presenti nella distinta Excel."""

from pathlib import Path

from fpdf import FPDF
from openpyxl import load_workbook


LINE_HEIGHT = 3.6
MIN_COLUMN_WIDTH = 14
MAX_CONTENT_WIDTH = 75
BOTTOM_MARGIN = 10


def _pdf_text(value):
    if value is None:
        return ""
    # I font PDF standard usano WinAnsi. Conserva gli altri caratteri come escape.
    return str(value).expandtabs().encode("cp1252", "backslashreplace").decode("latin-1")


def _column_widths(pdf, rows, page_width):
    content_widths = [
        min(MAX_CONTENT_WIDTH, max(map(pdf.get_string_width, column)) + 2 * pdf.c_margin)
        for column in zip(*rows)
    ]
    extra_width = page_width - MIN_COLUMN_WIDTH * len(content_widths)
    weights = [max(1, width - MIN_COLUMN_WIDTH) for width in content_widths]
    width_per_weight = extra_width / sum(weights)
    return [MIN_COLUMN_WIDTH + width_per_weight * weight for weight in weights]


def _wrap_row(pdf, row, widths):
    return [
        pdf.multi_cell(width, LINE_HEIGHT, text, align="L", split_only=True)
        for text, width in zip(row, widths)
    ]


def _draw_row(pdf, cells, widths, start, height):
    x, y = pdf.l_margin, pdf.get_y()
    for lines, width in zip(cells, widths):
        pdf.rect(x, y, width, height * LINE_HEIGHT)
        for line_index, text in enumerate(lines[start:start + height]):
            if text:
                pdf.set_xy(x, y + line_index * LINE_HEIGHT)
                pdf.cell(width, LINE_HEIGHT, text)
        x += width
    pdf.set_xy(pdf.l_margin, y + height * LINE_HEIGHT)


def _add_table_page(pdf, project, page_width, header, widths):
    pdf.add_page()
    pdf.cell(page_width, 7, f"Nome progetto: {project}", align="C")
    pdf.set_x(pdf.l_margin)
    pdf.cell(page_width, 7, str(pdf.page_no()), ln=1, align="R")
    _draw_row(pdf, header, widths, 0, max(map(len, header)))


def create_pdf(fname):
    path = Path(fname)
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        values = workbook.active.iter_rows(values_only=True)
        project_row = next(values, ())
        project = _pdf_text(project_row[5]) if len(project_row) > 5 else ""
        next(values, ())  # Metadati della distinta, sulla riga 2.
        header = next(values, ())
        records = [row for row in values if any(value is not None for value in row)]
    finally:
        workbook.close()

    column_count = max(
        (index for row in (header, *records) for index, value in enumerate(row, start=1)
         if value is not None),
        default=1,
    )
    header = tuple(map(_pdf_text, header[:column_count]))
    header += ("",) * (column_count - len(header))
    records = [tuple(map(_pdf_text, row[:column_count])) for row in records]

    pdf = FPDF(orientation="L", format="A3", unit="mm")
    pdf.set_auto_page_break(False)
    pdf.set_font("Helvetica", size=7)
    page_width = pdf.w - pdf.l_margin - pdf.r_margin
    # Suddivide le tabelle molto larghe senza ridurre la dimensione del testo.
    columns_per_page = int(page_width // MIN_COLUMN_WIDTH)

    for left in range(0, column_count, columns_per_page):
        right = left + columns_per_page
        section = [header[left:right], *(row[left:right] for row in records)]
        widths = _column_widths(pdf, section, page_width)
        headings = _wrap_row(pdf, section[0], widths)
        _add_table_page(pdf, project, page_width, headings, widths)
        page_capacity = int((pdf.h - BOTTOM_MARGIN - pdf.get_y()) // LINE_HEIGHT)
        for row in section[1:]:
            wrapped = _wrap_row(pdf, row, widths)
            total_lines = max(map(len, wrapped))
            line = 0
            while line < total_lines:
                available_lines = int((pdf.h - BOTTOM_MARGIN - pdf.get_y()) // LINE_HEIGHT)
                if available_lines < min(total_lines - line, page_capacity):
                    _add_table_page(pdf, project, page_width, headings, widths)
                    available_lines = page_capacity
                height = min(total_lines - line, max(1, available_lines))
                _draw_row(pdf, wrapped, widths, line, height)
                line += height

    pdf.output(str(path.with_suffix(".pdf")), "F")
