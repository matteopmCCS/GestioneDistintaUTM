"""Impaginazione in PDF delle colonne presenti nella distinta Excel."""

from functools import lru_cache, partial
from math import ceil
from pathlib import Path

from fpdf import FPDF
from openpyxl import load_workbook


LINE_HEIGHT = 3.6
MIN_COLUMN_WIDTH = 7.5
MAX_COLUMNS_PER_PAGE = 28
HEADER_PRIORITY_WIDTH = 32
BOTTOM_MARGIN = 10


def _pdf_text(value):
    if value is None:
        return ""
    # I font PDF standard usano WinAnsi. Conserva gli altri caratteri come escape.
    return str(value).expandtabs().encode("cp1252", "backslashreplace").decode("latin-1")


def _text_width(pdf, text):
    padding = 2 * pdf.c_margin + 0.2
    lines = text.replace("\r", "").split("\n")
    return max(map(pdf.get_string_width, lines)) + padding


def _column_widths(pdf, rows, page_width):
    headings, typical, widest = [], [], []
    measure = lru_cache(maxsize=8192)(partial(_text_width, pdf))
    for heading, *values in zip(*rows):
        heading_width = measure(heading)
        content_widths = sorted(measure(value) for value in values if value)
        headings.append(min(heading_width, HEADER_PRIORITY_WIDTH))
        if content_widths:
            # I valori isolati molto lunghi ricevono spazio dopo quelli abituali.
            percentile = ceil(0.9 * len(content_widths)) - 1
            typical.append(max(headings[-1], content_widths[percentile]))
            widest.append(max(heading_width, content_widths[-1]))
        else:
            typical.append(headings[-1])
            widest.append(heading_width)

    widths = [MIN_COLUMN_WIDTH] * len(headings)
    for target in (headings, typical, widest):
        remaining = max(0, page_width - sum(widths))
        gaps = [max(0, goal - width) for width, goal in zip(widths, target)]
        expansion = min(1, remaining / sum(gaps)) if any(gaps) else 0
        widths = [width + gap * expansion for width, gap in zip(widths, gaps)]
    return widths


def _wrap_row(wrap, row, widths):
    return [wrap(width, txt=text) for text, width in zip(row, widths)]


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
    wrap = lru_cache(maxsize=8192)(partial(pdf.multi_cell, h=LINE_HEIGHT, align="L", split_only=True))
    page_width = pdf.w - pdf.l_margin - pdf.r_margin
    # Suddivide le tabelle molto larghe senza ridurre la dimensione del testo.
    for left in range(0, column_count, MAX_COLUMNS_PER_PAGE):
        right = left + MAX_COLUMNS_PER_PAGE
        section = [header[left:right], *(row[left:right] for row in records)]
        widths = _column_widths(pdf, section, page_width)
        headings = _wrap_row(wrap, section[0], widths)
        _add_table_page(pdf, project, page_width, headings, widths)
        page_capacity = int((pdf.h - BOTTOM_MARGIN - pdf.get_y()) // LINE_HEIGHT)
        for row in section[1:]:
            wrapped = _wrap_row(wrap, row, widths)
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
