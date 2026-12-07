"""Write parsed HTML tables to Excel (.xlsx) with openpyxl."""

from __future__ import annotations

import io
import os
import re
import urllib.request
from pathlib import Path
from typing import IO, Iterable, Pattern, Sequence, Union

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .parser import Cell, Table, parse_tables

__all__ = [
    "HtmlToExcel",
    "html_to_excel",
    "read_tables",
    "load_html",
    "convert_value",
]

Source = Union[str, bytes, os.PathLike, IO[str], IO[bytes]]
Output = Union[str, os.PathLike, IO[bytes]]
Match = Union[str, Pattern[str], None]

_NUMBER = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$")
_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


# --------------------------------------------------------------------------
# Loading HTML
# --------------------------------------------------------------------------
def load_html(source: Source, encoding: str = "utf-8", timeout: float = 30) -> str:
    """Return HTML text from a string, bytes, file path, URL or open file.

    A ``str`` is treated as:

    * a URL if it starts with ``http://`` or ``https://``;
    * HTML markup if it contains ``<``;
    * otherwise a file path.
    """
    if hasattr(source, "read"):
        data = source.read()  # type: ignore[union-attr]
        return data.decode(encoding, errors="replace") if isinstance(data, bytes) else data
    if isinstance(source, bytes):
        return source.decode(encoding, errors="replace")
    if isinstance(source, os.PathLike):
        return Path(source).read_text(encoding=encoding, errors="replace")
    if not isinstance(source, str):
        raise TypeError(f"Unsupported source type: {type(source).__name__}")

    stripped = source.strip()
    if stripped.lower().startswith(("http://", "https://")) and not any(
        ch in stripped for ch in "<\n "
    ):
        req = urllib.request.Request(stripped, headers={"User-Agent": "html-sheets"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:  # noqa: S310
            charset = resp.headers.get_content_charset() or encoding
            return resp.read().decode(charset, errors="replace")
    if "<" in source:
        return source
    return Path(source).read_text(encoding=encoding, errors="replace")


# --------------------------------------------------------------------------
# Value conversion
# --------------------------------------------------------------------------
def convert_value(text: str) -> tuple[object, str | None]:
    """Turn cell text into a number where it is safe to.

    Returns ``(value, number_format)``. Handles ``1234``, ``-12.5``,
    ``1,234,567.89`` and percentages such as ``12.5%``. Text is left alone
    when converting would lose information: leading zeros (``007``, ZIP
    codes), more than 15 digits (IDs, phone numbers) or several lines.
    """
    s = text.strip()
    if not s or "\n" in s:
        return text, None

    percent = s.endswith("%")
    if percent:
        s = s[:-1].rstrip()
    if not _NUMBER.match(s):
        return text, None

    digits = s.lstrip("+-").replace(",", "")
    int_part, _, frac = digits.partition(".")
    if (len(int_part) > 1 and int_part.startswith("0")) or len(int_part) > 15:
        return text, None

    value: float | int = float(s.replace(",", "")) if frac else int(s.replace(",", ""))
    decimals = "." + "0" * len(frac) if frac else ""

    if percent:
        return value / 100, f"0{decimals}%"
    if "," in s:
        return value, f"#,##0{decimals}"
    return value, None


# --------------------------------------------------------------------------
# Table selection
# --------------------------------------------------------------------------
def _matches(table: Table, match: Match) -> bool:
    if match is None:
        return True
    texts = [table.caption or "", table.id or ""] + [c.text for row in table.rows for c in row]
    if isinstance(match, str):
        needle = match.casefold()
        return any(needle in t.casefold() for t in texts)
    return any(match.search(t) for t in texts)


def read_tables(
    source: Source,
    *,
    tables: int | Sequence[int] | None = None,
    match: Match = None,
    encoding: str = "utf-8",
) -> list[Table]:
    """Load ``source`` and return its tables.

    ``tables`` picks tables by position in the document (0-based, negative
    allowed). ``match`` keeps only tables whose caption, id or any cell
    contains the given text (case-insensitive) or matches the given regex.
    """
    found = parse_tables(load_html(source, encoding=encoding))
    if tables is not None:
        indexes = [tables] if isinstance(tables, int) else list(tables)
        try:
            found = [found[i] for i in indexes]
        except IndexError:
            raise IndexError(
                f"Table index out of range: {indexes} (document has {len(found)} tables)"
            ) from None
    return [t for t in found if _matches(t, match)]


# --------------------------------------------------------------------------
# Writing
# --------------------------------------------------------------------------
def _sheet_name(base: str, used: set[str]) -> str:
    name = _INVALID_SHEET_CHARS.sub(" ", base).strip().strip("'") or "Sheet"
    name = name[:31]
    candidate, n = name, 2
    while candidate.casefold() in used:
        suffix = f" ({n})"
        candidate = name[: 31 - len(suffix)] + suffix
        n += 1
    used.add(candidate.casefold())
    return candidate


def _layout(table: Table) -> tuple[list[tuple[int, int, Cell]], int]:
    """Place cells on a grid, honouring colspan/rowspan.

    Returns ``[(row, col, cell), ...]`` (0-based) and the number of grid rows.
    """
    occupied: set[tuple[int, int]] = set()
    placed: list[tuple[int, int, Cell]] = []
    n_rows = len(table.rows)
    for r, row in enumerate(table.rows):
        c = 0
        for cell in row:
            while (r, c) in occupied:
                c += 1
            placed.append((r, c, cell))
            for dr in range(cell.rowspan):
                for dc in range(cell.colspan):
                    occupied.add((r + dr, c + dc))
            n_rows = max(n_rows, r + cell.rowspan)
            c += cell.colspan
    return placed, n_rows


class HtmlToExcel:
    """Configurable HTML-table-to-Excel converter.

    Parameters
    ----------
    convert_numbers:
        Store numeric-looking text as numbers (see :func:`convert_value`).
    style_header:
        Bold, centred header rows; ``<th>`` cells elsewhere are bold.
    colors:
        Copy background and text colours from the HTML's inline ``style``
        attributes (``background-color``, ``background``, ``color``) on the
        cell, its row, its ``<thead>``/``<tbody>``/``<tfoot>`` or the table.
        No other colours are added.
    borders:
        Thin borders around every cell of the table.
    auto_width:
        Size each column to its content (capped at ``max_col_width``).
    freeze_header:
        Freeze the header rows so they stay visible while scrolling
        (ignored with ``single_sheet``).
    include_caption:
        Write the ``<caption>`` as a bold title row above the table.
    hyperlinks:
        Make a cell a clickable link when it contains an ``<a href>``.
    single_sheet:
        Put every table on one sheet, separated by ``gap_rows`` blank rows,
        instead of one sheet per table.
    """

    def __init__(
        self,
        *,
        convert_numbers: bool = True,
        style_header: bool = True,
        borders: bool = True,
        auto_width: bool = True,
        freeze_header: bool = True,
        include_caption: bool = False,
        hyperlinks: bool = True,
        single_sheet: bool = False,
        gap_rows: int = 2,
        max_col_width: int = 60,
        colors: bool = True,
    ) -> None:
        self.convert_numbers = convert_numbers
        self.style_header = style_header
        self.borders = borders
        self.auto_width = auto_width
        self.freeze_header = freeze_header
        self.include_caption = include_caption
        self.hyperlinks = hyperlinks
        self.single_sheet = single_sheet
        self.gap_rows = gap_rows
        self.max_col_width = max_col_width
        self.colors = colors
        side = Side(style="thin")
        self._border = Border(left=side, right=side, top=side, bottom=side)

    # -- public ---------------------------------------------------------------
    def to_workbook(
        self, tables: Iterable[Table], sheet_names: Sequence[str] | None = None
    ) -> Workbook:
        """Build an openpyxl ``Workbook`` from parsed tables."""
        tables = [t for t in tables if t.rows]
        if not tables:
            raise ValueError("No tables with rows to convert")

        wb = Workbook()
        ws = wb.active
        used: set[str] = set()

        if self.single_sheet:
            ws.title = _sheet_name(sheet_names[0] if sheet_names else "Tables", used)
            widths: dict[int, float] = {}
            row = 1
            for table in tables:
                row = self.write_table(ws, table, start_row=row, widths=widths) + self.gap_rows
            self._apply_widths(ws, widths)
            return wb

        for i, table in enumerate(tables):
            if i:
                ws = wb.create_sheet()
            if sheet_names and i < len(sheet_names):
                base = sheet_names[i]
            else:
                base = table.caption or table.id or f"Table {i + 1}"
            ws.title = _sheet_name(base, used)
            widths = {}
            self.write_table(ws, table, widths=widths, freeze=self.freeze_header)
            self._apply_widths(ws, widths)
        return wb

    def convert(
        self,
        source: Source,
        output: Output,
        *,
        tables: int | Sequence[int] | None = None,
        match: Match = None,
        sheet_names: Sequence[str] | None = None,
        encoding: str = "utf-8",
    ) -> Output:
        """Read HTML from ``source`` and save the tables to ``output``."""
        found = read_tables(source, tables=tables, match=match, encoding=encoding)
        if not found:
            raise ValueError("No matching <table> found in the HTML")
        wb = self.to_workbook(found, sheet_names=sheet_names)
        if isinstance(output, (str, os.PathLike)):
            output = Path(output)
            output.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output)
        return output

    def to_bytes(self, source: Source, **kwargs) -> bytes:
        """Like :meth:`convert`, but return the .xlsx file as bytes."""
        buf = io.BytesIO()
        self.convert(source, buf, **kwargs)
        return buf.getvalue()

    # -- writing one table ------------------------------------------------------
    def write_table(
        self,
        ws,
        table: Table,
        start_row: int = 1,
        start_col: int = 1,
        widths: dict[int, float] | None = None,
        freeze: bool = False,
    ) -> int:
        """Write ``table`` to worksheet ``ws``; return the next free row."""
        widths = widths if widths is not None else {}
        placed, n_rows = _layout(table)
        n_cols = max((c + cell.colspan for _, c, cell in placed), default=1)

        if self.include_caption and table.caption:
            title = ws.cell(row=start_row, column=start_col, value=table.caption)
            title.font = Font(bold=True, size=12)
            if n_cols > 1:
                ws.merge_cells(
                    start_row=start_row, start_column=start_col,
                    end_row=start_row, end_column=start_col + n_cols - 1,
                )
            start_row += 1

        for r, c, cell in placed:
            row, col = start_row + r, start_col + c
            in_header = r < table.header_rows
            xl = ws.cell(row=row, column=col)

            value, fmt = (cell.text, None)
            if self.convert_numbers and not in_header:
                value, fmt = convert_value(cell.text)
            xl.value = value if value != "" else None
            if fmt:
                xl.number_format = fmt

            link = (
                self.hyperlinks and cell.href and not cell.href.startswith(("#", "javascript:"))
            )
            if link:
                xl.hyperlink = cell.href
            bold = self.style_header and (in_header or cell.is_header)
            fg = cell.color if self.colors else None
            if bold or link or fg:
                xl.font = Font(bold=bold, color=fg, underline="single" if link else None)
            if self.colors and cell.bg_color:
                xl.fill = PatternFill("solid", start_color=cell.bg_color, end_color=cell.bg_color)

            merged = cell.rowspan > 1 or cell.colspan > 1
            xl.alignment = Alignment(
                wrap_text="\n" in cell.text,
                vertical="center" if merged or in_header else "top",
                horizontal="center" if in_header and self.style_header else None,
            )

            if merged:
                ws.merge_cells(
                    start_row=row, start_column=col,
                    end_row=row + cell.rowspan - 1, end_column=col + cell.colspan - 1,
                )

            if self.auto_width and cell.text:
                longest = max(len(line) for line in cell.text.split("\n"))
                per_col = longest / cell.colspan
                widths[col] = max(widths.get(col, 0), per_col)

        if self.borders:
            for rr in range(start_row, start_row + n_rows):
                for cc in range(start_col, start_col + n_cols):
                    ws.cell(row=rr, column=cc).border = self._border

        if freeze and table.header_rows:
            ws.freeze_panes = ws.cell(row=start_row + table.header_rows, column=start_col)

        return start_row + n_rows

    def _apply_widths(self, ws, widths: dict[int, float]) -> None:
        if not self.auto_width:
            return
        for col, width in widths.items():
            ws.column_dimensions[get_column_letter(col)].width = min(
                self.max_col_width, max(8, width + 2)
            )


# --------------------------------------------------------------------------
# One-call helper
# --------------------------------------------------------------------------
def html_to_excel(
    source: Source,
    output: Output,
    *,
    tables: int | Sequence[int] | None = None,
    match: Match = None,
    sheet_names: Sequence[str] | None = None,
    encoding: str = "utf-8",
    **options,
) -> Output:
    """Convert the tables in ``source`` to an Excel file at ``output``.

    ``source`` may be HTML text, a file path, a URL, bytes or an open file.
    ``output`` may be a path or a binary file object (e.g. ``io.BytesIO``).
    Extra keyword ``options`` are passed to :class:`HtmlToExcel`.

    >>> html_to_excel("<table><tr><th>A</th></tr><tr><td>1</td></tr></table>", "out.xlsx")
    PosixPath('out.xlsx')  # doctest: +SKIP
    """
    return HtmlToExcel(**options).convert(
        source, output, tables=tables, match=match, sheet_names=sheet_names, encoding=encoding
    )
