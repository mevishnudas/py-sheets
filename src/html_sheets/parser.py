"""Parse HTML tables into plain Python objects using only the standard library."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from html.parser import HTMLParser

from .styles import style_colors

__all__ = ["Cell", "Table", "parse_tables"]

_WS = re.compile(r"[ \t\r\n\f\v\u00a0]+")
_BLOCK_TAGS = {"p", "div", "li", "ul", "ol", "h1", "h2", "h3", "h4", "h5", "h6"}
_SKIP_TAGS = {"script", "style", "template", "noscript"}
_BREAK = "\x00"  # marks a real line break (<br>, block tags); source newlines are just spaces

_NO_COLORS: tuple[None, None] = (None, None)  # (background, text)


def _inherit(outer: tuple, attrs: dict) -> tuple:
    """Colours of an element: its own inline style, else what it inherits."""
    bg, fg = style_colors(attrs.get("style"))
    return (bg or outer[0], fg or outer[1])


@dataclass
class Cell:
    """A single ``<td>`` or ``<th>`` cell."""

    text: str = ""
    colspan: int = 1
    rowspan: int = 1
    is_header: bool = False
    href: str | None = None
    bg_color: str | None = None
    """Background colour as ``"RRGGBB"``, from inline ``style`` on the cell,
    its row, its ``<thead>``/``<tbody>``/``<tfoot>`` or the table."""
    color: str | None = None
    """Text colour as ``"RRGGBB"``, inherited the same way as ``bg_color``."""


@dataclass
class Table:
    """A parsed ``<table>``.

    ``rows`` is ordered the way a browser shows it: ``<thead>`` rows first,
    then body rows, then ``<tfoot>`` rows. ``header_rows`` counts the
    leading rows that came from ``<thead>`` (or, without a ``<thead>``,
    leading rows made only of ``<th>`` cells).
    """

    rows: list[list[Cell]] = field(default_factory=list)
    caption: str | None = None
    id: str | None = None
    header_rows: int = 0

    @property
    def n_cols(self) -> int:
        return max((sum(c.colspan for c in row) for row in self.rows), default=0)

    def text_rows(self) -> list[list[str]]:
        """Rows as lists of cell text (spans are not expanded)."""
        return [[c.text for c in row] for row in self.rows]


def _clean(parts: list[str]) -> str:
    """Join text pieces, collapse whitespace, keep ``<br>``/block breaks as newlines."""
    raw = "".join(parts)
    lines = [_WS.sub(" ", line).strip() for line in raw.split(_BREAK)]
    return "\n".join(line for line in lines if line)


def _int_attr(value: str | None, default: int = 1) -> int:
    try:
        n = int(str(value).strip())
    except (TypeError, ValueError):
        return default
    return n if n >= 1 else default


class _TableBuilder:
    def __init__(self, table_id: str | None, colors: tuple = _NO_COLORS) -> None:
        self.id = table_id
        self.table_colors = colors
        self.section_colors = colors
        self.row_colors = colors
        self.caption_parts: list[str] | None = None
        self.caption: str | None = None
        # rows grouped by section, so thead/tfoot can be reordered
        self.sections: dict[str, list[list[Cell]]] = {"thead": [], "tbody": [], "tfoot": []}
        self.section = "tbody"
        self.row: list[Cell] | None = None
        self.row_section = "tbody"
        self.cell: Cell | None = None
        self.cell_parts: list[str] = []

    # -- cells / rows -------------------------------------------------------
    def start_section(self, tag: str, attrs: dict[str, str | None]) -> None:
        self.end_row()
        self.section = tag
        self.section_colors = _inherit(self.table_colors, attrs)

    def end_section(self) -> None:
        self.end_row()
        self.section = "tbody"
        self.section_colors = self.table_colors

    def start_row(self, attrs: dict[str, str | None] | None = None) -> None:
        self.end_row()
        self.row = []
        self.row_section = self.section
        self.row_colors = _inherit(self.section_colors, attrs or {})

    def end_row(self) -> None:
        self.end_cell()
        if self.row is not None:
            self.sections[self.row_section].append(self.row)
            self.row = None

    def start_cell(self, tag: str, attrs: dict[str, str | None]) -> None:
        self.end_cell()
        if self.row is None:
            self.start_row()
        self.cell = Cell(
            colspan=_int_attr(attrs.get("colspan")),
            rowspan=_int_attr(attrs.get("rowspan")),
            is_header=(tag == "th"),
        )
        self.cell.bg_color, self.cell.color = _inherit(self.row_colors, attrs)
        self.cell_parts = []

    def end_cell(self) -> None:
        if self.cell is not None and self.row is not None:
            self.cell.text = _clean(self.cell_parts)
            self.row.append(self.cell)
        self.cell = None
        self.cell_parts = []

    def add_text(self, data: str) -> None:
        if self.caption_parts is not None:
            self.caption_parts.append(data)
        elif self.cell is not None:
            self.cell_parts.append(data)

    def build(self) -> Table:
        self.end_row()
        head, body, foot = (self.sections[k] for k in ("thead", "tbody", "tfoot"))
        rows = [r for r in head + body + foot if r]
        header_rows = len([r for r in head if r])
        if header_rows == 0:
            for row in rows:
                if row and all(c.is_header for c in row):
                    header_rows += 1
                else:
                    break
        return Table(rows=rows, caption=self.caption, id=self.id, header_rows=header_rows)


class _Parser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.stack: list[_TableBuilder] = []
        self.tables: list[tuple[int, Table]] = []
        self._order = 0
        self._skip = 0

    @property
    def cur(self) -> _TableBuilder | None:
        return self.stack[-1] if self.stack else None

    def handle_starttag(self, tag: str, attrs_list):  # noqa: C901
        attrs = dict(attrs_list)
        if tag in _SKIP_TAGS:
            self._skip += 1
            return
        if tag == "table":
            builder = _TableBuilder(attrs.get("id"), _inherit(_NO_COLORS, attrs))
            builder.order = self._order  # type: ignore[attr-defined]
            self._order += 1
            self.stack.append(builder)
            return
        t = self.cur
        if t is None:
            return
        if tag == "caption":
            t.caption_parts = []
        elif tag in ("thead", "tbody", "tfoot"):
            t.start_section(tag, attrs)
        elif tag == "tr":
            t.start_row(attrs)
        elif tag in ("td", "th"):
            t.start_cell(tag, attrs)
        elif tag == "br" or tag in _BLOCK_TAGS:
            t.add_text(_BREAK)
        elif tag == "a" and t.cell is not None and t.cell.href is None:
            t.cell.href = attrs.get("href")

    def handle_startendtag(self, tag, attrs):
        # <br/>, <img/> etc. never open an element
        if tag in _SKIP_TAGS:
            return
        self.handle_starttag(tag, attrs)
        if tag == "table":
            self.handle_endtag(tag)

    def handle_endtag(self, tag: str):
        if tag in _SKIP_TAGS:
            self._skip = max(0, self._skip - 1)
            return
        t = self.cur
        if t is None:
            return
        if tag == "table":
            self.stack.pop()
            self.tables.append((t.order, t.build()))  # type: ignore[attr-defined]
        elif tag == "caption" and t.caption_parts is not None:
            t.caption = _clean(t.caption_parts) or None
            t.caption_parts = None
        elif tag in ("thead", "tbody", "tfoot"):
            t.end_section()
        elif tag == "tr":
            t.end_row()
        elif tag in ("td", "th"):
            t.end_cell()
        elif tag in _BLOCK_TAGS:
            t.add_text(_BREAK)

    def handle_data(self, data: str):
        if self._skip:
            return
        t = self.cur
        if t is not None:
            t.add_text(data.replace(_BREAK, ""))

    def close(self):
        super().close()
        while self.stack:  # unclosed tables
            self.handle_endtag("table")


def parse_tables(html: str) -> list[Table]:
    """Return every ``<table>`` in ``html`` in document order.

    Nested tables are returned as separate tables; their text is not
    copied into the outer table's cell.
    """
    parser = _Parser()
    parser.feed(html)
    parser.close()
    return [table for _, table in sorted(parser.tables, key=lambda x: x[0])]
