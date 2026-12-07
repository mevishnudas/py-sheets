# html-sheets

Convert HTML tables to Excel (`.xlsx`) files with a single function call or from the command line.

- Reads HTML from a **string, file, URL, bytes or open file**
- Turns `colspan` and `rowspan` into **merged cells**
- Stores numbers as **real numbers**: `1,234.50` and `12%` become numeric cells with matching formats
- Copies **colours from inline styles**: `background-color`, `background` and `color` on cells, rows, `<thead>`/`<tbody>`/`<tfoot>` and the table
- Makes **header rows** bold, adds borders, sizes columns to fit and freezes the header
- Puts **one sheet per table** (named from `<caption>` or `id`), or all tables on one sheet
- Keeps **links** (`<a href>`) as clickable hyperlinks
- Copes with messy HTML: missing closing tags, `<br>` and `<p>` inside cells, nested tables, scripts
- Has one dependency, [openpyxl](https://openpyxl.readthedocs.io/). Parsing uses Python's built-in `html.parser`.

## Installation

```bash
pip install html-sheets
```

For development, from a clone of the repository:

```bash
pip install -e ".[dev]"   # editable install plus pytest
```

Requires Python 3.8 or newer.

The package is installed as `html-sheets` but imported as `html_sheets`, because Python names cannot contain hyphens:

```python
import html_sheets
```

## Quick start

```python
from html_sheets import html_to_excel

html = """
<table>
  <caption>Sales</caption>
  <thead><tr><th>Region</th><th>Revenue</th><th>Growth</th></tr></thead>
  <tr><td>North</td><td>12,500.00</td><td>14%</td></tr>
  <tr><td>South</td><td>9,800.00</td><td>-7.1%</td></tr>
</table>
"""

html_to_excel(html, "sales.xlsx")
```

This gives `sales.xlsx` with a sheet named **Sales**, a bold header row, `12500` formatted as `#,##0.00` and `0.14` formatted as `0%`.

### Other sources

```python
html_to_excel("page.html", "out.xlsx")                       # file path
html_to_excel(Path("page.html"), "out.xlsx")                 # pathlib.Path
html_to_excel("https://example.com/stats", "out.xlsx")       # URL
html_to_excel(open("page.html", "rb"), "out.xlsx")           # file object
```

When `source` is a `str`, it is read as a URL if it starts with `http://` or `https://`, as HTML if it contains `<`, and as a file path otherwise. Pass a `Path` to make sure a string is read as a file.

### Picking tables

```python
html_to_excel("page.html", "out.xlsx", tables=0)             # only the first table
html_to_excel("page.html", "out.xlsx", tables=[0, 2])        # first and third
html_to_excel("page.html", "out.xlsx", tables=-1)            # last table
html_to_excel("page.html", "out.xlsx", match="Revenue")      # tables containing "Revenue"
html_to_excel("page.html", "out.xlsx", match=re.compile(r"Q[1-4] 2026"))
html_to_excel("page.html", "out.xlsx", sheet_names=["Sales", "Costs"])
```

`match` checks the caption, the `id` and every cell, ignoring case.

### Options

Extra keyword arguments to `html_to_excel` go to `HtmlToExcel`:

| Option            | Default    | Effect |
|-------------------|------------|--------|
| `convert_numbers` | `True`     | Store numeric-looking text as numbers |
| `style_header`    | `True`     | Bold, centred header rows; `<th>` cells elsewhere are bold |
| `colors`          | `True`     | Copy colours from inline `style` attributes (see [Colours](#colours)) |
| `borders`         | `True`     | Thin border around every cell |
| `auto_width`      | `True`     | Size columns to their content |
| `max_col_width`   | `60`       | Largest automatic column width |
| `freeze_header`   | `True`     | Keep header rows visible while scrolling |
| `include_caption` | `False`    | Write the `<caption>` as a title row above the table |
| `hyperlinks`      | `True`     | Turn `<a href>` into clickable links |
| `single_sheet`    | `False`    | Put all tables on one sheet |
| `gap_rows`        | `2`        | Blank rows between tables when `single_sheet=True` |

```python
html_to_excel("page.html", "out.xlsx", single_sheet=True, include_caption=True, borders=False)
```

### Colours

Colours come only from the HTML's inline `style` attributes. html-sheets adds none of its own, so a table without inline colours gives a plain sheet.

```html
<table style="color: #333">
  <thead style="background-color: #1f4e78; color: white">
    <tr><th>Region</th><th>Revenue</th></tr>
  </thead>
  <tr style="background: #f2f2f2"><td>North</td><td style="color: green">12,500</td></tr>
</table>
```

- `background-color` sets the cell fill. If it is missing, the first colour in the `background` shorthand is used.
- `color` sets the text colour.
- A cell takes its own style first, then its `<tr>`, then its `<thead>`/`<tbody>`/`<tfoot>`, then the `<table>`, the way a browser does.
- Accepted values: `#rgb`, `#rrggbb` (with optional alpha), `rgb()`/`rgba()` and CSS colour names. Semi-transparent colours are blended onto white, because Excel cells have no transparency.
- To ignore the HTML's colours, pass `colors=False` (CLI: `--no-colors`).

### Reusing a converter

```python
from html_sheets import HtmlToExcel

converter = HtmlToExcel(include_caption=True, borders=False)
converter.convert("january.html", "january.xlsx")
converter.convert("february.html", "february.xlsx")

data = converter.to_bytes("<table>...</table>")   # .xlsx as bytes, e.g. for an HTTP response
```

### Working with the parsed tables

```python
from html_sheets import read_tables, HtmlToExcel

tables = read_tables("page.html")
for t in tables:
    print(t.caption, t.id, t.header_rows, t.n_cols)
    print(t.text_rows())          # [['Region', 'Revenue'], ['North', '12,500.00'], ...]

wb = HtmlToExcel().to_workbook(tables)   # an openpyxl Workbook you can edit further
wb["Sales"]["A1"].comment = None
wb.save("custom.xlsx")
```

Each `Table` holds `rows` (lists of `Cell`), `caption`, `id` and `header_rows`. Each `Cell` holds `text`, `colspan`, `rowspan`, `is_header`, `href`, `bg_color` and `color`.

### Saving to memory (web apps)

```python
import io
buf = io.BytesIO()
html_to_excel(html, buf)
buf.seek(0)   # send buf as the response body
```

### Django

Install it into your Django project:

```bash
pip install html-sheets
```

Write the table as a normal Django template. You can reuse the one that shows the table on your site. Inline `style` colours carry over into Excel.

```html
<!-- templates/reports/sales_table.html -->
<table>
  <caption>Sales</caption>
  <thead style="background-color: #1f4e78; color: white">
    <tr><th>Region</th><th>Revenue</th><th>Growth</th></tr>
  </thead>
  <tbody>
    {% for sale in sales %}
    <tr>
      <td>{{ sale.region }}</td>
      <td>{{ sale.revenue }}</td>
      <td{% if sale.growth < 0 %} style="color: #c00000"{% endif %}>{{ sale.growth }}%</td>
    </tr>
    {% endfor %}
  </tbody>
</table>
```

Render it in a view and return the workbook as a download:

```python
# reports/views.py
from django.http import HttpResponse
from django.template.loader import render_to_string

from html_sheets import HtmlToExcel

from .models import Sale

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def export_sales(request):
    html = render_to_string("reports/sales_table.html", {"sales": Sale.objects.all()})
    data = HtmlToExcel().to_bytes(html.encode())  # bytes: always read as HTML
    response = HttpResponse(data, content_type=XLSX)
    response["Content-Disposition"] = 'attachment; filename="sales.xlsx"'
    return response
```

```python
# reports/urls.py
from django.urls import path

from . import views

urlpatterns = [
    path("sales/export/", views.export_sales, name="export_sales"),
]
```

Converting a file a user uploads works the same way, because `request.FILES[...]` is a file object:

```python
def convert_upload(request):
    data = HtmlToExcel().to_bytes(request.FILES["page"])
    response = HttpResponse(data, content_type=XLSX)
    response["Content-Disposition"] = 'attachment; filename="tables.xlsx"'
    return response
```

Pass the HTML as **bytes** (`html.encode()`) or a file object, never as a plain `str`. A string is guessed to be a URL, HTML or a file path (see [Other sources](#other-sources)). A string from a user could therefore make your server fetch a URL or read one of its own files, and an empty rendered template would be read as a file path. `HtmlToExcel().to_workbook(parse_tables(html))` also avoids the guess.

The conversion runs inside the request and builds the file in memory. For very large exports, run it in a background task (for example with Celery) instead.

## Command line

Installing the package adds a `html-sheets` command. You can also run `python -m html_sheets`.

```bash
html-sheets page.html                      # writes page.xlsx
html-sheets page.html -o report.xlsx
html-sheets https://example.com/stats -o stats.xlsx
html-sheets page.html --list               # show the tables found
html-sheets page.html -t 0 -t 2            # only tables 0 and 2
html-sheets page.html -m "Revenue"         # only tables containing "Revenue"
html-sheets page.html -s Sales -s Costs    # sheet names
html-sheets page.html --single-sheet --caption
cat page.html | html-sheets - -o out.xlsx  # read from stdin
```

Other flags: `--no-numbers`, `--no-style`, `--no-borders`, `--no-colors`, `--no-freeze`, `--encoding`, `--version`. Run `html-sheets -h` for the full list.

## How values are converted

With `convert_numbers=True`, body cells are converted like this. Header rows always stay text.

| Cell text           | Excel value | Format       |
|---------------------|-------------|--------------|
| `42`                | `42`        | General      |
| `-3.5`              | `-3.5`      | General      |
| `1,234,567.89`      | `1234567.89`| `#,##0.00`   |
| `12.5%`             | `0.125`     | `0.0%`       |
| `007`, `011234`     | text        | leading zero kept |
| 16+ digit numbers   | text        | no lost precision |
| `+91 98470 12345`   | text        | not a plain number |
| text with line breaks | text      | wrapped      |

Plain numbers such as `9876543210` (a phone number) do become numbers. To keep every value exactly as written, use `convert_numbers=False` (or `--no-numbers`).

## Notes and limits

- Only colours from inline `style` attributes are copied. Stylesheets (`<style>`, `.css` files, `class=`), the old `bgcolor` attribute, colours on elements inside a cell (such as a `<span>`) and other CSS (fonts, sizes, alignment) are ignored. Bold headers come from `<thead>` and `<th>`.
- Tables built by JavaScript are not in the HTML the server sends. Save the rendered page from a browser first.
- `rowspan="0"` is treated as `1`.
- Excel sheet names can be at most 31 characters and cannot contain `[ ] : * ? / \`. Names are shortened, cleaned and numbered (`Sales (2)`) as needed.

## Project layout

```
src/html_sheets/
    __init__.py     public API
    parser.py       HTML -> Table/Cell objects (standard library only)
    styles.py       colours from inline style attributes
    converter.py    Table -> Excel, loading sources, value conversion
    cli.py          command-line interface
tests/              pytest suite
examples/           sample.html and basic_usage.py
```

## Running the tests

```bash
pip install -e ".[dev]"
pytest
```

## License

MIT
