"""Run from the project root: python examples/basic_usage.py"""

from pathlib import Path

from html_sheets import HtmlToExcel, html_to_excel, read_tables

here = Path(__file__).parent
sample = here / "sample.html"

# 1. One call: every table becomes its own sheet.
html_to_excel(sample, here / "report.xlsx")

# 2. HTML text works too.
html_to_excel("<table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table>",
              here / "inline.xlsx")

# 3. Custom options: all tables on one sheet, with caption titles.
HtmlToExcel(single_sheet=True, include_caption=True).convert(sample, here / "one_sheet.xlsx")

# 4. Inspect tables before converting.
for i, table in enumerate(read_tables(sample)):
    print(i, table.caption, table.text_rows()[:2])

print("Wrote report.xlsx, inline.xlsx and one_sheet.xlsx in", here)
