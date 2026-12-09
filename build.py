#!/usr/bin/env -S uv run --quiet --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl", "pillow"]
# ///
"""Rebuild the Bentley CC honours tables from the published Google Sheet.

Run:   uv run build.py            (HTML into html/, images into site/)
       uv run build.py --strict   (treat warnings as errors; the GitHub workflow uses this)
       uv run build.py --refresh-templates   (re-copy table styling from Play-Cricket first)

What it does:
1. Downloads the sheet's published .xlsx (File > Publish to the web, Entire document).
2. Builds each table's HTML from templates/<doc id>.html, a copy of the table as it was on
   bentley.play-cricket.com: heading rows are kept as they are, and the light and dark
   data rows are cloned with the text swapped for the sheet's.
3. Writes html/<tab name>.html, for pasting into the Play-Cricket editor's Source view.
4. Renders each table with headless Google Chrome to site/<image name>.png at triple
   resolution, and copies the trophy photos in trophies/ to site/trophies/. The workflow
   publishes site/ to GitHub Pages.

Covers the 11 year-based tables, Hundred Club, Five Wicket Hauls and the five Records tabs
(1st to 4th XI and T20).
"""
import argparse, datetime, html, io, os, pathlib, re, shutil, subprocess, sys, tempfile
import urllib.error, urllib.request

import openpyxl
from openpyxl.utils import get_column_letter
from PIL import Image, ImageChops

SHEET_XLSX = os.environ.get("SHEET_XLSX_URL", (
    "https://docs.google.com/spreadsheets/d/e/2PACX-1vS7jDF4td-0jKp3bklkDnUPEu0yP7cdl9Rdb2kE0sH"
    "-EhMZl03ar8jtu1KpVf9Org9F_fA6tqon-gsN/pub?output=xlsx"))
PLAY_CRICKET = "https://bentley.play-cricket.com"
ROOT = pathlib.Path(__file__).resolve().parent
TEMPLATE_DIR, HTML_DIR, SITE_DIR = ROOT / "templates", ROOT / "html", ROOT / "site"
TROPHY_DIR = ROOT / "trophies"
CHROME = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
USER_AGENT = "Mozilla/5.0 (Macintosh) Safari/605.1.15"
# Images are rendered at this many pixels per screen pixel. Sites shrink them to fit their
# page width, and more pixels keep the shrunk text sharp.
SCALE = 3

# How a table is laid out: data starts at the first year row, after one heading row, or
# (records) a fixed layout where each cell matches the same cell in the sheet.
YEARS, ONE_HEADING_ROW, RECORDS = "years", "one heading row", "records"
# Tab name: (Play-Cricket doc id, layout, image name).
# Image names are part of the published URLs, so never rename one.
# A tab with no Play-Cricket page has doc id None; its template is templates/<image name>.html.
TABS = {
    "Club Officials": (52819, YEARS, "club-officials"),
    "Captains": (52820, YEARS, "captains"),
    "1st XI Trophy Winners": (53385, YEARS, "1st-xi-trophy-winners"),
    "2nd XI Trophy Winners": (53386, YEARS, "2nd-xi-trophy-winners"),
    "3rd XI Trophy Winners": (53387, YEARS, "3rd-xi-trophy-winners"),
    "4th XI Trophy Winners": (53388, YEARS, "4th-xi-trophy-winners"),
    "Club Awards": (53389, YEARS, "club-awards"),
    "Other Awards": (53390, YEARS, "other-awards"),
    "Duck Page": (53391, YEARS, "duck-page"),
    "Sixes League": (53392, YEARS, "sixes-league"),
    "Colt Awards": (53394, YEARS, "colt-awards"),
    "Hundred Club": (52821, ONE_HEADING_ROW, "hundred-club"),
    "Five Wicket Hauls": (52822, ONE_HEADING_ROW, "five-wicket-hauls"),
    "1st XI Records": (53396, RECORDS, "1st-xi-records"),
    "2nd XI Records": (53397, RECORDS, "2nd-xi-records"),
    "3rd XI Records": (53398, RECORDS, "3rd-xi-records"),
    "4th XI Records": (53399, RECORDS, "4th-xi-records"),
    "T20 Records": (None, RECORDS, "t20-records"),
}

TD = re.compile(r"(<td\b[^>]*>)(.*?)(</td>)", re.S)
SUPERSCRIPTS = "ˢᵗʳᵈⁿʰᵉᵒ"
TO_PLAIN = str.maketrans(SUPERSCRIPTS, "strdnheo")
TR = re.compile(r"<tr\b.*?</tr>", re.S)

def fail(msg):
    sys.exit(f"ERROR: {msg}")

def fetch(url, timeout=60):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return r.read()
    except urllib.error.HTTPError as e:
        fail(f"{url} returned HTTP {e.code}")

def download_sheet():
    data = fetch(SHEET_XLSX)
    if not data.startswith(b"PK"):
        fail("the published sheet did not download as an .xlsx file. Check it is still "
             "published: File > Publish to the web > Entire document.")
    return openpyxl.load_workbook(io.BytesIO(data), data_only=True)

def refresh_template(doc_id):
    url = f"{PLAY_CRICKET}/doc_details?doc_id={doc_id}&doc_type=docs"
    page = fetch(url).decode("utf-8").replace("\r\n", "\n")
    start = page.find('class="articleTitle"')
    t0 = page.find("<table", start)
    if start < 0 or t0 < 0:
        print(f"  {doc_id}: no table on {url}, keeping the saved template")
        return
    (TEMPLATE_DIR / f"{doc_id}.html").write_text(page[t0:page.find("</table>", t0) + 8], encoding="utf-8")
    print(f"  {doc_id}: template refreshed")

def load_template(doc_id):
    table = (TEMPLATE_DIR / f"{doc_id}.html").read_text(encoding="utf-8")
    return table[:table.find(">") + 1], TR.findall(table)

def text_of(fragment):
    return html.unescape(re.sub(r"<[^>]+>", "", fragment)).replace("\xa0", " ").strip()

def with_text(inner, text):
    """Swap the text inside a cell's innermost element, keeping all its wrappers."""
    value = html.escape(text, quote=False) if text else "&nbsp;"
    runs = list(re.finditer(r">([^<>]*)<", inner))
    if not runs:
        return value
    filled = [m for m in runs if m.group(1).strip() and m.group(1).strip() != "&nbsp;"]
    m = (filled or runs)[-1]
    return inner[:m.start(1)] + value + inner[m.end(1):]

def templates(rows, heading_rows, ncols):
    """Per stripe (0 light, 1 dark) and column: a td to clone, preferring one with text."""
    data = rows[heading_rows:]
    out = {}
    for stripe in (0, 1):
        cols = []
        for c in range(ncols):
            pick = None
            for i in range(stripe, len(data), 2):
                tds = TD.findall(data[i])
                if len(tds) != ncols:
                    continue
                pick = pick or tds[c]
                if text_of(tds[c][1]):
                    pick = tds[c]
                    break
            if pick is None:
                fail(f"no template cell for stripe {stripe}, column {c + 1}")
            cols.append(pick)
        out[stripe] = cols
    return out

def as_text(value, heading):
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        # Sheets turns typed "5-12" into a date and "12-Aug-2017" into a date.
        if heading.lower().startswith("figures"):
            return f"{value.day}-{value.month}"
        return value.strftime("%d-%b-%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()

def heading_row_count(first_cells, by_year, where):
    if not by_year:
        return 1
    for i, cell in enumerate(first_cells):
        if re.fullmatch(r"\d{4}", cell):
            return i
    fail(f"{where}: no row starting with a year")

def words(rows):
    return sorted(w for r in rows for cell in r for w in str(cell or "").split())

def data_merges(ws, heading_rows, ncols):
    """Merged ranges below the headings as {(row, col): (rowspan, colspan)}, 0-based data rows."""
    spans = {}
    for m in ws.merged_cells.ranges:
        if m.min_row > heading_rows and m.max_col <= ncols:
            spans[(m.min_row - 1 - heading_rows, m.min_col - 1)] = (
                m.max_row - m.min_row + 1, m.max_col - m.min_col + 1)
    return spans

def covered_by(spans):
    return {(r + dr, c + dc) for (r, c), (rs, cs) in spans.items()
            for dr in range(rs) for dc in range(cs) if dr or dc}

def with_span(open_td, rowspan, colspan):
    attrs = (f' rowspan="{rowspan}"' if rowspan > 1 else "") + (f' colspan="{colspan}"' if colspan > 1 else "")
    return open_td.replace("<td", "<td" + attrs, 1)

def read_back(table_html, skip_rows, ncols):
    """The table's text as a full grid, with cells hidden by a merge read as empty."""
    grid, taken = [], set()
    for r, tr in enumerate(TR.findall(table_html)[skip_rows:]):
        row, c = [""] * ncols, 0
        for m in re.finditer(r"<td\b([^>]*)>(.*?)</td>", tr, re.S):
            while (r, c) in taken:
                c += 1
            rs = int((re.search(r'rowspan="(\d+)"', m.group(1)) or [0, 1])[1])
            cs = int((re.search(r'colspan="(\d+)"', m.group(1)) or [0, 1])[1])
            row[c] = text_of(m.group(2))
            taken |= {(r + dr, c + dc) for dr in range(rs) for dc in range(cs)}
            c += cs
        grid.append(row)
    return grid

def spans_of(open_td):
    rs = int((re.search(r'rowspan="(\d+)"', open_td) or [0, 1])[1])
    cs = int((re.search(r'colspan="(\d+)"', open_td) or [0, 1])[1])
    return rs, cs

def plain(text):
    """Text for comparing: superscript letters as normal letters, spaces collapsed."""
    return " ".join(text.translate(TO_PLAIN).split())

def as_html(text):
    """Escape text, turning runs of superscript letters (as in 1ˢᵗ) into <sup>."""
    parts = re.split(f"([{SUPERSCRIPTS}]+)", text)
    return "".join(f"<sup>{p.translate(TO_PLAIN)}</sup>" if i % 2 else html.escape(p, quote=False)
                   for i, p in enumerate(parts)) or "&nbsp;"

def with_html(inner, value, where):
    """Replace all of a cell's text with value, keeping the elements wrapped around the text."""
    runs = [m for m in re.finditer(r">([^<>]*)<", inner)
            if m.group(1).strip() and m.group(1).strip() != "&nbsp;"]
    if not runs:
        runs = list(re.finditer(r">([^<>]*)<", inner))[-1:]
    if not runs:
        return value
    start, end = runs[0].start(1), runs[-1].end(1)
    stack, closed_early = [], 0
    for m in re.finditer(r"<(/?)(\w+)[^>]*>", inner[start:end]):
        if not m.group(1):
            stack.append(m.group(2))
        elif stack:
            stack.pop()
        else:
            closed_early += 1
    for _ in range(len(stack)):  # also take the closing tags of elements opened in the text
        m = re.match(r"\s*</\w+>", inner[end:])
        if not m:
            fail(f"{where}: cannot work out the cell's markup")
        end += m.end()
    for _ in range(closed_early):  # and the opening tags of elements closed in the text
        m = re.search(r"<\w+[^>]*>\s*$", inner[:start])
        if not m:
            fail(f"{where}: cannot work out the cell's markup")
        start = m.start()
    return inner[:start] + value + inner[end:]

def build_records(tab, doc_id, ws):
    """Fill a fixed-layout table cell by cell: cells whose text is unchanged stay as on
    Play-Cricket, changed cells keep their styling with the new text. The merged cells in the
    sheet must match the template's, because the template sets the layout. Anything in the
    sheet below the template's last row, such as notes, is left out."""
    open_tag, rows = load_template(doc_id)
    grid = [[as_text(v, "") for v in r] for r in ws.iter_rows(values_only=True)]
    cell = lambda r, c: grid[r][c] if r < len(grid) and c < len(grid[r]) else ""
    taken, anchors, tpl_spans, ncols = set(), set(), {}, 0
    lines = [open_tag, "\t<tbody>"]
    for r, tr in enumerate(rows):
        c, cells = 0, []
        for o, inner, close in TD.findall(tr):
            while (r, c) in taken:
                c += 1
            anchors.add((r, c))
            rs, cs = spans_of(o)
            if (rs, cs) != (1, 1):
                tpl_spans[(r, c)] = (rs, cs)
            taken |= {(r + dr, c + dc) for dr in range(rs) for dc in range(cs)}
            if plain(cell(r, c)) != plain(text_of(inner)):
                inner = with_html(inner, as_html(cell(r, c)), f"{tab} row {r + 1}")
            cells.append(o + inner + close)
            c += cs
        ncols = max(ncols, c)
        lines.append("\t\t<tr>\n" + "\n".join("\t\t\t" + x for x in cells) + "\n\t\t</tr>")
    lines += ["\t</tbody>", "</table>"]
    # Play-Cricket lets these cells wrap, which splits entries like "125 n.o." over two lines.
    out = ("\n".join(lines) + "\n").replace("white-space:normal", "white-space:nowrap")

    sheet_spans = {(m.min_row - 1, m.min_col - 1): (m.max_row - m.min_row + 1, m.max_col - m.min_col + 1)
                   for m in ws.merged_cells.ranges if m.min_row <= len(rows)}
    if sheet_spans != tpl_spans:
        def merge(spans, rc):
            rs, cs = spans.get(rc, (1, 1))
            first = f"{get_column_letter(rc[1] + 1)}{rc[0] + 1}"
            return first if (rs, cs) == (1, 1) else f"{first}:{get_column_letter(rc[1] + cs)}{rc[0] + rs}"
        diff = [f"sheet {merge(sheet_spans, rc)}, Play-Cricket {merge(tpl_spans, rc)}"
                for rc in sorted(set(sheet_spans) | set(tpl_spans)) if sheet_spans.get(rc) != tpl_spans.get(rc)]
        fail(f"{tab}: the merged cells differ from the Play-Cricket layout: {'; '.join(diff[:5])}. "
             f"Merge them as before, or change the template in templates/{doc_id}.html to match.")
    extra = [(r + 1, c + 1) for r, row in enumerate(grid[:len(rows)]) for c, v in enumerate(row)
             if v and c >= ncols]
    if extra:
        fail(f"{tab}: text outside the Play-Cricket layout at (row, column) {extra[:5]}. "
             f"Change the template in templates/{doc_id}.html to make room.")
    expected = [[plain(cell(r, c)) if (r, c) in anchors else "" for c in range(ncols)]
                for r in range(len(rows))]
    got = [[plain(v) for v in row] for row in read_back(out, 0, ncols)]
    if got != expected:
        fail(f"{tab}: generated table does not match the sheet")
    return out, len(rows), len(rows), []

def build(tab, doc_id, layout, ws):
    if layout == RECORDS:
        return build_records(tab, doc_id, ws)
    by_year = layout == YEARS
    open_tag, rows = load_template(doc_id)
    pc_cells = [[text_of(td[1]) for td in TD.findall(r)] for r in rows]
    pc_heading_rows = heading_row_count([c[0] if c else "" for c in pc_cells], by_year,
                                        f"template {doc_id}")
    ncols = len(pc_cells[pc_heading_rows])
    tpl = templates(rows, pc_heading_rows, ncols)

    sheet_rows = [(list(r) + [None] * ncols) for r in ws.iter_rows(values_only=True)]
    heading_rows = heading_row_count([as_text(r[0], "") for r in sheet_rows], by_year, f"sheet tab {tab}")
    warnings = []
    if words(sheet_rows[:heading_rows]) != words(pc_cells[:pc_heading_rows]):
        warnings.append("its headings differ from the template's, and the template's headings are used")

    headings = [" ".join(str(r[c] or "") for r in sheet_rows[:heading_rows]) for c in range(ncols)]
    values = [[as_text(v, headings[c]) for c, v in enumerate(r[:ncols])] for r in sheet_rows[heading_rows:]]
    while values and not any(values[-1]):
        values.pop()
    extra = [r for r in sheet_rows[heading_rows:] if any(v not in (None, "") for v in r[ncols:])]
    if extra:
        warnings.append(f"{len(extra)} rows have text beyond column {ncols}, which is left out")

    spans = data_merges(ws, heading_rows, ncols)
    hidden = covered_by(spans)
    lines = [open_tag, "\t<tbody>"] + ["\t\t" + r.strip() for r in rows[:pc_heading_rows]]
    for i, row in enumerate(values):
        cells = [f"{with_span(o, *spans.get((i, c), (1, 1)))}{with_text(inner, row[c])}{close}"
                 for c, (o, inner, close) in enumerate(tpl[i % 2]) if (i, c) not in hidden]
        lines.append("\t\t<tr>\n" + "\n".join("\t\t\t" + x for x in cells) + "\n\t\t</tr>")
    lines += ["\t</tbody>", "</table>"]
    out = "\n".join(lines) + "\n"

    expected = [["" if (i, c) in hidden else v for c, v in enumerate(row)] for i, row in enumerate(values)]
    if read_back(out, pc_heading_rows, ncols) != expected:
        fail(f"{tab}: generated table does not match the sheet")
    return out, len(values), len(values) + pc_heading_rows, warnings

def render_png(table_html, rows, out_path, work_dir):
    page = work_dir / "table.html"
    page.write_text("<!doctype html><meta charset='utf-8'>"
                    "<style>html,body{margin:0;padding:8px;background:#fff}</style>" + table_html,
                    encoding="utf-8")
    shot = work_dir / "shot.png"
    shot.unlink(missing_ok=True)
    height = max(800, rows * 26 + 200)
    sandbox = ["--no-sandbox"] if sys.platform.startswith("linux") else []
    result = subprocess.run(
        [CHROME, "--headless=new", "--disable-gpu", "--hide-scrollbars", *sandbox,
         f"--user-data-dir={work_dir / 'chrome'}", f"--force-device-scale-factor={SCALE}",
         f"--window-size=1600,{height}", f"--screenshot={shot}", page.as_uri()],
        capture_output=True, text=True)
    if not shot.exists():
        fail(f"Chrome did not render {out_path.name}: {result.stderr[-300:]}")
    img = Image.open(shot).convert("RGB")
    box = ImageChops.difference(img, Image.new("RGB", img.size, "white")).getbbox()
    if not box:
        fail(f"{out_path.name} rendered blank")
    if box[3] >= img.height - 2 or box[2] >= img.width - 2:
        fail(f"{out_path.name} is cut off at the edge of the render")
    img.crop(box).save(out_path, optimize=True)

def index_page():
    items = "\n".join(
        [f'<li><a href="{name}.png">{html.escape(tab)}</a></li>' for tab, (_, _, name) in TABS.items()]
        + [f'<li><a href="trophies/{p.name}">Trophy: {p.stem}</a></li>' for p in sorted(TROPHY_DIR.glob("*.jpg"))])
    return ("<!doctype html><meta charset='utf-8'><meta name='viewport' content='width=device-width'>"
            "<title>Bentley CC honours images</title>"
            "<style>body{font:16px Arial,sans-serif;margin:16px}</style>"
            f"<h1>Bentley CC honours images</h1><ul>\n{items}\n</ul>\n")

def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--strict", action="store_true", help="stop with an error on any warning")
    ap.add_argument("--refresh-templates", action="store_true",
                    help="re-copy each table's styling from bentley.play-cricket.com first")
    ap.add_argument("--no-images", action="store_true", help="only make the HTML")
    ap.add_argument("--xlsx", type=pathlib.Path, help="read this .xlsx instead of downloading the sheet")
    args = ap.parse_args()

    if args.refresh_templates:
        print("Refreshing templates from Play-Cricket...")
        TEMPLATE_DIR.mkdir(exist_ok=True)
        for doc_id, _, _ in TABS.values():
            if doc_id is not None:
                refresh_template(doc_id)

    print("Reading the sheet...")
    wb = (openpyxl.load_workbook(args.xlsx, data_only=True) if args.xlsx else download_sheet())
    missing = [t for t in TABS if t not in wb.sheetnames]
    if missing:
        fail(f"tabs missing from the sheet: {', '.join(missing)}")
    if not args.no_images and not pathlib.Path(CHROME).exists():
        fail(f"Google Chrome not found at {CHROME}; set CHROME to its path, or use --no-images")

    HTML_DIR.mkdir(exist_ok=True)
    SITE_DIR.mkdir(exist_ok=True)
    problems = []
    with tempfile.TemporaryDirectory() as tmp:
        for tab, (doc_id, layout, name) in TABS.items():
            out, n, total_rows, warnings = build(tab, doc_id or name, layout, wb[tab])
            (HTML_DIR / f"{tab}.html").write_text(out, encoding="utf-8")
            if not args.no_images:
                render_png(out, total_rows, SITE_DIR / f"{name}.png", pathlib.Path(tmp))
            print(f"  {tab}: {n} rows")
            for w in warnings:
                print(f"  WARNING: {tab}: {w}")
                problems.append(f"{tab}: {w}")
    shutil.copytree(TROPHY_DIR, SITE_DIR / "trophies", dirs_exist_ok=True)
    (SITE_DIR / "index.html").write_text(index_page(), encoding="utf-8")

    if problems and args.strict:
        fail("stopping because of the warnings above:\n  " + "\n  ".join(problems))
    print(f"Done. HTML in {HTML_DIR}" + ("" if args.no_images else f", images in {SITE_DIR}"))

if __name__ == "__main__":
    main()
