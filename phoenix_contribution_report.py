#!/usr/bin/env python3
"""Generate a Phoenix "Monthly Contribution Report" .docx from a CSV of daily work entries.

The HR web app (https://hr.phoenixedu.com.bd/my-monthly-contributions) shows the daily
work log but does not produce the report document, so this script rebuilds it in the
exact format of a previous month's sheet.

How it works
------------
A previous report (e.g. the June 2026 sheet) is used as a TEMPLATE. Every part of it —
header logo, footer, embedded fonts, styles, page setup — is copied verbatim, and the
contribution table is regenerated from your CSV. Nothing about the design is hard-coded
here: the table properties, column widths, header row, cell margins, fonts, and sizes
are all extracted from the template itself at run time, so pointing --template at a
redesigned sheet changes the output to match. Only the Python standard library is used.

Input CSV (default: contribution_data.csv, UTF-8, header row required)
----------------------------------------------------------------------
    date,title,hours,details[,link]

    date    - 02.07.2026 / 2026-07-02 / 02/07/2026 / Jul 02, 2026 ... (most formats work)
    title   - work category ("Private Book", "Question Making", ...). Consecutive
              rows (after sorting by date) with the same title are merged into one
              serial-numbered group, exactly like the manual sheets.
    hours   - "5h 47m" or "5:47" (rounded to the nearest 0.5h -> "6h"), or an
              explicit "4h" / "2.5" / "3.5h" which is used as-is.
    details - what you did that day. May hold commas (quote the field) or line breaks.
    link    - optional per-row File Link override.

Usage
-----
    python phoenix_contribution_report.py --link "https://drive.google.com/..." \
        [--data contribution_data.csv] [--month "July 2026"] \
        [--name "Shihab Al Rezwan"] [--template "...previous sheet.docx"] [--out out.docx]

If --link is omitted the File Link of the template sheet is reused (a note is printed).
If --month is omitted it is inferred from the entry dates. The output file is named
"<name> - <month> - Phoenix Contribution Sheet.docx" in the current directory.

The CSV can be produced automatically by the "Phoenix Contribution CSV" browser
extension (see the phoenix-csv-extension folder), which exports any date range
straight from the HR web app.
"""

import argparse
import csv
import re
import sys
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

DEFAULT_TEMPLATE = r"D:\Phoenix Admission Care\Shihab Al Rezwan - June 2026 - Phoenix Contribution Sheet.docx"
DEFAULT_NAME = "Shihab Al Rezwan"

DATE_FORMATS = [
    "%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y",
    "%b %d, %Y", "%B %d, %Y", "%d %b %Y", "%d %B %Y", "%b %d %Y",
]


def parse_date(raw):
    s = " ".join(raw.strip().split())
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognized date: {raw!r} (try 02.07.2026 or 2026-07-02)")


def format_hours(raw):
    """Normalize an hours value to the sheet's style: '4h', '2.5h', '6h', ..."""
    s = raw.strip().lower().replace("hours", "h").replace("hrs", "h").replace("hr", "h")
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*h?", s)
    if m:  # already an explicit decimal value -> use as-is
        value = float(m.group(1))
    else:
        m = re.fullmatch(r"(?:(\d+)\s*h)?\s*(?:(\d+)\s*m(?:in(?:ute)?s?)?)?", s)
        if not m or (m.group(1) is None and m.group(2) is None):
            m = re.fullmatch(r"(\d+):(\d{1,2})", s)
            if not m:
                raise ValueError(f"Unrecognized hours value: {raw!r}")
        h = int(m.group(1) or 0)
        mins = int(m.group(2) or 0)
        value = round((h + mins / 60) * 2) / 2  # nearest half hour
    return f"{value:g}h"


def esc(text):
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


# ---------------------------------------------------------------------------
# Template mining: every formatting decision comes from the template's table
# ---------------------------------------------------------------------------

def die_template(what):
    sys.exit("Template mismatch: " + what + "\n(The template must be a previous "
             "contribution sheet with the 5-column Sl./Title/File Link/Work Hours/"
             "Details table and at least one data row.)")


def first_run_rpr(paragraph_xml):
    m = re.search(r"<w:r\b[^>]*>\s*(<w:rPr>.*?</w:rPr>)", paragraph_xml, re.S)
    return m.group(1) if m else ""


def mine_template(document_xml):
    start, end = document_xml.find("<w:tbl>"), document_xml.find("</w:tbl>")
    if start == -1 or end == -1:
        die_template("no table found in word/document.xml")
    tbl = document_xml[start:end + len("</w:tbl>")]

    grid_end = tbl.find("</w:tblGrid>")
    if grid_end == -1:
        die_template("table has no <w:tblGrid>")
    prolog = tbl[len("<w:tbl>"):grid_end + len("</w:tblGrid>")]  # tblPr + tblGrid, verbatim
    col_w = [int(x) for x in re.findall(r'<w:gridCol w:w="(\d+)"', prolog)]
    if len(col_w) != 5:
        die_template(f"expected 5 columns, found {len(col_w)}")

    rows = re.findall(r"<w:tr\b.*?</w:tr>", tbl, re.S)
    if len(rows) < 2:
        die_template("table needs a header row and at least one data row")
    header_row = rows[0]  # verbatim: shading, fonts, labels all come from here

    cells = re.findall(r"<w:tc>.*?</w:tc>", rows[1], re.S)
    if len(cells) != 5:
        die_template(f"first data row has {len(cells)} cells, expected 5")

    def paragraphs(cell_xml):
        return re.findall(r"<w:p\b.*?</w:p>", cell_xml, re.S)

    # paragraph properties (alignment etc.) sampled from the serial cell,
    # minus its run-properties part which differs per cell
    first_para = paragraphs(cells[0])[0]
    m = re.search(r"<w:pPr>(.*?)</w:pPr>", first_para, re.S)
    ppr = re.sub(r"<w:rPr>.*?</w:rPr>", "", m.group(1), flags=re.S) if m else '<w:jc w:val="center"/>'

    m = re.search(r"<w:tcMar>.*?</w:tcMar>", cells[0], re.S)
    tcmar = m.group(0) if m else ""

    link_cell = cells[2]
    m = re.search(r"<w:hyperlink[^>]*>\s*<w:r\b[^>]*>\s*(<w:rPr>.*?</w:rPr>)", link_cell, re.S)
    if not m:
        die_template("File Link cell has no hyperlink to copy the style from")
    rpr_link = m.group(1)
    m = re.search(r"</w:hyperlink>\s*<w:r\b[^>]*>\s*(<w:rPr>.*?</w:rPr>)", link_cell, re.S)
    rpr_link_tail = m.group(1) if m else ""

    detail_paras = paragraphs(cells[4])
    if len(detail_paras) < 2:
        die_template("Details cell needs a date paragraph and a description paragraph")

    fmt = {
        "prolog": prolog,
        "col_w": col_w,
        "header_row": header_row,
        "ppr": ppr,
        "tcmar": tcmar,
        "rpr_serial": first_run_rpr(paragraphs(cells[0])[0]),
        "rpr_title": first_run_rpr(paragraphs(cells[1])[0]),
        "rpr_link": rpr_link,
        "rpr_link_tail": rpr_link_tail,
        "rpr_hours": first_run_rpr(paragraphs(cells[3])[0]),
        "rpr_date": first_run_rpr(detail_paras[0]),
        "rpr_desc": first_run_rpr(detail_paras[1]),
    }
    for key in ("rpr_serial", "rpr_title", "rpr_hours", "rpr_date", "rpr_desc"):
        if not fmt[key]:
            die_template(f"could not read run formatting for {key}")
    return fmt


# ---------------------------------------------------------------------------
# WordprocessingML builders (all styling comes from the mined template parts)
# ---------------------------------------------------------------------------

def para(fmt, runs_xml, rpr):
    """Paragraph with the template's alignment; mark properties mirror the text."""
    return f"<w:p><w:pPr>{fmt['ppr']}{rpr}</w:pPr>{runs_xml}</w:p>"


def text_para(fmt, text, rpr):
    if not text:
        return para(fmt, "", rpr)
    space = ' xml:space="preserve"' if text != text.strip() else ""
    return para(fmt, f"<w:r>{rpr}<w:t{space}>{esc(text)}</w:t></w:r>", rpr)


def link_para(fmt, rel_id, url):
    run = f'<w:hyperlink r:id="{rel_id}" w:history="1"><w:r>{fmt["rpr_link"]}<w:t>{esc(url)}</w:t></w:r></w:hyperlink>'
    if fmt["rpr_link_tail"]:
        run += f'<w:r>{fmt["rpr_link_tail"]}<w:t xml:space="preserve"> </w:t></w:r>'
    return para(fmt, run, fmt["rpr_link_tail"] or fmt["rpr_link"])


def cell(fmt, col, content_xml, vmerge=None, border_top_nil=False, border_bottom_nil=False):
    tcpr = [f'<w:tcW w:w="{fmt["col_w"][col]}" w:type="dxa"/>']
    if vmerge == "restart":
        tcpr.append('<w:vMerge w:val="restart"/>')
    elif vmerge == "continue":
        tcpr.append("<w:vMerge/>")
    if border_top_nil or border_bottom_nil:
        borders = ('<w:top w:val="nil"/>' if border_top_nil else "") + \
                  ('<w:bottom w:val="nil"/>' if border_bottom_nil else "")
        tcpr.append(f"<w:tcBorders>{borders}</w:tcBorders>")
    tcpr.append(fmt["tcmar"])
    return "<w:tc><w:tcPr>" + "".join(tcpr) + "</w:tcPr>" + content_xml + "</w:tc>"


def build_table(fmt, groups):
    """groups: list of dicts {title, link, rel_id, entries:[{date, hours, details}]}."""
    xml = ["<w:tbl>", fmt["prolog"], fmt["header_row"]]

    for serial, group in enumerate(groups, start=1):
        entries = group["entries"]
        last = len(entries) - 1
        for k, entry in enumerate(entries):
            # date + description; a blank line separates entries, as in the manual sheets
            details = text_para(fmt, entry["date"], fmt["rpr_date"])
            for line in entry["details"].splitlines() or [""]:
                details += text_para(fmt, line, fmt["rpr_desc"])
            if k < last:
                details += text_para(fmt, "", fmt["rpr_desc"])
            hours = text_para(fmt, entry["hours"], fmt["rpr_hours"])

            if k == 0:
                merge = "restart" if last else None
                first_cells = (
                    cell(fmt, 0, text_para(fmt, f"{serial:02d}", fmt["rpr_serial"]), vmerge=merge)
                    + cell(fmt, 1, text_para(fmt, group["title"], fmt["rpr_title"]), vmerge=merge)
                    + cell(fmt, 2, link_para(fmt, group["rel_id"], group["link"]), vmerge=merge)
                )
            else:
                blank = f"<w:p><w:pPr>{fmt['ppr']}</w:pPr></w:p>"
                first_cells = "".join(cell(fmt, i, blank, vmerge="continue") for i in range(3))
            # hide the grid line between consecutive entries of the same group
            top_nil, bottom_nil = k > 0, k < last
            xml.append(
                "<w:tr><w:trPr><w:cantSplit/></w:trPr>" + first_cells
                + cell(fmt, 3, hours, border_top_nil=top_nil, border_bottom_nil=bottom_nil)
                + cell(fmt, 4, details, border_top_nil=top_nil, border_bottom_nil=bottom_nil)
                + "</w:tr>")

    xml.append("</w:tbl>")
    return "".join(xml)


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

def load_entries(csv_path):
    entries = []
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            sys.exit(f"{csv_path}: empty file")
        fields = {name.strip().lower(): name for name in reader.fieldnames}
        for required in ("date", "title", "hours", "details"):
            if required not in fields:
                sys.exit(f"{csv_path}: missing column {required!r} "
                         f"(found: {', '.join(reader.fieldnames)})")
        for i, row in enumerate(reader, start=2):
            get = lambda key: (row.get(fields.get(key, ""), "") or "").strip()
            if not any((get("date"), get("title"), get("hours"), get("details"))):
                continue  # blank line
            try:
                entries.append({
                    "day": parse_date(get("date")),
                    "title": get("title"),
                    "hours": format_hours(get("hours")),
                    "details": get("details"),
                    "link": get("link"),
                })
            except ValueError as e:
                sys.exit(f"{csv_path} line {i}: {e}")
    if not entries:
        sys.exit(f"{csv_path}: no data rows found")
    entries.sort(key=lambda e: e["day"])
    return entries


def group_entries(entries, default_link):
    groups = []
    for entry in entries:
        link = entry["link"] or default_link
        if groups and groups[-1]["title"].lower() == entry["title"].lower() \
                and groups[-1]["link"] == link:
            groups[-1]["entries"].append(entry)
        else:
            groups.append({"title": entry["title"], "link": link, "entries": [entry]})
    for n, group in enumerate(groups, start=1):
        group["rel_id"] = f"rIdHL{n}"
        for entry in group["entries"]:
            entry["date"] = entry["day"].strftime("%d.%m.%Y")
    return groups


# ---------------------------------------------------------------------------
# Docx assembly
# ---------------------------------------------------------------------------

HYPERLINK_REL = re.compile(r'<Relationship [^>]*Type="[^"]*/hyperlink"[^>]*/>')


def template_link(rels_xml):
    targets = [m.group(1) for m in re.finditer(
        r'<Relationship [^>]*Type="[^"]*/hyperlink"[^>]*?Target="([^"]*)"', rels_xml)]
    return Counter(targets).most_common(1)[0][0] if targets else None


def generate(template_path, out_path, groups):
    with zipfile.ZipFile(template_path) as zin:
        parts = {info.filename: zin.read(info.filename) for info in zin.infolist()
                 if not info.is_dir()}

    document = parts["word/document.xml"].decode("utf-8")
    fmt = mine_template(document)
    start, end = document.find("<w:tbl>"), document.find("</w:tbl>")
    document = document[:start] + build_table(fmt, groups) + document[end + len("</w:tbl>"):]
    parts["word/document.xml"] = document.encode("utf-8")

    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    rels = HYPERLINK_REL.sub("", rels)
    new_rels = "".join(
        f'<Relationship Id="{g["rel_id"]}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        f'Target="{esc(g["link"])}" TargetMode="External"/>' for g in groups)
    rels = rels.replace("</Relationships>", new_rels + "</Relationships>")
    parts["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in parts.items():
            zout.writestr(name, data)


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--data", default="contribution_data.csv", help="input CSV path")
    ap.add_argument("--link", help="Google Drive link for the File Link column")
    ap.add_argument("--month", help='report month label, e.g. "July 2026" (default: inferred)')
    ap.add_argument("--name", default=DEFAULT_NAME, help="employee name for the filename")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE,
                    help="a previous month's sheet to copy the design from")
    ap.add_argument("--out", help="output .docx path (default: derived from name + month)")
    args = ap.parse_args()

    template_path = Path(args.template)
    if not template_path.is_file():
        sys.exit(f"Template not found: {template_path}")

    entries = load_entries(args.data)

    default_link = args.link
    if not default_link:
        with zipfile.ZipFile(template_path) as z:
            default_link = template_link(z.read("word/_rels/document.xml.rels").decode("utf-8"))
        if not default_link:
            sys.exit("No --link given and the template has no hyperlink to reuse.")
        print(f"note: no --link given, reusing the template's File Link:\n      {default_link}")

    groups = group_entries(entries, default_link)

    month = args.month
    if not month:
        common = Counter((e["day"].year, e["day"].month) for e in entries).most_common(1)[0][0]
        month = datetime(common[0], common[1], 1).strftime("%B %Y")

    out_path = Path(args.out) if args.out else Path(f"{args.name} - {month} - Phoenix Contribution Sheet.docx")
    generate(template_path, out_path, groups)

    total_days = sum(len(g["entries"]) for g in groups)
    print(f"Wrote {out_path}  ({len(groups)} groups, {total_days} work days)")
    for n, g in enumerate(groups, start=1):
        dates = ", ".join(e["date"][:5] for e in g["entries"])
        print(f"  {n:02d}  {g['title']:<20} {dates}")


if __name__ == "__main__":
    main()
