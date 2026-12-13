"""Stock KPI report: messy stock CSV in, Excel dashboard out.

Usage:
    python stock_report.py                       # uses input/stock_export.csv
    python stock_report.py path/to/export.csv    # any other export

Free to run: Python 3.9+ and openpyxl (see requirements.txt).
All sample data in input/ is made up for this demo.
"""
from __future__ import annotations

import csv
import re
import sys
import zipfile
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = Path(__file__).resolve().parent
DEFAULT_INPUT = HERE / "input" / "stock_export.csv"
ALIASES_FILE = HERE / "input" / "location_aliases.csv"
DEFAULT_OUTPUT = HERE / "output" / "stock_kpi_dashboard.xlsx"

# Column names in the export -> our field names. Add a client's own headers here.
HEADER_MAP = {
    "sku": "sku", "article no": "sku", "artikelnr": "sku",
    "product": "product", "name": "product", "artikel": "product",
    "category": "category", "kategorie": "category",
    "location": "location", "store": "location", "filiale": "location", "lager": "location",
    "qty": "qty", "quantity": "qty", "menge": "qty", "bestand": "qty",
    "unit cost": "unit_cost", "cost": "unit_cost", "ek": "unit_cost", "einkaufspreis": "unit_cost",
    "reorder point": "reorder_point", "min stock": "reorder_point", "mindestbestand": "reorder_point",
}
REQUIRED = ["sku", "product", "category", "location", "qty", "unit_cost", "reorder_point"]

LOW, OUT, OK, NO_RP = "Low stock", "Out of stock", "OK", "No reorder point"


# ---------------------------------------------------------------- cleaning
def parse_number(raw: str) -> float | None:
    """Read '4,99', '€ 5,60', '1.095,00' or '5.60'. Return None if unreadable.

    Rule: if both '.' and ',' appear, the last one is the decimal mark.
    A lone ',' is a decimal comma. A lone '.' is a decimal point.
    """
    text = re.sub(r"[€\s]|EUR", "", (raw or "").strip(), flags=re.I)
    if not text:
        return None
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def location_key(raw: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[-_]", " ", (raw or "").strip().lower()))


def load_aliases(path: Path = ALIASES_FILE) -> dict[str, str]:
    if not path.exists():
        return {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        return {location_key(r["alias"]): r["location"].strip() for r in csv.DictReader(f)}


def read_export(path: Path, aliases: dict[str, str] | None = None):
    """Return (clean_rows, issues, raw_row_count)."""
    aliases = load_aliases() if aliases is None else aliases
    text = path.read_text(encoding="utf-8-sig")
    dialect = csv.Sniffer().sniff(text.splitlines()[0], delimiters=";,\t")
    reader = csv.reader(text.splitlines(), dialect)

    header = next(reader)
    fields = [HEADER_MAP.get(h.strip().lower()) for h in header]
    missing = [r for r in REQUIRED if r not in fields]
    if missing:
        raise SystemExit(f"Missing columns in {path.name}: {', '.join(missing)}. "
                         "Add your header names to HEADER_MAP in stock_report.py.")

    rows, issues, seen, raw_count, comma_decimals = [], [], set(), 0, 0
    for line_no, values in enumerate(reader, start=2):
        raw_count += 1
        rec = {f: (v.strip() if v else "") for f, v in zip(fields, values) if f}

        def note(field, original, action):
            issues.append({"line": line_no, "field": field, "original": original, "action": action})

        if not any(values) or not any(v.strip() for v in values):
            note("(row)", "", "Removed: empty row")
            continue
        if rec.get("sku", "").upper() in {"TOTAL", "SUM", "SUMME", "GESAMT"}:
            note("(row)", ";".join(values), "Removed: export total row (we recalculate totals)")
            continue

        key = tuple(v.strip() for v in values)
        if key in seen:
            note("(row)", ";".join(values), "Removed: exact duplicate of an earlier row")
            continue
        seen.add(key)

        sku = rec["sku"].upper()
        if sku != values[fields.index("sku")]:
            note("sku", values[fields.index("sku")], f"Trimmed / upper-cased to {sku}")

        loc_raw = values[fields.index("location")]
        loc = aliases.get(location_key(loc_raw))
        if loc is None:
            loc = location_key(loc_raw).title()
            note("location", loc_raw, f"Unknown location, kept as '{loc}'. Add it to location_aliases.csv")
        elif loc != loc_raw:
            note("location", loc_raw, f"Mapped to '{loc}'")

        qty = parse_number(rec["qty"])
        if qty is None:
            note("qty", rec["qty"], "Removed: quantity unreadable. Re-count this item")
            continue
        if qty < 0:
            note("qty", rec["qty"], "Negative stock set to 0. Check the count")
            qty = 0.0
        if rec["qty"] != values[fields.index("qty")]:
            note("qty", values[fields.index("qty")], "Trimmed spaces")

        cost = parse_number(rec["unit_cost"])
        if cost is None:
            note("unit_cost", rec["unit_cost"], "Removed: unit cost unreadable")
            continue
        if re.fullmatch(r"\d+,\d+", rec["unit_cost"]):
            comma_decimals += 1  # plain '4,99': summarised in one line below
        elif not re.fullmatch(r"\d+(\.\d+)?", rec["unit_cost"]):
            note("unit_cost", rec["unit_cost"], f"Read as {cost:.2f}")

        rp = parse_number(rec["reorder_point"])
        if rp is None:
            note("reorder_point", rec["reorder_point"], "Missing: line not checked for low stock")

        rows.append({"sku": sku, "product": rec["product"], "category": rec["category"],
                     "location": loc, "qty": qty, "unit_cost": cost, "reorder_point": rp})
    if comma_decimals:
        issues.insert(0, {"line": "all", "field": "unit_cost", "original": "e.g. 4,25",
                          "action": f"{comma_decimals} prices with a decimal comma read as numbers"})
    return rows, issues, raw_count


# ---------------------------------------------------------------- KPIs (Python reference)
def status(row) -> str:
    if row["qty"] <= 0:
        return OUT
    if row["reorder_point"] is None:
        return NO_RP
    return LOW if row["qty"] <= row["reorder_point"] else OK


def compute_kpis(rows):
    by_loc: dict[str, dict] = {}
    for r in rows:
        d = by_loc.setdefault(r["location"], {"units": 0.0, "value": 0.0, LOW: 0, OUT: 0})
        d["units"] += r["qty"]
        d["value"] += r["qty"] * r["unit_cost"]
        s = status(r)
        if s in (LOW, OUT):
            d[s] += 1
    return {
        "stock_value": round(sum(r["qty"] * r["unit_cost"] for r in rows), 2),
        "units": sum(r["qty"] for r in rows),
        "skus": len({r["sku"] for r in rows}),
        "lines": len(rows),
        "low": sum(status(r) == LOW for r in rows),
        "out": sum(status(r) == OUT for r in rows),
        "no_rp": sum(status(r) == NO_RP for r in rows),
        "by_location": {k: {**v, "value": round(v["value"], 2)} for k, v in by_loc.items()},
    }


# ---------------------------------------------------------------- workbook
FONT = "Arial"
NAVY, GREY, LIGHT = "1F3A5F", "6B7280", "F3F5F8"
EUR = '"€ "#,##0.00'
INT = "#,##0"
thin = Side(style="thin", color="D9DEE5")


def _style(cell, size=10, bold=False, color="000000", fill=None, fmt=None, align=None):
    cell.font = Font(name=FONT, size=size, bold=bold, color=color)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        cell.number_format = fmt
    if align:
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)


def build_workbook(rows, issues, raw_count, source_name, out_path: Path):
    k = compute_kpis(rows)
    cached: dict[tuple[str, str], object] = {}  # (sheet, cell) -> value shown before recalculation
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True

    # --- Clean_Data
    cd = wb.active
    cd.title = "Clean_Data"
    headers = ["SKU", "Product", "Category", "Location", "Qty", "Unit cost (€)",
               "Reorder point", "Stock value (€)", "Status"]
    cd.append(headers)
    rows_sorted = sorted(rows, key=lambda r: (r["location"], r["sku"]))
    for i, r in enumerate(rows_sorted, start=2):
        cd.append([r["sku"], r["product"], r["category"], r["location"], r["qty"],
                   r["unit_cost"], r["reorder_point"],
                   f"=E{i}*F{i}",
                   f'=IF(E{i}<=0,"{OUT}",IF(G{i}="","{NO_RP}",IF(E{i}<=G{i},"{LOW}","{OK}")))'])
        cached[("Clean_Data", f"H{i}")] = round(r["qty"] * r["unit_cost"], 2)
        cached[("Clean_Data", f"I{i}")] = status(r)
    last = len(rows_sorted) + 1
    for row in cd.iter_rows(min_row=1, max_row=last):
        for c in row:
            _style(c, bold=c.row == 1, color="FFFFFF" if c.row == 1 else "000000")
    for i in range(2, last + 1):
        cd[f"E{i}"].number_format = INT
        cd[f"F{i}"].number_format = EUR
        cd[f"G{i}"].number_format = INT
        cd[f"H{i}"].number_format = EUR
        for col in "EFG":  # inputs the client may correct by hand: blue text
            cd[f"{col}{i}"].font = Font(name=FONT, size=10, color="0000FF")
    tbl = Table(displayName="StockLines", ref=f"A1:I{last}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    cd.add_table(tbl)
    red = PatternFill("solid", fgColor="FADBD8")
    amber = PatternFill("solid", fgColor="FDEBD0")
    cd.conditional_formatting.add(f"I2:I{last}", CellIsRule(operator="equal", formula=[f'"{OUT}"'], fill=red))
    cd.conditional_formatting.add(f"I2:I{last}", CellIsRule(operator="equal", formula=[f'"{LOW}"'], fill=amber))
    for col, w in zip("ABCDEFGHI", [11, 30, 13, 15, 8, 14, 14, 16, 18]):
        cd.column_dimensions[col].width = w
    cd.freeze_panes = "A2"
    note_row = last + 2
    cd[f"A{note_row}"] = ("Blue cells are inputs you may correct by hand; Stock value and Status "
                          "recalculate. Low stock = 0 < Qty <= Reorder point. Out of stock = Qty <= 0.")
    _style(cd[f"A{note_row}"], size=9, color=GREY)

    rng = lambda col: f"Clean_Data!${col}$2:${col}${last}"  # noqa: E731

    # --- Dashboard
    ds = wb.create_sheet("Dashboard", 0)
    ds.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGH", [2, 22, 14, 18, 14, 13, 14, 2]):
        ds.column_dimensions[col].width = w
    ds["B2"] = "Stock KPI Dashboard"
    _style(ds["B2"], size=18, bold=True, color=NAVY)
    removed = raw_count - len(rows)
    ds["B3"] = (f"Fictional demo data · {source_name} · refreshed {date.today():%d %b %Y} · "
                f"{removed} rows removed (see Data_Issues)")
    _style(ds["B3"], size=9, color=GREY)

    tiles = [
        ("B", "Stock value (cost)", f"=SUM({rng('H')})", k["stock_value"], EUR),
        ("C", "Units on hand", f"=SUM({rng('E')})", k["units"], INT),
        ("D", "Products (SKUs)",
         f'=SUMPRODUCT(({rng("A")}<>"")/COUNTIF({rng("A")},{rng("A")}&""))', k["skus"], INT),
        ("E", "Low stock lines", f'=COUNTIF({rng("I")},"{LOW}")', k["low"], INT),
        ("F", "Out of stock lines", f'=COUNTIF({rng("I")},"{OUT}")', k["out"], INT),
        ("G", "No reorder point", f'=COUNTIF({rng("I")},"{NO_RP}")', k["no_rp"], INT),
    ]
    tile_colors = {"E": "B45309", "F": "B91C1C"}
    for col, label, formula, value, fmt in tiles:
        ds[f"{col}5"] = label
        _style(ds[f"{col}5"], size=9, color=GREY, fill=LIGHT, align="center")
        ds[f"{col}6"] = formula
        _style(ds[f"{col}6"], size=16, bold=True, color=tile_colors.get(col, NAVY), fill=LIGHT,
               fmt=fmt, align="center")
        cached[("Dashboard", f"{col}6")] = value
    ds.row_dimensions[5].height = 26
    ds.row_dimensions[6].height = 34

    ds["B8"] = "Stock by location"
    _style(ds["B8"], size=12, bold=True, color=NAVY)
    loc_headers = ["Location", "Units", "Stock value (€)", "Share of value", "Low stock", "Out of stock"]
    for j, h in enumerate(loc_headers):
        c = ds.cell(row=9, column=2 + j, value=h)
        _style(c, bold=True, color="FFFFFF", fill=NAVY, align="center" if j else "left")
    locs = sorted(k["by_location"].items(), key=lambda kv: -kv[1]["value"])
    first = 10
    for n, (loc, d) in enumerate(locs):
        r = first + n
        total_row = first + len(locs)
        cells = [
            (loc, None, None),
            (f"=SUMIFS({rng('E')},{rng('D')},B{r})", d["units"], INT),
            (f"=SUMIFS({rng('H')},{rng('D')},B{r})", d["value"], EUR),
            (f"=IF($D${total_row}=0,0,D{r}/$D${total_row})", d["value"] / k["stock_value"], "0.0%"),
            (f'=COUNTIFS({rng("D")},B{r},{rng("I")},"{LOW}")', d[LOW], INT),
            (f'=COUNTIFS({rng("D")},B{r},{rng("I")},"{OUT}")', d[OUT], INT),
        ]
        for j, (val, cache, fmt) in enumerate(cells):
            c = ds.cell(row=r, column=2 + j, value=val)
            _style(c, fmt=fmt, align="right" if j else "left")
            c.border = Border(bottom=thin)
            if cache is not None:
                cached[("Dashboard", c.coordinate)] = cache
    t = first + len(locs)
    ds[f"B{t}"] = "Total"
    for j, (col, cache, fmt) in enumerate([("C", k["units"], INT), ("D", k["stock_value"], EUR),
                                           ("E", 1.0, "0.0%"), ("F", k["low"], INT), ("G", k["out"], INT)]):
        ds[f"{col}{t}"] = f"=SUM({col}{first}:{col}{t - 1})"
        _style(ds[f"{col}{t}"], bold=True, fmt=fmt, align="right")
        cached[("Dashboard", f"{col}{t}")] = cache
    _style(ds[f"B{t}"], bold=True)

    chart = BarChart()
    chart.type = "col"  # horizontal ("bar") charts written by openpyxl crash Apple Numbers
    chart.title = "Stock value by location (€)"
    chart.style = 10
    chart.roundedCorners = False
    chart.legend = None
    chart.add_data(Reference(ds, min_col=4, min_row=first, max_row=t - 1), titles_from_data=False)
    chart.set_categories(Reference(ds, min_col=2, min_row=first, max_row=t - 1))
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.majorGridlines = None
    chart.series[0].graphicalProperties.solidFill = NAVY
    chart.height, chart.width = 6.5, 16.0
    ds.add_chart(chart, f"B{t + 2}")

    # Reorder list: lines needing action, rebuilt on each refresh
    rl = t + 18
    ds[f"B{rl}"] = "Reorder list (rebuilt on each refresh)"
    _style(ds[f"B{rl}"], size=12, bold=True, color=NAVY)
    for j, h in enumerate(["Product", "SKU", "Location", "Qty", "Reorder point", "Status"]):
        c = ds.cell(row=rl + 1, column=2 + j, value=h)
        _style(c, bold=True, color="FFFFFF", fill=NAVY, align="center" if j > 2 else "left")
    action = sorted((r for r in rows if status(r) in (LOW, OUT)),
                    key=lambda r: (status(r) != OUT, r["location"], r["product"]))
    for n, r in enumerate(action, start=rl + 2):
        vals = [r["product"], r["sku"], r["location"], r["qty"], r["reorder_point"], status(r)]
        for j, v in enumerate(vals):
            c = ds.cell(row=n, column=2 + j, value=v)
            _style(c, fmt=INT if j in (3, 4) else None, align="right" if j in (3, 4) else "left",
                   color="B91C1C" if v == OUT else ("B45309" if v == LOW else "000000"))
            c.border = Border(bottom=thin)

    # --- Data_Issues
    di = wb.create_sheet("Data_Issues")
    di.append(["Line in CSV", "Field", "Original value", "What was done"])
    for x in issues:
        di.append([x["line"], x["field"], x["original"], x["action"]])
    for row in di.iter_rows():
        for c in row:
            _style(c, bold=c.row == 1, color="FFFFFF" if c.row == 1 else "000000",
                   fill=NAVY if c.row == 1 else None)
    for col, w in zip("ABCD", [11, 14, 46, 62]):
        di.column_dimensions[col].width = w
    di.freeze_panes = "A2"

    # --- How_to_refresh
    hr = wb.create_sheet("How_to_refresh")
    hr.sheet_view.showGridLines = False
    hr.column_dimensions["B"].width = 100
    steps = [
        ("Refresh next week in 3 steps", 14, True),
        ("1. Export your stock list from the till / shop system as CSV.", 10, False),
        ("2. Save it as  input/stock_export.csv  (replace the old file; keep the name).", 10, False),
        ("3. Double-click  refresh.command  (Mac) or  refresh.bat  (Windows). "
         "A new output/stock_kpi_dashboard.xlsx is written in a few seconds.", 10, False),
        ("", 10, False),
        ("New shop location or a new spelling?  Add one line to input/location_aliases.csv.", 10, False),
        ("Different column names in your export?  They are mapped in HEADER_MAP at the top of stock_report.py.", 10, False),
        ("Every change made to your data is listed on the Data_Issues sheet, so nothing is fixed silently.", 10, False),
    ]
    for n, (text, size, bold) in enumerate(steps, start=2):
        hr[f"B{n}"] = text
        _style(hr[f"B{n}"], size=size, bold=bold, color=NAVY if bold else "000000")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    _write_cached_values(out_path, wb, cached)
    return k


def _write_cached_values(path: Path, wb, cached):
    """Store the Python-computed results next to each formula.

    openpyxl saves formulas without results, so file previews (Finder, Drive, GitHub
    download preview) would show empty cells. Excel still recalculates on open
    (fullCalcOnLoad), so these values are only a first view, never the source of truth.
    """
    sheet_files = {ws.title: f"xl/worksheets/sheet{i}.xml" for i, ws in enumerate(wb.worksheets, 1)}
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for sheet, part in sheet_files.items():
        xml = parts[part].decode("utf-8")
        for (s, ref), value in cached.items():
            if s != sheet:
                continue
            pat = re.compile(rf'<c r="{ref}"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>|'
                             rf'<c r="{ref}"([^>]*)><f>(.*?)</f></c>')
            m = pat.search(xml)
            if not m:
                raise RuntimeError(f"formula cell {sheet}!{ref} not found while caching")
            attrs = m.group(1) if m.group(1) is not None else m.group(3)
            formula = m.group(2) if m.group(2) is not None else m.group(4)
            if isinstance(value, str):
                new = f'<c r="{ref}"{attrs} t="str"><f>{formula}</f><v>{escape(value)}</v></c>'
            else:
                new = f'<c r="{ref}"{attrs}><f>{formula}</f><v>{value:g}</v></c>' if float(value).is_integer() \
                    else f'<c r="{ref}"{attrs}><f>{formula}</f><v>{value!r}</v></c>'
            xml = xml[:m.start()] + new + xml[m.end():]
        parts[part] = xml.encode("utf-8")
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    tmp.replace(path)


def main(argv):
    src = Path(argv[1]) if len(argv) > 1 else DEFAULT_INPUT
    rows, issues, raw_count = read_export(src)
    k = build_workbook(rows, issues, raw_count, src.name, DEFAULT_OUTPUT)
    print(f"Read {raw_count} rows from {src.name}: kept {len(rows)}, logged {len(issues)} fixes.")
    print(f"Stock value € {k['stock_value']:,.2f} · units {k['units']:,.0f} · SKUs {k['skus']} · "
          f"low {k['low']} · out {k['out']} · no reorder point {k['no_rp']}")
    for loc, d in sorted(k["by_location"].items(), key=lambda kv: -kv[1]["value"]):
        print(f"  {loc:<14} units {d['units']:>5,.0f}   € {d['value']:>9,.2f}   low {d[LOW]}  out {d[OUT]}")
    print(f"Saved {DEFAULT_OUTPUT.relative_to(HERE)}")


if __name__ == "__main__":
    main(sys.argv)
