"""
Nozzle CSV → SEO Report Generator (Batch)
==========================================
Folder structure expected:

    customers/
        A. T. Thomas Jewelers/
            prerakit_....csv
            A. T. Thomas Jewelers-SEO-Reports-March-2026.xlsx
        Acme Jewelers/
            prerakit_....csv
            Acme Jewelers-SEO-Reports-March-2026.xlsx
        ...

    output/               ← reports are written here automatically

Each customer sub-folder must contain:
  - exactly one CSV  (the new month's Nozzle export)
  - exactly one XLSX (the previous month's report, used for keyword/city order)

The customer name is taken from the sub-folder name.
Output folder and filename pattern:

    output/
        A._T._Thomas_Jewelers_-_SEO_Reports_April_2026/
            A._T._Thomas_Jewelers_-_SEO_Reports_April_2026.xlsx

USAGE:
    # Batch — process all customers at once (most common)
    python nozzle_to_seo_report.py customers output

    # Single file with explicit name and reference XLSX
    python nozzle_to_seo_report.py <input.csv> output --name "Acme Jewelers" --ref <ref.xlsx>
"""

import sys
import os
import re
import math
import argparse
import pandas as pd

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ─────────────────────────────────────────────────────────────────────────────
# Exact formatting from original report
# ─────────────────────────────────────────────────────────────────────────────




FONT_NAME   = "Calibri"
FONT_SIZE   = 11

HEADER_FILL = PatternFill("solid", fgColor="FFFFFF00")
KW_FILL     = PatternFill("solid", fgColor="FFFFFFFF")
NO_FILL     = PatternFill(fill_type=None)

MEDIUM = Side(style="medium", color="FF000000")
NONE_S = Side(style=None)


def _b(l, r, t, b):
    return Border(left=l, right=r, top=t, bottom=b)


HDR_A  = _b(MEDIUM, MEDIUM, MEDIUM, MEDIUM)
HDR_BE = _b(NONE_S, MEDIUM, MEDIUM, MEDIUM)

DAT_A  = _b(MEDIUM, MEDIUM, NONE_S, MEDIUM)
DAT_BE = _b(NONE_S, MEDIUM, NONE_S, MEDIUM)

CENTER = Alignment(horizontal="center", vertical="center")

COL_B_WIDTH = 57.7142857142857
COL_C_WIDTH = 11.7142857142857

ROW_HEIGHT = 15.75


def make_font():
    return Font(
        name=FONT_NAME,
        size=FONT_SIZE,
        color="FF000000"
    )


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def page_no(rank):
    return math.ceil(rank / 10)


def city_name(loc):
    return str(loc).split(",")[0].strip()


def to_safe(name):
    """
    'Acme Jewelers' → 'Acme_Jewelers'
    """
    return re.sub(r"\s+", "_", name.strip())


def find_csv(folder):
    for f in os.listdir(folder):
        if f.lower().endswith(".csv"):
            return os.path.join(folder, f)
    return None


def find_xlsx(folder):
    for f in os.listdir(folder):
        if f.lower().endswith(".xlsx"):
            return os.path.join(folder, f)
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Core
# ─────────────────────────────────────────────────────────────────────────────

def load_reference_order(ref_xlsx):
    """
    Read keyword order, city order, and city display labels from a reference
    XLSX (e.g. March report).
    Returns:
      kw_order        – list of keywords lowercased, in reference order
      city_order      – list of city names lowercased (before comma), in order
      city_display    – dict mapping lowercase city name → display string from ref
                        e.g. {"lincoln": "Lincoln, NE"}
    """
    from openpyxl import load_workbook as _lw

    wb = _lw(ref_xlsx, read_only=True)
    ws = wb.active

    kw_order     = []
    city_order   = []
    city_display = {}

    for row in ws.iter_rows(values_only=True):
        if row[1] and str(row[1]).strip().lower() == "keywords":
            continue
        kw       = str(row[1]).strip().lower() if row[1] else None
        loc_full = str(row[2]).strip()           if row[2] else None
        city_key = loc_full.split(",")[0].strip().lower() if loc_full else None

        if kw and kw not in kw_order:
            kw_order.append(kw)
        if city_key and city_key not in city_order:
            city_order.append(city_key)
        if city_key and city_key not in city_display:
            city_display[city_key] = loc_full

    return kw_order, city_order, city_display


def build_report(csv_path, customer_name, output_root, ref_xlsx=None):

    df = pd.read_csv(csv_path, low_memory=False)

    required = {
        "phrase",
        "location",
        "top_rank__avg__total__value",
        "requested"
    }

    missing = required - set(df.columns)

    if missing:
        raise ValueError(f"Missing columns: {missing}")

    # ── Month/year from CSV ─────────────────────────────────────────────────

    df["_date"] = pd.to_datetime(
        df["requested"],
        utc=True,
        errors="coerce"
    )

    month_name = df["_date"].dt.strftime("%B").mode()[0]
    year       = str(df["_date"].dt.year.mode()[0])

    # ── Rankings ────────────────────────────────────────────────────────────

    work = df[
        [
            "phrase",
            "location",
            "top_rank__avg__total__value"
        ]
    ].copy()

    work.columns = [
        "keyword",
        "location_raw",
        "rank"
    ]

    work["rank"] = pd.to_numeric(
        work["rank"],
        errors="coerce"
    )

    work = work.dropna(subset=["rank"])

    work["rank"] = work["rank"].astype(int)

    # Extract city only
    work["city"] = work["location_raw"].apply(city_name)

    # Keep BEST rank per keyword + city
    grouped = (
        work.groupby(
            ["keyword", "city"],
            as_index=False
        )["rank"]
        .min()
        .reset_index(drop=True)
    )

    # ── Apply reference keyword + city order ────────────────────────────────
    # If a reference XLSX is supplied, keywords and cities follow its exact
    # sequence.  Unknown keywords / cities are appended alphabetically.

    if ref_xlsx:
        kw_order, city_order, city_display = load_reference_order(ref_xlsx)
    else:
        kw_order     = []
        city_order   = []
        city_display = {}

    kw_index   = {kw: i for i, kw in enumerate(kw_order)}
    city_index = {c:  i for i, c  in enumerate(city_order)}

    kw_unknown   = len(kw_order)
    city_unknown = len(city_order)

    grouped["_kw_pos"]   = grouped["keyword"].apply(
        lambda kw: kw_index.get(kw.strip().lower(), kw_unknown)
    )
    grouped["_city_pos"] = grouped["city"].apply(
        lambda c: city_index.get(c.strip().lower(), city_unknown)
    )

    grouped = (
        grouped
        .sort_values(by=["_kw_pos", "keyword", "_city_pos", "city"])
        .drop(columns=["_kw_pos", "_city_pos"])
        .reset_index(drop=True)
    )

    # Replace plain city name with full display label from reference (e.g. "Lincoln, NE")
    grouped["city"] = grouped["city"].apply(
        lambda c: city_display.get(c.strip().lower(), c)
    )

    # Page number
    grouped["page"] = grouped["rank"].apply(page_no)

    # ── Output paths ────────────────────────────────────────────────────────

    stem = f"{to_safe(customer_name)}_-_SEO_Reports_{month_name}_{year}"

    out_dir = os.path.join(output_root, stem)

    out_path = os.path.join(
        out_dir,
        f"{stem}.xlsx"
    )

    os.makedirs(out_dir, exist_ok=True)

    # ── Build workbook ──────────────────────────────────────────────────────

    wb = Workbook()

    ws = wb.active
    ws.title = "Sheet1"

    ws.column_dimensions["B"].width = COL_B_WIDTH
    ws.column_dimensions["C"].width = COL_C_WIDTH

    headers = [
        "Sr. No.",
        "Keywords",
        "Location",
        "Page No.",
        "Top Rank"
    ]

    # Header row
    for ci, hdr in enumerate(headers, 1):

        c = ws.cell(
            row=1,
            column=ci,
            value=hdr
        )

        c.font = make_font()
        c.fill = HEADER_FILL
        c.alignment = CENTER

        c.border = HDR_A if ci == 1 else HDR_BE

    ws.row_dimensions[1].height = ROW_HEIGHT

    # Data rows
    for i, row in grouped.iterrows():

        r = i + 2

        row_values = [
            i + 1,
            row["keyword"],
            row["city"],
            int(row["page"]),
            int(row["rank"])
        ]

        for ci, val in enumerate(row_values, 1):

            c = ws.cell(
                row=r,
                column=ci,
                value=val
            )

            c.font = make_font()

            c.fill = KW_FILL if ci == 2 else NO_FILL

            c.alignment = CENTER

            c.border = DAT_A if ci == 1 else DAT_BE

        ws.row_dimensions[r].height = ROW_HEIGHT

    wb.save(out_path)

    return (
        out_path,
        month_name,
        year,
        len(grouped)
    )


# ─────────────────────────────────────────────────────────────────────────────
# Run modes
# ─────────────────────────────────────────────────────────────────────────────

def run_batch(input_root, output_root):

    """
    One sub-folder per customer inside input_root (the 'customers' folder).
    Each sub-folder must have one CSV and one XLSX (previous month's report).
    """

    entries = sorted(
        [
            e for e in os.scandir(input_root)
            if e.is_dir()
        ],
        key=lambda e: e.name
    )

    if not entries:
        print(f"No customer sub-folders found in: {input_root}")
        sys.exit(1)

    total = len(entries)

    ok = 0
    fail = 0
    skip = 0

    for idx, entry in enumerate(entries, 1):

        customer_name = entry.name

        csv_path  = find_csv(entry.path)
        ref_xlsx  = find_xlsx(entry.path)

        if not csv_path:
            print(
                f"[{idx}/{total}] SKIP  {entry.name}  (no CSV found)"
            )
            skip += 1
            continue

        if not ref_xlsx:
            print(
                f"[{idx}/{total}] SKIP  {entry.name}  (no reference XLSX found)"
            )
            skip += 1
            continue

        print(f"[{idx}/{total}] {customer_name}")

        try:

            out_path, month, year, n = build_report(
                csv_path,
                customer_name,
                output_root,
                ref_xlsx=ref_xlsx
            )

            print(
                f"         ✓  "
                f"{os.path.basename(os.path.dirname(out_path))}/"
                f"{os.path.basename(out_path)}  "
                f"({n} rows, {month} {year})"
            )

            ok += 1

        except Exception as e:

            print(f"         ✗  FAILED: {e}")

            fail += 1

    print(f"\n{'─' * 60}")
    print(
        f"Done: {ok} generated, "
        f"{skip} skipped, "
        f"{fail} failed  →  {output_root}"
    )


def run_single(csv_path, output_root, name_override=None, ref_xlsx=None):

    """
    Single CSV file.
    """

    if name_override:

        customer_name = name_override

    else:

        customer_name = input("Customer name: ").strip()

        if not customer_name:
            print("Error: name cannot be empty.")
            sys.exit(1)

    out_path, month, year, n = build_report(
        csv_path,
        customer_name,
        output_root,
        ref_xlsx=ref_xlsx
    )

    print(
        f"✓  Saved → {out_path}  "
        f"({n} rows, {month} {year})"
    )


# ─────────────────────────────────────────────────────────────────────────────
# Entry point
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":

    parser = argparse.ArgumentParser(
        description="SEO report generator.",
        epilog=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter
    )

    parser.add_argument(
        "input",
        help="'customers' folder (batch) or a single CSV file"
    )

    parser.add_argument(
        "output",
        help="'output' folder where reports are written"
    )

    parser.add_argument(
        "--name",
        help="Customer name (single file mode only)"
    )

    parser.add_argument(
        "--ref",
        help="Reference XLSX for keyword/city order (single file mode only)"
    )

    args = parser.parse_args()

    os.makedirs(args.output, exist_ok=True)

    if os.path.isdir(args.input):

        run_batch(args.input, args.output)

    elif os.path.isfile(args.input):

        run_single(args.input, args.output, args.name, ref_xlsx=args.ref)

    else:

        print(f"Error: not a file or folder – {args.input}")

        sys.exit(1)