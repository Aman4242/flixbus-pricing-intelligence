"""
FlixBus Competitive Pricing Intelligence Engine
================================================
Identifies FlixBus routes priced significantly above or below
the market median compared to competitors on the same route,
bus category, and departure time window.

Usage:
    python pricing_analysis.py

Outputs:
    data/processed/pricing_flags_full.csv       — all FlixBus buses with flags
    data/processed/pricing_flags_report.xlsx    — colour-coded Excel (flagged only)

Configuration (edit below):
    OUR_OPERATOR    : Name of our operator in the dataset
    THRESHOLD       : Price difference threshold for flagging (default 15%)
    MIN_COMPARABLES : Minimum competitor count to trust a benchmark
"""

import os
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
DATA_PATH       = "data/raw/dataset.xlsx"   # swap to pd.read_csv if CSV
OUTPUT_DIR      = "data/processed"
OUR_OPERATOR    = "Flixbus"
THRESHOLD       = 0.15   # ±15%
MIN_COMPARABLES = 3


# ─────────────────────────────────────────────
# STEP 1 — LOAD DATA
# ─────────────────────────────────────────────
def load_data(path: str) -> pd.DataFrame:
    """Load dataset from Excel or CSV."""
    print(f"Loading data from: {path}")
    if path.endswith(".csv"):
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path)
    print(f"  → Loaded {len(df):,} rows × {len(df.columns)} columns")
    return df


# ─────────────────────────────────────────────
# STEP 2 — IDENTIFY OUR OPERATOR
# ─────────────────────────────────────────────
def tag_operator(df: pd.DataFrame, operator: str) -> pd.DataFrame:
    """Add a boolean column flagging our buses vs competitors."""
    df = df.copy()
    df["Is Ours"] = df["Operator"] == operator
    print(f"\nOperator split:")
    print(f"  {operator} (ours):    {df['Is Ours'].sum():,}")
    print(f"  Competitors: {(~df['Is Ours']).sum():,}")
    return df


# ─────────────────────────────────────────────
# STEP 3 — FEATURE ENGINEERING
# ─────────────────────────────────────────────
def classify_bus_category(row) -> str:
    """
    Derive a standardised bus category from AC/Seater/Sleeper flags.
    Ensures apples-to-apples comparison (don't benchmark AC Sleeper vs Non-AC).
    """
    ac    = row.get("Is AC", 0) == 1
    seat  = row.get("Is Seater", 0) == 1
    sleep = row.get("Is Sleeper", 0) == 1
    if ac and seat and sleep: return "AC Seater/Sleeper"
    if ac and sleep:          return "AC Sleeper"
    if ac and seat:           return "AC Seater"
    if seat or sleep:         return "Non-AC"
    return "Other"


def get_time_bucket(time_str) -> str:
    """
    Bucket departure time into 4 windows.
    Demand patterns differ by time; grouping prevents cross-window comparison.
    """
    if pd.isna(time_str):
        return "Unknown"
    try:
        hour = int(str(time_str).split(":")[0])
        if  5 <= hour < 12: return "Morning"
        if 12 <= hour < 17: return "Afternoon"
        if 17 <= hour < 21: return "Evening"
        return "Night"   # 21:00–04:59
    except Exception:
        return "Unknown"


def engineer_features(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["Bus Category"] = df.apply(classify_bus_category, axis=1)
    df["Time Bucket"]  = df["Departure Time"].apply(get_time_bucket)
    print(f"\nBus Category distribution:\n{df['Bus Category'].value_counts().to_string()}")
    print(f"\nTime Bucket distribution:\n{df['Time Bucket'].value_counts().to_string()}")
    return df


# ─────────────────────────────────────────────
# STEP 4 — SIMILARITY GROUPS
# ─────────────────────────────────────────────
def build_similarity_groups(df: pd.DataFrame) -> pd.DataFrame:
    """
    Combine Route + Category + Time into a single comparison key.
    Only buses sharing all three dimensions are treated as competitors.
    """
    df = df.copy()
    df["Similarity Group"] = (
        df["Route Number"].astype(str) + " | " +
        df["Bus Category"] + " | " +
        df["Time Bucket"]
    )
    print(f"\nUnique similarity groups: {df['Similarity Group'].nunique():,}")
    return df


# ─────────────────────────────────────────────
# STEP 5 — COMPETITOR BENCHMARK
# ─────────────────────────────────────────────
def compute_benchmark(df: pd.DataFrame) -> pd.DataFrame:
    """
    Compute median (and supporting stats) of competitor prices per group.
    Our own buses are excluded to avoid circular pricing.
    Uses median (not mean) to resist luxury outlier distortion.
    """
    competitors = df[~df["Is Ours"]].copy()
    benchmark = (
        competitors
        .groupby("Similarity Group")["Weighted Average Price"]
        .agg(
            Competitor_Median="median",
            Competitor_Mean="mean",
            Competitor_Min="min",
            Competitor_Max="max",
            Competitor_Count="count",
        )
        .reset_index()
    )
    print(f"\nBenchmark groups computed: {len(benchmark):,}")
    return benchmark


# ─────────────────────────────────────────────
# STEP 6 — PRICE DIFFERENCE & FLAGS
# ─────────────────────────────────────────────
def assign_flag(row, threshold: float, min_comparables: int) -> str:
    count = row["Competitor_Count"]
    pct   = row["Price Diff (%)"]
    if pd.isna(count) or count == 0:      return "No Comparables"
    if count < min_comparables:           return "Insufficient Data"
    if pct > threshold:                   return "TOO HIGH"
    if pct < -threshold:                  return "TOO LOW"
    return "FAIR"


def compute_flags(
    df: pd.DataFrame,
    benchmark: pd.DataFrame,
    threshold: float,
    min_comparables: int,
) -> pd.DataFrame:
    our = df[df["Is Ours"]].copy()
    our = our.merge(benchmark, on="Similarity Group", how="left")

    our["Price Diff (₹)"] = our["Weighted Average Price"] - our["Competitor_Median"]
    our["Price Diff (%)"] = our["Price Diff (₹)"] / our["Competitor_Median"]
    our["Flag"] = our.apply(
        assign_flag, axis=1, threshold=threshold, min_comparables=min_comparables
    )

    print(f"\nFlag summary:")
    print(our["Flag"].value_counts().to_string())
    actionable = our["Flag"].isin(["TOO HIGH", "TOO LOW"]).sum()
    print(f"\nTotal actionable (TOO HIGH + TOO LOW): {actionable:,}")
    return our


# ─────────────────────────────────────────────
# STEP 7 — COMPARABLE BUS DETAIL
# ─────────────────────────────────────────────
def get_comparable_summary(group: str, competitors: pd.DataFrame, top_n: int = 4) -> str:
    """Build an auditable string showing which competitors drove the benchmark."""
    comps = competitors[competitors["Similarity Group"] == group][
        ["Operator", "Bus Type", "Departure Time", "Weighted Average Price", "Total Ratings"]
    ].copy().sort_values("Weighted Average Price")

    if comps.empty:
        return "None"

    shown = comps.head(top_n) if len(comps) <= top_n else pd.concat([comps.head(2), comps.tail(2)])
    suffix = f" (showing 4 of {len(comps)})" if len(comps) > top_n else ""

    lines = [
        f"{r['Operator']} | {r['Departure Time']} | ₹{r['Weighted Average Price']:.0f} | ★{r['Total Ratings']}"
        for _, r in shown.iterrows()
    ]
    return "\n".join(lines) + suffix


def attach_comparables(our: pd.DataFrame, df: pd.DataFrame) -> pd.DataFrame:
    competitors = df[~df["Is Ours"]].copy()
    print("\nBuilding comparable bus summaries…")
    our = our.copy()
    our["Comparable Buses"] = our["Similarity Group"].apply(
        lambda g: get_comparable_summary(g, competitors)
    )
    return our


# ─────────────────────────────────────────────
# STEP 8 — SELECT & SORT OUTPUT COLUMNS
# ─────────────────────────────────────────────
RENAME_MAP = {
    "Route Number":          "Route",
    "Operator":              "Operator",
    "Bus Type":              "Bus Type",
    "Departure Time":        "Departure Time",
    "Similarity Group":      "Similarity Group",
    "Weighted Average Price": "Our Price (₹)",
    "Competitor_Median":     "Median Competitor Price (₹)",
    "Competitor_Count":      "No. of Comparables",
    "Price Diff (₹)":        "Price Diff (₹)",
    "Price Diff (%)":        "Price Diff (%)",
    "Flag":                  "Flag",
    "Comparable Buses":      "Comparable Buses",
    "Total Ratings":         "Our Rating",
    "Number of Reviews":     "Our Reviews",
    "Available Seats":       "Available Seats",
}

FLAG_ORDER = {"TOO HIGH": 0, "TOO LOW": 1, "FAIR": 2, "Insufficient Data": 3, "No Comparables": 4}


def prepare_output(our: pd.DataFrame) -> pd.DataFrame:
    cols = [c for c in RENAME_MAP if c in our.columns]
    out  = our[cols].copy().rename(columns=RENAME_MAP)
    out["_sort_flag"] = out["Flag"].map(FLAG_ORDER).fillna(99)
    out["_sort_diff"] = out["Price Diff (%)"].abs()
    out = out.sort_values(["_sort_flag", "_sort_diff"], ascending=[True, False])
    out = out.drop(columns=["_sort_flag", "_sort_diff"])
    return out


# ─────────────────────────────────────────────
# STEP 9 — EXPORT
# ─────────────────────────────────────────────
def _border():
    s = Side(style="thin", color="DDDDDD")
    return Border(left=s, right=s, top=s, bottom=s)


def export_csv(output: pd.DataFrame, path: str) -> None:
    output.to_csv(path, index=False)
    print(f"Saved CSV → {path}  ({len(output):,} rows)")


def export_excel_report(output: pd.DataFrame, path: str) -> None:
    """Write a formatted Excel report for flagged buses + summary sheet."""
    flagged = output[output["Flag"].isin(["TOO HIGH", "TOO LOW"])].copy()
    col_order = [c for c in RENAME_MAP.values() if c in flagged.columns]
    flagged = flagged[col_order]

    WIDTHS = {
        "Route": 10, "Operator": 12, "Bus Type": 28, "Departure Time": 14,
        "Similarity Group": 32, "Our Price (₹)": 14,
        "Median Competitor Price (₹)": 22, "No. of Comparables": 16,
        "Price Diff (₹)": 14, "Price Diff (%)": 13, "Flag": 13,
        "Comparable Buses": 60, "Our Rating": 10, "Our Reviews": 13, "Available Seats": 15,
    }

    wb = Workbook()

    # ── Sheet 1: Flagged Buses ──────────────────
    ws = wb.active
    ws.title = "Flagged Buses"
    ws.sheet_view.showGridLines = False

    for ci, col in enumerate(flagged.columns, 1):
        cell = ws.cell(row=1, column=ci, value=col)
        cell.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
        cell.fill      = PatternFill("solid", start_color="1F3864")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = _border()
    ws.row_dimensions[1].height = 30

    for ri, row in enumerate(flagged.itertuples(index=False), 2):
        rd = dict(zip(flagged.columns, row))
        bg = "FCE4D6" if rd.get("Flag") == "TOO HIGH" else "E2EFDA"  # red / green
        for ci, col in enumerate(flagged.columns, 1):
            val  = rd[col]
            cell = ws.cell(row=ri, column=ci)
            if col == "Price Diff (%)" and not pd.isna(val):
                cell.value         = val
                cell.number_format = "0.0%;(0.0%)"
            elif col in ("Our Price (₹)", "Median Competitor Price (₹)", "Price Diff (₹)") and not pd.isna(val):
                cell.value         = val
                cell.number_format = '₹#,##0.00'
            else:
                cell.value = str(val) if not pd.isna(val) else ""
            cell.font      = Font(name="Calibri", size=9)
            cell.fill      = PatternFill("solid", start_color=bg)
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=(col == "Comparable Buses"),
                horizontal="left",
            )
            cell.border = _border()
        ws.row_dimensions[ri].height = 40

    for ci, col in enumerate(flagged.columns, 1):
        ws.column_dimensions[get_column_letter(ci)].width = WIDTHS.get(col, 15)

    # ── Sheet 2: Summary ───────────────────────
    ws2 = wb.create_sheet("Summary")
    ws2.sheet_view.showGridLines = False
    summary_rows = [
        ("Metric", "Value"),
        ("Total FlixBus buses analysed",  len(output)),
        ("Unique similarity groups",       output["Similarity Group"].nunique()),
        ("Flagged: TOO HIGH",             (output["Flag"] == "TOO HIGH").sum()),
        ("Flagged: TOO LOW",              (output["Flag"] == "TOO LOW").sum()),
        ("FAIR (within ±15%)",            (output["Flag"] == "FAIR").sum()),
        ("Insufficient data (<3 comps)",  (output["Flag"] == "Insufficient Data").sum()),
        ("No comparables found",          (output["Flag"] == "No Comparables").sum()),
        ("Flagging threshold",            f"±{int(THRESHOLD*100)}%"),
        ("Min comparables required",      MIN_COMPARABLES),
        ("Benchmark metric",              "Median competitor price"),
        ("Our operator",                  OUR_OPERATOR),
    ]
    for ri, (k, v) in enumerate(summary_rows, 1):
        for ci, val in enumerate((k, v), 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            if ri == 1:
                cell.font = Font(bold=True, color="FFFFFF", name="Calibri")
                cell.fill = PatternFill("solid", start_color="1F3864")
            else:
                bg = "F2F2F2" if ri % 2 == 0 else "FFFFFF"
                cell.fill = PatternFill("solid", start_color=bg)
                cell.font = Font(name="Calibri", size=10)
            cell.border    = _border()
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws2.row_dimensions[ri].height = 22
    ws2.column_dimensions["A"].width = 38
    ws2.column_dimensions["B"].width = 22

    wb.save(path)
    print(f"Saved Excel report → {path}  ({len(flagged):,} flagged rows)")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    df         = load_data(DATA_PATH)
    df         = tag_operator(df, OUR_OPERATOR)
    df         = engineer_features(df)
    df         = build_similarity_groups(df)
    benchmark  = compute_benchmark(df)
    our        = compute_flags(df, benchmark, THRESHOLD, MIN_COMPARABLES)
    our        = attach_comparables(our, df)
    output     = prepare_output(our)

    csv_path   = os.path.join(OUTPUT_DIR, "pricing_flags_full.csv")
    xlsx_path  = os.path.join(OUTPUT_DIR, "pricing_flags_report.xlsx")
    export_csv(output, csv_path)
    export_excel_report(output, xlsx_path)

    print("\n✅ Pipeline complete.")


if __name__ == "__main__":
    main()
