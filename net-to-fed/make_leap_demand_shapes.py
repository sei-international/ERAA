"""
Build LEAP_demand_shapes.xlsx from Historical_hourly_FED_LINEARINTERP.xlsx.

For every region and year it:
  1. reads the hourly final electricity demand (MW)
  2. checks that the timestamps are complete and exactly 1 hour apart
  3. calculates the annual energy (GWh) and the peak hour (MW)
  4. converts the hours to % of that region-year's peak (0..100),
     for a LEAP "Peak Load Shape" (ProfileType 1)
  5. removes 29 February in leap years, so every shape has 8760 values

Output sheets:
  Shapes        - column A = hour 1..8760, one column per shape (e.g. Demand_2025_A)
  Annual totals - annual energy (GWh) and peak (MW) per region and year
  Notes         - how the values were made

"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

# ----- SETTINGS: edit these -----
SOURCE_FILE = Path(r"C:\Users\ehina\Python\net-to-fed\Historical_hourly_FED_LINEARINTERP.xlsx")
OUTPUT_FILE = Path(r"C:\Users\ehina\Python\net-to-fed\LEAP_demand_shapes.xlsx")

RIGHT_SHEET = "Right bank FED"
LEFT_SHEET = "Left bank FED"
YEARS = [2025, 2024, 2023, 2022, 2021]          # order of the year blocks in the source, left to right
RIGHT_REGIONS = ["A", "B", "C", "D", "E", "F"]   # columns after the timestamp in each right-bank block
LEFT_NAME = "LeftBank"                           # shape suffix for the left bank
FIRST_DATA_ROW = 2                               # 0-based row index: rows 0-1 are headers
DECIMALS = 4                                     # rounding of the % values
# --------------------------------


def to_timestamps(col: pd.Series) -> pd.Series:
    """Convert a timestamp column to datetimes. Handles both real dates and
    Excel serial numbers (the 2021 right-bank block is stored as numbers)."""
    numeric = pd.to_numeric(col, errors="coerce")
    if numeric.notna().all():
        ts = pd.Timestamp("1899-12-30") + pd.to_timedelta(numeric, unit="D")
    else:
        ts = pd.to_datetime(col)
    return ts.dt.round("min").reset_index(drop=True)


def check_hourly(ts: pd.Series, label: str) -> None:
    steps = ts.diff().dropna()
    if not (steps == pd.Timedelta("1h")).all():
        raise ValueError(f"{label}: timestamps are not continuous hourly steps")
    expected = 8784 if ts.iloc[0].is_leap_year else 8760
    if len(ts) != expected:
        raise ValueError(f"{label}: found {len(ts)} hours, expected {expected}")


def read_series() -> dict:
    """Return {(year, region): (timestamps, MW values)}."""
    right = pd.read_excel(SOURCE_FILE, RIGHT_SHEET, header=None)
    left = pd.read_excel(SOURCE_FILE, LEFT_SHEET, header=None)
    block = 1 + len(RIGHT_REGIONS)               # timestamp column + region columns
    out = {}

    for j, year in enumerate(YEARS):
        # right bank: one block of columns per year
        c = j * block
        ts_col = right.iloc[FIRST_DATA_ROW:, c].dropna()
        n = len(ts_col)
        ts = to_timestamps(ts_col)
        check_hourly(ts, f"{RIGHT_SHEET} {year}")
        for k, reg in enumerate(RIGHT_REGIONS):
            vals = pd.to_numeric(right.iloc[FIRST_DATA_ROW:FIRST_DATA_ROW + n, c + 1 + k])
            if vals.isna().any():
                raise ValueError(f"{year} {reg}: missing values")
            out[(year, reg)] = (ts, vals.to_numpy())

        # left bank: two columns per year (timestamp, value)
        lts_col = left.iloc[FIRST_DATA_ROW:, 2 * j].dropna()
        lts = to_timestamps(lts_col)
        check_hourly(lts, f"{LEFT_SHEET} {year}")
        lvals = pd.to_numeric(left.iloc[FIRST_DATA_ROW:FIRST_DATA_ROW + len(lts), 2 * j + 1])
        if lvals.isna().any():
            raise ValueError(f"{year} {LEFT_NAME}: missing values")
        out[(year, LEFT_NAME)] = (lts, lvals.to_numpy())

    return out


def build(series: dict):
    shapes, totals = {}, []
    for (year, reg), (ts, mw) in series.items():
        peak = mw.max()
        pct = mw / peak * 100                    # % of peak, using the full year (incl. 29 Feb)
        keep = ~((ts.dt.month == 2) & (ts.dt.day == 29)).to_numpy()
        pct = pct[keep]
        assert len(pct) == 8760, (year, reg, len(pct))
        shapes[f"Demand_{year}_{reg}"] = pct.round(DECIMALS)
        totals.append((year, reg, round(mw.sum() / 1000, 3), round(peak, 2),
                       len(mw), int((mw == 0).sum())))
    return shapes, sorted(totals)


def write(shapes: dict, totals: list) -> None:
    bold, normal = Font(name="Arial", bold=True), Font(name="Arial")
    wb = Workbook()

    ws = wb.active
    ws.title = "Shapes"
    names = sorted(shapes, key=lambda s: (s.split("_")[1], s.split("_")[2]))
    ws.append(["Hour"] + names)
    for h in range(8760):
        ws.append([h + 1] + [float(shapes[nm][h]) for nm in names])
    for cell in ws[1]:
        cell.font = bold
    ws.freeze_panes = "B2"

    t = wb.create_sheet("Annual totals")
    t.append(["Year", "Region", "Annual energy (GWh)", "Peak (MW)",
              "Hours in source", "Hours set to 0 in source"])
    for row in totals:
        t.append([str(row[0]), row[1], float(row[2]), float(row[3]), row[4], row[5]])
    for cell in t[1]:
        cell.font = bold
    t.column_dimensions["C"].width = 20
    t.column_dimensions["F"].width = 22

    n = wb.create_sheet("Notes")
    notes = [
        f"Source: {SOURCE_FILE.name} (sheets '{RIGHT_SHEET}' and '{LEFT_SHEET}').",
        "Shapes sheet: hourly demand as % of that year's and region's peak hour (0..100), "
        "for LEAP 'Peak Load Shape' (ProfileType 1).",
        "Values are computed in Python, not Excel formulas, so the LEAP import script can read them directly.",
        "29 February is removed in leap years so every column has 8760 values. "
        "Annual totals include all hours in the source.",
        "Time zone: as in the source (fixed UTC+2, no daylight saving).",
        f"'{LEFT_NAME}' is the source sheet '{LEFT_SHEET}' (LEAP region 'Left Bank').",
        "Hours set to 0: hours where the source set negative FED to 0.",
        "Check these values against the source before using them in a publication or report.",
    ]
    for line in notes:
        n.append([line])
    n.column_dimensions["A"].width = 120

    for sheet in (t, n):
        for row in sheet.iter_rows():
            for cell in row:
                if not cell.font.bold:
                    cell.font = normal

    wb.save(OUTPUT_FILE)


if __name__ == "__main__":
    series = read_series()
    shapes, totals = build(series)
    write(shapes, totals)
    print(f"Wrote {len(shapes)} shapes to {OUTPUT_FILE}")
    for year, reg, gwh, peak, hours, zeros in totals:
        print(f"{year} {reg:9s} {gwh:10.3f} GWh  peak {peak:8.2f} MW  hours {hours}  zeros {zeros}")
