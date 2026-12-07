"""
Makes a corrected copy of "Historical hourly electricity load.xlsx" 

Corrections:
    Right bank   the single-hour errors flagged in 'Data notes (SEI)' (RIGHT_SPIKES) are replaced by
                 the average of the hour before and the hour after.
    Left bank    put on fixed UTC+2 (no daylight saving), like the right bank, the temperature data
                 and the solar/wind availability curves:
                 1. summer-time hours (between the spring and autumn clock changes) are moved one
                    hour earlier; winter hours do not change
                 2. spring: the local hour that does not exist is a filler copy in the file -> dropped
                 3. autumn: the local hour that occurs twice has only one row -> after conversion oneF
                    hour is missing. If that row holds the two hours summed (more than 1.6 x its
                    neighbours) it is split in half; otherwise the missing hour is interpolated.
                 The flagged single-hour error in LEFT_SPIKES is replaced by interpolation.
                 The clock-change hours are taken from the data where they are visible (the filler
                 copy in spring, the summed row in autumn), because the file does not always follow
                 the official rule: the 2021 and 2023 data change at 02:00/03:00 local time, 2024 and
                 2025 at 03:00/04:00. Where the data show nothing, the time zone database is used.

Output sheets (same names and layout as the original, so the FED script needs no changes):
    Right bank                  corrected values
    Left bank                   fixed UTC+2, corrected values (timestamps hh:30, UTC+2)
    Left bank (original, DST)   the original left-bank sheet, unchanged, for reference
    Corrections                 every change made, with the original value
    Data notes (SEI)            unchanged
The original file is not changed.
"""

from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Font

#Settings
LOAD_FILE = r"C:\Users\ehina\OneDrive - SEI\GA GUMA - WP 2 Electricity Resource Adequacy Assessment\Modeling\Data\From Moldelectrica\ERAA MD\6\Historical hourly electricity load.xlsx"
OUT_FILE = r"C:\Users\ehina\OneDrive - SEI\GA GUMA - WP 2 Electricity Resource Adequacy Assessment\Modeling\Data\From SEI US\Historical hourly electricity load_corrected.xlsx"

LEFT_SHEET = "Left bank"
ORIGINAL_LEFT_SHEET = "Left bank (original, DST)"
FIX_SHEET = "Corrections"
LOCAL_TZ = "Europe/Chisinau"     # local clock with daylight saving
# Single-hour errors flagged in 'Data notes (SEI)' (timestamps as in the original file)
RIGHT_SPIKES = {
    ("C", "2025-02-04 18:30"): "spike (~18x neighbours), cell D837 - clear error",
    ("C", "2025-11-20 15:30"): "single-hour dip, cell D7770 - likely metering error",
    ("C", "2025-12-12 03:30"): "single-hour dip, cell D8286 - likely metering error",
}
LEFT_SPIKES = {"2023-09-09 02:30": "spike (~3.8x neighbours), cell F6029 - clear error"}  # local time (DST)
# --------------------------------------------------------------------------


def to_timestamp(v):
    """Excel serial number or datetime -> pandas Timestamp (or None)."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return pd.Timestamp("1899-12-30") + pd.to_timedelta(v, unit="D")
    try:
        return pd.Timestamp(v)
    except (TypeError, ValueError):
        return None


def last_sunday(year, month):
    d = pd.Timestamp(year=year, month=month + 1, day=1) - pd.Timedelta("1D") if month < 12 \
        else pd.Timestamp(year=year, month=12, day=31)
    return d - pd.Timedelta(days=(d.weekday() - 6) % 7)


def tz_transition_hours(year):
    """Local hour that does not exist in spring and local hour that occurs twice in autumn,
    according to the time zone database (fallback if the data do not show them)."""
    hours = pd.date_range(f"{year}-01-01", f"{year + 1}-01-01", freq="h", tz="UTC")
    off = hours.tz_convert(LOCAL_TZ).map(lambda t: t.utcoffset())
    change = [i for i in range(1, len(hours)) if off[i] != off[i - 1]]
    spring = hours[change[0]].tz_convert(LOCAL_TZ).tz_localize(None) - pd.Timedelta("1h")   # skipped hour
    autumn = hours[change[1]].tz_convert(LOCAL_TZ).tz_localize(None)                          # repeated hour
    return spring.floor("h"), autumn.floor("h")


def to_fixed_utc2(times, values, year, fixes):
    """Convert one year of left-bank load from local time with DST to fixed UTC+2.
    The DST hours are taken from the data where they are visible (spring: a filler row that
    repeats the previous value; autumn: a row holding two hours summed), otherwise from the
    time zone database. Returns a Series indexed by every hour of the year (hour start, UTC+2)."""
    s = pd.Series(values, index=pd.DatetimeIndex(times).floor("h"), dtype=float)   # hh:30 -> hour hh
    s = s[~s.index.duplicated()]

    # flagged single-hour errors -> blank (filled by interpolation at the end)
    for ts, why in LEFT_SPIKES.items():
        t = pd.Timestamp(ts).floor("h")
        if t.year == year and t in s.index:
            fixes.append(dict(year=year, time_in_file=pd.Timestamp(ts), value_MW=round(float(s[t]), 3),
                              action=f"flagged error ({why}) -> replaced by interpolation"))
            s[t] = np.nan
    tz_spring, tz_autumn = tz_transition_hours(year)

    # spring: filler row = a row on the last Sunday of March (01:00-04:00) repeating the previous value
    day = last_sunday(year, 3)
    spring, source = None, "time zone database"
    for hh in range(1, 5):
        t = day + pd.Timedelta(hours=hh)
        if t in s.index and t - pd.Timedelta("1h") in s.index and s[t] == s[t - pd.Timedelta("1h")]:
            spring, source = t, "data (filler copy found)"
            break
    if spring is None:
        spring = tz_spring

    # autumn: summed row = a row on the last Sunday of October (01:00-04:00) > 1.6 x its neighbours
    day = last_sunday(year, 10)
    autumn, summed, a_source = None, False, "time zone database"
    for hh in range(1, 5):
        t = day + pd.Timedelta(hours=hh)
        before, after = t - pd.Timedelta("1h"), t + pd.Timedelta("1h")
        if t in s.index and before in s.index and after in s.index and \
                s[t] > 1.6 * np.nanmean([s[before], s[after]]):
            autumn, summed, a_source = t, True, "data (two hours summed in one row)"
            break
    if autumn is None:
        if source.startswith("data"):
            # same clock-change hour as found in spring (the file follows one rule per year)
            autumn = last_sunday(year, 10) + pd.Timedelta(hours=spring.hour)
            a_source = "same clock hour as the spring change in the data"
        else:
            autumn = tz_autumn

    # drop the spring filler row
    if spring in s.index:
        fixes.append(dict(year=year, time_in_file=spring + pd.Timedelta("30min"),
                          value_MW=round(float(s[spring]), 3),
                          action=(f"spring DST: local hour does not exist (filler copy) -> dropped "
                                  f"[hour from {source}]") if source.startswith("data") else
                                 (f"spring DST: local hour does not exist -> dropped [no filler copy "
                                  f"visible in the data; hour from {source} - please check]")))
        s = s.drop(spring)

    # summer time (after the spring jump, up to and including the repeated autumn hour) -> 1 hour earlier
    summer = (s.index > spring) & (s.index <= autumn)
    s.index = s.index.where(~summer, s.index - pd.Timedelta("1h"))
    s = s[~s.index.duplicated()]

    # autumn: one hour is now missing (the second occurrence of the repeated hour)
    full = pd.date_range(f"{year}-01-01", f"{year}-12-31 23:00", freq="h")
    s = s.reindex(full)
    first, second = autumn - pd.Timedelta("1h"), autumn          # in UTC+2
    if summed:
        fixes.append(dict(year=year, time_in_file=autumn + pd.Timedelta("30min"),
                          value_MW=round(float(s[first]), 3),
                          action=f"autumn DST: two hours summed in one row -> split in half "
                                 f"({first:%Y-%m-%d %H:00} and {second:%H:00} UTC+2) [hour from {a_source}]"))
        s[first] = s[second] = s[first] / 2
    for gap in s.index[s.isna()]:
        if gap == second:
            fixes.append(dict(year=year, time_in_file=None, value_MW=None,
                              action=f"missing hour {gap:%Y-%m-%d %H:00} (UTC+2) -> interpolated "
                                     f"[autumn hour from {a_source}]"))
    return s.interpolate(limit=3)


def fix_right_bank(ws, fixes):
    """Replace the flagged single-hour errors in the right-bank sheet by the average of the
    hour before and the hour after (same column)."""
    data = list(ws.iter_rows(values_only=True))
    for (region, ts), why in RIGHT_SPIKES.items():
        target = pd.Timestamp(ts)
        col0 = next(c for c, y in enumerate(data[0]) if isinstance(y, (int, float)) and int(y) == target.year)
        c = next(c for c in range(col0 + 1, col0 + 7)
                 if str(data[1][c]).replace("Region", "").strip() == region)
        for r in range(2, len(data)):
            t = to_timestamp(data[r][col0])
            if t is not None and t.round("min") == target:
                old = data[r][c]
                new = (data[r - 1][c] + data[r + 1][c]) / 2
                ws.cell(r + 1, c + 1, float(new))
                fixes.append(dict(sheet="Right bank", year=target.year, region=region,
                                  cell=ws.cell(r + 1, c + 1).coordinate, time_in_file=target,
                                  value_MW=round(float(old), 3), new_value_MW=round(float(new), 3),
                                  action=f"flagged error ({why}) -> average of hour before and after"))
                break
        else:
            raise ValueError(f"{region} {ts} not found in 'Right bank'")


def main():
    
    wb = openpyxl.load_workbook(LOAD_FILE)
    fixes = []

    # ---- right bank: flagged errors
    fix_right_bank(wb["Right bank"], fixes)

    # -left---  bank: keep the original as reference, build the corrected sheet under the original name
    src = wb[LEFT_SHEET]
    src.title = ORIGINAL_LEFT_SHEET
    data = list(src.iter_rows(values_only=True))
    new = wb.create_sheet(LEFT_SHEET, index=wb.sheetnames.index(ORIGINAL_LEFT_SHEET))
    new.cell(1, 1, "Left bank - fixed UTC+2 (no daylight saving), flagged errors corrected")

    left_fixes = []
    for c, y in enumerate(data[1]):                              # years are in row 2
        if not (isinstance(y, (int, float)) and 2000 < y < 2100):
            continue
        year = int(y)
        times, values = [], []
        for row in data[2:]:
            ts = to_timestamp(row[c])
            v = row[c + 1]
            if ts is not None and isinstance(v, (int, float)):
                times.append(ts)
                values.append(v)
        s = to_fixed_utc2(times, values, year, left_fixes)

        new.cell(2, c + 1, year)
        for i, (hour, value) in enumerate(s.items(), start=3):
            new.cell(i, c + 1, (hour + pd.Timedelta("30min")).to_pydatetime()).number_format = "yyyy-mm-dd hh:mm"
            new.cell(i, c + 2, None if pd.isna(value) else float(value))
        print(f"left bank {year}: {len(times)} rows in file -> {len(s)} hours on fixed UTC+2")
    for f in left_fixes:
        fixes.append(dict(sheet=LEFT_SHEET, region="Left bank", cell=None, new_value_MW=None, **f))

    for col in range(1, new.max_column + 1, 2):
        new.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 18
    new.freeze_panes = "A3"

    # ---- list of corrections
    if FIX_SHEET in wb.sheetnames:
        del wb[FIX_SHEET]
    ws = wb.create_sheet(FIX_SHEET, index=wb.sheetnames.index(ORIGINAL_LEFT_SHEET) + 1)
    heads = ["Sheet", "Year", "Region", "Cell (original file)", "Time in original file",
             "Original value (MW)", "New value (MW)", "Action"]
    for j, h in enumerate(heads, 1):
        ws.cell(1, j, h).font = Font(bold=True)
    for i, f in enumerate(fixes, 2):
        ws.cell(i, 1, f["sheet"])
        ws.cell(i, 2, f["year"])
        ws.cell(i, 3, f["region"])
        ws.cell(i, 4, f["cell"])
        if f["time_in_file"] is not None:
            ws.cell(i, 5, pd.Timestamp(f["time_in_file"]).to_pydatetime()).number_format = "yyyy-mm-dd hh:mm"
        ws.cell(i, 6, f["value_MW"])
        ws.cell(i, 7, f["new_value_MW"])
        ws.cell(i, 8, f["action"])
    for col, width in zip("ABCDEFGH", (11, 7, 10, 18, 20, 18, 15, 100)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"

    wb.save(OUT_FILE)
    print(f"\n{len(fixes)} correction(s) listed in '{FIX_SHEET}'")
    print(f"written {OUT_FILE}")


if __name__ == "__main__":
    main()
