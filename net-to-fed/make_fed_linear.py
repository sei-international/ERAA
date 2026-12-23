"""
The purpose of this script is to convert the NET hourly regional electricity load in
"Historical_hourly_electricity_load.xlsx" to "Final Energy Demand."

The provided "net" values already include distribution losses, so we need to remove them.

To determine the Final Energy Demand, we can therefore employ the following governing equation:

For every hour h of year y in region r:
    FED(h,r,y) = [Net(h,r,y) * (1 - DL(y))] + DG(h,r,y)

    where:
        DL(y): distribution loss for year y
               values provided in "Moldova electricity T&D losses 2020–2025 (official sources).xlsx"
        DG(h,r,y) = solar_MW(y) x solar_CF(h,r,y) x solar_share_r  +  wind_MW(y) x wind_CF(h,r,y) x wind_share_r

            solar_CF, wind_CF       mean hourly capacity factors of the region's grid cells
                                    (calculated in a different script, stored in the capacity factor files)
            solar_share_r,          region's share of distributed capacity
            wind_share_r            (RES.xlsx, 'Connected in 2026', columns K and L)
            solar_MW(y), wind_MW(y) installed DISTRIBUTED capacity in year y, see linear_capacity():
                straight line between the two sourced anchor years (2022 and 2025):
                       cap(y) = cap_2022 + (y - 2022) * (cap_2025 - cap_2022) / (2025 - 2022)
                2021 lies outside the anchors so we set it using CAPACITY_2021

Hours where FED comes out negative are set to 0 in the output and listed in the sheet
"FED set to 0" (with the original value).
"""


#Imports
from pathlib import Path
import openpyxl
import pandas as pd
from openpyxl.styles import Font

#Settings and global variables

BASE = Path(__file__).resolve().parent
CF_ROOT = BASE.parent / "RES availability curves"
SOLAR_DIR = CF_ROOT / "solar_cf_output"
WIND_DIR = CF_ROOT / "wind_cf_corrected_nosmooth_output"
SOLAR_CF = "solar_cf_by_region_{year}.xlsx"
WIND_CF = "wind_corrected_cf_by_region_{year}.xlsx"

LOAD_FILE = Path(r"C:\Users\ehina\OneDrive - SEI\GA GUMA - WP 2 Electricity Resource Adequacy Assessment\Modeling\Data\From SEI US\Historical hourly electricity load_corrected.xlsx")
DL_DIR = Path(r"C:\Users\ehina\OneDrive - SEI\GA GUMA - WP 2 Electricity Resource Adequacy Assessment\Modeling\Data\From SEI US\Transmission and distribution losses")
DL_PATTERN = "Moldova electricity T&D losses*.xlsx"
OUT_FILE_FED = BASE / "Historical_hourly_FED_LINEARINTERP.xlsx"
YEARS = [2021, 2022, 2023, 2024, 2025]

# Sourced distributed capacity (MW) - the straight line runs through these two points
SOLAR_ANCHORS = {2022: 89.0, 2025: 590.21}     # 2022: Deliverable 3, Table 3-1; 2025: RES.xlsx distribution total
WIND_ANCHORS = {2022: 88.76, 2025: 156.27}

# Region's share of distributed capacity (RES.xlsx, 'Connected in 2026', columns K and L)
SOLAR_SHARES = {
    "A": 0.220751936,
    "B": 0.03071788,
    "C": 0.414208502,
    "D": 0.18756036,
    "E": 0.061605191,
    "F": 0.085156131,
}
WIND_SHARES = {
    "A": 0.365137262,
    "B": 0.072566711,
    "C": 0.328725923,
    "D": 0.118384847,
    "E": 0.04351443,
    "F": 0.071670826,
}

# 2021 is before the first anchor. None = extend the straight line back (never below 0);
# or enter a value in MW to use instead.
CAPACITY_2021 = {"solar": 13.9, "wind": None}   # solar: NECP 2021 total (19.9 MW) x distributed share (70.06%)

RIGHT_REGIONS = ["A", "B", "C", "D", "E", "F"]
ZERO_SHEET = "FED set to 0"
RIGHT_OUT = "Right bank FED"       # output sheet names
LEFT_OUT = "Left bank FED"
DROP_SHEETS = ["Left bank (original, DST)", "Corrections", "Data notes (SEI)"]   # not written to the output
DROP_COLUMNS = ("AJ", "AL")      # Right bank, 2021 block: old total (AJ), typed total (AK), difference (AL) -> removed

# One worked example of the FED calculation is printed for this region and hour (UTC+2, hour start)
EXAMPLE_REGION = "Left bank"                  # "A" ... "F", or "Left bank"
EXAMPLE_HOUR = "2024-01-01 00:00"   
# --------------------------------------------------------------------------

def fed(net, dl, dg):
    """Governing equation: FED = Net * (1 - DL) + DG."""
    fed = (net * (1 - dl)) + dg
    return fed

def linear_capacity(anchors, years, value_2021=None):
    """Installed distributed capacity (MW) per year on a straight line through the two anchors.
    2021 (before the first anchor) uses value_2021 if given; otherwise the line is extended
    back, but never below 0."""
    y0, y1 = sorted(anchors)                         # 2022, 2025
    a, b = anchors[y0], anchors[y1]
    slope = (b - a) / (y1 - y0)                      # MW added per year
    cap = {}
    for y in years:
        cap[y] = max(0.0, a + slope * (y - y0))
    if value_2021 is not None:
        cap[2021] = value_2021
    return cap


def calculate_dg(cf_solar, cf_wind, solar_mw, wind_mw, solar_share_r, wind_share_r):
    """Hourly distributed generation (MW) of one region in one year:
    DG = solar_MW x solar_CF x solar_share + wind_MW x wind_CF x wind_share."""
    DG = (solar_mw * cf_solar * solar_share_r) + (wind_mw * cf_wind * wind_share_r)
    return DG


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


def read_cf_year(folder, pattern, year, column):
    """Hourly capacity factor per region from the summary column `column`
    ('regional_avg_cf' for solar, 'random_cell_cf' for wind), indexed by local UTC+2 hour,
    covering the local year (stitched from this and the previous file)."""
    parts = []
    for y in (year - 1, year):
        path = folder / pattern.format(year=y)
        if not path.exists():
            if y == year:
                raise FileNotFoundError(f"{path} not found")
            print(f"  {path.name} not found - first 2 local hours of {year} set to 0")
            continue
        tabs = pd.read_excel(path, sheet_name=None)
        df = pd.DataFrame({tab: d[column].values for tab, d in tabs.items()},
                          index=pd.to_datetime(next(iter(tabs.values()))["time_local_UTC+2"]))
        parts.append(df)
    cf = pd.concat(parts)
    cf = cf[~cf.index.duplicated()]
    full = pd.date_range(f"{year}-01-01", f"{year}-12-31 23:00", freq="h")
    return cf.reindex(full).fillna(0.0)


def find_dl_file():
    """Path of the loss file in DL_DIR (first .xlsx whose name matches DL_PATTERN)."""
    matches = sorted(DL_DIR.glob(DL_PATTERN))
    if not matches:
        raise FileNotFoundError(f"no file matching '{DL_PATTERN}' in {DL_DIR}")
    return matches[0]


def read_distribution_loss(path):
    """Dictionary {year: distribution loss rate as a fraction}, e.g. {2021: 0.0752, ...}."""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]   # first sheet
    year_col = loss_col = header_row = None

    for row in ws.iter_rows():
        for cell in row:
            text = str(cell.value)
            if text == "Year":
                year_col = cell.column
                header_row = cell.row
            elif text == "Distribution loss, average (%)":
                loss_col = cell.column

    # Read the values below the headings: {year: loss rate}
    loss_rates = {}
    for r in range(header_row + 1, ws.max_row + 1):  # iterate over the rows below the header
        year = ws.cell(r, year_col).value
        if year is None:                              # first empty cell = end of the table
            break
        loss = ws.cell(r, loss_col).value
        loss_rates[int(year)] = float(str(loss).replace(",", ".")) / 100   # converts entry to fraction
    return loss_rates


def print_example(region, hour, net, dl, solar_mw, wind_mw, cf_solar, cf_wind, value_before, value_after):
    """Print every input and step of the FED calculation for one region and hour."""
    s_share, w_share = SOLAR_SHARES.get(region, 0.0), WIND_SHARES.get(region, 0.0)   # left bank: no DG -> 0
    s_reg, w_reg = solar_mw * s_share, wind_mw * w_share            # regional installed capacity (MW)
    dg_s, dg_w = s_reg * cf_solar, w_reg * cf_wind
    rows = [
        ("Net load (corrected load file)", "Net", net, "MW"),
        ("Distribution loss rate", "DL", dl, "fraction"),
        ("Distributed solar capacity, national", "solar_MW", solar_mw, "MW"),
        ("Region's share of distributed solar", "solar_share", s_share, "fraction"),
        ("Distributed solar capacity, region", "solar_MW x solar_share", s_reg, "MW"),
        ("Solar availability factor", "solar_CF", cf_solar, "0-1"),
        ("Distributed solar generation", "solar_MW x solar_CF x solar_share", dg_s, "MW"),
        ("Distributed wind capacity, national", "wind_MW", wind_mw, "MW"),
        ("Region's share of distributed wind", "wind_share", w_share, "fraction"),
        ("Distributed wind capacity, region", "wind_MW x wind_share", w_reg, "MW"),
        ("Wind availability factor", "wind_CF", cf_wind, "0-1"),
        ("Distributed wind generation", "wind_MW x wind_CF x wind_share", dg_w, "MW"),
        ("Distributed generation", "DG = solar + wind", dg_s + dg_w, "MW"),
        ("Net without distribution losses", "Net x (1 - DL)", net * (1 - dl), "MW"),
        ("Final energy demand", "FED = Net x (1 - DL) + DG", value_before, "MW"),
    ]
    if value_after != value_before:
        rows.append(("Final energy demand, written to output", "negative -> set to 0", value_after, "MW"))
    table = pd.DataFrame(rows, columns=["Quantity", "Formula / symbol", "Value", "Unit"])
    table["Value"] = table["Value"].map(lambda v: f"{v:,.4f}")
    print(f"\nExample FED calculation - Region {region}, {hour:%Y-%m-%d %H:%M}-{hour + pd.Timedelta('1h'):%H:%M} (UTC+2)")
    print(table.to_string(index=False))
    print()


def finalize_sheets(wb):
    """Remove the sheets that are not FED results and rename the two FED sheets."""
    for name in DROP_SHEETS:
        if name in wb.sheetnames:
            del wb[name]
    wb["Right bank"].title = RIGHT_OUT
    wb["Left bank"].title = LEFT_OUT
    # 2021 block: remove the old total / difference columns AJ-AL (they are not FED values)
    first, last = (openpyxl.utils.column_index_from_string(col) for col in DROP_COLUMNS)
    wb[RIGHT_OUT].delete_cols(first, last - first + 1)


def write_zero_sheet(wb, zeroed):
    """Sheet listing every hour where FED was negative and has been set to 0."""
    ws = wb.create_sheet(ZERO_SHEET)
    headers = ["Year", "Region", "Sheet", "Cell", "Hour (UTC+2)", "Net (MW)", "DG (MW)",
               "Distribution loss rate", "FED before (MW)", "FED after (MW)"]
    for j, h in enumerate(headers, 1):
        ws.cell(1, j, h).font = Font(bold=True)
    for i, z in enumerate(zeroed, 2):
        for j, key in enumerate(["year", "region", "sheet", "cell", "hour", "net", "dg", "dl",
                                 "fed_before", "fed_after"], 1):
            ws.cell(i, j, z[key])
    if not zeroed:
        ws.cell(2, 1, "No negative FED values - nothing was set to 0.")
    ws.freeze_panes = "A2"
    for col, width in zip("ABCDEFGHIJ", (8, 8, 12, 8, 18, 12, 12, 20, 16, 14)):
        ws.column_dimensions[col].width = width

def main():
    dl_file = find_dl_file()
    print("distribution loss file:", dl_file)
    dl_rates = read_distribution_loss(dl_file)
    print("distribution loss rates:", dl_rates)

    solar_mw = linear_capacity(SOLAR_ANCHORS, YEARS, CAPACITY_2021["solar"])
    wind_mw = linear_capacity(WIND_ANCHORS, YEARS, CAPACITY_2021["wind"])
    print("\ndistributed capacity (MW), linear between anchors:")
    for y in YEARS:
        print(f"  {y}: solar {solar_mw[y]:6.1f} | wind {wind_mw[y]:6.1f}")

    wb = openpyxl.load_workbook(LOAD_FILE)      # values are replaced in this copy; saved as a new file
    rb, lb = wb["Right bank"], wb["Left bank"]

    diag, zeroed = [], []
    example_hour = pd.Timestamp(EXAMPLE_HOUR)
    for year in YEARS:
        print(f"{year}: reading capacity factors ...")
        cf_s = read_cf_year(SOLAR_DIR, SOLAR_CF, year, "regional_avg_cf")
        cf_w = read_cf_year(WIND_DIR, WIND_CF, year, "random_cell_cf")
        dl = dl_rates[year]

        # ---- right bank: find the year block (year in row 1, region names in row 2)
        col0 = next(c for c in range(1, rb.max_column + 1)
                    if isinstance(rb.cell(1, c).value, (int, float)) and int(rb.cell(1, c).value) == year)
        reg_cols = {}
        for c in range(col0 + 1, col0 + 7):
            reg_cols[str(rb.cell(2, c).value).replace("Region", "").strip()] = c

        for reg in RIGHT_REGIONS:
            c = reg_cols[reg]
            dg_hourly = calculate_dg(cf_s[reg], cf_w[reg], solar_mw[year], wind_mw[year],
                                     SOLAR_SHARES[reg], WIND_SHARES[reg])
            net_sum = fed_sum = dg_sum = 0.0
            neg_net = n_zeroed = 0
            for row in range(3, rb.max_row + 1):
                ts = to_timestamp(rb.cell(row, col0).value)
                net = rb.cell(row, c).value
                if ts is None or not isinstance(net, (int, float)):
                    continue
                dg = dg_hourly.get(ts.floor("h"), 0.0)
                value = fed(net, dl, dg)
                value_before = value
                if value < 0:                         # negative FED is not possible -> set to 0
                    zeroed.append(dict(year=year, region=reg, sheet=RIGHT_OUT,
                                       cell=rb.cell(row, c).coordinate,
                                       hour=ts.floor("h").strftime("%Y-%m-%d %H:%M"),
                                       net=round(net, 4), dg=round(float(dg), 4), dl=dl,
                                       fed_before=round(float(value), 4), fed_after=0.0))
                    value = 0.0
                    n_zeroed += 1
                if reg == EXAMPLE_REGION and ts.floor("h") == example_hour:
                    print_example(reg, example_hour, net, dl, solar_mw[year], wind_mw[year],
                                  float(cf_s[reg].get(example_hour, 0.0)), float(cf_w[reg].get(example_hour, 0.0)),
                                  float(value_before), float(value))
                rb.cell(row, c).value = float(value)
                net_sum += net
                fed_sum += value
                dg_sum += dg
                neg_net += net < 0
            diag.append(dict(year=year, region=reg, DL=dl, net_GWh=net_sum / 1000, DG_GWh=dg_sum / 1000,
                             FED_GWh=fed_sum / 1000, neg_hours_net=neg_net, FED_set_to_0=n_zeroed))

        # LEFT BANK: no distributed capacity (DG = 0); same distribution loss rate as the right bank
        dl_left = dl
        lcol = next(c for c in range(1, lb.max_column + 1)
                    if isinstance(lb.cell(2, c).value, (int, float)) and int(lb.cell(2, c).value) == year)
        net_sum = fed_sum = 0.0
        n_zeroed = 0
        for row in range(3, lb.max_row + 1):
            net = lb.cell(row, lcol + 1).value
            if isinstance(net, (int, float)):
                value = fed(net, dl_left, 0.0)
                value_before = value
                if value < 0:
                    zeroed.append(dict(year=year, region="Left bank", sheet=LEFT_OUT,
                                       cell=lb.cell(row, lcol + 1).coordinate,
                                       hour=str(lb.cell(row, lcol).value), net=round(net, 4), dg=0.0,
                                       dl=dl_left, fed_before=round(float(value), 4), fed_after=0.0))
                    value = 0.0
                    n_zeroed += 1
                ts = to_timestamp(lb.cell(row, lcol).value)
                if EXAMPLE_REGION == "Left bank" and ts is not None and ts.floor("h") == example_hour:
                    print_example("Left bank", example_hour, net, dl_left, 0.0, 0.0, 0.0, 0.0,
                                  float(value_before), float(value))
                lb.cell(row, lcol + 1).value = float(value)
                net_sum += net
                fed_sum += value
        diag.append(dict(year=year, region="Left bank", DL=dl_left, net_GWh=net_sum / 1000, DG_GWh=0.0,
                         FED_GWh=fed_sum / 1000, neg_hours_net=0, FED_set_to_0=n_zeroed))

    finalize_sheets(wb)
    write_zero_sheet(wb, zeroed)
    wb.save(OUT_FILE_FED)
    print()
    print(pd.DataFrame(diag).round(4).to_string(index=False))
    print(f"\n{len(zeroed)} negative FED value(s) set to 0 - listed in sheet '{ZERO_SHEET}'")
    print(f"written {OUT_FILE_FED}")


if __name__ == "__main__":
    main()

