"""

THIS CODE IS NOT USED-- it is vestigal and meant to show one option when interpolating distributed capacity.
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
            solar_MW(y), wind_MW(y) installed DISTRIBUTED capacity in year y, see distributed_capacity():

                1. distributed part of the NECP national totals:
                       NECP_distributed(y) = NECP(y) x DISTRIBUTED_SHARE
                   (shares from RES.xlsx: distribution / (transmission + distribution))
                2. interpolation between two sourced anchor years, following the shape of step 1:
                       cap(y) = cap_2022 + (cap_2025 - cap_2022) x
                                [NECP_dist(y) - NECP_dist(2022)] / [NECP_dist(2025) - NECP_dist(2022)]
                       cap(2021) = cap_2022 x NECP_dist(2021) / NECP_dist(2022)
"""

#Imports
from pathlib import Path
import openpyxl
import pandas as pd

#Settings and global variables

BASE = Path(__file__).resolve().parent
CF_ROOT = BASE.parent / "RES availability curves"
SOLAR_DIR = CF_ROOT / "solar_cf_output"
WIND_DIR = CF_ROOT / "windcf_output"
SOLAR_CF = "solar_cf_by_region_{year}.xlsx"
WIND_CF = "wind_cf_by_region_{year}.xlsx"

LOAD_FILE= Path(r"C:\Users\ehina\OneDrive - SEI\GA GUMA - WP 2 Electricity Resource Adequacy Assessment\Modeling\Data\From SEI US\Historical hourly electricity load_corrected.xlsx")
RES_FILE = BASE / "RES.xlsx"
DL_DIR = Path(r"C:\Users\ehina\OneDrive - SEI\GA GUMA - WP 2 Electricity Resource Adequacy Assessment\Modeling\Data\From SEI US\Transmission and distribution losses")
DL_PATTERN = "Moldova electricity T&D losses*.xlsx"   
OUT_FILE_FED = BASE / "Historical_hourly_electricity_load_FED.xlsx"
YEARS = [2021, 2022, 2023, 2024, 2025]

# NECP national installed capacity (MW), transmission + distribution (RES.xlsx, sheet 'NECP')
NECP_SOLAR = {2021: 19.9, 2022: 68.1, 2023: 199.9, 2024: 395.4, 2025: 430.3}    # PV including prosumers
NECP_WIND = {2021: 87.6, 2022: 105.9, 2023: 121.3, 2024: 160.8, 2025: 160.8}    # wind power plants

# Share of installed capacity that is distribution-connected (RES.xlsx, 'Connected in 2026'):
# distribution / (transmission + distribution)
SOLAR_DISTRIBUTED_SHARE = 0.7006    # 590.21 / 842.42 MW
WIND_DISTRIBUTED_SHARE = 0.6689     # 156.27 / 233.61 MW

# Sourced distributed capacity (MW) that fixes the level of the interpolation
SOLAR_ANCHORS = {2022: 89.0, 2025: 590.21}     # 2022: Deliverable 3, Table 3-1; 2025: RES.xlsx distribution total
WIND_ANCHORS = {2022: 88.76, 2025: 156.27}

RIGHT_REGIONS = ["A", "B", "C", "D", "E", "F"]
# --------------------------------------------------------------------------

def fed(net, dl, dg):
    """Governing equation: FED = Net * (1 - DL) + DG."""
    fed = (net * (1 - dl)) + dg
    return fed

def distributed_capacity(necp, share, anchors):
    """Installed distributed capacity (MW) per year.
    1. Break out the distributed part of the NECP national totals: NECP(y) x share.
    2. Interpolate between the two anchor years along that shape."""
    necp_dist = {y: v * share for y, v in necp.items()}           # step 1
    y0, y1 = sorted(anchors)                                        # 2022, 2025
    a, b = anchors[y0], anchors[y1]
    cap = {}
    for y, v in necp_dist.items():                                  # step 2
        if y < y0:
            cap[y] = a * v / necp_dist[y0]
        else:
            cap[y] = a + (b - a) * (v - necp_dist[y0]) / (necp_dist[y1] - necp_dist[y0])
    return necp_dist, cap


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


def read_shares():
    """Regional shares of distributed solar (K) and wind (L) capacity."""
    ws = openpyxl.load_workbook(RES_FILE, data_only=True)["Connected in 2026"]
    solar, wind = {}, {}
    for row in range(3, 9):
        name = str(ws.cell(row, 6).value).replace("Region", "").strip()    # column F
        solar[name] = float(ws.cell(row, 11).value)                         # column K
        wind[name] = float(ws.cell(row, 12).value)                          # column L
    return solar, wind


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


def main():
    solar_share_r, wind_share_r = read_shares()
    dl_file = find_dl_file()
    print("distribution loss file:", dl_file)
    dl_rates = read_distribution_loss(dl_file)
    print("distribution loss rates:", dl_rates)

    solar_necp_dist, solar_mw = distributed_capacity(NECP_SOLAR, SOLAR_DISTRIBUTED_SHARE, SOLAR_ANCHORS)
    wind_necp_dist, wind_mw = distributed_capacity(NECP_WIND, WIND_DISTRIBUTED_SHARE, WIND_ANCHORS)
    print("\ndistributed capacity (MW): NECP x share  ->  interpolated between anchors")
    for y in YEARS:
        print(f"  {y}: solar {solar_necp_dist[y]:6.1f} -> {solar_mw[y]:6.1f} | "
              f"wind {wind_necp_dist[y]:6.1f} -> {wind_mw[y]:6.1f}")

    wb = openpyxl.load_workbook(LOAD_FILE)      # values are replaced in this copy; saved as a new file
    rb, lb = wb["Right bank"], wb["Left bank"]

    diag = []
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
                                     solar_share_r[reg], wind_share_r[reg])
            net_sum = fed_sum = dg_sum = 0.0
            neg_net = neg_fed = 0
            for row in range(3, rb.max_row + 1):
                ts = to_timestamp(rb.cell(row, col0).value)
                net = rb.cell(row, c).value
                if ts is None or not isinstance(net, (int, float)):
                    continue
                dg = dg_hourly.get(ts.floor("h"), 0.0)
                value = fed(net, dl, dg)
                rb.cell(row, c).value = float(value)
                net_sum += net
                fed_sum += value
                dg_sum += dg
                neg_net += net < 0
                neg_fed += value < 0
            diag.append(dict(year=year, region=reg, DL=dl, net_GWh=net_sum / 1000, DG_GWh=dg_sum / 1000,
                             FED_GWh=fed_sum / 1000, neg_hours_net=neg_net, neg_hours_FED=neg_fed))

        # ---- left bank: no distributed capacity (DG = 0)
        dl_left = 0.0
        lcol = next(c for c in range(1, lb.max_column + 1)
                    if isinstance(lb.cell(2, c).value, (int, float)) and int(lb.cell(2, c).value) == year)
        net_sum = fed_sum = 0.0
        for row in range(3, lb.max_row + 1):
            net = lb.cell(row, lcol + 1).value
            if isinstance(net, (int, float)):
                value = fed(net, dl_left, 0.0)
                lb.cell(row, lcol + 1).value = float(value)
                net_sum += net
                fed_sum += value
        diag.append(dict(year=year, region="Left bank", DL=dl_left, net_GWh=net_sum / 1000, DG_GWh=0.0,
                         FED_GWh=fed_sum / 1000, neg_hours_net=0, neg_hours_FED=0))

    wb.save(OUT_FILE_FED)
    print()
    print(pd.DataFrame(diag).round(4).to_string(index=False))
    print(f"\nwritten {OUT_FILE_FED}")


if __name__ == "__main__":
    main()
