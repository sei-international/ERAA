"""
Bias-corrected hourly wind capacity factors (CF) for Moldova, following the PECD v4.2 approach.

1. Correction factor per ERA5 cell = GWA2 mean 100 m wind speed / ERA5 mean 100 m wind speed
   (the PECD "Delta Adjustment"; files from the PECD "Weights and masks" widget).
2. ERA5 100 m wind speeds in each cutout are multiplied by these factors, then atlite converts them
   to CF with the V90 power curve. run_regional writes the usual NetCDF + Excel files for LEAP.
3. Comparison with PECD zone MD00 (technology 37): PECD's site selection is replicated
   (cells in MD00, allowed by the wind power regions mask, ranked by bias-adjusted mean wind speed;
   Grade A = best 10 %, Grade B = 10-50 %).

"""

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import xarray as xr
from atlite.resource import get_oedb_windturbineconfig
from assigning_cells_to_regions import load_regions, run_regional

# ---------------------------------------------------------------- settings
BASE = Path(__file__).resolve().parent    
CUTOUT_DIR = BASE.parent / "cutouts"   
REGIONS_FILE = BASE.parent / "Moldova_ERAA_regions_full_partition.geojson"

#Building power curve for the turbine
TURBINE = get_oedb_windturbineconfig(133) # 133 is Vestas V90/2000/GS, which is the same turbine model used in (https://repository.utm.md/bitstream/handle/5014/8142/SIELMEN_2015_p543_546.pdf?sequence=1&isAllowed=y)
TURBINE["hub_height"] = 105   #m, from the paper

V = np.array(TURBINE["V"], dtype=float) #list of wind speeds
POW = np.array(TURBINE["POW"], dtype=float) #list of power at each speed (MW)
keep = V <= 25 #Every point at or below the cut-out speed is True. Anything above 25 is False.

V = np.concatenate(([0.0, 3.99], V[keep], [25.01]))
POW = np.concatenate(([0.0, 0.0], POW[keep], [0.0]))

#Creates new power curve such that below cut in speed (or above cut out) power is 0.
TURBINE["V"], TURBINE["POW"] = V, POW


PECD_DIR = BASE / "pecd"
COMPARE_DIR = BASE / "pecd_comparison"
YEARS = range(2010, 2026)
RUN_ATLITE = True           
CLIM_CHECK_YEARS = range(2010, 2019)   # your years inside the PECD climatology period (2006-2018)

# conversion settings (chosen to be close to PECD for new turbines)
INTERPOLATION = "power"
SMOOTH= False
OUT_DIR = BASE / "wind_cf_corrected_nosmooth_output"          
LOSS_FACTOR = 0.92          
SUMMARY, SEED = "random", 42  # summary columns in the LEAP Excel files (see run_regional)

ZONE = "MD00"                # Moldova in PECD
ZONE_MIN_FRACTION = 0.5      # a cell belongs to MD00 if at least half of it is inside the zone
WPM_ONE_MEANS_RESTRICTED = True   # m_rest = 1 -> cell excluded. CHECK the printed share and the map!


# ---------------------------------------------------------------- PECD files
def find(pattern):
    files = sorted(PECD_DIR.glob(pattern))
    if not files:
        raise FileNotFoundError(f"No file matching {pattern} in {PECD_DIR}")
    return files[0]


def to_yx(da):
    """Rename latitude/longitude to y/x (as in atlite) and make coordinates identical float64."""
    da = da.rename({"latitude": "y", "longitude": "x"})
    da = da.assign_coords(y=np.round(da.y.values.astype("float64"), 4),
                          x=np.round(da.x.values.astype("float64"), 4))
    return da.sortby("y").sortby("x")


def load_pecd_grids():
    e5 = to_yx(xr.open_dataset(find("ANCI_WS100E5-mean*.nc"))["ws100"].load())
    g2 = to_yx(xr.open_dataset(find("ANCI_WS100G2-mean*.nc"))["ws100"].load())
    zone = to_yx(xr.open_dataset(find("ANCI_P2ON-mask*.nc"))["mask"].sel(region=ZONE).load())
    wpm = to_yx(xr.open_dataset(find("ANCI_WPM-mask*.nc"))["m_rest"].load())
    factor = (g2 / e5).rename("factor")
    return e5, g2, zone.drop_vars("region", errors="ignore"), wpm, factor


# ---------------------------------------------------------------- atlite conversion with correction
def make_corrected_cf(factor):
    """Returns a make_cf function for run_regional that applies the PECD factors first."""
    def wind_cf_corrected(cutout):
        f = factor.reindex(y=cutout.data.y, x=cutout.data.x, method="nearest", tolerance=0.01)
        missing = int(f.isnull().sum())
        if missing:
            print(f"  note: {missing} cutout cells have no PECD factor and are left uncorrected")
        cutout.data["wnd100m"] = cutout.data["wnd100m"] * f.fillna(1.0)
        cf = cutout.wind(turbine=TURBINE,
                         interpolation_method=INTERPOLATION,
                         smooth=SMOOTH,
                         add_cutout_windspeed=True,
                         aggregate_time=None)
        return cf * LOSS_FACTOR
    return wind_cf_corrected


# ---------------------------------------------------------------- cell table and site selection
def own_era5_mean():
    """Mean 100 m wind speed of your own cutouts, to check against PECD's ERA5 climatology."""
    yearly = []
    for year in CLIM_CHECK_YEARS:
        with xr.open_dataset(CUTOUT_DIR / f"moldova_era5_{year}.nc") as ds:
            yearly.append(ds["wnd100m"].mean("time").load())
    m = xr.concat(yearly, dim="year").mean("year")
    m = m.assign_coords(y=np.round(m.y.values, 4), x=np.round(m.x.values, 4))
    return m.to_dataframe(name="ws100_own_cutouts").reset_index()[["y", "x", "ws100_own_cutouts"]]


def build_cell_table(e5, g2, zone, wpm, factor, mapping):
    cells = (xr.Dataset({"ws100_era5_pecd": e5, "ws100_gwa2": g2, "factor": factor,
                         "md00_fraction": zone, "wpm_m_rest": wpm})
             .to_dataframe().reset_index())
    if WPM_ONE_MEANS_RESTRICTED:
        cells["allowed"] = cells["wpm_m_rest"] < 0.5
    else:
        cells["allowed"] = cells["wpm_m_rest"] >= 0.5
    cells["in_md00"] = cells["md00_fraction"] >= ZONE_MIN_FRACTION

    m = mapping[["region", "y", "x"]].copy()
    m["y"], m["x"] = m["y"].round(4), m["x"].round(4)
    cells = cells.merge(m, on=["y", "x"], how="left")
    cells = cells.merge(own_era5_mean(), on=["y", "x"], how="left")
    return cells


def select_grades(cells):
    """PECD-style site selection inside MD00: rank allowed cells by bias-adjusted mean wind speed."""
    pool = (cells[cells["in_md00"] & cells["allowed"]]
            .sort_values("ws100_gwa2", ascending=False).reset_index(drop=True))
    n = len(pool)
    n_a = max(1, int(round(0.10 * n)))
    n_b_end = max(n_a + 1, int(round(0.50 * n)))
    pool["grade"] = "-"
    pool.loc[:n_a - 1, "grade"] = "A"
    pool.loc[n_a:n_b_end - 1, "grade"] = "B"
    return pool


# ---------------------------------------------------------------- comparison with PECD
def read_pecd(grade):
    parts = [pd.read_csv(f, comment="#", usecols=["Date", ZONE], parse_dates=["Date"])
             .set_index("Date")[ZONE]
             for f in sorted(PECD_DIR.glob(f"*_37_*ReGr{grade}_*.csv"))]
    return pd.concat(parts).rename(f"pecd_{grade}")


def atlite_group_means(groups):
    """Hourly equal-weight average of corrected atlite CF for each group of cells."""
    out = []
    for year in YEARS:
        with xr.open_dataarray(OUT_DIR / f"cf_wind_corrected_hourly_{year}.nc") as da:
            da = da.assign_coords(y=np.round(da.y.values, 4), x=np.round(da.x.values, 4)).load()
        cols = {}
        for label, grp in groups.items():
            sel = da.sel(y=xr.DataArray(grp["y"].values, dims="cell"),
                         x=xr.DataArray(grp["x"].values, dims="cell"), method="nearest")
            cols[label] = sel.mean("cell").to_pandas()
        out.append(pd.DataFrame(cols))
    df = pd.concat(out)
    df.index = pd.DatetimeIndex(df.index)
    return df


def plot_map(factor, cells, path):
    regions = load_regions(REGIONS_FILE)
    fig, ax = plt.subplots(figsize=(8, 7))
    pm = ax.pcolormesh(factor.x, factor.y, factor.values, shading="nearest", cmap="viridis")
    fig.colorbar(pm, ax=ax, label="correction factor (GWA2 / ERA5 mean wind speed at 100 m)")
    regions.boundary.plot(ax=ax, color="white", linewidth=1)
    excluded = cells[cells["in_md00"] & ~cells["allowed"]]
    ax.scatter(excluded["x"], excluded["y"], marker="x", color="black", s=25,
               label=f"in MD00, excluded by wind mask ({len(excluded)})")
    for grade, colour in (("B", "orange"), ("A", "red")):
        sel = cells[cells["grade"] == grade]
        ax.scatter(sel["x"], sel["y"], color=colour, edgecolor="black", s=45,
                   label=f"Grade {grade} cells ({len(sel)})")
    ax.legend(fontsize=8, loc="lower left")
    ax.set_title("PECD wind speed correction and Grade A/B cells (MD00)")
    ax.set_xlabel("longitude")
    ax.set_ylabel("latitude")
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)


# ---------------------------------------------------------------- main
def main():
    COMPARE_DIR.mkdir(exist_ok=True)
    e5, g2, zone, wpm, factor = load_pecd_grids()

    if RUN_ATLITE:
        run_regional(make_cf=make_corrected_cf(factor), name="wind_corrected", years=YEARS,
                     cutout_dir=CUTOUT_DIR, out_dir=OUT_DIR, regions_file=REGIONS_FILE,
                     attrs={"turbine": "Vestas V90/2000/GS (OEP id 133)",
                            "hub_height_m": TURBINE["hub_height"],
                            "bias_correction": "PECD v4.2 delta method: ws100 x (GWA2 mean / ERA5 mean)",
                            "smoothing": str(SMOOTH),
                            "loss_factor": LOSS_FACTOR},
                     summary=SUMMARY, seed=SEED)

    mapping = pd.read_csv(OUT_DIR / "cell_region_mapping.csv")
    cells = build_cell_table(e5, g2, zone, wpm, factor, mapping)
    pool = select_grades(cells)
    cells = cells.merge(pool[["y", "x", "grade"]], on=["y", "x"], how="left")

    md = cells[cells["in_md00"]]
    print(f"\nCells in {ZONE}: {len(md)}, allowed by wind mask: {int(md['allowed'].sum())} "
          f"({100 * md['allowed'].mean():.0f} %)")
    if md["allowed"].mean() < 0.3:
        print("  WARNING: most cells are excluded - the meaning of m_rest may be reversed. "
              "Check the map and set WPM_ONE_MEANS_RESTRICTED = False if needed.")
    print(f"Grade A cells: {(cells['grade'] == 'A').sum()}, Grade B cells: {(cells['grade'] == 'B').sum()}")

    by_region = (cells.dropna(subset=["region"]).groupby("region")
                 [["ws100_own_cutouts", "ws100_era5_pecd", "ws100_gwa2", "factor"]].mean())
    print("\nMean wind speed (m/s) and correction factor by region:")
    print(by_region.round(2).to_string())

    groups = {"atlite_grade_A": cells[cells["grade"] == "A"],
              "atlite_grade_B": cells[cells["grade"] == "B"],
              "atlite_all_your_regions": cells.dropna(subset=["region"])}
    atl = atlite_group_means(groups)
    df = pd.concat([atl, read_pecd("A"), read_pecd("B")], axis=1).dropna()

    summary = df.groupby(df.index.year).mean()
    summary.loc["all years"] = df.mean()
    print("\nMean CF by year:")
    print(summary.round(3).to_string())
    print(f"\nHighest hourly CF, atlite grade B: {df['atlite_grade_B'].max():.3f} "
          f"(PECD: {df['pecd_B'].max():.3f})")

    a, p = df["atlite_grade_B"], df["pecd_B"]
    timing = pd.Series({"no shift": a.corr(p), "PECD shifted +1 h": a.corr(p.shift(1)),
                        "PECD shifted -1 h": a.corr(p.shift(-1))}, name="correlation_grade_B")

    yearly_corr = pd.DataFrame({
        "corr_A": df.groupby(df.index.year).apply(lambda d: d["atlite_grade_A"].corr(d["pecd_A"])),
        "corr_B": df.groupby(df.index.year).apply(lambda d: d["atlite_grade_B"].corr(d["pecd_B"])),
    })
    print("\nHourly correlation per year:")
    print(yearly_corr.round(3).to_string())




    
    print("\nHourly correlation, grade B:")
    print(timing.round(3).to_string())

    out = COMPARE_DIR / "corrected_atlite_vs_PECD_MD00.xlsx"
    with pd.ExcelWriter(out) as xw:
        yearly_corr.round(4).to_excel(xw, sheet_name="hourly_corr_by_year")
        summary.round(4).to_excel(xw, sheet_name="mean_cf_by_year")
        timing.round(4).to_frame().to_excel(xw, sheet_name="timing_check")
        df.groupby(df.index.month).mean().round(4).rename_axis("month").to_excel(xw, sheet_name="monthly")
        df.groupby(df.index.hour).mean().round(4).rename_axis("hour_utc").to_excel(xw, sheet_name="diurnal_utc")
        by_region.round(3).to_excel(xw, sheet_name="factors_by_region")
        cells.round(4).to_excel(xw, sheet_name="cells", index=False)
    plot_map(factor, cells, COMPARE_DIR / "correction_factor_and_grades_map.png")
    print(f"\nWritten: {out}")


if __name__ == "__main__":
    main()
