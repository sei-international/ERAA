"""
Convert the four PECD ancillary NetCDF files to one Excel workbook.

Sheets:
  all_cells             one row per grid cell with all four values side by side
  <file>_grid           the values as a map (rows = latitude, columns = longitude)
The P2ON mask has 215 zones; only MD00 is exported (change ZONE to export another one).
"""

from pathlib import Path

import numpy as np
import pandas as pd
import xarray as xr

BASE = Path(__file__).resolve().parent
PECD_DIR = BASE / "pecd"
OUT = BASE / "pecd_comparison" / "pecd_ancillary_files.xlsx"
ZONE = "MD00"

FILES = {                                   # short name: (file pattern, variable)
    "era5_ws100": ("ANCI_WS100E5-mean*.nc", "ws100"),
    "gwa2_ws100": ("ANCI_WS100G2-mean*.nc", "ws100"),
    "md00_share": ("ANCI_P2ON-mask*.nc", "mask"),
    "wind_mask_m_rest": ("ANCI_WPM-mask*.nc", "m_rest"),
}

OUT.parent.mkdir(exist_ok=True)
grids, columns = {}, []
for name, (pattern, var) in FILES.items():
    path = sorted(PECD_DIR.glob(pattern))[0]
    with xr.open_dataset(path) as ds:
        da = ds[var]
        if "region" in da.dims:
            da = da.sel(region=ZONE)
        da = da.load()
    # same coordinates in every file (float32 vs float64 -> round)
    da = da.assign_coords(latitude=np.round(da.latitude.values.astype("float64"), 4),
                          longitude=np.round(da.longitude.values.astype("float64"), 4))
    grids[name] = da.to_pandas()                         # rows = latitude, columns = longitude
    columns.append(da.to_series().rename(name))
    print(f"{name:18s} from {path.name}")

table = pd.concat(columns, axis=1).reset_index()
table.insert(0, "cell_id", [f"{y:.2f}N_{x:.2f}E" for y, x in zip(table["latitude"], table["longitude"])])
table["factor_gwa2_to_era5"] = table["gwa2_ws100"] / table["era5_ws100"]

with pd.ExcelWriter(OUT) as xw:
    table.round(4).to_excel(xw, sheet_name="all_cells", index=False)
    for name, grid in grids.items():
        grid.sort_index(ascending=False).round(3).to_excel(xw, sheet_name=f"{name}_grid")

print(f"\nWritten: {OUT}  ({len(table)} cells)")
