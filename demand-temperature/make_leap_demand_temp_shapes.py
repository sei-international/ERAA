"""
Builds LEAP yearly shapes from the climate-year load workbooks made by normalize.py and,
optionally, writes them into an open LEAP area through LEAP's API.

One shape per future year, region and climate year: 3 x 7 x 16 = 336 shapes, named like
    Temp_Adjusted2010_2028_A   (climate year 2010, future year 2028, region A)
Order: future year (2028, 2030, 2035) -> region (sheet order: A ... F, Dnestroenergo) -> climate year.

Each shape is an ENERGY load shape: % of the region's annual energy in each of the 8,760 hours
(the 8,760 values of each shape add up to 100).
Set PER_REGION = False to make one shape for all regions together instead (Temp_Adjusted2010_2028).

"""

from pathlib import Path

import pandas as pd

#Settings
BASE = Path(__file__).resolve().parent
IN_DIR = BASE / "normalized_output"                 # output folder of normalize.py
IN_PATTERN = "climate_year_load_{year}.xlsx"
FUTURE_YEARS = [2028, 2030, 2035]
NAME_PATTERN = "Temp_Adjusted{climate_year}_{future_year}_{region}"   # {region} = sheet name
PER_REGION = True                                   # False: one shape for all regions together
OUT_FILE = BASE / "LEAP_yearly_shapes.xlsx"
PUSH_TO_LEAP = False                                # True: also write the shapes into LEAP (see step 2)
PROFILE_TYPE_ENERGY_LOAD = 0                        # LEAP API: 0 = Energy Load Shape (confirmed in the area)
PROFILE_TYPE_PEAK_LOAD = 1                          # LEAP API: 1 = Peak Load Shape (for reference)
# --------------------------------------------------------------------------


def read_future_year(fy):
    """{region: DataFrame (8,760 hours x climate years)} for one future year."""
    tabs = pd.read_excel(IN_DIR / IN_PATTERN.format(year=fy), sheet_name=None, index_col=0)
    return {name: df for name, df in tabs.items() if name != "Summary"}


def build_shapes():
    """DataFrame: one column per shape (% of annual energy), 8,760 rows (hour 1 ... 8760)."""
    shapes = {}
    for fy in FUTURE_YEARS:
        regions = read_future_year(fy)
        climate_years = list(next(iter(regions.values())).columns)
        if PER_REGION:
            series = {NAME_PATTERN.format(climate_year=cy, future_year=fy, region=reg): df[cy]
                      for reg, df in regions.items() for cy in climate_years}       # region, then climate year
        else:
            pattern = NAME_PATTERN.replace("_{region}", "")
            series = {pattern.format(climate_year=cy, future_year=fy):
                      sum(df[cy].values for df in regions.values()) for cy in climate_years}
        for name, values in series.items():
            values = pd.Series(values, dtype=float).clip(lower=0)          # no negative hours in a shape
            if len(values) != 8760:
                raise ValueError(f"{name}: {len(values)} hours, LEAP needs 8,760")
            shapes[name] = 100 * values.values / values.sum()               # % of annual energy
        print(f"{fy}: {len(regions)} regions x {len(climate_years)} climate years")
    df = pd.DataFrame(shapes, index=pd.RangeIndex(1, 8761, name="Hour"))
    sums = df.sum().round(6)
    assert (sums == 100).all(), f"shapes do not add up to 100: {sums[sums != 100]}"
    return df


def push_to_leap(shapes):
    """Create the shapes in the LEAP area that is open in LEAP (same API calls as the script that made
    the Demand_2025 shapes: LEAP.TimeSlices.Count, LEAP.YearlyShapes.Add, ProfileType, SetValues).
    Needs Windows, LEAP open with the area loaded, and the pywin32 package. Test on a COPY of the area.
    Running it twice creates the shapes twice - delete old versions in LEAP first."""
    import win32com.client                                   # pip install pywin32
    leap = win32com.client.Dispatch("LEAP.LEAPApplication")
    if leap.TimeSlices.Count != 8760:
        raise RuntimeError(f"LEAP has {leap.TimeSlices.Count} time slices, expected 8760 - nothing imported")
    for name in shapes.columns:
        shp = leap.YearlyShapes.Add(name)
        shp.ProfileType = PROFILE_TYPE_ENERGY_LOAD           # set the type first: the unit follows it
        shp.SetValues([float(v) for v in shapes[name].values])
        print(f"LEAP: created {name}")
    print(f"{len(shapes.columns)} shapes created - save the area in LEAP")


def main():
    shapes = build_shapes()
    with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as xw:
        shapes.round(8).to_excel(xw, sheet_name="Yearly shapes")
        pd.DataFrame({"note": [
            "One column per LEAP yearly shape; 8,760 hourly values; ENERGY load shape (% of annual energy, "
            "each column adds up to 100).",
            "Shape = hourly load of " + ("one region" if PER_REGION else "all 7 regions together") +
            f", from {IN_PATTERN.format(year='<year>')} (normalize.py).",
            "Hour 1 = 1 January 00:00-01:00, fixed UTC+2; base-year (2025) calendar.",
            "LEAP assumes every year starts on a Monday; 1 January 2025 was a Wednesday, so weekdays in "
            "LEAP's time slices are shifted by two days compared with this data.",
        ]}).to_excel(xw, sheet_name="Notes", index=False)
    print(f"{shapes.shape[1]} shapes written to {OUT_FILE}")
    print("first names:", ", ".join(shapes.columns[:3]), "...")

    if PUSH_TO_LEAP:
        push_to_leap(shapes)


if __name__ == "__main__":
    main()
