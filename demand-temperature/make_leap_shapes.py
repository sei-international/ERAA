"""
Writes the LEAP expressions for every region and climate year to LEAP_expressions.xlsx.

LEAP settings this assumes: Base Year 2021, First Scenario Year 2026, End Year 2035.

1. Demand > Final Electricity Demand  (annual energy, Reference / climate-year scenarios)
       InterpFSY(2028, E2028, 2030, E2030, 2035, E2035)
   E = annual final energy demand of the region in that future year and climate year
       (energy_GWh in the 'Summary' sheet of climate_year_load_<year>.xlsx, made by normalize.py).
   InterpFSY starts from the value of the year before the First Scenario Year, i.e. the region's
   2025 value in Current Accounts, and interpolates linearly to the years given.

2. Load Shapes > Electricity  (System Load Shape, per region)
       InterpYearlyShapeNIV(2021, Demand_2021_A, ..., 2025, Demand_2025_A,
                            2028, Temp_Adjusted<cy>_2028_A, 2030, Temp_Adjusted<cy>_2030_A,
                            2035, Temp_Adjusted<cy>_2035_A)
   The historical pairs (2021-2025) are the shapes already used in the model; the future pairs are
   the temperature-adjusted shapes made by make_leap_yearly_shapes.py.

Output: LEAP_expressions.xlsx
    Final Electricity Demand   one row per region and climate year
    Load Shape                 one row per region and climate year
    Notes
"""

from pathlib import Path

import pandas as pd

#Settings
BASE = Path(__file__).resolve().parent
OUT_DIR = BASE / "normalized_output"                  # output folder of normalize.py
OUT_FILE = OUT_DIR / "LEAP_expressions.xlsx"
FUTURE_YEARS = [2028, 2030, 2035]
CLIMATE_YEARS = [2018]          # climate years to write expressions for; None = all
HISTORICAL_YEARS = [2021, 2022, 2023, 2024, 2025]     # years already in the Load Shape expression

ENERGY_UNIT_FACTOR = 1.0       # energy_GWh x this factor; 1 = GWh, 1000 = MWh (match the LEAP branch unit)
DECIMALS = 1

# Region names: sheet name in the normalize.py workbooks -> (LEAP region name, suffix in shape names)
REGIONS = {
    "A": ("Region A", "A"),
    "B": ("Region B", "B"),
    "C": ("Region C", "C"),
    "D": ("Region D", "D"),
    "E": ("Region E", "E"),
    "F": ("Region F", "F"),
    "Dnestroenergo": ("Left Bank", "LeftBank"),         # CHECK the LEAP region name of the left bank
}
HISTORICAL_SHAPE = "Demand_{year}_{suffix}"             # e.g. Demand_2025_A, Demand_2025_LeftBank
NEW_SHAPE = "Temp_Adjusted{climate_year}_{future_year}_{region}"   # names made by make_leap_yearly_shapes.py
# --------------------------------------------------------------------------


def main():
    summ = pd.concat(pd.read_excel(OUT_DIR / f"climate_year_load_{fy}.xlsx", sheet_name="Summary")
                     for fy in FUTURE_YEARS)

    demand_rows, shape_rows = [], []
    if CLIMATE_YEARS is not None:
        summ = summ[summ.climate_year.isin(CLIMATE_YEARS)]
    for (region, cy), g in summ.groupby(["region", "climate_year"], sort=False):
        leap_region, suffix = REGIONS.get(region, (region, region))
        e = (g.set_index("future_year")["energy_GWh"] * ENERGY_UNIT_FACTOR).round(DECIMALS)   # same rounding

        # 1. annual demand: InterpFSY from the 2025 Current Accounts value
        demand = "InterpFSY(" + ", ".join(f"{fy}, {e[fy]:.{DECIMALS}f}" for fy in FUTURE_YEARS) + ")"
        demand_rows.append({"LEAP region": leap_region, "climate year": int(cy),
                            "scenario (suggested)": f"Reference_CY{int(cy)}",
                            **{f"energy {fy}": e[fy] for fy in FUTURE_YEARS},
                            "expression": demand})

        # 2. load shape: historical shapes + temperature-adjusted shapes of this climate year
        pairs = [f"{y}, {HISTORICAL_SHAPE.format(year=y, suffix=suffix)}" for y in HISTORICAL_YEARS]
        pairs += [f"{fy}, {NEW_SHAPE.format(climate_year=int(cy), future_year=fy, region=region)}"
                  for fy in FUTURE_YEARS]
        shape_rows.append({"LEAP region": leap_region, "climate year": int(cy),
                           "scenario (suggested)": f"Reference_CY{int(cy)}",
                           "expression": "InterpYearlyShapeNIV(" + ", ".join(pairs) + ")"})

    demand_df = pd.DataFrame(demand_rows).sort_values(["climate year", "LEAP region"])
    shape_df = pd.DataFrame(shape_rows).sort_values(["climate year", "LEAP region"])
    notes = pd.DataFrame({"note": [
        "LEAP settings assumed: Base Year 2021, First Scenario Year 2026, End Year 2035.",
        "Final Electricity Demand: InterpFSY starts from the 2025 Current Accounts value (year before the First "
        "Scenario Year) and interpolates linearly to the values given. Energy unit: "
        + ("GWh" if ENERGY_UNIT_FACTOR == 1 else f"GWh x {ENERGY_UNIT_FACTOR}") + ".",
        "Load Shape: year/shape pairs for InterpYearlyShapeNIV; 2021-2025 = shapes already in the model, "
        f"{', '.join(map(str, FUTURE_YEARS))} = temperature-adjusted shapes of the climate year.",
        "One cell per scenario and region: one climate year per scenario (e.g. Reference_CY2012).",
        "Check the LEAP region name of the left bank and the historical shape names before use.",
    ]})
    with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as xw:
        demand_df.to_excel(xw, sheet_name="Final Electricity Demand", index=False)
        shape_df.to_excel(xw, sheet_name="Load Shape", index=False)
        notes.to_excel(xw, sheet_name="Notes", index=False)
        for ws in xw.sheets.values():
            ws.freeze_panes = "A2"
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = \
                    min(120, max(12, max(len(str(c.value)) for c in col if c.value is not None) + 2))

    print(f"{len(demand_df)} demand and {len(shape_df)} load-shape expressions written to {OUT_FILE}")
    print("example (demand):", demand_df.iloc[0]["LEAP region"], demand_df.iloc[0]["climate year"],
          demand_df.iloc[0]["expression"])
    print("example (shape): ", shape_df.iloc[0]["expression"])


if __name__ == "__main__":
    main()
