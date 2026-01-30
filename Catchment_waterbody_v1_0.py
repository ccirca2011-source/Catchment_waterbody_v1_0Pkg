"""
Catchment & Water Body Lookup Tool (Client-safe Production Version):


- User selects 4 GeoJSON files (RBD, Management, Operational, Water Bodies) via file dialogs.
- User enters buffer distances with units (e.g. 50m, 0.5km, 1km). Units required.
- User chooses postcode input method: type postcodes or select a CSV. If CSV, scans all cells.
- Writes an Excel file with results, including rows where no water bodies are found per buffer.
- Writes a log file for diagnostics: catchment_tool.log

Dependencies:
  pip install requests geopandas pandas openpyxl
"""

# ----------------
# IMPORT LIBRARIES
# ----------------
import argparse
import logging
import sys
import requests
import geopandas as gpd
import pandas as pd
from shapely.geometry import Point
from functools import lru_cache
from pathlib import Path
import tkinter as tk
from tkinter import filedialog

# ----------------
# LOGGING SETUP
# ----------------
LOG_FILE = "Catchment_tool.log"

logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)

def _excepthook(exc_type, exc, tb):
    logging.exception("Unhandled exception.", exc_info=(exc_type, exc, tb))
    print(f"An unexpected error occurred. Please send '{LOG_FILE}' to support.")
    sys.exit(1)

sys.excepthook = _excepthook

# -----------------------------------------------------------------------------------------
# CONVERT POSTCODE TO POINT: Convert a UK postcode into longitude and latitude using an API
# -----------------------------------------------------------------------------------------
@lru_cache(maxsize=20000)
def postcode_to_lonlat(postcode):
    url = f"https://api.postcodes.io/postcodes/{postcode.replace(' ', '')}"
    r = requests.get(url, timeout=10)
    r.raise_for_status()
    result = r.json()["result"]

    # Cache results so the same postcode isn’t looked up repeatedly to speed things up when analyzing many postcodes
    return result["longitude"], result["latitude"]
    if not result:
        raise ValueError(f"Postcode lookup returned no result for {postcode}")
    return result["longitude"], result["latitude"]

# ---------------
# SPATIAL HELPERS
# ---------------
# Return any polygons (catchments, RBDs) that fully contain the point
def find_containing_all(point, gdf, sidx):
    candidates = list(sidx.intersection(point.bounds)) # Spatial indexes (sidx) for speed
    subset = gdf.iloc[candidates]
    return subset[subset.contains(point)]

# Return polygons (water bodies) that intersect a buffer around the point
def find_within_distance(point, gdf, sidx, distance):
    buffer = point.buffer(distance)
    candidates = list(sidx.intersection(buffer.bounds)) # Spatial indexes (sidx) for speed
    subset = gdf.iloc[candidates]
    return subset[subset.intersects(buffer)]

# ----------------------------------------------------------
# IDENTIFY RDB, CM, OM and WATER BODIES FOR A POSTCODE/POINT
# ----------------------------------------------------------
def analyse_postcode(postcode, rbd_gdf, rbd_sidx, mgmt_gdf, mgmt_sidx, oper_gdf, oper_sidx, wb_gdf, wb_sidx, BUFFERS_M):
    lon, lat = postcode_to_lonlat(postcode)
    point = gpd.GeoSeries([Point(lon, lat)], crs="EPSG:4326").to_crs("EPSG:27700").iloc[0] # Convert postcode to a point in British National Grid (EPSG:27700)

    # Find RBD, management, operational catchments within which the point lies
    rbd_matches  = find_containing_all(point, rbd_gdf, rbd_sidx)
    mgmt_matches = find_containing_all(point, mgmt_gdf, mgmt_sidx)
    oper_matches = find_containing_all(point, oper_gdf, oper_sidx)

    rbd_rows  = rbd_matches.to_dict("records") if not rbd_matches.empty else [None]
    mgmt_rows = mgmt_matches.to_dict("records") if not mgmt_matches.empty else [None]
    oper_rows = oper_matches.to_dict("records") if not oper_matches.empty else [None]

    # Find water bodies for each buffer for a postcode/point
    results = []
    for rbd in rbd_rows:
        for mgmt in mgmt_rows:
            for oper in oper_rows:
                for dist in BUFFERS_M:
                    nearby = find_within_distance(point, wb_gdf, wb_sidx, dist)
                    if nearby.empty:
                        # No water bodies found
                        logging.info("No water bodies within %.1fm for %s.", dist, postcode)
                        results.append({
                            "postcode": postcode,
                            "river_basin_district": rbd["river_basin_district"] if rbd else None,
                            "management_catchment": mgmt["management_catchment"] if mgmt else None,
                            "operational_catchment": oper["operational_catchment"] if oper else None,
                            "buffer_m": dist,
                            "water_body_id": "no water bodies",
                            "water_body_name": "no water bodies",
                            "water_body_type": "no water bodies",
                        })
                    else:
                        for _, wb in nearby.iterrows():
                            results.append({
                                "postcode": postcode,
                                "river_basin_district": rbd["river_basin_district"] if rbd else None,
                                "management_catchment": mgmt["management_catchment"] if mgmt else None,
                                "operational_catchment": oper["operational_catchment"] if oper else None,
                                "buffer_m": dist,
                                "water_body_id": wb.get("ea_wb_id") or wb.get("wb_id"),
                                "water_body_name": wb.get("name") or wb.get("wb_name"),
                                "water_body_type": wb.get("water_cat") or wb.get("wb_cat"),
                            })
    return results

# ----------------------------------------------------------------------
# LOOP ANALYSIS & EXPORT: Run through analyse_postcode for all postcodes
# ----------------------------------------------------------------------
def run(postcodes, output_xlsx, rbd_gdf, rbd_sidx, mgmt_gdf, mgmt_sidx, oper_gdf, oper_sidx, wb_gdf, wb_sidx, buffers_m):
    all_rows = []
    for pc in postcodes:
        try:
            rows = analyse_postcode(pc, rbd_gdf, rbd_sidx, mgmt_gdf, mgmt_sidx, oper_gdf, oper_sidx, wb_gdf, wb_sidx, buffers_m)
            all_rows.extend(rows)
            print(f"✔ {pc}")
            logging.info("Processed %s rows=%d.", pc, len(rows))
        except Exception as e:
            print(f"✖ {pc}: failed (see {LOG_FILE})")
            logging.error("Failed postcode %s: %s", pc, str(e))

    if not all_rows:
        print("No results produced.")
        logging.warning("No results produced.")
        return

    # Build a DataFrame and write it to Excel using openpyxl
    df = pd.DataFrame(all_rows)

    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Results", index=False)
        from openpyxl.utils import get_column_letter
        worksheet = writer.sheets["Results"]
        for i, col in enumerate(df.columns, start=1):
            max_length = max(df[col].astype(str).map(len).max(), len(col))
            worksheet.column_dimensions[get_column_letter(i)].width = max_length + 2

    print(f"\nResults written to {output_xlsx}")
    logging.info("Excel written: %s rows=%d", str(output_xlsx), len(df))

# -------------------------
# MAIN EXECUTION AS A BLOCK
# -------------------------
def main():
        # --- Parse arguments ---
    parser = argparse.ArgumentParser(description="Catchment tool")
    parser.add_argument(
        "--buffers",
        required=True,
        help="Comma-separated buffer distances with units, e.g. 50m,0.5km,1km",
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--postcodes", help="Comma-separated postcodes, e.g. SW1A 1AA,EC1A 1BB")
    group.add_argument("--csv", help="Path to CSV containing postcodes (any column, no header assumed)")

    parser.add_argument(
        "--output",
        help="Output .xlsx file path. If omitted, you will be prompted via folder picker.",
    )
    args = parser.parse_args()

    # --- Buffer parsing (from CLI argument) ---
    def parse_buffer_value(val: str) -> float:
        val = val.strip().lower()
        if val.endswith("km"):
            return float(val.replace("km", "")) * 1000
        if val.endswith("m"):
            return float(val.replace("m", ""))
        raise ValueError("Each buffer must specify unit 'm' or 'km' (e.g. 500m, 0.5km).")

    BUFFERS_M = [parse_buffer_value(x) for x in args.buffers.split(",") if x.strip()]
    print("Buffer distances (m):", BUFFERS_M)
    logging.info("Buffers_m=%s", BUFFERS_M)

    # ----------------
    # SELECT DATABASES
    # ----------------
    root = tk.Tk()
    root.withdraw()
    SCRIPT_DIR = Path(__file__).parent # Open folder where script is saved

    geojson_files = []
    geojson_prompts = [
        "River Basin Districts GeoJSON",
        "Management Catchments GeoJSON",
        "Operational Catchments GeoJSON",
        "Water Bodies GeoJSON"
    ]
    current_folder = SCRIPT_DIR
    for prompt in geojson_prompts:
        print(f"Select {prompt} file:")
        file_path = filedialog.askopenfilename(
            initialdir=current_folder, filetypes=[("GeoJSON files", "*.geojson")]
        )
        if not file_path:
            print("Cancelled.")
            logging.warning("GeoJSON selection cancelled at: %s", prompt)
            return
        geojson_files.append(Path(file_path))
        current_folder = Path(file_path).parent # Stay in last folder opened

    RBD_PATH, MGMT_PATH, OPER_PATH, WB_PATH = geojson_files
    logging.info("GeoJSON selected: rbd=%s mgmt=%s oper=%s wb=%s", RBD_PATH, MGMT_PATH, OPER_PATH, WB_PATH)

    # --------------
    # LOAD DATABASES
    # --------------
    def load_layer(file_path):
        gdf = gpd.read_file(file_path)
        return gdf.to_crs("EPSG:27700") # Convert data to British National Grid (EPSG:27700), which is needed because buffers and distances are in meters

    print("Loading databases…")
    logging.info("Loading databases...")
    rbd_gdf  = load_layer(RBD_PATH); rbd_sidx = rbd_gdf.sindex
    mgmt_gdf = load_layer(MGMT_PATH); mgmt_sidx = mgmt_gdf.sindex
    oper_gdf = load_layer(OPER_PATH); oper_sidx = oper_gdf.sindex
    wb_gdf   = load_layer(WB_PATH);   wb_sidx   = wb_gdf.sindex
    print("Databases loaded successfully.")
    logging.info("Databases loaded: rbd=%d mgmt=%d oper=%d wb=%d", len(rbd_gdf), len(mgmt_gdf), len(oper_gdf), len(wb_gdf))

    # ----------------------------------
    # SELECT OUTPUT FILE NAME AND FOLDER
    # ----------------------------------
    if args.output:
        output_path = Path(args.output)
        if output_path.suffix.lower() != ".xlsx":
            output_path = output_path.with_suffix(".xlsx")
    else:
        print("\nSelect folder to save results:")
        output_folder_str = filedialog.askdirectory(initialdir=SCRIPT_DIR)
        if not output_folder_str:
            print("Cancelled.")
            logging.warning("Output folder selection cancelled.")
            return
        output_folder = Path(output_folder_str)
        output_path = output_folder / "results.xlsx"

    print("Results will be saved to:", output_path)
    logging.info("Output path: %s", output_path)

    # -----------------
    # ENTER POSTCODE(S)
    # -----------------
    if args.postcodes:
        postcodes = [p.strip().upper() for p in args.postcodes.split(",") if p.strip()]
    else:
        df = pd.read_csv(args.csv, header=None, dtype=str)
        postcodes = [str(v).strip().upper() for v in df.values.flatten() if str(v).strip()]
        logging.info("CSV selected: %s (raw_cells=%d)", args.csv, df.size)


    if not postcodes:
        print("No postcodes provided.")
        logging.warning("No postcodes provided.")
        return

    # Run
    print(f"Log file: {LOG_FILE}")
    run(postcodes, output_path, rbd_gdf, rbd_sidx, mgmt_gdf, mgmt_sidx, oper_gdf, oper_sidx, wb_gdf, wb_sidx, BUFFERS_M)

# --------------------------------------------------------------------------------------
# MAIN EXECUTION: Ensures this code only runs if executed from this Python file directly
# --------------------------------------------------------------------------------------
if __name__ == "__main__": # If file this file is imported as a module in another script, this section won’t execute
    main()
