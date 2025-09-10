# -*- coding: utf-8 -*-
# Auto-generated from notebook: ETL Pipeline FINAL Notebook.ipynb
# Generated on: 2025-09-10T01:16:43.543185

# === Imports (hoisted) ===
import pandas as pd
import geopandas as gpd
import win32com.client as win32
import sqlite3
from pathlib import Path
import re
import os
from sqlalchemy import create_engine, event
from geoalchemy2 import Geometry
from shapely.geometry import Polygon, MultiPolygon
from shapely.ops import unary_union
import warnings
import fiona

print("\n===============\n== Library ==\n===============")
# ---- Markdown ----
# # Library

# ---- Code ----

print("Libraries imported")

print("\n=============\n== Paths ==\n=============")
# ---- Markdown ----
# # Paths

# ---- Code ----
try:
    ROOT = Path(__file__).resolve().parents[1]
except NameError:
    ROOT = Path.cwd().parent

RAW_INPUTS_DIR = ROOT / "raws_inputs"
OUTPUTS_DIR    = ROOT / "outputs"
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)

print("Inputs dir:", RAW_INPUTS_DIR.resolve())
print("Outputs dir:", OUTPUTS_DIR.resolve())

OUTPUTS_DIR.mkdir(exist_ok=True, parents=True)

SRC_XLS = RAW_INPUTS_DIR / "LGA_SEN_Districts.xls"
SRC_XLSX = RAW_INPUTS_DIR / "LGA_SEN_Districts.xlsx"
SRC_HF_LOCATIONS = RAW_INPUTS_DIR / "hf_locations.csv"
SRC_HF_SCORING = RAW_INPUTS_DIR / "hf_personnel_scoring.tab"
SRC_SEN_DISTRICTS_SHP = RAW_INPUTS_DIR / "admin_bndry.shp"
GPKG_PATH = OUTPUTS_DIR / "health_data.gpkg"
print("Paths Defined")

print("\n===========================\n== Convert XLS to XLSX ==\n===========================")
# ---- Markdown ----
# # Convert XLS to XLSX

# ---- Code ----

if not SRC_XLSX.exists() and SRC_XLS.exists():
    try:
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        wb = excel.Workbooks.Open(str(SRC_XLS.resolve()))

        # 51 = xlsx format code
        wb.SaveAs(str(SRC_XLSX.resolve()), FileFormat=51)
        wb.Close(False)
        excel.Quit()
        print(f"Converted '{SRC_XLS.name}' to '{SRC_XLSX.name}'")
    except Exception as e:
        print(f"Error converting Excel file: {e}")
        exit()
elif SRC_XLSX.exists():
    print("file already exists.")
else:
    print(f"Source file not found: {SRC_XLS}")
    exit()

print("\n===============\n== helpers ==\n===============")
# ---- Markdown ----
# # helpers

# ---- Code ----
def normalize(s):
    if pd.isna(s): return ""
    s = str(s).strip()
    s = re.sub(r"\s+", " ", s)
    return s.strip(",; ")

def is_state_header(row_vals):
    non_empty = [v for v in row_vals if v]
    return len(non_empty) == 1 and non_empty[0].isupper()

def norm_lga(x):
    s = normalize(x)
    s = s.replace(" LGA","")
    return s.title()

# ---- Code ----
raw_df = pd.read_excel(SRC_XLSX, header=None)

print("\n=======================\n== Preprocessing 1 ==\n=======================")
# ---- Markdown ----
# # Preprocessing 1
# 
# Find the header row and column positions

# ---- Code ----
hdr_idx = None
cols = {}
for i, row in raw_df.iterrows():
    vals = [normalize(x) for x in row.tolist()]
    if any("COMPOSITION" in v.upper() for v in vals) and any("CODE" in v.upper() for v in vals):
        hdr_idx = i
        for j, v in enumerate(vals):
            u = v.upper()
            if u.startswith("S/N"): cols["sn"] = j
            elif "NAME OF SENATORIAL DISTRICT" in u: cols["dist"] = j
            elif u == "CODE": cols["code"] = j
            elif "COMPOSITION" in u: cols["comp"] = j
            elif "COLLATION" in u: cols["coll"] = j
        break

if hdr_idx is None or set(cols) != {"sn","dist","code","comp","coll"}:
    raise RuntimeError(f"Couldn't detect header/columns. Detected={cols}, header_row={hdr_idx}")
else:
    print("Success")

print("\n=======================\n== Preprocessing 2 ==\n=======================")
# ---- Markdown ----
# # Preprocessing 2
# 
# Build records by appending all columns

# ---- Code ----
records = []
state = None
for i in range(hdr_idx + 1, len(raw_df)):
    r = raw_df.iloc[i]
    vals = [normalize(x) for x in r.tolist()]

    if is_state_header(vals):
        state = vals[[bool(x) for x in vals].index(True)].title()
        continue

    sn_raw = vals[cols["sn"]]
    if not sn_raw or not sn_raw.replace(".", "", 1).isdigit():
        continue

    records.append({
        "state": state,
        "senatorial_district": vals[cols["dist"]].title(),
        "code": vals[cols["code"]],
        "composition_raw": vals[cols["comp"]],
        "collation_centre": vals[cols["coll"]],
        "sn": int(float(sn_raw))
    })

if not records:
    raise RuntimeError("Parsed zero records")

df = pd.DataFrame(records)
print(f"Parsed {len(df)} senatorial district records.")
print(df.head())

print("\n=======================\n== Preprocessing 3 ==\n=======================")
# ---- Markdown ----
# # Preprocessing 3
# 
# Create Senatorial Districts Table
# 
# Create a mapping table from each LGA to its corresponding Senatorial District

# ---- Code ----
df["composition_list"] = (
    df["composition_raw"].fillna("").apply(
        lambda s: [norm_lga(x) for x in re.split(r",|\band\b", s) if norm_lga(x)]
    )
)


# ---- Code ----
#Create the clean Senatorial Districts table
districts_df = df[["state","senatorial_district","code","composition_raw","collation_centre","sn"]] \
            .sort_values(["state","sn"]).reset_index(drop=True)

# ---- Code ----
#LGA-to-Senate mapping table
rows = []
for _, row in df.iterrows():
    for lga in row["composition_list"]:
        rows.append({
            "state": row["state"],
            "lga": lga,
            "senatorial_district": row["senatorial_district"],
            "sen_code": row["code"]
        })
lga_map_df = pd.DataFrame(rows).drop_duplicates().sort_values(["state","lga"]).reset_index(drop=True)

print(f"Districts table with {len(districts_df)} rows.")
print(f"LGA-to-District mapping table with {len(lga_map_df)} rows.")

# ---- Code ----
print(districts_df.head())

# ---- Code ----
print(lga_map_df.head())

print("\n===================\n== Checkpoints ==\n===================")
# ---- Markdown ----
# # Checkpoints
# 
# Save csv file for future loading

# ---- Code ----
districts_df.to_csv(OUTPUTS_DIR / "senatorial_districts_clean.csv", index=False)

# ---- Code ----
lga_map_df.to_csv(OUTPUTS_DIR / "lga_to_senate.csv", index=False)

# ---- Code ----
try:

    locations_df = pd.read_csv(SRC_HF_LOCATIONS, encoding='latin1')
    print(f"Loaded {len(locations_df)} health facility locations.")


    scoring_df = gpd.read_file(SRC_HF_SCORING)
    print(f"Loaded {len(scoring_df)} health facility scores.")

    left_key = 'globalid'
    right_key = 'hf_uuid'

    if left_key not in locations_df.columns:
        raise KeyError(f"The expected MERGE key '{left_key}' is not in the locations file.")
    if right_key not in scoring_df.columns:
        raise KeyError(f"The expected merge key '{right_key}' is not in the scoring file.")

    merged_facilities_df = pd.merge(
        locations_df,
        scoring_df.drop(columns='geometry', errors='ignore'),
        left_on=left_key,
        right_on=right_key,
        how="inner"
    )

    merged_facilities_df = merged_facilities_df.drop(columns=[right_key])

    if merged_facilities_df.empty:
        print("EMPTY DATAFRAME")
        exit()
    print(f"Merged data into {len(merged_facilities_df)} complete facility records.")


    facilities_gdf = gpd.GeoDataFrame(
        merged_facilities_df,
        geometry=gpd.points_from_xy(merged_facilities_df.longitude, merged_facilities_df.latitude),
        crs="EPSG:4326"  # WGS 84 Coordinate Reference System
    )
    print(f"Successfully created final GeoDataFrame for health facilities.")

    # 6e: Load Senatorial Districts Shapefile
    sen_districts_gdf = gpd.read_file(SRC_SEN_DISTRICTS_SHP)
    sen_districts_gdf = sen_districts_gdf.to_crs("EPSG:4326") # Ensure CRS matches
    print(f"Loaded {len(sen_districts_gdf)} senatorial district polygons.")

except FileNotFoundError as e:
    print(f"A required file was not found: {e}. Make sure all files are in the '{RAW_INPUTS_DIR}' folder.")
    exit()
except KeyError as e:
    print(f"A required column name was not found: {e}. This likely happened during the merge or GeoDataFrame creation.")
    print("   Please verify the merge key and that 'longitude'/'latitude' columns exist in your files.")
    exit()
except Exception as e:
    print(f"An unexpected error occurred in Step 6: {e}")
    exit()

# ---- Code ----
print(locations_df.head())

# ---- Code ----
print(scoring_df.head())

# ---- Code ----
print(merged_facilities_df.head())

# ---- Code ----
print(facilities_gdf.head())

# ---- Code ----
print(sen_districts_gdf.head())

# ---- Code ----

warnings.filterwarnings("ignore", message="Cannot find header.dxf")

OUTPUTS_DIR = Path("outputs")
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
GPKG_PATH = OUTPUTS_DIR / "health_data.gpkg"
def _to_multipolygon(g):
    if g is None:
        return None
    if isinstance(g, Polygon):
        return MultiPolygon([g])
    return g

def _find_any_gpkg(outputs_dir: Path):
    gpkg_list = sorted(outputs_dir.glob("*.gpkg"))
    return gpkg_list[0] if gpkg_list else None

def _load_from_any_gpkg(candidates):
    gpkg = _find_any_gpkg(OUTPUTS_DIR)
    if gpkg is None:
        return None
    try:
        layers = fiona.listlayers(gpkg)
    except Exception:
        return None
    for cand in candidates:
        if cand in layers:
            try:
                return gpd.read_file(gpkg, layer=cand)
            except Exception:
                pass
    return None

def _get_gdf(varname: str, fallback_layers: list[str]):
    """Return GeoDataFrame if defined in memory; else try to load from any GPKG."""
    gdf = globals().get(varname, None)
    if gdf is None:
        gdf = _load_from_any_gpkg(fallback_layers)
    return gdf

states_gdf = _get_gdf("states_gdf", ["states_boundaries", "state_admin", "states_admin", "states"])
lga_gdf = _get_gdf("lga_gdf", ["lga_boundaries", "lga_admin", "lga", "local_govt_areas"])
sen_districts_gdf = _get_gdf("sen_districts_gdf", ["senatorial_districts_boundaries", "senatorial_districts", "sen_districts"])

layers = [
    ("states_boundaries", states_gdf),
    ("lga_boundaries", lga_gdf),
    ("senatorial_districts_boundaries", sen_districts_gdf),
]

wrote_any = False
for name, gdf in layers:
    if gdf is None or getattr(gdf, "empty", True):
        print(f"Skipping '{name}' (not found or empty).")
        continue

    gdf = gdf.copy()

    gdf = gdf.set_crs(4326, allow_override=True) if gdf.crs is None else gdf.to_crs(4326)


    try:
        if gdf.geom_type.isin(["Polygon", "MultiPolygon"]).all():
            gdf["geometry"] = gdf.geometry.apply(_to_multipolygon)
    except Exception:
        pass

    try:
        fiona.remove(str(GPKG_PATH), layer=name, driver="GPKG")
    except Exception:
        pass

    gdf.to_file(
        GPKG_PATH,
        layer=name,
        driver="GPKG",
    )
    wrote_any = True
    print(f"✓ Wrote layer: {name}")

if wrote_any:
    print(f"\nDone. Layers written to: {GPKG_PATH}")
    print("In QGIS: Data Source Manager ▸ GeoPackage ▸ New/Existing → select this .gpkg file.")
else:
    print("\nNo layers were written.")

# ---- Code ----
try:

    print("   - Writing spatial layer: health_facilities")
    facilities_gdf.to_file(
        GPKG_PATH,
        layer='health_facilities',
        driver="GPKG"
    )

    print("   - Writing spatial layer: senatorial_districts_boundaries")
    sen_districts_gdf.to_file(
        GPKG_PATH,
        layer='senatorial_districts_boundaries',
        driver="GPKG"
    )

    conn = sqlite3.connect(GPKG_PATH)

    print("   - Writing non-spatial table: senatorial_districts_info")
    districts_df.to_sql('senatorial_districts_info', conn, if_exists='replace', index=False)

    print("   - Writing non-spatial table: lga_to_senate_map")
    lga_map_df.to_sql('lga_to_senate_map', conn, if_exists='replace', index=False)

    conn.close()

    print(f"\n --- PIPELINE COMPLETE --- ")
    print(f"All data has been successfully loaded into '{GPKG_PATH.name}'.")
    print("YQGIS connectionn ready.")

except Exception as e:
    print(f" An error occurred during database export: {e}")

# ---- Code ----
SPATIAL_LAYERS = ['health_facilities', 'senatorial_districts_boundaries']

try:
    conn = sqlite3.connect(GPKG_PATH)

    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
    tables = [table[0] for table in cursor.fetchall()]
    conn.close()

    print(f"Found {len(tables)} tables in '{GPKG_PATH.name}': {tables}\n")

    # Loop through and display the head of each table
    for table_name in tables:
        # Ignore internal spatialite tables
        if table_name.startswith('sqlite_') or table_name.startswith('spatial_') or table_name.startswith('idx_'):
            continue

        print(f"--- Preview of table: '{table_name}' ---")

        try:
            if table_name in SPATIAL_LAYERS:
                # Read spatial layers with GeoPandas
                gdf = gpd.read_file(GPKG_PATH, layer=table_name)
                print(gdf.head())
            else:
                # Read non-spatial tables with Pandas
                conn = sqlite3.connect(GPKG_PATH)
                df = pd.read_sql_query(f"SELECT * FROM {table_name}", conn)
                conn.close()
                print(df.head())
            print("\n")
        except Exception as e:
            print(f"Could not read or display table '{table_name}': {e}\n")

except Exception as e:
    print(f"An error occurred while previewing the database: {e}")

