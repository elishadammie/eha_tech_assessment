# -*- coding: utf-8 -*-
# Auto-generated from notebook: ETL Pipeline FINAL Notebook.ipynb
# Generated on: 2025-09-10T00:30:31.873972
# NOTE: Per user request, no refactoring was performed; only progress print statements were added.

# ---- Markdown ----
# # Library


print(f"[START] Cell 1 | import pandas as pd")
# ---- Code Cell 1 | import pandas as pd
import pandas as pd
import geopandas as gpd
import win32com.client as win32
import sqlite3
from pathlib import Path
import re
import os

print("Libraries imported")
print(f"[END]   Cell 1 | import pandas as pd")

# ---- Markdown ----
# # Paths


print(f"[START] Cell 2 | try:")
# ---- Code Cell 2 | try:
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

DB_PATH = OUTPUTS_DIR / "health_data.sqlite"


print("Paths Defined")
print(f"[END]   Cell 2 | try:")

# ---- Markdown ----
# # Convert XLS to XLSX


print(f"[START] Cell 3 | if not SRC_XLSX.exists() and SRC_XLS.exists():")
# ---- Code Cell 3 | if not SRC_XLSX.exists() and SRC_XLS.exists():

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
print(f"[END]   Cell 3 | if not SRC_XLSX.exists() and SRC_XLS.exists():")

# ---- Markdown ----
# # helpers


print(f"[START] Cell 4 | def normalize(s):")
# ---- Code Cell 4 | def normalize(s):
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
print(f"[END]   Cell 4 | def normalize(s):")


print(f"[START] Cell 5 | raw_df = pd.read_excel(SRC_XLSX, header=None)")
# ---- Code Cell 5 | raw_df = pd.read_excel(SRC_XLSX, header=None)
raw_df = pd.read_excel(SRC_XLSX, header=None)
print(f"[END]   Cell 5 | raw_df = pd.read_excel(SRC_XLSX, header=None)")

# ---- Markdown ----
# # Preprocessing 1
# 
# Find the header row and column positions


print(f"[START] Cell 6 | hdr_idx = None")
# ---- Code Cell 6 | hdr_idx = None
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
print(f"[END]   Cell 6 | hdr_idx = None")

# ---- Markdown ----
# # Preprocessing 2
# 
# Build records by appending all columns


print(f"[START] Cell 7 | records = []")
# ---- Code Cell 7 | records = []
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
display(df.head())
print(f"[END]   Cell 7 | records = []")

# ---- Markdown ----
# # Preprocessing 3
# 
# Create Senatorial Districts Table
# 
# Create a mapping table from each LGA to its corresponding Senatorial District


print(f"[START] Cell 8 | df["composition_list"] = (")
# ---- Code Cell 8 | df["composition_list"] = (
df["composition_list"] = (
    df["composition_raw"].fillna("").apply(
        lambda s: [norm_lga(x) for x in re.split(r",|\band\b", s) if norm_lga(x)]
    )
)

print(f"[END]   Cell 8 | df["composition_list"] = (")


print(f"[START] Cell 9 | #Create the clean Senatorial Districts table")
# ---- Code Cell 9 | #Create the clean Senatorial Districts table
#Create the clean Senatorial Districts table
districts_df = df[["state","senatorial_district","code","composition_raw","collation_centre","sn"]] \
            .sort_values(["state","sn"]).reset_index(drop=True)
print(f"[END]   Cell 9 | #Create the clean Senatorial Districts table")


print(f"[START] Cell 10 | #LGA-to-Senate mapping table")
# ---- Code Cell 10 | #LGA-to-Senate mapping table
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
print(f"[END]   Cell 10 | #LGA-to-Senate mapping table")


print(f"[START] Cell 11 | display(districts_df.head())")
# ---- Code Cell 11 | display(districts_df.head())
display(districts_df.head())
print(f"[END]   Cell 11 | display(districts_df.head())")


print(f"[START] Cell 12 | display(lga_map_df.head())")
# ---- Code Cell 12 | display(lga_map_df.head())
display(lga_map_df.head())
print(f"[END]   Cell 12 | display(lga_map_df.head())")

# ---- Markdown ----
# # Checkpoints
# 
# Save csv file for future loading


print(f"[START] Cell 13 | districts_df.to_csv(OUTPUTS_DIR / "senatorial_districts_clean.csv", index=False)")
# ---- Code Cell 13 | districts_df.to_csv(OUTPUTS_DIR / "senatorial_districts_clean.csv", index=False)
districts_df.to_csv(OUTPUTS_DIR / "senatorial_districts_clean.csv", index=False)
print(f"[END]   Cell 13 | districts_df.to_csv(OUTPUTS_DIR / "senatorial_districts_clean.csv", index=False)")


print(f"[START] Cell 14 | lga_map_df.to_csv(OUTPUTS_DIR / "lga_to_senate.csv", index=False)")
# ---- Code Cell 14 | lga_map_df.to_csv(OUTPUTS_DIR / "lga_to_senate.csv", index=False)
lga_map_df.to_csv(OUTPUTS_DIR / "lga_to_senate.csv", index=False)
print(f"[END]   Cell 14 | lga_map_df.to_csv(OUTPUTS_DIR / "lga_to_senate.csv", index=False)")


print(f"[START] Cell 15 | try:")
# ---- Code Cell 15 | try:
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
print(f"[END]   Cell 15 | try:")


print(f"[START] Cell 16 | display(locations_df.head())")
# ---- Code Cell 16 | display(locations_df.head())
display(locations_df.head())
print(f"[END]   Cell 16 | display(locations_df.head())")


print(f"[START] Cell 17 | display(scoring_df.head())")
# ---- Code Cell 17 | display(scoring_df.head())
display(scoring_df.head())
print(f"[END]   Cell 17 | display(scoring_df.head())")


print(f"[START] Cell 18 | display(merged_facilities_df.head())")
# ---- Code Cell 18 | display(merged_facilities_df.head())
display(merged_facilities_df.head())
print(f"[END]   Cell 18 | display(merged_facilities_df.head())")


print(f"[START] Cell 19 | display(facilities_gdf.head())")
# ---- Code Cell 19 | display(facilities_gdf.head())
display(facilities_gdf.head())
print(f"[END]   Cell 19 | display(facilities_gdf.head())")


print(f"[START] Cell 20 | display(sen_districts_gdf.head())")
# ---- Code Cell 20 | display(sen_districts_gdf.head())
display(sen_districts_gdf.head())
print(f"[END]   Cell 20 | display(sen_districts_gdf.head())")


print(f"[START] Cell 21")
# ---- Code Cell 21
print(f"[END]   Cell 21")


print(f"[START] Cell 22")
# ---- Code Cell 22
print(f"[END]   Cell 22")


print(f"[START] Cell 23 | from sqlalchemy import create_engine, event")
# ---- Code Cell 23 | from sqlalchemy import create_engine, event
from sqlalchemy import create_engine, event
from geoalchemy2 import Geometry
print(f"[END]   Cell 23 | from sqlalchemy import create_engine, event")


print(f"[START] Cell 24 | from pathlib import Path")
# ---- Code Cell 24 | from pathlib import Path
from pathlib import Path
import geopandas as gpd
from shapely.geometry import Polygon, MultiPolygon
from shapely.ops import unary_union
import os
print(f"[END]   Cell 24 | from pathlib import Path")


print(f"[START] Cell 25 | from pathlib import Path")
# ---- Code Cell 25 | from pathlib import Path
from pathlib import Path
import warnings
import geopandas as gpd
from shapely.geometry import Polygon, MultiPolygon
import fiona

warnings.filterwarnings("ignore", message="Cannot find header.dxf")

OUTPUTS_DIR = Path("outputs")
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = OUTPUTS_DIR / "health_data.sqlite"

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
        fiona.remove(str(DB_PATH), layer=name, driver="SQLite")
    except Exception:
        pass

    gdf.to_file(
        DB_PATH,
        layer=name,
        driver="SQLite",
        SPATIALITE="YES",
        INIT_WITH_EPSG="YES",
        LAUNDER="YES",
    )
    wrote_any = True
    print(f"✓ Wrote layer: {name}")

if wrote_any:
    print(f"\nDone. Layers written to: {DB_PATH}")
    print("In QGIS: Database ▸ SpatiaLite ▸ New Connection → select this .sqlite file.")
else:
    print("\nNo layers were written.")
print(f"[END]   Cell 25 | from pathlib import Path")


print(f"[START] Cell 26 | try:")
# ---- Code Cell 26 | try:
try:

    print("   - Writing spatial layer: health_facilities")
    facilities_gdf.to_file(
        DB_PATH,
        layer='health_facilities',
        driver="SQLite",
        SPATIALITE="YES",
        encoding='utf-8'
    )

    print("   - Writing spatial layer: senatorial_districts_boundaries")
    sen_districts_gdf.to_file(
        DB_PATH,
        layer='senatorial_districts_boundaries',
        driver="SQLite",
        SPATIALITE="YES",
        encoding='utf-8'
    )

    conn = sqlite3.connect(DB_PATH)

    print("   - Writing non-spatial table: senatorial_districts_info")
    districts_df.to_sql('senatorial_districts_info', conn, if_exists='replace', index=False)

    print("   - Writing non-spatial table: lga_to_senate_map")
    lga_map_df.to_sql('lga_to_senate_map', conn, if_exists='replace', index=False)

    conn.close()

    print(f"\n --- PIPELINE COMPLETE --- ")
    print(f"All data has been successfully loaded into '{DB_PATH.name}'.")
    print("YQGIS connectionn ready.")

except Exception as e:
    print(f" An error occurred during database export: {e}")
print(f"[END]   Cell 26 | try:")


print(f"[START] Cell 27 | SPATIAL_LAYERS = ['health_facilities', 'senatorial_districts_boundaries']")
# ---- Code Cell 27 | SPATIAL_LAYERS = ['health_facilities', 'senatorial_districts_boundaries']
SPATIAL_LAYERS = ['health_facilities', 'senatorial_districts_boundaries']

try:
    conn = sqlite3.connect(DB_PATH)

    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
    tables = [table[0] for table in cursor.fetchall()]
    conn.close()

    print(f"Found {len(tables)} tables in '{DB_PATH.name}': {tables}\n")

    # Loop through and display the head of each table
    for table_name in tables:
        # Ignore internal spatialite tables
        if table_name.startswith('sqlite_') or table_name.startswith('spatial_') or table_name.startswith('idx_'):
            continue

        print(f"--- Preview of table: '{table_name}' ---")

        try:
            if table_name in SPATIAL_LAYERS:
                # Read spatial layers with GeoPandas
                gdf = gpd.read_file(DB_PATH, layer=table_name)
                display(gdf.head())
            else:
                # Read non-spatial tables with Pandas
                conn = sqlite3.connect(DB_PATH)
                df = pd.read_sql_query(f"SELECT * FROM {table_name}", conn)
                conn.close()
                display(df.head())
            print("\n")
        except Exception as e:
            print(f"Could not read or display table '{table_name}': {e}\n")

except Exception as e:
    print(f"An error occurred while previewing the database: {e}")

print(f"[END]   Cell 27 | SPATIAL_LAYERS = ['health_facilities', 'senatorial_districts_boundaries']")


print(f"[START] Cell 28")
# ---- Code Cell 28
print(f"[END]   Cell 28")
