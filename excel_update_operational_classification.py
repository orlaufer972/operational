import pandas as pd
import mysql.connector
import json
import logging
import os
import shutil
from datetime import datetime

# -------------------------------
# HARD-CODED FILE PATHS
# -------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(os.path.dirname(SCRIPT_DIR), "config.json")
EXCEL_FILE = "/home/ubuntu/operational/Monthly Summary EVC Feb 2026.xlsx"

# Preferred sheet name (if exists); otherwise script uses the first sheet.
PREFERRED_SHEET_NAME = "Data"

LOG_FILE = "/home/ubuntu/logs/excel_update_operational_classification.log"
ARCHIVE_DIR = "/home/ubuntu/operational/operational_archive"


def setup_logging():
    os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)
    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        filemode="a",
    )


def clean_text(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    return s if s != "" else None


def clean_priority_text(x):
    """
    Normalize priority values from Excel.

    Rules:
      priority -> Priority
      others   -> Regular   ✅ changed
      regular  -> Regular
      empty/null -> Regular
      anything else -> Proper Case (Silver, Gold, etc.)
    """

    if pd.isna(x):
        return "Regular"

    s = str(x).strip()
    if s == "":
        return "Regular"

    key = s.lower()

    if key == "priority":
        return "Priority"

    if key == "others":
        return "Regular"   # ✅ YOUR REQUIRED CHANGE

    if key == "regular":
        return "Regular"

    # ✅ Better than capitalize() for multi-word values
    return s.title()

def normalize_country(x):
    """
    Normalize country names.

    tchad (any case) -> Tchad
    empty/null       -> None
    others           -> Title Case
    """
    if pd.isna(x):
        return None

    s = str(x).strip()
    if s == "":
        return None

    key = s.lower()

    if key == "tchad":
        return "Tchad"

    # default: nice formatting
    return s.title()

def normalize_on_off_grid_value(x):
    """
    Standardize On/Off Grid values from Excel into DB:
      - 'ongrid' / 'on grid' / 'ON GRID' / 'On Grid' -> 'On Grid'
      - 'offgrid' / 'off grid' / 'OFF GRID' / 'Off Grid' -> 'Off Grid'
    Anything else:
      - empty/null -> None
      - other text -> stripped original (so you can notice bad data)
    """
    if pd.isna(x):
        return None

    raw = str(x).strip()
    if raw == "":
        return None

    key = raw.lower()
    for ch in [" ", "/", "\\", "_", "-", "\t", "\n", "\r"]:
        key = key.replace(ch, "")

    if key in ("ongrid", "on-grid", "on_grid", "ongrid/"):
        return "On Grid"
    if key in ("offgrid", "off-grid", "off_grid", "offgrid/"):
        return "Off Grid"

    return raw


def normalize_backbone_flag(x):
    """
    Backbone rules:
      - contains 'bb' (case insensitive) -> 1
      - equals 'backbone' (case insensitive) -> 1
      - else -> 0
    """
    if pd.isna(x):
        return 0

    s = str(x).strip().lower()
    if s == "":
        return 0

    if s == "backbone":
        return 1

    if "bb" in s:
        return 1

    return 0


def archive_file(file_path):
    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    base = os.path.basename(file_path)
    name, ext = os.path.splitext(base)

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    dest = os.path.join(ARCHIVE_DIR, f"{name}_{ts}{ext}")

    i = 1
    while os.path.exists(dest):
        dest = os.path.join(ARCHIVE_DIR, f"{name}_{ts}_{i}{ext}")
        i += 1

    shutil.move(file_path, dest)
    logging.info(f"File moved to archive: {dest}")


def pick_sheet_name(excel_path: str) -> str:
    xls = pd.ExcelFile(excel_path)
    if PREFERRED_SHEET_NAME in xls.sheet_names:
        return PREFERRED_SHEET_NAME
    return xls.sheet_names[0]


def normalize_header(s: str) -> str:
    s = str(s).strip().lower()
    s = " ".join(s.split())  # collapse whitespace
    s = s.replace("\\", "/")
    s = s.replace(" / ", "/").replace(" /", "/").replace("/ ", "/")
    s = s.replace(" ", "_")
    while "__" in s:
        s = s.replace("__", "_")
    return s


def find_col(df: pd.DataFrame, aliases: list[str]):
    cols = {normalize_header(c): c for c in df.columns}  # normalized -> original
    for a in aliases:
        a_norm = normalize_header(a)
        if a_norm in cols:
            return cols[a_norm]
    return None


def main():
    setup_logging()
    logging.info("--------------------------------------------------")
    logging.info(f"Script started | file: {os.path.basename(EXCEL_FILE)}")

    if not os.path.exists(EXCEL_FILE):
        logging.error(f"Excel file not found: {EXCEL_FILE}")
        print(f"ERROR: Excel file not found: {EXCEL_FILE}")
        return

    with open(CONFIG_FILE) as f:
        config = json.load(f)

    cnx = None
    cur = None

    try:
        cnx = mysql.connector.connect(
            host=config["db_host"],
            port=config["db_port"],
            user=config["db_user"],
            password=config["db_pass"],
            database=config["db_name"],
        )
        cur = cnx.cursor()

        sheet_name = pick_sheet_name(EXCEL_FILE)
        logging.info(f"Using worksheet: {sheet_name}")

        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name)
        df.columns = [str(c).strip() for c in df.columns]

        # ---- Resolve columns with aliases (handles header mismatch) ----
        col_unit_id = find_col(df, ["Unit ID", "UnitID", "unit_id"])
        col_priority = find_col(df, ["Priority"])
        col_backbone = find_col(df, ["Backbone"])
        col_onoff = find_col(
            df,
            [
                "Ongrid/Offgrid",
                "On Grid/Off Grid",
                "OnGrid/OffGrid",
                "On grid / off grid",
                "On_Grid/Off_Grid",
                "Ongrid / Offgrid",
                "on/off_grid",
                "on_off_grid",
            ],
        )
        col_month = find_col(df, ["Month"])
        col_year = find_col(df, ["Year"])
        col_country = find_col(df, ["Country"])
        col_customer = find_col(df, ["Customer"])

        required_map = {
            "Unit ID": col_unit_id,
            "Priority": col_priority,
            "Backbone": col_backbone,
            "On Grid/Off Grid": col_onoff,
            "Month": col_month,
            "Year": col_year,
            "Country": col_country,
            "Customer": col_customer,
        }
        missing = [k for k, v in required_map.items() if v is None]
        if missing:
            raise SystemExit(
                f"Excel is missing columns (after alias matching): {missing}\n"
                f"Found columns: {list(df.columns)}\n"
                f"Worksheet used: {sheet_name}"
            )

        dfw = pd.DataFrame(
            {
                "unit_id": df[col_unit_id],
                "Priority": df[col_priority],
                "Backbone": df[col_backbone],
                "on_off_grid_raw": df[col_onoff],
                "Month": df[col_month],
                "Year": df[col_year],
                "Country": df[col_country],
                "Customer": df[col_customer],
            }
        )

        dfw = dfw.dropna(subset=["unit_id"])
        dfw["unit_id"] = pd.to_numeric(dfw["unit_id"], errors="coerce")
        dfw = dfw.dropna(subset=["unit_id"])
        dfw["unit_id"] = dfw["unit_id"].astype(int)

        # --- normalization rules ---
        dfw["is_backbone"] = dfw["Backbone"].apply(normalize_backbone_flag)
        dfw["priority"] = dfw["Priority"].apply(clean_priority_text)
        dfw["on_off_grid"] = dfw["on_off_grid_raw"].apply(normalize_on_off_grid_value)

        dfw["month"] = pd.to_numeric(dfw["Month"], errors="coerce").fillna(0).astype(int)
        dfw["year"] = pd.to_numeric(dfw["Year"], errors="coerce").fillna(0).astype(int)
        dfw["Country"] = dfw["Country"].apply(normalize_country)
        dfw["Customer"] = dfw["Customer"].apply(clean_text)

        # --------------------------------------------------
        # HARD VALIDATION — duplicate unit_id in Excel
        # --------------------------------------------------
        dup = dfw[dfw.duplicated(subset=["unit_id"], keep=False)]

        if not dup.empty:
            dup_list = sorted(dup["unit_id"].unique())

            logging.error(
                f"Duplicate unit_id detected in Excel: {dup_list[:20]}"
                + (" ..." if len(dup_list) > 20 else "")
            )

            print("ERROR: Duplicate unit_id found in Excel.")
            print(f"Count of problematic units: {len(dup_list)}")
            print("Sample:", dup_list[:20])

            raise SystemExit("Aborting load due to duplicate unit_id in Excel")

        updated = 0
        inserted = 0
        missing_dim = 0

        for row in dfw.itertuples(index=False):
            unit_id = row.unit_id
            is_backbone = row.is_backbone
            priority = row.priority
            on_off_grid = row.on_off_grid
            month = row.month
            year = row.year
            country = row.Country
            customer = row.Customer

            # Build data_date as 'YYYY-MM-01'
            if year <= 0 or month <= 0 or month > 12:
                logging.warning(
                    f"Skipping unit_id={unit_id} due to invalid Month/Year: month={month}, year={year}"
                )
                continue
            data_date = f"{year:04d}-{month:02d}-01"

            # Get unit_name + group_name from Dim_unit
            cur.execute(
                """
                SELECT `Unit Name`, `Group Name`
                FROM `orl`.`Dim_unit`
                WHERE `Unit ID` = %s
                """,
                (unit_id,),
            )
            dim_row = cur.fetchone()
            if dim_row:
                unit_name, group_name = dim_row
            else:
                unit_name, group_name = None, None
                missing_dim += 1

            # UPDATE by unit_id + data_date
            cur.execute(
                """
                UPDATE `orl`.`operational_classification`
                SET `unit_name`   = %s,
                    `group_name`  = %s,
                    `Country`     = %s,
                    `Customer`    = %s,
                    `on_off_grid` = %s,
                    `is_backbone` = %s,
                    `priority`    = %s,
                    `month`       = %s,
                    `year`        = %s,
                    `source`      = 'excel'
                WHERE `unit_id`   = %s
                  AND `data_date` = %s
                """,
                (
                    unit_name,
                    group_name,
                    country,
                    customer,
                    on_off_grid,
                    is_backbone,
                    priority,
                    month,
                    year,
                    unit_id,
                    data_date,
                ),
            )

            if cur.rowcount > 0:
                updated += 1
            else:
                # INSERT
                cur.execute(
                    """
                    INSERT INTO `orl`.`operational_classification`
                        (`unit_id`, `unit_name`, `group_name`,
                         `Country`, `Customer`,
                         `on_off_grid`, `is_backbone`, `priority`,
                         `month`, `year`, `data_date`, `source`)
                    VALUES
                        (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 'excel')
                    """,
                    (
                        unit_id,
                        unit_name,
                        group_name,
                        country,
                        customer,
                        on_off_grid,
                        is_backbone,
                        priority,
                        month,
                        year,
                        data_date,
                    ),
                )
                inserted += 1

        cnx.commit()

        logging.info(f"Rows processed: {len(dfw)}")
        logging.info(f"Updated: {updated}")
        logging.info(f"Inserted: {inserted}")
        logging.info(f"Missing in Dim_unit: {missing_dim}")
        logging.info("Script completed successfully")

        archive_file(EXCEL_FILE)

        print(
            f"Processed: {len(dfw)} | Updated: {updated} | "
            f"Inserted: {inserted} | Missing in Dim_unit: {missing_dim}"
        )

    except Exception:
        if cnx:
            cnx.rollback()
        logging.exception("Script failed")
        raise

    finally:
        try:
            if cur:
                cur.close()
            if cnx:
                cnx.close()
        except Exception:
            pass


if __name__ == "__main__":
    main()
