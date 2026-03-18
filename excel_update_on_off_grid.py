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
EXCEL_FILE = "/home/ubuntu/operational/EVN Sites Priority category.xlsx"
SHEET_NAME = "Data"
LOG_FILE = "/home/ubuntu/logs/excel_update_on_off_grid.log"
ARCHIVE_DIR = "/home/ubuntu/operational/operational_archive"


def setup_logging():
    os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)
    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        filemode="a",  # append
    )


def to_flag(value: object, expected: str) -> int:
    v = str(value).strip().lower()
    return 1 if v == expected.lower() else 0


def clean_text(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    return s if s != "" else None


def archive_file(file_path):
    """Move processed file to archive with timestamp (no seconds)."""
    os.makedirs(ARCHIVE_DIR, exist_ok=True)

    base = os.path.basename(file_path)
    name, ext = os.path.splitext(base)

    # Timestamp without seconds
    ts = datetime.now().strftime("%Y%m%d_%H%M")

    new_name = f"{name}_{ts}{ext}"
    dest = os.path.join(ARCHIVE_DIR, new_name)

    shutil.move(file_path, dest)
    logging.info(f"File moved to archive: {dest}")


def main():
    setup_logging()
    logging.info("--------------------------------------------------")
    logging.info(f"Script started | file: {os.path.basename(EXCEL_FILE)}")

    # Guard: Excel must exist (since we archive it after success)
    if not os.path.exists(EXCEL_FILE):
        logging.error(f"Excel file not found: {EXCEL_FILE}")
        print(f"ERROR: Excel file not found: {EXCEL_FILE}")
        return

    # --- Load DB config ---
    with open(CONFIG_FILE) as f:
        config = json.load(f)

    cnx = None
    cur = None

    try:
        # --- Connect DB ---
        cnx = mysql.connector.connect(
            host=config["db_host"],
            port=config["db_port"],
            user=config["db_user"],
            password=config["db_pass"],
            database=config["db_name"],
        )
        cur = cnx.cursor()

        # --- Read Excel ---
        df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME)

        # Normalize headers
        df.columns = [str(c).strip() for c in df.columns]

        required = [
            "Unit ID",
            "Priority",
            "Backbone",
            "Ongrid/Offgrid",
            "Month",
            "Year",
            "Country",
            "Customer",
        ]
        missing = [c for c in required if c not in df.columns]
        if missing:
            raise SystemExit(
                f"Excel is missing columns: {missing}\n"
                f"Found columns: {list(df.columns)}"
            )

        df = df[required].copy()
        df = df.rename(columns={"Unit ID": "unit_id"})
        df = df.dropna(subset=["unit_id"])
        df["unit_id"] = df["unit_id"].astype(int)

        # Flags
        df["is_priority"] = df["Priority"].apply(lambda x: to_flag(x, "Priority"))
        df["is_backbone"] = df["Backbone"].apply(lambda x: to_flag(x, "Backbone"))

        # Direct values
        df["on_off_grid"] = df["Ongrid/Offgrid"].apply(clean_text)
        df["month"] = pd.to_numeric(df["Month"], errors="coerce").fillna(0).astype(int)
        df["year"] = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
        df["Country"] = df["Country"].apply(clean_text)
        df["Customer"] = df["Customer"].apply(clean_text)

        # One row per unit_id
        df = df.drop_duplicates(subset=["unit_id"])

        updated = 0
        inserted = 0
        missing_dim = 0

        for row in df.itertuples(index=False):
            unit_id = row.unit_id
            is_priority = row.is_priority
            is_backbone = row.is_backbone
            on_off_grid = row.on_off_grid
            month = row.month
            year = row.year
            country = row.Country
            customer = row.Customer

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

            # Update today's row
            cur.execute(
                """
                UPDATE `orl`.`operational_classification`
                SET `unit_name`   = %s,
                    `group_name`  = %s,
                    `Country`     = %s,
                    `Customer`    = %s,
                    `is_backbone` = %s,
                    `is_priority` = %s,
                    `on_off_grid` = %s,
                    `month`       = %s,
                    `year`        = %s
                WHERE `unit_id`   = %s
                  AND `data_date` = CURDATE()
                """,
                (
                    unit_name,
                    group_name,
                    country,
                    customer,
                    is_backbone,
                    is_priority,
                    on_off_grid,
                    month,
                    year,
                    unit_id,
                ),
            )

            if cur.rowcount > 0:
                updated += 1
            else:
                # Insert today's row
                cur.execute(
                    """
                    INSERT INTO `orl`.`on_off_grid_sites`
                        (`unit_id`, `unit_name`, `group_name`,
                         `Country`, `Customer`,
                         `is_backbone`, `is_priority`,
                         `on_off_grid`, `month`, `year`, `data_date`)
                    VALUES
                        (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURDATE())
                    """,
                    (
                        unit_id,
                        unit_name,
                        group_name,
                        country,
                        customer,
                        is_backbone,
                        is_priority,
                        on_off_grid,
                        month,
                        year,
                    ),
                )
                inserted += 1

        cnx.commit()

        logging.info(f"Rows processed: {len(df)}")
        logging.info(f"Updated: {updated}")
        logging.info(f"Inserted: {inserted}")
        logging.info(f"Missing in Dim_unit: {missing_dim}")
        logging.info("Script completed successfully")

        # Archive the processed file
        archive_file(EXCEL_FILE)

        print(
            f"Processed: {len(df)} | Updated: {updated} | "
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
