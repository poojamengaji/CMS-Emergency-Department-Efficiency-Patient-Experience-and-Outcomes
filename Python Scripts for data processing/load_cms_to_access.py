"""
Import EVERY worksheet in CMS_Hospital_Access_Import.xlsx into Microsoft Access.
Each worksheet becomes an Access table with the same name.

Place this script, the Excel workbook, and the Access database in the same folder.
Default files:
    CMS_Hospital_Access_Import.xlsx
    CMS_Hospital_Research.accdb

Run:
    py load_cms_to_access.py

Replace/recreate tables with matching names:
    py load_cms_to_access.py --replace

Requirements (Windows):
    py -m pip install pandas openpyxl pyodbc pywin32

Notes:
- All worksheets are discovered automatically; no hard-coded sheet list.
- Facility IDs and code/ZIP fields are imported as text.
- A primary key is created only when a safe, unique key is detected.
  This avoids failing on historical tables with multiple rows per hospital.
- Blank rows are removed. No data rows are deduplicated or discarded.
"""

from pathlib import Path
import argparse
import re
import sys

import pandas as pd
import pyodbc
import win32com.client


# ---------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------

BASE_DIR = Path(r"D:\cms\cms_dataprocessing_py\data\msaccess")

EXCEL_PATH = BASE_DIR / "CMS_Hospital_Access_Import.xlsx"
ACCESS_PATH = BASE_DIR / "CMS_Hospital_Research.accdb"

TEXT_FIELDS = {
    "Facility_ID", "Facility ID", "ZIP Code", "ZIP_Code",
    "State", "Measure ID", "Measure_ID", "HCAHPS Measure ID",
    "HCAHPS_Measure_ID", "County/Parish", "County_Parish",
    "Telephone Number", "Phone Number", "CCN",
}
DATE_FIELDS = {"Start Date", "End Date", "Start_Date", "End_Date"}


def quote_identifier(name: str) -> str:
    return "[" + str(name).replace("]", "]]") + "]"


def normalize_facility_id(value):
    if pd.isna(value):
        return None
    value = str(value).strip()
    if value.lower() in {"", "nan", "none"}:
        return None
    if re.fullmatch(r"\d+\.0", value):
        value = value[:-2]
    if value.isdigit():
        value = value.zfill(6)
    return value


def clean_dataframe(df: pd.DataFrame, sheet_name: str) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    if any(not c or c.lower().startswith("unnamed:") for c in df.columns):
        bad = [c for c in df.columns if not c or c.lower().startswith("unnamed:")]
        raise ValueError(
            f"{sheet_name}: blank/unnamed column heading(s) found: {bad}. "
            "Fix the header row in Excel before importing."
        )

    if len(set(df.columns)) != len(df.columns):
        raise ValueError(f"{sheet_name}: duplicate column headings after trimming spaces.")

    df = df.dropna(how="all").reset_index(drop=True)

    # Standardize hospital ID column where present; some dictionary/reference
    # worksheets may not contain a hospital ID.
    facility_cols = [c for c in df.columns if c in {"Facility ID", "Facility_ID"}]
    if len(facility_cols) > 1:
        raise ValueError(f"{sheet_name}: both Facility ID and Facility_ID are present.")
    if facility_cols:
        source_col = facility_cols[0]
        if source_col != "Facility_ID":
            df = df.rename(columns={source_col: "Facility_ID"})
        df["Facility_ID"] = df["Facility_ID"].map(normalize_facility_id)

    for col in df.columns:
        if col in TEXT_FIELDS or col == "Facility_ID":
            df[col] = df[col].map(
                lambda x: None if pd.isna(x) else str(x).strip()
            )
        elif col in DATE_FIELDS:
            # Keep dates as text to preserve the source's exact reporting period.
            df[col] = df[col].map(
                lambda x: None if pd.isna(x) else str(x).strip()
            )
        elif pd.api.types.is_numeric_dtype(df[col]):
            df[col] = pd.to_numeric(df[col], errors="coerce")

    return df


def access_type(column: str, series: pd.Series) -> str:
    if column == "Facility_ID":
        return "TEXT(10)"
    if column in TEXT_FIELDS or column in DATE_FIELDS:
        return "TEXT(255)"

    if column.endswith("_Flag"):
        return "BYTE"

    nonblank = series.dropna()
    if len(nonblank):
        numeric = pd.to_numeric(nonblank, errors="coerce")
        if numeric.notna().all():
            return "DOUBLE"

    max_length = int(nonblank.astype(str).str.len().max()) if len(nonblank) else 1
    return "LONGTEXT" if max_length > 255 else "TEXT(255)"


def is_missing(value) -> bool:
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def convert_for_access(value, datatype: str):
    if is_missing(value):
        return None
    if datatype.startswith("TEXT") or datatype == "LONGTEXT":
        return str(value).strip()
    if datatype == "BYTE":
        number = pd.to_numeric(value, errors="coerce")
        if pd.isna(number):
            return None
        number = int(number)
        if not 0 <= number <= 255:
            raise ValueError(f"BYTE value out of range: {number}")
        return number
    if datatype == "DOUBLE":
        number = pd.to_numeric(value, errors="coerce")
        return None if pd.isna(number) else float(number)
    return value


def create_access_database_if_needed():
    if ACCESS_PATH.exists():
        print(f"Using Access database: {ACCESS_PATH}")
        return

    print(f"Creating Access database: {ACCESS_PATH}")
    catalog = win32com.client.Dispatch("ADOX.Catalog")
    catalog.Create(
        "Provider=Microsoft.ACE.OLEDB.12.0;"
        f"Data Source={ACCESS_PATH};"
    )
    catalog = None


def get_access_connection():
    connection_string = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={ACCESS_PATH};"
    )
    return pyodbc.connect(connection_string, autocommit=False)


def table_exists(cursor, table_name: str) -> bool:
    return bool(cursor.tables(table=table_name, tableType="TABLE").fetchall())


def choose_primary_key(df: pd.DataFrame):
    """
    Use a primary key only if a single column is fully populated and unique.
    Historical tables often have multiple records per Facility_ID, so in that
    case the table is created without a primary key rather than rejecting rows.
    """
    candidates = []
    for col in ("Facility_ID", "Measure ID", "Measure_ID"):
        if col in df.columns:
            candidates.append(col)

    for col in candidates:
        if df[col].notna().all() and not df[col].duplicated().any():
            return col
    return None


def import_sheet(connection, sheet_name: str, replace_existing: bool):
    cursor = connection.cursor()
    exists = table_exists(cursor, sheet_name)

    if exists and not replace_existing:
        print(f"SKIPPED: {sheet_name} already exists (use --replace to recreate).")
        return 0, 0, "SKIPPED"

    df = pd.read_excel(
        EXCEL_PATH, sheet_name=sheet_name, engine="openpyxl", dtype=object
    )
    df = clean_dataframe(df, sheet_name)

    if df.empty:
        print(f"WARNING: {sheet_name} contains no data rows; creating an empty table.")

    row_count, column_count = df.shape
    primary_key = choose_primary_key(df)

    if exists:
        cursor.execute(f"DROP TABLE {quote_identifier(sheet_name)}")
        connection.commit()

    field_defs = []
    field_types = {}
    for col in df.columns:
        field_types[col] = access_type(col, df[col])
        field_defs.append(f"{quote_identifier(col)} {field_types[col]}")

    if primary_key:
        pk_name = ("PK_" + sheet_name)[:60]
        field_defs.append(
            f"CONSTRAINT {quote_identifier(pk_name)} "
            f"PRIMARY KEY ({quote_identifier(primary_key)})"
        )

    if not field_defs:
        raise ValueError(f"{sheet_name}: no columns found.")

    cursor.execute(
        f"CREATE TABLE {quote_identifier(sheet_name)} "
        f"({', '.join(field_defs)})"
    )
    connection.commit()

    if row_count:
        cols = list(df.columns)
        insert_sql = (
            f"INSERT INTO {quote_identifier(sheet_name)} "
            f"({', '.join(quote_identifier(c) for c in cols)}) "
            f"VALUES ({', '.join('?' for _ in cols)})"
        )

        for start in range(0, row_count, 500):
            batch = df.iloc[start:start + 500]
            records = [
                tuple(convert_for_access(v, field_types[c]) for c, v in zip(cols, row))
                for row in batch.itertuples(index=False, name=None)
            ]
            cursor.executemany(insert_sql, records)
            connection.commit()

    cursor.execute(f"SELECT COUNT(*) FROM {quote_identifier(sheet_name)}")
    access_count = int(cursor.fetchone()[0])
    if access_count != row_count:
        raise RuntimeError(
            f"{sheet_name}: Excel rows={row_count}, Access rows={access_count}"
        )

    key_note = f", primary key={primary_key}" if primary_key else ", no single-column primary key"
    print(f"IMPORTED: {sheet_name} | {row_count:,} rows | {column_count} columns{key_note}")
    return row_count, column_count, "IMPORTED"


def main():
    parser = argparse.ArgumentParser(
        description="Import every worksheet in the CMS Excel workbook into Access."
    )
    parser.add_argument(
        "--replace",
        action="store_true",
        help="Drop and recreate matching Access tables before importing.",
    )
    args = parser.parse_args()

    if not EXCEL_PATH.exists():
        raise FileNotFoundError(
            f"Excel workbook not found: {EXCEL_PATH}\n"
            "Place CMS_Hospital_Access_Import.xlsx in the same folder as this script, "
            "or update EXCEL_PATH in the configuration section."
        )

    print("=" * 76)
    print("CMS EXCEL WORKSHEETS -> MICROSOFT ACCESS")
    print(f"Excel:   {EXCEL_PATH}")
    print(f"Access:  {ACCESS_PATH}")
    print(f"Replace: {args.replace}")
    print("=" * 76)

    excel_file = pd.ExcelFile(EXCEL_PATH, engine="openpyxl")
    worksheets = excel_file.sheet_names
    if not worksheets:
        raise ValueError("No worksheets found in the Excel workbook.")

    print(f"Found {len(worksheets)} worksheet(s):")
    for sheet in worksheets:
        print(f"  - {sheet}")

    create_access_database_if_needed()
    connection = get_access_connection()
    results = []

    try:
        for sheet in worksheets:
            results.append(
                (sheet, *import_sheet(connection, sheet, args.replace))
            )
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

    print("\n" + "=" * 76)
    print("IMPORT SUMMARY")
    print("=" * 76)
    for sheet, rows, columns, status in results:
        if status == "SKIPPED":
            print(f"{sheet:38s} SKIPPED")
        else:
            print(f"{sheet:38s} rows={rows:>10,} columns={columns:>3} {status}")
    print("\nImport completed.")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"\nERROR: {exc}")
        sys.exit(1)
