from pathlib import Path
import pandas as pd
import numpy as np
import pyodbc
import win32com.client


# ============================================================
# CONFIGURATION
# ============================================================

CLEAN_DIR = Path(r"data\Clean_Data")
DATABASE_PATH = Path(r"data\CMS_Hospital_Research.accdb")


FILES = {
    "Hospital_General":
        "Hospital_General_Information_Clean.csv",

    "Timely_Effective_Care":
        "Timely_and_Effective_Care-Hospital_Clean.csv",

    "HCAHPS":
        "HCAHPS-Hospital_Clean.csv",

    "Complications_Deaths":
        "Complications_and_Deaths-Hospital_Clean.csv",

    "Unplanned_Visits":
        "Unplanned_Hospital_Visits-Hospital_Clean.csv"
}


# ============================================================
# CREATE ACCESS DATABASE
# ============================================================

def create_database():

    if DATABASE_PATH.exists():
        print(f"Database already exists: {DATABASE_PATH}")
        return

    DATABASE_PATH.parent.mkdir(
        parents=True,
        exist_ok=True
    )

    catalog = win32com.client.Dispatch(
        "ADOX.Catalog"
    )

    connection_string = (
        "Provider=Microsoft.ACE.OLEDB.12.0;"
        f"Data Source={DATABASE_PATH.resolve()};"
    )

    catalog.Create(connection_string)

    print(
        f"Created Access database: "
        f"{DATABASE_PATH}"
    )


# ============================================================
# CONNECT TO ACCESS
# ============================================================

def get_connection():

    connection_string = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={DATABASE_PATH.resolve()};"
    )

    return pyodbc.connect(
        connection_string
    )


# ============================================================
# PREPARE DATAFRAME
# ============================================================

def prepare_dataframe(df):

    # Facility ID must remain text
    if "Facility ID" in df.columns:

        df["Facility ID"] = (
            df["Facility ID"]
            .astype("string")
            .str.strip()
        )

    # ZIP must remain text
    if "ZIP Code" in df.columns:

        df["ZIP Code"] = (
            df["ZIP Code"]
            .astype("string")
            .str.strip()
        )

    # Binary variables
    flag_columns = [
        col
        for col in df.columns
        if col.endswith("_Flag")
    ]

    for col in flag_columns:

        df[col] = pd.to_numeric(
            df[col],
            errors="coerce"
        ).astype("Int64")

    # Numeric fields created during preprocessing
    numeric_columns = [
        col
        for col in df.columns
        if col.endswith("_Numeric")
    ]

    for col in numeric_columns:

        df[col] = pd.to_numeric(
            df[col],
            errors="coerce"
        )

    # Hospital rating
    if "Hospital overall rating" in df.columns:

        df["Hospital overall rating"] = (
            pd.to_numeric(
                df["Hospital overall rating"],
                errors="coerce"
            )
        )

    return df


# ============================================================
# DETERMINE ACCESS DATATYPE
# ============================================================

def access_type(df, column):

    # IDs / codes that must remain text
    if column in [
        "Facility ID",
        "ZIP Code",
        "Measure ID",
        "HCAHPS Measure ID"
    ]:
        return "TEXT(50)"

    # State abbreviation
    if column == "State":
        return "TEXT(10)"

    # Binary variables
    if column.endswith("_Flag"):
        return "BYTE"

    # Numeric versions
    if column.endswith("_Numeric"):
        return "DOUBLE"

    if column == "Hospital overall rating":
        return "DOUBLE"

    # Dates can remain text initially.
    # This avoids import conversion problems.
    if column in [
        "Start Date",
        "End Date"
    ]:
        return "TEXT(30)"

    # Determine text length
    values = (
        df[column]
        .dropna()
        .astype(str)
    )

    if len(values) == 0:
        return "TEXT(255)"

    max_length = values.str.len().max()

    if max_length > 255:
        return "LONGTEXT"

    return "TEXT(255)"


# ============================================================
# DROP TABLE IF ALREADY EXISTS
# ============================================================

def drop_table(cursor, table_name):

    try:

        cursor.execute(
            f"DROP TABLE [{table_name}]"
        )

        cursor.commit()

        print(
            f"Dropped existing table: "
            f"{table_name}"
        )

    except pyodbc.Error:
        pass


# ============================================================
# CREATE TABLE
# ============================================================

def create_table(
    cursor,
    table_name,
    df
):

    fields = []

    for column in df.columns:

        datatype = access_type(
            df,
            column
        )

        fields.append(
            f"[{column}] {datatype}"
        )

    sql = (
        f"CREATE TABLE [{table_name}] "
        f"({', '.join(fields)})"
    )

    cursor.execute(sql)

    cursor.commit()

    print(
        f"Created table: "
        f"{table_name}"
    )


# ============================================================
# INSERT ROWS
# ============================================================

def insert_rows(
    cursor,
    table_name,
    df
):

    columns = list(df.columns)

    column_list = ", ".join(
        f"[{c}]"
        for c in columns
    )

    parameters = ", ".join(
        "?"
        for _ in columns
    )

    sql = (
        f"INSERT INTO [{table_name}] "
        f"({column_list}) "
        f"VALUES ({parameters})"
    )

    # Convert Pandas NaN / NA to Python None
    insert_df = (
        df.astype(object)
        .where(pd.notnull(df), None)
    )

    batch_size = 1000

    total = len(insert_df)

    for start in range(
        0,
        total,
        batch_size
    ):

        end = min(
            start + batch_size,
            total
        )

        records = list(
            insert_df
            .iloc[start:end]
            .itertuples(
                index=False,
                name=None
            )
        )

        cursor.executemany(
            sql,
            records
        )

        cursor.commit()

        print(
            f"{table_name}: "
            f"{end:,}/{total:,} rows"
        )


# ============================================================
# LOAD ONE CSV
# ============================================================

def load_dataset(
    connection,
    table_name,
    filename
):

    file_path = (
        CLEAN_DIR /
        filename
    )

    print("\n" + "=" * 70)

    print(
        f"Loading: {file_path}"
    )

    df = pd.read_csv(
        file_path,
        dtype=str,
        low_memory=False
    )

    df = prepare_dataframe(df)

    print(
        f"Rows: {len(df):,}"
    )

    print(
        f"Columns: {len(df.columns)}"
    )

    cursor = connection.cursor()

    drop_table(
        cursor,
        table_name
    )

    create_table(
        cursor,
        table_name,
        df
    )

    insert_rows(
        cursor,
        table_name,
        df
    )

    print(
        f"Completed: {table_name}"
    )


# ============================================================
# MAIN
# ============================================================

def main():

    print("=" * 70)
    print("CMS DATA -> MICROSOFT ACCESS")
    print("=" * 70)

    create_database()

    connection = get_connection()

    try:

        for table_name, filename in FILES.items():

            load_dataset(
                connection,
                table_name,
                filename
            )

    finally:

        connection.close()

    print("\n" + "=" * 70)

    print("ALL TABLES LOADED")

    print("=" * 70)

    print(
        f"\nDatabase created at:\n"
        f"{DATABASE_PATH.resolve()}"
    )


if __name__ == "__main__":
    main()