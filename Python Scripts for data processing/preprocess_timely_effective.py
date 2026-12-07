import pandas as pd
from common import (
    load_csv,
    clean_common,
    add_numeric,
    save_workbook,
    save_measure_list,
)

INPUT_FILE = "Timely_and_Effective_Care-Hospital.csv"
OUTPUT_FILE = "Timely_and_Effective_Care-Hospital_Clean.xlsx"

# CMS EDV categories converted to one ordered category code.
EDV_CATEGORY_CODES = {
    "low": 1,
    "medium": 2,
    "high": 3,
    "very high": 4,
}


def preprocess():
    df = clean_common(load_csv(INPUT_FILE))

    # Keep the original CMS Score and create a numeric version for measures
    # whose Score is numeric. EDV labels will remain null in Score_Numeric.
    df = add_numeric(df, "Score")

    if not {"Measure ID", "Score"}.issubset(df.columns):
        raise ValueError("Input must contain 'Measure ID' and 'Score' columns.")

    # Identify EDV rows only. Other measure rows receive a blank category code
    # because EDV category is not applicable to those measures.
    edv_mask = (
        df["Measure ID"]
        .astype("string")
        .str.strip()
        .str.upper()
        .eq("EDV")
    )

    # Use a nullable integer column so missing EDV values stay blank, not zero.
    df["EDV_Category_Code"] = pd.Series(
        pd.NA, index=df.index, dtype="Int64"
    )

    edv_score = (
        df.loc[edv_mask, "Score"]
        .astype("string")
        .str.strip()
        .str.casefold()
    )

    mapped_codes = edv_score.map(EDV_CATEGORY_CODES)

    # Fail visibly if CMS introduces an unexpected nonblank EDV category.
    unexpected = edv_score.notna() & mapped_codes.isna()
    if unexpected.any():
        unexpected_values = sorted(edv_score[unexpected].unique().tolist())
        raise ValueError(
            "Unexpected EDV Score categories found: "
            f"{unexpected_values}. Update EDV_CATEGORY_CODES before proceeding."
        )

    df.loc[edv_mask, "EDV_Category_Code"] = mapped_codes.astype("Int64")

    # Retain the original CMS Score for auditability, Score_Numeric for
    # numeric-valued measures, and one EDV ordinal category variable.
    keep = [
        "Facility ID",
        "Facility Name",
        "State",
        "Condition",
        "Measure ID",
        "Measure Name",
        "Score",
        "Score_Numeric",
        "EDV_Category_Code",
        "Sample",
        "Start Date",
        "End Date",
    ]
    df = df[[col for col in keep if col in df.columns]]

    # Validate the EDV coding before saving.
    edv_output = df[
        df["Measure ID"].astype("string").str.strip().str.upper().eq("EDV")
    ]

    print("\nEDV category counts (1=Low, 2=Medium, 3=High, 4=Very High):")
    print(edv_output["EDV_Category_Code"].value_counts(dropna=False).sort_index())

    print("\nEDV records:", len(edv_output))
    print("EDV records with missing category:",
          int(edv_output["EDV_Category_Code"].isna().sum()))

    # The metadata is written by save_workbook into the workbook's metadata
    # sheet, alongside the cleaned Data sheet.
    descriptions = {
        "EDV_Category_Code": (
            "CMS-provided EDV category recoded as an ordered numeric category: "
            "1=Low, 2=Medium, 3=High, 4=Very High. Missing CMS EDV values remain null. "
            "This is a category code, not a measured ED patient count."
        )
    }

    transformations = {
        "EDV_Category_Code": (
            "Derived only for rows where Measure ID='EDV' by mapping the original "
            "CMS Score labels: Low=1, Medium=2, High=3, Very High=4. "
            "Non-EDV rows and missing EDV scores remain null."
        ),
        "Score": (
            "Original CMS Score retained without modification for traceability."
        ),
        "Score_Numeric": (
            "Numeric conversion of Score where the source value is numeric; "
            "categorical EDV labels remain null."
        ),
    }

    save_workbook(
        df,
        OUTPUT_FILE,
        descriptions,
        transformations,
    )

    save_measure_list(
        df,
        "Timely_Effective_Measure_List.xlsx",
    )

    return df


if __name__ == "__main__":
    preprocess()
