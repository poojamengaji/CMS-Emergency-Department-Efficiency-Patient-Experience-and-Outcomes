import pandas as pd
from common import load_csv, clean_common, add_numeric, save_workbook, save_measure_list

INPUT_FILE = 'Medicare_Hospital_Spending_Per_Patient-Hospital.csv'


def preprocess():
    # Load and apply the same shared cleaning steps used by the HCAHPS pipeline.
    df = clean_common(load_csv(INPUT_FILE))

    # CMS publishes the MSPB result in Score. Preserve the source text and
    # create a numeric field for analysis; values such as N/A become null.
    if 'Score' in df.columns:
        df = add_numeric(df, 'Score')

    # Retain hospital identifiers, measure details, the original score,
    # footnote, and reporting period. Keep only fields present in the source
    # so minor CMS schema changes do not break preprocessing.
    keep = [
        'Facility ID',
        'Facility Name',
        'Address',
        'City/Town',
        'State',
        'ZIP Code',
        'County/Parish',
        'Telephone Number',
        'Measure ID',
        'Measure Name',
        'Score',
        'Score_Numeric',
        'Footnote',
        'Start Date',
        'End Date'
    ]
    df = df[[col for col in keep if col in df.columns]]

    descriptions = {
        'Score': 'Original CMS Medicare Spending Per Beneficiary (MSPB) score as published; retained without alteration.',
        'Score_Numeric': 'Numeric MSPB score parsed from the original Score field. Values such as N/A or nonnumeric suppression values are null.',
        'Footnote': 'Original CMS footnote/code associated with the MSPB score; retained as text because it may explain unavailable or qualified results.',
        'Measure ID': 'CMS identifier for the MSPB measure.',
        'Start Date': 'Beginning of the CMS reporting period.',
        'End Date': 'End of the CMS reporting period.'
    }

    transformations = {
        'Score_Numeric': 'Convert Score to numeric using the shared add_numeric helper; do not impute missing or unavailable scores.',
        'Footnote': 'Retained as source text; not converted to numeric.',
        'Facility ID': 'Retained as the hospital-level join key; preserve leading zeros.'
    }

    save_workbook(
        df,
        'Medicare_Hospital_Spending_Per_Patient-Hospital_Clean.xlsx',
        descriptions,
        transformations
    )
    save_measure_list(df, 'MSPB_Measure_List.xlsx')

    # Report duplicate hospital/measure/period records for review.
    duplicate_keys = [
        col for col in ['Facility ID', 'Measure ID', 'Start Date', 'End Date']
        if col in df.columns
    ]
    if duplicate_keys:
        duplicate_count = int(df.duplicated(subset=duplicate_keys, keep=False).sum())
        print(f'Duplicate rows by {duplicate_keys}: {duplicate_count}')

    print(f'Processed rows: {len(df):,}')
    print(f'Unique hospitals: {df["Facility ID"].nunique(dropna=True):,}' if 'Facility ID' in df.columns else 'Facility ID column not found.')
    print('Output: Medicare_Hospital_Spending_Per_Patient-Hospital_Clean.xlsx')
    print('Output: MSPB_Measure_List.xlsx')
    return df


if __name__ == '__main__':
    preprocess()
