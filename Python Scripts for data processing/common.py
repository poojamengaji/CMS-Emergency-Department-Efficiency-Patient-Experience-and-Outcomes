from pathlib import Path
import re
import numpy as np
import pandas as pd

RAW_DIR = Path('data') / 'Raw_Data'
CLEAN_DIR = Path('data') / 'Clean_Data'
CLEAN_DIR.mkdir(parents=True, exist_ok=True)

NULL_TOKENS = {
    '', 'not available', 'not applicable', 'n/a', 'na', 'null', 'none',
    'not reported', 'no data'
}


def load_csv(filename):
    path = RAW_DIR / filename
    if not path.exists():
        raise FileNotFoundError(
            f"Source file not found: {path}. Place the original CMS CSV in data/Raw_Data."
        )
    print(f'Loading: {path}')
    return pd.read_csv(path, dtype='string', low_memory=False)


def clean_common(df):
    """Normalize whitespace and convert CMS unavailable/missing markers to true nulls."""
    df = df.copy()
    for col in df.columns:
        s = df[col].astype('string').str.strip()
        lower = s.str.casefold()
        df[col] = s.mask(lower.isin(NULL_TOKENS), pd.NA)
    if 'Facility ID' in df.columns:
        df['Facility ID'] = df['Facility ID'].astype('string').str.strip()
    return df


def add_numeric(df, col):
    if col in df.columns:
        df[f'{col}_Numeric'] = pd.to_numeric(df[col], errors='coerce')
    return df


def add_one_hot(df, col, prefix=None, drop_first=False):
    """One-hot encode a categorical field while retaining its original values."""
    if col not in df.columns:
        return df
    values = df[col].dropna().astype(str).unique().tolist()
    if len(values) <= 2:
        return df
    dummies = pd.get_dummies(df[col], prefix=prefix or col, prefix_sep='_', dtype='Int64',
                             dummy_na=False, drop_first=drop_first)
    # Preserve missingness as null in dummy fields, rather than assigning all zeroes.
    missing = df[col].isna()
    for c in dummies.columns:
        dummies.loc[missing, c] = pd.NA
    return pd.concat([df, dummies], axis=1)


def make_metadata(df, descriptions=None, transformations=None):
    descriptions = descriptions or {}
    transformations = transformations or {}
    rows = []
    for col in df.columns:
        dtype = str(df[col].dtype)
        rows.append({
            'Column_Name': col,
            'Description': descriptions.get(col, f'Field retained from the CMS source or derived during preprocessing: {col}.'),
            'Data_Type': dtype,
            'Transformation': transformations.get(col, 'Source value retained; unavailable markers converted to null.'),
            'Missing_Count': int(df[col].isna().sum())
        })
    return pd.DataFrame(rows)


def make_code_lookup(df):
    rows = []
    for col in ['Measure ID', 'HCAHPS Measure ID', 'Compared to National', 'Score',
                'Patient Survey Star Rating', 'Patient Survey Star Rating Footnote',
                'Condition', 'Hospital Type', 'Hospital Ownership', 'Emergency Services',
                'Meets criteria for birthing friendly designation']:
        if col in df.columns:
            vals = df[col].dropna().astype(str).value_counts().index.tolist()
            for val in vals:
                rows.append({'Source_Column': col, 'Source_Code_or_Value': val,
                             'Description': val if col not in ['Measure ID', 'HCAHPS Measure ID'] else 'CMS measure identifier; see CMS data dictionary for official definition.'})
    # Measure ID/name pairs are especially useful for interpreting CMS measures.
    if {'Measure ID', 'Measure Name'}.issubset(df.columns):
        pairs = df[['Measure ID', 'Measure Name']].dropna().drop_duplicates()
        for _, r in pairs.iterrows():
            rows.append({'Source_Column': 'Measure ID', 'Source_Code_or_Value': str(r['Measure ID']),
                         'Description': str(r['Measure Name'])})
    if {'HCAHPS Measure ID', 'HCAHPS Question'}.issubset(df.columns):
        pairs = df[['HCAHPS Measure ID', 'HCAHPS Question']].dropna().drop_duplicates()
        for _, r in pairs.iterrows():
            rows.append({'Source_Column': 'HCAHPS Measure ID', 'Source_Code_or_Value': str(r['HCAHPS Measure ID']),
                         'Description': str(r['HCAHPS Question'])})
    return pd.DataFrame(rows).drop_duplicates() if rows else pd.DataFrame(columns=['Source_Column','Source_Code_or_Value','Description'])


def save_workbook(df, filename, descriptions=None, transformations=None, code_lookup=None):
    path = CLEAN_DIR / filename
    metadata = make_metadata(df, descriptions, transformations)
    lookup = code_lookup if code_lookup is not None else make_code_lookup(df)
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Data', index=False)
        metadata.to_excel(writer, sheet_name='Metadata', index=False)
        lookup.to_excel(writer, sheet_name='Code_Lookup', index=False)
    print(f'Saved: {path}')


def save_measure_list(df, filename):
    cols = [c for c in ['Measure ID', 'Measure Name', 'HCAHPS Measure ID', 'HCAHPS Question'] if c in df.columns]
    if not cols:
        return
    measures = df[cols].drop_duplicates().sort_values(cols[0])
    path = CLEAN_DIR / filename
    measures.to_excel(path, index=False)
    print(f'Saved: {path}')


def profile_dataset(df, dataset_name):
    print(f'\n{dataset_name}: {len(df):,} rows x {len(df.columns)} columns')
    print(df.isna().sum().sort_values(ascending=False).to_string())
