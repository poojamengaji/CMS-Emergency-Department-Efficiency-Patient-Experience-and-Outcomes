import pandas as pd
from common import load_csv, clean_common, save_workbook

INPUT_FILE = 'Hospital_General_Information.csv'

def preprocess():
    df = clean_common(load_csv(INPUT_FILE)).iloc[:, :13].copy()  # Professor's A:M instruction
    if 'Emergency Services' in df:
        df['Emergency_Service_Flag'] = df['Emergency Services'].map({'Yes': 1, 'No': 0}).astype('Int64')
    if 'Hospital Type' in df:
        df['Acute_Care_Flag'] = pd.Series(pd.NA, index=df.index, dtype='Int64')
        valid = df['Hospital Type'].notna()
        df.loc[valid, 'Acute_Care_Flag'] = (df.loc[valid, 'Hospital Type'] == 'Acute Care Hospitals').astype('int64')
    if 'Hospital Ownership' in df:
        government_values = {
            'Government - Federal', 'Government - State', 'Government - Local',
            'Government - Hospital District or Authority', 'Department of Defense',
            'Veterans Health Administration'
        }
        df['Government_Ownership_Flag'] = pd.Series(pd.NA, index=df.index, dtype='Int64')
        valid = df['Hospital Ownership'].notna()
        df.loc[valid, 'Government_Ownership_Flag'] = df.loc[valid, 'Hospital Ownership'].isin(government_values).astype('int64')
    birthing = 'Meets criteria for birthing friendly designation'
    if birthing in df:
        df['Birthing_Friendly_Flag'] = df[birthing].map({'Y': 1, 'No': 0}).astype('Int64')
    descriptions = {
        'Emergency_Service_Flag': 'Emergency services indicator: Yes=1, No=0; missing source values remain null.',
        'Acute_Care_Flag': 'Acute care hospital indicator: Acute Care Hospitals=1, other observed hospital types=0; missing source values remain null.',
        'Government_Ownership_Flag': 'Government ownership indicator: listed government ownership categories=1, other observed ownership categories=0; missing source values remain null.',
        'Birthing_Friendly_Flag': 'Birthing-friendly designation indicator: Yes=1, No=0; missing or unavailable values remain null.'
    }
    save_workbook(df, 'Hospital_General_Information_Clean.xlsx', descriptions)
    return df

if __name__ == '__main__': preprocess()
