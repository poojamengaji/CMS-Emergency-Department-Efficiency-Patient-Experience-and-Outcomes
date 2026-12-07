import pandas as pd
from common import load_csv, clean_common, add_numeric, save_workbook, save_measure_list

INPUT_FILE = 'HCAHPS-Hospital.csv'

def preprocess():
    df = clean_common(load_csv(INPUT_FILE))
    numeric_cols = ['HCAHPS Answer Percent','HCAHPS Linear Mean Value','Number of Completed Surveys','Survey Response Rate Percent']
    for col in numeric_cols: df = add_numeric(df, col)
    # Preserve both star-rating source fields; derive a 1-5 numeric rating when present.
    rating_col = 'Patient Survey Star Rating'
    if rating_col in df.columns:
        df['Patient_Survey_Star_Rating_Numeric'] = pd.to_numeric(
            df[rating_col].astype('string').str.extract(r'(\d+(?:\.\d+)?)', expand=False), errors='coerce'
        )
    keep = ['Facility ID','Facility Name','State','HCAHPS Measure ID','HCAHPS Question','HCAHPS Answer Description',
            'HCAHPS Answer Percent','HCAHPS Answer Percent_Numeric','HCAHPS Linear Mean Value','HCAHPS Linear Mean Value_Numeric',
            'Number of Completed Surveys','Number of Completed Surveys_Numeric','Survey Response Rate Percent',
            'Survey Response Rate Percent_Numeric','Patient Survey Star Rating','Patient_Survey_Star_Rating_Numeric',
            'Patient Survey Star Rating Footnote','Start Date','End Date']
    df = df[[c for c in keep if c in df.columns]]
    descriptions = {
        'Patient Survey Star Rating': 'Original CMS patient survey star rating text; retained without alteration.',
        'Patient_Survey_Star_Rating_Numeric': 'Numeric star rating parsed from the original rating (typically 1-5); unavailable or unparseable values are null.',
        'Patient Survey Star Rating Footnote': 'Original CMS footnote/code associated with the star rating; retained as text because it explains rating availability or qualification.'
    }
    transformations = {'Patient_Survey_Star_Rating_Numeric': 'Extract numeric value from Patient Survey Star Rating; no rating is imputed.',
                       'Patient Survey Star Rating Footnote': 'Retained as source text; not converted to numeric.'}
    save_workbook(df, 'HCAHPS-Hospital_Clean.xlsx', descriptions, transformations)
    save_measure_list(df, 'HCAHPS_Measure_List.xlsx')
    return df

if __name__ == '__main__': preprocess()
