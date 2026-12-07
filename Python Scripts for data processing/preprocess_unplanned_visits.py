from common import load_csv, clean_common, add_numeric, add_one_hot, save_workbook, save_measure_list

INPUT_FILE = 'Unplanned_Hospital_Visits-Hospital.csv'

def preprocess():
    df = clean_common(load_csv(INPUT_FILE))
    for col in ['Score','Denominator','Number of Patients','Number of Discharges']:
        df = add_numeric(df, col)
    df = add_one_hot(df, 'Compared to National', prefix='Compared_to_National')
    keep = ['Facility ID','Facility Name','State','Measure ID','Measure Name','Compared to National',
            'Denominator','Denominator_Numeric','Score','Score_Numeric','Number of Patients','Number of Patients_Numeric',
            'Number of Discharges','Number of Discharges_Numeric','Start Date','End Date']
    keep += [c for c in df.columns if c.startswith('Compared_to_National_')]
    df = df[[c for c in keep if c in df.columns]]
    save_workbook(df, 'Unplanned_Hospital_Visits-Hospital_Clean.xlsx',
                  {'Compared to National': 'CMS comparison category relative to national performance; original category retained.'})
    save_measure_list(df, 'Unplanned_Visit_Measure_List.xlsx')
    return df

if __name__ == '__main__': preprocess()
