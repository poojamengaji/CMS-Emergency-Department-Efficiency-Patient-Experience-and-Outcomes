from preprocess_hospital_general import preprocess as hospital_general
from preprocess_timely_effective import preprocess as timely_effective
from preprocess_hcahps import preprocess as hcahps
from preprocess_complications_deaths import preprocess as complications_deaths
from preprocess_unplanned_visits import preprocess as unplanned_visits


def main():
    jobs = [
        ('Hospital General Information', hospital_general),
        ('Timely and Effective Care', timely_effective),
        ('HCAHPS', hcahps),
        ('Complications and Deaths', complications_deaths),
        ('Unplanned Hospital Visits', unplanned_visits),
    ]
    for name, job in jobs:
        print(f'\n=== Processing {name} ===')
        job()
    print('\nDone. Excel workbooks saved under data/Clean_Data.')

if __name__ == '__main__':
    main()
