import csv
import json
from datetime import date, timedelta
from pathlib import Path

root = Path(__file__).parent
start = date(2027, 1, 11)
days = [start + timedelta(days=i) for i in range(3)]
dates = [f'{day:%a} {day.month}/{day.day}' for day in days]
providers = {f'{day}:{kind}': ('ALS' if day == start and kind == 'AM' else 'BLS')
             for day in days for kind in ('AM', 'PM', 'NIGHT')}
providers[f'{days[-1]}:NIGHT'] = 'CLOSED'
cfg = dict(block_start=days[0].isoformat(), block_end=days[-1].isoformat(),
           shift_providers=providers, form_csv='Example responses.csv',
           output_xlsx='outputs/schedule.xlsx',
           hours=dict(ambulance_emt=12, campus_emt=3, campus_bert=6),
           campus_capacity=2, solver_time_limit_s=10, solver_workers=1,
           master_schedule_export=dict(enabled=True, path='outputs/master_schedule.csv', block='DEMO'))
(root / 'config.json').write_text(json.dumps(cfg, indent=2))
header = ['Timestamp', 'Email Address', 'Are you an ambulance EMT or BERT member?',
          'First Name', 'Last Name', 'Driver Status', *[f'Ambulance Availability [{d}]' for d in dates],
          'First Name', 'Last Name', *[f'Campus Response Availability [{d}]' for d in dates],
          'Class/lab/conference conflicts']
with (root / 'Example responses.csv').open('w', newline='') as f:
    writer = csv.writer(f)
    writer.writerow(header)
    stamp = '1/6/2027 09:15:00'
    for first, driver, shifts in [('Alex', 'EVDT', ['AM', 'NIGHT', '']), ('Sam', 'Auth', ['PM', '', 'AM']),
                                  ('Jamie', 'EMT', ['AM,PM', '', 'PM']), ('Taylor', 'EMT', ['NIGHT', '', 'PM']),
                                  ('Jordan', 'EMT', ['', 'AM,PM', ''])]:
        writer.writerow([stamp, first.lower()+'@example.com', 'Ambulance EMT', first, 'Example', driver, *shifts,
                         '', '', '', '', '', 'None'])
    writer.writerow([stamp, 'riley@example.com', 'BERT member', '', '', '', '', '', '', 'Riley', 'Example', 'A,B', 'C,D', 'B', ''])

if __name__ == '__main__':
    print(f'Created a synthetic block in {root}')
