# attlog-to-excel

Turns the `attlog.dat` file from a fingerprint attendance reader into one clean Excel sheet: a row per employee, three columns per day (**in / out / hours**) and a **weekly total**. Plain values, no formulas, one tab. Built to work out hours for a small factory's payroll.

![sample output](images/sample_en.png)

## Input
The tab-separated `attlog.dat` that ZKTeco-style readers export to a USB drive (often named `<serial>_attlog.dat`):
```
        1	2026-09-05 07:09:00	1	0	1	0
```
Only the first two fields are used: user ID and timestamp. Blank or broken lines are skipped.

Optional: a names file, a CSV with `id,name` (see [`examples/names.csv`](examples/names.csv)). Everyone listed there gets a row, even with no punches.

## Usage
```
pip install -r requirements.txt
python attlog_to_excel.py attlog.dat -n names.csv -o attendance.xlsx
```

| Option | What it does |
|---|---|
| `-n, --names FILE` | CSV with `id,name` per employee |
| `-o, --output FILE` | Output `.xlsx` (default: next to the input) |
| `--from`, `--to YYYY-MM-DD` | Keep only this date range |
| `--week-start sat` | First day of the work week, `mon`...`sun` (default `sat`) |
| `--lang en` / `--lang ar` | Header language; `ar` also makes the sheet right-to-left |
| `--24h` | 24-hour clock instead of AM/PM |
| `--all-days` | Also show days with no punches at all (e.g. Fridays) |

Try it on the made-up sample:
```
python attlog_to_excel.py examples/sample_attlog.dat -n examples/names.csv --lang ar
```
![Arabic output](images/sample_ar.png)

## How punches are read
- First punch of the day = in, last punch = out, hours = out - in.
- A day with a single punch shows the in time only and no hours, so a missed punch-out stands out.
- Extra punches in between (a double press at the door) are ignored.
- A day only gets columns if somebody punched (unless `--all-days`), so rest days drop out on their own.

## Limitations
- A night shift that crosses midnight is split into two days.
- Breaks are not deducted: hours run from the first punch to the last.

## Privacy
Attendance logs and names are personal data. The `.gitignore` keeps `*.dat` and `*.xlsx` out of the repository (apart from the made-up sample), so a real export is not committed by accident.

Made by Huthaifa Foudeh.

## License
[MIT](LICENSE)
