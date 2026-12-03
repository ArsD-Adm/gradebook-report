# gradebook-report

A small Python script that calculates student grade averages from CSV and Excel files and saves an Excel report.

## What it does

- Reads `grades.csv`, prints each student's average, and shows the highest and lowest.
- Reads `number.xlsx`, calculates each student's average, and saves a report to `grade_average.xlsx` with a best/worst summary at the bottom.
- Handles common problems: missing files, invalid grades, empty rows, and an output file that is open in Excel.

## Requirements

- Python 3
- openpyxl

```
pip install openpyxl
```

## Usage

Put the input files in the same folder as the script, then run it from that folder:

```
python averagecsv.py
```

## Input format

**grades.csv**: one student per row, name first, then integer grades:

```
Arsun,15,17,18
Sara,19,20,18
```

**number.xlsx**: first row is a header, column A is the student name, and the next columns are grades. Empty grades are counted as 0 (for example, absence).

## Output

`grade_average.xlsx` with `Name` and `Average` columns, followed by the best and worst student.

![Example output](images/output-example.png)

## Notes

The sample data in this repository is fictional.

## What I practiced

File handling (CSV and Excel), error handling with try/except, and Git/GitHub.

