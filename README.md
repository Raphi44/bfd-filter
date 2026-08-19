# BFD Processor

Web app for processing Fam DataExport Excel/CSV files.

## What it does

1. Accepts `.xlsx`, `.xls`, or `.csv` uploads
2. Removes specified columns (Address, Alarm Name, etc.)
3. Keeps only rows where **Entity Type** contains `BFD` (excludes `ISIS` and `BGP`)
4. Adds two empty columns: **הערות נוק** and **הערות הנדסה**
5. Exports as `BFD DD-MM-YY.xlsx` (yesterday's date)

## Run locally

Open `index.html` in a browser, or serve with any static server:

```bash
python3 -m http.server 8080
```

Then open http://localhost:8080
