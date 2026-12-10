# numdb

Arranged mobile number database built from "91. Mobile Number Database Part 1",
plus a searchable web app.

## Contents

- **15,271,963 unique records** (de-duplicated, serial-numbered)
- Columns: `S.No, Mobile Number, Name, City, State/Circle, Pincode, Address, Email, Operator, Connection Type, Source File`
- Sources: 334 files, 110,976,436 raw rows
- Removed: 84.9M bare number ranges, 10.08M duplicates, 711K invalid numbers
- Missing fields merged from same-person records (phone/email matches)

## Files

- `data/InvalidrecordsPart1.xlsx` - the 711,003 invalid numbers, with source file
- `data/part1numdb.xlsx` - full Excel workbook (822 MB, 15 sheets, Git LFS)
- `Removed_Summary_Per_File.csv` - per-source-file breakdown (kept / duplicates / bare ranges / invalid)
- `*.py` - the processing pipeline used to build the dataset

## Search web app

`app.py` serves a web page + JSON API that can search anything in the database:
mobile number, name, email, address, city, state, pincode.

```bash
pip install -r requirements.txt
python build_db.py --source Mobile_Database_Arranged.csv --out numdb.duckdb   # once
python app.py            # http://localhost:8000
```

API:
- `/api/search?q=9845012345&page=1` - search (50 results per page)
- `/api/stats` - record count
- `/healthz` - health check

Deployment: `Dockerfile` and `render.yaml` are included (`docker build -t numdb . && docker run -p 8000:8000 -v $PWD/numdb.duckdb:/app/numdb.duckdb numdb`).
