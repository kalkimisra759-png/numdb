#!/usr/bin/env python3
"""Build the searchable DuckDB database from the arranged CSV (or Excel).

Usage:
  python build_db.py --source Mobile_Database_Arranged.csv --out numdb.duckdb
  python build_db.py --source part1numdb.xlsx --out numdb.duckdb   (needs the DuckDB excel extension)
"""
import argparse
import os
import time

import duckdb


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True, help="arranged CSV or Excel file")
    ap.add_argument("--out", default="numdb.duckdb")
    args = ap.parse_args()

    src = os.path.abspath(args.source)
    if not os.path.exists(src):
        raise SystemExit(f"source not found: {src}")
    t = time.time()
    con = duckdb.connect(args.out)
    ext = src.lower().rsplit(".", 1)[-1]
    if ext == "csv":
        reader = f"read_csv_auto('{src}')"
    elif ext in ("xlsx", "xls"):
        con.execute("INSTALL excel; LOAD excel;")
        reader = f"read_xlsx('{src}', all_varchar=false)"
    else:
        raise SystemExit(f"unsupported source type: {ext}")
    con.execute(f"CREATE OR REPLACE TABLE records AS SELECT * FROM {reader}")
    n = con.execute("SELECT count(*) FROM records").fetchone()[0]
    con.close()
    print(f"built {args.out}: {n:,} records in {time.time() - t:.0f}s "
          f"({os.path.getsize(args.out) / 1e6:.0f} MB)")


if __name__ == "__main__":
    main()
