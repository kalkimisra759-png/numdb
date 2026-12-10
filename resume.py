#!/usr/bin/env python3
import os, sys, csv, io, json, zipfile, shutil
sys.path.insert(0, '/tmp/opencode')
import process as P
from openpyxl import load_workbook
import xlrd

OUT_CSV = "Mobile Number Database Part 1/Part one/arranged/Mobile_Database_Arranged.csv"
ZIP = "Mobile Number Database Part 1.zip"
ZIP_ROOT = "91. Mobile Number Database/"
MIN_FREE = 200 * 1024 * 1024


class AppendWriter(P.Writer):
    def __init__(self, seen, sno):
        self.f = open(OUT_CSV, 'a', newline='', encoding='utf-8')
        self.w = csv.writer(self.f)
        self.seen = seen
        self.sno = sno

    def add(self, mobile, name, city, state, pin, addr, email, op, conn, src):
        if not (name or city or state or pin or addr or email):
            return 'bare'
        k = int(mobile)
        if k in self.seen:
            return 'dup'
        self.seen.add(k)
        self.sno += 1
        self.w.writerow([self.sno, mobile, name, city, state, pin, addr, email, op, conn, src])
        return 'ok'


def main():
    # Rebuild state from the CSV written so far
    seen = set()
    sources = set()
    last_src = None
    n = 0
    with open(OUT_CSV, encoding='utf-8-sig', newline='') as f:
        rd = csv.reader(f)
        next(rd, None)
        for r in rd:
            if len(r) < 2:
                continue
            try:
                k = int(r[1])
            except ValueError:
                continue
            seen.add(k)
            n += 1
            src = r[10] if len(r) > 10 else ''
            sources.add(src)
            last_src = src
    print(f"existing records: {n}, sources seen: {len(sources)}, last source: {last_src}", flush=True)

    z = zipfile.ZipFile(ZIP)
    entries = sorted(i.filename for i in z.infolist()
                     if not i.is_dir() and i.filename.startswith(ZIP_ROOT)
                     and i.filename.lower().rsplit('.', 1)[-1] in ('xlsx', 'xls', 'csv'))
    remaining = [e for e in entries
                 if e[len(ZIP_ROOT):] not in sources and '~$' not in e]
    if last_src:
        remaining.append(ZIP_ROOT + last_src)
    remaining = sorted(set(remaining))
    print(f"zip data entries: {len(entries)}, to process now: {len(remaining)}", flush=True)

    writer = AppendWriter(seen, sno=n)
    total = {'rows': 0, 'ok': 0, 'dup': 0, 'invalid': 0, 'bare': 0, 'skipped_sheets': 0, 'errors': 0}
    report = []
    for zn in remaining:
        rel = zn[len(ZIP_ROOT):]
        stats = {'file': rel, 'rows': 0, 'ok': 0, 'dup': 0, 'invalid': 0,
                 'bare': 0, 'skipped_sheets': 0, 'errors': 0}
        if shutil.disk_usage('.').free < MIN_FREE:
            print("STOPPING: low disk space", flush=True)
            break
        ext = rel.lower().rsplit('.', 1)[-1]
        try:
            if ext == 'xlsx':
                wb = load_workbook(io.BytesIO(z.read(zn)), read_only=True, data_only=True)
                try:
                    for ws in wb.worksheets:
                        P.process_rows(ws.iter_rows(values_only=True), rel, writer, stats, ws.title)
                finally:
                    wb.close()
            elif ext == 'xls':
                book = xlrd.open_workbook(file_contents=z.read(zn))
                for sh in book.sheets():
                    rowsg = ([sh.cell_value(i, j) for j in range(sh.ncols)] for i in range(sh.nrows))
                    P.process_rows(rowsg, rel, writer, stats, sh.name)
            elif ext == 'csv':
                txt = io.StringIO(z.read(zn).decode('utf-8', 'replace'))
                P.process_rows(csv.reader(txt), rel, writer, stats, 'csv')
        except Exception as e:
            stats['errors'] += 1
            stats['error_msg'] = str(e)[:300]
            print(f"ERROR {rel}: {e}", flush=True)
            report.append(stats)
            continue
        report.append(stats)
        for k in total:
            total[k] += stats.get(k, 0)
        print(f"[{stats['ok']:7d} ok | {stats['dup']:6d} dup | {stats['invalid']:6d} inv | "
              f"{stats['bare']:7d} bare | {stats['rows']:8d} rows] {rel}", flush=True)

    writer.close()
    print("DONE", json.dumps(total), "final rows:", writer.sno, flush=True)
    with open('/tmp/opencode/resume_report.json', 'w') as f:
        json.dump({'totals': total, 'files': report}, f, indent=1)


if __name__ == '__main__':
    main()
