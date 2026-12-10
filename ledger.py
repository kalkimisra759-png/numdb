#!/usr/bin/env python3
"""Replay all sources and produce a removal ledger linking each removed record to its kept record."""
import os, sys, csv, io, json, zipfile
sys.path.insert(0, '/tmp/opencode')
import process as P
from openpyxl import load_workbook
import xlrd

OUT_CSV = "Mobile Number Database Part 1/Part one/arranged/Mobile_Database_Arranged.csv"
ZIP = "Mobile Number Database Part 1.zip"
ZIP_ROOT = "91. Mobile Number Database/"
JSONL = "/tmp/opencode/ledger.jsonl"

# ---------- load kept records ----------
kept = {}          # mobile(int) -> (sno, source)
order_ok = 0
with open(OUT_CSV, encoding='utf-8-sig', newline='') as f:
    rd = csv.reader(f)
    next(rd, None)
    for r in rd:
        if len(r) < 11:
            continue
        kept[int(r[1])] = (int(r[0]), r[10])
        order_ok += 1
print(f"kept records loaded: {len(kept):,}")

# ---------- resume state ----------
done_files = set()
first_seen = {}    # mobile -> source file of first kept occurrence (only for done files)
summary = {}       # file -> dict
if os.path.exists(JSONL):
    with open(JSONL, encoding='utf-8') as f:
        for line in f:
            try:
                j = json.loads(line)
            except json.JSONDecodeError:
                continue
            if j.get('t') == 'file':
                done_files.add(j['file'])
                summary[j['file']] = j
for m, (sno, src) in kept.items():
    if src in done_files:
        first_seen[m] = src
print(f"resuming: {len(done_files)} files already in ledger, {len(first_seen):,} first-seen mobiles")

z = zipfile.ZipFile(ZIP)
entries = sorted(i.filename for i in z.infolist()
                 if not i.is_dir() and i.filename.startswith(ZIP_ROOT)
                 and i.filename.lower().rsplit('.', 1)[-1] in ('xlsx', 'xls', 'csv')
                 and '~$' not in i.filename)
todo = [e for e in entries if e[len(ZIP_ROOT):] not in done_files]
print(f"data entries: {len(entries)}, still to replay: {len(todo)}")

out = open(JSONL, 'a', encoding='utf-8')


def emit(obj):
    out.write(json.dumps(obj, ensure_ascii=False) + '\n')


def classify_row(r, cols, header):
    """Same logic as process.handle_mapped; returns ('invalid', raw) / ('mobile', m, fields...)."""
    if not any(c is not None and str(c).strip() for c in r):
        return None
    mobile = None
    raw_last = None
    for i in cols['mobile']:
        v = r[i] if i < len(r) else None
        if isinstance(v, str) and P.hnorm(v) in ('mobile', 'mobile no', 'mobile no.', 'mobileno',
                                                 'mobile number', 'telephone number', 'phone'):
            continue
        raw_last = v
        mobile = P.norm_mobile(v)
        if mobile:
            break
    if not mobile:
        return ('invalid', P.norm(raw_last))
    vals = []
    for i in range(len(r)):
        s = P.norm(r[i]).strip()
        if s:
            vals.append((header[i] if i < len(header) else '', s))
    return ('mobile', mobile, vals)


def process(rows_iter, rel, stats):
    buf = []
    it = iter(rows_iter)
    for r in it:
        if r is None:
            continue
        buf.append(list(r))
        if len(buf) >= 15:
            break
    if not buf:
        return
    hidx, header = P.detect_header(buf)
    if hidx is not None:
        cols = {k: [] for k in ('mobile', 'name', 'city', 'state', 'pin', 'addr', 'email', 'op', 'conn')}
        for i, h in enumerate(header):
            if not h:
                continue
            if P.is_mobile_col(h): cols['mobile'].append(i)
            if P.is_name_col(h): cols['name'].append(i)
            if P.is_city_col(h): cols['city'].append(i)
            if P.is_state_col(h): cols['state'].append(i)
            if P.is_pin_col(h): cols['pin'].append(i)
            if P.is_addr_col(h): cols['addr'].append(i)
            if P.is_email_col(h): cols['email'].append(i)
            if P.is_op_col(h): cols['op'].append(i)
            if P.is_conn_col(h): cols['conn'].append(i)
        if not cols['mobile']:
            return
        for r in __import__('itertools').chain(buf[hidx + 1:], it):
            r = list(r)
            c = classify_row(r, cols, header)
            if c is None:
                continue
            stats['rows'] += 1
            if c[0] == 'invalid':
                stats['invalid'] += 1
                emit({'t': 'inv', 'raw': c[1][:80], 'rsrc': rel})
                continue
            _, m, vals = c

            def pick(keys):
                for h, s in vals:
                    if any(k(h) for k in keys):
                        return s
                return ''
            name = pick([lambda h: h == 'name']) or ' '.join(
                dict.fromkeys(s for h, s in vals if P.is_name_col(h)))
            email = next((s for h, s in vals if P.is_email_col(h) and '@' in s), '')
            addr = ', '.join(dict.fromkeys(s for h, s in vals if P.is_addr_col(h)))
            city = next((s for h, s in vals if P.is_city_col(h)), '')
            state = next((s for h, s in vals if P.is_state_col(h)), '')
            pin = next((s for h, s in vals if P.is_pin_col(h)), '')
            if not (name or city or state or pin or addr or email):
                stats['bare'] += 1
                continue
            k = int(m)
            if k in first_seen:
                stats['dup'] += 1
                kk = kept.get(k)
                emit({'t': 'dup', 'm': m, 'sno': kk[0] if kk else '', 'ksrc': kk[1] if kk else '',
                      'rsrc': rel, 'name': name[:80], 'email': email[:80], 'addr': addr[:150]})
            else:
                first_seen[k] = rel
                stats['ok'] += 1
                kk = kept.get(k)
                if kk and kk[1] != rel:
                    stats['mismatch'] += 1
    else:
        if not P.looks_headerless(buf):
            return
        for r in __import__('itertools').chain(buf, it):
            if r is None:
                continue
            for cell in r:
                if cell is None or (isinstance(cell, str) and not cell.strip()):
                    continue
                stats['rows'] += 1
                m = P.norm_mobile(cell)
                if not m:
                    stats['invalid'] += 1
                    continue
                stats['bare'] += 1


for zn in todo:
    rel = zn[len(ZIP_ROOT):]
    stats = {'file': rel, 'rows': 0, 'ok': 0, 'dup': 0, 'bare': 0, 'invalid': 0, 'mismatch': 0}
    ext = rel.lower().rsplit('.', 1)[-1]
    try:
        if ext == 'xlsx':
            wb = load_workbook(io.BytesIO(z.read(zn)), read_only=True, data_only=True)
            try:
                for ws in wb.worksheets:
                    process(ws.iter_rows(values_only=True), rel, stats)
            finally:
                wb.close()
        elif ext == 'xls':
            book = xlrd.open_workbook(file_contents=z.read(zn))
            for sh in book.sheets():
                rowsg = ([sh.cell_value(i, j) for j in range(sh.ncols)] for i in range(sh.nrows))
                process(rowsg, rel, stats)
        elif ext == 'csv':
            txt = io.StringIO(z.read(zn).decode('utf-8', 'replace'))
            process(csv.reader(txt), rel, stats)
    except Exception as e:
        print(f"ERROR {rel}: {e}", flush=True)
        stats['error'] = str(e)[:200]
    stats['t'] = 'file'
    emit(stats)
    out.flush()
    print(f"[ok {stats['ok']:7d} | dup {stats['dup']:6d} | bare {stats['bare']:9d} | inv {stats['invalid']:6d} | mm {stats['mismatch']:4d}] {rel}", flush=True)

out.close()
print("REPLAY COMPLETE", flush=True)
