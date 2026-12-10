#!/usr/bin/env python3
import os, json, csv, io

JSONL = "/tmp/opencode/ledger.jsonl"
OUT_DIR = "Mobile Number Database Part 1/Part one/arranged"
LEDGER = os.path.join(OUT_DIR, "Removed_Records_Ledger.csv")
SUMMARY = os.path.join(OUT_DIR, "Removed_Summary_Per_File.csv")

HEADER = "Mobile,Reason,Kept_SNo,Kept_Source_File,Removed_From_File,Removed_Name,Removed_Email,Removed_Address\r\n".encode()

# ---- pass 1: totals + per-file summary (read only) ----
tot = {'files': 0, 'rows': 0, 'ok': 0, 'dup': 0, 'bare': 0, 'invalid': 0, 'mismatch': 0}
files = []
with open(JSONL, encoding='utf-8') as f:
    for line in f:
        if '"t": "file"' in line:
            j = json.loads(line)
            files.append(j)
            tot['files'] += 1
            for k in ('rows', 'ok', 'dup', 'bare', 'invalid', 'mismatch'):
                tot[k] += j.get(k, 0)
print("TOTALS", json.dumps(tot))

with open(SUMMARY, 'w', encoding='utf-8-sig', newline='') as f:
    w = csv.writer(f)
    w.writerow(["Source_File", "Rows_Read", "Kept", "Duplicates_Removed", "Bare_Ranges_Removed", "Invalid_Removed"])
    for j in sorted(files, key=lambda x: x['file']):
        w.writerow([j['file'], j['rows'], j['ok'], j['dup'], j['bare'], j['invalid']])

# ---- pass 2: in-place transform JSONL -> ledger CSV ----
def esc(s):
    s = str(s).replace('\r', ' ').replace('\n', ' ')
    if any(c in s for c in ',"'):
        return '"' + s.replace('"', '""') + '"'
    return s

CH = 8 * 1024 * 1024
n_dup = n_inv = 0
with open(JSONL, 'r+b') as f:
    f.seek(0, 2)
    size = f.tell()
    read_pos = write_pos = 0
    remainder = b''
    first = True
    while read_pos < size:
        f.seek(read_pos)
        chunk = f.read(CH)
        read_pos += len(chunk)
        data = remainder + chunk
        lines = data.split(b'\n')
        remainder = lines.pop()
        out = []
        for ln in lines:
            if not ln:
                continue
            if b'"t": "dup"' in ln:
                j = json.loads(ln)
                out.append((f"{j['m']},Duplicate,{j['sno']},{esc(j['ksrc'])},{esc(j['rsrc'])},"
                            f"{esc(j['name'])},{esc(j['email'])},{esc(j['addr'])}\r\n").encode())
                n_dup += 1
            elif b'"t": "inv"' in ln:
                j = json.loads(ln)
                out.append((f"{esc(j['raw'])},Invalid,,,,{esc(j['rsrc'])},,\r\n").encode())
                n_inv += 1
        payload = b''.join(out)
        if first:
            payload = HEADER + payload
            first = False
        assert write_pos + len(payload) <= read_pos, "in-place overflow"
        f.seek(write_pos)
        f.write(payload)
        write_pos += len(payload)
    f.truncate(write_pos)

os.replace(JSONL, LEDGER)
print(f"ledger written: dup={n_dup:,} invalid={n_inv:,} bytes={write_pos:,} -> {LEDGER}")
