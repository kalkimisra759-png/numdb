#!/usr/bin/env python3
"""Streaming merge: fill missing fields from same-person records (phone dupes via ledger, email matches)."""
import os, csv, gzip, collections

CSVP = "Mobile Number Database Part 1/Part one/arranged/Mobile_Database_Arranged.csv"
LEDGER_GZ = "Mobile Number Database Part 1/Part one/arranged/Removed_Records_Ledger.csv.gz"

# ---- 1. mobile -> missing fields, from removed duplicates ----
mob_fill = {}
with gzip.open(LEDGER_GZ, 'rt', encoding='utf-8-sig', newline='') as f:
    rd = csv.reader(f)
    next(rd, None)
    for r in rd:
        if len(r) < 8 or r[1] != 'Duplicate':
            continue
        nm, em, ad = r[5], r[6], r[7]
        if not (nm or em or ad):
            continue
        k = int(r[0])
        cur = mob_fill.get(k)
        if cur is None:
            mob_fill[k] = [nm, em, ad]
        else:
            for j, v in enumerate((nm, em, ad)):
                if v and not cur[j]:
                    cur[j] = v
print(f"duplicate records with extra info: {len(mob_fill):,}", flush=True)

def rows():
    with open(CSVP, encoding='utf-8-sig', newline='') as f:
        rd = csv.reader(f)
        header = next(rd)
        yield header
        yield from rd

# ---- 2. email counts ----
email_count = collections.Counter()
it = rows()
header = next(it)
for r in it:
    if r[7]:
        email_count[r[7].lower()] += 1
print(f"emails: {len(email_count):,}", flush=True)

# ---- 3. value sets for emails shared by 2..10 records ----
multi = {e for e, c in email_count.items() if 2 <= c <= 10}
sets = {e: [set() for _ in range(5)] for e in multi}
it = rows()
next(it)
for r in it:
    e = r[7].lower() if r[7] else ''
    s = sets.get(e)
    if s is not None:
        for j, col in enumerate((2, 3, 4, 5, 6)):
            if r[col]:
                s[j].add(r[col])
email_fill = {}
for e, s in sets.items():
    vals = [next(iter(x)) if len(x) == 1 else None for x in s]
    if any(vals):
        email_fill[e] = vals
print(f"multi-record emails: {len(multi):,}, emails with fillable fields: {len(email_fill):,}", flush=True)

# ---- 4. rewrite with fills ----
tmp = CSVP + '.tmp'
fills = collections.Counter()
with open(CSVP, encoding='utf-8-sig', newline='') as f, \
     open(tmp, 'w', encoding='utf-8-sig', newline='') as g:
    rd = csv.reader(f)
    w = csv.writer(g)
    w.writerow(next(rd))
    for r in rd:
        fl = mob_fill.get(int(r[1]))
        if fl:
            for j, col in ((0, 2), (1, 7), (2, 6)):  # name, email, address
                if not r[col] and fl[j]:
                    r[col] = fl[j]
                    fills['dup_' + 'NEA'[j]] += 1
        e = r[7].lower() if r[7] else ''
        ef = email_fill.get(e)
        if ef:
            for j, col in enumerate((2, 3, 4, 5, 6)):  # name, city, state, pin, address
                if not r[col] and ef[j]:
                    r[col] = ef[j]
                    fills[('email_Name', 'email_City', 'email_State', 'email_Pincode', 'email_Address')[j]] += 1
        w.writerow(r)
print("fills:", dict(fills), flush=True)
os.replace(tmp, CSVP)
print("done", flush=True)
