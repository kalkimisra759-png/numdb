#!/usr/bin/env python3
import os, re, csv, json, math, difflib, itertools, sys
from openpyxl import load_workbook
import xlrd

ROOT = "Mobile Number Database Part 1/Part one/91. Mobile Number Database"
OUT_DIR = "Mobile Number Database Part 1/Part one/arranged"
OUT_CSV = os.path.join(OUT_DIR, "Mobile_Database_Arranged.csv")

FIELDS = ["S.No", "Mobile Number", "Name", "City", "State/Circle", "Pincode",
          "Address", "Email", "Operator", "Connection Type", "Source File"]

MOBILE_RE = re.compile(r'(?<!\d)(?:\+?91[\s\-]?|0)?([6-9]\d{9})(?!\d)')

STATES = ["Andhra Pradesh","Arunachal Pradesh","Assam","Bihar","Chhattisgarh","Goa","Gujarat",
          "Haryana","Himachal Pradesh","Jharkhand","Karnataka","Kerala","Madhya Pradesh",
          "Maharashtra","Manipur","Meghalaya","Mizoram","Nagaland","Odisha","Punjab","Rajasthan",
          "Sikkim","Tamil Nadu","Telangana","Tripura","Uttar Pradesh","Uttarakhand","West Bengal",
          "Andaman and Nicobar Islands","Chandigarh","Dadra and Nagar Haveli","Daman and Diu",
          "Delhi","Jammu and Kashmir","Ladakh","Lakshadweep","Puducherry"]
STATE_KEY = {re.sub(r'[^a-z]', '', s.lower()): s for s in STATES}
STATE_KEY.update({'orissa': 'Odisha', 'pondicherry': 'Puducherry', 'uttaranchal': 'Uttarakhand',
                  'jammukashmir': 'Jammu and Kashmir', 'andamannicobar': 'Andaman and Nicobar Islands',
                  'dadranagarhaveli': 'Dadra and Nagar Haveli', 'daman': 'Daman and Diu',
                  'damandiu': 'Daman and Diu'})

OP_MAP = {'vf': 'Vodafone', 'vodafone': 'Vodafone', 'vi': 'Vodafone Idea', 'at': 'Airtel',
          'airtel': 'Airtel', 'bharti': 'Airtel', 'idea': 'Idea', 'bsnl': 'BSNL', 'jio': 'Jio',
          'reliance': 'Reliance', 'rcom': 'Reliance', 'tata': 'Tata', 'docomo': 'Tata Docomo',
          'uninor': 'Uninor', 'mtnl': 'MTNL', 'videocon': 'Videocon', 'telenor': 'Telenor'}


def norm(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return str(v)
    return str(v).strip()


def norm_mobile(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        s = str(v)
    elif isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        s = str(int(v)) if v.is_integer() else repr(v)
    else:
        s = str(v).strip()
        if not s:
            return None
        if re.search(r'[eE][+\-]?\d+', s):
            try:
                s = str(int(float(s)))
            except Exception:
                pass
    m = MOBILE_RE.search(s)
    if m:
        d = m.group(1)
        if len(set(d)) > 1:
            return d
    return None


def hnorm(h):
    h = str(h).strip().lower().replace('\n', ' ')
    return re.sub(r'\s+', ' ', h)


MOBILE_EXCLUDE = ('alternate', 'alt ', 'cust_phone', 'cust phone', 'father', 'mother',
                  'husband', 'ref', 'whatsapp', 'office', 'fax', 'landline', 'toll', 'serial')

def is_mobile_col(h):
    if any(x in h for x in MOBILE_EXCLUDE):
        return False
    if 'mobile' in h or 'msisdn' in h:
        return True
    return h in ('telephone number', 'telephone', 'phone', 'phone no', 'phone no.',
                 'phoneno', 'phone number', 'contact', 'contact no', 'contact number', 'ph no')

def is_name_col(h):
    if any(x in h for x in ('father', 'mother', 'husband', 'guardian', 'referee')):
        return False
    return 'name' in h or 'subsciber' in h or 'subscriber' in h

def is_city_col(h):
    return 'city' in h

def is_state_col(h):
    return h in ('state', 'bill state', 'state_2', 'circle') or h.endswith(' state')

def is_pin_col(h):
    return ('pin' in h) or ('postal' in h) or h in ('zip', 'zip code')

def is_addr_col(h):
    if any(x in h for x in ('email', 'e mail', 'e-mail', 'mail', 'proof')):
        return False
    return ('address' in h) or h in ('addr', 'add1', 'add2', 'add3', 'line1', 'line2',
                                       'line3', 'line4', 'line5', 'location')

def is_email_col(h):
    return ('email' in h) or ('e mail' in h) or ('e-mail' in h) or h in ('mail id', 'mailid')

def is_op_col(h):
    return 'service provider' in h or h == 'operator' or h.endswith(' operator')

def is_conn_col(h):
    return 'connection type' in h or h == 'connection'


def detect_header(buf):
    for idx, row in enumerate(buf):
        cells = [hnorm(norm(c)) for c in row]
        nonempty = [c for c in cells if c]
        if not nonempty:
            continue
        mob = sum(1 for c in nonempty if is_mobile_col(c))
        nm = sum(1 for c in nonempty if is_name_col(c))
        other = sum(1 for c in nonempty if c in ('city', 'address', 'addr', 'add1', 'state',
                                                'pincode', 'pin code', 'email', 'e mail'))
        if mob >= 1 and (nm + other) >= 1:
            return idx, cells
        if mob >= 1 and len(nonempty) <= 3:
            return idx, cells
    return None, None


def looks_headerless(buf):
    for row in buf[:3]:
        tot = cnt = 0
        for c in row:
            if c is None or (isinstance(c, str) and not c.strip()):
                continue
            tot += 1
            if norm_mobile(c):
                cnt += 1
        if tot and cnt / tot >= 0.6:
            return True
    return False


def canon_state(s):
    key = re.sub(r'[^a-z]', '', s.lower())
    if not key:
        return ''
    if key in STATE_KEY:
        return STATE_KEY[key]
    m = difflib.get_close_matches(key, list(STATE_KEY), n=1, cutoff=0.87)
    return STATE_KEY[m[0]] if m else ''


def infer_path(rel):
    low = rel.lower()
    op = ''
    for k in ('airtel', 'vodafone', 'idea', 'bsnl', 'jio', 'reliance', 'tata', 'docomo',
              'uninor', 'videocon', 'mtnl', 'telenor'):
        if k in low:
            op = OP_MAP[k]
            break
    conn = ''
    has_post = ('postpaid' in low) or ('postpad' in low)
    has_pre = ('prepaid' in low) or ('prepad' in low)
    if has_post and not has_pre:
        conn = 'Postpaid'
    elif has_pre and not has_post:
        conn = 'Prepaid'
    state = ''
    for p in rel.split(os.sep)[:-1]:
        pl = p.strip()
        if pl.lower().endswith('mobiles'):
            state = canon_state(pl[:-7].strip())
            if state:
                break
    return op, conn, state


def clean_text(s, cap=300):
    s = re.sub(r'\s+', ' ', str(s)).strip(' .,;-')
    return s[:cap]


def map_operator(val, fallback):
    v = hnorm(norm(val))
    if v:
        if v in OP_MAP:
            return OP_MAP[v]
        for k, o in OP_MAP.items():
            if k in v:
                return o
    return fallback


def map_conn(val, fallback):
    v = hnorm(norm(val))
    if 'pre' in v and 'post' not in v:
        return 'Prepaid'
    if 'post' in v and 'pre' not in v:
        return 'Postpaid'
    return fallback


class Writer:
    def __init__(self):
        self.f = open(OUT_CSV, 'w', newline='', encoding='utf-8-sig')
        self.w = csv.writer(self.f)
        self.w.writerow(FIELDS)
        self.sno = 0
        self.seen = set()

    def add(self, mobile, name, city, state, pin, addr, email, op, conn, src):
        if mobile in self.seen:
            return 'dup'
        self.seen.add(mobile)
        self.sno += 1
        self.w.writerow([self.sno, mobile, name, city, state, pin, addr, email, op, conn, src])
        return 'ok'

    def close(self):
        self.f.close()


def process_rows(rows_iter, rel, writer, stats, header_ctx):
    buf = []
    it = iter(rows_iter)
    for r in it:
        if r is None:
            continue
        buf.append(list(r))
        if len(buf) >= 15:
            break
    if not buf:
        stats['skipped_sheets'] += 1
        return
    hidx, header = detect_header(buf)
    op_path, conn_path, state_path = infer_path(rel)

    if hidx is not None:
        cols = {k: [] for k in ('mobile', 'name', 'city', 'state', 'pin', 'addr', 'email', 'op', 'conn')}
        for i, h in enumerate(header):
            if not h:
                continue
            if is_mobile_col(h):
                cols['mobile'].append(i)
            if is_name_col(h):
                cols['name'].append(i)
            if is_city_col(h):
                cols['city'].append(i)
            if is_state_col(h):
                cols['state'].append(i)
            if is_pin_col(h):
                cols['pin'].append(i)
            if is_addr_col(h):
                cols['addr'].append(i)
            if is_email_col(h):
                cols['email'].append(i)
            if is_op_col(h):
                cols['op'].append(i)
            if is_conn_col(h):
                cols['conn'].append(i)
        if not cols['mobile']:
            stats['skipped_sheets'] += 1
            return
        data = itertools.chain(buf[hidx + 1:], it)
        for r in data:
            handle_mapped(list(r), cols, header, rel, writer, stats, op_path, conn_path, state_path)
    else:
        if not looks_headerless(buf):
            stats['skipped_sheets'] += 1
            return
        for r in itertools.chain(buf, it):
            if r is None:
                continue
            for c in r:
                if c is None or (isinstance(c, str) and not c.strip()):
                    continue
                stats['rows'] += 1
                m = norm_mobile(c)
                if not m:
                    stats['invalid'] += 1
                    continue
                res = writer.add(m, '', '', '', '', '', '', '', '', rel)
                stats[res] += 1


def getv(r, i):
    return r[i] if i < len(r) else None


def handle_mapped(r, cols, header, rel, writer, stats, op_path, conn_path, state_path):
    if not any(c is not None and str(c).strip() for c in r):
        return
    stats['rows'] += 1
    mobile = None
    for i in cols['mobile']:
        v = getv(r, i)
        if isinstance(v, str) and hnorm(v) in ('mobile', 'mobile no', 'mobile no.', 'mobileno',
                                              'mobile number', 'telephone number', 'phone'):
            continue
        mobile = norm_mobile(v)
        if mobile:
            break
    if not mobile:
        stats['invalid'] += 1
        return

    def vals(idxs):
        out = []
        for i in idxs:
            s = norm(getv(r, i)).strip()
            if s:
                out.append((header[i] if i < len(header) else '', s))
        return out

    nv = vals(cols['name'])
    name = ''
    for h, s in nv:
        if h == 'name':
            name = s
            break
    if not name:
        parts = []
        for _, s in nv:
            if s not in parts:
                parts.append(s)
        name = ' '.join(parts)

    city = vals(cols['city'])
    city = city[0][1] if city else ''
    st = vals(cols['state'])
    state = st[0][1] if st else ''
    state = canon_state(state) or (state if len(state) <= 40 else '') or state_path
    if not state:
        state = state_path
    pin = vals(cols['pin'])
    pin = re.sub(r'\D', '', pin[0][1])[:10] if pin else ''

    addr_parts = []
    for _, s in vals(cols['addr']):
        if s not in addr_parts:
            addr_parts.append(s)
    addr = ', '.join(addr_parts)[:3000]

    email = ''
    for _, s in vals(cols['email']):
        if '@' in s:
            email = s[:254]
            break

    ov = vals(cols['op'])
    op = map_operator(ov[0][1], op_path) if ov else op_path
    cv = vals(cols['conn'])
    conn = map_conn(cv[0][1], conn_path) if cv else conn_path

    res = writer.add(mobile, clean_text(name, 200), clean_text(city, 80), clean_text(state, 60),
                     pin, addr, email, op, conn, rel)
    stats[res] += 1


def xlsx_rows(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            yield ws.title, ws.iter_rows(values_only=True)
    finally:
        wb.close()


def xls_rows(path):
    book = xlrd.open_workbook(path)
    for sh in book.sheets():
        rows = ([sh.cell_value(i, j) for j in range(sh.ncols)] for i in range(sh.nrows))
        yield sh.name, rows


def csv_rows(path):
    with open(path, 'r', encoding='utf-8', errors='replace', newline='') as f:
        yield 'csv', csv.reader(f)


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    writer = Writer()
    per_file = []
    total = {'rows': 0, 'ok': 0, 'dup': 0, 'invalid': 0, 'skipped_sheets': 0, 'errors': 0}

    files = []
    for dp, _, fs in os.walk(ROOT):
        for f in fs:
            files.append(os.path.join(dp, f))
    files.sort()

    for p in files:
        rel = os.path.relpath(p, ROOT)
        ext = p.lower().rsplit('.', 1)[-1]
        stats = {'file': rel, 'rows': 0, 'ok': 0, 'dup': 0, 'invalid': 0,
                 'skipped_sheets': 0, 'errors': 0}
        if '~$' in os.path.basename(p):
            stats['skipped_sheets'] = 1
            per_file.append(stats)
            try:
                os.remove(p)
            except OSError:
                pass
            continue
        try:
            if ext == 'xlsx':
                for title, rows in xlsx_rows(p):
                    process_rows(rows, rel, writer, stats, title)
            elif ext == 'xls':
                for title, rows in xls_rows(p):
                    process_rows(rows, rel, writer, stats, title)
            elif ext == 'csv':
                for title, rows in csv_rows(p):
                    process_rows(rows, rel, writer, stats, title)
            else:
                stats['errors'] += 1
        except Exception as e:
            stats['errors'] += 1
            stats['error_msg'] = str(e)[:200]
            per_file.append(stats)
            print(f"ERROR {rel}: {e}", flush=True)
            continue
        per_file.append(stats)
        for k in total:
            total[k] += stats[k]
        print(f"[{stats['ok']:7d} ok | {stats['dup']:6d} dup | {stats['invalid']:6d} inv | "
              f"{stats['rows']:8d} rows] {rel}", flush=True)
        # free space: source is preserved in the zip
        try:
            os.remove(p)
        except OSError as e:
            print("could not remove", p, e, flush=True)

    writer.close()
    report = {'totals': total, 'files': per_file, 'output_rows': writer.sno,
              'unique_mobiles': len(writer.seen)}
    with open('/tmp/opencode/process_report.json', 'w') as f:
        json.dump(report, f, indent=1)
    print("DONE", json.dumps(total), "written:", writer.sno, flush=True)


if __name__ == '__main__':
    main()
