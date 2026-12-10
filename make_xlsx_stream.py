#!/usr/bin/env python3
"""Stream an .xlsx directly: one worksheet XML at a time, zipped into the archive."""
import csv, math, os, re, zipfile

CSVP = "Mobile Number Database Part 1/Part one/arranged/Mobile_Database_Arranged.csv"
OUT = "Mobile Number Database Part 1/Part one/arranged/Mobile_Database_Arranged.xlsx"
TMP = "/tmp/opencode/_sheet.xml"
MAX_DATA = 1_048_575
COLS = "ABCDEFGHIJK"

n = 0
with open(CSVP, encoding='utf-8-sig', newline='') as f:
    rd = csv.reader(f)
    next(rd)
    for _ in rd:
        n += 1
n_sheets = math.ceil(n / MAX_DATA)
print(f"{n:,} records -> {n_sheets} sheets", flush=True)

CTRL = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')

def esc(s):
    s = CTRL.sub('', s).replace('\r', ' ').replace('\n', ' ').replace('\t', ' ')
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

def sheet_xml(rows_iter, header):
    """rows_iter -> XML chunks for one worksheet (header is the CSV header list)."""
    yield ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
           'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
           '<cols><col min="1" max="2" width="12" customWidth="1"/><col min="3" max="3" width="22" customWidth="1"/>'
           '<col min="4" max="5" width="14" customWidth="1"/><col min="6" max="6" width="8" customWidth="1"/>'
           '<col min="7" max="7" width="40" customWidth="1"/><col min="8" max="8" width="24" customWidth="1"/>'
           '<col min="9" max="10" width="11" customWidth="1"/><col min="11" max="11" width="40" customWidth="1"/></cols>'
           '<sheetData>')
    hdr = ['<row r="1">']
    for j, h in enumerate(header):
        hdr.append(f'<c r="{COLS[j]}1" s="1" t="inlineStr"><is><t>{esc(h)}</t></is></c>')
    hdr.append('</row>')
    yield ''.join(hdr)
    buf = []
    for i, r in enumerate(rows_iter, 2):
        cells = [f'<row r="{i}">']
        for j, v in enumerate(r):
            if not v:
                continue
            ref = f'{COLS[j]}{i}'
            if j in (0, 1):
                try:
                    cells.append(f'<c r="{ref}"><v>{int(v)}</v></c>')
                    continue
                except ValueError:
                    pass
            space = ' xml:space="preserve"' if v != v.strip() else ''
            cells.append(f'<c r="{ref}" t="inlineStr"><is><t{space}>{esc(v)}</t></is></c>')
        cells.append('</row>')
        buf.append(''.join(cells))
        if len(buf) >= 5000:
            yield ''.join(buf)
            buf = []
    if buf:
        yield ''.join(buf)
    yield '</sheetData></worksheet>'

z = zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED, compresslevel=6)
z.writestr('[Content_Types].xml',
           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
           '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
           '<Default Extension="xml" ContentType="application/xml"/>'
           '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
           '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
           + ''.join(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(n_sheets))
           + '</Types>')
z.writestr('_rels/.rels',
           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
           '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
           '</Relationships>')
z.writestr('xl/workbook.xml',
           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
           + ''.join(f'<sheet name="Mobile Data {i+1}" sheetId="{i+1}" r:id="rId{i+1}"/>' for i in range(n_sheets))
           + '</sheets></workbook>')
z.writestr('xl/_rels/workbook.xml.rels',
           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
           + ''.join(f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>' for i in range(n_sheets))
           + f'<Relationship Id="rId{n_sheets+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
           '</Relationships>')
z.writestr('xl/styles.xml',
           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
           '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
           '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
           '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
           '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
           '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
           '</styleSheet>')

with open(CSVP, encoding='utf-8-sig', newline='') as f:
    rd = csv.reader(f)
    header = next(rd)
    for si in range(n_sheets):
        limit = MAX_DATA if si < n_sheets - 1 else (n - si * MAX_DATA)
        chunk = (next(rd) for _ in range(limit))
        with open(TMP, 'w', encoding='utf-8') as t:
            for part in sheet_xml(chunk, header):
                t.write(part)
        z.write(TMP, f'xl/worksheets/sheet{si+1}.xml')
        os.remove(TMP)
        print(f"sheet {si+1}/{n_sheets} written ({limit:,} rows)", flush=True)
    leftover = sum(1 for _ in rd)
    if leftover:
        print(f"WARNING: {leftover} rows left over!")
z.close()
print("Excel written:", OUT, os.path.getsize(OUT), "bytes", flush=True)
