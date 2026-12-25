"""Load online_retail_II.xlsx into SQLite (standard library only)."""
import sys, zipfile, sqlite3, datetime as dt, xml.etree.ElementTree as ET
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def rows(z, name, shared):
    for _, el in ET.iterparse(z.open(name)):
        if el.tag != NS + 'row':
            continue
        out = [None] * 8
        for c in el.findall(NS + 'c'):
            col = ord(c.get('r')[0]) - 65
            t, v = c.get('t'), c.find(NS + 'v')
            if t == 'inlineStr':
                out[col] = ''.join(x.text or '' for x in c.iter(NS + 't'))
            elif v is not None:
                out[col] = shared[int(v.text)] if t == 's' else v.text
        yield out
        el.clear()

def main(xlsx, db):
    z = zipfile.ZipFile(xlsx)
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.parse(z.open('xl/sharedStrings.xml')).getroot():
            shared.append(''.join(t.text or '' for t in si.iter(NS + 't')))
    con = sqlite3.connect(db)
    con.execute('DROP TABLE IF EXISTS raw')
    con.execute('CREATE TABLE raw(sheet INT, invoice TEXT, stock_code TEXT, description TEXT,'
                ' quantity INT, invoice_date TEXT, price REAL, customer_id INT, country TEXT)')
    sheets = sorted(n for n in z.namelist() if n.startswith('xl/worksheets/sheet'))
    epoch = dt.datetime(1899, 12, 30)
    for i, name in enumerate(sheets, 1):
        it = rows(z, name, shared)
        print(name, next(it))
        con.executemany('INSERT INTO raw VALUES (?,?,?,?,?,?,?,?,?)', (
            (i, r[0], r[1], r[2], int(float(r[3])),
             (epoch + dt.timedelta(seconds=round(float(r[4]) * 86400))).isoformat(' '),
             float(r[5]), int(float(r[6])) if r[6] else None, r[7]) for r in it))
    con.commit()
    print(con.execute('SELECT sheet, COUNT(*), MIN(invoice_date), MAX(invoice_date) FROM raw GROUP BY sheet').fetchall())

if __name__ == '__main__':
    main(*sys.argv[1:])
