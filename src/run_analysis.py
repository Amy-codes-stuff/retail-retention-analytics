"""Clean the loaded data and export each query in sql/02_analysis.sql to outputs/*.csv."""
import csv, re, sqlite3, sys
from pathlib import Path

root = Path(__file__).resolve().parent.parent
con = sqlite3.connect(sys.argv[1])
con.executescript((root / 'sql/01_clean.sql').read_text())
text = (root / 'sql/02_analysis.sql').read_text()
for name, query in re.findall(r'-- name: (\w+)\n(.*?;)', text, re.S):
    con.execute(f'DROP TABLE IF EXISTS {name}')
    con.execute(f'CREATE TABLE {name} AS {query.rstrip(";")}')
    cur = con.execute(f'SELECT * FROM {name}')
    with open(root / 'outputs' / f'{name}.csv', 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow([d[0] for d in cur.description])
        w.writerows(cur)
con.commit()
