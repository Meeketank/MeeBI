import sqlite3
import os
import glob

db_dir = 'train/train_databases'
dbs = glob.glob(os.path.join(db_dir, '*', '*.sqlite'))
print(f'Total SQLite databases found: {len(dbs)}')

# Sort by size descending
dbs.sort(key=lambda p: os.path.getsize(p), reverse=True)

for p in dbs[:15]:
    size_mb = os.path.getsize(p) / (1024 * 1024)
    db_name = os.path.basename(p)
    print(f'\n--- DB: {db_name} ({size_mb:.2f} MB) ---')
    try:
        conn = sqlite3.connect(p)
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = [t[0] for t in cur.fetchall() if not t[0].startswith('sqlite_')]
        print(f'  Tables ({len(tables)}): {tables[:10]}')
        for t in tables[:4]:
            try:
                cur.execute(f'SELECT * FROM "{t}" LIMIT 2')
                cols = [d[0] for d in cur.description] if cur.description else []
                row = cur.fetchone()
                sample_str = str(row)[:120] if row else 'empty'
                print(f'    Table "{t}" (Cols: {len(cols)} {cols[:5]}): {sample_str}')
            except Exception as e:
                print(f'    Table "{t}": error reading {e}')
        conn.close()
    except Exception as e:
        print(f'  Error opening: {e}')
