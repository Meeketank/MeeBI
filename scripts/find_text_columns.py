import sqlite3
import os
import glob

db_dir = 'train/train_databases'
dbs = glob.glob(os.path.join(db_dir, '*', '*.sqlite'))
dbs.sort(key=lambda p: os.path.getsize(p), reverse=True)

for p in dbs:
    db_name = os.path.basename(p)
    if 'language_corpus' in db_name or 'bike_share' in db_name:
        continue
    try:
        conn = sqlite3.connect(p)
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = [t[0] for t in cur.fetchall() if not t[0].startswith('sqlite_')]
        text_cols_found = []
        for t in tables:
            cur.execute(f'PRAGMA table_info("{t}")')
            col_info = cur.fetchall()
            for col in col_info:
                cid, cname, ctype, notnull, dflt, pk = col
                if any(k in (ctype or '').lower() for k in ['text', 'char', 'clob', 'varchar']) or any(k in cname.lower() for k in ['desc', 'comment', 'title', 'name', 'review', 'content', 'summary', 'note', 'body', 'text', 'essay', 'abstract', 'message']):
                    text_cols_found.append((t, cname))
        conn.close()
        size_mb = os.path.getsize(p) / (1024 * 1024)
        if text_cols_found:
            print(f'{db_name} ({size_mb:.1f} MB): {len(text_cols_found)} text columns -> {text_cols_found[:5]}')
    except Exception as e:
        pass
