import os
import glob
import sqlite3
import json
import re
import time
from collections import Counter

print("=== MeeBI Deep Multi-Gigabyte Database Training & English Learning ===")
start_time = time.time()

train_dir = 'train'
db_dir = os.path.join(train_dir, 'train_databases')
english_txt_path = os.path.join('src', 'engine', 'words', 'english.txt')
top_freq_json_path = os.path.join('src', 'engine', 'words', 'top_freq.json')

# 1. Load existing dictionary
existing_words = set()
if os.path.exists(english_txt_path):
    with open(english_txt_path, 'r', encoding='utf-8') as f:
        for line in f:
            w = line.strip().lower()
            if w:
                existing_words.add(w)
print(f"1. Existing dictionary baseline: {len(existing_words):,} words.")

word_counts = Counter()

def add_text_tokens(text):
    if not text or not isinstance(text, str):
        return
    # Tokenize words 2-30 chars
    words = re.findall(r'\b[a-zA-Z]{2,30}\b', text.lower())
    for w in words:
        # Ignore hex hashes (e.g. commit hashes, md5s)
        if re.match(r'^[0-9a-f]{16,}$', w):
            continue
        # Ignore purely consonant clusters > 4 chars
        if re.match(r'^[bcdfghjklmnpqrstvwxyz]{5,}$', w):
            continue
        # Ignore 3 repeating chars
        if re.search(r'(.)\1\1', w):
            continue
        # Must have at least one vowel (unless 2-char like 'by', 'my')
        if len(w) > 2 and not re.search(r'[aeiouy]', w):
            continue
        word_counts[w] += 1

# 2. Ingest train.json (all 9,428 questions, evidence, SQL)
print("2. Ingesting train.json (9,428 text-to-SQL pairs)...")
train_json_path = os.path.join(train_dir, 'train.json')
if os.path.exists(train_json_path):
    with open(train_json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
        for item in data:
            add_text_tokens(item.get('question', ''))
            add_text_tokens(item.get('evidence', ''))
            add_text_tokens(item.get('SQL', ''))

# 3. Ingest train_tables.json
print("3. Ingesting train_tables.json (69 database schemas)...")
tables_json_path = os.path.join(train_dir, 'train_tables.json')
if os.path.exists(tables_json_path):
    with open(tables_json_path, 'r', encoding='utf-8') as f:
        t_data = json.load(f)
        for s in t_data:
            for t in s.get('table_names_original', []):
                add_text_tokens(t)
            for t in s.get('table_names', []):
                add_text_tokens(t)
            for _, c in s.get('column_names_original', []):
                add_text_tokens(c)
            for _, c in s.get('column_names', []):
                add_text_tokens(c)

# 4. Ingest 522 database description CSVs
print("4. Ingesting 522 column description CSVs...")
csv_files = glob.glob(os.path.join(db_dir, '*', 'database_description', '*.csv'))
for csv_path in csv_files:
    try:
        with open(csv_path, 'r', encoding='utf-8', errors='ignore') as f:
            add_text_tokens(f.read())
    except:
        pass
print(f"   Processed {len(csv_files)} description CSVs.")

# 5. Ingest English text from ALL SQLite databases!
print("5. Deep mining across all SQLite databases in train/...")
sqlite_files = glob.glob(os.path.join(db_dir, '*', '*.sqlite'))
# Sort by file size descending
sqlite_files.sort(key=lambda p: os.path.getsize(p), reverse=True)

processed_dbs = 0
total_db_rows_mined = 0

for p in sqlite_files:
    db_name = os.path.basename(p)
    # Skip non-English language corpus (Catalan)
    if 'language_corpus' in db_name:
        continue
    
    size_mb = os.path.getsize(p) / (1024 * 1024)
    try:
        conn = sqlite3.connect(p)
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = [t[0] for t in cur.fetchall() if not t[0].startswith('sqlite_')]
        
        db_rows = 0
        for t in tables:
            cur.execute(f'PRAGMA table_info("{t}")')
            col_info = cur.fetchall()
            text_cols = []
            for col in col_info:
                cid, cname, ctype, notnull, dflt, pk = col
                ctl = (ctype or '').lower()
                cnl = cname.lower()
                if any(k in ctl for k in ['text', 'char', 'clob', 'varchar']) or any(k in cnl for k in ['desc', 'comment', 'title', 'name', 'review', 'content', 'summary', 'note', 'body', 'text', 'essay', 'abstract', 'message', 'genre', 'city', 'country', 'state', 'role', 'type', 'category', 'status']):
                    text_cols.append(cname)
            
            if not text_cols:
                continue
            
            # Select sample of text rows (up to 20,000 per table for high performance)
            cols_clause = ', '.join([f'"{c}"' for c in text_cols[:8]])
            limit = 20000 if size_mb > 500 else 50000
            try:
                cur.execute(f'SELECT {cols_clause} FROM "{t}" LIMIT {limit}')
                rows = cur.fetchall()
                for row in rows:
                    db_rows += 1
                    for val in row:
                        if isinstance(val, str) and len(val) >= 2:
                            add_text_tokens(val)
            except Exception as e:
                pass
                
        conn.close()
        processed_dbs += 1
        total_db_rows_mined += db_rows
        print(f"   [{processed_dbs}/{len(sqlite_files)}] {db_name} ({size_mb:.1f} MB): Mined {db_rows:,} text rows")
    except Exception as e:
        print(f"   Error in {db_name}: {e}")

elapsed = time.time() - start_time
print(f"\n--- Ingestion Finished in {elapsed:.2f}s ---")
print(f"Total SQLite DBs mined: {processed_dbs}")
print(f"Total DB rows sampled: {total_db_rows_mined:,}")
print(f"Total unique word candidates: {len(word_counts):,}")

# 6. Typo and Validity Filtering
print("6. Filtering candidates & verifying English words...")

KNOWN_TYPOS = {
    'teh', 'compnay', 'slaes', 'adn', 'recieve', 'seperate', 'becuase',
    'begining', 'prefered', 'occurance', 'definately', 'accomodate',
    'indstry', 'untill', 'wich', 'waht', 'taht', 'thier', 'alot'
}

base_words = set()
with open(english_txt_path, 'r', encoding='utf-8') as f:
    for line in f:
        w = line.strip().lower()
        if w and w not in KNOWN_TYPOS:
            base_words.add(w)

one_edit_index = {}
def index_key(k, w):
    if k not in one_edit_index:
        one_edit_index[k] = []
    one_edit_index[k].append(w)

for w in base_words:
    if len(w) < 3:
        continue
    index_key(w, w)
    for i in range(len(w)):
        index_key(w[:i] + w[i+1:], w)

def neighbours(w):
    out = set()
    keys = [w]
    for i in range(len(w)):
        keys.append(w[:i] + w[i+1:])
    for k in keys:
        for c in one_edit_index.get(k, []):
            if c != w:
                out.add(c)
    for i in range(len(w) - 1):
        swapped = w[:i] + w[i+1] + w[i] + w[i+2:]
        if swapped != w and swapped in base_words:
            out.add(swapped)
    return out

sorted_counts = [w for w, _ in word_counts.most_common() if len(w) >= 2]
rank_map = {w: i + 1 for i, w in enumerate(sorted_counts)}
VOWEL = set('aeiou')

def slip(w, n):
    if len(w) == len(n):
        diffs = [i for i in range(len(w)) if w[i] != n[i]]
        if len(diffs) == 2 and diffs[1] == diffs[0] + 1 and w[diffs[0]] == n[diffs[1]] and w[diffs[1]] == n[diffs[0]]:
            return 'swap'
        if len(diffs) == 1 and w[diffs[0]] in VOWEL and n[diffs[0]] in VOWEL:
            return 'vowel'
        return None
    a, b = (w, n) if len(w) > len(n) else (n, w)
    for i in range(len(a)):
        if a[:i] + a[i+1:] == b:
            if i > 0 and a[i] == a[i-1]:
                return 'double'
            if i < len(a) - 1 and a[i] == a[i+1]:
                return 'double'
    return None

def looks_like_typo(w):
    if w in KNOWN_TYPOS:
        return True
    own_rank = rank_map.get(w, 999999)
    for n in neighbours(w):
        n_rank = rank_map.get(n, 999999)
        if n_rank > 10000 or (own_rank <= n_rank * 10):
            continue
        kind = slip(w, n)
        if kind == 'swap' and (len(w) <= 4 or own_rank > n_rank * 5):
            return True
        if kind == 'double':
            return True
        if kind == 'vowel' and len(w) >= 7 and own_rank > n_rank * 5:
            return True
    return False

valid_new_words = []
filtered_typos = 0

for w, cnt in word_counts.items():
    if w in KNOWN_TYPOS:
        filtered_typos += 1
        continue
    if w in base_words:
        continue
    if cnt >= 4 and len(w) >= 3:
        if looks_like_typo(w):
            filtered_typos += 1
        else:
            valid_new_words.append(w)

print(f"Filtered out {filtered_typos:,} probable typo variants.")
print(f"New verified English vocabulary words discovered: {len(valid_new_words):,}")

all_english_words = sorted([w for w in base_words.union(valid_new_words) if w not in KNOWN_TYPOS])
with open(english_txt_path, 'w', encoding='utf-8') as f:
    for w in all_english_words:
        f.write(w + '\n')
print(f"Updated dictionary: {english_txt_path} ({len(all_english_words):,} total words).")

# 7. Update top_freq.json (top 35,000 words weighted by corpus frequency)
print("7. Updating top frequency ranking index...")
existing_top_freq = {}
if os.path.exists(top_freq_json_path):
    try:
        with open(top_freq_json_path, 'r', encoding='utf-8') as f:
            existing_top_freq = json.load(f)
    except:
        pass

# Combine frequency scores
combined_freq = Counter(word_counts)
for w, rank in existing_top_freq.items():
    combined_freq[w] += max(1, 35000 - rank)

sorted_top = combined_freq.most_common(35000)
top_freq = {w: i + 1 for i, (w, _) in enumerate(sorted_top)}

with open(top_freq_json_path, 'w', encoding='utf-8') as f:
    json.dump(top_freq, f, indent=2)
print(f"Updated top frequency rankings: {top_freq_json_path} ({len(top_freq):,} words).")

print(f"=== Deep Multi-Gigabyte Training Successfully Completed in {time.time() - start_time:.2f}s ===")
