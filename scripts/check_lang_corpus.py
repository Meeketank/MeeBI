import sqlite3

conn = sqlite3.connect('train/train_databases/language_corpus/language_corpus.sqlite')
cur = conn.cursor()

cur.execute("SELECT * FROM langs WHERE lang='en' OR locale LIKE 'en%'")
print('English langs:', cur.fetchall())

cur.execute("SELECT * FROM langs LIMIT 10")
print('Sample langs:', cur.fetchall())

cur.execute("SELECT count(*) FROM words")
print('Total words in language_corpus:', cur.fetchone()[0])

cur.execute("SELECT * FROM words LIMIT 10")
print('Sample words:', cur.fetchall())

conn.close()
