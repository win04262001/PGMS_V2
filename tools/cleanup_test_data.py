import sqlite3
from pathlib import Path

path = Path('app.db')
if not path.exists():
    raise SystemExit('app.db not found')

conn = sqlite3.connect(path)
cur = conn.cursor()

# Identify rows matching the temporary test data pattern.
cur.execute(
    "SELECT id, reference_number, control_number, project_title, procuring_entity, region FROM bids "
    "WHERE reference_number LIKE 'RFQ-%' AND control_number LIKE 'CN-%' "
    "AND project_title LIKE 'Test Project %' AND procuring_entity = 'Test Entity' "
    "AND region = 'Test Region'"
)
rows = cur.fetchall()
print('Found rows:', len(rows))
for row in rows:
    print(row)

if rows:
    cur.execute(
        "DELETE FROM bids WHERE reference_number LIKE 'RFQ-%' AND control_number LIKE 'CN-%' "
        "AND project_title LIKE 'Test Project %' AND procuring_entity = 'Test Entity' "
        "AND region = 'Test Region'"
    )
    conn.commit()
    print('Deleted rows:', cur.rowcount)
else:
    print('No matching test rows found.')

conn.close()
