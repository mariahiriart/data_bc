import psycopg2

DB_CFG = dict(
    host="ep-royal-fog-amdxgnd5-pooler.c-5.us-east-1.aws.neon.tech",
    port=5432, database="neondb",
    user="neondb_owner", password="npg_MtVIvY13mjGw", sslmode="require"
)

def inspect_indexes():
    conn = psycopg2.connect(**DB_CFG)
    cur = conn.cursor()
    cur.execute("""
        SELECT indexname, indexdef
        FROM pg_indexes
        WHERE tablename = 'raw_messages'
    """)
    for row in cur.fetchall():
        print(f"Index: {row[0]:40} | Def: {row[1]}")
    cur.close(); conn.close()

if __name__ == "__main__":
    inspect_indexes()
