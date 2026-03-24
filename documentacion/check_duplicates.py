import psycopg2

DB_CFG = dict(
    host="ep-royal-fog-amdxgnd5-pooler.c-5.us-east-1.aws.neon.tech",
    port=5432, database="neondb",
    user="neondb_owner", password="npg_MtVIvY13mjGw", sslmode="require"
)

def check_duplicates():
    conn = psycopg2.connect(**DB_CFG)
    cur = conn.cursor()
    cur.execute("""
        SELECT whapi_message_id, COUNT(*)
        FROM raw_messages
        WHERE whapi_message_id IS NOT NULL
        GROUP BY whapi_message_id
        HAVING COUNT(*) > 1
    """)
    dups = cur.fetchall()
    if dups:
        print(f"Found {len(dups)} duplicate WHAPI IDs!")
        for id, count in dups[:10]:
            print(f"ID: {id} | Count: {count}")
    else:
        print("No duplicates found for whapi_message_id.")
    cur.close(); conn.close()

if __name__ == "__main__":
    check_duplicates()
