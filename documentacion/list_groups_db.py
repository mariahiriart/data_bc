import psycopg2

DB_CFG = dict(
    host="ep-royal-fog-amdxgnd5-pooler.c-5.us-east-1.aws.neon.tech",
    port=5432, database="neondb",
    user="neondb_owner", password="npg_MtVIvY13mjGw", sslmode="require"
)

def inspect_whatsapp_groups():
    conn = psycopg2.connect(**DB_CFG)
    cur = conn.cursor()
    cur.execute("SELECT id, name, chat_id FROM whatsapp_groups")
    for row in cur.fetchall():
        print(f"ID: {row[0]} | Name: {row[1]:40} | Chat: {row[2]}")
    cur.close(); conn.close()

if __name__ == "__main__":
    inspect_whatsapp_groups()
