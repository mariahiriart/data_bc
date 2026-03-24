import psycopg2

DB_CFG = dict(
    host="ep-royal-fog-amdxgnd5-pooler.c-5.us-east-1.aws.neon.tech",
    port=5432, database="neondb",
    user="neondb_owner", password="npg_MtVIvY13mjGw", sslmode="require"
)

def fix_constraint():
    conn = psycopg2.connect(**DB_CFG)
    cur = conn.cursor()
    try:
        print("Dropping partial indexes...")
        cur.execute("DROP INDEX IF EXISTS idx_raw_messages_whapi_dedup")
        cur.execute("DROP INDEX IF EXISTS raw_messages_whapi_id_unique")
        
        print("Adding proper UNIQUE constraint to whapi_message_id...")
        # Since I already checked for duplicates and found none, this should work.
        cur.execute("""
            ALTER TABLE raw_messages 
            ADD CONSTRAINT raw_messages_whapi_message_id_unique UNIQUE (whapi_message_id)
        """)
        conn.commit()
        print("Constraint added successfully!")
    except Exception as e:
        print(f"Error: {e}")
        conn.rollback()
    finally:
        cur.close(); conn.close()

if __name__ == "__main__":
    fix_constraint()
