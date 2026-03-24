import requests
import json
import os
from datetime import datetime
from dotenv import load_dotenv
import psycopg2

load_dotenv()

WHAPI_TOKEN = os.environ.get('WHAPI_TOKEN')
DB_HOST = os.environ.get('DB_HOST')
DB_NAME = os.environ.get('DB_NAME')
DB_USER = os.environ.get('DB_USER')
DB_PASSWORD = os.environ.get('DB_PASSWORD')

# Group: Seguimiento JCR Bo Asistencia Coordinación
CHAT_ID = "120363400981379542@g.us"

# Date: March 23, 2026
# UTC range (Mexico is UTC-6):
# From: 2026-03-23 00:00:00 MX (06:00:00 UTC)
# To: 2026-03-24 00:00:00 MX (06:00:00 UTC)
TIME_FROM = 1774245600
TIME_TO   = 1774332000

GROUP_MAP = {
    "120363349733984596@g.us": "46a53be2-bac1-4c90-a9fd-c566402c7cfa",
    "120363419653209546@g.us": "77d5a479-481a-4914-a529-042af31f946f",
    "120363349579190170@g.us": "57ced152-a970-4f8f-8a48-9fa8c1f1537e",
    "120363400981379542@g.us": "2657cc8f-6ad6-4541-8bd5-6575fcb0d564",
    "120363380129878437@g.us": "a76447de-d3e2-4675-960b-07bee7092a2c",
    "120363423645957323@g.us": "9c146e27-5d25-41e9-9892-669b91e08436",
}

def get_connection():
    return psycopg2.connect(
        host=DB_HOST, database=DB_NAME, user=DB_USER, password=DB_PASSWORD, sslmode="require"
    )

def fetch_for_all_groups():
    for chat_id, group_uuid in GROUP_MAP.items():
        print(f"\n--- Processing {chat_id} ---")
        url = f"https://gate.whapi.cloud/messages/list/{chat_id}"
        params = {
            "time_from": TIME_FROM,
            "time_to": TIME_TO,
            "count": 500
        }
        headers = {
            "Authorization": f"Bearer {WHAPI_TOKEN}"
        }
        
        resp = requests.get(url, params=params, headers=headers)
        if resp.status_code != 200:
            print(f"Error fetching {chat_id}: {resp.text}")
            continue
        
        data = resp.json()
        messages = data.get('messages', [])
        print(f"Found {len(messages)} messages for {chat_id}.")
        if messages:
            save_to_db(messages, group_uuid)

def save_to_db(messages, group_uuid):
    conn = get_connection()
    cur = conn.cursor()
    inserted = 0
    skipped = 0
    
    for msg_data in messages:
        whapi_msg_id = msg_data.get('id', '')
        ts = msg_data.get('timestamp')
        sent_at = datetime.fromtimestamp(ts) if ts else datetime.now()
        mtype = msg_data.get('type', '')
        phone = msg_data.get('from', '')
        name = msg_data.get('from_name', '')
        
        # Content
        if mtype == 'text':
            content = (msg_data.get('text') or {}).get('body', '')
        elif mtype == 'image':
            content = (msg_data.get('image') or {}).get('caption', '')
        elif mtype == 'document':
            content = (msg_data.get('document') or {}).get('filename', '')
        else:
            content = ''
            
        has_media = mtype in ('image', 'video', 'audio', 'document', 'sticker')
        has_location = mtype == 'location'
        
        try:
            cur.execute("""
                INSERT INTO raw_messages (
                    sender_phone, sender_name, content, raw_json, sent_at,
                    whapi_type, group_id, source, message_type,
                    has_media, has_location, whapi_message_id, ingested_at
                ) VALUES (%s,%s,%s,%s,%s,%s,%s,'api_rebuild_all_fix',%s,%s,%s,%s, NOW())
                ON CONFLICT (whapi_message_id) DO NOTHING
            """, (
                phone, name, content, json.dumps(msg_data), sent_at,
                mtype, group_uuid, 'unclassified',
                has_media, has_location, whapi_msg_id
            ))
            if cur.rowcount > 0:
                inserted += 1
            else:
                skipped += 1
        except Exception as e:
            print(f"Error inserting {whapi_msg_id}: {e}")
            conn.rollback()
            continue
            
    conn.commit()
    cur.close(); conn.close()
    print(f"Inserted: {inserted} | Skipped: {skipped}")

if __name__ == "__main__":
    fetch_for_all_groups()
