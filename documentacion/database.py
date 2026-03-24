import psycopg2
from psycopg2.extras import RealDictCursor
import json
import os
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

# ── DATABASE CONFIGURATION (Neon PostgreSQL) ──────────────────────────────────
DB_CFG = dict(
    host=os.environ.get('DB_HOST', ''),
    port=int(os.environ.get('DB_PORT', 5432)),
    database=os.environ.get('DB_NAME', 'neondb'),
    user=os.environ.get('DB_USER', ''),
    password=os.environ.get('DB_PASSWORD', ''),
    sslmode="require"
)

# ── GROUP ID MAPPING (Chat ID String -> Group UUID) ───────────────────────────
GROUP_MAP = {
    "120363349733984596@g.us": "46a53be2-bac1-4c90-a9fd-c566402c7cfa",  # Seguimiento JCR (principal)
    "120363419653209546@g.us": "77d5a479-481a-4914-a529-042af31f946f",  # BO Andrea Reyes
    "120363349579190170@g.us": "57ced152-a970-4f8f-8a48-9fa8c1f1537e",  # Operacion JCR-Brightcell
    "120363400981379542@g.us": "2657cc8f-6ad6-4541-8bd5-6575fcb0d564",  # BO Asistencia Coordinacion
    "120363380129878437@g.us": "a76447de-d3e2-4675-960b-07bee7092a2c",  # BO Itzel Martinez
    "120363423645957323@g.us": "9c146e27-5d25-41e9-9892-669b91e08436",  # BO Coordinacion
}

def get_connection():
    return psycopg2.connect(**DB_CFG)


# ── GUARDAR MENSAJE RAW DESDE WHAPI ───────────────────────────────────────────
def save_raw_message(msg_data):
    """Guarda un mensaje de Whapi en raw_messages. Retorna el UUID insertado o None."""
    chat_id    = msg_data.get('chat_id', '')
    group_uuid = GROUP_MAP.get(chat_id)

    if not group_uuid:
        try:
            conn = get_connection()
            cur  = conn.cursor()
            cur.execute("SELECT id FROM whatsapp_groups WHERE chat_id = %s", (chat_id,))
            res = cur.fetchone()
            if res:
                group_uuid = str(res[0])
                GROUP_MAP[chat_id] = group_uuid
            cur.close(); conn.close()
        except Exception as e:
            print(f"[DB] lookup group {chat_id}: {e}")

    if not group_uuid:
        print(f"[DB] Sin group_id para chat {chat_id} — mensaje no guardado.")
        return None

    ts       = msg_data.get('timestamp')
    sent_at  = datetime.fromtimestamp(ts) if ts else datetime.now()
    mtype    = msg_data.get('type', '')
    phone    = msg_data.get('from', '')
    name     = msg_data.get('from_name', '')

    # Extraer content principal
    if mtype == 'text':
        content = (msg_data.get('text') or {}).get('body', '')
    elif mtype == 'image':
        content = (msg_data.get('image') or {}).get('caption', '')
    elif mtype == 'document':
        content = (msg_data.get('document') or {}).get('filename', '')
    else:
        content = ''

    has_media    = mtype in ('image', 'video', 'audio', 'document', 'sticker')
    has_location = mtype == 'location'
    whapi_msg_id = msg_data.get('id', '')

    conn = get_connection()
    cur  = conn.cursor()
    try:
        # Verificar duplicado antes de insertar (evita depender de constraint UNIQUE)
        if whapi_msg_id:
            cur.execute("SELECT id FROM raw_messages WHERE whapi_message_id = %s LIMIT 1", (whapi_msg_id,))
            if cur.fetchone():
                return None  # ya existe

        cur.execute("""
            INSERT INTO raw_messages (
                sender_phone, sender_name, content, raw_json, sent_at,
                whapi_type, group_id, source, message_type,
                has_media, has_location, whapi_message_id, ingested_at
            ) VALUES (%s,%s,%s,%s,%s,%s,%s,'api_webhook_v2',%s,%s,%s,%s, NOW())
            RETURNING id
        """, (
            phone, name, content, json.dumps(msg_data), sent_at,
            mtype, group_uuid, 'unclassified',
            has_media, has_location, whapi_msg_id
        ))
        row = cur.fetchone()
        conn.commit()
        return str(row[0]) if row else None
    except Exception as e:
        print(f"[DB] save_raw_message error: {e}")
        conn.rollback()
        return None
    finally:
        cur.close(); conn.close()


# ── CARGAR MENSAJES DE UN DÍA DESDE LA BD ─────────────────────────────────────
def load_day_messages(date_str):
    """
    Carga los mensajes de una fecha desde raw_messages.
    Devuelve lista de dicts en formato Whapi (listo para procesar_mensaje).
    """
    conn = get_connection()
    cur  = conn.cursor()
    try:
        cur.execute("""
            SELECT raw_json, sender_name
            FROM raw_messages
            WHERE sent_at::date = %s
              AND whapi_type IN ('text', 'image', 'location', 'document')
            ORDER BY sent_at ASC
        """, (date_str,))
        rows = cur.fetchall()
        msgs = []
        for raw_json, sender_name in rows:
            if not raw_json:
                continue
            msg = dict(raw_json) if isinstance(raw_json, dict) else json.loads(raw_json)
            # Enriquecer con sender_name si raw_json no lo trae
            if sender_name and not msg.get('from_name'):
                msg['from_name'] = sender_name
            msgs.append(msg)
        return msgs
    except Exception as e:
        print(f"[DB] load_day_messages {date_str}: {e}")
        return []
    finally:
        cur.close(); conn.close()


# ── GUARDAR REPORTE DRIVER ────────────────────────────────────────────────────
def save_driver_report(msg_id, data):
    conn = get_connection()
    cur  = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO driver_reports (
                raw_message_id, route_number, stop_number, idbop,
                status, observations, reported_at, parsed_at
            ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
        """, (
            msg_id,
            str(data.get('ruta', '')),
            int(data.get('punto')) if str(data.get('punto', '')).isdigit() else None,
            str(data.get('id_bop', '')),
            data.get('estatus'),
            data.get('observaciones'),
            datetime.now(),
            datetime.now()
        ))
        conn.commit()
    except Exception as e:
        print(f"[DB] save_driver_report error: {e}")
        conn.rollback()
    finally:
        cur.close(); conn.close()


# ── GUARDAR CIERRE BO ─────────────────────────────────────────────────────────
def save_bo_closure(msg_id, data):
    conn = get_connection()
    cur  = conn.cursor()
    try:
        cur.execute("""
            INSERT INTO bo_closures (
                raw_message_id, idbop, status_code,
                comment_simpliroute, instruction_code, closed_at, parsed_at
            ) VALUES (%s,%s,%s,%s,%s,%s,%s)
        """, (
            msg_id,
            str(data.get('id_bop', '')),
            data.get('codigo_cierre'),
            data.get('detalle'),
            data.get('instrucciones'),
            datetime.now(),
            datetime.now()
        ))
        conn.commit()
    except Exception as e:
        print(f"[DB] save_bo_closure error: {e}")
        conn.rollback()
    finally:
        cur.close(); conn.close()


# ── CARGAR RUTAS DESDE DB (tabla route_stops) ─────────────────────────────────
def load_routes_from_db(date_str):
    """
    Intenta cargar rutas y BOPs desde la tabla routes+route_stops para una fecha.
    Devuelve (rutas_csv, bop_to_ruta) o ({}, {}) si no hay datos.
    """
    conn = get_connection()
    cur  = conn.cursor()
    try:
        cur.execute("""
            SELECT r.vehicle_label, rs.idbop
            FROM routes r
            JOIN route_stops rs ON r.id = rs.route_id
            WHERE r.operation_date = %s
              AND rs.idbop IS NOT NULL
            ORDER BY r.vehicle_label, rs.stop_number
        """, (date_str,))
        rows = cur.fetchall()
        if not rows:
            return {}, {}
        rutas = {}
        for vehicle, idbop in rows:
            bop = str(idbop).strip()
            if len(bop) == 7:
                rutas.setdefault(vehicle, [])
                if bop not in rutas[vehicle]:
                    rutas[vehicle].append(bop)
        bop_to_ruta = {b: r for r, bops in rutas.items() for b in bops}
        return rutas, bop_to_ruta
    except Exception as e:
        print(f"[DB] load_routes_from_db {date_str}: {e}")
        return {}, {}
    finally:
        cur.close(); conn.close()
