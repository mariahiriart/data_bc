#!/usr/bin/env python3
"""
historico_v2.py — Procesador histórico robusto Brightcell/JCR
=============================================================
Genera dashboards para: 2026-03-18, 19, 20, 21, 23

Para cada día:
  1. Obtiene el media_id del Excel de Jacob desde PostgreSQL → descarga vía WHAPI
  2. Obtiene el media_id de la imagen de Roberto → descarga → Claude Vision
  3. Carga TODOS los mensajes del día desde PostgreSQL (todos los grupos)
  4. Agrupa mensajes por BOP ID (resolviendo desfases entre grupos)
  5. Genera dashboard_YYYY_MM_DD/data.js

Uso:
  python historico_v2.py                  → procesa 18,19,20,21,23 mar
  python historico_v2.py 2026-03-20       → solo ese día
  python historico_v2.py 2026-03-19 2026-03-21  → esos dos días
"""

import os, sys, re, json, shutil, io
import urllib.request
import openpyxl
import psycopg2
from datetime import datetime
from dotenv import load_dotenv

load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), '.env'))

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ── CONFIGURACIÓN ─────────────────────────────────────────────────────────────

FECHAS_DEFAULT = [
    '2026-03-18',
    '2026-03-19',
    '2026-03-20',
    '2026-03-21',
    '2026-03-23',
]

# Teléfonos del Back-Office (conjunto completo real)
BO_PHONES = {
    '5215568660814',  # Brightcell A / Andrea
    '5215528551646',  # Brightcell Alexis
    '5215530313942',  # brightcell/omar
    '5215580510043',  # Brightcell Luis
    '5215625518233',  # brightcell pato
    '5215580716867',  # Brightcellitzel
}

# Teléfonos a ignorar (sistema, coordinación interna, no entregan)
JACOB_PHONE   = '5215625585843'
ROBERTO_PHONE = '5215586931845'
SKIP_PHONES   = {JACOB_PHONE, ROBERTO_PHONE}

WHAPI_TOKEN       = os.environ.get('WHAPI_TOKEN', '')
ANTHROPIC_API_KEY = os.environ.get('ANTHROPIC_API_KEY', '')

# Zona horaria México (UTC-6)
MEXICO_OFFSET = -6 * 3600


# ── BASE DE DATOS ─────────────────────────────────────────────────────────────

def get_db():
    return psycopg2.connect(
        host=os.environ.get('DB_HOST', ''),
        port=int(os.environ.get('DB_PORT', 5432)),
        database=os.environ.get('DB_NAME', 'neondb'),
        user=os.environ.get('DB_USER', ''),
        password=os.environ.get('DB_PASSWORD', ''),
        sslmode='require'
    )


def load_messages(fecha_str):
    """Carga todos los mensajes del día desde raw_messages (todos los grupos).
    Incluye: text, image, location, document, video, link_preview y action(edits).
    Los mensajes action con type='edit' se normalizan a tipo 'text' con el cuerpo editado.
    Los mensajes video se tratan como evidencia (igual que image sin caption).
    """
    conn = get_db()
    cur  = conn.cursor()
    try:
        cur.execute("""
            SELECT
                rm.sender_phone,
                rm.sender_name,
                rm.whapi_type,
                rm.content,
                rm.raw_json,
                rm.sent_at,
                g.group_type
            FROM raw_messages rm
            LEFT JOIN whatsapp_groups g ON rm.group_id = g.id
            WHERE rm.sent_at::date = %s
              AND rm.whapi_type IN (
                  'text', 'image', 'location', 'document',
                  'video', 'link_preview', 'action'
              )
            ORDER BY rm.sent_at ASC
        """, (fecha_str,))
        rows = cur.fetchall()
        msgs = []
        for phone, name, mtype, content, raw_json, sent_at, group_type in rows:
            raw = {}
            if raw_json:
                raw = raw_json if isinstance(raw_json, dict) else json.loads(raw_json)
            ts = int(sent_at.timestamp()) if sent_at else 0

            # ── Normalizar mensajes editados (action/edit) ────────────────────
            if mtype == 'action':
                action = raw.get('action', {})
                if action.get('type') == 'edit':
                    edited_body = (action.get('edited_content') or {}).get('body', '')
                    if edited_body:
                        # Tratar como mensaje de texto normal con el contenido editado
                        mtype   = 'text'
                        content = edited_body
                    else:
                        continue  # edit sin cuerpo, ignorar
                else:
                    continue  # reactions, pins, deletes — no útiles

            # ── link_preview → extraer URL y texto ───────────────────────────
            if mtype == 'link_preview':
                lp = raw.get('link_preview') or {}
                content = lp.get('title', '') or lp.get('description', '') or content or ''
                # Si hay URL de Maps en el body, usarla como content
                body_url = raw.get('body', '') or content or ''
                if 'maps' in body_url.lower() or 'goo.gl' in body_url.lower():
                    content = body_url

            msgs.append({
                'phone':      phone or '',
                'name':       name or (raw.get('from_name') or ''),
                'type':       mtype,
                'content':    content or '',
                'raw':        raw,
                'ts':         ts,
                'group_type': group_type or 'unknown',
            })
        return msgs
    finally:
        cur.close(); conn.close()


def get_jacob_xlsx_id(fecha_str):
    """
    Busca el media_id del Excel que Jacob mandó para la fecha dada.
    Jacob envía el Excel del día N la noche del día N-1 (ej: envía "Rutas para 19 MZO"
    el 18 por la noche). El nombre del archivo siempre incluye el número del día.
    """
    conn = get_db()
    cur  = conn.cursor()
    try:
        # Buscar en un rango amplio: 3 días antes hasta el día mismo
        cur.execute("""
            SELECT raw_json, content, sent_at
            FROM raw_messages
            WHERE sender_phone = %s
              AND whapi_type = 'document'
              AND sent_at::date BETWEEN (%s::date - INTERVAL '3 days') AND %s::date
            ORDER BY sent_at DESC
            LIMIT 10
        """, (JACOB_PHONE, fecha_str, fecha_str))
        rows = cur.fetchall()
        day = str(int(fecha_str.split('-')[2]))  # "18", "19", etc.
        for raw_json, content, sent_at in rows:
            raw   = raw_json if isinstance(raw_json, dict) else json.loads(raw_json or '{}')
            doc   = raw.get('document', {})
            fname = doc.get('filename', '') or content or ''
            # El archivo debe contener el número del día en el nombre
            # "Rutas para 19 MZO..." → día 19
            if re.search(rf'\b{day}\b', fname):
                media_id = doc.get('id', '')
                if media_id:
                    print(f'  [XLSX] Encontrado para {fecha_str}: {fname}')
                    return media_id
        print(f'  [XLSX] No encontrado en DB para {fecha_str} (día {day} no hallado en nombres)')
        return None
    finally:
        cur.close(); conn.close()


def get_roberto_img_id(fecha_str):
    """
    Busca el media_id de la imagen de asignación de Roberto para la fecha.
    Roberto envía la imagen la noche anterior o madrugada del mismo día (UTC).
    Buscamos en las 36 horas previas al inicio de operaciones (~06:00 hora México).
    """
    conn = get_db()
    cur  = conn.cursor()
    try:
        cur.execute("""
            SELECT raw_json
            FROM raw_messages
            WHERE sender_phone = %s
              AND whapi_type = 'image'
              AND sent_at::date BETWEEN (%s::date - INTERVAL '2 days') AND %s::date
            ORDER BY sent_at DESC
            LIMIT 5
        """, (ROBERTO_PHONE, fecha_str, fecha_str))
        rows = cur.fetchall()
        for (raw_json,) in rows:
            raw = raw_json if isinstance(raw_json, dict) else json.loads(raw_json or '{}')
            img_id = (raw.get('image') or {}).get('id', '')
            if img_id:
                print(f'  [IMG]  Imagen de Roberto encontrada para {fecha_str}: {img_id[:40]}...')
                return img_id
        print(f'  [IMG]  Imagen de Roberto no encontrada para {fecha_str}')
        return None
    finally:
        cur.close(); conn.close()


# ── DESCARGA WHAPI ─────────────────────────────────────────────────────────────

def download_media(media_id):
    """Descarga un archivo de media de WHAPI. Retorna bytes o None."""
    if not WHAPI_TOKEN:
        print('  [WHAPI] Sin token — no se puede descargar media')
        return None
    url     = f'https://gate.whapi.cloud/media/{media_id}'
    headers = {
        'Authorization': f'Bearer {WHAPI_TOKEN}',
        'User-Agent':    'Mozilla/5.0',
    }
    try:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=30) as r:
            data = r.read()
        print(f'  [WHAPI] Descargado {media_id[:30]}... ({len(data):,} bytes)')
        return data
    except Exception as e:
        print(f'  [WHAPI] Error descargando {media_id[:30]}...: {e}')
        return None


# ── PARSEO DEL EXCEL ──────────────────────────────────────────────────────────

def parse_xlsx_bytes(data):
    """
    Parsea el Excel de Jacob desde bytes.
    Retorna (rutas, bop_to_ruta):
      rutas = {'RUTA 3': ['3825925', ...], ...}
      bop_to_ruta = {'3825925': 'RUTA 3', ...}
    """
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data))
        ws = wb.active
        rutas = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            # Columnas: [0]=operador, [1]=vehiculo/ruta, [2]=parada,
            #           [3]=titulo, [4]=dir, [5]=folio/BOP, ...
            vehiculo = row[1] if row[1] else None
            bop_raw  = str(row[5]).strip() if row[5] else None

            # Si el BOP no está en col[5], intentar extraerlo del título (col[3])
            if not bop_raw or len(bop_raw) != 7 or not bop_raw.isdigit():
                titulo = str(row[3]) if len(row) > 3 and row[3] else ''
                m = re.search(r'\b(\d{7})\b', titulo)
                bop_raw = m.group(1) if m else None

            if not vehiculo or not bop_raw:
                continue
            bop  = str(bop_raw).strip()
            ruta = str(vehiculo).strip()

            # Normalizar: "3" → "RUTA 3"
            if re.match(r'^\d+$', ruta):
                ruta = f'RUTA {ruta}'

            rutas.setdefault(ruta, [])
            if bop not in rutas[ruta]:
                rutas[ruta].append(bop)

        bop_to_ruta = {b: r for r, bops in rutas.items() for b in bops}
        print(f'  [XLSX] Parseado: {len(rutas)} rutas, {len(bop_to_ruta)} BOPs')
        return rutas, bop_to_ruta
    except Exception as e:
        print(f'  [XLSX] Error parseando Excel: {e}')
        return {}, {}


# ── IMAGEN DE ROBERTO → NOMBRES DE DRIVER ─────────────────────────────────────

def extract_driver_names(img_bytes, fecha_str):
    """
    Procesa la imagen de asignación con Claude Vision.
    Retorna {'RUTA 3': 'Guillermo Arteaga', ...}
    Guarda caché en driver_names_FECHA.json
    """
    cache_path = os.path.join(BASE_DIR, f'driver_names_{fecha_str}.json')

    # Leer caché si existe
    if os.path.exists(cache_path):
        try:
            with open(cache_path, encoding='utf-8') as f:
                names = json.load(f)
            print(f'  [ASIG] Nombres desde caché ({len(names)} rutas)')
            return names
        except Exception:
            pass

    if not ANTHROPIC_API_KEY:
        print('  [ASIG] Sin ANTHROPIC_API_KEY — sin nombres de driver')
        return {}

    import anthropic, base64 as _b64
    client  = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)
    img_b64 = _b64.standard_b64encode(img_bytes).decode('utf-8')

    # Detectar formato de imagen
    media_type = 'image/jpeg'
    if img_bytes[:4] == b'\x89PNG':
        media_type = 'image/png'

    try:
        resp = client.messages.create(
            model='claude-haiku-4-5-20251001',
            max_tokens=800,
            messages=[{
                'role': 'user',
                'content': [
                    {'type': 'image', 'source': {
                        'type': 'base64', 'media_type': media_type, 'data': img_b64
                    }},
                    {'type': 'text', 'text':
                        'Esta tabla muestra la asignación de rutas a conductores. '
                        'Extrae cada fila como JSON array: [{"ruta": "3", "nombre": "Nombre Completo"}]. '
                        'El campo "ruta" es el número de ruta (solo el número). '
                        'Solo el JSON array, sin texto ni markdown extra.'}
                ]
            }]
        )
        raw = resp.content[0].text.strip()
        raw = re.sub(r'^```[a-z]*\n?', '', raw).rstrip('`').strip()
        assignments = json.loads(raw)
        names = {}
        for a in assignments:
            if 'ruta' in a and 'nombre' in a:
                ruta_num = str(a['ruta']).strip()
                ruta_key = f'RUTA {ruta_num}' if not ruta_num.upper().startswith('RUTA') else ruta_num
                names[ruta_key] = a['nombre']

        # Guardar caché
        with open(cache_path, 'w', encoding='utf-8') as f:
            json.dump(names, f, ensure_ascii=False, indent=2)
        print(f'  [ASIG] Nombres extraidos: {len(names)} rutas -> guardado en cache')
        return names
    except Exception as e:
        print(f'  [ASIG] Error Claude Vision: {e}')
        return {}


# ── EXTRACCIÓN DE BOP IDs ─────────────────────────────────────────────────────

def extract_bops(text):
    """
    Extrae IDs BOP de 7 dígitos del texto.
    Maneja:
      - "ID BOP: 3825925"
      - "ID BOB: 3825925" (typo B/P)
      - "IdBop: 3825925"
      - "🧾 *IdBop:* *[ # 3821495   ]*"  (formato BO con espacios y #)
      - Múltiples BOPs: "3825925 / 3825926" o "y 3825927"
    """
    if not text:
        return []

    # 1. Buscar con prefijo (más confiable)
    labeled = re.search(
        r'(?:ID\s*BO[BP]|IdBop|ID\s*Bop)[:\s\*\[\s#]*([\d\s/,\-y#\[\]]+)',
        text, re.I
    )
    if labeled:
        chunk = labeled.group(1)
        bops  = re.findall(r'\d{7}', chunk)
        if bops:
            return bops

    # 2. Fallback: cualquier número de 7 dígitos
    return re.findall(r'\b(\d{7})\b', text)


def is_bo_message(text):
    """Detecta si el mensaje es una respuesta estructurada del BO."""
    return bool(re.search(r'IdBop|🧾', text or '', re.I))


def is_driver_report(text):
    """Detecta si el mensaje es un reporte de conductor."""
    has_bop    = bool(re.search(r'ID\s*BO[BP]|IdBop|BOP\s*\d', text or '', re.I))
    has_status = bool(re.search(r'estatus|status', text or '', re.I))
    return has_bop and has_status


# ── PARSEO DE MENSAJES ────────────────────────────────────────────────────────

def parse_driver_msg(text):
    """
    Parsea un reporte de conductor.
    Retorna dict con: bops, status, obs, ruta, punto
    """
    bops = extract_bops(text)
    if not bops:
        return None

    tc = re.sub(r'\s+', ' ', text.strip())

    # Status
    m_st  = re.search(r'(?:estatus|status)[:\s]*([^\n]+)', tc, re.I)
    status = ''
    if m_st:
        status = m_st.group(1).strip()
        status = re.split(r'observaciones?|obs\.?', status, flags=re.I)[0].strip().rstrip('|').strip()

    # Observaciones
    m_obs = re.search(r'(?:observaciones?|obs\.?)[:\s]*(.+)', tc, re.I)
    obs   = m_obs.group(1).strip() if m_obs else ''

    # Ruta y Punto
    m_ruta  = re.search(r'(?:ruta)[:\s]*(\w+)', tc, re.I)
    m_punto = re.search(r'(?:punto)[:\s]*(\w+)', tc, re.I)

    ruta  = None
    if m_ruta:
        ruta_num = m_ruta.group(1).strip()
        ruta = f'RUTA {ruta_num}' if not ruta_num.upper().startswith('RUTA') else ruta_num

    return {
        'bops':  bops,
        'status': status,
        'obs':    obs,
        'ruta':   ruta,
        'punto':  m_punto.group(1) if m_punto else '?',
    }


def parse_bo_msg(text):
    """
    Parsea una respuesta del BO.
    Retorna dict con: bops, bo_status, bo_obs, instrucciones
    """
    bops = extract_bops(text)
    if not bops:
        return None

    # Status (ej: "GNV - CLIENTE AUSENTE", "TI - CANCELACIÓN EN TRÁNSITO")
    m_st   = re.search(r'(?:Estatus|📍)[:\*\s]+\*?([^\n\*]+)\*?', text, re.I)
    bo_status = m_st.group(1).strip().strip('*').strip() if m_st else 'N/A'

    # Comentario / Motivo
    m_obs  = re.search(
        r'(?:Comentario[^:\n]*|Motivo)[:\s]*\n(.+?)(?:\n\s*\n|✅|Instrucciones|$)',
        text, re.I | re.DOTALL
    )
    bo_obs = re.sub(r'\*', '', m_obs.group(1)).strip() if m_obs else ''

    # Instrucciones
    m_inst = re.search(r'(?:Instrucciones)[:\s]*\n(.+?)(?:\n\s*\n|$)', text, re.I | re.DOTALL)
    inst   = re.sub(r'\*', '', m_inst.group(1)).strip() if m_inst else ''

    return {
        'bops':        bops,
        'bo_status':   bo_status,
        'bo_obs':      bo_obs,
        'instrucciones': inst,
    }


# ── PROCESADOR DE MENSAJES DEL DÍA ───────────────────────────────────────────

def fmt_hora(ts):
    """Timestamp POSIX → [HH:MM] hora México."""
    try:
        return datetime.utcfromtimestamp(int(ts) + MEXICO_OFFSET).strftime('[%H:%M]')
    except Exception:
        return ''


def process_messages(msgs, bop_to_ruta):
    """
    Procesa la lista de mensajes del día (ya ordenados por timestamp).

    Estrategia:
    - Los mensajes ya están ordenados cronológicamente.
    - Por cada mensaje: identificamos si es de driver, BO o "conversacional".
    - Agrupamos todo por BOP ID (unificando conversaciones desfasadas entre grupos).
    - Para imágenes y ubicaciones sin BOP: las asociamos al último BOP
      reportado por ese teléfono (last_bop_by_phone).
    - Los mensajes BO sin BOP ID se descartan (son conversacionales, e.g. "Voy").

    Retorna:
      bop_reports  = {bop: {...}}
      bo_responses = {bop: {...}}
    """
    bop_reports   = {}   # bop → datos del conductor
    bo_responses  = {}   # bop → cierre del BO
    last_bop_by_phone = {}  # phone → último bop reportado por ese teléfono

    for msg in msgs:
        phone = msg['phone']
        name  = msg['name'] or phone[-4:] if phone else '?'
        mtype = msg['type']
        ts    = msg['ts']
        hora  = fmt_hora(ts)
        # Nombre corto para los logs de mensajes
        nombre_corto = name.split()[0] if name and name.strip() else (phone[-4:] if phone else '?')

        # ── Extraer texto según el tipo ──────────────────────────────────────
        if mtype == 'text':
            text = msg['content'] or (msg['raw'].get('text') or {}).get('body', '') or ''
        elif mtype == 'image':
            raw_img = msg['raw'].get('image') or {}
            text    = raw_img.get('caption', '') or msg['content'] or ''
        elif mtype == 'video':
            raw_vid = msg['raw'].get('video') or {}
            text    = raw_vid.get('caption', '') or msg['content'] or ''
        elif mtype == 'link_preview':
            text = msg['content'] or ''
        elif mtype == 'location':
            text = ''
        else:
            continue

        # ── Ignorar teléfonos de sistema (Jacob, Roberto) ────────────────────
        if phone in SKIP_PHONES:
            continue

        # ── Ubicación → asociar al último BOP del teléfono ──────────────────
        if mtype == 'location':
            raw_loc = msg['raw'].get('location') or {}
            lat     = raw_loc.get('latitude') or raw_loc.get('lat')
            lon     = raw_loc.get('longitude') or raw_loc.get('lng')
            if lat and lon:
                last_bop = last_bop_by_phone.get(phone)
                if last_bop and last_bop in bop_reports:
                    bop_reports[last_bop].setdefault('media', []).append({
                        'type': 'location',
                        'url':  f'https://maps.google.com/?q={float(lat)},{float(lon)}',
                        'lat':  float(lat), 'lon': float(lon),
                    })
            continue

        # ── Imagen o video sin texto → asociar al último BOP del teléfono ─────
        if mtype in ('image', 'video') and not text:
            last_bop = last_bop_by_phone.get(phone)
            if last_bop and last_bop in bop_reports:
                if mtype == 'image':
                    raw_media = msg['raw'].get('image') or {}
                    media_type = 'image'
                else:
                    raw_media = msg['raw'].get('video') or {}
                    media_type = 'video'
                bop_reports[last_bop].setdefault('media', []).append({
                    'type':    media_type,
                    'id':      raw_media.get('id', ''),
                    'preview': raw_media.get('preview', ''),
                    'caption': '',
                })
                bop_reports[last_bop]['imgs'] = bop_reports[last_bop].get('imgs', 0) + 1
            continue

        # ── Mensaje del BO ───────────────────────────────────────────────────
        if phone in BO_PHONES or is_bo_message(text):
            r = parse_bo_msg(text)
            if r:
                bop = r['bops'][0]
                if bop not in bo_responses:
                    bo_responses[bop] = {
                        'bo_status':    r['bo_status'],
                        'bo_obs':       r['bo_obs'],
                        'instrucciones': r['instrucciones'],
                        'hora':         hora,
                        'msgs':         [],
                    }
                else:
                    # Actualizar con la respuesta más reciente
                    bo_responses[bop]['bo_status']    = r['bo_status']
                    bo_responses[bop]['bo_obs']        = r['bo_obs']
                    bo_responses[bop]['instrucciones'] = r['instrucciones']
                    bo_responses[bop]['hora']          = hora
                if text:
                    bo_responses[bop]['msgs'].append(
                        f'{hora} {nombre_corto}: {text[:150]}'
                    )
            # No continuar — puede ser imagen con caption BO también
            continue

        # ── Reporte de conductor ─────────────────────────────────────────────
        r = parse_driver_msg(text)
        if r:
            for bop in r['bops']:
                ruta_real = bop_to_ruta.get(bop) or r['ruta'] or '?'
                if bop not in bop_reports:
                    bop_reports[bop] = {
                        'nombre': nombre_corto,
                        'phone':  phone,
                        'ruta':   ruta_real,
                        'punto':  r['punto'],
                        'status': r['status'],
                        'obs':    r['obs'],
                        'ts':     ts,
                        'hora':   hora,
                        'msgs':   [],
                        'imgs':   0,
                        'media':  [],
                    }
                else:
                    # Actualizar con el reporte más reciente
                    if r['status']:
                        bop_reports[bop]['status'] = r['status']
                        bop_reports[bop]['obs']    = r['obs']
                    bop_reports[bop]['hora'] = hora

                if text:
                    bop_reports[bop]['msgs'].append(
                        f'{hora} {nombre_corto}: {text[:150]}'
                    )

                # Imagen o video con caption de reporte
                if mtype in ('image', 'video'):
                    raw_media = msg['raw'].get(mtype) or {}
                    bop_reports[bop].setdefault('media', []).append({
                        'type':    mtype,
                        'id':      raw_media.get('id', ''),
                        'preview': raw_media.get('preview', ''),
                        'caption': text[:100],
                    })
                    bop_reports[bop]['imgs'] = bop_reports[bop].get('imgs', 0) + 1

            # Registrar último BOP de este teléfono (primer BOP del mensaje)
            last_bop_by_phone[phone] = r['bops'][0]
            continue

        # ── Mensaje con BOP mencionado (sin formato de reporte) ──────────────
        # Puede ser un follow-up: "ya entregado", "se cayó el sistema", etc.
        bops_mencionados = extract_bops(text)
        for bop in bops_mencionados:
            if bop in bop_reports and text:
                bop_reports[bop]['msgs'].append(
                    f'{hora} {nombre_corto}: {text[:150]}'
                )
        if bops_mencionados:
            last_bop_by_phone[phone] = bops_mencionados[0]

    return bop_reports, bo_responses


# ── CONSTRUIR DASHBOARD ───────────────────────────────────────────────────────

def is_exitoso(s):
    return any(x in (s or '').lower() for x in
               ['exit', 'entregado', 'entrega', 'exito', 'ok', 'éxito'])


def build_dashboard(fecha_str, rutas_csv, bop_to_ruta, driver_names,
                    bop_reports, bo_responses):
    """Construye el objeto JSON para el dashboard."""
    all_reported = set()
    detalle      = []

    for bop, rep in bop_reports.items():
        bo      = bo_responses.get(bop, {})
        exitoso = is_exitoso(rep['status'])
        ruta    = bop_to_ruta.get(bop) or rep.get('ruta') or '?'
        detalle.append({
            'bop':           bop,
            'driver':        rep['nombre'],
            'ruta':          ruta,
            'punto':         rep.get('punto', '?'),
            'status_final':  'Exito' if exitoso else 'Fallido / Incidencia',
            'evidencias':    rep.get('imgs', 0),
            'media':         rep.get('media', []),
            'driver_status': rep.get('status') or 'sin estatus',
            'driver_obs':    rep.get('obs', ''),
            'bo_status':     bo.get('bo_status', 'N/A'),
            'bo_obs':        bo.get('bo_obs', ''),
            'instrucciones': bo.get('instrucciones', ''),
            'raw_drv_msgs':  rep.get('msgs', []),
            'raw_bo_msgs':   bo.get('msgs', []),
            'ultima_hora':   rep.get('hora', ''),
        })
        all_reported.add(bop)

    # BOPs cerrados por BO sin reporte de conductor
    for bop, bo in bo_responses.items():
        if bop in all_reported:
            continue
        detalle.append({
            'bop':           bop,
            'driver':        'Solo BO',
            'ruta':          bop_to_ruta.get(bop, '?'),
            'punto':         '?',
            'status_final':  'Fallido / Incidencia',
            'evidencias':    0,
            'media':         [],
            'driver_status': 'N/A',
            'driver_obs':    '',
            'bo_status':     bo.get('bo_status', 'N/A'),
            'bo_obs':        bo.get('bo_obs', ''),
            'instrucciones': bo.get('instrucciones', ''),
            'raw_drv_msgs':  [],
            'raw_bo_msgs':   bo.get('msgs', []),
            'ultima_hora':   bo.get('hora', ''),
        })
        all_reported.add(bop)

    detalle.sort(key=lambda x: (x['ruta'], x['bop']))

    # ── Resumen por ruta ──
    rutas_out = []
    for ruta, bops_asig in sorted(rutas_csv.items()):
        # Ordenar rutas numéricamente si es posible
        reportados = [b for b in bops_asig if b in all_reported]
        faltantes  = [b for b in bops_asig if b not in all_reported]
        # Nombre del driver: primero desde imagen de Roberto, luego desde mensajes
        driver = driver_names.get(ruta) or next(
            (d['driver'] for d in detalle
             if d['ruta'] == ruta and d['driver'] not in ('?', 'Solo BO')),
            '?'
        )
        rutas_out.append({
            'ruta':            ruta,
            'driver':          driver,
            'total_asignado':  len(bops_asig),
            'total_reportado': len(reportados),
            'total_faltante':  len(faltantes),
            'faltantes_bops':  faltantes,
        })

    # Si no hay rutas del Excel (ej: 18-mar), construir desde los reportes
    if not rutas_out:
        rutas_inferidas = {}
        for d in detalle:
            r = d['ruta']
            if r and r != '?':
                rutas_inferidas.setdefault(r, set())
                rutas_inferidas[r].add(d['bop'])
        for ruta, bops_set in sorted(rutas_inferidas.items()):
            driver = driver_names.get(ruta) or next(
                (d['driver'] for d in detalle if d['ruta'] == ruta), '?'
            )
            rutas_out.append({
                'ruta':            ruta,
                'driver':          driver,
                'total_asignado':  len(bops_set),
                'total_reportado': len(bops_set),
                'total_faltante':  0,
                'faltantes_bops':  [],
            })

    # Ordenar rutas numéricamente
    def ruta_sort_key(r):
        m = re.search(r'\d+', r.get('ruta', ''))
        return int(m.group()) if m else 999

    rutas_out.sort(key=ruta_sort_key)

    # ── KPIs ──
    total_asig = sum(r['total_asignado']  for r in rutas_out)
    total_rep  = sum(r['total_reportado'] for r in rutas_out)
    total_sin  = sum(r['total_faltante']  for r in rutas_out)
    exitosos   = sum(1 for d in detalle if d['status_final'] == 'Exito')
    fallidos   = sum(1 for d in detalle if d['status_final'] != 'Exito')
    con_bo     = sum(1 for d in detalle if d['bo_status'] != 'N/A')
    total_det  = len(detalle)

    return {
        'generado_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'fecha':       fecha_str,
        'kpis': {
            'total_asignados':   total_asig or total_det,
            'total_reportados':  total_rep  or total_det,
            'total_sin_reporte': total_sin,
            'exitosos':          exitosos,
            'fallidos':          fallidos,
            'con_bo':            con_bo,
            'pct_exito': round(exitosos / total_det * 100, 1) if total_det else 0,
        },
        'rutas':              rutas_out,
        'detalle_reportados': detalle,
    }


# ── GUARDAR DASHBOARD ─────────────────────────────────────────────────────────

def save_dashboard(fecha_str, output):
    """Guarda data.js y copia index.html si existe una referencia."""
    slug    = fecha_str.replace('-', '_')
    out_dir = os.path.join(BASE_DIR, f'dashboard_{slug}')
    os.makedirs(out_dir, exist_ok=True)

    # Copiar index.html desde dashboard de referencia (el más reciente disponible)
    html_dst = os.path.join(out_dir, 'index.html')
    if not os.path.exists(html_dst):
        for ref_slug in ['dashboard_2026_03_23', 'dashboard_2026_03_21',
                         'dashboard_2026_03_20', 'dashboard_2026_03_19']:
            html_src = os.path.join(BASE_DIR, ref_slug, 'index.html')
            if os.path.exists(html_src):
                try:
                    shutil.copy2(html_src, html_dst)
                    print(f'  [HTML] Copiado desde {ref_slug}/index.html')
                except Exception as e:
                    print(f'  [HTML] No se pudo copiar: {e}')
                break

    out_path = os.path.join(out_dir, 'data.js')
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write('const dashboardData = ' +
                json.dumps(output, ensure_ascii=False, indent=2, default=str) +
                ';\n')
    return out_path


# ── PROCESAR UN DÍA ───────────────────────────────────────────────────────────

def process_date(fecha_str):
    print(f'\n{"="*60}')
    print(f'  PROCESANDO: {fecha_str}')
    print(f'{"="*60}')

    # ── 1. Rutas desde Excel de Jacob ────────────────────────────────────────
    rutas_csv   = {}
    bop_to_ruta = {}
    xlsx_id     = get_jacob_xlsx_id(fecha_str)
    if xlsx_id:
        xlsx_bytes = download_media(xlsx_id)
        if xlsx_bytes:
            rutas_csv, bop_to_ruta = parse_xlsx_bytes(xlsx_bytes)
    if not rutas_csv:
        print(f'  [XLSX] Sin Excel para {fecha_str} — '
              f'rutas se inferirán desde mensajes')

    # ── 2. Nombres de driver desde imagen de Roberto ──────────────────────────
    driver_names = {}
    img_id       = get_roberto_img_id(fecha_str)
    if img_id:
        img_bytes = download_media(img_id)
        if img_bytes:
            driver_names = extract_driver_names(img_bytes, fecha_str)
    if not driver_names:
        print(f'  [ASIG] Sin imagen de asignación para {fecha_str}')

    # ── 3. Cargar mensajes ────────────────────────────────────────────────────
    msgs = load_messages(fecha_str)
    print(f'  [MSG]  {len(msgs)} mensajes cargados desde PostgreSQL')

    if not msgs:
        print(f'  AVISO: Sin mensajes para {fecha_str} — saltando')
        return False

    # ── 4. Procesar mensajes ──────────────────────────────────────────────────
    bop_reports, bo_responses = process_messages(msgs, bop_to_ruta)
    print(f'  [PROC] BOPs driver: {len(bop_reports)} | BOPs BO: {len(bo_responses)}')

    # ── 5. Construir y guardar dashboard ─────────────────────────────────────
    output   = build_dashboard(fecha_str, rutas_csv, bop_to_ruta,
                               driver_names, bop_reports, bo_responses)
    out_path = save_dashboard(fecha_str, output)
    k        = output['kpis']

    print(f'  [KPIs] asignados={k["total_asignados"]} '
          f'reportados={k["total_reportados"]} '
          f'exitosos={k["exitosos"]} fallidos={k["fallidos"]} '
          f'con_bo={k["con_bo"]} '
          f'sin_reporte={k["total_sin_reporte"]} '
          f'pct_exito={k["pct_exito"]}%')
    print(f'  [OK]   Guardado: {out_path}')
    return True


# ── MAIN ──────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    fechas = sys.argv[1:] if len(sys.argv) > 1 else FECHAS_DEFAULT
    print(f'Fechas a procesar: {", ".join(fechas)}')

    ok = 0
    for fecha in fechas:
        try:
            if process_date(fecha):
                ok += 1
        except Exception as e:
            print(f'  ERROR en {fecha}: {e}')
            import traceback; traceback.print_exc()

    print(f'\n{"="*60}')
    print(f'Completado: {ok}/{len(fechas)} dashboards generados.')
    print(f'{"="*60}')
