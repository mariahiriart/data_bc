"""
procesar_whatsapp.py — Genera dashboard_YYYY_MM_DD/data.js leyendo desde PostgreSQL.

Uso:
    python procesar_whatsapp.py [YYYY-MM-DD]
    python procesar_whatsapp.py 2026-03-19 2026-03-20   # múltiples fechas

Si no se pasa fecha, usa el día de hoy.
Rutas: intenta DB (routes/route_stops) → fallback a xlsx local → fallback sin rutas.
"""
import json, re, sys, os
import openpyxl
from datetime import datetime, timedelta
from dotenv import load_dotenv
import psycopg2
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

load_dotenv()

# ── DB CONFIG ──────────────────────────────────────────────────────────────────
DB_CFG = dict(
    host=os.environ.get('DB_HOST', ''),
    port=int(os.environ.get('DB_PORT', 5432)),
    database=os.environ.get('DB_NAME', 'neondb'),
    user=os.environ.get('DB_USER', ''),
    password=os.environ.get('DB_PASSWORD', ''),
    sslmode="require"
)

# ── XLSX FALLBACK MAP (día → archivo local) ────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_MAP = {
    '2026-03-18': 'Rutas para 18 MZO Telcel.Movistar 2025 JCR.xlsx',
    '2026-03-19': 'rutas_19_mzo.xlsx',
    '2026-03-20': 'rutas_20_mzo.xlsx',
    '2026-03-21': 'rutas_21_mzo.xlsx',
    '2026-03-23': 'rutas_23_mzo.xlsx',
}

BO_PHONES = {'5215568660814', '5215528551646', '5215530313942', '5215580510043'}
MEXICO_OFFSET = -6 * 3600

# ── HELPERS ────────────────────────────────────────────────────────────────────
def fmt_hour(ts):
    if isinstance(ts, datetime):
        local = ts - timedelta(hours=6)
        return local.strftime('[%H:%M]')
    return datetime.utcfromtimestamp(ts + MEXICO_OFFSET).strftime('[%H:%M]')

def extract_bop(text):
    if not text:
        return []
    labeled = re.search(
        r'(?:ID\s*BO[BP]|IdBop|ID\s*Bop)[:\s\*\[#\s]*([\d/,\s\-y]+)',
        text, re.I
    )
    if labeled:
        bops = re.findall(r'\d{7}', labeled.group(1))
        if bops:
            return bops
    return re.findall(r'\b(\d{7})\b', text)

def is_bo_fmt(text):
    return bool(re.search(r'IdBop|🧾', text or '', re.I))

def parse_driver(text):
    if not text:
        return None
    bops = extract_bop(text)
    if not bops:
        return None
    tc = re.sub(r'\s+', ' ', text.strip())
    m  = re.search(r'(?:estatus|status)[:\s]*([^\n]+)', tc, re.I)
    status = ''
    if m:
        status = m.group(1).strip()
        status = re.split(r'observaciones?|obs\.?', status, flags=re.I)[0].strip().rstrip('|').strip()
    m2 = re.search(r'(?:observaciones?|obs\.?)[:\s]*(.+)', tc, re.I)
    obs = m2.group(1).strip() if m2 else ''
    m3 = re.search(r'(?:punto)[:\s]*(\w+)', tc, re.I)
    m4 = re.search(r'(?:ruta)[:\s]*(\w+)', tc, re.I)
    return {
        'bops':  bops,
        'punto': m3.group(1) if m3 else '?',
        'status': status,
        'obs':   obs,
        'ruta':  f'RUTA {m4.group(1)}' if m4 else None,
    }

def parse_bo(text):
    if not text:
        return None
    bops = extract_bop(text)
    if not bops:
        return None
    m  = re.search(r'Estatus[:\*\s]+\*?([^\n\*]+)\*?', text, re.I)
    bo_status = m.group(1).strip().strip('*').strip() if m else 'N/A'
    m2 = re.search(r'(?:Motivo|Comentario)[:\s]*\n(.+?)(?:\n\n|Instrucciones|$)', text, re.I | re.DOTALL)
    bo_obs = re.sub(r'\*', '', m2.group(1)).strip() if m2 else ''
    return {'bops': bops, 'bo_status': bo_status, 'bo_obs': bo_obs}

def is_exitoso(s):
    return any(x in (s or '').lower() for x in ['exit', 'entregado', 'entrega', 'éxito', 'exito', 'ok'])

# ── CARGAR RUTAS ───────────────────────────────────────────────────────────────
def load_rutas_from_db(date_str):
    """Intenta cargar rutas desde la tabla routes+route_stops."""
    try:
        conn = psycopg2.connect(**DB_CFG)
        cur  = conn.cursor()
        cur.execute("""
            SELECT r.vehicle_label, rs.idbop
            FROM routes r
            JOIN route_stops rs ON r.id = rs.route_id
            WHERE r.operation_date = %s AND rs.idbop IS NOT NULL
            ORDER BY r.vehicle_label, rs.stop_number
        """, (date_str,))
        rows = cur.fetchall()
        cur.close(); conn.close()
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
        print(f'[DB] load_rutas_from_db {date_str}: {e}')
        return {}, {}

def load_rutas_from_xlsx(date_str):
    """Carga rutas desde xlsx local como fallback."""
    fname = XLSX_MAP.get(date_str)
    if not fname:
        return {}, {}
    path = os.path.join(BASE_DIR, fname)
    if not os.path.exists(path):
        return {}, {}
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rutas = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        vehiculo = row[1]
        bop      = str(row[5]).strip() if row[5] else None
        if not vehiculo or not bop or len(bop) != 7:
            continue
        ruta = vehiculo.strip()
        rutas.setdefault(ruta, [])
        if bop not in rutas[ruta]:
            rutas[ruta].append(bop)
    bop_to_ruta = {b: r for r, bops in rutas.items() for b in bops}
    return rutas, bop_to_ruta

def load_rutas(date_str):
    """Intenta DB primero, luego xlsx."""
    rutas, b2r = load_rutas_from_db(date_str)
    if rutas:
        total = sum(len(v) for v in rutas.values())
        print(f'  Rutas desde DB: {len(rutas)} rutas, {total} BOPs')
        return rutas, b2r
    rutas, b2r = load_rutas_from_xlsx(date_str)
    if rutas:
        total = sum(len(v) for v in rutas.values())
        print(f'  Rutas desde xlsx: {len(rutas)} rutas, {total} BOPs')
        return rutas, b2r
    print(f'  Sin rutas para {date_str} — solo se listará lo reportado.')
    return {}, {}

# ── QUERY MENSAJES DESDE DB ────────────────────────────────────────────────────
def fetch_messages(date_str):
    conn = psycopg2.connect(**DB_CFG)
    cur  = conn.cursor()
    cur.execute("""
        SELECT sender_phone, sender_name, whapi_type, sent_at, content, raw_json
        FROM raw_messages
        WHERE sent_at::date = %s
          AND whapi_type IN ('text', 'image', 'location')
        ORDER BY sent_at ASC
    """, (date_str,))
    rows = cur.fetchall()
    cur.close(); conn.close()
    return rows

# ── PROCESAR UN DÍA ────────────────────────────────────────────────────────────
def procesar_dia(date_str):
    print(f'\n=== {date_str} ===')
    rows = fetch_messages(date_str)
    print(f'  Mensajes en DB: {len(rows)}')

    rutas_csv, bop_to_ruta = load_rutas(date_str)

    bop_reports  = {}   # bop  -> {nombre, ruta, status, obs, ts, msgs, imgs}
    bo_responses = {}   # bop  -> {bo_status, bo_obs, msgs}
    loc_by_phone = {}   # phone -> [(ts, lat, lon)]
    media_by_phone = {} # phone -> [(ts, item)]

    for phone, sender_name, wtype, sent_at, content, raw_json in rows:
        if not phone:
            continue

        raw = raw_json if isinstance(raw_json, dict) else (json.loads(raw_json) if raw_json else {})
        nombre = raw.get('from_name') or sender_name or phone
        ts     = raw.get('timestamp', 0)

        # Ubicación
        if wtype == 'location':
            loc = raw.get('location', {})
            lat = loc.get('latitude') or loc.get('lat')
            lon = loc.get('longitude') or loc.get('lng')
            if lat and lon:
                lat, lon = float(lat), float(lon)
                loc_by_phone.setdefault(phone, []).append((sent_at, lat, lon))
                item = {
                    'type': 'location',
                    'preview': loc.get('preview', ''),
                    'url': f'https://maps.google.com/?q={lat},{lon}',
                    'lat': lat, 'lon': lon,
                }
                media_by_phone.setdefault(phone, []).append((sent_at, item))
            continue

        # Texto principal
        if wtype == 'image':
            text = (raw.get('image') or {}).get('caption', '') or content or ''
            preview = (raw.get('image') or {}).get('preview', '')
            item = {
                'type': 'image',
                'preview': preview,
                'id': (raw.get('image') or {}).get('id', ''),
                'caption': text,
            }
            media_by_phone.setdefault(phone, []).append((sent_at, item))
            if not text:
                continue
        elif wtype == 'text':
            text = (raw.get('text') or {}).get('body', '') or content or ''
            if not text:
                continue
        else:
            continue

        hora = fmt_hour(sent_at)

        # BO
        if phone in BO_PHONES or is_bo_fmt(text):
            r = parse_bo(text)
            if r:
                for bop in r['bops']:
                    if bop not in bo_responses:
                        bo_responses[bop] = {'bo_status': r['bo_status'], 'bo_obs': r['bo_obs'], 'msgs': []}
                    bo_responses[bop]['msgs'].append(f'{hora} {nombre}: {text[:80]}')
            continue

        # Driver
        is_drv = bool(re.search(r'ID\s*BO[BP]|ID\s*Bop', text, re.I) and
                      re.search(r'estatus|status', text, re.I))
        if not is_drv:
            continue

        r = parse_driver(text)
        if not r:
            continue

        for bop in r['bops']:
            ruta_real = bop_to_ruta.get(bop) or r['ruta'] or '?'
            if bop not in bop_reports:
                bop_reports[bop] = {
                    'phone': phone, 'nombre': nombre, 'ruta': ruta_real,
                    'punto': r['punto'], 'status': r['status'], 'obs': r['obs'],
                    'ts': sent_at, 'msgs': [], 'imgs': 0,
                }
            else:
                bop_reports[bop]['status'] = r['status']
                bop_reports[bop]['obs']    = r['obs']
                bop_reports[bop]['ts']     = sent_at
            bop_reports[bop]['msgs'].append(f'{hora} {nombre}: {text[:100]}')
            if wtype == 'image':
                bop_reports[bop]['imgs'] += 1

    # Asociar media a cada BOP (ventana ±45 min)
    def get_media(phone, ts_ref, window=45*60):
        items, seen = [], set()
        ref = ts_ref.timestamp() if isinstance(ts_ref, datetime) else ts_ref
        for mt, item in media_by_phone.get(phone, []):
            mt_s = mt.timestamp() if isinstance(mt, datetime) else mt
            if abs(mt_s - ref) <= window:
                key = item.get('url') or item.get('id') or str(mt_s)
                if key not in seen:
                    seen.add(key)
                    items.append(item)
        return items

    # Construir detalle
    detalle  = []
    all_bops = set()

    for bop, rep in bop_reports.items():
        bo      = bo_responses.get(bop, {})
        exitoso = is_exitoso(rep['status'])
        media   = get_media(rep['phone'], rep['ts'])
        detalle.append({
            'bop': bop, 'driver': rep['nombre'],
            'ruta': rep['ruta'],
            'status_final': 'Exito' if exitoso else 'Fallido / Incidencia',
            'evidencias': rep['imgs'],
            'media': media,
            'driver_status': rep['status'] or 'sin estatus',
            'driver_obs': rep['obs'],
            'bo_status': bo.get('bo_status', 'N/A'),
            'bo_obs': bo.get('bo_obs', ''),
            'raw_drv_msgs': rep['msgs'],
            'raw_bo_msgs': bo.get('msgs', []),
            'ultima_hora': fmt_hour(rep['ts']) if rep['ts'] else '',
        })
        all_bops.add(bop)

    for bop, bo in bo_responses.items():
        if bop in all_bops:
            continue
        detalle.append({
            'bop': bop, 'driver': 'Solo BO',
            'ruta': bop_to_ruta.get(bop, '?'),
            'status_final': 'Fallido / Incidencia', 'evidencias': 0, 'media': [],
            'driver_status': 'N/A', 'driver_obs': '',
            'bo_status': bo.get('bo_status', 'N/A'), 'bo_obs': bo.get('bo_obs', ''),
            'raw_drv_msgs': [], 'raw_bo_msgs': bo.get('msgs', []),
            'ultima_hora': '',
        })
        all_bops.add(bop)

    detalle.sort(key=lambda x: (x['ruta'], x['bop']))

    total    = len(detalle)
    exitosos = sum(1 for d in detalle if d['status_final'] == 'Exito')
    con_bo   = sum(1 for d in detalle if d['bo_status'] != 'N/A')

    # Resumen por ruta
    rutas_out = []
    for ruta, bops_asig in sorted(rutas_csv.items(), key=lambda x: int(x[0].split()[-1]) if x[0].split()[-1].isdigit() else 0):
        reportados = [b for b in bops_asig if b in all_bops]
        faltantes  = [b for b in bops_asig if b not in all_bops]
        driver = next((d['driver'] for d in detalle if d['ruta'] == ruta and d['driver'] != 'Solo BO'), '?')
        rutas_out.append({
            'ruta': ruta, 'driver': driver,
            'total_asignado':  len(bops_asig),
            'total_reportado': len(reportados),
            'total_faltante':  len(faltantes),
            'faltantes_bops':  faltantes,
        })

    output = {
        'generado_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'kpis': {
            'total_asignados':  sum(r['total_asignado']  for r in rutas_out) or total,
            'total_reportados': sum(r['total_reportado'] for r in rutas_out),
            'total_sin_reporte': sum(r['total_faltante'] for r in rutas_out),
            'total_bops':  total,
            'exitosos':    exitosos,
            'fallidos':    total - exitosos,
            'con_bo':      con_bo,
            'pct_exito':   round(exitosos / total * 100, 1) if total else 0,
        },
        'rutas': rutas_out,
        'detalle_reportados': detalle,
    }

    # Guardar data.js
    out_dir  = os.path.join(BASE_DIR, f'dashboard_{date_str.replace("-","_")}')
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, 'data.js')
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write('const dashboardData = ' + json.dumps(output, ensure_ascii=False, indent=2, default=str) + ';\n')

    # Copiar index.html si no existe
    html_src = os.path.join(BASE_DIR, 'dashboard_2026_03_23', 'index.html')
    html_dst = os.path.join(out_dir, 'index.html')
    if not os.path.exists(html_dst) and os.path.exists(html_src):
        import shutil
        shutil.copy2(html_src, html_dst)

    print(f'  BOPs driver={len(bop_reports)} BO={len(bo_responses)} total={total}')
    print(f'  Exitosos={exitosos} Fallidos={total-exitosos} BO={con_bo} %={output["kpis"]["pct_exito"]}%')
    print(f'  Guardado: {out_path}')

    # Barra por ruta
    for r in rutas_out:
        bar = '#' * r['total_reportado'] + '.' * r['total_faltante']
        print(f'  {r["ruta"]:8s} [{bar:17s}] {r["total_reportado"]:2d}/{r["total_asignado"]:2d} | {r["driver"]}')

    return output


# ── MAIN ───────────────────────────────────────────────────────────────────────
if __name__ == '__main__':
    fechas = sys.argv[1:] if len(sys.argv) > 1 else [datetime.now().strftime('%Y-%m-%d')]
    for fecha in fechas:
        procesar_dia(fecha)
