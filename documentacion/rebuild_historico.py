#!/usr/bin/env python3
"""
Regenera los dashboards históricos leyendo datos de PostgreSQL.

Uso:
  python rebuild_historico.py                     -> regenera 18-Mar a hoy
  python rebuild_historico.py 2026-03-18          -> solo ese día
  python rebuild_historico.py 2026-03-18 2026-03-20  -> esos dos días
"""
import json, re, os, sys, csv, shutil
import openpyxl
from datetime import datetime, date, timedelta
from dotenv import load_dotenv
load_dotenv()

import database

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

BO_PHONES = {'5215568660814', '5215528551646', '5215530313942', '5215580510043'}

# ── HELPERS ───────────────────────────────────────────────────────────────────

def fmt_hora(ts):
    """Timestamp POSIX → [HH:MM] hora México (UTC-6)."""
    try:
        return datetime.utcfromtimestamp(int(ts) - 6*3600).strftime('[%H:%M]')
    except Exception:
        return ''

def is_exitoso(s):
    return any(x in (s or '').lower() for x in ['exit', 'entregado', 'entrega', 'exito', 'ok'])

def extract_bops(text, all_bops):
    if not text:
        return []
    return [c for c in re.findall(r'\b(\d{7})\b', text) if c in all_bops]

def parse_driver_report(text, all_bops):
    if not text:
        return None
    text = re.sub(r'\s+', ' ', text.strip())
    bops = extract_bops(text, all_bops)
    if not bops:
        return None
    bop = bops[0]
    m  = re.search(r'(?:estatus|status)[:\s]*([^\n]+)', text, re.I)
    st = ''
    if m:
        st = m.group(1).strip()
        st = re.split(r'observaciones?|obs\.?', st, flags=re.I)[0].strip().rstrip('|').strip()
    m2  = re.search(r'(?:observaciones?|obs\.?)[:\s]*(.+)', text, re.I)
    obs = m2.group(1).strip() if m2 else ''
    return {'bop': bop, 'status': st, 'obs': obs}

def parse_bo_response(text, all_bops):
    if not text:
        return None
    bops = extract_bops(text, all_bops)
    if not bops:
        return None
    bop = bops[0]
    m  = re.search(r'Estatus[:\*\s]+\*?([^\n\*]+)\*?', text, re.I)
    bo_status = m.group(1).strip().strip('*').strip() if m else 'N/A'
    m2 = re.search(r'(?:Motivo|Comentario)[:\s]*\n(.+?)(?:\n\n|Instrucciones|$)', text, re.I | re.DOTALL)
    bo_obs = re.sub(r'\*', '', m2.group(1)).strip() if m2 else ''
    return {'bop': bop, 'bo_status': bo_status, 'bo_obs': bo_obs}

# ── CARGAR RUTAS ──────────────────────────────────────────────────────────────

def _parse_rows(rows_iter):
    rutas = {}
    for row in rows_iter:
        try:
            vehiculo = str(row[1]).strip() if row[1] else None
            bop      = str(row[5]).strip() if row[5] else None
        except (IndexError, TypeError):
            continue
        if not vehiculo or not bop or len(bop) != 7 or not bop.isdigit():
            continue
        rutas.setdefault(vehiculo, [])
        if bop not in rutas[vehiculo]:
            rutas[vehiculo].append(bop)
    b2r = {b: r for r, bops in rutas.items() for b in bops}
    return rutas, b2r

def load_routes_for_date(fecha_str):
    d = fecha_str.split('-')[2]

    # 1. xlsx estándar: rutas_DD_mzo.xlsx
    xlsx = os.path.join(BASE_DIR, f'rutas_{d}_mzo.xlsx')
    if os.path.exists(xlsx):
        wb = openpyxl.load_workbook(xlsx)
        rows = list(wb.active.iter_rows(min_row=2, values_only=True))
        rutas, b2r = _parse_rows(rows)
        if rutas:
            print(f'  Rutas desde {os.path.basename(xlsx)}: {len(rutas)} rutas, {len(b2r)} BOPs')
            return rutas, b2r

    # 2. CSV (día 18 usa Rutas_18_Marzo_Fijo.csv)
    csv_path = os.path.join(BASE_DIR, f'Rutas_{d}_Marzo_Fijo.csv')
    if not os.path.exists(csv_path) and d == '18':
        csv_path = os.path.join(BASE_DIR, 'Rutas_18_Marzo_Fijo.csv')
    if os.path.exists(csv_path):
        with open(csv_path, encoding='utf-8-sig') as f:
            reader = csv.reader(f)
            next(reader, None)
            rows = list(reader)
        rutas, b2r = _parse_rows(rows)
        if rutas:
            print(f'  Rutas desde {os.path.basename(csv_path)}: {len(rutas)} rutas, {len(b2r)} BOPs')
            return rutas, b2r

    # 3. Tabla routes en PostgreSQL
    rutas, b2r = database.load_routes_from_db(fecha_str)
    if rutas:
        print(f'  Rutas desde PostgreSQL: {len(rutas)} rutas, {len(b2r)} BOPs')
        return rutas, b2r

    return {}, {}

# ── PROCESAR MENSAJES ─────────────────────────────────────────────────────────

def procesar_msgs(msgs, all_bops, bop_to_ruta):
    bop_reports  = {}
    bo_responses = {}

    for msg in msgs:
        phone = msg.get('from', '')
        mtype = msg.get('type', '')
        ts    = msg.get('timestamp', 0)
        name  = msg.get('from_name', '') or ''
        hora  = fmt_hora(ts)
        nombre = name.split()[0] if name else (phone[-4:] if phone else '?')

        # Extraer texto
        if mtype == 'text':
            text = (msg.get('text') or {}).get('body', '') or msg.get('content', '') or ''
        elif mtype == 'image':
            text = (msg.get('image') or {}).get('caption', '') or msg.get('content', '') or ''
        else:
            text = ''

        if not text and mtype not in ('image',):
            continue

        # ── BO ──
        if phone in BO_PHONES:
            r = parse_bo_response(text, all_bops)
            if r:
                bop = r['bop']
                if bop not in bo_responses:
                    bo_responses[bop] = {'bo_status': r['bo_status'], 'bo_obs': r['bo_obs'], 'hora': hora, 'msgs': []}
                else:
                    bo_responses[bop]['bo_status'] = r['bo_status']
                    bo_responses[bop]['bo_obs']    = r['bo_obs']
                if text:
                    bo_responses[bop]['msgs'].append(f'{hora} BO: {text[:120]}')
            continue

        # ── DRIVER ──
        r = parse_driver_report(text, all_bops)
        if r:
            bop = r['bop']
            if bop not in bop_reports:
                bop_reports[bop] = {
                    'nombre': nombre, 'phone': phone,
                    'ruta':   bop_to_ruta.get(bop, '?'),
                    'status': r['status'], 'obs': r['obs'],
                    'hora': hora, 'msgs': [], 'imgs': 0, 'media': [],
                }
            else:
                if r['status']:
                    bop_reports[bop]['status'] = r['status']
                    bop_reports[bop]['obs']    = r['obs']
                    bop_reports[bop]['hora']   = hora
            if text:
                bop_reports[bop]['msgs'].append(f'{hora} {nombre}: {text[:120]}')
            if mtype == 'image':
                bop_reports[bop]['imgs'] = bop_reports[bop].get('imgs', 0) + 1
        else:
            # Texto sin estructura: enlazar a BOPs mencionados
            for bop in extract_bops(text, all_bops):
                if bop in bop_reports and text:
                    bop_reports[bop]['msgs'].append(f'{hora} {nombre}: {text[:120]}')

    return bop_reports, bo_responses

# ── CONSTRUIR OUTPUT ──────────────────────────────────────────────────────────

def build_output(fecha_str, rutas_csv, bop_to_ruta, bop_reports, bo_responses):
    all_reported = set()
    detalle = []

    for bop, rep in bop_reports.items():
        bo = bo_responses.get(bop, {})
        exitoso = is_exitoso(rep['status'])
        detalle.append({
            'bop':          bop,
            'driver':       rep['nombre'],
            'ruta':         bop_to_ruta.get(bop) or rep['ruta'] or '?',
            'status_final': 'Exito' if exitoso else 'Fallido / Incidencia',
            'evidencias':   rep.get('imgs', 0),
            'media':        rep.get('media', []),
            'driver_status': rep['status'] or 'sin estatus',
            'driver_obs':   rep['obs'],
            'bo_status':    bo.get('bo_status', 'N/A'),
            'bo_obs':       bo.get('bo_obs', ''),
            'raw_drv_msgs': rep.get('msgs', []),
            'raw_bo_msgs':  bo.get('msgs', []),
            'ultima_hora':  rep['hora'],
        })
        all_reported.add(bop)

    for bop, bo in bo_responses.items():
        if bop in all_reported:
            continue
        detalle.append({
            'bop': bop, 'driver': 'Solo BO',
            'ruta': bop_to_ruta.get(bop, '?'),
            'status_final': 'Fallido / Incidencia',
            'evidencias': 0, 'media': [],
            'driver_status': 'N/A', 'driver_obs': '',
            'bo_status':   bo.get('bo_status', 'N/A'),
            'bo_obs':      bo.get('bo_obs', ''),
            'raw_drv_msgs': [], 'raw_bo_msgs': bo.get('msgs', []),
            'ultima_hora': bo.get('hora', ''),
        })
        all_reported.add(bop)

    detalle.sort(key=lambda x: (x['ruta'], x['bop']))

    rutas_out = []
    for ruta, bops_asig in sorted(rutas_csv.items()):
        reportados = [b for b in bops_asig if b in all_reported]
        faltantes  = [b for b in bops_asig if b not in all_reported]
        driver = next(
            (d['driver'] for d in detalle if d['ruta'] == ruta and d['driver'] != 'Solo BO'), '?'
        )
        rutas_out.append({
            'ruta': ruta, 'driver': driver,
            'total_asignado':  len(bops_asig),
            'total_reportado': len(reportados),
            'total_faltante':  len(faltantes),
            'faltantes_bops':  faltantes,
        })

    total_asig = sum(r['total_asignado']  for r in rutas_out)
    total_rep  = sum(r['total_reportado'] for r in rutas_out)
    total_sin  = sum(r['total_faltante']  for r in rutas_out)
    exitosos   = sum(1 for d in detalle if d['status_final'] == 'Exito')
    con_bo     = sum(1 for d in detalle if d['bo_status'] != 'N/A')
    total_d    = len(detalle)

    return {
        'generado_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'fecha':       fecha_str,
        'kpis': {
            'total_asignados':   total_asig,
            'total_reportados':  total_rep,
            'total_sin_reporte': total_sin,
            'exitosos':   exitosos,
            'fallidos':   total_d - exitosos,
            'con_bo':     con_bo,
            'pct_exito':  round(exitosos / total_d * 100, 1) if total_d else 0,
        },
        'rutas':              rutas_out,
        'detalle_reportados': detalle,
    }

# ── GUARDAR ───────────────────────────────────────────────────────────────────

def save_dashboard(fecha_str, output):
    slug = fecha_str.replace('-', '_')
    out_dir = os.path.join(BASE_DIR, f'dashboard_{slug}')
    os.makedirs(out_dir, exist_ok=True)

    # Copiar index.html desde el dashboard de hoy si no existe
    html_src = os.path.join(BASE_DIR, 'dashboard_2026_03_23', 'index.html')
    html_dst = os.path.join(out_dir, 'index.html')
    if os.path.exists(html_src) and out_dir != os.path.join(BASE_DIR, 'dashboard_2026_03_23'):
        try:
            shutil.copy2(html_src, html_dst)
        except PermissionError:
            pass  # Archivo en uso por el servidor, ya existe

    out_path = os.path.join(out_dir, 'data.js')
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write('const dashboardData = ' + json.dumps(output, ensure_ascii=False, indent=2, default=str) + ';\n')
    return out_path

# ── MAIN ──────────────────────────────────────────────────────────────────────

def rebuild_date(fecha_str):
    print(f'\n{"="*50}')
    print(f'RECONSTRUYENDO: {fecha_str}')
    print(f'{"="*50}')

    rutas_csv, bop_to_ruta = load_routes_for_date(fecha_str)
    if not rutas_csv:
        print(f'  AVISO: Sin rutas para {fecha_str} - no se puede generar dashboard')
        return False

    all_bops = set(bop_to_ruta.keys())
    msgs = database.load_day_messages(fecha_str)
    print(f'  Mensajes en BD: {len(msgs)}')

    bop_reports, bo_responses = procesar_msgs(msgs, all_bops, bop_to_ruta)
    print(f'  BOPs driver: {len(bop_reports)} | BOPs BO: {len(bo_responses)}')

    output = build_output(fecha_str, rutas_csv, bop_to_ruta, bop_reports, bo_responses)
    k = output['kpis']
    print(f'  KPIs: asignados={k["total_asignados"]} reportados={k["total_reportados"]} '
          f'exitosos={k["exitosos"]} fallidos={k["fallidos"]} sin_reporte={k["total_sin_reporte"]}')

    path = save_dashboard(fecha_str, output)
    print(f'  OK Guardado: {path}')
    return True


if __name__ == '__main__':
    if len(sys.argv) > 1:
        fechas = sys.argv[1:]
    else:
        start = date(2026, 3, 18)
        today = date.today()
        fechas = []
        d = start
        while d <= today:
            fechas.append(d.strftime('%Y-%m-%d'))
            d += timedelta(days=1)

    print(f'Fechas a reconstruir: {", ".join(fechas)}')
    ok = 0
    for f in fechas:
        if rebuild_date(f):
            ok += 1

    print(f'\nCompletado: {ok}/{len(fechas)} dashboards regenerados.')
