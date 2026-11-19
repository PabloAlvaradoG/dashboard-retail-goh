# -*- coding: utf-8 -*-
#
# Regenera Dashboard_Gerencial.html a partir del Historico_auditorias_retail.xlsx
# real del proyecto. Ejecutar con: python generar_dashboard.py
#
# Si el Excel esta abierto en Excel/OneDrive puede dar PermissionError al
# leerlo; en ese caso cierralo o trabaja sobre una copia y ajusta PATH abajo.
import os
import sys
import unicodedata
import pandas as pd
import json
import re

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PATH = os.path.join(os.path.dirname(BASE_DIR), '2_Datos', 'Historico_auditorias_retail.xlsx')


def norm_name(s):
    # Nombres del Excel vienen con mezcla de mayúsculas/acentos entre hojas
    # (ej. 'JOSHUE REMACHE' en Registro_Auditorias vs 'Joshué Remache' en
    # Correos auditores) — normalizar para poder cruzarlos de forma confiable.
    s = str(s).strip().upper()
    s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode('ascii')
    return re.sub(r'\s+', ' ', s)

def find_col(df, exact=(), contains=()):
    # Busca una columna por nombre tolerando mayusculas, acentos y saltos de
    # linea. Devuelve None si no existe (el campo queda como "s/d" en el
    # dashboard y el script lo avisa, en vez de fallar).
    cols = {norm_name(c): c for c in df.columns}
    for e in exact:
        if norm_name(e) in cols:
            return cols[norm_name(e)]
    for k, c in cols.items():
        if any(norm_name(t) in k for t in contains):
            return c
    return None


# ---------- Registro_Auditorias ----------
reg = pd.read_excel(PATH, sheet_name='Registro_Auditorias', header=3, engine='openpyxl')
reg.columns = [str(c).replace('\n', ' ').strip() for c in reg.columns]
reg = reg[reg['No.'].notna()].copy()

# Guardia de calidad de datos — RIESGO, SCORE y RESULT. A COBRAR COSTO son
# formulas de Excel, no valores fijos. pandas/openpyxl leen el valor
# cacheado de la ultima vez que Excel calculo el archivo, no la formula en
# si. Si un proceso automatizado (ej. openpyxl) guardo el archivo sin pasar
# por Excel, ese cache puede perderse para TODAS las filas (no solo las
# nuevas) y el script generaria un dashboard con RIESGO="MEDIO" y montos en
# $0 en todos lados, sin ningun aviso. Mejor frenar aqui que publicar eso.
CRITICAL_FORMULA_COLS = ['RIESGO', 'SCORE (0/100)', 'RESULT. A COBRAR COSTO']
for _col in CRITICAL_FORMULA_COLS:
    _null_pct = reg[_col].isna().mean() * 100
    if _null_pct > 50:
        print('\n' + '=' * 72)
        print(f"ERROR: la columna '{_col}' viene vacia en {_null_pct:.0f}% de las {len(reg)} filas.")
        print("Esa columna es una formula de Excel (no un valor fijo) y su cache")
        print("de calculo parece haberse perdido -- probablemente porque un proceso")
        print("automatizado guardo el archivo sin pasar por Excel (openpyxl no")
        print("recalcula formulas al guardar).")
        print()
        print("SOLUCION: abre Historico_auditorias_retail.xlsx en Excel, presiona")
        print("Ctrl+Alt+F9 para forzar el recalculo completo, guarda el archivo,")
        print("y vuelve a correr este script.")
        print('=' * 72 + '\n')
        sys.exit(1)

reg['FECHA AUDITORÍA'] = pd.to_datetime(reg['FECHA AUDITORÍA'])
reg['ALMACÉN'] = reg['ALMACÉN'].astype(str).str.strip()
reg['LÍNEA'] = reg['LÍNEA'].astype(str).str.strip()
reg['ZONA'] = reg['ZONA'].astype(str).str.strip()
reg['AUDITOR'] = reg['AUDITOR'].astype(str).str.strip()
reg['ESTADO COBRO'] = reg['ESTADO COBRO'].fillna('No Aplica').astype(str).str.strip()
reg['RIESGO'] = reg['RIESGO'].astype(str).str.strip().str.upper()
RIESGO_FIX = {'CRITICO': 'CRÍTICO', 'CR\ufffdTICO': 'CRÍTICO'}
reg['RIESGO'] = reg['RIESGO'].replace(RIESGO_FIX)
RIESGO_ORDER = ['BAJO', 'MEDIO', 'ALTO', 'CRÍTICO']

for col in ['TOTAL INVENTARIO COSTO', 'RESULT. A COBRAR COSTO', 'VALOR COBRADO',
            'MAL ESTADO CADUCADOS PVP', 'SCORE (0/100)', 'FALTANTES PVP', 'SOBRANTES PVP',
            'DEFECTOS FÁBRICA PVP', 'RESULT. A COBRAR PVP']:
    reg[col] = pd.to_numeric(reg[col], errors='coerce').fillna(0)

reg['Ajuste (Si/No)'] = reg['Ajuste (Si/No)'].astype(str).str.strip().str.upper()
reg['SOCIEDAD'] = reg['SOCIEDAD'].astype(str).str.strip()
reg['ESTADO REGISTRO'] = reg['ESTADO REGISTRO'].astype(str).str.strip()

# A "No procesado" audit was never reviewed, so it can't genuinely be
# "Pendiente" de cobro -- that reads as a collection backlog when it's
# actually an intake backlog. The Excel's own ESTADO COBRO formula was
# fixed (2026-08-10) to already return "No Aplica" for these, but enforce
# it here too as a defensive default so the dashboard stays correct even if
# that formula's cache is ever lost again (see the RIESGO/SCORE guard
# above -- same failure mode).
reg.loc[reg['ESTADO REGISTRO'] == 'No procesado', 'ESTADO COBRO'] = 'No Aplica'

# Simplified 4-stage collection-process funnel (board-legible), collapsing the
# 8 raw ESTADO REGISTRO values into stages that actually read as a pipeline.
FUNNEL_STAGES = ['Bloqueado / sin procesar', 'Registrado, sin revisar', 'En trámite', 'Cerrado']
FUNNEL_MAP = {
    'No procesado': 0, 'Informe físico no recibido': 0,
    'Registro automático': 1,
    'Datos correctos e informe firmado recibido': 2, 'En proceso de aprobación de ajustes': 2,
    'Procesado - Cobrado': 3, 'Procesado - No Cobrado': 3, 'Pasado a RRHH para cobro': 3,
}

# ---------- Identidad de tienda = CENTRO (CE), no el nombre ----------
# Hay tiendas que cambian de nombre. Si el cruce se hiciera por nombre, la
# misma tienda quedaria partida en dos (historial viejo y nuevo) y la hoja
# Tiendas no la reconoceria. Aqui cada auditoria se reasigna al nombre
# VIGENTE de su centro segun la hoja Tiendas; todo lo demas (historial,
# activa/cerrada, cobertura, pendientes) se calcula sobre ese nombre unico.
def norm_ce(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    t = str(v).strip().upper()
    if t.endswith('.0'):
        t = t[:-2]
    return t if t and t not in ('NAN', 'NONE', '0') else None


_tie_raw = pd.read_excel(PATH, sheet_name='Tiendas', engine='openpyxl')
CE_NAMES = ['CE.', 'CE', 'CENTRO', 'CENTRO (CE)', 'COD. CENTRO', 'CODIGO CENTRO', 'CENTRO SAP']
COL_CE_REG = find_col(reg, exact=CE_NAMES)
COL_CE_TIE = find_col(_tie_raw, exact=CE_NAMES)
name_alias = {}      # nombre antiguo -> nombre vigente
if COL_CE_REG is None or COL_CE_TIE is None:
    print("AVISO: no se encontro la columna de CE (centro) en",
          "Registro_Auditorias" if COL_CE_REG is None else "", "y" if (COL_CE_REG is None and COL_CE_TIE is None) else "",
          "Tiendas" if COL_CE_TIE is None else "", "- se usa el NOMBRE de la tienda como identidad.")
    print("  Columnas Registro_Auditorias:", list(reg.columns))
    print("  Columnas Tiendas:", list(_tie_raw.columns))
    reg['CE_KEY'] = reg[COL_CE_REG].apply(norm_ce) if COL_CE_REG is not None else None
else:
    _tie_raw['CE_KEY'] = _tie_raw[COL_CE_TIE].apply(norm_ce)
    _tie_raw['_activa'] = _tie_raw['Estado'].astype(str).str.strip().str.upper().eq('ACTIVA')
    # si un centro aparece varias veces (p. ej. fila vieja cerrada + fila nueva activa), gana la activa
    _canon = (_tie_raw[_tie_raw['CE_KEY'].notna()]
              .sort_values('_activa', ascending=False, kind='stable')
              .drop_duplicates('CE_KEY')
              .set_index('CE_KEY')[['Nombre tienda', 'Línea', 'Zona']])
    reg['CE_KEY'] = reg[COL_CE_REG].apply(norm_ce)
    # Proteccion: el CE digitado en el registro a veces es incorrecto (p. ej. el
    # CE de otra tienda). Solo se reasigna al nombre vigente cuando LINEA y ZONA
    # del registro coinciden con las de la hoja Tiendas para ese centro; si no,
    # se conserva el nombre original y se lista el caso para revision.
    # Decision por NOMBRE completo (no por fila), para no partir una tienda en
    # dos: un nombre se renombra solo si TODAS sus filas con CE conocido apuntan
    # al mismo nombre vigente, ninguna lo contradice y el propio nombre no figura
    # como vigente en la hoja Tiendas.
    _props = {}       # nombre -> lista de (CE, nombre_vigente | None si no coincide linea/zona | '=' si ya es vigente)
    for k, n, l, z in zip(reg['CE_KEY'], reg['ALMACÉN'], reg['LÍNEA'], reg['ZONA']):
        if k is None or k not in _canon.index:
            continue
        c = _canon.loc[k]
        cn = str(c['Nombre tienda']).strip()
        if cn == n:
            _props.setdefault(n, []).append((k, '='))
        elif norm_name(c['Línea']) == norm_name(l) and norm_name(c['Zona']) == norm_name(z):
            _props.setdefault(n, []).append((k, cn))
        else:
            _props.setdefault(n, []).append((k, None))
    _rename, _conf = {}, {}
    for n, lst in _props.items():
        targets = {t for _, t in lst if t not in (None, '=')}
        bad = [(k, t) for k, t in lst if t is None]
        if not targets:
            if bad:
                _conf[n] = ('CE no coincide en linea/zona con Tiendas', sorted({k for k, _ in bad}), None)
            continue
        if len(targets) == 1 and not bad and all(t != '=' for _, t in lst):
            _rename[n] = next(iter(targets))
        else:
            _conf[n] = ('CE mezclados (varias tiendas o centros bajo el mismo nombre)', sorted({k for k, _ in lst}), sorted(targets))
    _new = [_rename.get(n, n) for n in reg['ALMACÉN']]
    for old, new in set(zip(reg['ALMACÉN'], _new)):
        if old != new:
            name_alias[old] = new
    reg['ALMACÉN'] = _new
    _sin_ce = int(reg['CE_KEY'].isna().sum())
    print(f"Identidad por CE: {len(name_alias)} nombre(s) de tienda reasignado(s) al nombre vigente"
          + (f"; {_sin_ce} auditoria(s) sin CE (se mantienen por nombre)" if _sin_ce else ""))
    for old, new in sorted(name_alias.items()):
        print(f"    {old}  ->  {new}")
    if _conf:
        print(f"AVISO: {len(_conf)} nombre(s) con CE dudosos; se mantienen por nombre (revisar el CE en Registro_Auditorias o la hoja Tiendas):")
        for n_, (motivo, ces, tg) in sorted(_conf.items()):
            print(f"    {n_}  [CE {', '.join(ces)}]  {motivo}" + (f" -> posibles: {', '.join(tg)}" if tg else ""))

stores = sorted(reg['ALMACÉN'].unique().tolist())
lines = sorted(reg['LÍNEA'].unique().tolist())
zones = sorted(reg['ZONA'].unique().tolist())
auditors = sorted(reg['AUDITOR'].unique().tolist())
estados = sorted(reg['ESTADO COBRO'].unique().tolist())
sociedades = sorted(reg['SOCIEDAD'].unique().tolist())

store_idx = {s: i for i, s in enumerate(stores)}
line_idx = {s: i for i, s in enumerate(lines)}
zone_idx = {s: i for i, s in enumerate(zones)}
auditor_idx = {s: i for i, s in enumerate(auditors)}
estado_idx = {s: i for i, s in enumerate(estados)}
sociedad_idx = {s: i for i, s in enumerate(sociedades)}

# Campos nuevos (v2): CE (centro) por tienda y referencia del informe por auditoria.
reg['REF. INFORME'] = reg['REF. INFORME'].fillna('').astype(str).str.strip()

audits = []
# Montos con 2 decimales, no int redondeado por fila: redondear cada fila a
# entero antes de sumar 79+ auditorías acumula un desfase de un par de
# dolares frente a un calculo manual en Excel (visto en vivo: dashboard
# mostraba $21,114 vs $21,116.19 calculado a mano para faltante 2026 YTD).
# El redondeo a entero para mostrar ya lo hace fmtUSD() en el HTML, sobre la
# suma final -- no hace falta perder precision aqui.
for _, r in reg.iterrows():
    riesgo = r['RIESGO'] if r['RIESGO'] in RIESGO_ORDER else 'MEDIO'
    audits.append([
        r['FECHA AUDITORÍA'].strftime('%Y-%m-%d'),
        store_idx[r['ALMACÉN']],
        line_idx[r['LÍNEA']],
        zone_idx[r['ZONA']],
        auditor_idx[r['AUDITOR']],
        int(round(r['SCORE (0/100)'])),
        RIESGO_ORDER.index(riesgo),
        round(float(r['TOTAL INVENTARIO COSTO']), 2),
        round(float(r['RESULT. A COBRAR COSTO']), 2),
        round(float(r['VALOR COBRADO']), 2),
        estado_idx[r['ESTADO COBRO']],
        1 if r['Ajuste (Si/No)'] == 'SI' else 0,
        round(float(r['MAL ESTADO CADUCADOS PVP']), 2),
        sociedad_idx[r['SOCIEDAD']],
        FUNNEL_MAP.get(r['ESTADO REGISTRO'], 2),
        round(float(r['FALTANTES PVP']), 2),
        round(float(r['SOBRANTES PVP']), 2),
        round(float(r['DEFECTOS FÁBRICA PVP']), 2),
        r['REF. INFORME'],   # [18] referencia del informe
        round(float(r['RESULT. A COBRAR PVP']), 2),   # [19] resultado a cobrar PVP (columna real del registro)
    ])

# ---------- Tiendas (coverage snapshot, fixed "as of" metric) ----------
tiendas = pd.read_excel(PATH, sheet_name='Tiendas', engine='openpyxl')
tiendas['Estado'] = tiendas['Estado'].astype(str).str.strip().str.upper()
activas = tiendas[tiendas['Estado'] == 'ACTIVA'].copy()
if COL_CE_TIE is not None:
    # un mismo centro no puede contar dos veces como tienda activa (p. ej. nombre viejo y nuevo)
    activas['CE_KEY'] = activas[COL_CE_TIE].apply(norm_ce)
    activas = pd.concat([activas[activas['CE_KEY'].isna()],
                         activas[activas['CE_KEY'].notna()].drop_duplicates('CE_KEY', keep='last')])
HOY = pd.Timestamp.today().normalize()

ultima_por_tienda = reg.groupby('ALMACÉN')['FECHA AUDITORÍA'].max()
ultima_norm = ultima_por_tienda.copy()
ultima_norm.index = ultima_norm.index.str.strip().str.upper()
activas_nombres = activas['Nombre tienda'].astype(str).str.strip().str.upper()
match = ultima_norm[ultima_norm.index.isin(set(activas_nombres))]
dias = (HOY - match).dt.days
n90 = int((dias <= 90).sum())
n180 = int((dias <= 180).sum())
nActivas = int(len(activas))

coverage = {
    'p90': round(n90 / nActivas * 100, 1),
    'p180': round(n180 / nActivas * 100, 1),
    'n90': n90, 'n180': n180, 'nActivas': nActivas,
}

# Roster completo de tiendas ACTIVAS (según hoja Tiendas), incluyendo las que
# nunca han sido auditadas — esas no aparecen en Registro_Auditorias, así que
# no existen en `stores`/`audits`. Necesario para "pendientes de auditar".
# 4to campo: fecha de apertura si la tienda es reciente (Fecha con Estado
# Activa) — contexto para no leer "nunca auditada" como una omisión.
active_roster = [
    [str(r['Nombre tienda']).strip(), str(r['Línea']).strip(), str(r['Zona']).strip(),
     r['Fecha'].strftime('%Y-%m-%d') if pd.notna(r['Fecha']) else None]
    for _, r in activas.iterrows()
]

# Active/closed flag + closure date per store, matched into the `stores` dict
# used by AUDITS, so the client can exclude closed stores from anything
# forward-looking (priority ranking, "pending audit" views).
#
# IMPORTANT: 'Fecha' in the Tiendas sheet is dual-purpose — for a store
# marked Cerrada it's the closure date, but for a store marked Activa it can
# hold an OPENING date instead (seen live: AIMA MAGDALENA, TCL MALL DEL
# ALTO, TCL MONAY, NAUTICA MALL DEL ALTO all carry a 2026 'Fecha' while
# still Activa). Only treat it as a closure date when the store is actually
# Cerrada — otherwise an active/newly-opened store gets wrongly listed as
# closed.
tiendas['NombreNorm'] = tiendas['Nombre tienda'].astype(str).str.strip().str.upper()
# (los nombres de `stores` ya son los vigentes por CE, asi que este cruce por nombre ya equivale a cruce por CE)
tiendas_map = tiendas.drop_duplicates('NombreNorm').set_index('NombreNorm')
stores_active = []
stores_close_date = []
for s in stores:
    key = s.strip().upper()
    if key in tiendas_map.index:
        row = tiendas_map.loc[key]
        is_active = str(row['Estado']).strip().upper() == 'ACTIVA'
        close_date = row['Fecha'].strftime('%Y-%m-%d') if (pd.notna(row['Fecha']) and not is_active) else None
    else:
        is_active = True  # not in Tiendas sheet -> assume active, don't silently exclude
        close_date = None
    stores_active.append(is_active)
    stores_close_date.append(close_date)

# CE (centro) por tienda: primero la columna de Registro_Auditorias; si no hay,
# la hoja Tiendas (por nombre de tienda).
ce_by_store = reg[reg['CE_KEY'].notna()].drop_duplicates('ALMACÉN').set_index('ALMACÉN')['CE_KEY']
store_ce = [ce_by_store.get(s_) for s_ in stores]

# ---------- Correos auditores (tipo de auditor, para KPI Auditores) ----------
try:
    correos = pd.read_excel(PATH, sheet_name='Correos auditores', engine='openpyxl')
    correos['Auditor responsable'] = correos['Auditor responsable'].astype(str).str.strip()
    correos['Tipo auditor'] = correos['Tipo auditor'].astype(str).str.strip()
    _cc = 'Correo' if 'Correo' in correos.columns else None
    if _cc:
        correos['_tiene'] = correos[_cc].notna() & (correos[_cc].astype(str).str.strip() != '')
        correos = correos.sort_values('_tiene', ascending=False, kind='stable')
    tipo_map_raw = {}
    for k, v in zip(correos['Auditor responsable'], correos['Tipo auditor']):
        tipo_map_raw.setdefault(norm_name(k), v)
except Exception:
    tipo_map_raw = {}

tipos_auditor = sorted(set(tipo_map_raw.values())) + ['Sin clasificar']
tipo_idx_map = {t: i for i, t in enumerate(tipos_auditor)}
SIN_CLASIFICAR_IDX = tipo_idx_map['Sin clasificar']
def _tipo_de(a):
    n = norm_name(a)
    if n in tipo_map_raw:
        return tipo_map_raw[n]
    import re as _re
    hits = {v for k, v in tipo_map_raw.items() if k and _re.search(r'\b' + _re.escape(k) + r'\b', n)}
    return hits.pop() if len(hits) == 1 else None
auditor_tipo_idx = [tipo_idx_map.get(_tipo_de(a), SIN_CLASIFICAR_IDX) for a in auditors]
_sin = [a for a, i in zip(auditors, auditor_tipo_idx) if i == SIN_CLASIFICAR_IDX]
if _sin:
    print('AVISO: auditores sin clasificar en Correos auditores:', _sin)

# ---------- Detalle_SKUs ----------
sku = pd.read_excel(PATH, sheet_name='Detalle_SKUs', header=2, engine='openpyxl')
sku.columns = [str(c).replace('\n', ' ').strip() for c in sku.columns]
sku = sku[sku['MATERIAL (SKU)'].notna()].copy()
sku['FECHA AUDITORÍA'] = pd.to_datetime(sku['FECHA AUDITORÍA'])
sku['COSTO TOTAL'] = pd.to_numeric(sku['COSTO TOTAL'], errors='coerce').fillna(0)

TIPOS = ['FALTANTE', 'SOBRANTE', 'FALTANTE CRUCE', 'SOBRANTE CRUCE',
         'MAL ESTADO', 'CADUCADOS', 'DEFECTO FABRICA', 'OTROS']
TIPO_MAP = {
    'FALTANTES': 'FALTANTE', 'FALTANTE': 'FALTANTE',
    'SOBRANTES': 'SOBRANTE', 'SOBRANTE': 'SOBRANTE',
    'FALTANTES CRUCES': 'FALTANTE CRUCE', 'FALTANTE CRUCE': 'FALTANTE CRUCE',
    'SOBRANTES CRUCES': 'SOBRANTE CRUCE', 'SOBRANTE CRUCE': 'SOBRANTE CRUCE',
    'MAL ESTADO': 'MAL ESTADO',
    'CADUCADOS': 'CADUCADOS',
    'DEFECTO DE F\ufffdBRICA': 'DEFECTO FABRICA', 'DEFECTO DE FABRICA': 'DEFECTO FABRICA',
    'DEFECTO DE F\u00c1BRICA': 'DEFECTO FABRICA',
    'OTROS': 'OTROS',
}


def norm_tipo(v):
    v = str(v).strip().upper()
    v = re.sub(r'\s+', ' ', v)
    return TIPO_MAP.get(v, 'OTROS')


sku['TIPO_N'] = sku['TIPO HALLAZGO'].apply(norm_tipo)

# join to Registro_Auditorias by REF. INFORME to recover a reliable store
reg_map = reg.drop_duplicates('REF. INFORME').set_index('REF. INFORME')['ALMACÉN']
sku['ALMACEN_JOIN'] = sku['REF. INFORME'].map(reg_map)


def resolve_store(row):
    if pd.notna(row['ALMACEN_JOIN']):
        return row['ALMACEN_JOIN']
    if row['CE_KEY'] is not None and row['CE_KEY'] in ce_to_store:
        return ce_to_store[row['CE_KEY']]          # identidad por centro
    own = name_alias.get(str(row['ALMACÉN']).strip(), str(row['ALMACÉN']).strip())
    if own and own not in ('0001', 'nan', 'None') and own in store_idx:
        return own
    return None


COL_CE_SKU = find_col(sku, exact=CE_NAMES)
ce_to_store = reg[reg['CE_KEY'].notna()].drop_duplicates('CE_KEY').set_index('CE_KEY')['ALMACÉN'].to_dict()
sku['CE_KEY'] = sku[COL_CE_SKU].apply(norm_ce) if COL_CE_SKU is not None else None
sku['ALMACEN_R'] = sku.apply(resolve_store, axis=1)

sku['MATERIAL (SKU)'] = sku['MATERIAL (SKU)'].astype(str).str.strip()
sku['DESCRIPCIÓN'] = sku['DESCRIPCIÓN'].astype(str).str.strip().str.slice(0, 42)
sku['DESC_KEY'] = sku['MATERIAL (SKU)'] + ' \u2014 ' + sku['DESCRIPCIÓN']

sku_desc_list = sorted(sku['DESC_KEY'].unique().tolist())
sku_desc_idx = {s: i for i, s in enumerate(sku_desc_list)}
tipo_idx = {t: i for i, t in enumerate(TIPOS)}

# Unidades por SKU (v2). Se conserva el signo de la columna del Excel.
COL_UNID = find_col(sku, exact=['CANTIDAD', 'UNIDADES', 'CANT.', 'CANT', 'DIFERENCIA', 'CANTIDAD DIFERENCIA'],
                    contains=['UNIDAD', 'CANTIDAD'])
if COL_UNID is None:
    print("AVISO: no se encontro la columna de unidades en Detalle_SKUs. Columnas:", list(sku.columns))
else:
    print("Unidades de SKU tomadas de la columna:", COL_UNID)
    sku[COL_UNID] = pd.to_numeric(sku[COL_UNID], errors='coerce').fillna(0)

sku_rows = []
for _, r in sku.iterrows():
    st_i = store_idx.get(r['ALMACEN_R'], -1) if r['ALMACEN_R'] else -1
    sku_rows.append([
        r['FECHA AUDITORÍA'].strftime('%Y-%m-%d'),
        tipo_idx[r['TIPO_N']],
        sku_desc_idx[r['DESC_KEY']],
        st_i,
        round(float(r['COSTO TOTAL']), 1),
    ] + ([round(float(r[COL_UNID]), 2)] if COL_UNID is not None else []))   # [5] unidades (opcional)

payload = {
    'stores': stores, 'lines': lines, 'zones': zones, 'auditors': auditors,
    'estados': estados, 'riesgos': RIESGO_ORDER, 'tipos': TIPOS, 'skuDesc': sku_desc_list,
    'sociedades': sociedades, 'funnelStages': FUNNEL_STAGES,
    'storesActive': stores_active, 'storesCloseDate': stores_close_date,
    'tiposAuditor': tipos_auditor, 'auditorTipoIdx': auditor_tipo_idx,
    'activeRoster': active_roster, 'storeCE': store_ce,
    'audits': audits, 'skus': sku_rows, 'coverage': coverage, 'asOf': HOY.strftime('%Y-%m-%d'),
    'skuRange': [sku['FECHA AUDITORÍA'].min().strftime('%Y-%m-%d'), sku['FECHA AUDITORÍA'].max().strftime('%Y-%m-%d')],
}

data_json = json.dumps(payload, separators=(',', ':'), ensure_ascii=False)
print('audits:', len(audits), 'skus:', len(sku_rows), 'stores:', len(stores), 'skuDesc:', len(sku_desc_list))
print('json size bytes:', len(data_json.encode('utf-8')))
print('coverage:', coverage)
print('riesgo dist:', reg['RIESGO'].value_counts().to_dict())

TPL_PATH = os.path.join(BASE_DIR, 'plantilla_dashboard.html')
OUT_PATH = os.path.join(BASE_DIR, 'Dashboard_Gerencial.html')

with open(TPL_PATH, 'r', encoding='utf-8') as f:
    tpl = f.read()

out = tpl.replace('/*__DATA__*/', 'const DATA = ' + data_json + ';')
with open(OUT_PATH, 'w', encoding='utf-8') as f:
    f.write(out)
print('wrote', OUT_PATH, len(out), 'chars')
