import json
import os
import pandas as pd

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
from config import WORK_DIR as WORK

with open(os.path.join(WORK, 'all_carteras.json'), encoding='utf-8') as f:
    data = json.load(f)

totals_rows = []
tipo_rows = []
detalle_rows = []

for d in data:
    com = d['comitente']
    cliente = d['cliente_nombre']
    fecha = d['fecha_resolved']
    mep = d['mep']
    ccl = d['ccl']
    if not fecha:
        continue

    gen = next((t for t in d['totals'] if t['scope'] == 'GENERAL'), None)
    moneda_totals = {t['moneda']: t for t in d['totals'] if t['scope'] == 'MONEDA'}
    pesos_ars = moneda_totals.get('PESOS', {}).get('ars', 0) or 0
    # Todo lo que no es PESOS es exposicion al dolar (USD, USD LINK, ...)
    usd_ars_equiv = sum((t.get('ars') or 0) for m, t in moneda_totals.items() if m != 'PESOS')
    total_ars = gen['ars'] if gen else None
    total_usd = gen['usd'] if gen else None

    totals_rows.append({
        'fecha': fecha, 'comitente': com, 'cliente': cliente,
        'mep': mep, 'ccl': ccl,
        'total_ars': total_ars, 'total_usd': total_usd,
        'pesos_ars': pesos_ars, 'usd_pos_ars': usd_ars_equiv,
        'pct_pesos': (pesos_ars / total_ars * 100) if total_ars else None,
        'pct_usd_pos': (usd_ars_equiv / total_ars * 100) if total_ars else None,
    })

    for t in d['totals']:
        if t['scope'] == 'TIPO_ACTIVO':
            tipo_rows.append({
                'fecha': fecha, 'comitente': com, 'cliente': cliente,
                'moneda': t['moneda'], 'tipo_activo': t['tipo_activo'],
                'ars': t['ars'], 'usd': t['usd'], 'pct_cartera': t['pct'],
            })

    for r in d['records']:
        detalle_rows.append({
            'fecha': fecha, 'comitente': com, 'cliente': cliente,
            'moneda': r['moneda'], 'tipo_activo': r['tipo_activo'],
            'instrumento': r['instrumento'], 'precio': r['precio'], 'tir': r['tir'],
            'vn': r['vn'], 'ars': r['ars'], 'usd': r['usd'], 'pct_cartera': r['pct'],
        })

df_totals = pd.DataFrame(totals_rows)
df_tipo = pd.DataFrame(tipo_rows)
df_detalle = pd.DataFrame(detalle_rows)

df_totals['fecha'] = pd.to_datetime(df_totals['fecha'])
df_tipo['fecha'] = pd.to_datetime(df_tipo['fecha'])
df_detalle['fecha'] = pd.to_datetime(df_detalle['fecha'])

df_totals = df_totals.sort_values(['cliente', 'fecha'])
df_tipo = df_tipo.sort_values(['cliente', 'fecha', 'moneda', 'tipo_activo'])
df_detalle = df_detalle.sort_values(['cliente', 'fecha', 'moneda', 'tipo_activo'])

df_totals.to_csv(os.path.join(WORK, 'df_totals.csv'), index=False)
df_tipo.to_csv(os.path.join(WORK, 'df_tipo.csv'), index=False)
df_detalle.to_csv(os.path.join(WORK, 'df_detalle.csv'), index=False)

print('totals', df_totals.shape)
print('tipo', df_tipo.shape)
print('detalle', df_detalle.shape)
print(df_totals.head(10))
print()
print('clients:', df_totals['cliente'].nunique())
print('date range:', df_totals['fecha'].min(), df_totals['fecha'].max())
