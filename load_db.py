"""
Arma la base SQLite (db.py) con todo lo que junta el pipeline:

  - reportes de cartera SBS      _work/all_carteras.json   (de batch_extract.py)
  - cuenta corriente SBS          _work/aportes_retiros.csv (de batch_cuenta_corriente.py)
  - indicadores                   _work/dolar_bna.csv, ipc_indec.csv, sp500.csv, merval.csv
  - cuentas fuera de SBS          otras_cuentas/*.csv       (Binance, Fiwind, ...; ver abajo)

Se reconstruye entera en cada corrida, en un archivo temporal que reemplaza al anterior
recien al final: si algo falla a mitad de camino, la base de la corrida anterior queda.

Formato de otras_cuentas/*.csv (una fila por activo; columnas extra se ignoran):
  obligatorias: fecha_corte, plataforma, cuenta, activo, cantidad, valor_usd
  opcionales:   tipo, moneda, precio_usd, costo_unitario_usd, costo_total_usd,
                costo_total_ars, pnl_usd, titular, propia (1/0, por defecto 1)
"""
import csv
import glob
import json
import os
import sys

import db
from config import WORK_DIR, DB_PATH, OTRAS_CUENTAS_DIR, COMITENTES_PROPIOS

OBLIGATORIAS = ('fecha_corte', 'plataforma', 'cuenta', 'activo', 'cantidad', 'valor_usd')

INDICADORES = [
    # (archivo, serie, columna fecha, columna valor)
    ('dolar_bna.csv', 'dolar_bna_venta', 'fecha', 'venta'),
    ('ipc_indec.csv', 'ipc', 'fecha_fin_mes', 'indice'),
    ('sp500.csv', 'sp500', 'fecha', 'valor'),
    ('merval.csv', 'merval', 'fecha', 'valor'),
]


def num(value):
    """Numero desde un CSV: acepta '1234.5', '1234,5' y vacio (-> None)."""
    if value is None:
        return None
    s = str(value).strip()
    if s in ('', '--', '-'):
        return None
    try:
        return float(s)
    except ValueError:
        return float(s.replace('.', '').replace(',', '.'))


def cargar_sbs(conn, path):
    if not os.path.exists(path):
        return 0
    with open(path, encoding='utf-8') as f:
        reportes = json.load(f)
    n = 0
    for r in reportes:
        if not r.get('comitente') or not r.get('fecha_resolved'):
            continue
        cuenta = db.cuenta_id(conn, 'SBS', r['comitente'], r.get('cliente_nombre'),
                              propia=r['comitente'] in COMITENTES_PROPIOS)
        general = next((t for t in r.get('totals', []) if t['scope'] == 'GENERAL'), {})
        foto = db.insert_foto(conn, cuenta, r['fecha_resolved'], r.get('file'), r.get('mep'), r.get('ccl'),
                              general.get('ars'), general.get('usd'))
        for t in r.get('records', []):
            db.insert_tenencia(conn, foto, moneda=t.get('moneda'), tipo_activo=t.get('tipo_activo'),
                               instrumento=t.get('instrumento') or '', cantidad=t.get('vn'),
                               precio=t.get('precio'), tir=t.get('tir'), valor_ars=t.get('ars'),
                               valor_usd=t.get('usd'), pct_cartera=t.get('pct'))
        n += 1
    return n


def cargar_flujos(conn, path):
    if not os.path.exists(path):
        return 0
    n = 0
    with open(path, encoding='utf-8') as f:
        for m in csv.DictReader(f):
            if not m.get('comitente'):
                continue
            cuenta = db.cuenta_id(conn, 'SBS', m['comitente'], m.get('cliente'),
                                  propia=m['comitente'] in COMITENTES_PROPIOS)
            conn.execute(
                'INSERT INTO flujos (cuenta_id, fecha_concertacion, fecha_liquidacion, disponibilidad, moneda, '
                'tipo, detalle, cantidad, precio, importe, archivo) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
                (cuenta, m.get('fecha_concertacion') or None, m.get('fecha_liquidacion') or None,
                 m.get('disponibilidad'), m.get('moneda'), m.get('tipo_movimiento'), m.get('detalle'),
                 num(m.get('valor_nominal')), num(m.get('precio')), num(m.get('importe_neto')), m.get('archivo')))
            n += 1
    return n


def cargar_indicadores(conn, work_dir):
    n = 0
    for archivo, serie, col_fecha, col_valor in INDICADORES:
        path = os.path.join(work_dir, archivo)
        if not os.path.exists(path):
            continue
        with open(path, encoding='utf-8') as f:
            for row in csv.DictReader(f):
                if row.get(col_fecha):
                    conn.execute('INSERT OR REPLACE INTO indicadores (serie, fecha, valor) VALUES (?, ?, ?)',
                                 (serie, row[col_fecha], num(row.get(col_valor))))
                    n += 1
    return n


def leer_otras_cuentas(path):
    """Filas validadas de un CSV de otra plataforma. Levanta ValueError si falta algo."""
    with open(path, encoding='utf-8-sig') as f:
        rows = list(csv.DictReader(f))
    if not rows:
        return []
    faltan = [c for c in OBLIGATORIAS if c not in rows[0]]
    if faltan:
        raise ValueError(f'{os.path.basename(path)}: faltan columnas {faltan}')
    for i, r in enumerate(rows, start=2):
        for c in OBLIGATORIAS:
            if (r.get(c) or '').strip() == '':
                raise ValueError(f'{os.path.basename(path)} fila {i}: "{c}" vacio')
    return rows


def cargar_otras_cuentas(conn, folder):
    if not os.path.isdir(folder):
        return 0, []
    n, errores = 0, []
    fotos = {}
    for path in sorted(glob.glob(os.path.join(folder, '*.csv'))):
        try:
            rows = leer_otras_cuentas(path)
        except ValueError as e:
            errores.append(str(e))
            continue
        for r in rows:
            fecha = r['fecha_corte'].strip()[:10]
            propia = (r.get('propia') or '1').strip() not in ('0', 'no', 'false')
            cuenta = db.cuenta_id(conn, r['plataforma'].strip(), r['cuenta'].strip(),
                                  (r.get('titular') or '').strip() or None, propia=propia)
            key = (cuenta, fecha)
            if key not in fotos:
                fotos[key] = db.insert_foto(conn, cuenta, fecha, os.path.basename(path))
            cantidad = num(r['cantidad'])
            costo_usd = num(r.get('costo_total_usd'))
            if costo_usd is None and num(r.get('costo_unitario_usd')) is not None and cantidad is not None:
                costo_usd = num(r['costo_unitario_usd']) * cantidad
            db.insert_tenencia(conn, fotos[key], moneda=(r.get('moneda') or '').strip() or None,
                               tipo_activo=(r.get('tipo') or '').strip() or None,
                               instrumento=r['activo'].strip(), cantidad=cantidad,
                               precio=num(r.get('precio_usd')), valor_usd=num(r['valor_usd']),
                               costo_usd=costo_usd, costo_ars=num(r.get('costo_total_ars')),
                               pnl_usd=num(r.get('pnl_usd')))
            n += 1
    # total y % de cartera de cada foto, a partir de sus tenencias
    for foto in set(fotos.values()):
        total = conn.execute('SELECT SUM(valor_usd) FROM tenencias WHERE foto_id = ?', (foto,)).fetchone()[0]
        conn.execute('UPDATE fotos SET total_usd = ? WHERE id = ?', (total, foto))
        if total:
            conn.execute('UPDATE tenencias SET pct_cartera = ROUND(valor_usd * 100.0 / ?, 4) WHERE foto_id = ?',
                         (total, foto))
    return n, errores


def build(db_path=DB_PATH, work_dir=WORK_DIR, otras_dir=OTRAS_CUENTAS_DIR):
    tmp = db_path + '.tmp'
    conn = db.create(tmp)
    try:
        resumen = {
            'reportes_sbs': cargar_sbs(conn, os.path.join(work_dir, 'all_carteras.json')),
            'movimientos': cargar_flujos(conn, os.path.join(work_dir, 'aportes_retiros.csv')),
            'indicadores': cargar_indicadores(conn, work_dir),
        }
        resumen['activos_otras_cuentas'], errores = cargar_otras_cuentas(conn, otras_dir)
        conn.commit()
    finally:
        conn.close()
    os.replace(tmp, db_path)
    return resumen, errores


def main():
    resumen, errores = build()
    print(f'base actualizada: {DB_PATH}')
    for k, v in resumen.items():
        print(f'  {k}: {v}')
    for e in errores:
        print('  ERROR:', e)
    sys.exit(1 if errores else 0)


if __name__ == '__main__':
    main()
