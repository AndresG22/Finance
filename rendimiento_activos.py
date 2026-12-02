"""
Rendimiento de cada activo de cada cuenta: cual subio y cual no.

Para cada instrumento se arma el precio por unidad en cada reporte (valor / cantidad),
en USD y en pesos, y se encadena entre reportes consecutivos en los que la cuenta lo tenia.
Asi las compras y ventas no se confunden con suba o baja de precio:

  var. precio  = producto de (precio_t / precio_t-1) - 1, solo tramos en que estuvo en cartera
  resultado    = suma de cantidad_t-1 * (precio_t - precio_t-1), en USD y en pesos
  ultimo mes   = lo mismo, solo con los tramos de los ultimos 30 dias de la cuenta

Un activo que ya no esta en la cartera queda en su propia linea con lo que rindio mientras
estuvo, hasta el ultimo reporte en que aparecio. Lo que se movio entre ese reporte y la venta
no se ve, porque el reporte semanal no dice a que precio se vendio.

Las cuentas con un solo reporte (Binance, Fiwind) no tienen historia: si la plataforma
informa el costo, el rendimiento sale contra el costo (valor / costo - 1).

Si la cantidad se multiplica (o divide) y el precio se mueve en la proporcion inversa
(split de acciones, cambio de unidad), ese tramo usa la variacion del valor total.
En SBS el valor en USD se recalcula como valor en pesos / MEP del reporte, porque el
reporte redondea los USD y en posiciones chicas eso mete ruido.

Limites: los cupones y amortizaciones de bonos bajan el precio y se ven como baja (la renta
cobrada no se suma); si un instrumento cambia de nombre entre reportes se ve como dos.

Escribe _work/rendimiento_activos.csv. build_workbook.py y panel_propio.py lo muestran.
"""
import csv
import datetime as dt
import os
import re
import sqlite3
import sys

from config import DB_PATH, WORK_DIR

OUT_CSV = os.path.join(WORK_DIR, 'rendimiento_activos.csv')
DIAS_ULTIMO_MES = 30
# SBS informa los USD redondeados a la unidad: por debajo de esto el redondeo mete mas
# ruido que la variacion real, y para posiciones en USD no hay otro dato para corregirlo.
USD_MINIMO_PRECISO = 20

COLUMNS = ['plataforma', 'cuenta', 'titular', 'propia', 'instrumento', 'tipo_activo', 'en_cartera',
           'desde', 'hasta', 'reportes', 'cantidad', 'valor_usd', 'precio_ini_usd', 'precio_fin_usd',
           'var_precio_usd', 'var_precio_ars', 'var_ultimo_mes_usd', 'resultado_usd', 'base',
           'valor_ars', 'var_ultimo_mes_ars', 'resultado_ars']


def _precio(valor, cantidad):
    if not valor or valor <= 0 or not cantidad or cantidad <= 0:
        return None
    return valor / cantidad


_CODIGO = re.compile(r'^\s*\d+\s*/\s*')


def normalizar(instrumento):
    """Saca el codigo de especie del principio ('710 / Y.P.F ...' -> 'Y.P.F ...'): SBS a veces lo pone y a veces no."""
    return _CODIGO.sub('', instrumento or '').strip()


SALTO = 1.8  # en una semana el precio por unidad no se multiplica ni divide por esto salvo cambio de ratio


def es_split(qa, qb, pa, pb):
    r = qb / qa
    return (r >= SALTO or r <= 1 / SALTO) and abs(r * pb / pa - 1) < 0.15


def tramos_por_valor(pares):
    """
    Indices de tramos que se miden por valor total y no por precio: splits y cambios de ratio
    (ej. CEDEARs). A veces el reporte cambia el precio una semana y la cantidad la siguiente
    (o al reves): si un salto de precio sin cambio de cantidad se compensa con un cambio de
    cantidad en el tramo de al lado, se miden los dos por valor.
    pares: [(qa, qb, pa, pb)]
    """
    marcados = set()
    for i, (qa, qb, pa, pb) in enumerate(pares):
        if es_split(qa, qb, pa, pb):
            marcados.add(i)
            continue
        f = pb / pa
        if qa == qb and (f >= SALTO or f <= 1 / SALTO):
            for j in (i - 1, i + 1):
                if 0 <= j < len(pares):
                    qa2, qb2 = pares[j][0], pares[j][1]
                    if qa2 and abs((qb2 / qa2) * f - 1) < 0.15:
                        marcados.update({i, j})
    return marcados


def serie_activo(fechas_cuenta, puntos, imprecisos=None):
    """
    fechas_cuenta: fechas de todos los reportes de la cuenta, ordenadas.
    puntos: {fecha: (cantidad, valor_usd, valor_ars)} del instrumento.
    imprecisos: fechas en que el valor en USD es demasiado chico para medir (solo se informa la variacion en pesos).
    Devuelve las metricas encadenando solo reportes consecutivos de la cuenta en los que estaba.
    """
    tenidas = [f for f in fechas_cuenta if f in puntos and _precio(puntos[f][1], puntos[f][0]) is not None]
    if not tenidas:
        return None
    ultimo_cuenta = fechas_cuenta[-1]
    corte_mes = ultimo_cuenta - dt.timedelta(days=DIAS_ULTIMO_MES)
    idx = {f: i for i, f in enumerate(fechas_cuenta)}
    f_usd = f_ars = f_mes = f_mes_ars = 1.0
    resultado = resultado_ars = 0.0
    tramos = tramos_ars = tramos_mes = tramos_mes_ars = 0
    # salio de la cartera en el medio: ese hueco no cuenta
    pares = [(a, b) for a, b in zip(tenidas, tenidas[1:]) if idx[b] == idx[a] + 1]
    por_valor = tramos_por_valor([(puntos[a][0], puntos[b][0], _precio(puntos[a][1], puntos[a][0]),
                                   _precio(puntos[b][1], puntos[b][0])) for a, b in pares])
    for k, (a, b) in enumerate(pares):
        qa, ua, ra = puntos[a]
        qb, ub, rb = puntos[b]
        pa, pb = _precio(ua, qa), _precio(ub, qb)
        split = k in por_valor
        factor = ub / ua if split else pb / pa
        f_usd *= factor
        resultado += (ub - ua) if split else qa * (pb - pa)
        tramos += 1
        if b > corte_mes:
            f_mes *= factor
            tramos_mes += 1
        ra_p, rb_p = _precio(ra, qa), _precio(rb, qb)
        if ra_p and rb_p:
            factor_ars = (rb / ra) if split else rb_p / ra_p
            f_ars *= factor_ars
            resultado_ars += (rb - ra) if split else qa * (rb_p - ra_p)
            tramos_ars += 1
            if b > corte_mes:
                f_mes_ars *= factor_ars
                tramos_mes_ars += 1
    q_fin, v_fin, r_fin = puntos[tenidas[-1]]
    if imprecisos and any(f in imprecisos for f in tenidas):
        f_usd, resultado, tramos_mes_usd = 1.0, None, 0
    else:
        tramos_mes_usd = tramos_mes
    return {
        'desde': tenidas[0], 'hasta': tenidas[-1], 'reportes': len(tenidas),
        'en_cartera': tenidas[-1] == ultimo_cuenta,
        'cantidad': q_fin if tenidas[-1] == ultimo_cuenta else 0,
        'valor_usd': v_fin if tenidas[-1] == ultimo_cuenta else 0,
        'valor_ars': (r_fin or None) if tenidas[-1] == ultimo_cuenta else 0,
        'precio_ini_usd': _precio(puntos[tenidas[0]][1], puntos[tenidas[0]][0]),
        'precio_fin_usd': _precio(v_fin, q_fin),
        'var_precio_usd': f_usd - 1 if tramos and resultado is not None else None,
        'var_precio_ars': f_ars - 1 if tramos_ars else None,
        'var_ultimo_mes_usd': f_mes - 1 if tramos_mes_usd else None,
        'resultado_usd': resultado if tramos else None,
        'var_ultimo_mes_ars': f_mes_ars - 1 if tramos_mes_ars else None,
        'resultado_ars': resultado_ars if tramos_ars else None,
        'base': 'historia' if tramos else None,
    }


def calcular(db_path=DB_PATH):
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    filas = []
    for c in conn.execute('SELECT * FROM cuentas ORDER BY propia DESC, plataforma, titular, cuenta').fetchall():
        fotos = conn.execute('SELECT id, fecha, mep FROM fotos WHERE cuenta_id = ? ORDER BY fecha',
                             (c['id'],)).fetchall()
        if not fotos:
            continue
        fechas = [dt.date.fromisoformat(f['fecha'][:10]) for f in fotos]
        series, tipos, costos, imprecisos = {}, {}, {}, {}
        for f, fecha in zip(fotos, fechas):
            for t in conn.execute('SELECT * FROM tenencias WHERE foto_id = ?', (f['id'],)):
                nombre = normalizar(t['instrumento'])
                usd = t['valor_usd']
                en_pesos = (t['moneda'] or '').upper() in ('PESOS', 'ARS')
                if en_pesos and f['mep'] and t['valor_ars'] is not None:
                    usd = t['valor_ars'] / f['mep']
                elif c['plataforma'] == 'SBS' and (usd or 0) < USD_MINIMO_PRECISO:
                    imprecisos.setdefault(normalizar(t['instrumento']), set()).add(fecha)
                q0, u0, r0 = series.setdefault(nombre, {}).get(fecha, (0, 0, 0))
                series[nombre][fecha] = (q0 + (t['cantidad'] or 0), u0 + (usd or 0), r0 + (t['valor_ars'] or 0))
                tipos[nombre] = t['tipo_activo']
                if fecha == fechas[-1]:
                    costos[nombre] = (t['costo_usd'], t['pnl_usd'])
        for nombre, puntos in series.items():
            m = serie_activo(fechas, puntos, imprecisos.get(nombre))
            if m is None:
                continue
            costo, pnl = costos.get(nombre, (None, None))
            if m['base'] is None and m['en_cartera'] and costo:
                # sin historia: contra el costo que informa la plataforma
                m['var_precio_usd'] = m['valor_usd'] / costo - 1
                m['resultado_usd'] = pnl if pnl is not None else m['valor_usd'] - costo
                m['base'] = 'costo'
            if m['base'] is None and not m['en_cartera']:
                continue  # aparecio en un solo reporte y ya no esta: no hay nada que medir
            m.update({'plataforma': c['plataforma'], 'cuenta': c['cuenta'], 'titular': c['titular'],
                      'propia': c['propia'], 'instrumento': nombre, 'tipo_activo': tipos[nombre]})
            filas.append(m)
    conn.close()
    return filas


def leer(path=OUT_CSV):
    """Filas del CSV con numeros y fechas convertidos (para los que arman los Excel)."""
    if not os.path.exists(path):
        return []
    out = []
    with open(path, encoding='utf-8') as f:
        for r in csv.DictReader(f):
            for k in ('cantidad', 'valor_usd', 'precio_ini_usd', 'precio_fin_usd', 'var_precio_usd',
                      'var_precio_ars', 'var_ultimo_mes_usd', 'resultado_usd',
                      'valor_ars', 'var_ultimo_mes_ars', 'resultado_ars'):
                v = r.get(k)  # un CSV de una version anterior no trae las columnas en pesos
                r[k] = float(v) if v not in ('', None) else None
            for k in ('desde', 'hasta'):
                r[k] = dt.date.fromisoformat(r[k])
            r['reportes'] = int(r['reportes'])
            r['propia'] = int(r['propia'])
            r['en_cartera'] = r['en_cartera'] == 'True'
            out.append(r)
    return out


def main():
    if os.path.exists(OUT_CSV):
        os.remove(OUT_CSV)
    filas = calcular()
    with open(OUT_CSV, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        w.writerows(filas)
    print(f'{OUT_CSV}: {len(filas)} activos')


if __name__ == '__main__':
    sys.exit(main())


# ---------------------------------------------------------------------------
# Hoja de Excel (la usan build_workbook.py para clientes y panel_propio.py para lo propio)
# ---------------------------------------------------------------------------
def escribir_hoja(wb, nombre, filas, titulo, index=None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    font = 'Arial'
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    sube = PatternFill('solid', fgColor='E2EFDA')
    baja = PatternFill('solid', fgColor='F8CBAD')
    normal = Font(name=font, size=10)
    gris = Font(name=font, size=10, color='8C8C8C')
    pct = '+0.0%;-0.0%;0.0%'
    usd = '#,##0 "USD";-#,##0 "USD";0 "USD"'
    ars = '#,##0 "ARS";-#,##0 "ARS";0 "ARS"'

    ws = wb.create_sheet(nombre, index) if index is not None else wb.create_sheet(nombre)
    ws['A1'] = titulo
    ws['A1'].font = Font(name=font, bold=True, size=14, color='1F4E78')
    ws['A2'] = ('Variacion del precio de cada activo mientras estuvo en la cartera (no cuenta compras ni ventas), '
                'en dolares y en pesos. Verde subio, rojo bajo. Ver notas al pie.')
    ws['A2'].font = Font(name=font, italic=True, size=9, color='666666')
    cols = [('Cuenta', 40), ('Activo', 48), ('Tipo', 18), ('En cartera', 9), ('Desde', 11), ('Hasta', 11),
            ('Valor actual USD', 13), ('Valor actual ARS', 15), ('Var. precio USD', 11), ('Var. precio ARS', 11),
            ('Ultimo mes USD', 11), ('Ultimo mes ARS', 11), ('Resultado USD', 13), ('Resultado ARS', 15),
            ('Base', 9)]
    hdr = 4
    for i, (label, width) in enumerate(cols, start=1):
        c = ws.cell(row=hdr, column=i, value=label)
        c.font = Font(name=font, bold=True, color='FFFFFF', size=10)
        c.fill = PatternFill('solid', fgColor='1F4E78')
        c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = ws.cell(row=hdr + 1, column=3)

    orden = sorted(filas, key=lambda r: (-r['propia'], r['plataforma'], r['titular'] or '', r['cuenta'],
                                         not r['en_cartera'],
                                         -(r['var_precio_usd'] if r['var_precio_usd'] is not None else -9)))
    r = hdr
    for f in orden:
        r += 1
        cuenta = (f"{f['titular']} ({f['cuenta']})" if f['plataforma'] == 'SBS'
                  else f"{f['plataforma']} - {f['cuenta']}")
        vals = [(cuenta, None), (f['instrumento'], None), (f['tipo_activo'], None),
                ('Si' if f['en_cartera'] else 'No', None), (f['desde'], 'dd/mm/yyyy'), (f['hasta'], 'dd/mm/yyyy'),
                (f['valor_usd'] if f['en_cartera'] else None, usd),
                (f['valor_ars'] if f['en_cartera'] else None, ars), (f['var_precio_usd'], pct),
                (f['var_precio_ars'], pct), (f['var_ultimo_mes_usd'], pct), (f['var_ultimo_mes_ars'], pct),
                (f['resultado_usd'], usd), (f['resultado_ars'], ars), (f['base'], None)]
        for i, (v, fmt) in enumerate(vals, start=1):
            c = ws.cell(row=r, column=i, value=v)
            c.font = normal if f['en_cartera'] else gris
            c.border = border
            if fmt:
                c.number_format = fmt
        for col in range(9, 15):
            v = ws.cell(row=r, column=col).value
            if isinstance(v, (int, float)) and abs(v) > 1e-9:
                ws.cell(row=r, column=col).fill = sube if v > 0 else baja
    ws.auto_filter.ref = f'A{hdr}:{get_column_letter(len(cols))}{max(r, hdr)}'
    notas = [
        '- Var. precio: precio por unidad (valor / cantidad) encadenado entre reportes seguidos en que estaba en la cartera.',
        '- Resultado: lo que gano o perdio por precio la cantidad que habia en cada tramo, en USD y en pesos. No incluye compras ni ventas.',
        '- USD vs. pesos: la diferencia entre las dos columnas es lo que se movio el dolar MEP en ese periodo.',
        '- Ultimo mes: solo los tramos de los ultimos 30 dias de la cuenta.',
        '- En gris: activos que ya no estan. Su linea muestra lo que rindieron mientras estuvieron, hasta el ultimo reporte'
        ' en que aparecen ("Hasta"); lo que se movio entre ese reporte y la venta no se ve.',
        '- Base "costo": cuentas con una sola foto (Binance, Fiwind); el rendimiento es contra el costo que informa la plataforma.',
        '- Los cupones y amortizaciones bajan el precio de los bonos y aparecen como baja: la renta cobrada no se suma aca.',
    ]
    for k, line in enumerate(notas):
        ws.cell(row=r + 2 + k, column=1, value=line).font = Font(name=font, italic=True, size=9, color='666666')
    ws.sheet_view.showGridLines = False
    return ws
