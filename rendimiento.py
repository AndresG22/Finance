"""
Metricas de rendimiento y riesgo por cuenta, a partir de la base SQLite (load_db.py).
Escribe _work/rendimiento.csv, que build_workbook.py vuelca en la hoja "Rendimiento".

Se mide dos veces, en USD y en pesos, cada una con el total que informa el reporte en esa
moneda (SBS pasa de una a otra con el MEP/CCL del dia):
  - En USD, los aportes y retiros en pesos se pasan a USD con el Dolar BNA venta del dia
    del movimiento, igual que en la hoja Comparativa.
  - En pesos, los aportes y retiros en pesos van tal cual y los en USD se pasan a pesos con
    el MEP del reporte de esa fecha o el anterior (Dolar BNA si no hay reporte antes).
La diferencia entre las dos mediciones es, basicamente, lo que se movio el MEP.

Metricas (una fila por cuenta con al menos dos fotos):
  - Simple ajustado: (valor final - aportes netos) / valor inicial - 1. Es el metodo que
    ya usaba el Consolidado; se audita celda por celda.
  - TWR (Dietz modificado encadenado): rendimiento de la gestion, sin el efecto de cuando
    entra o sale plata. Cada tramo entre dos reportes usa Dietz modificado, y los tramos
    se encadenan.
  - XIRR: tasa anual del cliente, que si depende de cuando aporto o retiro.
  - Volatilidad anualizada de los rendimientos de cada tramo, caida maxima (drawdown)
    sobre el indice TWR, y rendimiento/riesgo (TWR anualizado / volatilidad).
  - Benchmarks en el mismo periodo: dolar BNA, IPC, Merval en USD oficial y S&P 500.
  - En pesos: simple ajustado, TWR, XIRR, el TWR en pesos descontada la inflacion (real vs
    IPC), y como referencia el MEP de los reportes y el Merval en pesos.
"""
import bisect
import csv
import datetime as dt
import math
import os
import sqlite3
import sys

from config import DB_PATH, WORK_DIR

OUT_CSV = os.path.join(WORK_DIR, 'rendimiento.csv')
MIN_DIAS_ANUALIZAR = 365  # con menos de un ano, anualizar exagera: se deja en blanco

COLUMNS = ['plataforma', 'cuenta', 'titular', 'propia', 'desde', 'hasta', 'dias', 'fotos',
           'valor_inicial_usd', 'valor_final_usd', 'aportes_netos_usd', 'resultado_usd',
           'rend_simple', 'twr', 'twr_anual', 'xirr', 'volatilidad_anual', 'max_drawdown',
           'rend_riesgo', 'dolar_bna', 'ipc', 'merval_usd', 'sp500', 'flujos_sin_cotizacion',
           'valor_inicial_ars', 'valor_final_ars', 'aportes_netos_ars', 'resultado_ars',
           'rend_simple_ars', 'twr_ars', 'twr_anual_ars', 'xirr_ars', 'real_ipc', 'dolar_mep', 'merval_ars']


def d(s):
    return dt.date.fromisoformat(str(s)[:10])


# ---------------------------------------------------------------------------
# Calculos puros (sin base de datos), para poder testearlos solos
# ---------------------------------------------------------------------------

def modified_dietz(v0, v1, flows, t0, t1):
    """Rendimiento de un tramo [t0, t1] con flujos [(fecha, monto)], monto > 0 = aporte.
    Cada flujo pesa por la fraccion del tramo que estuvo invertido."""
    dias = (t1 - t0).days
    if dias <= 0:
        raise ValueError('tramo sin dias')
    f_total = sum(m for _, m in flows)
    f_pond = sum(m * (t1 - f).days / dias for f, m in flows)
    base = v0 + f_pond
    if base <= 0:
        return None
    return (v1 - v0 - f_total) / base


def twr(fotos, flows):
    """fotos: [(fecha, valor)] ordenadas. flows: [(fecha, monto)].
    Devuelve (lista de rendimientos por tramo, rendimiento total encadenado)."""
    tramos = []
    for (t0, v0), (t1, v1) in zip(fotos, fotos[1:]):
        fl = [(f, m) for f, m in flows if t0 < f <= t1]
        r = modified_dietz(v0, v1, fl, t0, t1)
        if r is None:
            return tramos, None
        tramos.append(r)
    total = 1.0
    for r in tramos:
        total *= 1 + r
    return tramos, total - 1


def xirr(cashflows, lo=-0.9999, hi=100.0, tol=1e-10):
    """Tasa anual que hace VAN = 0. cashflows: [(fecha, monto)] desde el punto de vista del
    inversor (lo que pone es negativo, lo que recibe o tiene al final es positivo).
    Biseccion: lenta pero no diverge. None si no hay cambio de signo."""
    if not cashflows:
        return None
    t0 = min(f for f, _ in cashflows)

    def npv(rate):
        return sum(m / (1 + rate) ** ((f - t0).days / 365.0) for f, m in cashflows)

    f_lo, f_hi = npv(lo), npv(hi)
    if f_lo * f_hi > 0:
        return None
    for _ in range(300):
        mid = (lo + hi) / 2
        f_mid = npv(mid)
        if abs(f_mid) < tol:
            break
        if f_lo * f_mid < 0:
            hi, f_hi = mid, f_mid
        else:
            lo, f_lo = mid, f_mid
    return (lo + hi) / 2


def max_drawdown(rendimientos):
    """Peor caida desde un maximo, sobre el indice armado con los rendimientos de cada tramo."""
    idx, pico, peor = 1.0, 1.0, 0.0
    for r in rendimientos:
        idx *= 1 + r
        pico = max(pico, idx)
        peor = min(peor, idx / pico - 1)
    return peor


def volatilidad_anual(rendimientos, dias_por_tramo):
    if len(rendimientos) < 2 or dias_por_tramo <= 0:
        return None
    media = sum(rendimientos) / len(rendimientos)
    var = sum((r - media) ** 2 for r in rendimientos) / (len(rendimientos) - 1)
    return math.sqrt(var) * math.sqrt(365.0 / dias_por_tramo)


def anualizar(r, dias):
    if r is None or dias < MIN_DIAS_ANUALIZAR or r <= -1:
        return None
    return (1 + r) ** (365.0 / dias) - 1


class Serie:
    """Serie de indicador con busqueda 'ultimo valor conocido a esa fecha'."""

    def __init__(self, puntos):
        puntos = sorted((d(f), v) for f, v in puntos if v is not None)
        self.fechas = [f for f, _ in puntos]
        self.valores = [v for _, v in puntos]

    def en(self, fecha):
        i = bisect.bisect_right(self.fechas, fecha) - 1
        return self.valores[i] if i >= 0 else None

    def variacion(self, desde, hasta):
        a, b = self.en(desde), self.en(hasta)
        return b / a - 1 if a and b is not None else None


# ---------------------------------------------------------------------------
# Lectura de la base y armado de la tabla
# ---------------------------------------------------------------------------

def series(conn):
    out = {}
    for serie in ('dolar_bna_venta', 'ipc', 'merval', 'sp500'):
        out[serie] = Serie(conn.execute('SELECT fecha, valor FROM indicadores WHERE serie = ?', (serie,)).fetchall())
    return out


def flujos_usd(conn, cuenta_id, dolar, desde=None):
    """Aportes (+) y retiros (-) disponibles de la cuenta, en USD. Devuelve tambien cuantos
    no se pudieron convertir por falta de cotizacion. Los flujos hasta `desde` (primer reporte)
    se ignoran: ya estan dentro del valor inicial y no entran en ningun calculo."""
    out, sin_cot = [], 0
    rows = conn.execute(
        "SELECT fecha_concertacion, moneda, importe FROM flujos WHERE cuenta_id = ? "
        "AND tipo IN ('aporte', 'retiro') AND disponibilidad = 'Disponible' AND importe IS NOT NULL "
        "AND fecha_concertacion IS NOT NULL", (cuenta_id,)).fetchall()
    for fecha, moneda, importe in rows:
        f = d(fecha)
        if desde is not None and f <= desde:
            continue
        if moneda == 'USD':
            out.append((f, importe))
            continue
        cot = dolar.en(f)
        if not cot:
            sin_cot += 1
            continue
        out.append((f, importe / cot))
    return sorted(out), sin_cot


def flujos_ars(conn, cuenta_id, mep, dolar, desde=None):
    """Aportes (+) y retiros (-) de la cuenta, en pesos. Los en USD se pasan con el MEP del
    reporte de esa fecha o el anterior; si no hay, con el Dolar BNA. Igual que flujos_usd,
    ignora los flujos hasta `desde`."""
    out, sin_cot = [], 0
    rows = conn.execute(
        "SELECT fecha_concertacion, moneda, importe FROM flujos WHERE cuenta_id = ? "
        "AND tipo IN ('aporte', 'retiro') AND disponibilidad = 'Disponible' AND importe IS NOT NULL "
        "AND fecha_concertacion IS NOT NULL", (cuenta_id,)).fetchall()
    for fecha, moneda, importe in rows:
        f = d(fecha)
        if desde is not None and f <= desde:
            continue
        if moneda != 'USD':
            out.append((f, importe))
            continue
        cot = mep.en(f) or dolar.en(f)
        if not cot:
            sin_cot += 1
            continue
        out.append((f, importe * cot))
    return sorted(out), sin_cot


def metricas_ars(fotos, flows, s):
    """Lo mismo que metricas_cuenta pero en pesos. fotos: [(fecha, valor_ars, mep)]; flows: [(fecha, ars)].
    Devuelve {} si falta el total en pesos de algun reporte."""
    if len(fotos) < 2 or any(v is None for _, v, _ in fotos) or fotos[0][1] <= 0:
        return {}
    t0, v0, mep0 = fotos[0]
    t1, v1, mep1 = fotos[-1]
    en_periodo = [(f, m) for f, m in flows if t0 < f <= t1]
    neto = sum(m for _, m in en_periodo)
    _, r_twr = twr([(f, v) for f, v, _ in fotos], en_periodo)
    ipc = s['ipc'].variacion(t0, t1)
    return {
        'valor_inicial_ars': v0, 'valor_final_ars': v1, 'aportes_netos_ars': neto,
        'resultado_ars': v1 - v0 - neto, 'rend_simple_ars': (v1 - neto) / v0 - 1,
        'twr_ars': r_twr, 'twr_anual_ars': anualizar(r_twr, (t1 - t0).days),
        'xirr_ars': xirr([(t0, -v0)] + [(f, -m) for f, m in en_periodo] + [(t1, v1)]),
        'real_ipc': (1 + r_twr) / (1 + ipc) - 1 if r_twr is not None and ipc is not None else None,
        'dolar_mep': mep1 / mep0 - 1 if mep0 and mep1 else None,
        'merval_ars': s['merval'].variacion(t0, t1),
    }


def metricas_cuenta(fotos, flows, s):
    """fotos: [(fecha, valor_usd)] ordenadas, al menos dos. flows: [(fecha, usd)]."""
    t0, v0 = fotos[0]
    t1, v1 = fotos[-1]
    dias = (t1 - t0).days
    en_periodo = [(f, m) for f, m in flows if t0 < f <= t1]
    neto = sum(m for _, m in en_periodo)
    tramos, r_twr = twr(fotos, en_periodo)
    r_xirr = xirr([(t0, -v0)] + [(f, -m) for f, m in en_periodo] + [(t1, v1)])
    vol = volatilidad_anual(tramos, dias / max(len(tramos), 1))
    twr_a = anualizar(r_twr, dias)
    dolar = s['dolar_bna_venta']
    merval_usd = None
    m0, m1, d0, d1 = s['merval'].en(t0), s['merval'].en(t1), dolar.en(t0), dolar.en(t1)
    if m0 and m1 and d0 and d1:
        merval_usd = (m1 / d1) / (m0 / d0) - 1
    return {
        'desde': t0.isoformat(), 'hasta': t1.isoformat(), 'dias': dias, 'fotos': len(fotos),
        'valor_inicial_usd': v0, 'valor_final_usd': v1, 'aportes_netos_usd': neto,
        'resultado_usd': v1 - v0 - neto,
        'rend_simple': (v1 - neto) / v0 - 1 if v0 else None,
        'twr': r_twr, 'twr_anual': twr_a, 'xirr': r_xirr,
        'volatilidad_anual': vol, 'max_drawdown': max_drawdown(tramos) if tramos else None,
        'rend_riesgo': twr_a / vol if twr_a is not None and vol else None,
        'dolar_bna': dolar.variacion(t0, t1), 'ipc': s['ipc'].variacion(t0, t1),
        'merval_usd': merval_usd, 'sp500': s['sp500'].variacion(t0, t1),
    }


def calcular(db_path=DB_PATH):
    conn = sqlite3.connect(db_path)
    s = series(conn)
    # el MEP es el mismo para todas las cuentas en un mismo reporte
    mep = Serie(conn.execute('SELECT fecha, MAX(mep) FROM fotos WHERE mep > 0 GROUP BY fecha').fetchall())
    filas = []
    for cid, plataforma, cuenta, titular, propia in conn.execute(
            'SELECT id, plataforma, cuenta, titular, propia FROM cuentas ORDER BY propia DESC, titular, cuenta').fetchall():
        rows = conn.execute(
            'SELECT fecha, total_usd, total_ars, mep FROM fotos WHERE cuenta_id = ? AND total_usd IS NOT NULL '
            'ORDER BY fecha', (cid,)).fetchall()
        fotos = [(d(f), v) for f, v, _, _ in rows]
        if len(fotos) < 2 or fotos[0][1] <= 0:
            continue
        flows, sin_cot = flujos_usd(conn, cid, s['dolar_bna_venta'], fotos[0][0])
        flows_ars, sin_cot_ars = flujos_ars(conn, cid, mep, s['dolar_bna_venta'], fotos[0][0])
        fila = {'plataforma': plataforma, 'cuenta': cuenta, 'titular': titular, 'propia': propia,
                'flujos_sin_cotizacion': sin_cot + sin_cot_ars}
        fila.update(metricas_cuenta(fotos, flows, s))
        fila.update(metricas_ars([(d(f), a, m) for f, _, a, m in rows], flows_ars, s))
        filas.append(fila)
    conn.close()
    return filas


def main():
    # Sin CSV no hay hoja: mejor eso que mostrar las metricas de una corrida vieja si esta falla.
    if os.path.exists(OUT_CSV):
        os.remove(OUT_CSV)
    filas = calcular()
    with open(OUT_CSV, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        w.writerows(filas)
    print(f'{OUT_CSV}: {len(filas)} cuentas con al menos dos reportes')
    sin_cot = sum(f['flujos_sin_cotizacion'] for f in filas)
    if sin_cot:
        print(f'  AVISO: {sin_cot} aporte(s)/retiro(s) sin cotizacion para convertir de moneda (quedaron afuera)')


if __name__ == '__main__':
    sys.exit(main())
