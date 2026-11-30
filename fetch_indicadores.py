"""
Descarga la base de indicadores comparables (dolar oficial BNA, IPC INDEC, Merval, S&P 500).

Fuentes (documentadas tambien en la hoja "Fuentes" del Excel final):

1) Dolar oficial Banco Nacion, Billetes - Venta.
   Fuente: Banco de la Nacion Argentina, buscador de cotizaciones historicas.
   https://bna.com.ar/Cotizador/HistoricoPrincipales?id=billetes
   Descarga real via endpoint DescargarPorFecha (mismo formulario "Descarga por rango de fechas").
   Serie oficial primaria (la publica el propio banco).

2) IPC Nacional, Nivel General.
   Fuente: INDEC, serie historica de aperturas por division COICOP.
   https://www.indec.gob.ar/ftp/cuadros/economia/serie_ipc_divisiones.csv
   Serie oficial primaria (INDEC es el organismo que calcula el IPC). Base dic-2016=100.
   Frecuencia mensual.

3) S&P 500.
   Fuente: FRED (Federal Reserve Bank of St. Louis), serie SP500.
   https://fred.stlouisfed.org/series/SP500
   FRED redistribuye el dato de S&P Dow Jones Indices; es la via gratuita mas confiable
   sin necesidad de licencia. Frecuencia diaria (dias habiles NYSE).

4) S&P Merval.
   Fuente primaria: BYMA (administra el indice), pero no ofrece descarga historica
   gratuita simple (solo un widget de TradingView en su web).
   Fuente utilizada: Yahoo Finance, ticker ^MERV (espejo del dato de BYMA/Buenos Aires
   Exchange - verificado 2026-08-24 que el valor en tiempo real coincide exactamente con
   el publicado por BYMA). Se documenta explicitamente como espejo, no fuente primaria.
   Frecuencia diaria (dias habiles ByMA).

Uso: python3 fetch_indicadores.py [fecha_desde AAAA-MM-DD]
Escribe en _work/: dolar_bna.csv, ipc_indec.csv, sp500.csv, merval.csv, fuentes.json
"""
import csv
import datetime as dt
import io
import json
import os
import sys

import requests

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(SCRIPTS_DIR, '_work')
os.makedirs(WORK, exist_ok=True)

FECHA_DESDE = sys.argv[1] if len(sys.argv) > 1 else '2025-06-01'
FECHA_HASTA = dt.date.today().isoformat()
HEADERS = {'User-Agent': 'Mozilla/5.0 (compatible; sbs-carteras-pipeline/1.0)'}

FUENTES = {
    "dolar_bna": {
        "descripcion": "Dolar oficial Banco Nacion - Billetes - Venta",
        "fuente": "Banco de la Nacion Argentina",
        "url": "https://bna.com.ar/Cotizador/HistoricoPrincipales?id=billetes",
        "tipo": "primaria",
        "frecuencia": "diaria (dias habiles bancarios)",
    },
    "ipc_indec": {
        "descripcion": "IPC Nacional, Nivel General (base dic-2016=100)",
        "fuente": "INDEC - Instituto Nacional de Estadistica y Censos",
        "url": "https://www.indec.gob.ar/ftp/cuadros/economia/serie_ipc_divisiones.csv",
        "tipo": "primaria",
        "frecuencia": "mensual",
    },
    "sp500": {
        "descripcion": "S&P 500",
        "fuente": "FRED (Federal Reserve Bank of St. Louis), serie SP500, redistribuye datos de S&P Dow Jones Indices",
        "url": "https://fred.stlouisfed.org/series/SP500",
        "tipo": "primaria (redistribucion oficial)",
        "frecuencia": "diaria (dias habiles NYSE)",
    },
    "merval": {
        "descripcion": "S&P Merval",
        "fuente": "Yahoo Finance, ticker ^MERV. Espejo del dato oficial de BYMA (Bolsas y "
                   "Mercados Argentinos, administrador del indice); BYMA no ofrece descarga "
                   "historica gratuita. Verificado 2026-08-24: el valor en tiempo real de "
                   "Yahoo Finance coincidio exactamente con el publicado en open.bymadata.com.ar.",
        "url": "https://query1.finance.yahoo.com/v8/finance/chart/%5EMERV",
        "tipo": "espejo verificado (no primaria)",
        "frecuencia": "diaria (dias habiles BYMA)",
    },
}


USED_SOURCE = {}  # serie -> clave alternativa de FUENTES si hubo que usar un respaldo

# Fuente de respaldo del S&P 500 cuando FRED esta caida (en mantenimiento el 2026-10-21 -
# devolvia una pagina HTML con status 200, no un error). Mismo indice, via Yahoo Finance ^GSPC.
FUENTE_SP500_RESPALDO = {
    "descripcion": "S&P 500",
    "fuente": "Yahoo Finance, ticker ^GSPC (respaldo usado porque FRED no respondio). Mismo indice "
              "S&P 500 (cierre); se verifico contra los valores de FRED en fechas de referencia.",
    "url": "https://query1.finance.yahoo.com/v8/finance/chart/%5EGSPC",
    "tipo": "espejo verificado (no primaria) - RESPALDO ACTIVO",
    "frecuencia": "diaria (dias habiles NYSE)",
}


def count_rows(path):
    try:
        with open(path, encoding='utf-8') as f:
            return max(sum(1 for _ in f) - 1, 0)
    except FileNotFoundError:
        return 0


def write_series(name, fieldnames, rows, date_key, max_age_days):
    """Escribe <name>.csv SOLO si lo descargado tiene sentido; si no, levanta ValueError y
    el archivo anterior queda intacto.

    Por que: una fuente puede responder 'bien' (HTTP 200) con basura - una pagina de
    mantenimiento, un CSV vacio, un historial truncado. Si eso se escribe encima del dato
    bueno, el Excel se rompe (el 2026-10-21 FRED devolvio una pagina HTML, se escribio un
    sp500.csv vacio y los 390 LOOKUP de Comparativa dieron #N/A)."""
    path = os.path.join(WORK, f'{name}.csv')
    if not rows:
        raise ValueError(f'{name}: la fuente devolvio 0 filas')
    previas = count_rows(path)
    if previas and len(rows) < 0.8 * previas:
        raise ValueError(f'{name}: devolvio {len(rows)} filas pero el historial guardado tiene {previas} (truncado?)')
    ultimo = max(r[date_key] for r in rows)
    ultimo_fecha = dt.date.fromisoformat(ultimo if len(ultimo) > 7 else ultimo + '-01')
    edad = (dt.date.today() - ultimo_fecha).days
    if edad > max_age_days:
        raise ValueError(f'{name}: el ultimo dato es de {ultimo} ({edad} dias; se esperaba <= {max_age_days})')
    tmp = path + '.tmp'
    with open(tmp, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, path)
    print(f'{name}.csv: {len(rows)} filas ({rows[0][date_key]} a {rows[-1][date_key]})')


def yahoo_series(symbol):
    desde_ts = int(dt.datetime.combine(dt.date.fromisoformat(FECHA_DESDE), dt.time()).timestamp())
    hasta_ts = int(dt.datetime.combine(dt.date.fromisoformat(FECHA_HASTA) + dt.timedelta(days=1), dt.time()).timestamp())
    resp = requests.get(
        f'https://query1.finance.yahoo.com/v8/finance/chart/{symbol}',
        params={'period1': desde_ts, 'period2': hasta_ts, 'interval': '1d'},
        headers=HEADERS, timeout=30,
    )
    resp.raise_for_status()
    result = resp.json()['chart']['result'][0]
    rows = []
    for ts, close in zip(result['timestamp'], result['indicators']['quote'][0]['close']):
        if close is None:
            continue
        # Merval cotiza en Buenos Aires (UTC-3), el S&P 500 en Nueva York: usar UTC-3 para
        # ambos mantiene la fecha correcta (los cierres de NY son ~17-18hs ART, mismo dia).
        fecha = dt.datetime.fromtimestamp(ts, tz=dt.timezone(dt.timedelta(hours=-3))).date().isoformat()
        rows.append({'fecha': fecha, 'valor': round(close, 2)})
    return rows


def fetch_dolar_bna():
    session = requests.Session()
    page = session.get(
        'https://bna.com.ar/Cotizador/HistoricoPrincipales?fecha=&id=billetes',
        headers=HEADERS, timeout=30,
    )
    page.raise_for_status()
    import re
    m = re.search(r'__RequestVerificationToken"[^>]*value="([^"]+)"', page.text)
    if not m:
        raise RuntimeError('No se encontro el RequestVerificationToken en la pagina de BNA')
    token = m.group(1)

    desde = dt.date.fromisoformat(FECHA_DESDE).strftime('%d/%m/%Y')
    hasta = dt.date.fromisoformat(FECHA_HASTA).strftime('%d/%m/%Y')
    resp = session.get(
        'https://bna.com.ar/Cotizador/DescargarPorFecha',
        params={
            '__RequestVerificationToken': token,
            'idMonedaDescarga': '22',  # Dolar U.S.A
            'fechaDesde': desde,
            'fechaHasta': hasta,
            'id': 'billetes',
            'descargar': '',
        },
        headers=HEADERS, timeout=30,
    )
    resp.raise_for_status()
    text = resp.content.decode('latin1')
    reader = csv.DictReader(io.StringIO(text), delimiter=';')
    rows = []
    for row in reader:
        fecha_raw = row.get('Fecha cotizacion', '').strip()
        if not fecha_raw:
            continue
        d, m_, y = fecha_raw.split('/')
        fecha = dt.date(int(y), int(m_), int(d)).isoformat()
        compra = row['Compra'].strip().replace('.', '').replace(',', '.')
        venta = row['Venta'].strip().replace('.', '').replace(',', '.')
        rows.append({'fecha': fecha, 'compra': float(compra), 'venta': float(venta)})
    rows.sort(key=lambda r: r['fecha'])
    write_series('dolar_bna', ['fecha', 'compra', 'venta'], rows, 'fecha', max_age_days=10)


def fetch_ipc_indec():
    resp = requests.get(
        'https://www.indec.gob.ar/ftp/cuadros/economia/serie_ipc_divisiones.csv',
        headers=HEADERS, timeout=60,
    )
    resp.raise_for_status()
    text = resp.content.decode('latin1')
    reader = csv.DictReader(io.StringIO(text), delimiter=';')
    rows = []
    for row in reader:
        if row.get('Codigo', '').strip() != '0' or row.get('Region', '').strip() != 'Nacional':
            continue
        periodo = row['Periodo'].strip()  # AAAAMM
        year, month = int(periodo[:4]), int(periodo[4:6])
        indice = float(row['Indice_IPC'].strip().replace(',', '.'))
        v_m = row['v_m_IPC'].strip().replace(',', '.')
        v_ia = row['v_i_a_IPC'].strip().replace(',', '.')
        rows.append({
            'periodo': f'{year:04d}-{month:02d}',
            'fecha_fin_mes': (dt.date(year + (month == 12), (month % 12) + 1, 1) - dt.timedelta(days=1)).isoformat(),
            'indice': indice,
            'var_mensual_pct': None if v_m == 'NA' else float(v_m),
            'var_interanual_pct': None if v_ia == 'NA' else float(v_ia),
        })
    rows.sort(key=lambda r: r['periodo'])
    # el INDEC publica el IPC de un mes a mediados del siguiente: el ultimo 'fecha_fin_mes' puede
    # tener hasta ~45 dias de antiguedad y es normal; 75 deja margen sin dar por bueno algo viejo.
    write_series('ipc_indec', ['periodo', 'fecha_fin_mes', 'indice', 'var_mensual_pct', 'var_interanual_pct'],
                 rows, 'fecha_fin_mes', max_age_days=75)


def fetch_sp500_fred():
    # requests/urllib3 stalls against fred.stlouisfed.org's Akamai bot-protection front door
    # (works fine with plain curl), so shell out instead of using the requests session.
    import subprocess
    url = (
        'https://fred.stlouisfed.org/graph/fredgraph.csv'
        f'?id=SP500&cosd={FECHA_DESDE}&coed={FECHA_HASTA}'
    )
    result = subprocess.run(
        ['curl', '-s', '--max-time', '30', url],
        capture_output=True, text=True, check=True,
    )
    # En mantenimiento FRED responde HTTP 200 con una pagina HTML: hay que chequear el contenido.
    if not result.stdout.lstrip().startswith('observation_date'):
        raise ValueError('FRED no devolvio un CSV (mantenimiento o bloqueo): '
                         + result.stdout.strip()[:80].replace('\n', ' '))
    reader = csv.DictReader(io.StringIO(result.stdout))
    rows = []
    for row in reader:
        val = row.get('SP500', '.').strip()
        if val in ('.', ''):
            continue
        rows.append({'fecha': row['observation_date'], 'valor': float(val)})
    write_series('sp500', ['fecha', 'valor'], rows, 'fecha', max_age_days=10)


def fetch_sp500():
    """Primaria: FRED. Si falla o devuelve algo invalido, respaldo: Yahoo ^GSPC (se avisa y
    queda documentado en la hoja Fuentes, porque cambia de donde sale el dato)."""
    try:
        fetch_sp500_fred()
    except Exception as e:
        print(f'AVISO: FRED no sirvio para el S&P 500 ({e}). Uso el respaldo (Yahoo ^GSPC).')
        write_series('sp500', ['fecha', 'valor'], yahoo_series('%5EGSPC'), 'fecha', max_age_days=10)
        USED_SOURCE['sp500'] = FUENTE_SP500_RESPALDO


def fetch_merval():
    write_series('merval', ['fecha', 'valor'], yahoo_series('%5EMERV'), 'fecha', max_age_days=10)


def write_fuentes():
    fuentes = dict(FUENTES)
    fuentes.update(USED_SOURCE)  # si hubo respaldo, la hoja Fuentes dice la verdad
    with open(os.path.join(WORK, 'fuentes_indicadores.json'), 'w', encoding='utf-8') as f:
        json.dump({
            'generado': dt.datetime.now().isoformat(timespec='seconds'),
            'rango_solicitado': [FECHA_DESDE, FECHA_HASTA],
            'fuentes': fuentes,
        }, f, ensure_ascii=False, indent=2)


def main():
    # Cada fuente es independiente: si una esta caida o cambio de formato, no tiene que
    # tirar abajo a las otras 3 ni cortar toda la corrida. Si una falla, write_series NO toca
    # el CSV anterior (queda un poco desactualizado, pero valido) y se avisa.
    fallidas = []
    for nombre, fn in (('dolar_bna', fetch_dolar_bna), ('ipc_indec', fetch_ipc_indec),
                        ('sp500', fetch_sp500), ('merval', fetch_merval)):
        try:
            fn()
        except Exception as e:
            fallidas.append(nombre)
            print(f'AVISO: no se pudo actualizar {nombre} ({e}). Se deja el dato anterior sin tocar.')

    write_fuentes()

    if USED_SOURCE:
        print(f'AVISO: se uso una fuente de respaldo para: {", ".join(USED_SOURCE)} (ver hoja Fuentes).')
    if fallidas:
        print(f'fetch_indicadores.py: {len(fallidas)} fuente(s) fallaron: {", ".join(fallidas)}')
        sys.exit(1)


if __name__ == '__main__':
    main()
