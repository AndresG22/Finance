"""
Etapa 4: perfil inferido y propuestas de revision para cada cartera.

No hay perfiles de riesgo cargados: se infieren de la composicion actual (cuanto hay en
renta variable y cripto). Sobre esa base, un conjunto de reglas simples marca lo que vale
la pena revisar con cada cliente: liquidez ociosa, concentracion, poca cobertura en dolares,
rendimiento por debajo de la inflacion o de los indices, caidas fuertes, vencimientos
cercanos y cuentas sin reportes recientes.

Las reglas son alertas para que el asesor las mire, no ordenes de compra o venta.
Los umbrales estan arriba de todo para poder ajustarlos.

Lee la base SQLite (load_db.py) y _work/rendimiento.csv (rendimiento.py).
Escribe Propuestas_Carteras.xlsx con las hojas Resumen, Propuestas, Rendimiento,
Composicion y Notas. Son valores calculados en Python (no formulas).
"""
import csv
import datetime as dt
import os
import re
import sqlite3
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import DB_PATH, PROPUESTAS_XLSX, WORK_DIR

REND_CSV = os.path.join(WORK_DIR, 'rendimiento.csv')

# --- Umbrales (ajustables) ---
PERFIL_CONSERVADOR_MAX = 0.15   # renta variable + cripto por debajo de esto: conservador
PERFIL_MODERADO_MAX = 0.40      # hasta aca moderado; por encima, agresivo
LIQUIDEZ_ALTA = 0.25            # mas que esto en liquidez se marca como plata ociosa
CONCENTRACION_ALTA = 0.40       # un solo instrumento (que no sea liquidez) por encima de esto
USD_MINIMO = 0.10               # exposicion a dolar por debajo de esto
CAIDA_FUERTE = -0.15            # caida maxima peor que esto
CAIDA_FUERTE_CONSERVADOR = -0.10
DIAS_SIN_REPORTE = 30           # ultima foto mas vieja que el ultimo reporte general por esta cantidad
DIAS_VENCIMIENTO = 60           # bonos que vencen dentro de esta ventana desde hoy
SALDO_MINIMO_USD = 100          # cuentas por debajo de esto solo se marcan como casi vacias
# Metricas que casi seguro vienen de aportes/retiros sin cargar (cuenta corriente faltante):
# con esto no se usan para alertas.
REND_SOSPECHOSO = 1.0           # rendimiento simple o TWR por encima de +100%
CAIDA_SOSPECHOSA = -0.90

CLASES = ['Liquidez', 'Renta fija ARS', 'Renta fija USD', 'Renta variable', 'Cripto']
PRIORIDADES = {'Alta': 0, 'Media': 1, 'Baja': 2}


def clasificar(tipo_activo, instrumento, moneda):
    """(clase, exposicion) de una tenencia. exposicion es 'USD' o 'ARS'."""
    tipo = (tipo_activo or '').strip().upper()
    nombre = (instrumento or '').upper()
    seccion_usd = (moneda or '').strip().upper() in ('USD', 'USD LINK', 'U$S', 'DOLAR', 'DOLARES')
    dolar_en_nombre = 'U$S' in nombre or 'USD' in nombre or 'DÓLAR' in nombre or 'DOLAR' in nombre
    exp = 'USD' if seccion_usd or dolar_en_nombre else 'ARS'

    if tipo in ('LIQUIDEZ', 'EFECTIVO'):
        return 'Liquidez', exp
    if tipo == 'STABLECOIN':
        return 'Liquidez', 'USD'
    if tipo == 'CRIPTO':
        return 'Cripto', 'USD'
    if tipo in ('CEDEARS', 'CEDEAR'):
        return 'Renta variable', 'USD'  # siguen al precio en dolares del subyacente
    if 'ACCION' in tipo:
        return 'Renta variable', exp
    if tipo.startswith('FONDOS') or tipo == 'FCI':
        if 'ACCIONES' in nombre:
            return 'Renta variable', exp
        if 'AHORRO' in nombre or 'MONEY' in nombre or 'LIQUIDEZ' in nombre:
            return 'Liquidez', exp
        return ('Renta fija USD' if exp == 'USD' else 'Renta fija ARS'), exp
    if any(k in tipo for k in ('BONO', 'OBLIGACION', 'LETRA', 'RENTA FIJA')):
        return ('Renta fija USD' if exp == 'USD' else 'Renta fija ARS'), exp
    return 'Renta variable', exp  # lo que no se reconoce se trata como riesgo


def es_fci(posicion):
    tipo = (posicion.get('tipo_activo') or '').upper()
    return tipo.startswith('FONDOS') or tipo == 'FCI'


def rend_confiable(rend):
    for k in ('rend_simple', 'twr'):
        if rend.get(k) is not None and rend[k] > REND_SOSPECHOSO:
            return False
    return rend.get('max_drawdown') is None or rend['max_drawdown'] > CAIDA_SOSPECHOSA


def perfil(pct_rv_cripto):
    if pct_rv_cripto < PERFIL_CONSERVADOR_MAX:
        return 'Conservador'
    if pct_rv_cripto <= PERFIL_MODERADO_MAX:
        return 'Moderado'
    return 'Agresivo'


_FECHA = re.compile(r'(\d{1,2})/(\d{1,2})/(\d{2,4})')


def vencimiento(instrumento):
    """Fecha de vencimiento escrita en el nombre del bono (ej. 'V.15/01/27', 'VTO31/10/27')."""
    m = _FECHA.search(instrumento or '')
    if not m:
        return None
    d, mth, y = (int(x) for x in m.groups())
    if y < 100:
        y += 2000
    try:
        return dt.date(y, mth, d)
    except ValueError:
        return None


def _num(v):
    if v in (None, ''):
        return None
    try:
        return float(v)
    except ValueError:
        return None


def leer_rendimiento(path=REND_CSV):
    if not os.path.exists(path):
        return {}
    with open(path, encoding='utf-8') as f:
        filas = list(csv.DictReader(f))
    out = {}
    for r in filas:
        for k in ('dias', 'fotos', 'valor_inicial_usd', 'valor_final_usd', 'aportes_netos_usd', 'resultado_usd',
                  'rend_simple', 'twr', 'twr_anual', 'xirr', 'volatilidad_anual', 'max_drawdown', 'rend_riesgo',
                  'dolar_bna', 'ipc', 'merval_usd', 'sp500', 'flujos_sin_cotizacion', 'twr_ars', 'real_ipc'):
            if k in r:
                r[k] = _num(r[k])
        twr, dolar, ipc = r.get('twr'), r.get('dolar_bna'), r.get('ipc')
        if 'twr_ars' not in r:
            # CSV de una version anterior, sin la medicion en pesos: el TWR en USD pasado a pesos
            # con el dolar BNA del periodo (aproximado: la cartera se valua a MEP, no a BNA).
            r['twr_ars'] = (1 + twr) * (1 + dolar) - 1 if twr is not None and dolar is not None else None
            r['real_ipc'] = ((1 + r['twr_ars']) / (1 + ipc) - 1
                             if r['twr_ars'] is not None and ipc is not None else None)
        out[(r['plataforma'], r['cuenta'])] = r
    return out


def cargar_carteras(db_path=DB_PATH):
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    fotos = conn.execute('SELECT * FROM ultima_foto ORDER BY propia, plataforma, titular, cuenta').fetchall()
    carteras = []
    for f in fotos:
        tenencias = conn.execute('SELECT * FROM tenencias WHERE foto_id = ? ORDER BY valor_usd DESC',
                                 (f['id'],)).fetchall()
        posiciones = []
        for t in tenencias:
            clase, exp = clasificar(t['tipo_activo'], t['instrumento'], t['moneda'])
            posiciones.append({'instrumento': t['instrumento'], 'tipo_activo': t['tipo_activo'],
                               'clase': clase, 'exposicion': exp, 'valor_usd': t['valor_usd'] or 0.0})
        carteras.append({'plataforma': f['plataforma'], 'cuenta': f['cuenta'], 'titular': f['titular'],
                         'propia': f['propia'], 'fecha': dt.date.fromisoformat(f['fecha'][:10]),
                         'total_usd': f['total_usd'] or 0.0, 'posiciones': posiciones})
    conn.close()
    return carteras


def composicion(cartera):
    suma = sum(p['valor_usd'] for p in cartera['posiciones'])
    clases = {c: 0.0 for c in CLASES}
    usd = 0.0
    for p in cartera['posiciones']:
        clases[p['clase']] += p['valor_usd']
        if p['exposicion'] == 'USD':
            usd += p['valor_usd']
    pct = {c: (v / suma if suma else 0.0) for c, v in clases.items()}
    return {'suma_usd': suma, 'clases_usd': clases, 'pct': pct, 'pct_usd': usd / suma if suma else 0.0,
            'pct_rv_cripto': pct['Renta variable'] + pct['Cripto']}


def _pct(x):
    return f'{x * 100:.1f}%'.replace('.', ',')


def _usd(x):
    return f'{x:,.0f} USD'.replace(',', '.')


def evaluar(cartera, rend, hoy, ultima_fecha_general):
    """Lista de propuestas (prioridad, tema, diagnostico, sugerencia) para una cartera."""
    comp = composicion(cartera)
    prof = perfil(comp['pct_rv_cripto'])
    total = cartera['total_usd'] or comp['suma_usd']
    out = []

    def add(prioridad, tema, diagnostico, sugerencia):
        out.append({'prioridad': prioridad, 'tema': tema, 'diagnostico': diagnostico, 'sugerencia': sugerencia})

    atraso = (ultima_fecha_general - cartera['fecha']).days
    if cartera['plataforma'] == 'SBS' and atraso > DIAS_SIN_REPORTE:
        add('Alta', 'Sin reportes recientes',
            f'El ultimo reporte es del {cartera["fecha"]:%d/%m/%Y}, {atraso} dias antes que el resto.',
            'Confirmar si la cuenta sigue activa o si falta descargar el reporte.')

    if total < SALDO_MINIMO_USD:
        add('Baja', 'Cuenta casi vacia', f'Saldo de {_usd(total)}.',
            'Ver si conviene reactivarla con un aporte o dejarla inactiva.')
        return prof, comp, out

    liq = comp['pct']['Liquidez']
    if liq > LIQUIDEZ_ALTA:
        add('Media', 'Liquidez alta',
            f'{_pct(liq)} de la cartera ({_usd(comp["clases_usd"]["Liquidez"])}) esta en liquidez.',
            f'Evaluar invertir el excedente segun el perfil ({prof.lower()}), dejando solo la reserva que el cliente necesite.')

    no_liq = [p for p in cartera['posiciones'] if p['clase'] != 'Liquidez']
    if no_liq and comp['suma_usd']:
        mayor = max(no_liq, key=lambda p: p['valor_usd'])
        peso = mayor['valor_usd'] / comp['suma_usd']
        if peso > CONCENTRACION_ALTA:
            if es_fci(mayor):  # un FCI ya esta diversificado: la concentracion es de administrador
                add('Baja', 'Concentracion en un fondo',
                    f'{_pct(peso)} en un solo fondo: {mayor["instrumento"]}.',
                    'Ver si conviene sumar otro fondo o administrador para no depender de uno solo.')
            else:
                add('Media', 'Concentracion',
                    f'{_pct(peso)} en un solo instrumento: {mayor["instrumento"]}.',
                    'Evaluar repartir esa posicion entre mas instrumentos o emisores.')

    if comp['pct_usd'] < USD_MINIMO:
        perdio = rend and rend.get('twr') is not None and rend['twr'] < 0
        add('Alta' if perdio else 'Media', 'Poca cobertura en dolares',
            f'Solo {_pct(comp["pct_usd"])} de la cartera sigue al dolar.'
            + (f' En el periodo la cartera rindio {_pct(rend["twr"])} medida en USD.' if perdio else ''),
            'Evaluar sumar instrumentos en dolares o atados al dolar (bonos hard dollar, ON, CEDEARs).')

    if rend and not rend_confiable(rend):
        add('Baja', 'Rendimiento a revisar',
            'Las metricas de rendimiento dan valores extremos (probablemente faltan aportes o retiros '
            'en la cuenta corriente).',
            'Cargar la cuenta corriente del cliente para que el rendimiento sea confiable.')
        rend = None

    if rend:
        real = rend.get('real_ipc')
        if real is not None and real < 0:
            add('Alta', 'Rinde menos que la inflacion',
                f'Medido en pesos rindio {_pct(rend["twr_ars"])} contra una inflacion de {_pct(rend["ipc"])} '
                f'en el mismo periodo: {_pct(real)} real.',
                'Revisar los instrumentos de menor rendimiento y si la mezcla sigue teniendo sentido.')

        twr = rend.get('twr')
        refs = [(n, rend.get(k)) for n, k in (('Merval USD', 'merval_usd'), ('S&P 500', 'sp500'))
                if rend.get(k) is not None]
        if twr is not None and refs and comp['pct_rv_cripto'] >= PERFIL_CONSERVADOR_MAX:
            peor = min(refs, key=lambda r: r[1])
            if twr < peor[1]:
                add('Media', 'Por debajo de los indices',
                    f'TWR {_pct(twr)} en USD, por debajo de Merval USD y S&P 500 (el menor: {peor[0]} {_pct(peor[1])}).',
                    'Revisar la parte de renta variable: que posiciones explican la diferencia.')

        caida = rend.get('max_drawdown')
        umbral = CAIDA_FUERTE_CONSERVADOR if prof == 'Conservador' else CAIDA_FUERTE
        if caida is not None and caida < umbral:
            add('Alta' if prof == 'Conservador' else 'Media', 'Caida fuerte',
                f'Caida maxima de {_pct(caida)} en el periodo, con un perfil inferido {prof.lower()}.',
                'Confirmar con el cliente que tolera esa volatilidad o bajar el riesgo.')

    for p in cartera['posiciones']:
        if p['clase'] not in ('Renta fija ARS', 'Renta fija USD'):
            continue
        v = vencimiento(p['instrumento'])
        if v and hoy <= v <= hoy + dt.timedelta(days=DIAS_VENCIMIENTO):
            add('Media', 'Vencimiento cercano',
                f'{p["instrumento"]} vence el {v:%d/%m/%Y} ({_usd(p["valor_usd"])}).',
                'Planificar en que se reinvierte el pago.')
        elif v and v < hoy:
            add('Baja', 'Bono ya vencido en el reporte',
                f'{p["instrumento"]} vencio el {v:%d/%m/%Y} y sigue en el ultimo reporte.',
                'Confirmar que el pago se acredito y se reinvirtio.')

    out.sort(key=lambda x: PRIORIDADES[x['prioridad']])
    return prof, comp, out


def analizar(db_path=DB_PATH, rend_path=REND_CSV, hoy=None):
    hoy = hoy or dt.date.today()
    carteras = cargar_carteras(db_path)
    rend = leer_rendimiento(rend_path)
    sbs = [c['fecha'] for c in carteras if c['plataforma'] == 'SBS']
    ultima = max(sbs) if sbs else hoy
    filas = []
    for c in carteras:
        r = rend.get((c['plataforma'], c['cuenta']))
        prof, comp, props = evaluar(c, r, hoy, ultima)
        filas.append({'cartera': c, 'rend': r, 'rend_ok': bool(r) and rend_confiable(r), 'perfil': prof,
                      'comp': comp, 'propuestas': props})
    return filas


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
FONT = 'Arial'
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
HEADER_FONT = Font(name=FONT, bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(name=FONT, bold=True, size=14, color='1F4E78')
NOTE_FONT = Font(name=FONT, italic=True, size=9, color='666666')
NORMAL = Font(name=FONT, size=10)
THIN = Side(style='thin', color='D9D9D9')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
PRIO_FILL = {'Alta': PatternFill('solid', fgColor='F8CBAD'), 'Media': PatternFill('solid', fgColor='FFE699'),
             'Baja': PatternFill('solid', fgColor='E2EFDA')}
USD = '#,##0 "USD"'
PCT = '0.0%'
PCT_S = '+0.0%;-0.0%;0.0%'
HDR = 4


def _sheet(wb, name, titulo, nota, cols):
    ws = wb.create_sheet(name)
    ws['A1'], ws['A2'] = titulo, nota
    ws['A1'].font, ws['A2'].font = TITLE_FONT, NOTE_FONT
    for i, (label, _, width) in enumerate(cols, start=1):
        c = ws.cell(row=HDR, column=i, value=label)
        c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = ws.cell(row=HDR + 1, column=3)
    return ws


def _row(ws, r, values, cols):
    for i, (v, (_, fmt, _)) in enumerate(zip(values, cols), start=1):
        c = ws.cell(row=r, column=i, value=v)
        c.font, c.border = NORMAL, BORDER
        if fmt:
            c.number_format = fmt
        if isinstance(v, str) and len(v) > 40:
            c.alignment = WRAP


def _nombre(c):
    return c['titular'] or c['cuenta']


def build(out_path=PROPUESTAS_XLSX, db_path=DB_PATH, rend_path=REND_CSV, hoy=None):
    filas = analizar(db_path, rend_path, hoy)
    wb = Workbook()
    wb.remove(wb.active)
    fecha_txt = f'Generado el {(hoy or dt.date.today()):%d/%m/%Y}.'

    cols = [('Cliente', None, 30), ('Plataforma', None, 11), ('Cuenta', None, 14), ('Propia', None, 8),
            ('Ultimo reporte', 'dd/mm/yyyy', 12), ('Total USD', USD, 13), ('Perfil inferido', None, 13),
            ('Liquidez', PCT, 9), ('RF pesos', PCT, 9), ('RF dolares', PCT, 9), ('Renta variable', PCT, 10),
            ('Cripto', PCT, 8), ('Sigue al dolar', PCT, 9), ('TWR USD', PCT_S, 9), ('En pesos', PCT_S, 9),
            ('Real (vs IPC)', PCT_S, 9), ('Alertas altas', '0', 8), ('Alertas totales', '0', 8)]
    ws = _sheet(wb, 'Resumen', 'Perfil y alertas por cartera', fecha_txt +
                ' Perfil inferido de la composicion actual. Detalle en la hoja Propuestas.', cols)
    for r, f in enumerate(filas, start=HDR + 1):
        c, p, rd = f['cartera'], f['comp']['pct'], (f['rend'] if f['rend_ok'] else {})
        _row(ws, r, [_nombre(c), c['plataforma'], c['cuenta'], 'Si' if c['propia'] else '', c['fecha'],
                     c['total_usd'], f['perfil'], p['Liquidez'], p['Renta fija ARS'], p['Renta fija USD'],
                     p['Renta variable'], p['Cripto'], f['comp']['pct_usd'], rd.get('twr'), rd.get('twr_ars'),
                     rd.get('real_ipc'), sum(1 for x in f['propuestas'] if x['prioridad'] == 'Alta'),
                     len(f['propuestas'])], cols)

    cols = [('Cliente', None, 30), ('Cuenta', None, 14), ('Prioridad', None, 9), ('Tema', None, 22),
            ('Diagnostico', None, 60), ('Que revisar', None, 55)]
    wp = _sheet(wb, 'Propuestas', 'Propuestas de revision', fecha_txt +
                ' Son alertas para revisar con cada cliente, no ordenes de compra o venta.', cols)
    r = HDR
    todas = [(f, x) for f in filas for x in f['propuestas']]
    todas.sort(key=lambda fx: (PRIORIDADES[fx[1]['prioridad']], -fx[0]['cartera']['total_usd']))
    for r, (f, x) in enumerate(todas, start=HDR + 1):
        c = f['cartera']
        _row(wp, r, [_nombre(c), c['cuenta'], x['prioridad'], x['tema'], x['diagnostico'], x['sugerencia']], cols)
        wp.cell(row=r, column=3).fill = PRIO_FILL[x['prioridad']]
    wp.auto_filter.ref = f'A{HDR}:F{max(r, HDR)}'

    cols = [('Cliente', None, 30), ('Cuenta', None, 14), ('Desde', 'dd/mm/yyyy', 11), ('Hasta', 'dd/mm/yyyy', 11),
            ('Reportes', '0', 8), ('Valor inicial', USD, 12), ('Valor final', USD, 12), ('Aportes netos', USD, 12),
            ('Resultado', USD, 12), ('Simple ajustado', PCT_S, 9), ('TWR USD', PCT_S, 9), ('TWR anual', PCT_S, 9),
            ('XIRR anual', PCT_S, 9), ('En pesos', PCT_S, 9), ('Real (vs IPC)', PCT_S, 9),
            ('Volatilidad anual', PCT, 9), ('Caida maxima', PCT_S, 9), ('Dolar BNA', PCT_S, 9), ('IPC', PCT_S, 9),
            ('Merval USD', PCT_S, 9), ('S&P 500', PCT_S, 9), ('Confiable', None, 30)]
    wr = _sheet(wb, 'Rendimiento', 'Rendimiento y riesgo', fecha_txt +
                ' Desde el primer hasta el ultimo reporte de cada cuenta. Ver Notas.', cols)
    rr = HDR
    for f in filas:
        rd = f['rend']
        if not rd:
            continue
        rr += 1
        _row(wr, rr, [_nombre(f['cartera']), rd['cuenta'], dt.date.fromisoformat(rd['desde']),
                      dt.date.fromisoformat(rd['hasta']), rd['fotos'], rd['valor_inicial_usd'],
                      rd['valor_final_usd'], rd['aportes_netos_usd'], rd['resultado_usd'], rd['rend_simple'],
                      rd['twr'], rd['twr_anual'], rd['xirr'], rd['twr_ars'], rd['real_ipc'],
                      rd['volatilidad_anual'], rd['max_drawdown'], rd['dolar_bna'], rd['ipc'], rd['merval_usd'],
                      rd['sp500'], 'Si' if f['rend_ok'] else 'No: faltan aportes/retiros?'], cols)

    cols = [('Cliente', None, 30), ('Cuenta', None, 14), ('Clase', None, 15), ('Instrumento', None, 55),
            ('Sigue a', None, 8), ('Valor USD', USD, 12), ('% de la cartera', PCT, 10)]
    wc = _sheet(wb, 'Composicion', 'Composicion por clase', fecha_txt +
                ' Ultimo reporte de cada cuenta, con la clase que usa el perfil inferido.', cols)
    r = HDR
    for f in filas:
        suma = f['comp']['suma_usd']
        for p in f['cartera']['posiciones']:
            r += 1
            _row(wc, r, [_nombre(f['cartera']), f['cartera']['cuenta'], p['clase'], p['instrumento'],
                         p['exposicion'], p['valor_usd'], p['valor_usd'] / suma if suma else 0], cols)

    wn = wb.create_sheet('Notas')
    wn.column_dimensions['A'].width = 120
    notas = [
        'Como leer este archivo',
        '',
        f'Perfil inferido: renta variable + cripto menos de {_pct(PERFIL_CONSERVADOR_MAX)} = conservador; '
        f'hasta {_pct(PERFIL_MODERADO_MAX)} = moderado; mas = agresivo. Sale de la composicion actual, no de una entrevista.',
        'Clases: liquidez (efectivo, FCI money market, stablecoins), renta fija en pesos o en dolares (bonos, ON, FCI de renta fija), '
        'renta variable (acciones, CEDEARs, FCI de acciones) y cripto.',
        '"Sigue al dolar": posiciones en dolares o atadas al dolar (seccion USD del reporte, bonos U$S, CEDEARs, cripto, stablecoins).',
        'TWR USD: rendimiento de la gestion medido en dolares, sin el efecto de aportes y retiros.',
        'En pesos: el TWR medido con el total en pesos de cada reporte (rendimiento.py). Real (vs IPC): en pesos descontada la inflacion.',
        'XIRR: tasa anual del cliente, que si depende de cuando aporto o retiro. Con menos de un ano puede exagerar.',
        'TWR anual queda en blanco con menos de un ano de datos.',
        '',
        'Reglas de alertas (umbrales ajustables al principio de propuestas.py):',
        f'- Liquidez alta: mas de {_pct(LIQUIDEZ_ALTA)} en liquidez.',
        f'- Concentracion: un instrumento que no es liquidez pesa mas de {_pct(CONCENTRACION_ALTA)}.',
        f'- Poca cobertura en dolares: menos de {_pct(USD_MINIMO)} sigue al dolar (alta si ademas perdio en USD).',
        '- Rinde menos que la inflacion: rendimiento real negativo en el periodo.',
        '- Por debajo de los indices: con renta variable, TWR menor que Merval USD y que S&P 500.',
        f'- Caida fuerte: caida maxima peor que {_pct(CAIDA_FUERTE)} ({_pct(CAIDA_FUERTE_CONSERVADOR)} para perfil conservador).',
        '- Concentracion en un fondo: igual que concentracion pero en un FCI (prioridad baja: el fondo ya diversifica).',
        '- Rendimiento a revisar: metricas extremas (mas de +100% o caida de 90%), casi siempre por aportes sin cargar. '
        'En ese caso no se usan para las demas alertas ni se muestran en Resumen.',
        f'- Vencimiento cercano: bono con fecha en el nombre que vence en los proximos {DIAS_VENCIMIENTO} dias.',
        f'- Sin reportes recientes: el ultimo reporte de SBS tiene mas de {DIAS_SIN_REPORTE} dias de atraso frente al resto.',
        f'- Cuenta casi vacia: menos de {SALDO_MINIMO_USD} USD (no se evalua el resto).',
        '',
        'Son alertas para revisar con cada cliente, no recomendaciones de compra o venta.',
    ]
    for i, line in enumerate(notas, start=1):
        c = wn.cell(row=i, column=1, value=line)
        c.font = TITLE_FONT if i == 1 else NORMAL
        c.alignment = Alignment(wrap_text=True)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return filas


def main():
    filas = build()
    n = sum(len(f['propuestas']) for f in filas)
    altas = sum(1 for f in filas for x in f['propuestas'] if x['prioridad'] == 'Alta')
    print(f'{PROPUESTAS_XLSX}: {len(filas)} carteras, {n} alertas ({altas} de prioridad alta)')


if __name__ == '__main__':
    sys.exit(main())
