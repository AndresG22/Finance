import csv
import datetime as dt

import pytest
from openpyxl import load_workbook

import db
import propuestas as pr

D = dt.date
HOY = D(2026, 11, 30)


@pytest.mark.parametrize('tipo, nombre, moneda, esperado', [
    ('LIQUIDEZ', 'Peso', 'PESOS', ('Liquidez', 'ARS')),
    ('LIQUIDEZ', 'Dólar U$S', 'USD', ('Liquidez', 'USD')),
    ('stablecoin', 'USDT', None, ('Liquidez', 'USD')),
    ('cripto', 'BTC', None, ('Cripto', 'USD')),
    ('CEDEARS', 'CEDEAR SPDR S&P 500 SPYARS', 'USD', ('Renta variable', 'USD')),
    ('ACCIONES ARGENTINAS', 'Y.P.F S.A CLASE D YPFDARS', 'PESOS', ('Renta variable', 'ARS')),
    ('FONDOS COMUNES', 'SBS ACCIONES ARGENTINA FCI-CLASE A', 'PESOS', ('Renta variable', 'ARS')),
    ('FONDOS COMUNES', 'SBS AHORRO PESOS FCI', 'PESOS', ('Liquidez', 'ARS')),
    ('FONDOS COMUNES', 'SBS GESTION RENTA FIJA FCI-CLASE A', 'PESOS', ('Renta fija ARS', 'ARS')),
    ('BONOS SOBERANOS', 'BONO TESORO NAC CAP V.15/01/27 $ CG T15E7ARS', 'PESOS', ('Renta fija ARS', 'ARS')),
    ('BONOS SOBERANOS', 'BOPREAL S. 1 B VTO31/10/27 U$S CG BPOB7ARS', 'PESOS', ('Renta fija USD', 'USD')),
    ('OBLIGACIONES NEGOCIABLES', 'ON CNH INDUSTRIAL', 'USD', ('Renta fija USD', 'USD')),
])
def test_clasificar(tipo, nombre, moneda, esperado):
    assert pr.clasificar(tipo, nombre, moneda) == esperado


def test_perfil():
    assert pr.perfil(0.0) == 'Conservador'
    assert pr.perfil(0.149) == 'Conservador'
    assert pr.perfil(0.30) == 'Moderado'
    assert pr.perfil(0.40) == 'Moderado'
    assert pr.perfil(0.41) == 'Agresivo'


def test_vencimiento():
    assert pr.vencimiento('BONO TESORO NAC CAP V.15/01/27 $') == D(2027, 1, 15)
    assert pr.vencimiento('BOPREAL S. 1 B VTO31/10/27 U$S') == D(2027, 10, 31)
    assert pr.vencimiento('LETRA S30N6ARS') is None
    assert pr.vencimiento('raro 31/02/27') is None


def test_rend_confiable():
    assert pr.rend_confiable({'rend_simple': 0.2, 'twr': 0.2, 'max_drawdown': -0.1})
    assert not pr.rend_confiable({'rend_simple': 14.7, 'twr': 0.2, 'max_drawdown': -0.1})
    assert not pr.rend_confiable({'rend_simple': 0.1, 'twr': 0.1, 'max_drawdown': -1.0})


def cartera(posiciones, fecha=D(2026, 11, 27), total=None, plataforma='SBS'):
    pos = []
    for tipo, nombre, moneda, valor in posiciones:
        clase, exp = pr.clasificar(tipo, nombre, moneda)
        pos.append({'instrumento': nombre, 'tipo_activo': tipo, 'clase': clase, 'exposicion': exp,
                    'valor_usd': valor})
    return {'plataforma': plataforma, 'cuenta': '1', 'titular': 'X', 'propia': 0, 'fecha': fecha,
            'total_usd': total if total is not None else sum(p['valor_usd'] for p in pos), 'posiciones': pos}


def temas(props):
    return {p['tema']: p['prioridad'] for p in props}


def test_cartera_equilibrada_sin_alertas():
    c = cartera([('LIQUIDEZ', 'Peso', 'PESOS', 100), ('BONOS SOBERANOS', 'AL30 U$S', 'USD', 300),
                 ('BONOS SOBERANOS', 'GD35 U$S', 'USD', 300), ('CEDEARS', 'SPY', 'USD', 300)])
    rend = {'twr': 0.10, 'twr_ars': 0.40, 'real_ipc': 0.05, 'ipc': 0.33, 'merval_usd': 0.05, 'sp500': 0.08,
            'max_drawdown': -0.05, 'rend_simple': 0.10}
    prof, comp, props = pr.evaluar(c, rend, HOY, D(2026, 11, 27))
    assert prof == 'Moderado'
    assert comp['pct_usd'] == pytest.approx(0.9)
    assert props == []


def test_alertas_de_cartera_en_pesos():
    c = cartera([('LIQUIDEZ', 'Peso', 'PESOS', 400),
                 ('BONOS SOBERANOS', 'BONO TASA DUAL 15/12/26 $', 'PESOS', 600)])
    rend = {'twr': -0.20, 'twr_ars': 0.05, 'real_ipc': -0.15, 'ipc': 0.23, 'merval_usd': 0.0, 'sp500': 0.1,
            'max_drawdown': -0.25, 'rend_simple': -0.2}
    prof, _, props = pr.evaluar(c, rend, HOY, D(2026, 11, 27))
    t = temas(props)
    assert prof == 'Conservador'
    assert t['Liquidez alta'] == 'Media'
    assert t['Concentracion'] == 'Media'
    assert t['Poca cobertura en dolares'] == 'Alta'  # sin dolares y perdio en USD
    assert t['Rinde menos que la inflacion'] == 'Alta'
    assert t['Caida fuerte'] == 'Alta'  # conservador
    assert t['Vencimiento cercano'] == 'Media'
    assert 'Por debajo de los indices' not in t  # conservador: no se compara con acciones
    assert [p['prioridad'] for p in props] == sorted((p['prioridad'] for p in props), key=pr.PRIORIDADES.get)


def test_concentracion_en_fci_es_baja():
    c = cartera([('FONDOS COMUNES', 'SBS GESTION RENTA FIJA', 'PESOS', 900), ('CEDEARS', 'SPY', 'USD', 100)])
    _, _, props = pr.evaluar(c, None, HOY, D(2026, 11, 27))
    assert temas(props)['Concentracion en un fondo'] == 'Baja'


def test_por_debajo_de_indices_y_rendimiento_dudoso():
    c = cartera([('ACCIONES ARGENTINAS', 'YPF', 'PESOS', 500), ('CEDEARS', 'SPY', 'USD', 500)])
    rend = {'twr': 0.01, 'twr_ars': 0.3, 'real_ipc': 0.01, 'ipc': 0.25, 'merval_usd': 0.06, 'sp500': 0.28,
            'max_drawdown': -0.1, 'rend_simple': 0.01}
    t = temas(pr.evaluar(c, rend, HOY, D(2026, 11, 27))[2])
    assert t['Por debajo de los indices'] == 'Media'
    malo = dict(rend, rend_simple=14.0)
    t = temas(pr.evaluar(c, malo, HOY, D(2026, 11, 27))[2])
    assert t['Rendimiento a revisar'] == 'Baja'
    assert 'Por debajo de los indices' not in t  # con metricas dudosas no se usan


def test_cuenta_vieja_y_casi_vacia():
    c = cartera([('LIQUIDEZ', 'Peso', 'PESOS', 6)], fecha=D(2025, 7, 25))
    t = temas(pr.evaluar(c, None, HOY, D(2026, 11, 27))[2])
    assert t == {'Sin reportes recientes': 'Alta', 'Cuenta casi vacia': 'Baja'}


def test_build_excel(tmp_path):
    path = tmp_path / 'c.db'
    conn = db.create(str(path))
    a = db.cuenta_id(conn, 'SBS', '111', 'CLIENTE A')
    f = db.insert_foto(conn, a, '2026-10-16', total_usd=1000)
    db.insert_tenencia(conn, f, moneda='PESOS', tipo_activo='LIQUIDEZ', instrumento='Peso', valor_usd=600)
    db.insert_tenencia(conn, f, moneda='PESOS', tipo_activo='BONOS SOBERANOS', instrumento='BONO X', valor_usd=400)
    b = db.cuenta_id(conn, 'Binance', 'Spot', propia=True)
    f = db.insert_foto(conn, b, '2026-11-30', total_usd=300)
    db.insert_tenencia(conn, f, tipo_activo='cripto', instrumento='BTC', valor_usd=300)
    conn.commit()
    conn.close()
    rend = tmp_path / 'rendimiento.csv'
    with open(rend, 'w', newline='') as fh:
        w = csv.DictWriter(fh, fieldnames=['plataforma', 'cuenta', 'titular', 'propia', 'desde', 'hasta', 'dias',
                                           'fotos', 'valor_inicial_usd', 'valor_final_usd', 'aportes_netos_usd',
                                           'resultado_usd', 'rend_simple', 'twr', 'twr_anual', 'xirr',
                                           'volatilidad_anual', 'max_drawdown', 'rend_riesgo', 'dolar_bna', 'ipc',
                                           'merval_usd', 'sp500', 'flujos_sin_cotizacion'])
        w.writeheader()
        w.writerow({'plataforma': 'SBS', 'cuenta': '111', 'titular': 'CLIENTE A', 'propia': 0,
                    'desde': '2026-01-02', 'hasta': '2026-10-16', 'dias': 287, 'fotos': 30,
                    'valor_inicial_usd': 1100, 'valor_final_usd': 1000, 'aportes_netos_usd': 0,
                    'resultado_usd': -100, 'rend_simple': -0.0909, 'twr': -0.0909, 'twr_anual': '',
                    'xirr': -0.12, 'volatilidad_anual': 0.1, 'max_drawdown': -0.12, 'rend_riesgo': '',
                    'dolar_bna': 0.10, 'ipc': 0.20, 'merval_usd': 0.0, 'sp500': 0.1, 'flujos_sin_cotizacion': 0})
    out = tmp_path / 'Propuestas.xlsx'
    filas = pr.build(str(out), str(path), str(rend), hoy=HOY)
    assert len(filas) == 2
    wb = load_workbook(out)
    assert wb.sheetnames == ['Resumen', 'Propuestas', 'Rendimiento', 'Composicion', 'Notas']
    ws = wb['Rendimiento']
    assert ws.cell(row=pr.HDR + 1, column=2).value == '111'
    # en pesos: (1 - 0.0909) * 1.10 - 1 = 0.0
    assert ws.cell(row=pr.HDR + 1, column=14).value == pytest.approx(0.0, abs=1e-3)
    resumen = {wb['Resumen'].cell(row=r, column=3).value: r for r in range(pr.HDR + 1, pr.HDR + 3)}
    assert wb['Resumen'].cell(row=resumen['111'], column=7).value == 'Conservador'
    assert wb['Resumen'].cell(row=resumen['Spot'], column=7).value == 'Agresivo'
    props = [wb['Propuestas'].cell(row=r, column=4).value for r in range(pr.HDR + 1, wb['Propuestas'].max_row + 1)]
    assert 'Rinde menos que la inflacion' in props and 'Liquidez alta' in props
