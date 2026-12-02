import datetime as dt

import pytest

import db
import rendimiento_activos as ra

D = dt.date
F = [D(2026, 9, 4), D(2026, 9, 11), D(2026, 9, 18), D(2026, 9, 25), D(2026, 10, 2)]


def test_normalizar():
    assert ra.normalizar('710 / Y.P.F S.A CLASE D') == 'Y.P.F S.A CLASE D'
    assert ra.normalizar('Y.P.F S.A CLASE D') == 'Y.P.F S.A CLASE D'


def test_compras_no_cuentan_como_suba():
    # 10 a 100, despues compra 10 mas a 110, despues 120
    puntos = {F[0]: (10, 1000, None), F[1]: (10, 1100, None), F[2]: (20, 2200, None), F[3]: (20, 2400, None)}
    m = ra.serie_activo(F[:4], puntos)
    assert m['var_precio_usd'] == pytest.approx(0.2)
    assert m['resultado_usd'] == pytest.approx(10 * 10 + 0 + 20 * 10)
    assert m['en_cartera'] and m['valor_usd'] == 2400


def test_hueco_fuera_de_cartera_no_cuenta():
    # vendio en F1 y volvio a comprar en F3 a otro precio: ese salto no es rendimiento
    puntos = {F[0]: (10, 1000, None), F[2]: (10, 5000, None), F[3]: (10, 5500, None)}
    m = ra.serie_activo(F[:4], puntos)
    assert m['var_precio_usd'] == pytest.approx(0.1)


def test_split_usa_valor_total():
    puntos = {F[0]: (50, 2500, None), F[1]: (500, 2600, None)}
    m = ra.serie_activo(F[:2], puntos)
    assert m['var_precio_usd'] == pytest.approx(0.04)


def test_cambio_de_ratio_en_dos_semanas():
    # el reporte baja el precio a un tercio una semana y triplica la cantidad la siguiente
    puntos = {F[0]: (13, 500, None), F[1]: (13, 170, None), F[2]: (39, 498, None), F[3]: (39, 510, None)}
    m = ra.serie_activo(F[:4], puntos)
    assert m['var_precio_usd'] == pytest.approx(510 / 500 - 1, abs=1e-9)


def test_ya_no_esta_y_ultimo_mes():
    puntos = {F[0]: (1, 100, 100000), F[1]: (1, 110, 121000), F[2]: (1, 99, 110000)}
    m = ra.serie_activo(F, puntos)
    assert not m['en_cartera'] and m['valor_usd'] == 0
    assert m['var_precio_ars'] == pytest.approx(0.1)
    assert m['var_ultimo_mes_usd'] == pytest.approx(0.99 - 1)  # los dos tramos caen en los ultimos 30 dias


def test_imprecisos_solo_pesos():
    puntos = {F[0]: (1, 1, 1500), F[1]: (1, 2, 1600)}
    m = ra.serie_activo(F[:2], puntos, imprecisos={F[0]})
    assert m['var_precio_usd'] is None and m['resultado_usd'] is None
    assert m['var_precio_ars'] == pytest.approx(1600 / 1500 - 1)


def test_calcular_con_base(tmp_path):
    path = str(tmp_path / 'c.db')
    conn = db.create(path)
    a = db.cuenta_id(conn, 'SBS', '111', 'CLIENTE')
    for fecha, mep, ars in (('2026-09-04', 1000, 100000), ('2026-09-11', 1000, 110000)):
        f = db.insert_foto(conn, a, fecha, mep=mep)
        db.insert_tenencia(conn, f, moneda='PESOS', tipo_activo='ACCIONES', instrumento='710 / YPF' if ars > 100000
                           else 'YPF', cantidad=10, valor_ars=ars, valor_usd=round(ars / mep))
    b = db.cuenta_id(conn, 'Binance', 'Spot', propia=True)
    f = db.insert_foto(conn, b, '2026-11-30')
    db.insert_tenencia(conn, f, tipo_activo='cripto', instrumento='BTC', cantidad=0.01, valor_usd=600,
                       costo_usd=500, pnl_usd=100)
    db.insert_tenencia(conn, f, tipo_activo='stablecoin', instrumento='USDT', cantidad=5, valor_usd=5)
    conn.commit()
    conn.close()
    filas = {(r['cuenta'], r['instrumento']): r for r in ra.calcular(path)}
    ypf = filas[('111', 'YPF')]  # el codigo de especie no lo parte en dos
    assert ypf['var_precio_usd'] == pytest.approx(0.1) and ypf['base'] == 'historia'
    btc = filas[('Spot', 'BTC')]
    assert btc['var_precio_usd'] == pytest.approx(0.2) and btc['resultado_usd'] == 100 and btc['base'] == 'costo'
    assert filas[('Spot', 'USDT')]['var_precio_usd'] is None


def test_resultado_y_ultimo_mes_en_pesos():
    puntos = {F[0]: (10, 100, 100000), F[1]: (10, 100, 120000), F[2]: (10, 110, 150000)}
    m = ra.serie_activo(F[:3], puntos)
    assert m['resultado_ars'] == pytest.approx(50000)
    assert m['valor_ars'] == 150000
    assert m['var_ultimo_mes_ars'] == pytest.approx(0.5)
