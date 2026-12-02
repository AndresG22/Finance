import datetime as dt

import pytest

import rendimiento as rd

D = dt.date


def test_dietz_sin_flujos_es_variacion_simple():
    assert rd.modified_dietz(100, 110, [], D(2026, 1, 1), D(2026, 1, 31)) == pytest.approx(0.10)


def test_dietz_aporte_a_mitad_de_tramo():
    # 100 al inicio, aporte de 50 a mitad de tramo, 160 al final: gano 10 sobre 100 + 50 * 1/2
    r = rd.modified_dietz(100, 160, [(D(2026, 1, 11), 50)], D(2026, 1, 1), D(2026, 1, 21))
    assert r == pytest.approx(10 / 125)


def test_dietz_tramo_sin_dias():
    with pytest.raises(ValueError):
        rd.modified_dietz(1, 1, [], D(2026, 1, 1), D(2026, 1, 1))


def test_twr_encadena_y_neutraliza_aportes():
    fotos = [(D(2026, 1, 1), 100), (D(2026, 1, 8), 110), (D(2026, 1, 15), 1210)]
    # aporte de 1000 justo al cierre del segundo tramo: no cuenta como ganancia
    tramos, total = rd.twr(fotos, [(D(2026, 1, 15), 1000)])
    assert tramos[0] == pytest.approx(0.10)
    assert tramos[1] == pytest.approx(100 / 110)  # 1210 - 110 - 1000 = 100 sobre 110
    assert total == pytest.approx(1.10 * (1 + 100 / 110) - 1)


def test_xirr_un_ano():
    assert rd.xirr([(D(2025, 1, 1), -100), (D(2026, 1, 1), 110)]) == pytest.approx(0.10, abs=1e-6)


def test_xirr_con_aporte_intermedio():
    flujos = [(D(2025, 1, 1), -100), (D(2025, 7, 2), -100), (D(2026, 1, 1), 220)]
    r = rd.xirr(flujos)
    t0 = D(2025, 1, 1)
    npv = sum(m / (1 + r) ** ((f - t0).days / 365) for f, m in flujos)
    assert abs(npv) < 1e-6 and 0.12 < r < 0.14


def test_xirr_sin_cambio_de_signo():
    assert rd.xirr([(D(2025, 1, 1), 100), (D(2026, 1, 1), 110)]) is None


def test_max_drawdown():
    assert rd.max_drawdown([0.10, -0.20, 0.05, -0.10]) == pytest.approx(0.8 * 1.05 * 0.9 - 1)
    assert rd.max_drawdown([0.1, 0.1]) == 0


def test_volatilidad_y_anualizar():
    assert rd.volatilidad_anual([0.01], 7) is None
    v = rd.volatilidad_anual([0.01, -0.01, 0.01, -0.01], 7)
    assert v == pytest.approx(0.011547 * (365 / 7) ** 0.5, rel=1e-3)
    assert rd.anualizar(0.10, 200) is None
    assert rd.anualizar(0.21, 730) == pytest.approx(0.10, abs=1e-9)


def test_serie_ultimo_valor_conocido():
    s = rd.Serie([('2026-01-01', 10), ('2026-01-05', 20)])
    assert s.en(D(2025, 12, 31)) is None
    assert s.en(D(2026, 1, 3)) == 10
    assert s.en(D(2026, 2, 1)) == 20
    assert s.variacion(D(2026, 1, 1), D(2026, 1, 10)) == pytest.approx(1.0)


def test_metricas_cuenta_con_benchmarks():
    serie = lambda pts: rd.Serie(pts)
    s = {
        'dolar_bna_venta': serie([('2025-01-01', 1000), ('2026-01-01', 1200)]),
        'ipc': serie([('2025-01-01', 100), ('2026-01-01', 130)]),
        'merval': serie([('2025-01-01', 2000), ('2026-01-01', 3000)]),
        'sp500': serie([('2025-01-01', 5000), ('2026-01-01', 5500)]),
    }
    fotos = [(D(2025, 1, 1), 1000), (D(2025, 7, 2), 1100), (D(2026, 1, 1), 1300)]
    m = rd.metricas_cuenta(fotos, [(D(2025, 7, 2), 100)], s)
    assert m['aportes_netos_usd'] == 100
    assert m['resultado_usd'] == pytest.approx(200)
    assert m['rend_simple'] == pytest.approx(0.20)
    assert m['twr'] == pytest.approx((1000 / 1000) * (1300 / 1100) - 1 + 0)  # tramo 1: 0%, tramo 2: +18,2%
    assert m['twr_anual'] == pytest.approx(m['twr'])  # 365 dias justos
    assert m['dolar_bna'] == pytest.approx(0.2)
    assert m['ipc'] == pytest.approx(0.3)
    assert m['merval_usd'] == pytest.approx((3000 / 1200) / (2000 / 1000) - 1)
    assert m['sp500'] == pytest.approx(0.1)


def test_metricas_ars_con_aporte_en_usd():
    s = {
        'ipc': rd.Serie([('2025-01-01', 100), ('2026-01-01', 150)]),
        'merval': rd.Serie([('2025-01-01', 2000), ('2026-01-01', 3000)]),
    }
    # en pesos: 1.000.000 -> 1.300.000 (tramo 1) -> 2.000.000 con un aporte de 100 USD a MEP 1.300 en el medio
    fotos = [(D(2025, 1, 1), 1_000_000, 1000), (D(2025, 7, 2), 1_300_000, 1300), (D(2026, 1, 1), 2_000_000, 1500)]
    flows = [(D(2025, 7, 2), 130_000)]
    m = rd.metricas_ars(fotos, flows, s)
    assert m['aportes_netos_ars'] == 130_000
    assert m['resultado_ars'] == pytest.approx(870_000)
    # el aporte cae en el primer tramo (llega el mismo dia del reporte): 1,17 y despues 2.000.000 / 1.300.000
    assert m["twr_ars"] == pytest.approx(1.17 * (2_000_000 / 1_300_000) - 1)
    assert m['real_ipc'] == pytest.approx((1 + m['twr_ars']) / 1.5 - 1)
    assert m['dolar_mep'] == pytest.approx(0.5)
    assert m['merval_ars'] == pytest.approx(0.5)


def test_metricas_ars_sin_total_en_pesos():
    s = {'ipc': rd.Serie([]), 'merval': rd.Serie([])}
    assert rd.metricas_ars([(D(2025, 1, 1), None, 1000), (D(2025, 2, 1), 10, 1000)], [], s) == {}


def test_calcular_mide_en_usd_y_en_pesos(tmp_path):
    from db import create, cuenta_id, insert_foto
    path = str(tmp_path / 'c.db')
    conn = create(path)
    a = cuenta_id(conn, 'SBS', '111', 'CLIENTE')
    # cartera quieta en USD mientras el MEP sube 20%: en pesos rinde 20%
    insert_foto(conn, a, '2026-01-02', mep=1000, total_ars=1_000_000, total_usd=1000)
    insert_foto(conn, a, '2026-02-02', mep=1200, total_ars=1_200_000, total_usd=1000)
    conn.execute("INSERT INTO flujos (cuenta_id, fecha_concertacion, disponibilidad, moneda, tipo, importe) "
                 "VALUES (?, '2026-01-20', 'Disponible', 'USD', 'aporte', 0)", (a,))
    conn.commit()
    conn.close()
    [f] = rd.calcular(path)
    assert f['twr'] == pytest.approx(0) and f['twr_ars'] == pytest.approx(0.2)
    assert f['dolar_mep'] == pytest.approx(0.2)
    assert set(rd.COLUMNS) >= set(f)
