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
