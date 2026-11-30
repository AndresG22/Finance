import csv
import json
import os
import shutil
import sqlite3
import subprocess
import sys

import pytest
from openpyxl import load_workbook

import load_db
import panel_propio

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _reporte(comitente, nombre, fecha, total_usd, instrumentos):
    return {
        'file': f'Cartera_{comitente}.pdf', 'comitente': comitente,
        'cliente_nombre': nombre, 'fecha_resolved': fecha, 'mep': 1200.0, 'ccl': 1210.0,
        'totals': [{'scope': 'GENERAL', 'ars': total_usd * 1200, 'usd': total_usd}],
        'records': [{'moneda': 'PESOS', 'tipo_activo': 'BONOS', 'instrumento': i, 'vn': 10, 'precio': 1.0,
                     'tir': None, 'ars': v * 1200, 'usd': v, 'pct': 50.0} for i, v in instrumentos],
    }


def _csv(path, fieldnames, rows):
    with open(path, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)


@pytest.fixture
def datos(tmp_path, monkeypatch):
    work, otras = tmp_path / 'work', tmp_path / 'otras'
    work.mkdir()
    otras.mkdir()
    reportes = [
        _reporte('111', 'CLIENTE UNO', '2026-11-01', 1000, [('AL30', 600), ('GD30', 400)]),
        _reporte('111', 'CLIENTE UNO', '2026-11-08', 1100, [('AL30', 700), ('GD30', 400)]),
        _reporte('222', 'YO MISMO', '2026-11-08', 500, [('CEDEAR XYZ', 500)]),
        _reporte('333', 'SIN FECHA', None, 1, []),
    ]
    (work / 'all_carteras.json').write_text(json.dumps(reportes), encoding='utf-8')
    _csv(work / 'aportes_retiros.csv',
         ['cliente', 'comitente', 'fecha_concertacion', 'fecha_liquidacion', 'disponibilidad', 'moneda',
          'moneda_cuenta', 'tipo_movimiento', 'detalle', 'valor_nominal', 'precio', 'importe_neto', 'saldo', 'archivo'],
         [{'cliente': 'CLIENTE UNO', 'comitente': '111', 'fecha_concertacion': '2026-11-02', 'disponibilidad': 'Disponible',
           'moneda': 'ARS', 'tipo_movimiento': 'aporte', 'detalle': 'Recibo de Cobro', 'importe_neto': '50000.0'}])
    _csv(work / 'dolar_bna.csv', ['fecha', 'compra', 'venta'], [{'fecha': '2026-11-02', 'compra': 1150, 'venta': 1200}])
    _csv(work / 'merval.csv', ['fecha', 'valor'], [{'fecha': '2026-11-02', 'valor': 2000000}])
    _csv(otras / 'exchange_2026-11-30.csv',
         ['fecha_corte', 'plataforma', 'cuenta', 'activo', 'tipo', 'cantidad', 'precio_usd', 'valor_usd',
          'costo_unitario_usd', 'pnl_usd'],
         [{'fecha_corte': '2026-11-30T10:00Z', 'plataforma': 'ExchangeA', 'cuenta': 'Spot', 'activo': 'BTC',
           'tipo': 'cripto', 'cantidad': '0.01', 'precio_usd': '60000', 'valor_usd': '600', 'costo_unitario_usd': '50000'},
          {'fecha_corte': '2026-11-30T10:00Z', 'plataforma': 'ExchangeA', 'cuenta': 'Spot', 'activo': 'USDT',
           'tipo': 'stablecoin', 'cantidad': '200', 'valor_usd': '200'}])
    _csv(otras / 'broker_2026-11-30.csv',
         ['fecha_corte', 'plataforma', 'cuenta', 'activo', 'cantidad', 'valor_usd', 'costo_total_ars'],
         [{'fecha_corte': '2026-11-30', 'plataforma': 'BrokerB', 'cuenta': 'Bolsa', 'activo': 'BTC',
           'cantidad': '0.005', 'valor_usd': '300', 'costo_total_ars': '1.000,50'}])
    _csv(otras / 'roto.csv', ['fecha_corte', 'plataforma', 'activo'], [{'fecha_corte': 'x', 'plataforma': 'y', 'activo': 'z'}])

    monkeypatch.setattr(load_db, 'COMITENTES_PROPIOS', {'222'})
    monkeypatch.setattr(panel_propio, 'COMITENTES_PROPIOS', {'222'})
    db_path = str(tmp_path / 'carteras.db')
    resumen, errores = load_db.build(db_path, str(work), str(otras))
    return {'db': db_path, 'resumen': resumen, 'errores': errores, 'tmp': tmp_path, 'work': work, 'otras': otras}


def q(path, sql, *args):
    with sqlite3.connect(path) as conn:
        return conn.execute(sql, args).fetchall()


def test_resumen_de_carga(datos):
    assert datos['resumen'] == {'reportes_sbs': 3, 'movimientos': 1, 'indicadores': 2, 'activos_otras_cuentas': 3}
    assert len(datos['errores']) == 1 and 'roto.csv' in datos['errores'][0] and 'faltan columnas' in datos['errores'][0]


def test_cuentas_y_propias(datos):
    rows = q(datos['db'], 'SELECT plataforma, cuenta, titular, propia FROM cuentas ORDER BY plataforma, cuenta')
    assert rows == [('BrokerB', 'Bolsa', None, 1), ('ExchangeA', 'Spot', None, 1),
                    ('SBS', '111', 'CLIENTE UNO', 0), ('SBS', '222', 'YO MISMO', 1)]


def test_ultima_foto(datos):
    rows = q(datos['db'], 'SELECT cuenta, fecha, total_usd FROM ultima_foto WHERE plataforma = "SBS" ORDER BY cuenta')
    assert rows == [('111', '2026-11-08', 1100), ('222', '2026-11-08', 500)]


def test_otras_cuentas_totales_costos_y_pct(datos):
    foto = q(datos['db'], 'SELECT total_usd FROM ultima_foto WHERE plataforma = "ExchangeA"')
    assert foto == [(800.0,)]
    btc = q(datos['db'], 'SELECT t.costo_usd, t.pct_cartera FROM tenencias t JOIN ultima_foto u ON u.id = t.foto_id '
                         'WHERE u.plataforma = "ExchangeA" AND t.instrumento = "BTC"')
    assert btc == [(pytest.approx(500.0), 75.0)]
    costo_ars = q(datos['db'], 'SELECT costo_ars FROM tenencias WHERE costo_ars IS NOT NULL')
    assert costo_ars == [(1000.5,)]  # acepta coma decimal


def test_flujos_e_indicadores(datos):
    assert q(datos['db'], 'SELECT tipo, importe FROM flujos') == [('aporte', 50000.0)]
    assert q(datos['db'], 'SELECT serie, valor FROM indicadores ORDER BY serie') == [
        ('dolar_bna_venta', 1200.0), ('merval', 2000000.0)]


def test_foto_repetida_reemplaza(tmp_path):
    import db
    conn = db.create(str(tmp_path / 'x.db'))
    c = db.cuenta_id(conn, 'SBS', '1')
    f1 = db.insert_foto(conn, c, '2026-01-01', total_usd=1)
    db.insert_tenencia(conn, f1, instrumento='A', valor_usd=1)
    f2 = db.insert_foto(conn, c, '2026-01-01', total_usd=2)
    db.insert_tenencia(conn, f2, instrumento='B', valor_usd=2)
    assert conn.execute('SELECT COUNT(*) FROM fotos').fetchone()[0] == 1
    assert conn.execute('SELECT instrumento FROM tenencias').fetchall() == [('B',)]
    with pytest.raises(ValueError):
        db.insert_tenencia(conn, f2, instrumento='C', columna_inventada=1)


def test_si_falla_queda_la_base_anterior(datos, monkeypatch):
    antes = q(datos['db'], 'SELECT COUNT(*) FROM fotos')

    def explota(*a, **k):
        raise RuntimeError('boom')
    monkeypatch.setattr(load_db, 'cargar_indicadores', explota)
    with pytest.raises(RuntimeError):
        load_db.build(datos['db'], str(datos['work']), str(datos['otras']))
    assert q(datos['db'], 'SELECT COUNT(*) FROM fotos') == antes


def test_panel(datos):
    out = str(datos['tmp'] / 'panel.xlsx')
    info = panel_propio.build(datos['db'], out)
    assert info['cuentas'] == 3  # SBS 222 + ExchangeA + BrokerB; el cliente 111 no entra
    wb = load_workbook(out)
    assert wb.sheetnames == ['Resumen', 'Por activo', 'Tenencias', 'Evolucion']
    resumen = []
    for r in wb['Resumen'].iter_rows(min_row=5, max_col=4, values_only=True):
        resumen.append(r)
        if r[0] == 'Total':
            break
    assert [r[0] for r in resumen] == ['BrokerB', 'ExchangeA', 'SBS', 'Total']
    assert resumen[2][1] == 'YO MISMO (222)'
    assert resumen[-1][3].startswith('=SUM(')
    activos = [r[0] for r in wb['Por activo'].iter_rows(min_row=5, max_col=1, values_only=True) if r[0]]
    assert activos[0] == 'BTC'  # 600 + 300 USD entre dos plataformas, el mas grande
    assert 'CLIENTE UNO' not in str([c.value for row in wb['Tenencias'].iter_rows() for c in row])


SOFFICE = shutil.which('soffice') or shutil.which('libreoffice')


@pytest.mark.skipif(not SOFFICE, reason='LibreOffice no instalado')
def test_panel_recalculado_da_los_totales(datos):
    out = str(datos['tmp'] / 'panel.xlsx')
    panel_propio.build(datos['db'], out)
    subprocess.run([sys.executable, os.path.join(ROOT, 'vendor', 'xlsx_recalc', 'recalc.py'), out, '60'],
                   check=True, capture_output=True)
    wb = load_workbook(out, data_only=True)
    filas = {r[0]: r for r in wb['Resumen'].iter_rows(min_row=5, max_col=5, values_only=True) if r[0]}
    assert filas['Total'][3] == pytest.approx(500 + 800 + 300)
    assert filas['ExchangeA'][4] == pytest.approx(800 / 1600)
    btc = next(r for r in wb['Por activo'].iter_rows(min_row=5, values_only=True) if r[0] == 'BTC')
    assert btc[1] == pytest.approx(0.015) and btc[2] == pytest.approx(900)
