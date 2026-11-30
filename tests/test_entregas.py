import datetime as dt

import pytest
from openpyxl import Workbook, load_workbook

import db
import entregas as en


def fichas_falsas(path, clientes, con_valores=True, intruso=None):
    """Fichas minimas con la misma estructura que arma build_workbook.py (ya 'recalculadas')."""
    wb = Workbook()
    wb.remove(wb.active)
    for nombre, com in clientes:
        ws = wb.create_sheet(en.PREFIJO_FICHA + nombre)
        ws['A1'] = 'INFORME DE CARTERA'
        ws['A2'] = nombre
        ws['A3'] = f'Comitente {com}   |   Generado el 01/12/2026'
        ws['A8'] = 'VALOR ACTUAL (USD)'
        ws['A9'] = 1234.5 if con_valores else None
        ws['E11'] = 'ULTIMO REPORTE ANALIZADO'
        ws['E12'] = dt.datetime(2026, 10, 16)
        ws['A14'] = 'Evolucion mensual vs. indicadores (base 100 = primer reporte)'
        for i, fila in enumerate([('Fecha', 'Cartera', 'Dolar BNA', 'IPC (inflacion)'),
                                  (dt.datetime(2026, 9, 30), 100, 100, 100),
                                  (dt.datetime(2026, 10, 16), 104, 101, 102)]):
            for j, v in enumerate(fila):
                ws.cell(row=16 + i, column=1 + j, value=v)
        ws['A21'] = 'Composicion de cartera (16/10/2026)'
        ws['A22'], ws['B22'] = 'BONOS', 0.6
        ws['A23'], ws['B23'] = 'CEDEARS', 0.4
        if intruso:
            ws['A30'] = f'Nota: ver tambien {intruso}'
    wb.save(path)


def test_nombre_archivo():
    assert en.nombre_archivo('PEREZ / JUAN*', dt.date(2026, 10, 16)) == \
        'Informe de cartera - PEREZ  JUAN - 2026-10-16.xlsx'


def test_un_informe_por_cliente_sin_propias(tmp_path):
    src = tmp_path / 'Fichas.xlsx'
    fichas_falsas(src, [('CLIENTE A', '111'), ('CLIENTE B', '333'), ('YO', '222')])
    destino, control = en.build(str(src), str(tmp_path / 'Entregas'), db_path=None, propios={'222'})
    assert destino.endswith('2026-10-16')
    assert [e['cliente'] for e in control] == ['CLIENTE A', 'CLIENTE B']
    assert all(e['estado_cc'].startswith('Sin base') for e in control)
    wb = load_workbook(tmp_path / 'Entregas' / '2026-10-16' / 'Informe de cartera - CLIENTE A - 2026-10-16.xlsx')
    ws = wb['Informe']
    assert ws['A2'].value == 'CLIENTE A' and ws['A9'].value == 1234.5
    assert len(ws._charts) == 2
    assert not (tmp_path / 'Entregas' / '2026-10-16' / 'Informe de cartera - YO - 2026-10-16.xlsx').exists()


def test_frena_si_aparece_otro_cliente(tmp_path):
    src = tmp_path / 'Fichas.xlsx'
    fichas_falsas(src, [('CLIENTE A', '111'), ('CLIENTE B', '333')], intruso='CLIENTE B')
    with pytest.raises(en.EntregaError, match='otro cliente'):
        en.build(str(src), str(tmp_path / 'Entregas'), db_path=None, propios=set())


def test_frena_si_no_esta_recalculado(tmp_path):
    src = tmp_path / 'Fichas.xlsx'
    fichas_falsas(src, [('CLIENTE A', '111')], con_valores=False)
    with pytest.raises(en.EntregaError, match='recalculado'):
        en.build(str(src), str(tmp_path / 'Entregas'), db_path=None, propios=set())


def test_estado_cuenta_corriente(tmp_path):
    path = str(tmp_path / 'c.db')
    conn = db.create(path)
    a = db.cuenta_id(conn, 'SBS', '111')
    db.cuenta_id(conn, 'SBS', '333')
    b = db.cuenta_id(conn, 'SBS', '444')
    conn.execute("INSERT INTO flujos (cuenta_id, fecha_concertacion, tipo, importe) VALUES (?, '2026-10-01', 'aporte', 1)", (a,))
    conn.execute("INSERT INTO flujos (cuenta_id, fecha_concertacion, tipo, importe) VALUES (?, '2026-03-01', 'aporte', 1)", (b,))
    conn.commit()
    conn.close()
    corte = dt.date(2026, 10, 16)
    assert en.estado_cuenta_corriente(path, '111', corte) == (1, dt.date(2026, 10, 1), 'OK')
    assert en.estado_cuenta_corriente(path, '333', corte)[2].startswith('Falta')
    assert en.estado_cuenta_corriente(path, '444', corte)[2].startswith('Desactualizada')
