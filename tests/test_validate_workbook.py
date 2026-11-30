import datetime as dt

from openpyxl import Workbook

import validate_workbook as vw


def _book(tmp_path, *, composicion=(0.6, 0.4), fechas=(dt.date(2026, 1, 1), dt.date(2026, 1, 8)),
          totales=((100, 60, 40), (110, 70, 40)), total_usd=500, extra=None):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Composicion Cartera'
    ws.append(['Titulo'])
    ws.append(['Cliente', 'Fecha', 'Bonos', 'Acciones'])
    ws.append(['PEREZ JUAN', fechas[-1], *composicion])

    ws = wb.create_sheet('Detalle Historico')
    ws.append(['Fecha', 'Comitente', 'Cliente', 'x', 'x', 'Total ARS', 'x', 'Pesos ARS', 'x', 'USD ARS'])
    for fecha, (tot, pes, usd) in zip(fechas, totales):
        ws.append([fecha, '12345', 'PEREZ JUAN', None, None, tot, None, pes, None, usd])

    ws = wb.create_sheet('Resumen')
    ws.append(['Cliente', 'a', 'b', 'c', 'd', 'Total USD actual'])
    ws.append(['PEREZ JUAN', None, None, None, None, total_usd])

    if extra:
        extra(wb)
    path = tmp_path / 'libro.xlsx'
    wb.save(path)
    return str(path)


def test_libro_sano_no_tiene_problemas(tmp_path):
    assert vw.validate(_book(tmp_path)) == []


def test_composicion_que_no_suma_100(tmp_path):
    problems = vw.validate(_book(tmp_path, composicion=(0.6, 0.3)))
    assert len(problems) == 1 and 'suma 90.0%' in problems[0]


def test_fechas_fuera_de_orden_y_duplicadas(tmp_path):
    f = (dt.date(2026, 1, 8), dt.date(2026, 1, 1), dt.date(2026, 1, 1))
    problems = vw.validate(_book(tmp_path, fechas=f, totales=((1, 1, 0),) * 3))
    assert any('fuera de orden' in p for p in problems)
    assert any('duplicada' in p for p in problems)


def test_total_ars_que_no_cierra(tmp_path):
    problems = vw.validate(_book(tmp_path, totales=((100, 60, 40), (200, 70, 40))))
    assert len(problems) == 1 and 'no cierra' in problems[0]


def test_total_usd_negativo(tmp_path):
    problems = vw.validate(_book(tmp_path, total_usd=-5))
    assert len(problems) == 1 and 'negativo' in problems[0]


def test_fecha_1899_y_error_de_formula(tmp_path):
    def extra(wb):
        ws = wb.create_sheet('Ficha - X')
        ws['A1'] = dt.date(1899, 12, 30)
        ws['A2'] = '#REF!'
        ws['A3'] = 'Rindio USD 0 desde 1900'
    problems = vw.validate(_book(tmp_path, extra=extra))
    assert len(problems) == 3


def test_hojas_ocultas_no_se_revisan(tmp_path):
    def extra(wb):
        ws = wb.create_sheet('Datos')
        ws['A1'] = '#REF!'
        ws.sheet_state = 'hidden'
    assert vw.validate(_book(tmp_path, extra=extra)) == []
