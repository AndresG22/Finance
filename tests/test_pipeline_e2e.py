"""
Corre el pipeline entero sobre documentos sinteticos, paso por paso, como lo hace
run_all.py (menos fetch_indicadores.py, que necesita internet: los indicadores se
escriben a mano). Si hay LibreOffice, ademas recalcula y valida los Excel.
"""
import csv
import datetime as dt
import json
import os
import shutil
import subprocess
import sys

import pytest
from openpyxl import load_workbook

import sample_docs

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SOFFICE = shutil.which('soffice') or shutil.which('libreoffice')
INICIO = dt.date(2025, 10, 6)
SEMANAS = 56


def _write_csv(path, cols, rows):
    with open(path, 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(cols)
        w.writerows(rows)


@pytest.fixture(scope='module')
def corrida(tmp_path_factory):
    base = tmp_path_factory.mktemp('e2e')
    sbs, reportes, work = base / 'SBS', base / 'SBS' / 'reportes', base / 'work'
    otras = reportes / 'otras_cuentas'
    for p in (reportes, work, otras):
        p.mkdir(parents=True, exist_ok=True)

    for k in range(SEMANAS):
        fecha = INICIO + dt.timedelta(days=7 * k)
        for com, nombre, escala in (('111', 'CLIENTE UNO', 1 + 0.004 * k),
                                    ('222', 'YO MISMO', 1 + 0.01 * ((k % 6) - 3))):
            sample_docs.cartera_pdf(str(reportes / f'Cartera_{com}_{fecha:%Y%m%d}.pdf'), comitente=com,
                                    nombre=nombre, fecha=f'{fecha:%d/%m/%Y}', escala=escala)
    sample_docs.cuenta_corriente_xlsx(str(reportes / 'resumen-111.xlsx'), comitente='111')
    _write_csv(otras / 'exchange_2026-11-30.csv', ['fecha_corte', 'plataforma', 'cuenta', 'activo', 'cantidad', 'valor_usd'],
               [['2026-11-30', 'ExchangeA', 'Spot', 'BTC', '0.01', '600']])

    dias = [INICIO + dt.timedelta(days=i) for i in range(-60, 7 * SEMANAS + 30)]
    _write_csv(work / 'dolar_bna.csv', ['fecha', 'compra', 'venta'], [(d, 1000 + i, 1050 + i) for i, d in enumerate(dias)])
    _write_csv(work / 'sp500.csv', ['fecha', 'valor'], [(d, 5000 + i) for i, d in enumerate(dias)])
    _write_csv(work / 'merval.csv', ['fecha', 'valor'], [(d, 2_000_000 + 1000 * i) for i, d in enumerate(dias)])
    meses = [(2025, m) for m in range(8, 13)] + [(2026, m) for m in range(1, 13)]
    _write_csv(work / 'ipc_indec.csv', ['periodo', 'fecha_fin_mes', 'indice', 'var_mensual_pct', 'var_interanual_pct'],
               [(f'{y}-{m:02d}', f'{y}-{m:02d}-28', 100 * 1.02 ** i, 2, 27) for i, (y, m) in enumerate(meses)])
    (base / 'config.local.json').write_text(json.dumps({'comitentes_propios': ['222']}))

    env = dict(os.environ, SBS_REPORTES_DIR=str(reportes), SBS_WORK_DIR=str(work), SBS_OUTPUT_DIR=str(sbs),
               SBS_OTRAS_CUENTAS_DIR=str(otras), SBS_CONFIG_FILE=str(base / 'config.local.json'),
               SBS_DB_PATH=str(work / 'carteras.db'))
    # fuentes_indicadores.json lo escribe fetch_indicadores sin bajar nada
    subprocess.run([sys.executable, '-c', 'import sys; sys.argv=["x"]; import fetch_indicadores as f; f.write_fuentes()'],
                   cwd=ROOT, env=env, check=True, capture_output=True)
    pasos = ['batch_extract.py', 'build_dataframes.py', 'batch_cuenta_corriente.py', 'load_db.py',
             'rendimiento.py', 'rendimiento_activos.py', 'build_workbook.py', 'panel_propio.py']
    for paso in pasos:
        r = subprocess.run([sys.executable, paso], cwd=ROOT, env=env, capture_output=True, text=True)
        assert r.returncode == 0, f'{paso} fallo:\n{r.stdout[-2000:]}\n{r.stderr[-2000:]}'
    return {'sbs': sbs, 'work': work, 'env': env}


def test_rendimiento_csv(corrida):
    with open(corrida['work'] / 'rendimiento.csv', encoding='utf-8') as f:
        filas = {r['cuenta']: r for r in csv.DictReader(f)}
    assert set(filas) == {'111', '222'}
    uno = filas['111']
    assert int(uno['fotos']) == SEMANAS
    assert float(uno['aportes_netos_usd']) > 0  # tiene cuenta corriente cargada
    assert float(uno['resultado_usd']) == pytest.approx(
        float(uno['valor_final_usd']) - float(uno['valor_inicial_usd']) - float(uno['aportes_netos_usd']))
    assert float(uno['rend_simple']) != pytest.approx(float(uno['twr']))  # con flujos, los metodos difieren
    assert uno['twr_anual'] != ''  # mas de un ano de datos
    dos = filas['222']
    assert float(dos['aportes_netos_usd']) == 0
    # sin flujos, TWR = valor final / inicial - 1 (escala 0.97 en la semana 0 y 0.98 en la 55)
    assert float(dos['twr']) == pytest.approx(0.98 / 0.97 - 1, abs=1e-4)  # el PDF redondea a 2 decimales
    assert float(dos['rend_simple']) == pytest.approx(float(dos['twr']))
    assert float(dos['max_drawdown']) < 0


def test_consolidado_tiene_hoja_rendimiento(corrida):
    wb = load_workbook(corrida['sbs'] / 'Consolidado_Carteras_SBS.xlsx')
    assert wb.sheetnames.index('Rendimiento') == wb.sheetnames.index('Comparativa') + 1
    clientes = [r[0] for r in wb['Rendimiento'].iter_rows(min_row=5, max_col=1, values_only=True) if r[0]
                and not str(r[0]).startswith('-')]
    assert sorted(clientes) == ['CLIENTE UNO', 'YO MISMO']
    hdr = [c.value for c in wb['Rendimiento'][4]]
    assert 'TWR USD' in hdr and 'TWR ARS' in hdr and 'Real (TWR ARS vs IPC)' in hdr
    twr_ars = [r[0] for r in wb['Rendimiento'].iter_rows(min_row=5, max_row=6, min_col=hdr.index('TWR ARS') + 1,
                                                          max_col=hdr.index('TWR ARS') + 1, values_only=True)]
    assert all(isinstance(v, (int, float)) for v in twr_ars)


def test_rendimiento_por_activo(corrida):
    wb = load_workbook(corrida['sbs'] / 'Consolidado_Carteras_SBS.xlsx')
    assert wb.sheetnames.index('Rendimiento por activo') == wb.sheetnames.index('Rendimiento') + 1
    ws = wb['Rendimiento por activo']
    filas = [r for r in ws.iter_rows(min_row=5, values_only=True) if r[0] and not str(r[0]).startswith('-')]
    assert {r[0] for r in filas} == {'CLIENTE UNO (111)', 'YO MISMO (222)'}
    # variaciones en USD y en pesos calculadas (0 en los datos sinteticos)
    assert all(isinstance(r[8], (int, float)) and isinstance(r[9], (int, float)) for r in filas)
    panel = load_workbook(corrida['sbs'] / 'Panel_Patrimonio_Propio.xlsx')['Rendimiento por activo']
    cuentas = {r[0] for r in panel.iter_rows(min_row=5, values_only=True) if r[0] and not str(r[0]).startswith('-')}
    assert 'CLIENTE UNO (111)' not in cuentas and 'YO MISMO (222)' in cuentas


def test_panel_incluye_sbs_propia_y_otras(corrida):
    wb = load_workbook(corrida['sbs'] / 'Panel_Patrimonio_Propio.xlsx')
    plataformas = [r[0] for r in wb['Resumen'].iter_rows(min_row=5, max_col=1, values_only=True)]
    assert plataformas[:3] == ['ExchangeA', 'SBS', 'Total']
    assert 'CLIENTE UNO' not in str([c.value for row in wb['Tenencias'].iter_rows() for c in row])


@pytest.fixture(scope='module')
def recalculado(corrida):
    if not SOFFICE:
        pytest.skip('LibreOffice no instalado')
    libros = [str(corrida['sbs'] / n) for n in
              ('Consolidado_Carteras_SBS.xlsx', 'Fichas_Clientes.xlsx', 'Panel_Patrimonio_Propio.xlsx')]
    salidas = []
    for libro in libros:
        r = subprocess.run([sys.executable, os.path.join(ROOT, 'vendor', 'xlsx_recalc', 'recalc.py'), libro, '170'],
                           capture_output=True, text=True)
        salidas.append(r.stdout)
    return libros, salidas


def test_excel_recalculados_pasan_la_validacion(recalculado):
    libros, salidas = recalculado
    for out in salidas:
        assert '"total_errors": 0' in out, out[-2000:]
    r = subprocess.run([sys.executable, 'validate_workbook.py', *libros], cwd=ROOT, capture_output=True, text=True)
    assert r.returncode == 0, r.stdout


def test_ficha_tiene_rendimiento(corrida):
    wb = load_workbook(corrida['sbs'] / 'Fichas_Clientes.xlsx')
    textos = [c.value for row in wb['Ficha - CLIENTE UNO'].iter_rows(max_col=1) for c in row]
    assert 'Rendimiento y riesgo (USD y pesos)' in textos
    assert 'Rendimiento de la gestion (TWR)' in textos
    fila = textos.index('Rendimiento de la gestion (TWR)') + 1
    ws = wb['Ficha - CLIENTE UNO']
    assert [ws.cell(row=fila - 1, column=c).value for c in (2, 3)] == ['En USD', 'En pesos']
    assert isinstance(ws.cell(row=fila, column=3).value, (int, float))


def test_entregas_un_archivo_por_cliente(corrida, recalculado):
    r = subprocess.run([sys.executable, 'entregas.py'], cwd=ROOT, env=corrida['env'], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    carpetas = list((corrida['sbs'] / 'Entregas').iterdir())
    assert len(carpetas) == 1
    archivos = sorted(p.name for p in carpetas[0].iterdir())
    # la cuenta propia (222) no se exporta
    assert archivos == ['Informe de cartera - CLIENTE UNO - ' + carpetas[0].name + '.xlsx', '_Control_entregas.xlsx']
    wb = load_workbook(carpetas[0] / archivos[0])
    assert wb.sheetnames == ['Informe']
    ws = wb['Informe']
    celdas = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    assert not any(isinstance(v, str) and v.startswith('=') for v in celdas)  # solo valores
    assert 'YO MISMO' not in ' '.join(map(str, celdas))
    assert ws['A2'].value == 'CLIENTE UNO'
    assert len(ws._charts) == 2
    assert any(isinstance(v, str) and v.startswith('Tu cartera pasó de USD') for v in celdas)
    control = load_workbook(carpetas[0] / '_Control_entregas.xlsx')['Control']
    fila = [c.value for c in control[5]]
    assert fila[0] == 'CLIENTE UNO' and fila[1] == '111'
    assert fila[5] > 0 and fila[7] in ('OK', 'Desactualizada: pedir resumen nuevo')
