import json
import os
import re
import datetime as dt
from collections import defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.table import Table, TableStyleInfo

FONT_NAME = 'Arial'
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
HEADER_FONT = Font(name=FONT_NAME, bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(name=FONT_NAME, bold=True, size=14, color='1F4E78')
SUBTITLE_FONT = Font(name=FONT_NAME, italic=True, size=9, color='666666')
NORMAL_FONT = Font(name=FONT_NAME, size=10)
BOLD_FONT = Font(name=FONT_NAME, size=10, bold=True)
THIN = Side(style='thin', color='D9D9D9')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

ARS_FMT = '#,##0 "ARS"'
USD_FMT = '#,##0 "USD"'
PCT_FMT = '0.0%'
PCT_FMT_SIGNED = '+0.0%;-0.0%;0.0%'

ASESOR_NOMBRE = 'Andrés Gianfelici'
ASESOR_EMAIL = 'andresgianfelici@gmail.com'

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
from config import WORK_DIR as WORK, CONSOLIDADO_XLSX as OUTPUT_XLSX, FICHAS_XLSX

df_totals = pd.read_csv(os.path.join(WORK, 'df_totals.csv'), parse_dates=['fecha'])
df_tipo = pd.read_csv(os.path.join(WORK, 'df_tipo.csv'), parse_dates=['fecha'])
df_detalle = pd.read_csv(os.path.join(WORK, 'df_detalle.csv'), parse_dates=['fecha'])

clients = sorted(df_totals['cliente'].unique())
client_com = df_totals.drop_duplicates('cliente').set_index('cliente')['comitente'].to_dict()

wb = Workbook()
wb.remove(wb.active)


def style_header_row(ws, row, ncols, start_col=1):
    for c in range(start_col, start_col + ncols):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER


def autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def add_title(ws, title, subtitle=None):
    ws['A1'] = title
    ws['A1'].font = TITLE_FONT
    if subtitle:
        ws['A2'] = subtitle
        ws['A2'].font = SUBTITLE_FONT


# ---------------------------------------------------------------------------
# 1) Detalle Historico  (raw data: one row per comitente + fecha)
# ---------------------------------------------------------------------------
ws = wb.create_sheet('Detalle Historico')
headers = ['Fecha', 'Comitente', 'Cliente', 'MEP', 'CCL', 'Total ARS', 'Total USD',
           'Posicion Pesos (ARS)', '% en Pesos', 'Posicion USD (ARS equiv.)', '% en USD']
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header_row(ws, 1, len(headers))

df_totals_sorted = df_totals.sort_values(['cliente', 'fecha']).reset_index(drop=True)
for idx, row in df_totals_sorted.iterrows():
    r = idx + 2
    ws.cell(row=r, column=1, value=row['fecha'].date()).number_format = 'DD/MM/YYYY'
    ws.cell(row=r, column=2, value=str(row['comitente']))
    ws.cell(row=r, column=3, value=row['cliente'])
    ws.cell(row=r, column=4, value=row['mep']).number_format = '#,##0'
    ws.cell(row=r, column=5, value=row['ccl']).number_format = '#,##0'
    ws.cell(row=r, column=6, value=row['total_ars']).number_format = ARS_FMT
    ws.cell(row=r, column=7, value=row['total_usd']).number_format = USD_FMT
    ws.cell(row=r, column=8, value=row['pesos_ars']).number_format = ARS_FMT
    ws.cell(row=r, column=9, value=(row['pct_pesos'] or 0) / 100).number_format = PCT_FMT
    ws.cell(row=r, column=10, value=row['usd_pos_ars']).number_format = ARS_FMT
    ws.cell(row=r, column=11, value=(row['pct_usd_pos'] or 0) / 100).number_format = PCT_FMT
    for c in range(1, len(headers) + 1):
        ws.cell(row=r, column=c).font = NORMAL_FONT

n_hist = len(df_totals_sorted)
last_row_hist = n_hist + 1
tbl = Table(displayName='DetalleHistorico', ref=f'A1:K{last_row_hist}')
tbl.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
ws.add_table(tbl)
autosize(ws, [12, 11, 30, 9, 9, 15, 13, 18, 10, 20, 10])
ws.freeze_panes = 'A2'

# ---------------------------------------------------------------------------
# 2) Detalle Tipo Activo (raw data: subtotals per tipo de activo, per report)
# ---------------------------------------------------------------------------
ws2 = wb.create_sheet('Detalle Tipo Activo')
headers2 = ['Fecha', 'Comitente', 'Cliente', 'Moneda', 'Tipo de Activo', 'ARS', 'USD', '% Cartera']
for i, h in enumerate(headers2, start=1):
    ws2.cell(row=1, column=i, value=h)
style_header_row(ws2, 1, len(headers2))

df_tipo_sorted = df_tipo.sort_values(['cliente', 'fecha', 'moneda', 'tipo_activo']).reset_index(drop=True)
for idx, row in df_tipo_sorted.iterrows():
    r = idx + 2
    ws2.cell(row=r, column=1, value=row['fecha'].date()).number_format = 'DD/MM/YYYY'
    ws2.cell(row=r, column=2, value=str(row['comitente']))
    ws2.cell(row=r, column=3, value=row['cliente'])
    ws2.cell(row=r, column=4, value=row['moneda'])
    ws2.cell(row=r, column=5, value=row['tipo_activo'])
    ws2.cell(row=r, column=6, value=row['ars']).number_format = ARS_FMT
    ws2.cell(row=r, column=7, value=row['usd']).number_format = USD_FMT
    ws2.cell(row=r, column=8, value=(row['pct_cartera'] or 0) / 100).number_format = PCT_FMT
    for c in range(1, len(headers2) + 1):
        ws2.cell(row=r, column=c).font = NORMAL_FONT

last_row_tipo = len(df_tipo_sorted) + 1
tbl2 = Table(displayName='DetalleTipoActivo', ref=f'A1:H{last_row_tipo}')
tbl2.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
ws2.add_table(tbl2)
autosize(ws2, [12, 11, 30, 9, 22, 15, 13, 10])
ws2.freeze_panes = 'A2'

# ---------------------------------------------------------------------------
# 3) Detalle Instrumentos (raw data: line items, per report)
# ---------------------------------------------------------------------------
ws3 = wb.create_sheet('Detalle Instrumentos')
headers3 = ['Fecha', 'Comitente', 'Cliente', 'Moneda', 'Tipo de Activo', 'Instrumento',
            'Precio', 'TIR %', 'VN', 'ARS', 'USD', '% Cartera']
for i, h in enumerate(headers3, start=1):
    ws3.cell(row=1, column=i, value=h)
style_header_row(ws3, 1, len(headers3))

df_det_sorted = df_detalle.sort_values(['cliente', 'fecha', 'moneda', 'tipo_activo']).reset_index(drop=True)
for idx, row in df_det_sorted.iterrows():
    r = idx + 2
    ws3.cell(row=r, column=1, value=row['fecha'].date()).number_format = 'DD/MM/YYYY'
    ws3.cell(row=r, column=2, value=str(row['comitente']))
    ws3.cell(row=r, column=3, value=row['cliente'])
    ws3.cell(row=r, column=4, value=row['moneda'])
    ws3.cell(row=r, column=5, value=row['tipo_activo'])
    ws3.cell(row=r, column=6, value=row['instrumento'])
    ws3.cell(row=r, column=7, value=row['precio'])
    ws3.cell(row=r, column=8, value=(row['tir'] / 100) if pd.notna(row['tir']) else None).number_format = PCT_FMT
    ws3.cell(row=r, column=9, value=row['vn'])
    ws3.cell(row=r, column=10, value=row['ars']).number_format = ARS_FMT
    ws3.cell(row=r, column=11, value=row['usd']).number_format = USD_FMT
    ws3.cell(row=r, column=12, value=(row['pct_cartera'] or 0) / 100).number_format = PCT_FMT
    for c in range(1, len(headers3) + 1):
        ws3.cell(row=r, column=c).font = NORMAL_FONT

last_row_det = len(df_det_sorted) + 1
tbl3 = Table(displayName='DetalleInstrumentos', ref=f'A1:L{last_row_det}')
tbl3.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
ws3.add_table(tbl3)
autosize(ws3, [12, 11, 30, 9, 22, 38, 12, 9, 12, 15, 13, 10])
ws3.freeze_panes = 'A2'

# ---------------------------------------------------------------------------
# 4) Evolucion USD (pivot fecha x cliente, formula-driven, + line chart)
# ---------------------------------------------------------------------------
ws4 = wb.create_sheet('Evolucion USD')
add_title(ws4, 'Evolucion del valor de cartera (USD)', 'Total en USD por cliente y fecha de valuacion. Formulas SUMIFS sobre Detalle Historico.')

all_dates = sorted(df_totals_sorted['fecha'].dt.date.unique())
existing_pairs = set(zip(df_totals_sorted['cliente'], df_totals_sorted['fecha'].dt.date))

HDR_ROW = 4
ws4.cell(row=HDR_ROW, column=1, value='Fecha')
for j, cli in enumerate(clients, start=2):
    ws4.cell(row=HDR_ROW, column=j, value=cli)
style_header_row(ws4, HDR_ROW, len(clients) + 1)

for i, d in enumerate(all_dates, start=HDR_ROW + 1):
    ws4.cell(row=i, column=1, value=d).number_format = 'DD/MM/YYYY'
    ws4.cell(row=i, column=1).font = BOLD_FONT
    for j, cli in enumerate(clients, start=2):
        cell = ws4.cell(row=i, column=j)
        if (cli, d) in existing_pairs:
            col_l = get_column_letter(j)
            formula = (f'=SUMIFS(\'Detalle Historico\'!$G:$G,'
                       f'\'Detalle Historico\'!$C:$C,{col_l}${HDR_ROW},'
                       f'\'Detalle Historico\'!$A:$A,$A{i})')
            cell.value = formula
            cell.number_format = USD_FMT
        cell.font = NORMAL_FONT

last_row_evo = HDR_ROW + len(all_dates)
autosize(ws4, [12] + [16] * len(clients))
ws4.freeze_panes = get_column_letter(2) + str(HDR_ROW + 1)

chart = LineChart()
chart.title = 'Evolucion de cartera por cliente (USD)'
chart.style = 2
chart.y_axis.title = 'USD'
chart.x_axis.title = 'Fecha'
chart.height = 16
chart.width = 34
data_ref = Reference(ws4, min_col=2, max_col=len(clients) + 1, min_row=HDR_ROW, max_row=last_row_evo)
cats_ref = Reference(ws4, min_col=1, max_col=1, min_row=HDR_ROW + 1, max_row=last_row_evo)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
for s in chart.series:
    s.smooth = False
    s.marker.symbol = 'none'
ws4.add_chart(chart, f'A{last_row_evo + 3}')

# ---------------------------------------------------------------------------
# 5) Informe Mensual (month-end snapshot per client, formula-driven MoM)
# ---------------------------------------------------------------------------
ws5 = wb.create_sheet('Informe Mensual')
add_title(ws5, 'Informe mensual por cliente', 'Ultimo reporte disponible de cada mes calendario. Variacion % contra el mes anterior (formula).')

# pick, per client, the last available report date within each (year, month)
month_end_rows = []
for cli, g in df_totals_sorted.groupby('cliente'):
    g = g.copy()
    g['ym'] = g['fecha'].dt.to_period('M')
    last_per_month = g.sort_values('fecha').groupby('ym').tail(1)
    for _, row in last_per_month.iterrows():
        month_end_rows.append((cli, row['fecha'].date()))
month_end_rows.sort(key=lambda x: (x[0], x[1]))

HDR5 = 4
headers5 = ['Cliente', 'Comitente', 'Fecha de corte', 'Total ARS', 'Total USD',
            'Var. mensual ARS %', 'Var. mensual USD %']
for i, h in enumerate(headers5, start=1):
    ws5.cell(row=HDR5, column=i, value=h)
style_header_row(ws5, HDR5, len(headers5))

prev_client = None
first_row_of_client = None
for idx, (cli, d) in enumerate(month_end_rows):
    r = HDR5 + 1 + idx
    ws5.cell(row=r, column=1, value=cli)
    ws5.cell(row=r, column=2, value=str(client_com[cli]))
    ws5.cell(row=r, column=3, value=d).number_format = 'DD/MM/YYYY'
    ws5.cell(row=r, column=4, value=(
        f"=SUMIFS('Detalle Historico'!$F:$F,'Detalle Historico'!$C:$C,$A{r},"
        f"'Detalle Historico'!$A:$A,$C{r})"))
    ws5.cell(row=r, column=4).number_format = ARS_FMT
    ws5.cell(row=r, column=5, value=(
        f"=SUMIFS('Detalle Historico'!$G:$G,'Detalle Historico'!$C:$C,$A{r},"
        f"'Detalle Historico'!$A:$A,$C{r})"))
    ws5.cell(row=r, column=5).number_format = USD_FMT

    if cli == prev_client:
        ws5.cell(row=r, column=6, value=f'=IFERROR(D{r}/D{r-1}-1,"")')
        ws5.cell(row=r, column=7, value=f'=IFERROR(E{r}/E{r-1}-1,"")')
    ws5.cell(row=r, column=6).number_format = PCT_FMT_SIGNED
    ws5.cell(row=r, column=7).number_format = PCT_FMT_SIGNED
    for c in range(1, len(headers5) + 1):
        ws5.cell(row=r, column=c).font = NORMAL_FONT
    prev_client = cli

last_row_5 = HDR5 + len(month_end_rows)
green = PatternFill('solid', fgColor='C6EFCE')
red = PatternFill('solid', fgColor='FFC7CE')
for col in ('F', 'G'):
    rng = f'{col}{HDR5+1}:{col}{last_row_5}'
    ws5.conditional_formatting.add(rng, CellIsRule(operator='greaterThan', formula=['0'], fill=green))
    ws5.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0'], fill=red))

autosize(ws5, [30, 11, 14, 15, 13, 16, 16])
ws5.freeze_panes = f'A{HDR5+1}'

# ---------------------------------------------------------------------------
# 6) Composicion Cartera (latest snapshot per client x tipo de activo, + chart)
# ---------------------------------------------------------------------------
ws6 = wb.create_sheet('Composicion Cartera')
add_title(ws6, 'Composicion de cartera por tipo de activo', 'Ultimo reporte disponible de cada cliente. % sobre el total de la cartera.')

tipo_categories = sorted(df_tipo['tipo_activo'].unique())
latest_by_client = df_totals_sorted.sort_values('fecha').groupby('cliente').tail(1).set_index('cliente')['fecha'].dt.date.to_dict()

HDR6 = 4
ws6.cell(row=HDR6, column=1, value='Cliente')
ws6.cell(row=HDR6, column=2, value='Fecha')
for j, tipo in enumerate(tipo_categories, start=3):
    ws6.cell(row=HDR6, column=j, value=tipo)
style_header_row(ws6, HDR6, len(tipo_categories) + 2)

composicion_row_of_client = {cli: HDR6 + 1 + idx for idx, cli in enumerate(clients)}
for i, cli in enumerate(clients, start=HDR6 + 1):
    d = latest_by_client[cli]
    ws6.cell(row=i, column=1, value=cli).font = NORMAL_FONT
    ws6.cell(row=i, column=2, value=d).number_format = 'DD/MM/YYYY'
    ws6.cell(row=i, column=2).font = NORMAL_FONT
    for j, tipo in enumerate(tipo_categories, start=3):
        col_l = get_column_letter(j)
        formula = (f"=SUMIFS('Detalle Tipo Activo'!$H:$H,"
                   f"'Detalle Tipo Activo'!$C:$C,$A{i},"
                   f"'Detalle Tipo Activo'!$A:$A,$B{i},"
                   f"'Detalle Tipo Activo'!$E:$E,{col_l}${HDR6})")
        cell = ws6.cell(row=i, column=j, value=formula)
        cell.number_format = PCT_FMT
        cell.font = NORMAL_FONT

last_row_6 = HDR6 + len(clients)
autosize(ws6, [30, 12] + [20] * len(tipo_categories))
ws6.freeze_panes = f'C{HDR6+1}'

bar = BarChart()
bar.type = 'bar'
bar.grouping = 'stacked'
bar.overlap = 100
bar.title = 'Composicion de cartera por cliente (ultimo dato disponible)'
bar.y_axis.title = 'Cliente'
bar.x_axis.title = '% de cartera'
bar.height = 16
bar.width = 30
data_ref6 = Reference(ws6, min_col=3, max_col=2 + len(tipo_categories), min_row=HDR6, max_row=last_row_6)
cats_ref6 = Reference(ws6, min_col=1, max_col=1, min_row=HDR6 + 1, max_row=last_row_6)
bar.add_data(data_ref6, titles_from_data=True)
bar.set_categories(cats_ref6)
ws6.add_chart(bar, f'A{last_row_6 + 3}')

# ---------------------------------------------------------------------------
# 7) Resumen (dashboard)
# ---------------------------------------------------------------------------
ws7 = wb.create_sheet('Resumen', 0)
add_title(ws7, 'Resumen de carteras SBS', f'Generado a partir de {n_hist} reportes cargados en Detalle Historico. Valores en USD para comparabilidad (el ARS nominal se ve afectado por la devaluacion).')

first_by_client = df_totals_sorted.sort_values('fecha').groupby('cliente').head(1).set_index('cliente')['fecha'].dt.date.to_dict()

HDR7 = 4
headers7 = ['Cliente', 'Comitente', 'Primer reporte', 'Total USD inicial', 'Ultimo reporte',
            'Total USD actual', 'Total ARS actual', 'Var. total USD %', 'Var. ultimo mes USD %']
for i, h in enumerate(headers7, start=1):
    ws7.cell(row=HDR7, column=i, value=h)
style_header_row(ws7, HDR7, len(headers7))

for i, cli in enumerate(clients, start=HDR7 + 1):
    dfirst = first_by_client[cli]
    dlast = latest_by_client[cli]
    ws7.cell(row=i, column=1, value=cli)
    ws7.cell(row=i, column=2, value=str(client_com[cli]))
    ws7.cell(row=i, column=3, value=dfirst).number_format = 'DD/MM/YYYY'
    ws7.cell(row=i, column=4, value=(
        f"=SUMIFS('Detalle Historico'!$G:$G,'Detalle Historico'!$C:$C,$A{i},"
        f"'Detalle Historico'!$A:$A,$C{i})"))
    ws7.cell(row=i, column=4).number_format = USD_FMT
    ws7.cell(row=i, column=5, value=dlast).number_format = 'DD/MM/YYYY'
    ws7.cell(row=i, column=6, value=(
        f"=SUMIFS('Detalle Historico'!$G:$G,'Detalle Historico'!$C:$C,$A{i},"
        f"'Detalle Historico'!$A:$A,$E{i})"))
    ws7.cell(row=i, column=6).number_format = USD_FMT
    ws7.cell(row=i, column=7, value=(
        f"=SUMIFS('Detalle Historico'!$F:$F,'Detalle Historico'!$C:$C,$A{i},"
        f"'Detalle Historico'!$A:$A,$E{i})"))
    ws7.cell(row=i, column=7).number_format = ARS_FMT
    ws7.cell(row=i, column=8, value=f'=IFERROR(F{i}/D{i}-1,"")')
    ws7.cell(row=i, column=8).number_format = PCT_FMT_SIGNED
    ws7.cell(row=i, column=9, value=(
        f'=IFERROR(LOOKUP(2,1/((\'Informe Mensual\'!$A$5:$A$500=$A{i})*'
        f'(\'Informe Mensual\'!$G$5:$G$500<>"")),\'Informe Mensual\'!$G$5:$G$500),"")'))
    ws7.cell(row=i, column=9).number_format = PCT_FMT_SIGNED
    for c in range(1, len(headers7) + 1):
        ws7.cell(row=i, column=c).font = NORMAL_FONT

last_row_7 = HDR7 + len(clients)
for col in ('H', 'I'):
    rng = f'{col}{HDR7+1}:{col}{last_row_7}'
    ws7.conditional_formatting.add(rng, CellIsRule(operator='greaterThan', formula=['0'], fill=green))
    ws7.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0'], fill=red))

autosize(ws7, [30, 11, 13, 15, 13, 15, 15, 14, 16])
ws7.freeze_panes = f'A{HDR7+1}'

legend = [
    'Como usar este archivo:',
    '- Detalle Historico / Detalle Tipo Activo / Detalle Instrumentos: datos crudos extraidos de cada PDF de SBS (una fila por reporte). No editar a mano.',
    '- Para sumar un reporte nuevo: agregar una fila al final de las 3 hojas de Detalle con los mismos datos del PDF; las demas hojas (Resumen, Informe Mensual, Evolucion USD, Composicion Cartera) se recalculan solas.',
    '- Los totales se muestran en USD para que sean comparables en el tiempo: el ARS nominal crece por la devaluacion, no solo por rendimiento real.',
]
for i, line in enumerate(legend):
    c = ws7.cell(row=last_row_7 + 2 + i, column=1, value=line)
    c.font = Font(name=FONT_NAME, size=9, italic=(i == 0), bold=(i == 0), color='555555')

# ---------------------------------------------------------------------------
# 8) Fuentes (documenta el origen de cada indicador comparable)
# ---------------------------------------------------------------------------
with open(os.path.join(WORK, 'fuentes_indicadores.json'), encoding='utf-8') as f:
    fuentes_meta = json.load(f)

wsF = wb.create_sheet('Fuentes')
add_title(wsF, 'Fuentes de los indicadores comparables',
          f"Generado {fuentes_meta['generado']} | rango solicitado {fuentes_meta['rango_solicitado'][0]} a {fuentes_meta['rango_solicitado'][1]}")

headersF = ['Indicador', 'Descripcion', 'Fuente', 'Tipo', 'Frecuencia', 'URL']
for i, h in enumerate(headersF, start=1):
    wsF.cell(row=4, column=i, value=h)
style_header_row(wsF, 4, len(headersF))

FUENTE_LABELS = {'dolar_bna': 'Dolar oficial BNA', 'ipc_indec': 'IPC INDEC',
                 'sp500': 'S&P 500', 'merval': 'S&P Merval'}
for i, (key, meta) in enumerate(fuentes_meta['fuentes'].items(), start=5):
    wsF.cell(row=i, column=1, value=FUENTE_LABELS.get(key, key))
    wsF.cell(row=i, column=2, value=meta['descripcion'])
    wsF.cell(row=i, column=3, value=meta['fuente'])
    wsF.cell(row=i, column=4, value=meta['tipo'])
    wsF.cell(row=i, column=5, value=meta['frecuencia'])
    wsF.cell(row=i, column=6, value=meta['url'])
    for c in range(1, len(headersF) + 1):
        cell = wsF.cell(row=i, column=c)
        cell.font = NORMAL_FONT
        cell.alignment = Alignment(wrap_text=True, vertical='top')
autosize(wsF, [18, 34, 40, 22, 26, 46])
for r in range(5, 5 + len(fuentes_meta['fuentes'])):
    wsF.row_dimensions[r].height = 48

nota = [
    'Metodologia:',
    '- El dolar oficial y el IPC son series primarias (publicadas directamente por el organismo que las calcula).',
    '- El S&P 500 se toma de FRED (Reserva Federal de St. Louis), que redistribuye el dato oficial de S&P Dow Jones Indices.',
    '- El Merval se toma de Yahoo Finance (^MERV) porque BYMA -el administrador oficial del indice- no ofrece descarga',
    '  historica gratuita; se verifico que el valor en tiempo real de Yahoo Finance coincide exactamente con el publicado',
    '  por BYMA (open.bymadata.com.ar) el 2026-08-24. Se lo documenta como espejo, no como fuente primaria.',
    '- "Merval en USD oficial" (hoja Comparativa) es un calculo propio: Merval ARS / Dolar BNA venta. No es un indice publicado.',
]
for i, line in enumerate(nota):
    c = wsF.cell(row=5 + len(fuentes_meta['fuentes']) + 2 + i, column=1, value=line)
    c.font = Font(name=FONT_NAME, size=9, italic=(i == 0), bold=(i == 0), color='555555')

# ---------------------------------------------------------------------------
# 9) Indicadores (datos crudos: diarios + IPC mensual)
# ---------------------------------------------------------------------------
df_dolar = pd.read_csv(os.path.join(WORK, 'dolar_bna.csv'), parse_dates=['fecha'])
df_ipc = pd.read_csv(os.path.join(WORK, 'ipc_indec.csv'), parse_dates=['fecha_fin_mes'])
df_sp500 = pd.read_csv(os.path.join(WORK, 'sp500.csv'), parse_dates=['fecha'])
df_merval = pd.read_csv(os.path.join(WORK, 'merval.csv'), parse_dates=['fecha'])

wsI = wb.create_sheet('Indicadores')
add_title(wsI, 'Indicadores comparables - datos crudos', 'Fuentes y metodologia detallada en la hoja Fuentes. No editar a mano: se regenera con fetch_indicadores.py.')

# Cada serie va en su propio bloque de columnas, contiguo y sin huecos, para que las
# formulas LOOKUP de la hoja Comparativa siempre encuentren el ultimo dato disponible
# (si se mezclaran fechas de series distintas en una sola columna, un feriado bancario
# en una plaza pero no en otra dejaria celdas vacias intercaladas y LOOKUP devolveria 0).
HDRI = 4
BLOCKS = [
    ('Dolar BNA', ['Fecha', 'Compra', 'Venta'], df_dolar, ['compra', 'venta']),
    ('S&P Merval', ['Fecha', 'Merval ARS'], df_merval, ['valor']),
    ('S&P 500', ['Fecha', 'S&P 500'], df_sp500, ['valor']),
]
block_start_col = 1
block_ranges = {}
for title, headers_b, df_b, value_cols in BLOCKS:
    wsI.cell(row=HDRI - 1, column=block_start_col, value=title).font = BOLD_FONT
    for j, h in enumerate(headers_b):
        wsI.cell(row=HDRI, column=block_start_col + j, value=h)
    style_header_row(wsI, HDRI, len(headers_b), start_col=block_start_col)
    df_b_sorted = df_b.sort_values('fecha').reset_index(drop=True)
    for i, row in df_b_sorted.iterrows():
        r = HDRI + 1 + i
        wsI.cell(row=r, column=block_start_col, value=row['fecha'].date()).number_format = 'DD/MM/YYYY'
        for j, vc in enumerate(value_cols, start=1):
            wsI.cell(row=r, column=block_start_col + j, value=row[vc]).number_format = '#,##0.00'
        for j in range(len(headers_b)):
            wsI.cell(row=r, column=block_start_col + j).font = NORMAL_FONT
    last_r = HDRI + len(df_b_sorted)
    date_col_l = get_column_letter(block_start_col)
    block_ranges[title] = {
        h: f"Indicadores!${get_column_letter(block_start_col + j)}${HDRI+1}:${get_column_letter(block_start_col + j)}${last_r}"
        for j, h in enumerate(headers_b)
    }
    block_ranges[title]['_last_row'] = last_r
    block_start_col += len(headers_b) + 1

for col_idx, w in {1: 12, 2: 12, 3: 12, 5: 12, 6: 14, 8: 12, 9: 12}.items():
    wsI.column_dimensions[get_column_letter(col_idx)].width = w
wsI.freeze_panes = f'A{HDRI+1}'

last_row_I = max(v['_last_row'] for v in block_ranges.values())
HDRI2 = last_row_I + 3
wsI.cell(row=HDRI2 - 1, column=1, value='IPC Nacional (INDEC) - mensual').font = BOLD_FONT
headersI2 = ['Periodo', 'Fecha fin de mes', 'Indice IPC (dic-2016=100)', 'Var. mensual %', 'Var. interanual %']
for i, h in enumerate(headersI2, start=1):
    wsI.cell(row=HDRI2, column=i, value=h)
style_header_row(wsI, HDRI2, len(headersI2))
for i, row in df_ipc.iterrows():
    r = HDRI2 + 1 + i
    wsI.cell(row=r, column=1, value=row['periodo'])
    wsI.cell(row=r, column=2, value=row['fecha_fin_mes'].date()).number_format = 'DD/MM/YYYY'
    wsI.cell(row=r, column=3, value=row['indice']).number_format = '#,##0.00'
    if pd.notna(row['var_mensual_pct']):
        wsI.cell(row=r, column=4, value=row['var_mensual_pct'] / 100).number_format = PCT_FMT
    if pd.notna(row['var_interanual_pct']):
        wsI.cell(row=r, column=5, value=row['var_interanual_pct'] / 100).number_format = PCT_FMT
    for c in range(1, len(headersI2) + 1):
        wsI.cell(row=r, column=c).font = NORMAL_FONT
last_row_I2 = HDRI2 + len(df_ipc)

DOLAR_RANGE = block_ranges['Dolar BNA']['Fecha']
DOLAR_VENTA_RANGE = block_ranges['Dolar BNA']['Venta']
MERVAL_DATE_RANGE = block_ranges['S&P Merval']['Fecha']
MERVAL_RANGE = block_ranges['S&P Merval']['Merval ARS']
SP500_DATE_RANGE = block_ranges['S&P 500']['Fecha']
SP500_RANGE = block_ranges['S&P 500']['S&P 500']
IPC_DATE_RANGE = f"Indicadores!$B${HDRI2+1}:$B${last_row_I2}"
IPC_VAL_RANGE = f"Indicadores!$C${HDRI2+1}:$C${last_row_I2}"

# Carga anticipada de Aportes y Retiros: la hoja "Aportes y Retiros" se escribe mas abajo
# (seccion 11), pero la Comparativa (seccion 10) necesita saber cuantas filas va a tener
# esa hoja para poder escribir formulas SUMIFS que la referencien.
ar_path = os.path.join(WORK, 'aportes_retiros.csv')
df_ar = pd.read_csv(ar_path) if os.path.exists(ar_path) else pd.DataFrame(
    columns=['cliente', 'comitente', 'fecha_concertacion', 'fecha_liquidacion', 'disponibilidad',
             'moneda', 'moneda_cuenta', 'tipo_movimiento', 'detalle', 'valor_nominal', 'precio',
             'importe_neto', 'saldo', 'archivo'])
df_ar_disp = df_ar[df_ar['disponibilidad'] == 'Disponible'].copy() if len(df_ar) else df_ar
TIPOS_RELEVANTES = ('aporte', 'retiro', 'renta_amortizacion')
df_detalle_ar = df_ar_disp[df_ar_disp['tipo_movimiento'].isin(TIPOS_RELEVANTES)].copy() if len(df_ar_disp) else df_ar_disp
df_detalle_ar = df_detalle_ar.sort_values(['cliente', 'fecha_concertacion']) if len(df_detalle_ar) else df_detalle_ar
HDRAR = 4
last_row_AR = HDRAR + len(df_detalle_ar)
AR_CLIENTE_RANGE = f"'Aportes y Retiros'!$A${HDRAR+1}:$A${last_row_AR}"
AR_FECHA_RANGE = f"'Aportes y Retiros'!$C${HDRAR+1}:$C${last_row_AR}"
AR_MONEDA_RANGE = f"'Aportes y Retiros'!$D${HDRAR+1}:$D${last_row_AR}"
AR_TIPO_RANGE = f"'Aportes y Retiros'!$E${HDRAR+1}:$E${last_row_AR}"
AR_IMPORTE_RANGE = f"'Aportes y Retiros'!$F${HDRAR+1}:$F${last_row_AR}"
AR_IMPORTE_USD_RANGE = f"'Aportes y Retiros'!$I${HDRAR+1}:$I${last_row_AR}"
AR_IMPORTE_ARS_RANGE = f"'Aportes y Retiros'!$J${HDRAR+1}:$J${last_row_AR}"
HAY_APORTES_RETIROS = len(df_detalle_ar) > 0

# ---------------------------------------------------------------------------
# 10) Comparativa (cada cartera vs. dolar oficial, IPC, Merval y S&P 500)
# ---------------------------------------------------------------------------
wsC = wb.create_sheet('Comparativa')
add_title(wsC, 'Cada cartera vs. indicadores', 'Base 100 = primer reporte de cada cliente. Los valores crudos se buscan por fecha (LOOKUP) en la hoja Indicadores.')

HDRC = 4
headersC = ['Cliente', 'Comitente', 'Fecha', 'Cartera ARS', 'Cartera USD', 'Dolar BNA Venta',
            'IPC Indice', 'Merval ARS', 'Merval USD (calc.)', 'S&P 500',
            'Idx Cartera ARS', 'Idx Cartera USD', 'Idx Dolar BNA', 'Idx IPC',
            'Idx Merval ARS', 'Idx Merval USD', 'Idx S&P 500',
            'Aportes Netos Acum. ARS', 'Aportes Netos Acum. USD (equiv.)',
            'Cartera ARS Ajustada', 'Cartera USD Ajustada',
            'Idx Cartera ARS Ajustada', 'Idx Cartera USD Ajustada']
COL_APORTES_ARS, COL_APORTES_USD, COL_CARTERA_ARS_ADJ, COL_CARTERA_USD_ADJ, COL_IDX_ARS_ADJ, COL_IDX_USD_ADJ = 18, 19, 20, 21, 22, 23
for i, h in enumerate(headersC, start=1):
    wsC.cell(row=HDRC, column=i, value=h)
style_header_row(wsC, HDRC, len(headersC))

rows_c = list(df_totals_sorted[['cliente', 'fecha']].itertuples(index=False))
first_row_of_client = {}
last_row_of_client = {}
comparativa_row_of = {}
for idx, (cli, fecha) in enumerate(rows_c):
    r = HDRC + 1 + idx
    if cli not in first_row_of_client:
        first_row_of_client[cli] = r
    last_row_of_client[cli] = r
    comparativa_row_of[(cli, fecha.date())] = r

for idx, (cli, fecha) in enumerate(rows_c):
    r = HDRC + 1 + idx
    d = fecha.date()
    base_r = first_row_of_client[cli]
    wsC.cell(row=r, column=1, value=cli)
    wsC.cell(row=r, column=2, value=str(client_com[cli]))
    wsC.cell(row=r, column=3, value=d).number_format = 'DD/MM/YYYY'
    wsC.cell(row=r, column=4, value=(
        f"=SUMIFS('Detalle Historico'!$F:$F,'Detalle Historico'!$C:$C,$A{r},'Detalle Historico'!$A:$A,$C{r})"))
    wsC.cell(row=r, column=4).number_format = ARS_FMT
    wsC.cell(row=r, column=5, value=(
        f"=SUMIFS('Detalle Historico'!$G:$G,'Detalle Historico'!$C:$C,$A{r},'Detalle Historico'!$A:$A,$C{r})"))
    wsC.cell(row=r, column=5).number_format = USD_FMT
    wsC.cell(row=r, column=6, value=f"=LOOKUP($C{r},{DOLAR_RANGE},{DOLAR_VENTA_RANGE})")
    wsC.cell(row=r, column=6).number_format = '#,##0.00'
    wsC.cell(row=r, column=7, value=f"=LOOKUP($C{r},{IPC_DATE_RANGE},{IPC_VAL_RANGE})")
    wsC.cell(row=r, column=7).number_format = '#,##0.00'
    wsC.cell(row=r, column=8, value=f"=LOOKUP($C{r},{MERVAL_DATE_RANGE},{MERVAL_RANGE})")
    wsC.cell(row=r, column=8).number_format = '#,##0'
    wsC.cell(row=r, column=9, value=f"=IFERROR(H{r}/F{r},\"\")")
    wsC.cell(row=r, column=9).number_format = USD_FMT
    wsC.cell(row=r, column=10, value=f"=LOOKUP($C{r},{SP500_DATE_RANGE},{SP500_RANGE})")
    wsC.cell(row=r, column=10).number_format = '#,##0.00'
    for col_idx, base_col in ((11, 'D'), (12, 'E'), (13, 'F'), (14, 'G'), (15, 'H'), (16, 'I'), (17, 'J')):
        col_l = get_column_letter(col_idx)
        wsC.cell(row=r, column=col_idx,
                  value=f'=IFERROR({base_col}{r}/{base_col}${base_r}*100,"")')
        wsC.cell(row=r, column=col_idx).number_format = '#,##0.0'

    # Aportes/retiros netos acumulados desde el primer reporte de este cliente (metodo simple:
    # se descuenta el flujo de caja, sin ponderar por tiempo invertido - ver nota mas abajo).
    l_ars, l_usd, l_c_ars, l_c_usd, l_i_ars, l_i_usd = (get_column_letter(c) for c in
        (COL_APORTES_ARS, COL_APORTES_USD, COL_CARTERA_ARS_ADJ, COL_CARTERA_USD_ADJ, COL_IDX_ARS_ADJ, COL_IDX_USD_ADJ))
    if HAY_APORTES_RETIROS:
        wsC.cell(row=r, column=COL_APORTES_ARS, value=(
            f'=SUMIFS({AR_IMPORTE_ARS_RANGE},{AR_CLIENTE_RANGE},$A{r},{AR_TIPO_RANGE},"Aporte",{AR_FECHA_RANGE},">"&$C${base_r},{AR_FECHA_RANGE},"<="&$C{r})'
            f'+SUMIFS({AR_IMPORTE_ARS_RANGE},{AR_CLIENTE_RANGE},$A{r},{AR_TIPO_RANGE},"Retiro",{AR_FECHA_RANGE},">"&$C${base_r},{AR_FECHA_RANGE},"<="&$C{r})'))
        wsC.cell(row=r, column=COL_APORTES_USD, value=(
            f'=SUMIFS({AR_IMPORTE_USD_RANGE},{AR_CLIENTE_RANGE},$A{r},{AR_TIPO_RANGE},"Aporte",{AR_FECHA_RANGE},">"&$C${base_r},{AR_FECHA_RANGE},"<="&$C{r})'
            f'+SUMIFS({AR_IMPORTE_USD_RANGE},{AR_CLIENTE_RANGE},$A{r},{AR_TIPO_RANGE},"Retiro",{AR_FECHA_RANGE},">"&$C${base_r},{AR_FECHA_RANGE},"<="&$C{r})'))
    else:
        wsC.cell(row=r, column=COL_APORTES_ARS, value=0)
        wsC.cell(row=r, column=COL_APORTES_USD, value=0)
    wsC.cell(row=r, column=COL_APORTES_ARS).number_format = ARS_FMT
    wsC.cell(row=r, column=COL_APORTES_USD).number_format = USD_FMT
    wsC.cell(row=r, column=COL_CARTERA_ARS_ADJ, value=f'=D{r}-{l_ars}{r}')
    wsC.cell(row=r, column=COL_CARTERA_ARS_ADJ).number_format = ARS_FMT
    wsC.cell(row=r, column=COL_CARTERA_USD_ADJ, value=f'=E{r}-{l_usd}{r}')
    wsC.cell(row=r, column=COL_CARTERA_USD_ADJ).number_format = USD_FMT
    wsC.cell(row=r, column=COL_IDX_ARS_ADJ, value=f'=IFERROR({l_c_ars}{r}/{l_c_ars}${base_r}*100,"")')
    wsC.cell(row=r, column=COL_IDX_ARS_ADJ).number_format = '#,##0.0'
    wsC.cell(row=r, column=COL_IDX_USD_ADJ, value=f'=IFERROR({l_c_usd}{r}/{l_c_usd}${base_r}*100,"")')
    wsC.cell(row=r, column=COL_IDX_USD_ADJ).number_format = '#,##0.0'

    for c in range(1, len(headersC) + 1):
        wsC.cell(row=r, column=c).font = NORMAL_FONT

last_row_C = HDRC + len(rows_c)
autosize(wsC, [26, 11, 12, 15, 13, 14, 11, 14, 16, 12, 13, 13, 12, 10, 13, 13, 12, 16, 18, 16, 16, 14, 14])
wsC.freeze_panes = f'D{HDRC+1}'

notaC = [
    'Como leer esta hoja:',
    '- Las columnas "Idx ..." valen 100 en el primer reporte de ese cliente; un valor de 130 significa +30% acumulado desde ahi.',
    '- "Cartera USD" usa el MEP/CCL de cada reporte de SBS (dolar financiero); "Dolar BNA Venta" es el oficial minorista - son series distintas a proposito.',
    '- "Merval USD (calc.)" = Merval ARS / Dolar BNA Venta: mide el rendimiento en dolares oficiales de las acciones argentinas, para comparar contra la cartera.',
    '- Las columnas SIN "Ajustada" NO descuentan aportes ni retiros: una suba de "Idx Cartera" puede deberse en parte a un aporte, no solo a rendimiento.',
    '- Las columnas "... Ajustada": a la cartera de cada fecha se le resta el aporte neto acumulado desde el primer reporte de ese cliente (aportes de la hoja',
    '  "Aportes y Retiros", metodo simple: NO pondera por cuanto tiempo estuvo cada aporte invertido, a diferencia de TWR/Dietz Modificado o TIR).',
    '  Los aportes/retiros en pesos se convierten a USD con el Dolar BNA Venta del dia de cada movimiento (misma fuente que la hoja Indicadores).',
    '  Si un cliente no tiene archivo de cuenta corriente cargado todavia, estas columnas quedan en 0 (osea, igual a las columnas sin ajustar).',
]
for i, line in enumerate(notaC):
    c = wsC.cell(row=last_row_C + 2 + i, column=1, value=line)
    c.font = Font(name=FONT_NAME, size=9, italic=(i == 0), bold=(i == 0), color='555555')

# ---------------------------------------------------------------------------
# 11) Aportes y Retiros (movimientos de cuenta corriente, cuando hay archivos "resumen-*.xlsx")
# ---------------------------------------------------------------------------
wsAR = wb.create_sheet('Aportes y Retiros')
add_title(wsAR, 'Aportes y retiros de cuenta corriente',
          'Origen: archivos "resumen-*.xlsx" exportados de SBS/QuickTrade, uno por cliente. Se detectan solo movimientos de dinero disponible.')

headersAR = ['Cliente', 'Comitente', 'Fecha', 'Moneda', 'Tipo', 'Importe', 'Detalle', 'Archivo', 'Importe USD equiv.',
             'Importe ARS equiv.']
for i, h in enumerate(headersAR, start=1):
    wsAR.cell(row=HDRAR, column=i, value=h)
style_header_row(wsAR, HDRAR, len(headersAR))

TIPO_LABEL = {'aporte': 'Aporte', 'retiro': 'Retiro', 'renta_amortizacion': 'Renta / Amortizacion'}
for i, (_, row) in enumerate(df_detalle_ar.iterrows()):
    r = HDRAR + 1 + i
    wsAR.cell(row=r, column=1, value=row['cliente'])
    wsAR.cell(row=r, column=2, value=str(row['comitente']))
    wsAR.cell(row=r, column=3, value=dt.datetime.strptime(row['fecha_concertacion'], '%Y-%m-%d').date()).number_format = 'DD/MM/YYYY'
    wsAR.cell(row=r, column=4, value=row['moneda'])
    wsAR.cell(row=r, column=5, value=TIPO_LABEL.get(row['tipo_movimiento'], row['tipo_movimiento']))
    wsAR.cell(row=r, column=6, value=row['importe_neto']).number_format = '#,##0.00'
    wsAR.cell(row=r, column=7, value=row['detalle'])
    wsAR.cell(row=r, column=8, value=row['archivo'])
    wsAR.cell(row=r, column=9, value=(
        f'=IF(D{r}="USD",F{r},IFERROR(F{r}/LOOKUP(C{r},{DOLAR_RANGE},{DOLAR_VENTA_RANGE}),""))'))
    wsAR.cell(row=r, column=9).number_format = '#,##0.00'
    # Mismo flujo expresado en pesos: un aporte en dolares tambien es plata que entra a la
    # cartera medida en pesos (si no, el rendimiento en ARS lo cuenta como ganancia).
    wsAR.cell(row=r, column=10, value=(
        f'=IF(D{r}="ARS",F{r},IFERROR(F{r}*LOOKUP(C{r},{DOLAR_RANGE},{DOLAR_VENTA_RANGE}),""))'))
    wsAR.cell(row=r, column=10).number_format = '#,##0.00'
    for c in range(1, len(headersAR) + 1):
        wsAR.cell(row=r, column=c).font = NORMAL_FONT
last_row_AR = HDRAR + len(df_detalle_ar)
if len(df_detalle_ar):
    tblAR = Table(displayName='AportesRetiros', ref=f'A{HDRAR}:J{last_row_AR}')
    tblAR.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
    wsAR.add_table(tblAR)
autosize(wsAR, [26, 11, 12, 8, 20, 15, 55, 24, 16, 16])
wsAR.freeze_panes = f'A{HDRAR+1}'

# resumen por cliente+moneda, a la derecha, formula-driven (SUMIFS sobre el detalle de arriba)
pares_cliente_moneda = sorted(set(zip(df_detalle_ar['cliente'], df_detalle_ar['moneda']))) if len(df_detalle_ar) else []
HDRAR2 = HDRAR
SUMMARY_COL = len(headersAR) + 2  # deja una columna en blanco de separacion
headersAR2 = ['Cliente', 'Moneda', 'Total Aportes', 'Total Retiros', 'Neto Aportes-Retiros', 'Renta/Amortizacion recibida']
for i, h in enumerate(headersAR2):
    wsAR.cell(row=HDRAR2, column=SUMMARY_COL + i, value=h)
style_header_row(wsAR, HDRAR2, len(headersAR2), start_col=SUMMARY_COL)
for i, (cli, moneda) in enumerate(pares_cliente_moneda):
    r = HDRAR2 + 1 + i
    cl = get_column_letter
    wsAR.cell(row=r, column=SUMMARY_COL, value=cli)
    wsAR.cell(row=r, column=SUMMARY_COL + 1, value=moneda)
    wsAR.cell(row=r, column=SUMMARY_COL + 2, value=(
        f"=SUMIFS($F${HDRAR+1}:$F${last_row_AR},$A${HDRAR+1}:$A${last_row_AR},{cl(SUMMARY_COL)}{r},"
        f"$D${HDRAR+1}:$D${last_row_AR},{cl(SUMMARY_COL+1)}{r},$E${HDRAR+1}:$E${last_row_AR},\"Aporte\")"))
    wsAR.cell(row=r, column=SUMMARY_COL + 3, value=(
        f"=SUMIFS($F${HDRAR+1}:$F${last_row_AR},$A${HDRAR+1}:$A${last_row_AR},{cl(SUMMARY_COL)}{r},"
        f"$D${HDRAR+1}:$D${last_row_AR},{cl(SUMMARY_COL+1)}{r},$E${HDRAR+1}:$E${last_row_AR},\"Retiro\")"))
    wsAR.cell(row=r, column=SUMMARY_COL + 4, value=f"={cl(SUMMARY_COL+2)}{r}+{cl(SUMMARY_COL+3)}{r}")
    wsAR.cell(row=r, column=SUMMARY_COL + 5, value=(
        f"=SUMIFS($F${HDRAR+1}:$F${last_row_AR},$A${HDRAR+1}:$A${last_row_AR},{cl(SUMMARY_COL)}{r},"
        f"$D${HDRAR+1}:$D${last_row_AR},{cl(SUMMARY_COL+1)}{r},$E${HDRAR+1}:$E${last_row_AR},\"Renta / Amortizacion\")"))
    for c in range(SUMMARY_COL, SUMMARY_COL + len(headersAR2)):
        cell = wsAR.cell(row=r, column=c)
        cell.font = NORMAL_FONT
        if c >= SUMMARY_COL + 2:
            cell.number_format = '#,##0.00'
for i, w in enumerate([26, 8, 16, 16, 18, 20]):
    wsAR.column_dimensions[get_column_letter(SUMMARY_COL + i)].width = w

notaAR = [
    'Como leer esta hoja:',
    '- "Aporte" / "Retiro": movimientos de "Recibo de Cobro" / "Comprobante de Pago" en la cuenta corriente (dinero que entra o sale del comitente).',
    '- "Renta / Amortizacion": pagos de cupones y amortizaciones de bonos en cartera - es rendimiento, no aporte ni retiro.',
    '- No incluye compraventa de instrumentos, cauciones ni movimientos internos de suscripcion/rescate de FCI (no cambian la plata total del cliente).',
    '- Para sumar un cliente nuevo: exportar su "resumen-....xlsx" desde QuickTrade y dejarlo en la carpeta reportes; el pipeline lo detecta solo.',
]
nota_row = max(last_row_AR, HDRAR2 + len(pares_cliente_moneda)) + 2
for i, line in enumerate(notaAR):
    c = wsAR.cell(row=nota_row + i, column=1, value=line)
    c.font = Font(name=FONT_NAME, size=9, italic=(i == 0), bold=(i == 0), color='555555')

# ---------------------------------------------------------------------------
# 12) Ficha de cliente (factsheet, una hoja por cliente, para reuniones / enviar)
# ---------------------------------------------------------------------------
KPI_FILL = PatternFill('solid', fgColor='EDF2F8')
KPI_LABEL_FONT = Font(name=FONT_NAME, size=8.5, color='5B6B7C')
KPI_VALUE_FONT = Font(name=FONT_NAME, size=14, bold=True, color='1F4E78')
SECTION_FONT = Font(name=FONT_NAME, size=12, bold=True, color='1F4E78')
CLIENT_NAME_FONT = Font(name=FONT_NAME, size=18, bold=True, color='1F4E78')


def safe_sheet_name(name):
    clean = re.sub(r'[\[\]\*\?/\\:]', '', name)
    return ('Ficha - ' + clean)[:31]


def kpi_card(ws, row, col, label, formula_or_value, number_format, is_formula=True):
    lbl = ws.cell(row=row, column=col, value=label)
    lbl.font = KPI_LABEL_FONT
    lbl.fill = KPI_FILL
    val = ws.cell(row=row + 1, column=col, value=formula_or_value)
    val.font = KPI_VALUE_FONT
    val.fill = KPI_FILL
    val.number_format = number_format
    for rr in (row, row + 1):
        for cc in (col, col + 1):
            ws.cell(row=rr, column=cc).fill = KPI_FILL
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)


# Metricas de rendimiento.py (si corrio): van a la hoja Rendimiento y a un resumen en cada ficha.
REND_PATH = os.path.join(WORK, 'rendimiento.csv')
HAY_RENDIMIENTO = os.path.exists(REND_PATH)
if HAY_RENDIMIENTO:
    df_rend = pd.read_csv(REND_PATH, dtype={'cuenta': str})
    df_rend = df_rend[df_rend['plataforma'] == 'SBS']
    rend_by_com = {str(r['cuenta']): r for _, r in df_rend.iterrows()}
else:
    rend_by_com = {}


def rend_para_ficha(com):
    """Metricas del cliente para la ficha, o None si faltan o son dudosas (ej. aportes sin cargar)."""
    r = rend_by_com.get(str(com))
    if r is None:
        return None
    val = lambda k: None if pd.isna(r.get(k)) else float(r[k])
    m = {k: val(k) for k in ('twr', 'xirr', 'rend_simple', 'volatilidad_anual', 'max_drawdown', 'dias',
                             'dolar_bna', 'ipc', 'merval_usd', 'sp500',
                             'twr_ars', 'xirr_ars', 'real_ipc', 'dolar_mep', 'merval_ars')}
    if m['twr'] is None or (m['rend_simple'] or 0) > 1 or (m['twr'] or 0) > 1 or (m['max_drawdown'] or 0) <= -0.9:
        return None
    return m


def ficha_rendimiento(ws, y, com):
    """Bloque 'Rendimiento y riesgo' de la ficha (valores de rendimiento.py). Devuelve la fila siguiente."""
    m = rend_para_ficha(com)
    if not m:
        return y
    ws.cell(row=y, column=1, value='Rendimiento y riesgo (USD y pesos)').font = SECTION_FONT
    y += 1
    ws.cell(row=y, column=1, value=(
        'Rendimiento de la gestion: sin el efecto de cuando entra o sale plata. '
        'Comparado con los indicadores en el mismo periodo.')).font = SUBTITLE_FONT
    y += 1
    un_ano = (m['dias'] or 0) >= 365
    # (etiqueta, en USD, en pesos)
    filas = [
        ('Rendimiento de la gestion (TWR)', m['twr'], m['twr_ars']),
        ('Tasa anual segun tus aportes (XIRR)', m['xirr'] if un_ano else None, m['xirr_ars'] if un_ano else None),
        ('En pesos, descontada la inflacion', None, m['real_ipc']),
        ('Volatilidad anual', m['volatilidad_anual'], None),
        ('Caida maxima desde un pico', m['max_drawdown'], None),
        ('Dolar MEP', None, m['dolar_mep']),
        ('Dolar oficial BNA', None, m['dolar_bna']),
        ('Inflacion (IPC)', None, m['ipc']),
        ('Merval', m['merval_usd'], m['merval_ars']),
        ('S&P 500', m['sp500'], None),
    ]
    for j, h in enumerate(['', 'En USD', 'En pesos']):
        ws.cell(row=y, column=1 + j, value=h)
    style_header_row(ws, y, 3, start_col=1)
    y += 1
    for label, v_usd, v_ars in filas:
        if v_usd is None and v_ars is None:
            continue
        ws.cell(row=y, column=1, value=label).font = NORMAL_FONT
        for col, v in ((2, v_usd), (3, v_ars)):
            if v is None:
                continue
            c = ws.cell(row=y, column=col, value=v)
            c.number_format = PCT_FMT if label == 'Volatilidad anual' else PCT_FMT_SIGNED
            c.font = NORMAL_FONT
        y += 1
    return y + 2


def fecha_txt(ref):
    """dd/mm/aaaa sin TEXT(): los codigos de fecha de TEXT dependen del idioma (AAAA en Excel en
    castellano es el dia de la semana en LibreOffice en ingles), asi que se arma con DIA/MES/ANO."""
    return f'TEXT(DAY({ref}),"00")&"/"&TEXT(MONTH({ref}),"00")&"/"&YEAR({ref})'


def build_factsheet(cliente):
    com = client_com[cliente]
    ws = wb.create_sheet(safe_sheet_name(cliente))
    tiene_flujos = cliente in set(df_detalle_ar['cliente']) if HAY_APORTES_RETIROS else False
    fr, lr = client_row_range[cliente]

    ws.cell(row=1, column=1, value='INFORME DE CARTERA').font = Font(name=FONT_NAME, size=10, bold=True, color='8C8C8C')
    ws.cell(row=2, column=1, value=cliente).font = CLIENT_NAME_FONT
    # celda ancla: el nombre del cliente tal como aparece en Resumen/Comparativa/etc,
    # todas las formulas de esta hoja hacen MATCH/SUMIFS contra este valor.
    ws.cell(row=3, column=1, value=(
        f"Comitente {com}   |   Generado el {dt.date.today().strftime('%d/%m/%Y')}   |   "
        f"Fuente: reportes semanales SBS + cuenta corriente QuickTrade"
    )).font = SUBTITLE_FONT

    y = 5

    # --- Resumen en una frase --------------------------------------------------
    # Traduce los numeros de las tarjetas de abajo a una sola oracion en lenguaje llano,
    # para que no dependa de que el cliente sepa leer "rendimiento ajustado" o un indice
    # base 100 por su cuenta.
    rend_col = get_column_letter(COL_IDX_USD_ADJ)
    ipc_col = get_column_letter(14)
    dolar_col = get_column_letter(13)
    resumen_formula = (
        f'="Tu cartera pasó de USD "&TEXT(Comparativa!E{fr},"#,##0")&" a USD "&TEXT(Comparativa!E{lr},"#,##0")'
        f'&" entre el "&{fecha_txt(f"Comparativa!C{fr}")}&" y el "&{fecha_txt(f"Comparativa!C{lr}")}'
        f'&", un rendimiento {"ajustado por aportes y retiros " if tiene_flujos else ""}de "'
        f'&TEXT(Comparativa!{rend_col}{lr}/100-1,"+0.0%;-0.0%")'
        f'&". En el mismo período, la inflación (IPC) acumulada fue "&TEXT(Comparativa!{ipc_col}{lr}/100-1,"+0.0%;-0.0%")'
        f'&" y el dólar oficial subió "&TEXT(Comparativa!{dolar_col}{lr}/100-1,"+0.0%;-0.0%")&"."'
    )
    ws.merge_cells(start_row=y, start_column=1, end_row=y + 1, end_column=8)
    resumen_cell = ws.cell(row=y, column=1, value=resumen_formula)
    resumen_cell.font = Font(name=FONT_NAME, size=11, italic=True, color='1F4E78')
    resumen_cell.alignment = Alignment(wrap_text=True, vertical='center')
    resumen_cell.fill = KPI_FILL
    for cc in range(1, 9):
        ws.cell(row=y, column=cc).fill = KPI_FILL
        ws.cell(row=y + 1, column=cc).fill = KPI_FILL
    y += 3

    # --- KPIs ---------------------------------------------------------------
    kpi_card(ws, y, 1, 'VALOR ACTUAL (USD)', "=INDEX(Resumen!$F:$F,MATCH($A$2,Resumen!$A:$A,0))", USD_FMT)
    kpi_card(ws, y, 3, 'VALOR ACTUAL (ARS)', "=INDEX(Resumen!$G:$G,MATCH($A$2,Resumen!$A:$A,0))", ARS_FMT)
    kpi_card(ws, y, 5, 'RENDIMIENTO DESDE INICIO (USD, AJUSTADO)',
             f"=IFERROR(Comparativa!${get_column_letter(COL_IDX_USD_ADJ)}${lr}/100-1,\"\")", PCT_FMT_SIGNED)
    kpi_card(ws, y, 7, 'RENDIMIENTO DESDE INICIO (ARS, AJUSTADO)',
             f"=IFERROR(Comparativa!${get_column_letter(COL_IDX_ARS_ADJ)}${lr}/100-1,\"\")", PCT_FMT_SIGNED)
    y += 3
    kpi_card(ws, y, 1, 'RENDIMIENTO ULTIMO MES (USD)', "=INDEX(Resumen!$I:$I,MATCH($A$2,Resumen!$A:$A,0))", PCT_FMT_SIGNED)
    kpi_card(ws, y, 3, 'RENDIMIENTO ULTIMO MES (ARS)', (
        '=IFERROR(LOOKUP(2,1/((\'Informe Mensual\'!$A$5:$A$500=$A$2)*'
        '(\'Informe Mensual\'!$F$5:$F$500<>"")),\'Informe Mensual\'!$F$5:$F$500),"")'
    ), PCT_FMT_SIGNED)
    kpi_card(ws, y, 5, 'PRIMER REPORTE ANALIZADO', f"=Comparativa!$C${fr}", 'DD/MM/YYYY')
    kpi_card(ws, y, 7, 'ULTIMO REPORTE ANALIZADO', f"=Comparativa!$C${lr}", 'DD/MM/YYYY')
    y += 3

    # --- Aportes y retiros ----------------------------------------------------
    if tiene_flujos:
        ws.cell(row=y, column=1, value='Aportes y retiros').font = SECTION_FONT
        y += 1
        ws.cell(row=y, column=1, value=(
            'El rendimiento "ajustado" de arriba descuenta el neto de aportes/retiros solo desde el primer reporte '
            'analizado (no todo el historial de la cuenta).'
        )).font = SUBTITLE_FONT
        y += 1
        for j, h in enumerate(['', 'Aporto', 'Retiro', 'Neto']):
            ws.cell(row=y, column=1 + j, value=h)
        style_header_row(ws, y, 4, start_col=1)
        y += 1
        ventana_crit = f'{AR_FECHA_RANGE},">"&Comparativa!$C${fr}'
        filas_ar = [
            ('Desde el primer reporte analizado - ARS', 'ARS', ventana_crit),
            ('Desde el primer reporte analizado - USD', 'USD', ventana_crit),
            ('Historico completo de la cuenta - ARS', 'ARS', None),
            ('Historico completo de la cuenta - USD', 'USD', None),
        ]
        for label, moneda, extra_crit in filas_ar:
            ws.cell(row=y, column=1, value=label).font = NORMAL_FONT
            base_crit = f'{AR_CLIENTE_RANGE},$A$2,{AR_MONEDA_RANGE},"{moneda}"'
            crit = base_crit + (',' + extra_crit if extra_crit else '')
            f_aporte = f'SUMIFS({AR_IMPORTE_RANGE},{crit},{AR_TIPO_RANGE},"Aporte")'
            f_retiro = f'SUMIFS({AR_IMPORTE_RANGE},{crit},{AR_TIPO_RANGE},"Retiro")'
            ws.cell(row=y, column=2, value=f'={f_aporte}').number_format = ARS_FMT if moneda == 'ARS' else USD_FMT
            ws.cell(row=y, column=3, value=f'={f_retiro}').number_format = ARS_FMT if moneda == 'ARS' else USD_FMT
            ws.cell(row=y, column=4, value=f'=B{y}+C{y}').number_format = ARS_FMT if moneda == 'ARS' else USD_FMT
            for c in (2, 3, 4):
                ws.cell(row=y, column=c).font = NORMAL_FONT
            y += 1
        y += 1

    # --- Evolucion mensual vs indicadores (grafico de barras) -----------------
    ws.cell(row=y, column=1, value='Evolucion mensual vs. indicadores (base 100 = primer reporte)').font = SECTION_FONT
    y += 1
    ws.cell(row=y, column=1, value=(
        '"Cartera" ya descuenta aportes/retiros cuando hay datos de cuenta corriente. Un valor de 130 = +30% acumulado.'
    )).font = SUBTITLE_FONT
    y += 1

    meses_cliente = [(cli, f) for cli, f in month_end_rows if cli == cliente]
    mrow0 = y
    mheaders = ['Fecha', 'Cartera', 'Dolar BNA', 'IPC (inflacion)']
    for j, h in enumerate(mheaders):
        ws.cell(row=y, column=1 + j, value=h)
    style_header_row(ws, y, len(mheaders), start_col=1)
    y += 1
    idx_cartera_col = get_column_letter(COL_IDX_USD_ADJ if tiene_flujos else 12)
    idx_dolar_col = get_column_letter(13)
    idx_ipc_col = get_column_letter(14)
    for cli, fecha in meses_cliente:
        src_row = comparativa_row_of[(cli, fecha)]
        ws.cell(row=y, column=1, value=fecha).number_format = 'MM/YYYY'
        ws.cell(row=y, column=2, value=f'=Comparativa!${idx_cartera_col}${src_row}').number_format = '#,##0'
        ws.cell(row=y, column=3, value=f'=Comparativa!${idx_dolar_col}${src_row}').number_format = '#,##0'
        ws.cell(row=y, column=4, value=f'=Comparativa!${idx_ipc_col}${src_row}').number_format = '#,##0'
        for c in range(1, 5):
            ws.cell(row=y, column=c).font = NORMAL_FONT
        y += 1
    mrow_last = y - 1

    bar = BarChart()
    bar.type = 'col'
    bar.grouping = 'clustered'
    bar.style = 10
    bar.y_axis.title = 'Indice (base 100)'
    bar.x_axis.title = 'Mes'
    bar.height = 9
    bar.width = 18
    bar_data = Reference(ws, min_col=2, max_col=4, min_row=mrow0, max_row=mrow_last)
    bar_cats = Reference(ws, min_col=1, max_col=1, min_row=mrow0 + 1, max_row=mrow_last)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(bar_cats)
    ws.add_chart(bar, f'F{mrow0}')
    y = max(mrow_last, mrow0 + 19) + 2

    # --- Composicion de cartera -----------------------------------------------
    ws.cell(row=y, column=1, value=f'Composicion de cartera ({latest_by_client[cliente].strftime("%d/%m/%Y")})').font = SECTION_FONT
    y += 1
    comp_r = composicion_row_of_client[cliente]
    comp_row0 = y
    for i, tipo in enumerate(tipo_categories):
        col_l = get_column_letter(3 + i)
        rr = comp_row0 + i
        ws.cell(row=rr, column=1, value=tipo).font = NORMAL_FONT
        cell = ws.cell(row=rr, column=2, value=f"='Composicion Cartera'!{col_l}{comp_r}")
        cell.number_format = PCT_FMT
        cell.font = NORMAL_FONT
    comp_last = comp_row0 + len(tipo_categories) - 1

    pie = PieChart()
    pie.height = 8.5
    pie.width = 12
    pie_data = Reference(ws, min_col=2, max_col=2, min_row=comp_row0, max_row=comp_last)
    pie_cats = Reference(ws, min_col=1, max_col=1, min_row=comp_row0, max_row=comp_last)
    pie.add_data(pie_data)
    pie.set_categories(pie_cats)
    ws.add_chart(pie, f'D{comp_row0 - 1}')
    y = max(comp_last, comp_row0 + 16) + 2

    # --- Principales tenencias -------------------------------------------------
    ws.cell(row=y, column=1, value='Principales tenencias').font = SECTION_FONT
    y += 1
    fecha_ultima = latest_by_client[cliente]
    top = (df_detalle[(df_detalle['cliente'] == cliente) & (df_detalle['fecha'].dt.date == fecha_ultima)]
           .sort_values('pct_cartera', ascending=False).head(8))
    theaders = ['Instrumento', 'Tipo de Activo', '% Cartera', 'USD']
    for i, h in enumerate(theaders):
        ws.cell(row=y, column=1 + i, value=h)
    style_header_row(ws, y, len(theaders), start_col=1)
    y += 1
    for _, row in top.iterrows():
        # nombre completo (sin truncar): la formula de al lado hace match exacto contra
        # 'Detalle Instrumentos', un recorte acá lo rompería silenciosamente (-> 0).
        ws.cell(row=y, column=1, value=str(row['instrumento'])).font = NORMAL_FONT
        ws.cell(row=y, column=2, value=row['tipo_activo']).font = NORMAL_FONT
        c1 = ws.cell(row=y, column=3, value=(
            f"=SUMIFS('Detalle Instrumentos'!$L:$L,'Detalle Instrumentos'!$C:$C,$A$2,"
            f"'Detalle Instrumentos'!$A:$A,DATE({fecha_ultima.year},{fecha_ultima.month},{fecha_ultima.day}),"
            f"'Detalle Instrumentos'!$F:$F,A{y})"))
        c1.number_format = PCT_FMT
        c1.font = NORMAL_FONT
        c2 = ws.cell(row=y, column=4, value=(
            f"=SUMIFS('Detalle Instrumentos'!$K:$K,'Detalle Instrumentos'!$C:$C,$A$2,"
            f"'Detalle Instrumentos'!$A:$A,DATE({fecha_ultima.year},{fecha_ultima.month},{fecha_ultima.day}),"
            f"'Detalle Instrumentos'!$F:$F,A{y})"))
        c2.number_format = USD_FMT
        c2.font = NORMAL_FONT
        y += 1
    y += 2

    y = ficha_rendimiento(ws, y, com)

    footer = [
        'Rentabilidades pasadas no garantizan rentabilidades futuras. Este informe es a titulo informativo y no constituye asesoramiento financiero',
        'ni una recomendacion de inversion.',
        'Fuentes: reportes semanales de cartera SBS, cuenta corriente QuickTrade, dolar oficial BNA, IPC INDEC, FRED (S&P 500), Yahoo Finance (Merval).',
        'Ver hoja "Fuentes" para el detalle de cada indicador. Este informe se genera automaticamente; cualquier diferencia con el estado de cuenta',
        'original de SBS/QuickTrade debe resolverse contra ese documento, que es la fuente primaria.',
    ]
    for i, line in enumerate(footer):
        c = ws.cell(row=y + i, column=1, value=line)
        c.font = Font(name=FONT_NAME, size=8, italic=True, color='999999')
    y += len(footer) + 1
    firma = ws.cell(row=y, column=1, value=f'Preparado por {ASESOR_NOMBRE} — {ASESOR_EMAIL}')
    firma.font = Font(name=FONT_NAME, size=9, bold=True, color='1F4E78')

    autosize(ws, [36, 15, 15, 15, 15, 15, 15, 15])
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    return ws.title


client_row_range = {cli: (first_row_of_client[cli], last_row_of_client[cli]) for cli in clients}

factsheet_sheet_names = []
for cliente_fs in clients:
    factsheet_sheet_names.append(build_factsheet(cliente_fs))

# tab colors
# ---------------------------------------------------------------------------
# 13) Rendimiento (metricas de rendimiento.py; valores calculados en Python, no formulas:
#     TWR y drawdown encadenan tramos y XIRR necesita una busqueda numerica)
# ---------------------------------------------------------------------------
if HAY_RENDIMIENTO:
    wsR = wb.create_sheet('Rendimiento')
    add_title(wsR, 'Rendimiento y riesgo por cliente (USD y pesos)',
              'Desde el primer hasta el ultimo reporte de cada cliente. Calculado por rendimiento.py; ver notas al pie.')
    HDRR = 4
    rend_cols = [
        ('Cliente', 'titular', None, 28), ('Comitente', 'cuenta', None, 11),
        ('Desde', 'desde', 'dd/mm/yyyy', 11), ('Hasta', 'hasta', 'dd/mm/yyyy', 11),
        ('Reportes', 'fotos', '0', 9), ('Valor inicial USD', 'valor_inicial_usd', USD_FMT, 13),
        ('Valor final USD', 'valor_final_usd', USD_FMT, 13), ('Aportes netos USD', 'aportes_netos_usd', USD_FMT, 13),
        ('Resultado USD', 'resultado_usd', USD_FMT, 13), ('Simple ajustado USD', 'rend_simple', PCT_FMT_SIGNED, 10),
        ('TWR USD', 'twr', PCT_FMT_SIGNED, 10), ('TWR anual USD', 'twr_anual', PCT_FMT_SIGNED, 10),
        ('XIRR anual USD', 'xirr', PCT_FMT_SIGNED, 10), ('Volatilidad anual', 'volatilidad_anual', PCT_FMT, 11),
        ('Caida maxima', 'max_drawdown', PCT_FMT_SIGNED, 10), ('Rend. / riesgo', 'rend_riesgo', '0.00', 9),
        ('Dolar BNA', 'dolar_bna', PCT_FMT_SIGNED, 10), ('IPC', 'ipc', PCT_FMT_SIGNED, 10),
        ('Merval USD', 'merval_usd', PCT_FMT_SIGNED, 10), ('S&P 500', 'sp500', PCT_FMT_SIGNED, 10),
        # --- lo mismo en pesos ---
        ('Valor inicial ARS', 'valor_inicial_ars', ARS_FMT, 15), ('Valor final ARS', 'valor_final_ars', ARS_FMT, 15),
        ('Aportes netos ARS', 'aportes_netos_ars', ARS_FMT, 15), ('Resultado ARS', 'resultado_ars', ARS_FMT, 15),
        ('Simple ajustado ARS', 'rend_simple_ars', PCT_FMT_SIGNED, 10), ('TWR ARS', 'twr_ars', PCT_FMT_SIGNED, 10),
        ('TWR anual ARS', 'twr_anual_ars', PCT_FMT_SIGNED, 10), ('XIRR anual ARS', 'xirr_ars', PCT_FMT_SIGNED, 10),
        ('Real (TWR ARS vs IPC)', 'real_ipc', PCT_FMT_SIGNED, 11), ('Dolar MEP', 'dolar_mep', PCT_FMT_SIGNED, 10),
        ('Merval ARS', 'merval_ars', PCT_FMT_SIGNED, 10),
    ]
    rend_cols = [c for c in rend_cols if c[1] in df_rend.columns]  # CSV de una version anterior: sin pesos
    for i, (label, _, _, _) in enumerate(rend_cols, start=1):
        wsR.cell(row=HDRR, column=i, value=label)
    style_header_row(wsR, HDRR, len(rend_cols))
    autosize(wsR, [w for _, _, _, w in rend_cols])
    wsR.freeze_panes = wsR.cell(row=HDRR + 1, column=3)
    for r_i, (_, row) in enumerate(df_rend.iterrows(), start=HDRR + 1):
        for c_i, (_, key, fmt, _) in enumerate(rend_cols, start=1):
            value = row[key]
            if pd.isna(value):
                value = None
            elif key in ('desde', 'hasta'):
                value = pd.to_datetime(value).date()
            cell = wsR.cell(row=r_i, column=c_i, value=value)
            cell.font, cell.border = NORMAL_FONT, BORDER
            if fmt:
                cell.number_format = fmt
    notas_r = HDRR + len(df_rend) + 2
    for k, line in enumerate([
        '- Simple ajustado: (valor final - aportes netos) / valor inicial - 1. Mismo criterio que la hoja Comparativa.',
        '- TWR: rendimiento de la gestion, sin el efecto de cuando entra o sale plata (Dietz modificado entre reportes, encadenado).',
        '- XIRR: tasa anual del cliente, que si depende de cuando aporto o retiro. Con menos de un ano de datos puede exagerar.',
        '- TWR anual y rend./riesgo quedan en blanco con menos de un ano de datos: anualizar periodos cortos exagera.',
        '- Volatilidad: desvio de los rendimientos entre reportes, anualizado. Caida maxima: peor baja desde un pico del indice TWR.',
        '- Los clientes sin cuenta corriente cargada tienen aportes netos 0: ahi los tres rendimientos coinciden.',
        '- Indicadores: variacion en el mismo periodo. Merval USD = Merval / Dolar BNA venta.',
        '- Columnas ARS: lo mismo medido con el total en pesos de cada reporte. Aportes/retiros en USD pasados a pesos con el MEP del reporte.',
        '- USD vs. pesos: la diferencia entre "TWR USD" y "TWR ARS" es basicamente lo que subio el dolar MEP (columna "Dolar MEP").',
        '- Real (TWR ARS vs IPC): rendimiento en pesos descontada la inflacion. Positivo = le gano a la inflacion.',
    ]):
        wsR.cell(row=notas_r + k, column=1, value=line).font = SUBTITLE_FONT

# 14) Rendimiento por activo (rendimiento_activos.py): cual subio y cual no, por cliente.
import rendimiento_activos
activos_sbs = [r for r in rendimiento_activos.leer(os.path.join(WORK, 'rendimiento_activos.csv'))
               if r['plataforma'] == 'SBS']
HAY_REND_ACTIVOS = bool(activos_sbs)
if HAY_REND_ACTIVOS:
    rendimiento_activos.escribir_hoja(wb, 'Rendimiento por activo', activos_sbs,
                                      'Rendimiento por activo de cada cliente (USD y pesos)')

for name in ('Resumen', 'Informe Mensual', 'Evolucion USD', 'Composicion Cartera', 'Comparativa', 'Aportes y Retiros'):
    wb[name].sheet_properties.tabColor = '1F4E78'
for name in factsheet_sheet_names:
    wb[name].sheet_properties.tabColor = '548235'
for name in ('Detalle Historico', 'Detalle Tipo Activo', 'Detalle Instrumentos', 'Indicadores'):
    wb[name].sheet_properties.tabColor = 'A6A6A6'
wb['Fuentes'].sheet_properties.tabColor = 'BF8F00'

dashboard_sheets = ['Resumen', 'Informe Mensual', 'Evolucion USD', 'Composicion Cartera', 'Comparativa',
                    'Aportes y Retiros', 'Detalle Historico', 'Detalle Tipo Activo', 'Detalle Instrumentos',
                    'Indicadores', 'Fuentes']
if HAY_RENDIMIENTO:
    dashboard_sheets.insert(dashboard_sheets.index('Comparativa') + 1, 'Rendimiento')
    wb['Rendimiento'].sheet_properties.tabColor = '1F4E78'
if HAY_REND_ACTIVOS:
    dashboard_sheets.insert(dashboard_sheets.index('Comparativa') + (2 if HAY_RENDIMIENTO else 1),
                            'Rendimiento por activo')
    wb['Rendimiento por activo'].sheet_properties.tabColor = '1F4E78'

# El workbook completo (con TODAS las hojas presentes) se guarda dos veces con distinta
# visibilidad, en vez de mantener dos workbooks separados con formulas cruzadas entre
# archivos (esos links son fragiles: se rompen si se mueve/renombra un archivo, y
# openpyxl+recalc.py explicitamente lo desaconsejan). Primero se guarda el de fichas
# (con las hojas generales ocultas, pero *presentes* asi las formulas de las fichas siguen
# resolviendo), y recien despues se borran esas hojas del objeto en memoria para guardar el
# consolidado general limpio, sin las 12 fichas.

# --- Fichas_Clientes.xlsx: solo las fichas visibles, lo general oculto (no borrado) ---
wb._sheets = [wb[name] for name in (factsheet_sheet_names + dashboard_sheets)]
for name in dashboard_sheets:
    wb[name].sheet_state = 'hidden'
wb.active = 0
wb.save(FICHAS_XLSX)
print('saved to', os.path.abspath(FICHAS_XLSX))

# --- Consolidado_Carteras_SBS.xlsx: lo general, sin las fichas ---
for name in dashboard_sheets:
    wb[name].sheet_state = 'visible'
for name in factsheet_sheet_names:
    wb.remove(wb[name])
wb._sheets = [wb[name] for name in dashboard_sheets]
wb.active = 0

wb.save(OUTPUT_XLSX)
print('saved to', os.path.abspath(OUTPUT_XLSX))
