"""
Etapa 5: un archivo por cliente, listo para revisar y mandar.

Toma Fichas_Clientes.xlsx YA RECALCULADO (run_all.py lo corre despues de LibreOffice)
y arma, para cada ficha, un libro propio con una sola hoja "Informe":

  - Solo valores (no formulas): el archivo no arrastra las hojas ocultas con datos de
    todos los clientes, que es el riesgo de copiar la solapa a mano.
  - Mismo formato y los mismos dos graficos que la ficha.
  - Antes de guardar se revisa que no aparezca el nombre de ningun otro cliente.

Ademas deja _Control_entregas.xlsx con la lista de archivos y el estado de la cuenta
corriente de cada cliente (para pedir el resumen de QuickTrade a quien le falte).

Las cuentas propias (comitentes_propios en config.local.json) no se exportan.
Este script NO envia nada: solo deja los archivos en Entregas/<fecha del ultimo reporte>/.
"""
import copy
import datetime as dt
import os
import re
import sqlite3
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import COMITENTES_PROPIOS, DB_PATH, ENTREGAS_DIR, FICHAS_XLSX

PREFIJO_FICHA = 'Ficha - '
DIAS_CC_DESACTUALIZADA = 60  # ultimo movimiento de cuenta corriente mas viejo que esto (vs ultimo reporte)


class EntregaError(Exception):
    pass


def _buscar(ws, prefijo, col=1):
    for row in ws.iter_rows(min_col=col, max_col=col):
        v = row[0].value
        if isinstance(v, str) and v.startswith(prefijo):
            return row[0].row
    return None


def _bloque(ws, desde):
    """Ultima fila con valor en la columna A a partir de `desde` (sin cortes)."""
    r = desde
    while ws.cell(row=r + 1, column=1).value not in (None, ''):
        r += 1
    return r


def _valor_bajo(ws, etiqueta):
    """Valor de una tarjeta KPI: la celda debajo de la etiqueta."""
    for row in ws.iter_rows():
        for c in row:
            if c.value == etiqueta:
                return ws.cell(row=c.row + 1, column=c.column).value
    return None


def _como_fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def copiar_hoja(src, dst):
    for row in src.iter_rows():
        for c in row:
            if c.__class__.__name__ == 'MergedCell':
                continue
            n = dst.cell(row=c.row, column=c.column, value=c.value)
            if c.has_style:
                n.font = copy.copy(c.font)
                n.fill = copy.copy(c.fill)
                n.border = copy.copy(c.border)
                n.alignment = copy.copy(c.alignment)
                n.number_format = c.number_format
    for rng in src.merged_cells.ranges:
        dst.merge_cells(str(rng))
    # openpyxl agrupa columnas contiguas del mismo ancho en un solo rango (min..max)
    for dim in src.column_dimensions.values():
        if dim.width:
            for col in range(dim.min or 1, (dim.max or dim.min or 1) + 1):
                dst.column_dimensions[get_column_letter(col)].width = dim.width
    for key, dim in src.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[key].height = dim.height
    dst.sheet_view.showGridLines = False
    dst.page_setup.orientation = 'portrait'
    dst.page_setup.fitToWidth = 1
    dst.page_setup.fitToHeight = 0
    dst.sheet_properties.pageSetUpPr.fitToPage = True
    dst.page_margins.left = dst.page_margins.right = 0.4
    dst.page_margins.top = dst.page_margins.bottom = 0.5


def agregar_graficos(ws):
    """Los mismos dos graficos de la ficha, apuntando a las tablas de esta misma hoja."""
    r = _buscar(ws, 'Evolucion mensual')
    if r:
        h = r + 2
        last = _bloque(ws, h)
        if last > h:
            bar = BarChart()
            bar.type, bar.grouping, bar.style = 'col', 'clustered', 10
            bar.y_axis.title, bar.x_axis.title = 'Indice (base 100)', 'Mes'
            bar.height, bar.width = 9, 18
            bar.add_data(Reference(ws, min_col=2, max_col=4, min_row=h, max_row=last), titles_from_data=True)
            bar.set_categories(Reference(ws, min_col=1, max_col=1, min_row=h + 1, max_row=last))
            ws.add_chart(bar, f'F{h}')
    r = _buscar(ws, 'Composicion de cartera')
    if r:
        first = r + 1
        last = _bloque(ws, first)
        if ws.cell(row=first, column=1).value:
            pie = PieChart()
            pie.height, pie.width = 8.5, 12
            pie.add_data(Reference(ws, min_col=2, max_col=2, min_row=first, max_row=last))
            pie.set_categories(Reference(ws, min_col=1, max_col=1, min_row=first, max_row=last))
            ws.add_chart(pie, f'D{r}')


def textos(ws):
    return [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]


def nombre_archivo(cliente, fecha):
    limpio = re.sub(r'[^\w .,-]', '', cliente, flags=re.UNICODE).strip()
    return f'Informe de cartera - {limpio} - {fecha:%Y-%m-%d}.xlsx'


def estado_cuenta_corriente(db_path, comitente, ultimo_reporte):
    """(movimientos, ultimo movimiento, estado) de la cuenta corriente cargada para el comitente."""
    if not db_path or not os.path.exists(db_path):
        return None, None, 'Sin base de datos: no se pudo revisar'
    conn = sqlite3.connect(db_path)
    n, ultimo = conn.execute(
        "SELECT COUNT(*), MAX(f.fecha_concertacion) FROM flujos f JOIN cuentas c ON c.id = f.cuenta_id "
        "WHERE c.plataforma = 'SBS' AND c.cuenta = ?", (str(comitente),)).fetchone()
    conn.close()
    if not n:
        return 0, None, 'Falta: pedir resumen de cuenta corriente'
    ultimo = dt.date.fromisoformat(ultimo[:10])
    if ultimo_reporte and (ultimo_reporte - ultimo).days > DIAS_CC_DESACTUALIZADA:
        return n, ultimo, 'Desactualizada: pedir resumen nuevo'
    return n, ultimo, 'OK'


def fichas(wb):
    out = []
    for ws in wb.worksheets:
        if not ws.title.startswith(PREFIJO_FICHA):
            continue
        cliente = ws['A2'].value
        m = re.search(r'Comitente\s+(\S+)', str(ws['A3'].value or ''))
        out.append((ws, cliente, m.group(1) if m else ''))
    return out


def build(fichas_path=FICHAS_XLSX, out_dir=ENTREGAS_DIR, db_path=DB_PATH, propios=None):
    propios = COMITENTES_PROPIOS if propios is None else {str(p) for p in propios}
    if not os.path.exists(fichas_path):
        raise EntregaError(f'No existe {fichas_path}')
    wb = load_workbook(fichas_path, data_only=True)
    todas = fichas(wb)
    if not todas:
        raise EntregaError('Fichas_Clientes.xlsx no tiene fichas')
    if all(_valor_bajo(ws, 'VALOR ACTUAL (USD)') is None for ws, _, _ in todas):
        raise EntregaError('Fichas_Clientes.xlsx no esta recalculado (las formulas no tienen valor). '
                           'Correr run_all.py o abrirlo y guardarlo en Excel.')

    nombres = {cliente for _, cliente, _ in todas if cliente}
    clientes = [(ws, cli, com) for ws, cli, com in todas if com not in propios]
    fechas = [_como_fecha(_valor_bajo(ws, 'ULTIMO REPORTE ANALIZADO')) for ws, _, _ in clientes]
    corte = max([f for f in fechas if f] or [dt.date.today()])
    destino = os.path.join(out_dir, f'{corte:%Y-%m-%d}')
    os.makedirs(destino, exist_ok=True)

    control = []
    for (src, cliente, com), fecha in zip(clientes, fechas):
        nuevo = Workbook()
        ws = nuevo.active
        ws.title = 'Informe'
        copiar_hoja(src, ws)
        agregar_graficos(ws)

        contenido = '\n'.join(textos(ws))
        otros = [n for n in nombres if n != cliente and n in contenido]
        if otros:
            raise EntregaError(f'El informe de {cliente} menciona a otro cliente; no se genera ninguno.')
        valor = _valor_bajo(ws, 'VALOR ACTUAL (USD)')
        archivo = nombre_archivo(cliente, fecha or corte)
        nuevo.save(os.path.join(destino, archivo))
        n, ultimo, estado = estado_cuenta_corriente(db_path, com, fecha)
        control.append({'cliente': cliente, 'comitente': com, 'archivo': archivo, 'ultimo_reporte': fecha,
                        'valor_usd': valor, 'movimientos': n, 'ultimo_movimiento': ultimo, 'estado_cc': estado,
                        'atrasado': bool(fecha and fecha < corte)})

    escribir_control(os.path.join(destino, '_Control_entregas.xlsx'), control, corte)
    return destino, control


def escribir_control(path, control, corte):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Control'
    ws['A1'] = f'Entregas al {corte:%d/%m/%Y}'
    ws['A1'].font = Font(name='Arial', bold=True, size=14, color='1F4E78')
    ws['A2'] = ('Revisa cada archivo antes de mandarlo. Este proceso no envia nada. '
                'Los clientes con cuenta corriente faltante o vieja tienen el rendimiento sin ajustar por aportes.')
    ws['A2'].font = Font(name='Arial', italic=True, size=9, color='666666')
    cols = [('Cliente', 30), ('Comitente', 11), ('Archivo', 60), ('Ultimo reporte', 13), ('Valor USD', 13),
            ('Movimientos cta. cte.', 12), ('Ultimo movimiento', 13), ('Cuenta corriente', 36), ('Reporte', 22)]
    fill = PatternFill('solid', fgColor='1F4E78')
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    alerta = PatternFill('solid', fgColor='FFE699')
    for i, (name, width) in enumerate(cols, start=1):
        c = ws.cell(row=4, column=i, value=name)
        c.font = Font(name='Arial', bold=True, color='FFFFFF', size=10)
        c.fill, c.border = fill, border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = width
    for r, e in enumerate(control, start=5):
        vals = [e['cliente'], e['comitente'], e['archivo'], e['ultimo_reporte'], e['valor_usd'], e['movimientos'],
                e['ultimo_movimiento'], e['estado_cc'], 'Atrasado: revisar' if e['atrasado'] else 'Al dia']
        fmts = [None, None, None, 'dd/mm/yyyy', '#,##0 "USD"', '0', 'dd/mm/yyyy', None, None]
        for i, (v, f) in enumerate(zip(vals, fmts), start=1):
            c = ws.cell(row=r, column=i, value=v)
            c.font, c.border = Font(name='Arial', size=10), border
            if f:
                c.number_format = f
        if e['estado_cc'] != 'OK':
            ws.cell(row=r, column=8).fill = alerta
        if e['atrasado']:
            ws.cell(row=r, column=9).fill = alerta
    ws.freeze_panes = 'A5'
    wb.save(path)


def main():
    try:
        destino, control = build()
    except EntregaError as e:
        print('ERROR:', e)
        return 1
    pedir = sum(1 for e in control if e['estado_cc'] != 'OK')
    print(f'{destino}: {len(control)} informes por cliente'
          + (f'; {pedir} con cuenta corriente para pedir' if pedir else ''))
    return 0


if __name__ == '__main__':
    sys.exit(main())
