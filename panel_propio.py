"""
Panel_Patrimonio_Propio.xlsx: todas las cuentas propias (SBS + Binance + Fiwind + ...)
en un solo lugar, en USD, a partir de la base SQLite (load_db.py).

Hojas:
  Resumen     ultima foto de cada cuenta propia y el total
  Por activo  el mismo activo sumado entre plataformas (ej. BTC en Binance y en Fiwind)
  Tenencias   detalle de cada posicion de la ultima foto, con costo y resultado si los hay
  Evolucion   total en USD de cada cuenta propia en cada fecha con datos
  Rendimiento por activo  cual subio y cual no (rendimiento_activos.py)

Como el resto del pipeline, los totales y porcentajes son formulas de Excel.
"""
import datetime as dt
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import db
import rendimiento_activos
from config import DB_PATH, PANEL_PROPIO_XLSX, COMITENTES_PROPIOS

FONT = 'Arial'
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
HEADER_FONT = Font(name=FONT, bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(name=FONT, bold=True, size=14, color='1F4E78')
NOTE_FONT = Font(name=FONT, italic=True, size=9, color='666666')
NORMAL = Font(name=FONT, size=10)
BOLD = Font(name=FONT, size=10, bold=True)
THIN = Side(style='thin', color='D9D9D9')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
USD = '#,##0.00 "USD"'
ARS = '#,##0 "ARS"'
PCT = '0.0%'
QTY = '#,##0.########'
HDR = 4  # fila de encabezados en todas las hojas


def title(ws, text, note):
    ws['A1'] = text
    ws['A1'].font = TITLE_FONT
    ws['A2'] = note
    ws['A2'].font = NOTE_FONT


def header(ws, cols, widths):
    for i, (name, width) in enumerate(zip(cols, widths), start=1):
        c = ws.cell(row=HDR, column=i, value=name)
        c.font, c.fill, c.border = HEADER_FONT, HEADER_FILL, BORDER
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = ws.cell(row=HDR + 1, column=1)


def put(ws, row, col, value, fmt=None, font=NORMAL):
    c = ws.cell(row=row, column=col, value=value)
    c.font, c.border = font, BORDER
    if fmt:
        c.number_format = fmt
    return c


def as_date(s):
    return dt.date.fromisoformat(s[:10]) if s else None


def build(db_path=DB_PATH, out_path=PANEL_PROPIO_XLSX, rend_activos_path=None):
    rend_activos_path = rend_activos_path or rendimiento_activos.OUT_CSV
    conn = db.connect(db_path)
    cuentas = conn.execute(
        'SELECT * FROM ultima_foto WHERE propia = 1 ORDER BY plataforma, cuenta').fetchall()
    tenencias = conn.execute(
        'SELECT u.plataforma, u.cuenta, u.fecha, t.* FROM tenencias t JOIN ultima_foto u ON u.id = t.foto_id '
        'WHERE u.propia = 1 ORDER BY u.plataforma, u.cuenta, t.valor_usd DESC').fetchall()
    evolucion = conn.execute(
        'SELECT f.fecha, c.plataforma, c.cuenta, f.total_usd FROM fotos f JOIN cuentas c ON c.id = f.cuenta_id '
        'WHERE c.propia = 1 ORDER BY f.fecha, c.plataforma, c.cuenta').fetchall()
    conn.close()

    wb = Workbook()

    # --- Tenencias (se arma primero: Resumen y Por activo la referencian) ---
    wt = wb.active
    wt.title = 'Tenencias'
    title(wt, 'Tenencias de cuentas propias', 'Ultima foto de cada cuenta. Costo y resultado solo cuando la plataforma los informa.')
    header(wt, ['Plataforma', 'Cuenta', 'Fecha', 'Tipo', 'Activo', 'Cantidad', 'Precio USD', 'Valor USD',
                'Costo USD', 'Costo ARS', 'Resultado USD', '% del patrimonio'],
           [12, 24, 11, 12, 18, 16, 14, 14, 14, 14, 14, 12])
    first_t = HDR + 1
    last_t = HDR + max(len(tenencias), 1)
    for i, t in enumerate(tenencias):
        r = first_t + i
        put(wt, r, 1, t['plataforma'])
        put(wt, r, 2, t['cuenta'])
        put(wt, r, 3, as_date(t['fecha']), 'dd/mm/yyyy')
        put(wt, r, 4, t['tipo_activo'])
        put(wt, r, 5, t['instrumento'])
        put(wt, r, 6, t['cantidad'], QTY)
        put(wt, r, 7, t['precio'] if t['plataforma'] != 'SBS' else None, USD)  # en SBS el precio es en moneda local
        put(wt, r, 8, t['valor_usd'], USD)
        put(wt, r, 9, t['costo_usd'], USD)
        put(wt, r, 10, t['costo_ars'], ARS)
        put(wt, r, 11, t['pnl_usd'] if t['pnl_usd'] is not None else
            (f'=H{r}-I{r}' if t['costo_usd'] is not None else None), USD)
        put(wt, r, 12, f"=IF(Resumen!$D${{TOTAL_ROW}}=0,0,H{r}/Resumen!$D${{TOTAL_ROW}})", PCT)

    # --- Resumen ---
    ws = wb.create_sheet('Resumen', 0)
    title(ws, 'Patrimonio propio', f'Generado el {dt.date.today():%d/%m/%Y} desde la base del pipeline. Valores en USD.')
    header(ws, ['Plataforma', 'Cuenta', 'Fecha de la foto', 'Total USD', '% del total'], [14, 28, 16, 16, 12])
    r = HDR
    for r, c in enumerate(cuentas, start=HDR + 1):
        put(ws, r, 1, c['plataforma'])
        put(ws, r, 2, c['cuenta'] if c['plataforma'] != 'SBS' else f"{c['titular'] or ''} ({c['cuenta']})")
        put(ws, r, 3, as_date(c['fecha']), 'dd/mm/yyyy')
        put(ws, r, 4, f'=SUMIFS(Tenencias!$H${first_t}:$H${last_t},Tenencias!$A${first_t}:$A${last_t},A{r},'
                      f'Tenencias!$B${first_t}:$B${last_t},"{c["cuenta"]}")' if c['plataforma'] != 'SBS'
            else c['total_usd'], USD)
    total_row = r + 1
    put(ws, total_row, 1, 'Total', font=BOLD)
    for col in (2, 3):
        put(ws, total_row, col, None, font=BOLD)
    put(ws, total_row, 4, f'=SUM(D{HDR + 1}:D{total_row - 1})' if cuentas else 0, USD, BOLD)
    put(ws, total_row, 5, f'=IF(D{total_row}=0,0,1)', PCT, BOLD)
    for rr in range(HDR + 1, total_row):
        put(ws, rr, 5, f'=IF($D${total_row}=0,0,D{rr}/$D${total_row})', PCT)
    nota = total_row + 2
    ws.cell(row=nota, column=1, value=(
        'Las fechas de foto pueden diferir entre plataformas: el total suma la ultima foto disponible de cada cuenta.'
    )).font = NOTE_FONT
    if not COMITENTES_PROPIOS:
        ws.cell(row=nota + 1, column=1, value=(
            'Tu cuenta de SBS todavia no esta incluida: agrega tu comitente en config.local.json '
            '("comitentes_propios").')).font = NOTE_FONT

    # SBS no tiene la tenencia en USD sumada igual que las otras (su total sale del reporte),
    # asi que en Tenencias el % se calcula igual contra el total general.
    for row in wt.iter_rows(min_row=first_t, max_row=last_t, min_col=12, max_col=12):
        for cell in row:
            if isinstance(cell.value, str):
                cell.value = cell.value.replace('{TOTAL_ROW}', str(total_row))

    # --- Por activo ---
    wa = wb.create_sheet('Por activo', 1)
    title(wa, 'Patrimonio propio por activo', 'El mismo activo sumado entre todas las plataformas.')
    header(wa, ['Activo', 'Cantidad total', 'Valor USD', '% del total', 'Plataformas'], [18, 18, 16, 12, 30])
    activos = {}
    for t in tenencias:
        activos.setdefault(t['instrumento'], set()).add(t['plataforma'])
    orden = sorted(activos, key=lambda a: -sum(t['valor_usd'] or 0 for t in tenencias if t['instrumento'] == a))
    rng = lambda col: f'Tenencias!${col}${first_t}:${col}${last_t}'
    for r, activo in enumerate(orden, start=HDR + 1):
        put(wa, r, 1, activo)
        put(wa, r, 2, f'=SUMIFS({rng("F")},{rng("E")},A{r})', QTY)
        put(wa, r, 3, f'=SUMIFS({rng("H")},{rng("E")},A{r})', USD)
        put(wa, r, 4, f'=IF(Resumen!$D${total_row}=0,0,C{r}/Resumen!$D${total_row})', PCT)
        put(wa, r, 5, ', '.join(sorted(activos[activo])))

    # --- Evolucion ---
    we = wb.create_sheet('Evolucion')
    title(we, 'Evolucion de cuentas propias', 'Total en USD de cada cuenta propia en cada fecha con datos.')
    header(we, ['Fecha', 'Plataforma', 'Cuenta', 'Total USD'], [12, 14, 28, 16])
    for r, e in enumerate(evolucion, start=HDR + 1):
        put(we, r, 1, as_date(e['fecha']), 'dd/mm/yyyy')
        put(we, r, 2, e['plataforma'])
        put(we, r, 3, e['cuenta'])
        put(we, r, 4, e['total_usd'], USD)

    # --- Rendimiento por activo (de rendimiento_activos.py, si corrio) ---
    propias = [r for r in rendimiento_activos.leer(rend_activos_path) if r['propia']]
    if propias:
        rendimiento_activos.escribir_hoja(wb, 'Rendimiento por activo', propias,
                                          'Rendimiento por activo de las cuentas propias', index=2)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return {'cuentas': len(cuentas), 'tenencias': len(tenencias), 'total_row': total_row}


def main():
    info = build()
    print(f'{PANEL_PROPIO_XLSX}: {info["cuentas"]} cuentas propias, {info["tenencias"]} posiciones')


if __name__ == '__main__':
    main()
