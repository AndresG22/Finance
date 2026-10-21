"""
Chequeos de cordura post-generacion, sobre los .xlsx YA RECALCULADOS (con LibreOffice).

No reemplaza a recalc.py (que solo mira errores de formula tipo #REF!/#VALUE!) - esto
mira que los NUMEROS tengan sentido, que es un tipo de bug distinto (una formula puede
"funcionar" perfecto y apuntar a la celda equivocada, como paso el 2026-09-01 con la
frase-resumen de las Fichas que devolvia fechas 1899/1900 en vez de un error).

Uso: python3 validate_workbook.py <archivo.xlsx> [<archivo2.xlsx> ...]
Sale con exit code 1 si encuentra algun problema (para que run_all.py lo note), 0 si todo
bien. Imprime cada problema encontrado, no corta en el primer error.
"""
import datetime as dt
import sys

from openpyxl import load_workbook

EPOCH_DATES = {dt.date(1899, 12, 30), dt.date(1899, 12, 31), dt.date(1900, 1, 1)}
TOL_PCT = 1.5  # tolerancia en puntos porcentuales para que "suma ~100%" cuente como ok


def as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def check_epoch_dates(wb, problems):
    """Cualquier fecha 1899/1900 en una celda es casi siempre una referencia rota
    (formula que apunta a una celda vacia y Excel la interpreta como fecha 0), no un
    dato real - nadie tiene un reporte de cartera de 1899.

    Ojo: openpyxl NO devuelve un date/datetime para el serial 0 - lo lee como
    datetime.time(0, 0) (asi es como Excel mismo trata ese serial). Por eso se chequea
    aparte: tiempo exactamente medianoche + la celda esta formateada como fecha."""
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible':
            continue
        for row in ws.iter_rows():
            for cell in row:
                d = as_date(cell.value)
                if d and d in EPOCH_DATES:
                    problems.append(f'[{ws.title}!{cell.coordinate}] fecha sospechosa {d} (probable referencia rota)')
                elif isinstance(cell.value, dt.time) and cell.value == dt.time(0, 0):
                    # openpyxl solo devuelve datetime.time para celdas que EL MISMO
                    # identifico como formateadas-como-fecha (via is_date_format), asi
                    # que no hace falta re-chequear el number_format aca.
                    problems.append(
                        f'[{ws.title}!{cell.coordinate}] valor 0 con formato de fecha '
                        f'({cell.number_format!r}) - probable referencia rota (celda vacia)')
                if isinstance(cell.value, str) and ('1899' in cell.value or '1900' in cell.value):
                    problems.append(f'[{ws.title}!{cell.coordinate}] texto con "1899"/"1900": {cell.value[:80]!r}')


def check_formula_error_strings(wb, problems):
    errors = ('#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#NULL!', '#NUM!', '#N/A')
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible':
            continue
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and any(e in cell.value for e in errors):
                    problems.append(f'[{ws.title}!{cell.coordinate}] error de formula: {cell.value}')


def check_composicion_suma_100(wb, problems):
    if 'Composicion Cartera' not in wb.sheetnames:
        return
    ws = wb['Composicion Cartera']
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=10):
        if row[0].value == 'Cliente':
            header_row = row[0].row
            break
    if header_row is None:
        problems.append('[Composicion Cartera] no se encontro la fila de encabezado ("Cliente")')
        return
    for row in ws.iter_rows(min_row=header_row + 1):
        cliente = row[0].value
        if not cliente:
            continue
        valores = [c.value for c in row[2:] if isinstance(c.value, (int, float))]
        if not valores:
            continue
        total_pct = sum(valores) * 100
        if abs(total_pct - 100) > TOL_PCT:
            problems.append(f'[Composicion Cartera] {cliente}: composicion suma {total_pct:.1f}% (deberia ser ~100%)')


def check_fechas_monotonas(wb, problems):
    if 'Detalle Historico' not in wb.sheetnames:
        return
    ws = wb['Detalle Historico']
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=5):
        if row[0].value == 'Fecha':
            header_row = row[0].row
            break
    if header_row is None:
        return
    seen = {}
    last_date_by_client = {}
    for row in ws.iter_rows(min_row=header_row + 1):
        fecha, cliente = as_date(row[0].value), row[2].value
        if not fecha or not cliente:
            continue
        key = (cliente, fecha)
        if key in seen:
            problems.append(f'[Detalle Historico] {cliente}: fecha {fecha} duplicada (filas {seen[key]} y {row[0].row})')
        seen[key] = row[0].row
        prev = last_date_by_client.get(cliente)
        if prev and fecha < prev:
            problems.append(f'[Detalle Historico] {cliente}: fecha {fecha} (fila {row[0].row}) esta fuera de orden (venia {prev})')
        last_date_by_client[cliente] = fecha


def check_pesos_usd_reconcilian(wb, problems):
    """Total ARS de un reporte deberia ser (aprox) Posicion Pesos + Posicion USD (en ARS)."""
    if 'Detalle Historico' not in wb.sheetnames:
        return
    ws = wb['Detalle Historico']
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=5):
        if row[0].value == 'Fecha':
            header_row = row[0].row
            break
    if header_row is None:
        return
    for row in ws.iter_rows(min_row=header_row + 1):
        cliente, fecha = row[2].value, as_date(row[0].value)
        total_ars, pesos_ars, usd_ars = row[5].value, row[7].value, row[9].value
        if None in (total_ars, pesos_ars, usd_ars):
            continue
        diff = abs(total_ars - (pesos_ars + usd_ars))
        if total_ars and diff / max(abs(total_ars), 1) > 0.01:  # >1% de diferencia
            problems.append(
                f'[Detalle Historico] {cliente} {fecha}: Total ARS ({total_ars:,.0f}) no cierra con '
                f'Posicion Pesos + USD ({pesos_ars + usd_ars:,.0f})')


def check_valores_negativos_inesperados(wb, problems):
    if 'Resumen' not in wb.sheetnames:
        return
    ws = wb['Resumen']
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=6):
        if row[0].value == 'Cliente':
            header_row = row[0].row
            break
    if header_row is None:
        return
    for row in ws.iter_rows(min_row=header_row + 1):
        cliente = row[0].value
        if not cliente:
            continue
        total_usd = row[5].value  # 'Total USD actual'
        if isinstance(total_usd, (int, float)) and total_usd < 0:
            problems.append(f'[Resumen] {cliente}: Total USD actual es negativo ({total_usd})')


CHECKS = [
    check_epoch_dates,
    check_formula_error_strings,
    check_composicion_suma_100,
    check_fechas_monotonas,
    check_pesos_usd_reconcilian,
    check_valores_negativos_inesperados,
]


def validate(path):
    wb = load_workbook(path, data_only=True)
    problems = []
    for check in CHECKS:
        check(wb, problems)
    return problems


def main():
    if len(sys.argv) < 2:
        print('uso: validate_workbook.py <archivo.xlsx> [<archivo2.xlsx> ...]')
        sys.exit(1)

    any_problem = False
    for path in sys.argv[1:]:
        print(f'--- validando {path} ---')
        problems = validate(path)
        if not problems:
            print('  OK, sin problemas detectados.')
        else:
            any_problem = True
            for p in problems:
                print('  PROBLEMA:', p)
    sys.exit(1 if any_problem else 0)


if __name__ == '__main__':
    main()
