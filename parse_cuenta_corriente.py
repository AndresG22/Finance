"""
Parsea un export de "Cuenta Corriente" (movimientos de disponible) de SBS/QuickTrade.

Formato observado (una hoja "Sheet1"):
  fila 1: encabezados (Fecha de Concertacion, Fecha de Liquidacion, Detalle, Valor Nominal,
          Precio, Importe Neto, Saldo)
  fila 2: "Numero comitente: <NNNN>"
  luego bloques anidados: "Disponible" / "No Disponible"  ->  "Peso - $" / "Dolar - U$S" / etc.
  cada bloque de moneda arranca con una fila "Saldo Anterior" y sigue con movimientos.

Clasifica cada movimiento por el texto de "Detalle":
  - "Recibo de Cobro"      -> aporte  (dinero que entra desde fuera del comitente)
  - "Comprobante de Pago"  -> retiro  (dinero que sale hacia fuera del comitente)
  - "Renta" / "Amortizacion" / "Final maturity" -> renta_amortizacion (ingresos de la
        cartera, no son aportes ni retiros)
  - "Boleto ... COMPRA|VENTA" -> trade (compraventa de instrumentos)
  - "Boleto ... APCOL|APTOM"  -> caucion (colocaciones/cauciones internas)
  - "Bloqueo|Desbloqueo Monetario", "Liquidacion de Suscripcion|Rescate" -> fci_interno
  - cualquier otra cosa -> otro

Uso: python3 parse_cuenta_corriente.py <archivo.xlsx>
Imprime un resumen y, si se pasa --json, el detalle completo en JSON.
"""
import sys
import re
import json
import datetime as dt
from openpyxl import load_workbook


def to_number(s):
    if s in (None, ''):
        return None
    s = str(s).strip()
    neg = s.startswith('-')
    if neg:
        s = s[1:]
    s = s.replace('.', '').replace(',', '.')
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v


def to_date(s):
    if not s:
        return None
    d, m, y = str(s).strip().split('/')
    return dt.date(int(y), int(m), int(d)).isoformat()


def classify(detalle):
    if detalle.startswith('Recibo de Cobro'):
        return 'aporte'
    if detalle.startswith('Comprobante de Pago'):
        return 'retiro'
    if detalle.startswith('Renta') or detalle.startswith('Amortizaci') or detalle.startswith('Final maturity'):
        return 'renta_amortizacion'
    if detalle.startswith('Boleto'):
        if re.search(r'/\s*(COMPRA|VENTA)\s*/', detalle):
            return 'trade'
        if re.search(r'AP(COL|TOM)', detalle):
            return 'caucion'
        return 'trade'
    if detalle.startswith('Bloqueo Monetario') or detalle.startswith('Desbloqueo Monetario'):
        return 'fci_interno'
    if detalle.startswith('Liquidaci') and ('Suscripci' in detalle or 'Rescate' in detalle):
        return 'fci_interno'
    return 'otro'


def parse_cuenta_corriente(path):
    wb = load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True))

    comitente = None
    disponibilidad = None
    moneda_cuenta = None
    saldo_anterior = None
    movimientos = []

    for row in rows[1:]:
        a, b, c, vn, precio, importe, saldo = (row + (None,) * 7)[:7]

        if a is not None and all(v is None for v in (b, c, vn, precio, importe, saldo)):
            text = str(a).strip()
            if text.startswith('Numero comitente'):
                comitente = text.split(':')[-1].strip()
            elif text in ('Disponible', 'No Disponible'):
                disponibilidad = text
                moneda_cuenta = None
            else:
                moneda_cuenta = text
            continue

        if c == 'Saldo Anterior':
            saldo_anterior = to_number(saldo)
            continue

        if c is None:
            continue

        movimientos.append({
            'comitente': comitente,
            'disponibilidad': disponibilidad,
            'moneda_cuenta': moneda_cuenta,
            'fecha_concertacion': to_date(a),
            'fecha_liquidacion': to_date(b),
            'detalle': c,
            'tipo_movimiento': classify(c),
            'valor_nominal': to_number(vn),
            'precio': to_number(precio),
            'importe_neto': to_number(importe),
            'saldo': to_number(saldo),
        })

    return {'comitente': comitente, 'movimientos': movimientos}


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('uso: parse_cuenta_corriente.py <archivo.xlsx> [--json]')
        sys.exit(1)
    result = parse_cuenta_corriente(sys.argv[1])
    if '--json' in sys.argv:
        print(json.dumps(result, ensure_ascii=False, indent=1))
    else:
        movs = result['movimientos']
        print(f"comitente: {result['comitente']}  |  {len(movs)} movimientos")
        from collections import Counter
        print('por tipo:', dict(Counter(m['tipo_movimiento'] for m in movs)))
        aportes = [m for m in movs if m['tipo_movimiento'] == 'aporte' and m['disponibilidad'] == 'Disponible']
        retiros = [m for m in movs if m['tipo_movimiento'] == 'retiro' and m['disponibilidad'] == 'Disponible']
        for moneda in sorted(set(m['moneda_cuenta'] for m in movs)):
            a = sum(m['importe_neto'] for m in aportes if m['moneda_cuenta'] == moneda)
            r = sum(m['importe_neto'] for m in retiros if m['moneda_cuenta'] == moneda)
            if a or r:
                print(f'  {moneda}: aportes {a:,.2f}  |  retiros {r:,.2f}  |  neto {a+r:,.2f}')
        print()
        print('primeros 5 aportes/retiros:')
        for m in (aportes + retiros)[:5]:
            print(' ', m['fecha_concertacion'], m['moneda_cuenta'], m['tipo_movimiento'], m['importe_neto'])
