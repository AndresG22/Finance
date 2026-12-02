"""
Parsea un export de "Cuenta Corriente" (movimientos de disponible) de SBS/QuickTrade.

Formato observado (una hoja "Sheet1"):
  fila 1: encabezados (Fecha de Concertacion, Fecha de Liquidacion, Detalle, Valor Nominal,
          Precio, Importe Neto, Saldo)
  fila 2: "Numero comitente: <NNNN>"
  luego bloques anidados: "Disponible" / "No Disponible"  ->  "Peso - $" / "Dolar - U$S" / etc.
  cada bloque de moneda arranca con una fila "Saldo Anterior" y sigue con movimientos.
  Fechas y numeros como texto ("05/01/2026", "-1.234,50").

Formato nuevo (clientes.quicktrade.com.ar, desde fines de 2026): mismas ideas, pero las fechas
y los importes vienen como fechas y numeros de Excel, y hay una columna "Numero de Comitente".
Las columnas se buscan por su encabezado, asi que el orden no importa. Si el archivo no trae
los bloques "Disponible"/"No Disponible" ni una columna que lo diga, todo se toma como disponible.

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
import unicodedata
from openpyxl import load_workbook


def to_number(s):
    if s in (None, ''):
        return None
    if isinstance(s, bool):
        return None
    if isinstance(s, (int, float)):
        return float(s)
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
    if s in (None, ''):
        return None
    if isinstance(s, dt.datetime):
        return s.date().isoformat()
    if isinstance(s, dt.date):
        return s.isoformat()
    texto = str(s).strip()
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})', texto)
    if m:
        d, mes, y = m.groups()
        return dt.date(int(y), int(mes), int(d)).isoformat()
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', texto)
    if m:
        return dt.date(*map(int, m.groups())).isoformat()
    raise ValueError(f'fecha no reconocida: {texto!r}')


def _norm(texto):
    """'Número de Comitente' -> 'numero de comitente' (sin tildes, minusculas)."""
    texto = unicodedata.normalize('NFKD', str(texto or ''))
    return ' '.join(''.join(c for c in texto if not unicodedata.combining(c)).lower().split())


# columna -> como puede venir escrito el encabezado (ya normalizado)
COLUMNAS = {
    'fecha_concertacion': ('fecha de concertacion', 'fecha concertacion', 'concertacion'),
    'fecha_liquidacion': ('fecha de liquidacion', 'fecha liquidacion', 'liquidacion'),
    'detalle': ('detalle', 'descripcion'),
    'valor_nominal': ('valor nominal', 'cantidad'),
    'precio': ('precio',),
    'importe': ('importe neto', 'importe'),
    'saldo': ('saldo',),
    'comitente': ('numero de comitente', 'nro de comitente', 'nro. de comitente', 'comitente'),
    'moneda': ('moneda',),
    'disponibilidad': ('disponibilidad',),
}
# formato viejo, por si el encabezado no se reconoce
POSICIONES_VIEJAS = {'fecha_concertacion': 0, 'fecha_liquidacion': 1, 'detalle': 2, 'valor_nominal': 3,
                     'precio': 4, 'importe': 5, 'saldo': 6}


def mapear_columnas(encabezado):
    nombres = [_norm(h) for h in encabezado]
    cols = {}
    for clave, variantes in COLUMNAS.items():
        for v in variantes:
            if v in nombres and nombres.index(v) not in cols.values():
                cols[clave] = nombres.index(v)
                break
    if not all(k in cols for k in ('fecha_concertacion', 'detalle', 'importe')):
        return dict(POSICIONES_VIEJAS)
    return cols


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


def _vacio(v):
    return v is None or (isinstance(v, str) and not v.strip())


def parse_cuenta_corriente(path):
    wb = load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = [r for r in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True)]

    # el encabezado es la primera fila que tiene "Detalle" (casi siempre la 1)
    hdr_i = next((i for i, r in enumerate(rows[:10]) if any(_norm(v) == 'detalle' for v in r)), 0)
    cols = mapear_columnas(rows[hdr_i] if rows else ())
    ancho = max(cols.values()) + 1

    def col(row, clave):
        i = cols.get(clave)
        return row[i] if i is not None and i < len(row) else None

    comitente = None
    disponibilidad = None
    moneda_cuenta = None
    movimientos = []
    hay_bloques = False

    for row in rows[hdr_i + 1:]:
        row = tuple(row) + (None,) * max(0, ancho - len(row))
        a, c = col(row, 'fecha_concertacion'), col(row, 'detalle')
        com_col = col(row, 'comitente')
        if not _vacio(com_col):
            comitente = str(int(com_col) if isinstance(com_col, float) and com_col.is_integer() else com_col).strip()

        datos = [col(row, k) for k in ('fecha_liquidacion', 'detalle', 'valor_nominal', 'precio', 'importe', 'saldo')]
        if all(_vacio(v) for v in datos):
            # fila de bloque: el texto esta en la primera columna con algo (que no sea el comitente)
            textos = [v for i, v in enumerate(row) if not _vacio(v) and i != cols.get('comitente')]
            if not textos or isinstance(textos[0], (dt.date, int, float)):
                continue
            text = str(textos[0]).strip()
            if _norm(text).startswith('numero comitente') or _norm(text).startswith('numero de comitente'):
                comitente = text.split(':')[-1].strip()
            elif text in ('Disponible', 'No Disponible'):
                disponibilidad = text
                moneda_cuenta = None
                hay_bloques = True
            else:
                moneda_cuenta = text
            continue

        if _vacio(c):
            continue
        c = str(c).strip()
        if c == 'Saldo Anterior':
            continue

        movimientos.append({
            'comitente': comitente,
            'disponibilidad': (str(col(row, 'disponibilidad')).strip() if not _vacio(col(row, 'disponibilidad'))
                               else disponibilidad),
            'moneda_cuenta': str(col(row, 'moneda')).strip() if not _vacio(col(row, 'moneda')) else moneda_cuenta,
            'fecha_concertacion': to_date(a),
            'fecha_liquidacion': to_date(col(row, 'fecha_liquidacion')),
            'detalle': c,
            'tipo_movimiento': classify(c),
            'valor_nominal': to_number(col(row, 'valor_nominal')),
            'precio': to_number(col(row, 'precio')),
            'importe_neto': to_number(col(row, 'importe')),
            'saldo': to_number(col(row, 'saldo')),
        })

    if not hay_bloques and 'disponibilidad' not in cols:
        for m in movimientos:
            m['disponibilidad'] = 'Disponible'
    # el comitente puede aparecer despues de los primeros movimientos
    for m in movimientos:
        m['comitente'] = m['comitente'] or comitente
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
