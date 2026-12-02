"""
Generadores de documentos SINTETICOS con el mismo formato que los reales (PDF de cartera
SBS y export de cuenta corriente de QuickTrade). Todo lo que hay aca es inventado:
nunca agregar al repo un archivo real de un cliente.
"""
import fitz
from openpyxl import Workbook

PAGE_W, PAGE_H = 842, 595  # A4 apaisado, como los reportes

# Columnas numericas (x >= 580, que es donde parse_carteras.py busca los numeros)
X_PRECIO, X_TIR, X_VN, X_ARS, X_USD, X_PCT = 582, 622, 662, 712, 762, 806
X_MONEDA, X_TIPO, X_INSTR = 40, 140, 300


def _fmt(value, fmt, decimals=2):
    s = f'{abs(value):,.{decimals}f}'
    if fmt == 'ar':
        s = s.replace(',', '_').replace('.', ',').replace('_', '.')
    return s


def _put(page, x, y, text):
    page.insert_text((x, y), text, fontsize=6)


def _row(page, y, fmt, left, vn=None, ars=None, usd=None, pct=None, precio=None, tir=None,
         neg_style='lone'):
    for x, text in left:
        _put(page, x, y, text)
    cols = [(X_PRECIO, precio, 4), (X_VN, vn, 2), (X_ARS, ars, 2), (X_USD, usd, 2)]
    for x, v, dec in cols:
        if v is None:
            continue
        if v < 0 and neg_style == 'lone':
            _put(page, x - 8, y, '-')          # signo contable suelto, separado del numero
            _put(page, x, y, _fmt(v, fmt, dec))
        else:
            _put(page, x, y, ('-' if v < 0 else '') + _fmt(v, fmt, dec))
    if tir is not None:
        _put(page, X_TIR, y, _fmt(tir, fmt) + '%')
    if pct is not None:
        _put(page, X_PCT, y, ('-' if pct < 0 else '') + _fmt(pct, fmt) + '%')


def cartera_pdf(path, fmt='ar', comitente='12345', nombre='PEREZ JUAN', fecha='15/03/2026',
                mep=1234.56, ccl=1250.0, rotated=False, escala=1.0, usd_link=False):
    """Reporte de cartera con: Peso (liquidez, negativo), un bono con precio/TIR, un CEDEAR
    en USD, subtotales por tipo y moneda, y Total general. `escala` multiplica los montos."""
    k = escala
    src = fitz.open()
    page = src.new_page(width=PAGE_W, height=PAGE_H)
    _put(page, 40, 40, 'COMITENTE')
    _put(page, 110, 40, comitente)
    x = 160
    for part in nombre.split():
        _put(page, x, 40, part)
        x += 45
    _put(page, 600, 40, 'MEP')
    _put(page, 630, 40, _fmt(mep, fmt))
    _put(page, 700, 40, 'CCL')
    _put(page, 730, 40, _fmt(ccl, fmt))
    _put(page, 40, 60, 'Fecha')
    _put(page, 70, 60, 'de')
    _put(page, 85, 60, 'Valuacion')
    _put(page, 130, 60, fecha)
    _put(page, 40, 80, 'MONEDA')

    y = 100
    _row(page, y, fmt, [(X_MONEDA, 'PESOS'), (X_TIPO, 'LIQUIDEZ'), (X_INSTR, 'Peso')],
         vn=k * -1500.5, ars=k * -1500.5, usd=k * -1.22, pct=-0.5)
    y += 14
    _row(page, y, fmt, [(X_TIPO, 'Total'), (X_TIPO + 30, 'LIQUIDEZ')],
         ars=k * -1500.5, usd=k * -1.22, pct=-0.5)
    y += 14
    _row(page, y, fmt, [(X_TIPO, 'BONOS'), (X_TIPO + 30, 'SOBERANOS'), (X_INSTR, 'BONO'), (X_INSTR + 30, 'AL30')],
         precio=0.8512, tir=12.5, vn=k * 100000, ars=k * 85120, usd=k * 68.95, pct=28.4)
    y += 14
    _row(page, y, fmt, [(X_TIPO, 'Total'), (X_TIPO + 30, 'BONOS'), (X_TIPO + 60, 'SOBERANOS')],
         ars=k * 85120, usd=k * 68.95, pct=28.4)
    y += 14
    _row(page, y, fmt, [(X_MONEDA, 'Total'), (X_MONEDA + 30, 'PESOS')], ars=k * 83619.5, usd=k * 67.73, pct=27.9)
    y += 14
    _row(page, y, fmt, [(X_MONEDA, 'USD'), (X_TIPO, 'CEDEARS'), (X_INSTR, 'CEDEAR'), (X_INSTR + 35, 'XYZ')],
         precio=12.3456, vn=k * 10, ars=k * 216000, usd=k * 175, pct=72.1)
    y += 14
    _row(page, y, fmt, [(X_TIPO, 'Total'), (X_TIPO + 30, 'CEDEARS')], ars=k * 216000, usd=k * 175, pct=72.1)
    y += 14
    _row(page, y, fmt, [(X_MONEDA, 'Total'), (X_MONEDA + 30, 'USD')], ars=k * 216000, usd=k * 175, pct=72.1)
    total_ars, total_usd = 299619.5, 242.73
    if usd_link:
        # seccion que SBS agrega desde el 27/11/2026: letras en pesos atadas al dolar
        y += 14
        _row(page, y, fmt, [(X_MONEDA, 'USD'), (X_MONEDA + 25, 'LINK'), (X_TIPO, 'LETRAS'), (X_INSTR, 'LETRA'),
                            (X_INSTR + 30, 'D16E6')], precio=1.05, vn=k * 50000, ars=k * 52500, usd=k * 42.5, pct=14.9)
        y += 14
        _row(page, y, fmt, [(X_TIPO, 'Total'), (X_TIPO + 30, 'LETRAS')], ars=k * 52500, usd=k * 42.5, pct=14.9)
        y += 14
        _row(page, y, fmt, [(X_MONEDA, 'Total'), (X_MONEDA + 30, 'USD'), (X_MONEDA + 55, 'LINK')],
             ars=k * 52500, usd=k * 42.5, pct=14.9)
        total_ars, total_usd = total_ars + 52500, total_usd + 42.5
    y += 14
    _row(page, y, fmt, [(X_MONEDA, 'Total'), (X_MONEDA + 30, 'general')], ars=k * total_ars, usd=k * total_usd,
         pct=100)

    if not rotated:
        src.save(path)
        return path

    # Version "vieja" rotada: la pagina se guarda vertical con /Rotate 90, y el contenido
    # queda girado en el espacio sin rotar (como algunos PDF de 2025).
    out = fitz.open()
    p = out.new_page(width=PAGE_H, height=PAGE_W)
    p.show_pdf_page(p.rect, src, 0, rotate=90)
    p.set_rotation(90)
    out.save(path)
    return path


def cuenta_corriente_xlsx(path, comitente='12345'):
    """Export de cuenta corriente con bloques Disponible / No Disponible."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['Fecha de Concertacion', 'Fecha de Liquidacion', 'Detalle', 'Valor Nominal',
               'Precio', 'Importe Neto', 'Saldo'])
    ws.append([f'Numero comitente: {comitente}'])
    ws.append(['Disponible'])
    ws.append(['Peso - $'])
    ws.append([None, None, 'Saldo Anterior', None, None, None, '1.000,00'])
    ws.append(['02/01/2026', '02/01/2026', 'Recibo de Cobro 123', None, None, '50.000,00', '51.000,00'])
    ws.append(['05/01/2026', '07/01/2026', 'Boleto 1 / COMPRA / AL30', '100', '850,00', '-85.000,00', '-34.000,00'])
    ws.append(['06/01/2026', '06/01/2026', 'Boleto 2 / APCOL / caucion', None, None, '-1.000,00', '-35.000,00'])
    ws.append(['10/01/2026', '10/01/2026', 'Renta AL30', None, None, '1.200,00', '-33.800,00'])
    ws.append(['15/01/2026', '15/01/2026', 'Comprobante de Pago 9', None, None, '-10.000,00', '-43.800,00'])
    ws.append(['16/01/2026', '16/01/2026', 'Liquidacion de Rescate FCI', None, None, '500,00', '-43.300,00'])
    ws.append(['Dolar - U$S'])
    ws.append([None, None, 'Saldo Anterior', None, None, None, '0,00'])
    ws.append(['20/01/2026', '20/01/2026', 'Recibo de Cobro 456', None, None, '300,00', '300,00'])
    ws.append(['No Disponible'])
    ws.append(['Peso - $'])
    ws.append([None, None, 'Saldo Anterior', None, None, None, '0,00'])
    ws.append(['02/01/2026', '02/01/2026', 'Bloqueo Monetario', None, None, '-50.000,00', '-50.000,00'])
    ws.append(['03/01/2026', '03/01/2026', 'Desbloqueo Monetario', None, None, '50.000,00', '0,00'])
    wb.save(path)
    return path


def cuenta_corriente_xlsx_nuevo(path, comitente='12345'):
    """Export nuevo de clientes.quicktrade.com.ar: fechas y numeros reales, columna de comitente."""
    import datetime as dt
    wb = Workbook()
    ws = wb.active
    ws.append(['Número de Comitente', 'Fecha de Concertación', 'Fecha de Liquidación', 'Detalle',
               'Valor Nominal', 'Precio', 'Importe Neto', 'Saldo'])
    ws.append([None, 'Disponible'])
    ws.append([None, 'Peso - $'])
    ws.append([int(comitente), None, None, 'Saldo Anterior', None, None, None, 1000.0])
    ws.append([int(comitente), dt.datetime(2026, 1, 2), dt.datetime(2026, 1, 2), 'Recibo de Cobro 123',
               None, None, 50000.0, 51000.0])
    ws.append([int(comitente), dt.datetime(2026, 1, 5), dt.datetime(2026, 1, 7), 'Boleto 1 / COMPRA / AL30',
               100, 850.0, -85000.0, -34000.0])
    ws.append([int(comitente), dt.datetime(2026, 1, 15), dt.datetime(2026, 1, 15), 'Comprobante de Pago 9',
               None, None, -10000.0, -44000.0])
    ws.append([None, 'Dolar - U$S'])
    ws.append([int(comitente), dt.datetime(2026, 1, 20), dt.datetime(2026, 1, 20), 'Recibo de Cobro 456',
               None, None, 300.0, 300.0])
    wb.save(path)
    return path
