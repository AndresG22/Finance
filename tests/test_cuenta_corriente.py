import pytest

import parse_cuenta_corriente as pcc
import sample_docs


@pytest.mark.parametrize('detalle,tipo', [
    ('Recibo de Cobro 123', 'aporte'),
    ('Comprobante de Pago 9', 'retiro'),
    ('Renta AL30', 'renta_amortizacion'),
    ('Amortización GD30', 'renta_amortizacion'),
    ('Final maturity XYZ', 'renta_amortizacion'),
    ('Boleto 1 / COMPRA / AL30', 'trade'),
    ('Boleto 2 / VENTA / AL30', 'trade'),
    ('Boleto 3 / APCOL / caucion', 'caucion'),
    ('Boleto 4 APTOM', 'caucion'),
    ('Bloqueo Monetario', 'fci_interno'),
    ('Desbloqueo Monetario', 'fci_interno'),
    ('Liquidación de Suscripción FCI', 'fci_interno'),
    ('Liquidacion de Rescate FCI', 'fci_interno'),
    ('Algo raro', 'otro'),
])
def test_classify(detalle, tipo):
    assert pcc.classify(detalle) == tipo


def test_parse_cuenta_corriente(tmp_path):
    r = pcc.parse_cuenta_corriente(sample_docs.cuenta_corriente_xlsx(str(tmp_path / 'resumen-x.xlsx')))
    assert r['comitente'] == '12345'
    movs = r['movimientos']
    assert len(movs) == 9  # las filas "Saldo Anterior" y los encabezados de bloque no cuentan

    disp = [m for m in movs if m['disponibilidad'] == 'Disponible']
    no_disp = [m for m in movs if m['disponibilidad'] == 'No Disponible']
    assert len(disp) == 7 and len(no_disp) == 2

    aportes = [m for m in disp if m['tipo_movimiento'] == 'aporte']
    assert [(m['moneda_cuenta'], m['importe_neto']) for m in aportes] == [
        ('Peso - $', 50000.0), ('Dolar - U$S', 300.0)]
    retiro, = [m for m in disp if m['tipo_movimiento'] == 'retiro']
    assert retiro['importe_neto'] == -10000.0
    assert retiro['fecha_concertacion'] == '2026-01-15'

    compra, = [m for m in movs if m['tipo_movimiento'] == 'trade']
    assert compra['valor_nominal'] == 100.0 and compra['precio'] == 850.0
    assert compra['fecha_liquidacion'] == '2026-01-07'

    # los bloqueos de "No Disponible" se espejan y cierran en cero
    assert sum(m['importe_neto'] for m in no_disp) == 0


def test_to_number_y_fecha():
    assert pcc.to_number('-1.234,50') == -1234.5
    assert pcc.to_number('') is None
    assert pcc.to_date('5/3/2026') == '2026-03-05'
    assert pcc.to_date(None) is None
