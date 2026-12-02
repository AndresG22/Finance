import fitz
import pytest

import parse_carteras as pc
import sample_docs


def _by_instrument(result):
    return {r['instrumento']: r for r in result['records']}


@pytest.mark.parametrize('fmt', ['ar', 'us'])
@pytest.mark.parametrize('rotated', [False, True])
def test_parse_pdf_completo(tmp_path, fmt, rotated):
    path = sample_docs.cartera_pdf(str(tmp_path / 'c.pdf'), fmt=fmt, rotated=rotated)
    r = pc.parse_pdf(path)

    assert r['number_format'] == fmt
    assert r['comitente'] == '12345'
    assert r['cliente_nombre'] == 'PEREZ JUAN'
    assert r['mep'] == pytest.approx(1234.56)
    assert r['ccl'] == pytest.approx(1250.0)
    assert r['fecha_valuacion'] == '15/03/2026'

    recs = _by_instrument(r)
    assert set(recs) == {'Peso', 'BONO AL30', 'CEDEAR XYZ'}

    peso = recs['Peso']
    assert (peso['moneda'], peso['tipo_activo']) == ('PESOS', 'LIQUIDEZ')
    # negativo en formato contable: el '-' viene suelto y se pega al numero que sigue
    assert peso['vn'] == pytest.approx(-1500.5)
    assert peso['ars'] == pytest.approx(-1500.5)
    assert peso['usd'] == pytest.approx(-1.22)

    bono = recs['BONO AL30']
    assert (bono['moneda'], bono['tipo_activo']) == ('PESOS', 'BONOS SOBERANOS')
    assert bono['precio'] == pytest.approx(0.8512)
    assert bono['tir'] == pytest.approx(12.5)
    assert bono['vn'] == pytest.approx(100000)
    assert bono['ars'] == pytest.approx(85120)

    cedear = recs['CEDEAR XYZ']
    assert (cedear['moneda'], cedear['tipo_activo']) == ('USD', 'CEDEARS')
    assert cedear['precio'] == pytest.approx(12.3456)
    assert cedear['usd'] == pytest.approx(175)

    scopes = [(t['scope'], t['moneda'], t['tipo_activo']) for t in r['totals']]
    assert scopes == [
        ('TIPO_ACTIVO', 'PESOS', 'LIQUIDEZ'),
        ('TIPO_ACTIVO', 'PESOS', 'BONOS SOBERANOS'),
        ('MONEDA', 'PESOS', None),
        ('TIPO_ACTIVO', 'USD', 'CEDEARS'),
        ('MONEDA', 'USD', None),
        ('GENERAL', None, None),
    ]
    general = r['totals'][-1]
    assert general['ars'] == pytest.approx(299619.5)
    assert general['usd'] == pytest.approx(242.73)
    assert general['pct'] == pytest.approx(100)


def test_pdf_rotado_realmente_esta_rotado(tmp_path):
    """Guarda contra un falso positivo: el PDF rotado de prueba tiene que necesitar la
    correccion de rotacion, si no el test de arriba no prueba nada."""
    path = sample_docs.cartera_pdf(str(tmp_path / 'r.pdf'), rotated=True)
    page = fitz.open(path)[0]
    assert page.rotation == 90
    raw = {w[4]: w for w in page.get_text('words')}
    fixed = {w[4]: w for w in pc.get_words(page)}
    assert raw['COMITENTE'][:2] != pytest.approx(fixed['COMITENTE'][:2])


@pytest.mark.parametrize('fmt,text,expected', [
    ('ar', '1.234,56', 1234.56),
    ('ar', '-0,5%', -0.5),
    ('us', '1,234.56', 1234.56),
    ('us', '12.5%', 12.5),
    ('ar', 'abc', None),
])
def test_to_number(monkeypatch, fmt, text, expected):
    monkeypatch.setattr(pc, '_CURRENT_FMT', fmt)
    assert pc.to_number(text) == (pytest.approx(expected) if expected is not None else None)


def test_extract_numeric_tail_signo_suelto():
    tokens = [(582, '1,5'), (650, '-'), (662, '100'), (712, '200'), (762, '3'), (806, '4%')]
    out = pc.extract_numeric_tail(tokens)
    # se asigna de derecha a izquierda: pct, usd, ars, vn, (tir), precio
    assert out == {'precio': '1,5', 'tir': None, 'vn': '-100', 'ars': '200', 'usd': '3', 'pct': '4%'}


def test_seccion_usd_link(tmp_path):
    # desde el reporte del 27/11/2026 SBS agrega "USD LINK": letras en pesos atadas al dolar
    r = pc.parse_pdf(sample_docs.cartera_pdf(str(tmp_path / 'c.pdf'), usd_link=True))
    letra = _by_instrument(r)['LETRA D16E6']
    assert (letra['moneda'], letra['tipo_activo']) == ('USD LINK', 'LETRAS')
    assert letra['ars'] == pytest.approx(52500)
    monedas = [(t['moneda'], t['ars']) for t in r['totals'] if t['scope'] == 'MONEDA']
    assert monedas == [('PESOS', pytest.approx(83619.5)), ('USD', pytest.approx(216000)),
                       ('USD LINK', pytest.approx(52500))]
    assert r['totals'][-1]['ars'] == pytest.approx(299619.5 + 52500)
