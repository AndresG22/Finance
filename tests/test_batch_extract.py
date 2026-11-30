import datetime as dt

import pytest

import batch_extract as be


@pytest.mark.parametrize('s,fmt,expected', [
    ('15/03/2026', 'ar', dt.date(2026, 3, 15)),
    ('03/15/2026', 'us', dt.date(2026, 3, 15)),
    ('15/03/2026', 'us', dt.date(2026, 3, 15)),   # 15 > 12: no puede ser mes
    ('02/03/2026', 'ar', dt.date(2026, 3, 2)),
    ('02/03/2026', 'us', dt.date(2026, 2, 3)),
    ('basura', 'ar', None),
    (None, 'ar', None),
])
def test_parse_fecha_valuacion(s, fmt, expected):
    assert be.parse_fecha_valuacion(s, fmt) == expected


@pytest.mark.parametrize('fname,hint,expected', [
    ('Cartera_12345_20260315.pdf', None, dt.date(2026, 3, 15)),
    ('12345 Cartera Capital 7-4.pdf', 2025, dt.date(2025, 4, 7)),
    ('12345 7-4 Cartera Capital.pdf', None, dt.date(2025, 4, 7)),
    ('Certificado de Retencion.pdf', None, None),
])
def test_guess_date_from_filename(fname, hint, expected):
    assert be.guess_date_from_filename(fname, None, hint) == expected


@pytest.mark.parametrize('fname,ok', [
    ('Cartera_12345_20260315.pdf', True),
    ('12345 Cartera Capital 7-4.pdf', True),
    ('Certificado de Retencion.pdf', False),
])
def test_looks_like_cartera_report(fname, ok):
    assert be.looks_like_cartera_report(fname) is ok


def test_consolidado_siempre_excluido():
    assert 'CONSOLIDADO' in be.EXCLUDED_COMITENTES
