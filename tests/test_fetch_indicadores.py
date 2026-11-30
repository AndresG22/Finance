import datetime as dt
import importlib
import sys

import pytest


@pytest.fixture
def fi(tmp_path, monkeypatch):
    monkeypatch.setattr(sys, 'argv', ['fetch_indicadores.py'])  # lee la fecha desde argv al importarse
    mod = importlib.import_module('fetch_indicadores')
    monkeypatch.setattr(mod, 'WORK', str(tmp_path))
    return mod


def _rows(n, last=None):
    last = last or dt.date.today()
    return [{'fecha': (last - dt.timedelta(days=n - 1 - i)).isoformat(), 'valor': i} for i in range(n)]


def test_write_series_ok(fi, tmp_path):
    fi.write_series('serie', ['fecha', 'valor'], _rows(10), 'fecha', max_age_days=5)
    assert fi.count_rows(str(tmp_path / 'serie.csv')) == 10


def test_vacio_no_pisa_el_anterior(fi, tmp_path):
    fi.write_series('serie', ['fecha', 'valor'], _rows(10), 'fecha', max_age_days=5)
    with pytest.raises(ValueError, match='0 filas'):
        fi.write_series('serie', ['fecha', 'valor'], [], 'fecha', max_age_days=5)
    assert fi.count_rows(str(tmp_path / 'serie.csv')) == 10


def test_historial_truncado(fi, tmp_path):
    fi.write_series('serie', ['fecha', 'valor'], _rows(10), 'fecha', max_age_days=5)
    with pytest.raises(ValueError, match='truncado'):
        fi.write_series('serie', ['fecha', 'valor'], _rows(5), 'fecha', max_age_days=5)
    assert fi.count_rows(str(tmp_path / 'serie.csv')) == 10


def test_dato_viejo(fi):
    viejo = _rows(10, last=dt.date.today() - dt.timedelta(days=30))
    with pytest.raises(ValueError, match='dias'):
        fi.write_series('serie', ['fecha', 'valor'], viejo, 'fecha', max_age_days=5)


def test_serie_mensual(fi, tmp_path):
    hoy = dt.date.today()
    rows = [{'fecha': f'{hoy.year}-{hoy.month:02d}', 'valor': 1}]
    fi.write_series('ipc', ['fecha', 'valor'], rows, 'fecha', max_age_days=40)
    assert fi.count_rows(str(tmp_path / 'ipc.csv')) == 1
