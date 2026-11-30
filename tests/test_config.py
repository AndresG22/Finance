import importlib
import json
import os

import pytest

import config

KEYS = ('REPORTES_DIR', 'OUTPUT_DIR', 'WORK_DIR', 'LOG_DIR', 'EXCLUDED_COMITENTES_FILE', 'CONFIG_FILE')


@pytest.fixture
def load(monkeypatch, tmp_path):
    def _load(env=None, local=None):
        for key in KEYS:
            monkeypatch.delenv('SBS_' + key, raising=False)
        monkeypatch.setenv('SBS_CONFIG_FILE', str(tmp_path / 'config.local.json'))
        if local is not None:
            (tmp_path / 'config.local.json').write_text(json.dumps(local))
        for k, v in (env or {}).items():
            monkeypatch.setenv(k, v)
        return importlib.reload(config)
    yield _load
    monkeypatch.undo()
    importlib.reload(config)


def test_defaults_reproducen_la_estructura_de_onedrive(load):
    c = load()
    assert c.REPORTES_DIR == os.path.dirname(c.SCRIPTS_DIR)
    assert c.OUTPUT_DIR == os.path.dirname(c.REPORTES_DIR)
    assert c.WORK_DIR == os.path.join(c.SCRIPTS_DIR, '_work')
    assert c.CONSOLIDADO_XLSX == os.path.join(c.OUTPUT_DIR, 'Consolidado_Carteras_SBS.xlsx')


def test_config_local(load, tmp_path):
    c = load(local={'reportes_dir': str(tmp_path / 'r')})
    assert c.REPORTES_DIR == str(tmp_path / 'r')
    assert c.OUTPUT_DIR == str(tmp_path)  # sigue siendo la carpeta de arriba


def test_variable_de_entorno_gana_sobre_config_local(load, tmp_path):
    c = load(env={'SBS_OUTPUT_DIR': str(tmp_path / 'env')}, local={'output_dir': str(tmp_path / 'json')})
    assert c.FICHAS_XLSX == str(tmp_path / 'env' / 'Fichas_Clientes.xlsx')
