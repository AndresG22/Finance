"""
Rutas del pipeline, en un solo lugar.

Orden de prioridad para cada valor:
  1. Variable de entorno SBS_<CLAVE> (ej. SBS_REPORTES_DIR)
  2. config.local.json junto a este archivo (fuera de git; ver config.example.json)
  3. Valor por defecto, pensado para la estructura actual:
       SBS/                      <- output_dir (los dos .xlsx finales)
         reportes/               <- reportes_dir (PDF de SBS y resumen-*.xlsx)
           _scripts/             <- este repo
             _work/              <- work_dir (intermedios, fuera de git)
     y los logs en ~/Library/Logs/sbs-carteras (launchd no puede escribir logs en OneDrive).

Con los scripts en reportes/_scripts no hace falta configurar nada. Si el repo se clona en
otro lado, alcanza con poner reportes_dir (y output_dir si no es la carpeta de arriba).
"""
import json
import os

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
LOCAL_CONFIG_PATH = os.environ.get('SBS_CONFIG_FILE') or os.path.join(SCRIPTS_DIR, 'config.local.json')


def _load_local():
    if not os.path.exists(LOCAL_CONFIG_PATH):
        return {}
    with open(LOCAL_CONFIG_PATH, encoding='utf-8') as f:
        return json.load(f)


_LOCAL = _load_local()


def _get(key, default):
    value = os.environ.get('SBS_' + key.upper()) or _LOCAL.get(key) or default
    return os.path.abspath(os.path.expanduser(value))


REPORTES_DIR = _get('reportes_dir', os.path.dirname(SCRIPTS_DIR))
OUTPUT_DIR = _get('output_dir', os.path.dirname(REPORTES_DIR))
WORK_DIR = _get('work_dir', os.path.join(SCRIPTS_DIR, '_work'))
LOG_DIR = _get('log_dir', '~/Library/Logs/sbs-carteras')
EXCLUDED_COMITENTES_PATH = _get('excluded_comitentes_file',
                                os.path.join(SCRIPTS_DIR, 'excluded_comitentes.txt'))

CONSOLIDADO_XLSX = os.path.join(OUTPUT_DIR, 'Consolidado_Carteras_SBS.xlsx')
FICHAS_XLSX = os.path.join(OUTPUT_DIR, 'Fichas_Clientes.xlsx')
PANEL_PROPIO_XLSX = os.path.join(OUTPUT_DIR, 'Panel_Patrimonio_Propio.xlsx')
PROPUESTAS_XLSX = os.path.join(OUTPUT_DIR, 'Propuestas_Carteras.xlsx')
# Un informe por cliente para revisar y mandar (etapa 5), en una carpeta por fecha de corte.
ENTREGAS_DIR = _get('entregas_dir', os.path.join(OUTPUT_DIR, 'Entregas'))

# Base SQLite con todo lo que junta el pipeline (se reconstruye en cada corrida).
DB_PATH = _get('db_path', os.path.join(WORK_DIR, 'carteras.db'))

# Fotos de cuentas fuera de SBS (Binance, Fiwind, ...): un CSV por plataforma y fecha.
# Vive en la carpeta de reportes para que la automatizacion lo vea.
OTRAS_CUENTAS_DIR = _get('otras_cuentas_dir', os.path.join(REPORTES_DIR, 'otras_cuentas'))

# Comitentes de SBS que son cuentas propias (no de clientes). Se cargan en
# config.local.json como "comitentes_propios": ["..."]: son datos personales, no van al repo.
COMITENTES_PROPIOS = set(str(c) for c in (_LOCAL.get('comitentes_propios') or []))


if __name__ == '__main__':
    for name in ('SCRIPTS_DIR', 'REPORTES_DIR', 'OUTPUT_DIR', 'WORK_DIR', 'LOG_DIR',
                 'EXCLUDED_COMITENTES_PATH', 'CONSOLIDADO_XLSX', 'FICHAS_XLSX',
                 'PANEL_PROPIO_XLSX', 'PROPUESTAS_XLSX', 'ENTREGAS_DIR', 'DB_PATH', 'OTRAS_CUENTAS_DIR', 'COMITENTES_PROPIOS'):
        print(f'{name:26} {globals()[name]}')
