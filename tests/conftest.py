import os
import sys
import tempfile

# Los scripts leen las rutas de config.py al importarse: se apuntan a carpetas temporales
# ANTES de importar nada, para que los tests nunca toquen datos reales.
_TMP = tempfile.mkdtemp(prefix='sbs-tests-')
for key in ('REPORTES_DIR', 'OUTPUT_DIR', 'WORK_DIR', 'LOG_DIR'):
    os.environ['SBS_' + key] = os.path.join(_TMP, key.lower())
    os.makedirs(os.environ['SBS_' + key], exist_ok=True)
os.environ['SBS_EXCLUDED_COMITENTES_FILE'] = os.path.join(_TMP, 'excluded_comitentes.txt')

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
