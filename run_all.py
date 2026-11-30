"""
Regenerates Consolidado_Carteras_SBS.xlsx and Fichas_Clientes.xlsx from every PDF in reportes/.

Usage: python3 run_all.py

Steps: parse all PDFs -> reshape into CSVs -> fetch comparable indicators -> parse cuenta
corriente -> build both Excel workbooks -> recalculate formulas with LibreOffice -> run
sanity checks. A step marked "required" aborts the run if it fails (nothing usable would
come out the other end); a step marked "soft" (currently only fetch_indicadores.py) can
fail without aborting - the previous run's CSV for that one source just stays as-is, one
week stale, rather than taking down everything else that week.

Any failure or validation problem triggers a native macOS notification (in addition to
the console output) so a failure in the unattended Monday run doesn't just sit unread in
_work/run_log.txt.
"""
import glob
import json
import os
import subprocess
import sys

from notify import notify

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
from config import WORK_DIR, CONSOLIDADO_XLSX as OUTPUT_XLSX, FICHAS_XLSX, PANEL_PROPIO_XLSX

STATUS_PATH = os.path.join(WORK_DIR, 'last_run_status.json')
EXIT_WITH_WARNINGS = 3  # el pipeline completo, pero hay algo que revisar (auto_update.py lo distingue de "OK")


def write_status(warnings, notes):
    with open(STATUS_PATH, 'w', encoding='utf-8') as f:
        json.dump({'warnings': warnings, 'notes': notes}, f, ensure_ascii=False, indent=1)


# (script, required) - required=False means "continue the run even if this fails"
STEPS = [
    ('batch_extract.py', True),
    ('build_dataframes.py', True),
    ('fetch_indicadores.py', False),
    ('batch_cuenta_corriente.py', True),
    # Base SQLite con todas las cuentas (SBS + otras plataformas) y metricas de rendimiento.
    # No bloquean: si fallan, los Excel se arman igual (sin la hoja Rendimiento).
    ('load_db.py', False),
    ('rendimiento.py', False),
    ('rendimiento_activos.py', False),
    ('build_workbook.py', True),
    ('panel_propio.py', False),
    # Etapa 4: perfil inferido y alertas por cartera (valores, no formulas: no se recalcula).
    ('propuestas.py', False),
]

# recalc.py recalcula las formulas via LibreOffice headless. Se usa la copia propia del
# proyecto (vendor/) para no depender del cache interno de Claude, que puede moverse o
# desaparecer; el glob al cache queda solo como respaldo.
VENDORED_RECALC = os.path.join(SCRIPTS_DIR, 'vendor', 'xlsx_recalc', 'recalc.py')
RECALC_GLOB = os.path.expanduser(
    '~/Library/Application Support/Claude/local-agent-mode-sessions/skills-plugin/'
    '*/*/skills/xlsx/scripts/recalc.py'
)


def find_recalc_script():
    if os.path.exists(VENDORED_RECALC):
        return VENDORED_RECALC
    matches = glob.glob(RECALC_GLOB)
    return matches[0] if matches else None


def main():
    warnings = []  # problemas: el resultado puede estar mal -> exit 3
    notes = []     # informativo: el resultado esta bien pero conviene saberlo

    for step, required in STEPS:
        print(f'--- running {step} ---')
        result = subprocess.run([sys.executable, os.path.join(SCRIPTS_DIR, step)])
        if result.returncode != 0:
            if required:
                notify('Pipeline SBS: se cortó',
                       f'{step} falló y es un paso obligatorio. Nada se actualizó. Ver ~/Library/Logs/sbs-carteras/auto_update.log.')
                sys.exit(1)
            warnings.append(f'{step} fallo (no bloqueante) - ver ~/Library/Logs/sbs-carteras/auto_update.log')

    # Reportes que parecen de cartera pero no se pudieron leer (batch_extract los deja
    # anotados): no cortan la corrida, pero hay que avisar - es un cliente-semana faltante.
    try:
        with open(os.path.join(WORK_DIR, 'extract_warnings.json'), encoding='utf-8') as f:
            extract_errors = json.load(f).get('errors', [])
        if extract_errors:
            nombres = ', '.join(e['file'] for e in extract_errors[:3]) + ('...' if len(extract_errors) > 3 else '')
            warnings.append(f'{len(extract_errors)} reporte(s) de cartera no se pudieron leer: {nombres}')
    except (FileNotFoundError, ValueError):
        pass

    # Si alguna serie de indicadores se tomo de una fuente de respaldo, no es un error pero
    # cambia de donde sale el dato (y el usuario pidio fuentes verificables): se informa.
    try:
        with open(os.path.join(WORK_DIR, 'fuentes_indicadores.json'), encoding='utf-8') as f:
            for clave, meta in json.load(f).get('fuentes', {}).items():
                if 'RESPALDO ACTIVO' in meta.get('tipo', ''):
                    notes.append(f"{meta['descripcion']}: fuente de respaldo ({meta['fuente'].split(',')[0]})")
    except (FileNotFoundError, ValueError):
        pass

    recalc_script = find_recalc_script()
    if not recalc_script:
        msg = ('No se encontró recalc.py de la skill de xlsx - las fórmulas de los .xlsx '
               'NO se recalcularon. Abrilos una vez en Excel para que tomen los valores.')
        print('WARNING:', msg)
        notify('Pipeline SBS: falta recalcular', msg)
        write_status([msg], notes)
        sys.exit(EXIT_WITH_WARNINGS)

    env = os.environ.copy()
    lo_bin = '/Applications/LibreOffice.app/Contents/MacOS'
    if os.path.isdir(lo_bin) and lo_bin not in env.get('PATH', ''):
        env['PATH'] = lo_bin + os.pathsep + env.get('PATH', '')

    workbooks = [OUTPUT_XLSX, FICHAS_XLSX] + ([PANEL_PROPIO_XLSX] if os.path.exists(PANEL_PROPIO_XLSX) else [])
    for path in workbooks:
        print(f'--- recalculating formulas with LibreOffice: {os.path.basename(path)} ---')
        result = subprocess.run([sys.executable, recalc_script, os.path.abspath(path), '150'], env=env)
        if result.returncode != 0:
            notify('Pipeline SBS: recalculo falló',
                   f'{os.path.basename(path)} no se pudo recalcular con LibreOffice. Revisar a mano.')
            sys.exit(1)
        print('done:', os.path.abspath(path))

    print('--- validando resultados ---')
    result = subprocess.run([sys.executable, os.path.join(SCRIPTS_DIR, 'validate_workbook.py'), *workbooks])
    if result.returncode != 0:
        warnings.append('validate_workbook.py encontró problemas - ver el detalle arriba en el log')

    # Etapa 5: un informe por cliente. Necesita las fichas ya recalculadas (lee los valores).
    print('--- informes por cliente (Entregas/) ---')
    result = subprocess.run([sys.executable, os.path.join(SCRIPTS_DIR, 'entregas.py')])
    if result.returncode != 0:
        warnings.append('entregas.py no pudo armar los informes por cliente - ver el log')

    write_status(warnings, notes)
    if warnings:
        notify('Pipeline SBS: terminó con problemas', ' | '.join(warnings))
        sys.exit(EXIT_WITH_WARNINGS)
    print('Pipeline SBS: todo OK' + (f" (notas: {' | '.join(notes)})" if notes else ', sin avisos.'))


if __name__ == '__main__':
    main()
