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
import os
import subprocess
import sys

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPTS_DIR, '..', '..', 'Consolidado_Carteras_SBS.xlsx')
FICHAS_XLSX = os.path.join(SCRIPTS_DIR, '..', '..', 'Fichas_Clientes.xlsx')

# (script, required) - required=False means "continue the run even if this fails"
STEPS = [
    ('batch_extract.py', True),
    ('build_dataframes.py', True),
    ('fetch_indicadores.py', False),
    ('batch_cuenta_corriente.py', True),
    ('build_workbook.py', True),
]

# Path to the xlsx skill's recalc.py (recalculates formulas via headless LibreOffice).
# If the Claude Code skills cache path changes, update this glob or hardcode a new path.
RECALC_GLOB = os.path.expanduser(
    '~/Library/Application Support/Claude/local-agent-mode-sessions/skills-plugin/'
    '*/*/skills/xlsx/scripts/recalc.py'
)


def find_recalc_script():
    matches = glob.glob(RECALC_GLOB)
    return matches[0] if matches else None


def notify(title, message):
    """Native macOS notification - best-effort, never raises (a broken notification
    should never be the reason the pipeline itself reports failure)."""
    print(f'[notificacion] {title}: {message}')
    try:
        script = f'display notification {message!r} with title {title!r} sound name "Basso"'
        subprocess.run(['osascript', '-e', script], timeout=10, capture_output=True)
    except Exception as e:
        print(f'(no se pudo mostrar la notificacion nativa: {e})')


def main():
    warnings = []

    for step, required in STEPS:
        print(f'--- running {step} ---')
        result = subprocess.run([sys.executable, os.path.join(SCRIPTS_DIR, step)])
        if result.returncode != 0:
            if required:
                notify('Pipeline SBS: se cortó',
                       f'{step} falló y es un paso obligatorio. Nada se actualizó. Ver run_log.txt.')
                sys.exit(1)
            warnings.append(f'{step} fallo (no bloqueante) - revisar _work/run_log.txt')

    recalc_script = find_recalc_script()
    if not recalc_script:
        msg = ('No se encontró recalc.py de la skill de xlsx - las fórmulas de los .xlsx '
               'NO se recalcularon. Abrilos una vez en Excel para que tomen los valores.')
        print('WARNING:', msg)
        notify('Pipeline SBS: falta recalcular', msg)
        return

    env = os.environ.copy()
    lo_bin = '/Applications/LibreOffice.app/Contents/MacOS'
    if os.path.isdir(lo_bin) and lo_bin not in env.get('PATH', ''):
        env['PATH'] = lo_bin + os.pathsep + env.get('PATH', '')

    for path in (OUTPUT_XLSX, FICHAS_XLSX):
        print(f'--- recalculating formulas with LibreOffice: {os.path.basename(path)} ---')
        result = subprocess.run([sys.executable, recalc_script, os.path.abspath(path), '150'], env=env)
        if result.returncode != 0:
            notify('Pipeline SBS: recalculo falló',
                   f'{os.path.basename(path)} no se pudo recalcular con LibreOffice. Revisar a mano.')
            sys.exit(1)
        print('done:', os.path.abspath(path))

    print('--- validando resultados ---')
    result = subprocess.run([sys.executable, os.path.join(SCRIPTS_DIR, 'validate_workbook.py'),
                              OUTPUT_XLSX, FICHAS_XLSX])
    if result.returncode != 0:
        warnings.append('validate_workbook.py encontró problemas - ver el detalle arriba en el log')

    if warnings:
        notify('Pipeline SBS: terminó con avisos', ' | '.join(warnings))
    else:
        print('Pipeline SBS: todo OK, sin avisos.')


if __name__ == '__main__':
    main()
