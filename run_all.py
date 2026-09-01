"""
Regenerates Consolidado_Carteras_SBS.xlsx and Fichas_Clientes.xlsx from every PDF in reportes/.

Usage: python3 run_all.py

Steps: parse all PDFs -> reshape into CSVs -> build both Excel workbooks -> recalculate
formulas in both with LibreOffice (headless) so they open with correct cached values.
"""
import glob
import os
import subprocess
import sys

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPTS_DIR, '..', '..', 'Consolidado_Carteras_SBS.xlsx')
FICHAS_XLSX = os.path.join(SCRIPTS_DIR, '..', '..', 'Fichas_Clientes.xlsx')

STEPS = ['batch_extract.py', 'build_dataframes.py', 'fetch_indicadores.py',
         'batch_cuenta_corriente.py', 'build_workbook.py']

# Path to the xlsx skill's recalc.py (recalculates formulas via headless LibreOffice).
# If the Claude Code skills cache path changes, update this glob or hardcode a new path.
RECALC_GLOB = os.path.expanduser(
    '~/Library/Application Support/Claude/local-agent-mode-sessions/skills-plugin/'
    '*/*/skills/xlsx/scripts/recalc.py'
)


def find_recalc_script():
    matches = glob.glob(RECALC_GLOB)
    return matches[0] if matches else None


def main():
    for step in STEPS:
        print(f'--- running {step} ---')
        subprocess.run([sys.executable, os.path.join(SCRIPTS_DIR, step)], check=True)

    recalc_script = find_recalc_script()
    if not recalc_script:
        print('WARNING: could not find the xlsx skill\'s recalc.py - formulas were NOT recalculated.')
        print('Open the file in Excel once (or run recalc.py manually) so cached values are correct.')
        return

    env = os.environ.copy()
    lo_bin = '/Applications/LibreOffice.app/Contents/MacOS'
    if os.path.isdir(lo_bin) and lo_bin not in env.get('PATH', ''):
        env['PATH'] = lo_bin + os.pathsep + env.get('PATH', '')
    for path in (OUTPUT_XLSX, FICHAS_XLSX):
        print(f'--- recalculating formulas with LibreOffice: {os.path.basename(path)} ---')
        subprocess.run([sys.executable, recalc_script, os.path.abspath(path), '150'],
                        check=True, env=env)
        print('done:', os.path.abspath(path))


if __name__ == '__main__':
    main()
