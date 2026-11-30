"""
Instala la automatizacion en esta Mac a partir de las plantillas del repo y de config.py.

  python3 install_launchagent.py              # escribe el LaunchAgent y lo (re)carga
  python3 install_launchagent.py --mail-rule  # ademas compila el AppleScript de la regla de Mail
  python3 install_launchagent.py --dry-run    # solo muestra lo que escribiria

La regla de Mail en si (De contiene <remitente> -> Ejecutar AppleScript -> GuardarCarteraSBS)
se sigue dando de alta a mano en Mail -> Ajustes -> Reglas.
"""
import os
import subprocess
import sys

from config import SCRIPTS_DIR, REPORTES_DIR, LOG_DIR

LABEL = 'com.andresgianfelici.sbs-carteras'
PLIST_DEST = os.path.expanduser(f'~/Library/LaunchAgents/{LABEL}.plist')
SCPT_DEST = os.path.expanduser('~/Library/Application Scripts/com.apple.mail/GuardarCarteraSBS.scpt')


def render(template_name):
    with open(os.path.join(SCRIPTS_DIR, template_name), encoding='utf-8') as f:
        text = f.read()
    for key, value in {'__LABEL__': LABEL, '__PYTHON__': sys.executable,
                       '__SCRIPTS_DIR__': SCRIPTS_DIR, '__REPORTES_DIR__': REPORTES_DIR,
                       '__LOG_DIR__': LOG_DIR}.items():
        text = text.replace(key, value)
    return text


def main():
    dry = '--dry-run' in sys.argv
    plist = render('launchagent.plist.template')
    if dry:
        print(f'--- {PLIST_DEST}\n{plist}')
    else:
        os.makedirs(LOG_DIR, exist_ok=True)
        os.makedirs(os.path.dirname(PLIST_DEST), exist_ok=True)
        with open(PLIST_DEST, 'w', encoding='utf-8') as f:
            f.write(plist)
        domain = f'gui/{os.getuid()}'
        subprocess.run(['launchctl', 'bootout', f'{domain}/{LABEL}'], capture_output=True)
        subprocess.run(['launchctl', 'bootstrap', domain, PLIST_DEST], check=True)
        print(f'LaunchAgent instalado y cargado: {PLIST_DEST}')

    if '--mail-rule' in sys.argv:
        script = render('GuardarCarteraSBS.applescript.template')
        if dry:
            print(f'--- {SCPT_DEST}\n{script}')
        else:
            os.makedirs(os.path.dirname(SCPT_DEST), exist_ok=True)
            subprocess.run(['osacompile', '-o', SCPT_DEST, '-'], input=script.encode(), check=True)
            print(f'AppleScript de Mail compilado: {SCPT_DEST}')


if __name__ == '__main__':
    main()
