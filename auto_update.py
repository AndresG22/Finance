"""
Actualiza los dos Excel automaticamente cuando aparecen reportes nuevos en reportes/.

Lo lanza launchd (ver com.andresgianfelici.sbs-carteras.plist) por dos vias:
  - WatchPaths: apenas cambia el contenido de la carpeta reportes/ (la regla de Mail
    guarda los PDF, o vos dejas un resumen-*.xlsx de cuenta corriente a mano).
  - StartInterval (cada 30 min) + RunAtLoad: red de seguridad por si alguna vez se pierde
    un evento (OneDrive sincronizando desde otro equipo, Mac dormida, etc.).
En ambos casos este script primero decide SI hay algo nuevo; si no lo hay, sale en
milisegundos sin hacer nada.

Como decide:
  - Huella = (nombre, tamano) de todos los *.pdf y resumen-*.xlsx de reportes/. Se compara
    con la de la ultima corrida exitosa (_work/auto_update_state.json).
  - Si cambio, espera a que el lote termine de llegar (el mail trae ~11 PDF; no tiene sentido
    arrancar con 3 de 11): espera hasta que el archivo mas nuevo tenga >= QUIET_SECONDS.
  - Corre run_all.py UNA vez. Si mientras corria llegaron mas archivos, vuelve a correr.
  - Un candado (flock) evita dos corridas simultaneas.

Si el pipeline falla: avisa por notificacion y NO reintenta la misma huella hasta pasadas
RETRY_AFTER_FAILURE_HOURS horas (para no spamear una notificacion cada 30 min), salvo que
lleguen archivos nuevos o se lo fuerce con --force.

Uso manual:
  python3 auto_update.py            # igual que lo haria launchd
  python3 auto_update.py --force    # corre aunque no haya cambios
  python3 auto_update.py --status   # muestra el ultimo estado y sale
Log: ~/Library/Logs/sbs-carteras/auto_update.log  (afuera de OneDrive a proposito: launchd
no puede abrir un log que viva dentro de la carpeta de OneDrive - falla al arrancar con
exit 78 y no deja rastro, que fue justamente lo que paso con la primera version).
"""
import datetime as dt
import fcntl
import glob
import hashlib
import json
import os
import re
import subprocess
import sys
import time

from notify import notify
from run_all import EXIT_WITH_WARNINGS, STATUS_PATH

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
from config import REPORTES_DIR as REPORTES, WORK_DIR as WORK, LOG_DIR, OTRAS_CUENTAS_DIR
STATE_PATH = os.path.join(WORK, 'auto_update_state.json')
LOG_PATH = os.path.join(LOG_DIR, 'auto_update.log')
LOCK_PATH = os.path.join(LOG_DIR, 'auto_update.lock')

QUIET_SECONDS = 90                 # el archivo mas nuevo tiene que tener al menos esta edad
POLL_SECONDS = 15
MAX_WAIT_SECONDS = 15 * 60         # tope de espera por un lote que no termina de llegar
RETRY_AFTER_FAILURE_HOURS = 6
MAX_LOG_BYTES = 1_000_000

os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(WORK, exist_ok=True)


def log(msg):
    line = f'{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {msg}'
    print(line, flush=True)
    with open(LOG_PATH, 'a', encoding='utf-8') as f:
        f.write(line + '\n')


def rotate_log():
    try:
        if os.path.getsize(LOG_PATH) > MAX_LOG_BYTES:
            os.replace(LOG_PATH, LOG_PATH + '.1')
    except FileNotFoundError:
        pass


def snapshot():
    """(huella, cantidad de archivos, mtime del mas nuevo)."""
    files = sorted(glob.glob(os.path.join(REPORTES, '*.pdf')) +
                   glob.glob(os.path.join(REPORTES, 'resumen-*.xlsx')) +
                   glob.glob(os.path.join(OTRAS_CUENTAS_DIR, '*.csv')))
    items, newest = [], 0.0
    for f in files:
        try:
            st = os.stat(f)
        except FileNotFoundError:
            continue
        items.append((os.path.basename(f), st.st_size))
        newest = max(newest, st.st_mtime)
    return hashlib.sha256(json.dumps(items).encode()).hexdigest(), len(items), newest


def latest_report_date():
    best = None
    for f in glob.glob(os.path.join(REPORTES, 'Cartera_*_*.pdf')):
        m = re.search(r'_(\d{8})\.pdf$', f)
        if m and (best is None or m.group(1) > best):
            best = m.group(1)
    return dt.datetime.strptime(best, '%Y%m%d').strftime('%d/%m/%Y') if best else None


def load_state():
    try:
        with open(STATE_PATH, encoding='utf-8') as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def save_state(state):
    tmp = STATE_PATH + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(state, f, indent=1, ensure_ascii=False)
    os.replace(tmp, STATE_PATH)


def wait_for_quiet():
    """Espera a que deje de llegar gente. Devuelve la huella final."""
    t0 = time.time()
    while True:
        fp, n, newest = snapshot()
        age = time.time() - newest
        if age >= QUIET_SECONDS:
            return fp, n
        if time.time() - t0 > MAX_WAIT_SECONDS:
            log(f'aviso: el lote sigue llegando despues de {MAX_WAIT_SECONDS // 60} min, sigo igual')
            return fp, n
        log(f'llegaron archivos hace {int(age)}s; espero a que termine el lote...')
        time.sleep(POLL_SECONDS)


def run_pipeline():
    py = sys.executable
    with open(LOG_PATH, 'a', encoding='utf-8') as logf:
        logf.write(f'{dt.datetime.now():%Y-%m-%d %H:%M:%S}  --- inicio run_all.py ---\n')
        logf.flush()
        env = dict(os.environ, PYTHONIOENCODING='utf-8')
        result = subprocess.run([py, os.path.join(SCRIPTS_DIR, 'run_all.py')],
                                stdout=logf, stderr=subprocess.STDOUT, env=env)
    return result.returncode


def main():
    force = '--force' in sys.argv
    if '--status' in sys.argv:
        print(json.dumps(load_state(), indent=1, ensure_ascii=False))
        return

    lock = open(LOCK_PATH, 'w')
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        return  # ya hay otra corrida en curso; la que esta corriendo vuelve a mirar al terminar

    rotate_log()
    state = load_state()

    for _ in range(5):  # tope de vueltas por si siguen llegando archivos durante las corridas
        fp, n, _newest = snapshot()
        if fp == state.get('fingerprint') and not force:
            state['last_check'] = dt.datetime.now().isoformat(timespec='seconds')
            save_state(state)
            return

        if not force and fp == state.get('failed_fingerprint'):
            last_fail = state.get('last_failure')
            if last_fail:
                hours = (dt.datetime.now() - dt.datetime.fromisoformat(last_fail)).total_seconds() / 3600
                if hours < RETRY_AFTER_FAILURE_HOURS:
                    return  # ya fallo con exactamente estos archivos; no reintento todavia

        log(f'cambios detectados en reportes/ ({n} archivos de reporte). Preparando corrida.')
        fp, n = wait_for_quiet()
        force = False

        t0 = time.time()
        rc = run_pipeline()
        mins = (time.time() - t0) / 60
        status = {}
        try:
            with open(STATUS_PATH, encoding='utf-8') as f:
                status = json.load(f)
        except (FileNotFoundError, ValueError):
            pass

        if rc == 0:
            state.update({
                'fingerprint': fp, 'last_success': dt.datetime.now().isoformat(timespec='seconds'),
                'last_check': dt.datetime.now().isoformat(timespec='seconds'),
                'failed_fingerprint': None, 'last_failure': None,
            })
            save_state(state)
            ult = latest_report_date()
            notas = status.get('notes', [])
            log(f'OK: pipeline completo en {mins:.1f} min. Ultimo reporte: {ult}' + (f'. Notas: {notas}' if notas else ''))
            msg = f'Los dos Excel se actualizaron ({n} archivos, ultimo reporte {ult}).'
            if notas:
                msg += ' Nota: ' + ' | '.join(notas)
            notify('Carteras SBS actualizadas', msg, sound='Glass')
        elif rc == EXIT_WITH_WARNINGS:
            # Los Excel se regeneraron pero con algo para revisar (run_all.py ya mostro su propio
            # aviso). NO se marca como exito: se reintenta pasadas RETRY_AFTER_FAILURE_HOURS h
            # (por ejemplo si una fuente externa estaba caida y ya volvio).
            state.update({'failed_fingerprint': fp, 'last_failure': dt.datetime.now().isoformat(timespec='seconds')})
            save_state(state)
            log(f'CON PROBLEMAS: run_all.py termino con avisos tras {mins:.1f} min: {status.get("warnings")}')
            return
        else:
            state.update({'failed_fingerprint': fp, 'last_failure': dt.datetime.now().isoformat(timespec='seconds')})
            save_state(state)
            log(f'FALLO: run_all.py termino con codigo {rc} tras {mins:.1f} min. Ver el log.')
            notify('Carteras SBS: no se pudo actualizar',
                   f'run_all.py fallo (codigo {rc}). Detalle en ~/Library/Logs/sbs-carteras/auto_update.log')
            return
        # vuelve a mirar: si llegaron archivos mientras corria, hay otra vuelta


if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        log(f'ERROR inesperado en auto_update.py: {e!r}')
        notify('Carteras SBS: error en la actualizacion automatica', repr(e)[:200])
        raise
