import os
import re
import glob
import json
import datetime as dt
from parse_carteras import parse_pdf, FOLDER

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(SCRIPTS_DIR, '_work')
os.makedirs(OUT, exist_ok=True)

FNAME_NEW = re.compile(r'^Cartera_(?P<com>[\w-]+)_(?P<y>\d{4})(?P<m>\d{2})(?P<d>\d{2})\.pdf$')
# old style: "<com> Cartera Capital DD-M.pdf" or "<com> DD-M Cartera Capital.pdf" or with year "DD-MM"
FNAME_OLD_A = re.compile(r'^(?P<com>[\w-]+)\s+Cartera Capital (?P<d>\d{1,2})-(?P<m>\d{1,2})\.pdf$')
FNAME_OLD_B = re.compile(r'^(?P<com>[\w-]+)\s+(?P<d>\d{1,2})-(?P<m>\d{1,2}) Cartera Capital\.pdf$')

# Comitentes that arrived by mistake (not the user's own clients) - excluded from all output.
# Comitentes que llegaron por error. Son numeros de cuenta de terceros, asi que la lista
# vive en excluded_comitentes.txt (uno por linea, fuera de git). 'CONSOLIDADO' es el
# reporte multi-cuenta, que siempre se excluye.
_EXCL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'excluded_comitentes.txt')
EXCLUDED_COMITENTES = {'CONSOLIDADO'} | (
    {l.strip() for l in open(_EXCL_FILE, encoding='utf-8') if l.strip() and not l.startswith('#')}
    if os.path.exists(_EXCL_FILE) else set())


def guess_date_from_filename(fname, fallback_fecha_val, doc_year_hint=None):
    m = FNAME_NEW.match(fname)
    if m:
        return dt.date(int(m.group('y')), int(m.group('m')), int(m.group('d')))
    for pat in (FNAME_OLD_A, FNAME_OLD_B):
        m = pat.match(fname)
        if m:
            day, month = int(m.group('d')), int(m.group('m'))
            # infer year from the report's own Fecha de Valuacion if available
            year = doc_year_hint or 2025
            try:
                return dt.date(year, month, day)
            except ValueError:
                return None
    return None


def parse_fecha_valuacion(s, number_format='ar'):
    if not s:
        return None
    # could be DD/MM/YYYY (ar-format reports) or MM/DD/YYYY (us-format reports)
    parts = s.split('/')
    if len(parts) != 3:
        return None
    a, b, y = parts
    a, b, y = int(a), int(b), int(y)
    if a > 12:
        d, mo = a, b
    elif b > 12:
        mo, d = a, b
    elif number_format == 'us':
        mo, d = a, b
    else:
        d, mo = a, b
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def looks_like_cartera_report(fname):
    """El nombre sigue alguno de los formatos de reporte de cartera conocidos."""
    return bool(FNAME_NEW.match(fname) or FNAME_OLD_A.match(fname) or FNAME_OLD_B.match(fname))


def main():
    # La regla de Mail guarda TODO .pdf que llega del remitente (certificados de retencion,
    # comunicados, etc.), no solo los reportes de cartera. Lo que no es un reporte se ignora
    # sin drama; pero un archivo que SI parece un reporte (por el nombre) y no se puede leer
    # es un cliente-semana que se pierde en silencio, asi que eso se reporta como aviso.
    files = sorted(glob.glob(os.path.join(FOLDER, '*.pdf')))
    results = []
    errors = []
    ignored = []
    for path in files:
        fname = os.path.basename(path)
        try:
            data = parse_pdf(path)
        except Exception as e:
            if looks_like_cartera_report(fname):
                errors.append({"file": fname, "error": str(e)})
            else:
                ignored.append(fname)
            continue

        if not data.get('comitente') or not data.get('fecha_valuacion'):
            if looks_like_cartera_report(fname):
                errors.append({"file": fname, "error": "parece un reporte de cartera pero no se pudo leer el comitente/fecha"})
            else:
                ignored.append(fname)
            continue

        if data['comitente'].startswith('(Varios'):
            data['comitente'] = 'CONSOLIDADO'
            data['cliente_nombre'] = 'CONSOLIDADO (varias cuentas)'

        fecha = parse_fecha_valuacion(data.get('fecha_valuacion'), data.get('number_format', 'ar'))
        year_hint = fecha.year if fecha else None
        fname_date = guess_date_from_filename(fname, data.get('fecha_valuacion'), year_hint)

        final_date = fecha or fname_date
        data['fecha_resolved'] = final_date.isoformat() if final_date else None
        data['fecha_source'] = 'pdf_text' if fecha else ('filename' if fname_date else None)
        if data.get('comitente') in EXCLUDED_COMITENTES:
            continue
        results.append(data)

    with open(os.path.join(OUT, 'all_carteras.json'), 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=1)

    print(f"parsed {len(results)} files, {len(errors)} errors, {len(ignored)} ignored (not cartera reports)")
    for name in ignored:
        print(" ignorado (no es un reporte de cartera):", name)
    for e in errors:
        print(" ERROR:", e['file'], '->', e['error'])

    # run_all.py lee esto para convertir los errores en una notificacion (sin cortar la corrida)
    with open(os.path.join(OUT, 'extract_warnings.json'), 'w', encoding='utf-8') as f:
        json.dump({'errors': errors, 'ignored': ignored}, f, ensure_ascii=False, indent=1)

    # sanity: any file where fecha missing entirely
    missing = [r['file'] for r in results if not r['fecha_resolved']]
    if missing:
        print(f"{len(missing)} files with NO resolvable date:")
        for m in missing:
            print("  ", m)

    missing_com = [r['file'] for r in results if not r['comitente']]
    if missing_com:
        print(f"{len(missing_com)} files with NO comitente parsed:")
        for m in missing_com:
            print("  ", m)


if __name__ == '__main__':
    main()
