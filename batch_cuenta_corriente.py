import csv
import glob
import json
import os

from parse_cuenta_corriente import parse_cuenta_corriente

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
from config import REPORTES_DIR as FOLDER, WORK_DIR as WORK
os.makedirs(WORK, exist_ok=True)


def moneda_simple(moneda_cuenta):
    if not moneda_cuenta:
        return None
    if moneda_cuenta.strip().upper() in ('ARS', '$', 'PESOS', 'PESO'):
        return 'ARS'
    if moneda_cuenta.strip().upper() in ('USD', 'U$S', 'US$', 'DOLARES', 'DÓLARES'):
        return 'USD'
    if moneda_cuenta.startswith('Peso'):
        return 'ARS'
    if moneda_cuenta.startswith('D') or moneda_cuenta.startswith('Dólar') or moneda_cuenta.startswith('Dolar'):
        return 'USD'
    return moneda_cuenta


def load_cliente_map():
    """comitente -> nombre de cliente, tomado de lo ya extraido de los reportes de cartera."""
    path = os.path.join(WORK, 'all_carteras.json')
    mapping = {}
    if not os.path.exists(path):
        return mapping
    with open(path, encoding='utf-8') as f:
        data = json.load(f)
    for d in data:
        com = d.get('comitente')
        nom = d.get('cliente_nombre')
        if com and nom and com not in mapping:
            mapping[com] = nom
    return mapping


def main():
    cliente_map = load_cliente_map()
    files = sorted(glob.glob(os.path.join(FOLDER, 'resumen-*.xlsx')))
    all_movs = []
    for path in files:
        try:
            result = parse_cuenta_corriente(path)
        except Exception as e:
            print(f'ERROR parseando {os.path.basename(path)}: {e}')
            continue
        com = result['comitente']
        cliente = cliente_map.get(com, f'Comitente {com}')
        for m in result['movimientos']:
            m['cliente'] = cliente
            m['moneda'] = moneda_simple(m['moneda_cuenta'])
            m['archivo'] = os.path.basename(path)
            all_movs.append(m)
        print(f'{os.path.basename(path)}: comitente {com} ({cliente}) -> {len(result["movimientos"])} movimientos')

    all_movs.sort(key=lambda m: (m['cliente'], m['fecha_concertacion'] or '', m['moneda'] or ''))

    fieldnames = ['cliente', 'comitente', 'fecha_concertacion', 'fecha_liquidacion', 'disponibilidad',
                  'moneda', 'moneda_cuenta', 'tipo_movimiento', 'detalle', 'valor_nominal', 'precio',
                  'importe_neto', 'saldo', 'archivo']
    out = os.path.join(WORK, 'aportes_retiros.csv')
    with open(out, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for m in all_movs:
            w.writerow({k: m.get(k) for k in fieldnames})

    print(f'\ntotal: {len(all_movs)} movimientos de {len(files)} archivo(s) -> {out}')
    if not files:
        print('(no se encontro ningun archivo "resumen-*.xlsx" en la carpeta reportes)')


if __name__ == '__main__':
    main()
