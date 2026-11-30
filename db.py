"""
Base SQLite del proyecto: una sola tabla por concepto, para todas las plataformas.

  cuentas      una fila por cuenta (comitente de SBS, billetera de Binance, ...)
  fotos        el estado de una cuenta en una fecha (un reporte semanal, un snapshot)
  tenencias    lo que habia en cada foto, instrumento por instrumento
  flujos       movimientos de cuenta corriente (aportes, retiros, rentas, compras...)
  indicadores  series de comparacion (dolar BNA, IPC, Merval, S&P 500)

La base se reconstruye entera en cada corrida a partir de lo que ya genera el pipeline,
asi que nunca queda desincronizada y no hace falta migrar nada: si cambia el esquema,
alcanza con volver a correr load_db.py.
"""
import os
import sqlite3

SCHEMA = """
CREATE TABLE cuentas (
    id          INTEGER PRIMARY KEY,
    plataforma  TEXT NOT NULL,          -- 'SBS', 'Binance', 'Fiwind', ...
    cuenta      TEXT NOT NULL,          -- comitente en SBS; sub-cuenta en las otras
    titular     TEXT,
    propia      INTEGER NOT NULL DEFAULT 0,  -- 1 = cuenta de Andres, 0 = cliente
    UNIQUE (plataforma, cuenta)
);

CREATE TABLE fotos (
    id          INTEGER PRIMARY KEY,
    cuenta_id   INTEGER NOT NULL REFERENCES cuentas(id),
    fecha       TEXT NOT NULL,          -- ISO yyyy-mm-dd
    origen      TEXT,                   -- archivo del que sale
    mep         REAL,
    ccl         REAL,
    total_ars   REAL,
    total_usd   REAL,
    UNIQUE (cuenta_id, fecha)
);

CREATE TABLE tenencias (
    foto_id      INTEGER NOT NULL REFERENCES fotos(id),
    moneda       TEXT,
    tipo_activo  TEXT,
    instrumento  TEXT NOT NULL,
    cantidad     REAL,
    precio       REAL,
    tir          REAL,
    valor_ars    REAL,
    valor_usd    REAL,
    pct_cartera  REAL,
    costo_usd    REAL,                  -- costo total de la posicion, si la plataforma lo da
    costo_ars    REAL,
    pnl_usd      REAL
);

CREATE TABLE flujos (
    cuenta_id          INTEGER NOT NULL REFERENCES cuentas(id),
    fecha_concertacion TEXT,
    fecha_liquidacion  TEXT,
    disponibilidad     TEXT,
    moneda             TEXT,
    tipo               TEXT,            -- aporte, retiro, renta_amortizacion, trade, ...
    detalle            TEXT,
    cantidad           REAL,
    precio             REAL,
    importe            REAL,
    archivo            TEXT
);

CREATE TABLE indicadores (
    serie  TEXT NOT NULL,               -- dolar_bna_venta, ipc, sp500, merval
    fecha  TEXT NOT NULL,
    valor  REAL,
    PRIMARY KEY (serie, fecha)
);

CREATE INDEX idx_fotos_fecha ON fotos (fecha);
CREATE INDEX idx_tenencias_foto ON tenencias (foto_id);
CREATE INDEX idx_flujos_cuenta ON flujos (cuenta_id, fecha_concertacion);

-- La foto mas reciente de cada cuenta.
CREATE VIEW ultima_foto AS
SELECT f.*, c.plataforma, c.cuenta, c.titular, c.propia
FROM fotos f JOIN cuentas c ON c.id = f.cuenta_id
WHERE f.fecha = (SELECT MAX(f2.fecha) FROM fotos f2 WHERE f2.cuenta_id = f.cuenta_id);
"""


def create(path):
    """Crea una base vacia en `path` (pisando la que hubiera)."""
    if os.path.exists(path):
        os.remove(path)
    conn = sqlite3.connect(path)
    conn.executescript(SCHEMA)
    return conn


def connect(path):
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    return conn


def cuenta_id(conn, plataforma, cuenta, titular=None, propia=False):
    row = conn.execute('SELECT id FROM cuentas WHERE plataforma = ? AND cuenta = ?',
                       (plataforma, cuenta)).fetchone()
    if row:
        if titular:
            conn.execute('UPDATE cuentas SET titular = COALESCE(titular, ?) WHERE id = ?', (titular, row[0]))
        return row[0]
    cur = conn.execute('INSERT INTO cuentas (plataforma, cuenta, titular, propia) VALUES (?, ?, ?, ?)',
                       (plataforma, cuenta, titular, int(bool(propia))))
    return cur.lastrowid


def insert_foto(conn, cuenta, fecha, origen=None, mep=None, ccl=None, total_ars=None, total_usd=None):
    """Inserta una foto. Si ya hay una para esa cuenta y fecha (ej. el mismo reporte
    llego dos veces), se reemplaza junto con sus tenencias."""
    old = conn.execute('SELECT id FROM fotos WHERE cuenta_id = ? AND fecha = ?', (cuenta, fecha)).fetchone()
    if old:
        conn.execute('DELETE FROM tenencias WHERE foto_id = ?', (old[0],))
        conn.execute('DELETE FROM fotos WHERE id = ?', (old[0],))
    cur = conn.execute(
        'INSERT INTO fotos (cuenta_id, fecha, origen, mep, ccl, total_ars, total_usd) VALUES (?, ?, ?, ?, ?, ?, ?)',
        (cuenta, fecha, origen, mep, ccl, total_ars, total_usd))
    return cur.lastrowid


TENENCIA_COLS = ('moneda', 'tipo_activo', 'instrumento', 'cantidad', 'precio', 'tir', 'valor_ars',
                 'valor_usd', 'pct_cartera', 'costo_usd', 'costo_ars', 'pnl_usd')


def insert_tenencia(conn, foto, **values):
    unknown = set(values) - set(TENENCIA_COLS)
    if unknown:
        raise ValueError(f'columnas desconocidas: {sorted(unknown)}')
    cols = ['foto_id'] + [c for c in TENENCIA_COLS if c in values]
    conn.execute(f'INSERT INTO tenencias ({", ".join(cols)}) VALUES ({", ".join("?" * len(cols))})',
                 [foto] + [values[c] for c in cols[1:]])
