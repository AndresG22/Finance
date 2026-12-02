# Pipeline de carteras SBS

Convierte los reportes semanales de cartera (PDF de SBS) y los movimientos de cuenta
corriente (Excel de QuickTrade) en dos libros de Excel: uno de seguimiento general y uno
de fichas por cliente. Corre solo (automatizado), pero está pensado para que un humano
pueda entender y tocar cada paso sin arqueología.

Última actualización de este documento: 2026-09-01.

## Qué produce

| Archivo | Para quién | Contenido |
|---|---|---|
| `SBS/Consolidado_Carteras_SBS.xlsx` | Vos (uso interno) | Resumen, Informe Mensual, Evolución USD, Composición Cartera, Comparativa vs. indicadores, Aportes y Retiros, más las hojas de datos crudos (Detalle Histórico / Tipo Activo / Instrumentos, Indicadores, Fuentes). |
| `SBS/Entregas/<fecha>/` | Para mandar a clientes | Un informe por cliente (solo su ficha, en valores) y `_Control_entregas.xlsx` (etapa 5). |
| `SBS/Propuestas_Carteras.xlsx` | Vos (uso interno) | Perfil inferido, alertas por cartera y rendimiento de todas las cuentas (etapa 4). |
| `SBS/Fichas_Clientes.xlsx` | Para mandar a clientes / usar en reuniones | Una hoja "Ficha - NOMBRE" por cliente. Las hojas de datos que usan las fórmulas están en el mismo archivo pero **ocultas** (no las ves al abrir el archivo, pero siguen ahí para que las fórmulas calculen). |

**Para mandarle la Ficha a un cliente** usá su archivo de `SBS/Entregas/` (etapa 5), no
`Fichas_Clientes.xlsx` completo: ahí vería los nombres de los demás clientes en las solapas.

Ambos archivos son 100% fórmulas (nada hardcodeado): si mañana aparece un reporte nuevo,
alcanza con volver a correr el pipeline y todo se recalcula solo.

## Configuración (rutas)

Todas las rutas salen de `config.py`. Con los scripts dentro de `SBS/reportes/_scripts` (la
estructura de siempre) no hay que configurar nada. Si el repo vive en otro lado, copiá
`config.example.json` como `config.local.json` (no se sube a git) y completá `reportes_dir`
y, si hace falta, `output_dir`. También se puede pisar cualquier valor con una variable de
entorno `SBS_<CLAVE>` (ej. `SBS_REPORTES_DIR`). `python3 config.py` muestra las rutas que
quedaron resueltas.

Los comitentes a excluir van en `excluded_comitentes.txt` (uno por línea, fuera de git).

## Base de datos y cuentas propias (etapa 2)

Después de armar los Excel de SBS, `run_all.py` corre dos pasos más (no bloqueantes):

- `load_db.py` arma `_work/carteras.db` (SQLite) con todo junto: los reportes de SBS, la
  cuenta corriente, los indicadores y las cuentas de otras plataformas. Se reconstruye
  entera en cada corrida. Tablas: `cuentas`, `fotos`, `tenencias`, `flujos`, `indicadores`
  y la vista `ultima_foto` (esquema en `db.py`).
- `panel_propio.py` genera `SBS/Panel_Patrimonio_Propio.xlsx` con las cuentas propias en
  USD: resumen por cuenta, el mismo activo sumado entre plataformas, tenencias con costo y
  resultado cuando la plataforma los da, y evolución.

**Cuentas fuera de SBS (Binance, Fiwind, ...).** Se cargan como CSV en
`reportes/otras_cuentas/`, uno por plataforma y fecha (ej. `binance_2026-11-30.csv`), con una
fila por activo:

| Columna | Obligatoria | Ejemplo |
|---|---|---|
| `fecha_corte` | sí | `2026-11-30` |
| `plataforma` | sí | `Binance` |
| `cuenta` | sí | `Spot` |
| `activo` | sí | `BTC` |
| `cantidad` | sí | `0.0052` |
| `valor_usd` | sí | `307.43` |
| `tipo`, `moneda`, `precio_usd`, `costo_unitario_usd`, `costo_total_usd`, `costo_total_ars`, `pnl_usd`, `titular`, `propia` | no | |

Cada CSV nuevo dispara la actualización automática igual que un PDF. Estos archivos tienen
saldos personales: viven en OneDrive, nunca en el repo.

**Tu cuenta de SBS en el panel.** Agregá tu número de comitente en `config.local.json`:
`"comitentes_propios": ["..."]`. Sin eso, el panel muestra solo las otras plataformas.

## Rendimiento (etapa 3)

`rendimiento.py` corre después de `load_db.py` y deja `_work/rendimiento.csv`, que
`build_workbook.py` vuelca en la hoja **Rendimiento** del Consolidado (al lado de
Comparativa). Por cliente, desde su primer reporte, **en USD y en pesos**:

- **Simple ajustado**: el mismo criterio de siempre (valor final menos aportes netos, sobre el inicial).
- **TWR** (Dietz modificado encadenado): el rendimiento de la gestión, sin el efecto de cuándo entra o sale plata.
- **XIRR**: la tasa anual del cliente, que sí depende de cuándo aportó.
- **Volatilidad anual**, **caída máxima** y **rendimiento/riesgo**.
- **Indicadores en el mismo período**: dólar BNA, IPC, Merval en USD oficial y S&P 500.
- **En pesos** (columnas ARS): simple ajustado, TWR y XIRR medidos con el total en pesos de
  cada reporte, el TWR en pesos descontada la inflación (**real vs IPC**), y como referencia
  la suba del dólar MEP y el Merval en pesos. Los aportes en USD se pasan a pesos con el MEP
  del reporte. La diferencia entre el TWR en USD y en pesos es, básicamente, lo que subió el MEP.

Estos números se calculan en Python (no son fórmulas): el TWR encadena tramos y el XIRR
necesita una búsqueda numérica. Con menos de un año de datos, los valores anualizados
quedan en blanco. Si el paso falla, el Consolidado se arma igual, sin esa hoja.

## Propuestas por cartera (etapa 4)

`propuestas.py` corre al final y arma `SBS/Propuestas_Carteras.xlsx` (uso interno), con
todas las cuentas de la base: clientes de SBS y cuentas propias.

- **Perfil inferido**: no hay perfiles cargados, así que sale de la composición actual
  (renta variable + cripto: menos de 15% conservador, hasta 40% moderado, más agresivo).
- **Alertas** con prioridad alta, media o baja: liquidez alta, concentración, poca
  cobertura en dólares, rendimiento real negativo (TWR en pesos contra IPC),
  rendimiento por debajo de Merval USD y S&P 500, caída fuerte para el perfil,
  bonos que vencen en los próximos 60 días, cuentas sin reportes recientes y cuentas casi vacías.
- Si las métricas de rendimiento de una cuenta son extremas (casi siempre porque falta su
  cuenta corriente), se marcan "a revisar" y no se usan para las demás alertas.

Hojas: Resumen, Propuestas, Rendimiento (incluye el rendimiento en pesos y real),
Composición y Notas. Los umbrales están al principio de `propuestas.py`. Son alertas
para revisar con cada cliente, no órdenes de compra o venta.

## Informes por cliente (etapa 5)

Al final de cada corrida, después de recalcular, `entregas.py` arma
`SBS/Entregas/<fecha del último reporte>/` con:

- **Un archivo por cliente** (`Informe de cartera - NOMBRE - fecha.xlsx`) con una sola hoja.
  Tiene el mismo formato y los mismos gráficos que su ficha, pero solo con valores: no
  arrastra las hojas ocultas con datos de los demás clientes. Antes de guardar, el script
  revisa que no aparezca el nombre de otro cliente; si aparece, no genera ninguno.
- **`_Control_entregas.xlsx`**: la lista de archivos con el estado de la cuenta corriente
  de cada cliente (falta, desactualizada o al día). Sirve para saber a quién pedirle el
  resumen de QuickTrade.

Las cuentas propias no se exportan. **No se envía nada**: revisá cada archivo y mandalo vos.

Las fichas ahora también traen un bloque **Rendimiento y riesgo**, con TWR y XIRR en USD
y en pesos, el rendimiento real, volatilidad, caída máxima y los indicadores del período. No aparece cuando las métricas
dan valores extremos, que casi siempre se deben a que falta la cuenta corriente.

## Rendimiento por activo

`rendimiento_activos.py` corre después de `rendimiento.py` y deja `_work/rendimiento_activos.csv`.
Con eso se arma la hoja **Rendimiento por activo**: en el Consolidado para cada cliente y en
el panel propio para tus cuentas. Muestra cuál subió y cuál no.

- **Var. precio** en USD y en pesos: el precio por unidad (valor / cantidad), encadenado entre
  reportes seguidos en que el activo estaba en la cartera. Así, comprar o vender no cuenta como suba.
- **Último mes**: solo los últimos 30 días. **Resultado** (USD y pesos): lo que ganó o perdió por precio.
- Los activos que ya no están quedan en gris con lo que rindieron mientras estuvieron, hasta el último
  reporte en que aparecen. Lo que se movió entre ese reporte y la venta no se ve.
- Los splits y los cambios de ratio (por ejemplo de CEDEARs) se detectan y no aparecen como saltos.
- Binance y Fiwind tienen una sola foto, así que su rendimiento es contra el costo, cuando la plataforma lo informa.
- Los cupones y amortizaciones bajan el precio de los bonos: la renta cobrada no se suma acá.

## Tests

```bash
pip install -r requirements-dev.txt
python3 -m pytest -q
```

Los tests usan solo documentos **sintéticos** generados en `tests/sample_docs.py` (PDF de
cartera con el mismo layout que SBS, en formato AR y US, rotado y sin rotar, y un export de
cuenta corriente). Nunca agregar un PDF o xlsx real de un cliente al repo. GitHub Actions
corre la suite en cada PR con Python 3.10 y 3.13.

## Cómo actualizar

```bash
cd <carpeta de los scripts>
python3 run_all.py
```

Esto ya corre solo: **apenas aparecen reportes nuevos en `reportes/`** (los guarda la regla
de Mail, o los dejás vos a mano) se actualizan los dos Excel, y te llega una notificación
"Carteras SBS actualizadas". Ver `Automatización` más abajo. Para forzar una corrida manual
(por ejemplo después de cargar un nuevo `resumen-*.xlsx` de cuenta corriente) corré el
comando de arriba, o `python3 auto_update.py --force` para que pase por el mismo camino
que la automática.

Log de las corridas automáticas: `~/Library/Logs/sbs-carteras/auto_update.log`.

## El pipeline, paso a paso

`run_all.py` orquesta todo, en este orden:

```
1. batch_extract.py          PDFs de reportes/*.pdf  ->  _work/all_carteras.json
2. build_dataframes.py       all_carteras.json        ->  _work/df_totals.csv, df_tipo.csv, df_detalle.csv
3. fetch_indicadores.py      APIs publicas            ->  _work/dolar_bna.csv, ipc_indec.csv, sp500.csv, merval.csv
4. batch_cuenta_corriente.py reportes/resumen-*.xlsx  ->  _work/aportes_retiros.csv
5. build_workbook.py         todo lo anterior         ->  Consolidado_Carteras_SBS.xlsx + Fichas_Clientes.xlsx
6. recalc.py (x2)            recalcula formulas de ambos .xlsx con LibreOffice headless
7. validate_workbook.py      chequeos de cordura sobre los dos .xlsx ya recalculados
```

Cada script se puede correr suelto (útil para debuggear un paso sin rehacer todo). Los
pasos 1-4 son independientes entre sí; el 5 necesita que ya hayan corrido 1-4 (lee sus
CSVs desde `_work/`).

**Resiliencia (agregado 2026-09-01)**: de los pasos 1-5, solo `fetch_indicadores.py` está
marcado como "no obligatorio" en `run_all.py` — si el BNA/INDEC/FRED/Yahoo cambian de
formato o están caídos, ese paso puede fallar sin cortar el resto de la corrida (cada una
de sus 4 fuentes también es independiente entre sí: si falla una, las otras 3 se
actualizan igual, y la que falló simplemente deja el CSV de la semana anterior sin tocar,
en vez de romper todo). Los pasos 1, 2, 4 y 5 sí son obligatorios — si fallan, no hay nada
usable para armar, así que `run_all.py` corta ahí. Cualquier falla (obligatoria o no) y
cualquier problema que encuentre `validate_workbook.py` disparan una notificación nativa
de macOS además de quedar en `~/Library/Logs/sbs-carteras/auto_update.log` — para que un
fallo en la corrida automática no pase desapercibido.

### 1. `parse_carteras.py` + `batch_extract.py` — reportes de cartera (PDF)

Los PDF de SBS no tienen tablas nativas (son texto posicionado). `parse_carteras.py`
reconstruye las filas agrupando palabras por coordenada Y, y les asigna columna según su
coordenada X. Cosas no obvias que resuelve:

- **Rotación de página**: algunos PDF viejos (2025) vienen rotados 90° — el texto crudo
  de PyMuPDF sale con X/Y invertidos si no se corrige con la matriz de rotación de la
  página.
- **Dos formatos de número distintos** en el mismo corpus: los reportes nuevos usan
  formato argentino (`1.234,56`), algunos viejos (2025) usan formato US (`1,234.56`).
  Se detecta automáticamente por archivo buscando un número con 4+ decimales (un
  separador de miles real siempre tiene 3 dígitos, nunca 4+, así que si hay 4+ el
  separador tiene que ser el decimal).
- **Negativos en formato contable**: el signo `-` aparece como un carácter suelto,
  separado del número por un espacio grande (ej. columna VN de una posición en pesos
  negativa). Se buscan estos guiones sueltos y se pegan al número que les sigue.
- `batch_extract.py` resuelve la fecha real de cada reporte (prioriza la fecha propia
  del PDF sobre la que sugiere el nombre del archivo) y excluye los comitentes en
  `EXCLUDED_COMITENTES` (cuentas que llegaron por error, confirmado con el usuario
  2026-08-24: la lista vive en `excluded_comitentes.txt`, fuera del repo).

**Ojo con esto si agregás un PDF nuevo y algo no cierra**: el número de comitente que
figura en el *contenido* del PDF a veces no coincide con el que sugiere el *nombre* del
archivo (visto 2026-08-21 en un `Cartera_<comitente>_*.pdf` cuyo contenido era de otro
comitente). El pipeline usa siempre el comitente del contenido, nunca el del nombre.

### 2. `build_dataframes.py`

Solo reordena el JSON de `batch_extract.py` en 3 tablas planas (pandas). Sin lógica de
negocio.

### 3. `fetch_indicadores.py` — dólar oficial, inflación, Merval, S&P 500

Descarga las 4 series comparables. Fuentes y por qué se eligió cada una, documentadas
también dentro del Excel (hoja **Fuentes**):

| Serie | Fuente | Tipo | Notas |
|---|---|---|---|
| Dólar oficial (Billetes-Venta) | bna.com.ar, buscador de cotizaciones histórico | Primaria | Necesita un `__RequestVerificationToken` fresco por request — ver `fetch_dolar_bna()`. |
| IPC Nacional | `indec.gob.ar/ftp/cuadros/economia/serie_ipc_divisiones.csv`, filtrado a `Region=="Nacional"` | Primaria | Mensual, base dic-2016=100. |
| S&P 500 | FRED (Fed de St. Louis), serie `SP500` | Primaria (redistribución oficial) | Se llama por `curl` en vez de `requests`: la librería `requests`/urllib3 se cuelga contra la protección anti-bot de Akamai de FRED, aunque `curl` anda perfecto. No investigado más a fondo, simplemente se evita. |
| S&P Merval | Yahoo Finance, ticker `^MERV` | **Espejo verificado, NO primaria** | BYMA (el administrador real del índice) no ofrece descarga histórica gratis, solo un widget de TradingView. Se verificó 2026-08-24 que el valor en vivo de Yahoo coincide exactamente con el de `open.bymadata.com.ar` antes de aceptarlo como fuente. |

Si alguna de estas 4 fuentes cambia de formato o URL, este es el script que hay que
tocar — cada función (`fetch_dolar_bna`, `fetch_ipc_indec`, `fetch_sp500`, `fetch_merval`)
es independiente.

### 4. `parse_cuenta_corriente.py` + `batch_cuenta_corriente.py` — aportes y retiros

Lee los `resumen-*.xlsx` que el usuario exporta a mano desde QuickTrade
(`operar.quicktrade.com.ar` — **nunca pedirle ni usar la contraseña de ese sitio**, ver
nota de seguridad más abajo) y clasifica cada movimiento de la "cuenta corriente":

- `Recibo de Cobro` → **aporte** | `Comprobante de Pago` → **retiro** — estos dos son los
  que importan para separar "vino plata nueva" de "rindió la inversión".
- `Renta` / `Amortización` / `Final maturity` → ingresos de la cartera (cupones, pagos de
  capital de bonos) — no son aporte ni retiro, pero se muestran aparte porque son
  informativos.
- `Boleto` (compra/venta, cauciones `APCOL*`/`APTOM*`), `Bloqueo`/`Desbloqueo Monetario`,
  `Liquidación de Suscripción/Rescate` → mecánica interna de FCI y cauciones, no
  representan entrada/salida de dinero del cliente. Se guardan en el CSV crudo pero no se
  muestran en el Excel.
- Solo cuentan los movimientos con `disponibilidad == "Disponible"` — la sección "No
  Disponible" del mismo archivo espeja los mismos montos como bloqueos temporales que
  siempre cierran en cero; contarlos dos veces duplicaría todo.

El nombre del cliente se cruza automáticamente con `_work/all_carteras.json` (por
comitente), así que no hace falta decirle a qué cliente pertenece cada archivo.

### 5. `build_workbook.py` — arma los dos .xlsx

El script más largo (~980 líneas). Todo en fórmulas de Excel (`SUMIFS`, `INDEX/MATCH`,
`LOOKUP`), nunca un valor final calculado en Python y pegado como constante — así, si el
usuario edita algo a mano en las hojas de Detalle, todo lo demás recalcula solo.

Orden de construcción (cada sección depende de que existan las columnas/hojas de las
anteriores — no reordenar sin revisar):

1. Detalle Histórico / Detalle Tipo Activo / Detalle Instrumentos — datos crudos, sin fórmulas (son el "input").
2. Evolución USD, Informe Mensual — pivots simples sobre el Detalle.
3. Composición Cartera, Resumen — snapshots por cliente.
4. Indicadores + Fuentes — series de `fetch_indicadores.py`, documentadas.
5. Comparativa — cruza cada cliente contra los indicadores (ver metodología abajo).
6. Aportes y Retiros — sobre `aportes_retiros.csv`.
7. Ficha por cliente (una función `build_factsheet(cliente)`, llamada en loop sobre
   `clients`) — arma un resumen de una página usando fórmulas que apuntan a las hojas
   anteriores.
8. Guarda `Fichas_Clientes.xlsx` (con las hojas de las secciones 1-6 ocultas) y recién
   ahí las borra del objeto en memoria para guardar `Consolidado_Carteras_SBS.xlsx` limpio.

**Metodología: rendimiento "ajustado" por aportes/retiros.** El usuario eligió
explícitamente el método simple (2026-08-24) por sobre TWR/Dietz Modificado o TIR/XIRR,
priorizando que se pueda auditar celda por celda:

```
Cartera Ajustada(fecha) = Cartera(fecha) − Σ aportes/retiros netos desde el primer reporte del cliente hasta esa fecha
```

No pondera cada flujo por cuánto tiempo estuvo invertido (a diferencia de Dietz
Modificado). Los aportes/retiros en pesos se convierten a USD con el Dólar BNA del día
exacto de cada movimiento (no un tipo de cambio promedio).

**Dos bugs ya resueltos, para no repetirlos si se toca este archivo:**

- *No truncar un string si otra fórmula hace match exacto contra él.* La lista de
  "Principales tenencias" originalmente recortaba el nombre del instrumento a 60
  caracteres para que se vea prolijo — pero esa misma celda truncada era también la
  clave de búsqueda de un `SUMIFS` contra 'Detalle Instrumentos' (sin truncar). Un
  nombre largo rompía el match silenciosamente y mostraba 0. Se sacó el truncado; el
  ancho de columna alcanza para que Excel lo recorte solo, visualmente, sin tocar el
  dato real.
- *Un gráfico por cliente en una hoja con TODOS los clientes apilados (como
  Comparativa) tiene que referenciar solo el rango de filas de ESE cliente, nunca la
  fila de encabezado compartida.* Usar `titles_from_data=True` sobre un rango que va
  desde el encabezado hasta la última fila de un cliente de mitad de la lista arrastra
  también las filas de todos los clientes anteriores. Se resuelve fijando
  `first_row_of_client`/`last_row_of_client` por cliente (ambos diccionarios ya
  calculados en la sección de Comparativa) y poniendo el título de cada serie a mano
  con `SeriesLabel`, en vez de `titles_from_data`.

### 6. Recalculo con LibreOffice

`openpyxl` escribe las fórmulas como texto pero **no las calcula** — si no se recalcula,
cualquier programa que lea "el valor" de una celda (pandas, `data_only=True`, o el propio
Excel hasta que vos le des F9) ve `None`. `run_all.py` corre el `recalc.py` (copia propia en `vendor/xlsx_recalc/`, originalmente de la skill
de xlsx) (headless, vía LibreOffice) sobre los dos archivos después de construirlos. Si
alguna vez ese script no aparece (se movió la instalación de Claude Code), `run_all.py`
lo avisa por consola y sigue sin recalcular — abrir el archivo una vez en Excel de
verdad también resuelve el problema.

## Automatización

Dos piezas, ninguna necesita contraseñas:

1. **Guardado automático del PDF/Excel al llegar el mail.** Regla de Apple Mail (dada de
   alta a mano por el usuario en Mail → Ajustes → Reglas: *De contiene
   la casa de bolsa (remitente configurado en la regla de Mail) → Ejecutar AppleScript → GuardarCarteraSBS*) que corre
   el AppleScript `GuardarCarteraSBS` (plantilla `GuardarCarteraSBS.applescript.template`,
   compilada con `python3 install_launchagent.py --mail-rule` en
   `~/Library/Application Scripts/com.apple.mail/`). Guarda **todo** adjunto `.pdf` del
   mail en `reportes/` — incluidos los que no son reportes de cartera (p. ej. un
   "Certificado de Retención"); el pipeline los ignora (ver `batch_extract.py`).
2. **Actualización automática de los Excel al aparecer archivos nuevos** (rediseñada
   2026-10-21; ver el historial de abajo de por qué). LaunchAgent
   `~/Library/LaunchAgents/com.andresgianfelici.sbs-carteras.plist` (label
   `com.andresgianfelici.sbs-carteras`; se genera desde `launchagent.plist.template` con
   `python3 install_launchagent.py`, que completa las rutas de `config.py` y lo recarga) que
   lanza `auto_update.py` por dos vías: `WatchPaths` sobre `reportes/` (apenas cambia su
   contenido) y `StartInterval` de 30 min + `RunAtLoad` como red de seguridad.
   `auto_update.py` calcula una huella (nombre+tamaño de todos los `*.pdf` y
   `resumen-*.xlsx`) y la compara con la de la última corrida exitosa
   (`_work/auto_update_state.json`); si no cambió, sale en milisegundos. Si cambió,
   espera a que termine de llegar el lote (el archivo más nuevo tiene que tener ≥90 s —
   el mail trae ~11 PDF y no tiene sentido arrancar con 3), corre `run_all.py` **una**
   vez, y vuelve a mirar por si llegaron más durante la corrida. Un candado evita dos
   corridas simultáneas. Si el pipeline falla avisa y no reintenta la misma huella por 6 h
   (evita una notificación cada 30 min). Al terminar bien manda una notificación
   "Carteras SBS actualizadas" — a propósito: la ausencia de ese aviso después de un mail
   es la señal de que algo no anduvo.

   - Log: `~/Library/Logs/sbs-carteras/auto_update.log` (y `launchd.log` al lado).
   - Estado: `launchctl print gui/$(id -u)/com.andresgianfelici.sbs-carteras`, o
     `python3 auto_update.py --status`. Forzar una corrida: `python3 auto_update.py --force`.

**Historial de por qué se rediseñó (no repetir estos errores):** la primera versión corría
`run_all.py` solo los lunes 16:30 y **falló en silencio 7 semanas** (31/08 → 21/10, los
Excel quedaron clavados en el 1/9 mientras los PDFs seguían llegando). Causas:
- launchd no puede abrir un archivo de log que viva dentro de la carpeta de OneDrive
  (`~/Library/CloudStorage/...`): el job moría al arrancar con `last exit code = 78
  (EX_CONFIG)` y un log vacío — antes de que Python corriera una sola línea, así que
  ni siquiera los avisos del propio pipeline podían dispararse. Ojo: Python *sí* puede
  leer/escribir en OneDrive desde launchd (se probó); el problema es solo el
  `StandardOutPath`/`StandardErrorPath`. Por eso el log va a `~/Library/Logs/`.
- Un horario fijo es frágil (el mail no siempre llega a la misma hora): ahora se dispara
  por el evento de "llegó algo", no por el reloj.
- `notify()` armaba el AppleScript con `repr()` de Python (comillas simples; AppleScript
  solo entiende dobles) y tragaba el error: **las notificaciones nunca se mostraron**.
  Ahora `notify.py` pasa el texto por argumentos (`argv`) a `osascript`.
- El pipeline asumía que todo `.pdf` de `reportes/` era una cartera; un "Certificado de
  Retención" que llegó por mail lo tiró abajo (`comitente = None`). Ahora lo ignora, y un
  archivo que *sí parece* reporte (por el nombre) pero no se puede leer se reporta como
  aviso (sin cortar la actualización del resto).
- `recalc.py` se buscaba en el caché interno de Claude (ruta con IDs de sesión): ahora hay
  una copia propia en `vendor/xlsx_recalc/` (el caché queda solo de respaldo).

Los `resumen-*.xlsx` de cuenta corriente (QuickTrade) siguen siendo manuales — el
usuario los exporta él mismo desde el sitio y los deja en `reportes/`. No hay forma
segura de automatizar esa parte sin guardar una contraseña en algún lado, así que no se
automatizó (ver nota de seguridad).

## Nota de seguridad: nunca credenciales

El 24/08/2026 el usuario pegó usuario y contraseña de `operar.quicktrade.com.ar` en el
chat pidiendo que se usaran para automatizar la descarga. Se rechazó — usar credenciales
de terceros (incluso las propias del usuario, incluso con autorización explícita) es una
regla dura, no una preferencia. Si en algún momento se retoma la idea de automatizar la
descarga de cuenta corriente, la única vía aceptable es que el usuario arme su propia
automatización del lado del sitio (API oficial si existe, un export programado, etc.),
nunca que un asistente inicie sesión por él.

## Estado de datos (al 2026-09-01)

- 12 comitentes en seguimiento regular (ver hoja Resumen para la lista y cifras
  actuales — no las copies acá, quedan viejas).
- 5 de esos 12 tienen datos de cuenta corriente cargados. Los otros 7
  muestran "rendimiento ajustado" = "rendimiento sin ajustar" (0 de flujo neto) hasta que
  el usuario exporte su `resumen-*.xlsx`.
- 4 comitentes fueron identificados como reportes llegados por error y están excluidos
  del todo el pipeline: ver `EXCLUDED_COMITENTES` en `batch_extract.py`.

## Hecho el 2026-09-01 (revisión de mejores prácticas)

El usuario pidió los 4 puntos que surgieron de esta revisión — los 4 ya están:

1. **Control de versiones**: `git init` en esta carpeta (`_scripts/`), con `.gitignore`
   para `_work/`/`__pycache__/`. Primer commit con todo el estado del pipeline. De acá en
   adelante, cada cambio relevante va como su propio commit con mensaje explicando el
   porqué — es la documentación de cambios más confiable que hay, más que este mismo
   README (que hay que acordarse de actualizar a mano).
2. **`validate_workbook.py`**: corre después del recalculo, sobre los `.xlsx` ya
   recalculados. Chequea: fechas 1899/1900 sospechosas (texto o celda con formato de
   fecha en 0 — ver el bug de abajo), errores de fórmula (`#REF!` etc., redundante con
   `recalc.py` pero gratis), composición de cartera sumando ~100%, fechas no
   monotónicas o duplicadas por cliente en Detalle Histórico, Total ARS que no cierra
   con Posición Pesos + Posición USD, y Total USD actual negativo en Resumen. Ahora es
   el paso 7 del pipeline (ver arriba); si encuentra algo, no revierte nada, solo avisa.
3. **Resiliencia + notificaciones**: ver la sección de arriba. `fetch_indicadores.py` ya
   no corta todo el pipeline si una fuente falla, y cualquier falla (obligatoria o no)
   disparan una notificación nativa de macOS, no solo texto en un log.
4. **Frase-resumen en lenguaje llano**, disclaimer de rentabilidades pasadas / no-
   asesoramiento, "IPC" spelleado como "IPC (inflación)", y firma
   "Preparado por Andrés Gianfelici — andresgianfelici@gmail.com" al pie de cada Ficha.

**Bug encontrado y corregido en el mismo cambio** (buen ejemplo de por qué el punto 2
vale la pena): la fórmula de la frase-resumen referenciaba celdas de `Comparativa` sin
el prefijo `Comparativa!` — al escribirse en la propia hoja de la Ficha, sin prefijo
apunta a una celda vacía de esa misma hoja, y devolvía "USD 0" y fechas 1899/1900 en vez
de un error visible. Se agarró revisando un PDF de prueba a ojo antes de darlo por
bueno — que es exactamente el tipo de chequeo que `validate_workbook.py` ahora hace
solo, sin depender de mirar cada Ficha a mano cada semana.
