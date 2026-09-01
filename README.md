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
| `SBS/Fichas_Clientes.xlsx` | Para mandar a clientes / usar en reuniones | Una hoja "Ficha - NOMBRE" por cliente. Las hojas de datos que usan las fórmulas están en el mismo archivo pero **ocultas** (no las ves al abrir el archivo, pero siguen ahí para que las fórmulas calculen). |

**Antes de mandarle la Ficha a un cliente puntual**: no mandes `Fichas_Clientes.xlsx`
completo — vería los nombres de los demás clientes en las solapas. Sacá su hoja sola
(clic derecho en la solapa → *Mover o copiar* → tildar *Crear una copia* → *Libro nuevo*).

Ambos archivos son 100% fórmulas (nada hardcodeado): si mañana aparece un reporte nuevo,
alcanza con volver a correr el pipeline y todo se recalcula solo.

## Cómo actualizar

```bash
cd "/Users/Usuario/Library/CloudStorage/OneDrive-Personal/SBS/reportes/_scripts"
python3 run_all.py
```

Esto ya corre solo **todos los lunes a las 16:30** (30 min después de que suele llegar el
mail de la casa de bolsa (remitente configurado en la regla de Mail) con los reportes de cartera). Ver `Automatización`
más abajo. Para forzar una corrida manual (por ejemplo después de cargar un nuevo
`resumen-*.xlsx` de cuenta corriente), simplemente corré el comando de arriba.

Un log de la última corrida automática queda en `_work/run_log.txt`.

## El pipeline, paso a paso

`run_all.py` orquesta todo, en este orden:

```
1. batch_extract.py          PDFs de reportes/*.pdf  ->  _work/all_carteras.json
2. build_dataframes.py       all_carteras.json        ->  _work/df_totals.csv, df_tipo.csv, df_detalle.csv
3. fetch_indicadores.py      APIs publicas            ->  _work/dolar_bna.csv, ipc_indec.csv, sp500.csv, merval.csv
4. batch_cuenta_corriente.py reportes/resumen-*.xlsx  ->  _work/aportes_retiros.csv
5. build_workbook.py         todo lo anterior         ->  Consolidado_Carteras_SBS.xlsx + Fichas_Clientes.xlsx
6. recalc.py (x2)            recalcula formulas de ambos .xlsx con LibreOffice headless
```

Cada script se puede correr suelto (útil para debuggear un paso sin rehacer todo). Los
pasos 1-4 son independientes entre sí; el 5 necesita que ya hayan corrido 1-4 (lee sus
CSVs desde `_work/`).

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
Excel hasta que vos le des F9) ve `None`. `run_all.py` corre el `recalc.py` de la skill
de xlsx (headless, vía LibreOffice) sobre los dos archivos después de construirlos. Si
alguna vez ese script no aparece (se movió la instalación de Claude Code), `run_all.py`
lo avisa por consola y sigue sin recalcular — abrir el archivo una vez en Excel de
verdad también resuelve el problema.

## Automatización

Dos piezas, ninguna necesita contraseñas:

1. **Guardado automático del PDF/Excel al llegar el mail.** Regla de Apple Mail (dada de
   alta a mano por el usuario en Mail → Ajustes → Reglas: *De contiene
   la casa de bolsa (remitente configurado en la regla de Mail) → Ejecutar AppleScript → GuardarCarteraSBS*) que corre
   `GuardarCarteraSBS.applescript` (instalado también como `.scpt` compilado en
   `~/Library/Application Scripts/com.apple.mail/`). Guarda cualquier adjunto `.pdf` del
   mail directo en `reportes/`.
2. **Corrida semanal del pipeline.** LaunchAgent
   `~/Library/LaunchAgents/com.andresgianfelici.sbs-carteras.plist` (label
   `com.andresgianfelici.sbs-carteras`), corre `run_all.py` todos los lunes 16:30.
   Revisar estado: `launchctl list | grep sbs-carteras`. Si el mail empieza a llegar
   en otro horario, editar `StartCalendarInterval` en el `.plist` y volver a cargarlo
   (`launchctl unload` + `launchctl load`).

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

## Pendientes / ideas no implementadas

Ver la respuesta de Claude del 2026-09-01 (revisión de mejores prácticas) para el
detalle, pero en resumen:

- Sin control de versiones (`git`) sobre esta carpeta — recomendado para que el historial
  de cambios sea auto-documentado.
- Sin validación automática post-build (chequeos de cordura: totales que cierran, %
  de cartera sumando ~100, fechas monotónicas, etc.) — hoy esas verificaciones se hicieron
  a mano durante el desarrollo, no quedaron como script repetible.
- El pipeline no es resiliente a que una fuente externa (BNA/INDEC/FRED/Yahoo) cambie de
  formato o esté caída: hoy un fallo ahí corta toda la corrida (incluida la automática de
  los lunes) sin avisar activamente al usuario, solo queda en `_work/run_log.txt`.
- Las Fichas no tienen membrete/firma/contacto del asesor — falta decidir qué mostrar ahí
  (nombre, mail, teléfono) antes de agregarlo.

**Hecho el 2026-09-01** (parte de la revisión de mejores prácticas), ya no pendiente:
frase-resumen en lenguaje llano al principio de cada Ficha ("Tu cartera pasó de USD X a
USD Y..."), disclaimer de rentabilidades pasadas / no-asesoramiento en el pie, "IPC"
spelleado como "IPC (inflación)" en la tabla/gráfico mensual. Bug encontrado y corregido
en el mismo cambio: la fórmula de la frase-resumen referenciaba celdas de `Comparativa`
sin el prefijo `Comparativa!` — como se escribe en la propia hoja de la Ficha, sin
prefijo apunta a una celda vacía de esa misma hoja (devolvía "USD 0" y fechas 1899/1900).
Revisado visualmente con un PDF de prueba antes de darlo por bueno, por eso se agarró
antes de llegar al usuario — pero es la prueba de por qué el punto de "validación
automática post-build" de arriba vale la pena: este tipo de error pasa fácil y un chequeo
tonto (¿alguna celda de una Ficha contiene el string "1899" o "1900"?) lo hubiera
agarrado solo, sin depender de mirar el PDF a ojo cada vez.
