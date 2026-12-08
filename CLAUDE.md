# Reglas del proyecto

Este repositorio tiene **dos apps independientes**. Casi todo el trabajo reciente es en **`prestamos_m3k/`** (M3K Préstamos, préstamos personales). La app de informes de la raíz (`app.py`, `pages/`, `tema.py`, etc.) no se toca salvo que el usuario lo pida.

## Cómo trabajar con el usuario
- Habla en **español**, corto y claro. Es ingeniero, no programador: explica qué cambió y qué verá, sin jerga.
- Le importa mucho lo **visual**: web en horizontal (poco scroll), celular aparte. Las mejoras de celular deben aplicarse **solo en celular** (`@media (max-width: 640px)`); la web mantiene su diseño.
- Antes de decir que algo "ya se ve bien", míralo de verdad (captura en el navegador). Varias rondas se perdieron por no poder ver la pantalla.
- Las reglas de negocio **no se cambian** sin que él lo pida (ver `prestamos_m3k/README.md`, sección "Reglas de negocio", y `calculos.py`).

## Ejecutar y probar
```bash
cd prestamos_m3k
pip install -r requirements.txt
PRESTAMOS_SIN_CLAVE=1 streamlit run app.py     # solo en local, nunca en la nube
python -m pytest -q prestamos_m3k              # desde la raíz del repo; deben pasar los 64 tests
```
- En la app: **Configuración → Datos de ejemplo** carga una cartera ficticia para recorrer todas las pantallas.
- Las pruebas simulan `streamlit` si no está instalado (ver `tests/test_cobro_seleccion.py`: define `st.dialog` y `streamlit.components.v1` falsos). Si una vista nueva importa algo más de Streamlit al cargar, añádelo ahí.

## Estructura de `prestamos_m3k/`
- `app.py`: acceso con clave, menú (`st.navigation`), barra inferior del celular, barra lateral.
- `vistas/`: una pantalla por archivo (`inicio`, `cobros`, `prestamos`, `clientes`, `recibos`, `caja`, `resumen`, `cuentas_por_cobrar`, `configuracion`…).
- `calculos.py` (reglas y cronogramas), `operaciones.py` (altas, cobros, anulaciones), `datos.py` + `drive_json.py` (datos y respaldo en Google Drive), `compartir.py` (WhatsApp), `recibo_imagen.py`, `graficos.py`, `contabilidad.py`.
- `estilos.py`: **todo el CSS** y ayudantes de interfaz.

## Reglas para `estilos.py` (CSS)
- El CSS es un f-string: las llaves literales van **dobles** `{{ }}`. Al añadir un bloque, ponlo antes del cierre `</style>\n"""` y comprueba que las llaves cuadren.
- Paleta **B · Azul medianoche** (fondos azulados, lima `#B8F53A` para botones, violeta `#7C6CF0` en la barra del hero). Se aplica con `_recolorear` sobre el CSS base y es **fija** (`aplicar()` ignora `session_state`/`?paleta=`): el selector de paletas se quitó de la web y del menú «Más» del celular; no volver a ofrecerlo. Para un color nuevo, usa los tonos ya existentes (fondos `#0C1322`/`#111A2E`, bordes `#1F2B47`).
- Contenedores con clave (`st.container(key="tarj_x")`) generan la clase `st-key-tarj_x`: úsalos para estilar tarjetas. Los bordes nativos `border=True` no se pueden cambiar bien.
- Las animaciones son cortas (≤ 300 ms), con curva `cubic-bezier(.23,1,.32,1)`, respetan `prefers-reduced-motion`, y el hover va dentro de `@media (hover:hover)`. Los efectos de luz que siguen al puntero usan JS en `app.py` (`_LUZ_JS`) y variables `--mx/--my/--gx/--gy`.
- La base del tema de Streamlit en `prestamos_m3k/.streamlit/config.toml` es **clara** y el oscuro se logra con CSS. Por eso lo que se dibuja **fuera de `.stApp`** (ventanas `st.dialog`, menús emergentes) no hereda los colores: hay reglas propias para `[data-testid="stDialog"]`. Idea pendiente: pasar la base del tema a oscuro (afecta toda la app; probar aparte).
- Las ventanas flotantes (`st.dialog`) se usan en **Nuevo cliente**, **Ver recibo** (`recibos.ventana(id)`) y **Registrar cobro** (`cobros.ventana(prestamo_id)`, se abre con «Cobrar» desde Cobranza y Próximos cobros de Inicio; ya no existe la página «Registrar cobro» ni en el menú ni en la barra del celular). Como el cuadro vive fuera de `.stApp`, su CSS va con prefijo `[data-testid="stDialog"]` (bloque «Ventana Registrar cobro» al final de `estilos.py`). Un `st.dialog` no puede abrir otro: tras cobrar se cierra y Inicio muestra el aviso con «Ver recibo». Nuevo préstamo sigue como página; pasarlo a ventana grande es una idea pendiente.
- El indicador deslizante de la barra inferior del celular usa `background-position` y `--i` según la página activa; confirmar que se ve en el celular.
- Los iconos son emojis (`USAR_ICONOS_LINEA = False`): los de línea se veían planos.

## Resultados (tablero)
- **El tablero es ahora la pantalla de Inicio**: `inicio.py` dibuja una sola banda (título + billetes + capital total + figura del hombre; clase `m3k-hero una`), luego el bloque «Por cobrar» (`st-key-por_cobrar`: hoy a la izquierda con Cobrar/WhatsApp y, a la derecha, solo los días con cobros, cada cliente con su botón Cobrar para cobrar por adelantado) y al final `resumen.tablero(db, hoy)`. «Resultados» ya no está en el menú ni en «Más». `vistas/resumen.py` es solo el tablero (sin desplegables debajo; el «Cierre del mes» vive en Configuración): filtros por modalidad y mes, 6 cifras en una fila (`st-key-tablero_kpis`) y 4 gráficos en `.m3k-panelera` (grid que pasa de 4 a 2 a 1 columna según el ancho). Las cifras salen de `calculos.tablero()` y `meses_con_movimiento()` (con prueba en `tests/test_calculos.py`).
- Flujo (capital invertido, recuperado, cobros, ganancias) depende del mes elegido; morosidad y lo que te deben son del estado de hoy. Ganancia proyectada = interés de las cuotas que vencen en el periodo.
- **Gráficos interactivos del tablero** (`graficos_vivos.py`; distribución en una pantalla: calendario grande a la izquierda y dos columnas de gráficos a la derecha, claves `tab_cal`, `tab_rank`): área «Ganancia acumulada», dona «Efectivo, Yape y Plin» y barras «Prestado y cobrado» (con curva de cobrado acumulado) son documentos HTML con Chart.js (CDN jsdelivr) dibujados con `components.html` dentro de `st.columns` (botones, tooltips con monto, animación al abrir; si no hay internet muestran un aviso). Sin paneles repetidos: Ganancia proyectada y Morosidad ya no son tarjetas ni panel; lo proyectado va en el anillo de «Ganancia real» y lo vencido en la etiqueta de «Te deben». Las tarjetas con `anillo` (ver `estilos.kpis`) se animan con CSS y las cifras «S/ …» cuentan hacia arriba con `_CONTEO_JS` en `app.py`. Chart.js no se puede probar en el entorno de Claude (sin red): confirmar el aspecto en la app publicada.

- Los botones de guardar tienen estados animados (resorte, círculo con spinner, check verde) con `_BOTON_JS` en `app.py` y el marcador invisible `.m3k-ok` que escribe `estilos.mensaje_pendiente()`.

- El tablero ahora incluye: flechas ▲▼ vs mes anterior en las cifras, curva de ganancia acumulada, cobros esperados + caja proyectada, ranking de clientes con semáforo, morosidad, medios de pago (Efectivo/Yape/Plin), calendario del mes y descarga en PDF (`tablero_pdf.py`, reportlab). Los cálculos están en `calculos.py` (`cobros_esperados`, `ranking_clientes`, `cumplimiento`, `alertas`, `calendario_mes`, `serie_ganancia`) y los gráficos en `graficos.py`.

## Git y despliegue
- Flujo: rama nueva → commit → push → Pull Request → **squash merge** a `main`. Si hay conflicto: `git rebase origin/main`.
- La app se publica en Streamlit Community Cloud (`m3k-prestamos.streamlit.app`). Tras fusionar, tarda **1–5 minutos** en actualizarse; el usuario debe recargar con Ctrl+Shift+R (en el celular, cerrar y abrir la app instalada).
- Hay una página puente en GitHub Pages para la app instalada (PWA) y el flujo `.github/workflows/mantener_activa.yml` que la visita cada 6 horas.

## Seguridad
- **Nunca** subir `secrets.toml`, claves, la cuenta de servicio de Google ni datos reales de clientes/préstamos. Solo existe `secrets.toml.example`.
- No escribir contraseñas en la interfaz ni en el código. La clave de acceso (`app_password`) vive en los secretos de Streamlit.

## Pendientes conocidos
- Nuevo préstamo en ventana grande (probar bien los campos dependientes).
- Asistente de 3 pasos para Nuevo préstamo solo en celular (Streamlit no detecta el tamaño de pantalla; habría que ofrecer un interruptor "Modo celular").
- Ver constancias de pago guardadas en Drive ("Ver constancia"), revisar Resultados/Configuración en celular, clave de acceso más fuerte, campo "Cliente desde".
