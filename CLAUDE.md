# Dashboard HSEQ — Besalco Montajes

Repositorio de **uso exclusivo para dashboards y paneles de control HSEQ**
(Seguridad y Salud Ocupacional, Medio Ambiente, Calidad/QAQC). Nada que no sea
un tablero HSEQ o lo que lo alimenta entra aquí.

Hoy contiene la **Suite QAQC**, el entregable semanal de calidad. Vino del
repositorio `Inversiones`, donde convivía con un monitor de cartera de acciones
sin ninguna relación; se trajo **con todo su historial**, así que los commits que
explican por qué existe cada regla siguen disponibles con `git log`.

> **Este repositorio es público.** El material trae nombres de cliente, códigos de
> contrato, detalle de no conformidades y costos en UF. Es una decisión tomada a
> conciencia (10-08-2026), no un descuido.

## La actualización semanal

Sin terminal: doble clic en **«Abrir Centro de Carga»** (`.command` / `.bat`) levanta
[`centro_carga.py`](centro_carga.py), una página local donde se arrastran los archivos
del corte, se ve qué llegó y qué falta, y se descarga la Suite ya armada. **La carga
está bloqueada tras la contraseña de administrador**: de ella se guarda solo el hash
en `.centro_carga.json`, que no se versiona. La página
**no calcula nada**: le pasa los archivos a `actualizar_semana.py` y muestra su salida,
así que no existe una segunda implementación de las reglas que pueda divergir. Nunca se
empaqueta dentro del entregable.

Por terminal es lo mismo:

```bash
python3 actualizar_semana.py --entrada <carpeta con los archivos del corte> --corte AAAA-MM-DD --revisar
```

`--revisar` corre al final la auditoría, la verificación y la lectura del corte **a la vez**, y
muestra qué cambió contra el anterior. Todo junto demora unos **20 segundos**. Sale con error si algo falla.

**Un corte completo va SIEMPRE por `actualizar_semana.py`**, incluso si los archivos llegan de
a uno: se le pasa la carpeta con lo que haya y procesa lo que reconozca. Los comandos sueltos
de más abajo son para **reprocesar un módulo**, no para armar el corte. Correr los módulos a
mano es lo que hizo que el 23-11-2026 se publicara la PPT de Protocolos con las cifras de la
semana anterior: el orquestador corre `gen_ppt_protocolos.js` solo, y a mano se olvida. La
auditoría lo pilló, pero costó una vuelta entera.

`actualizar_semana.py` reconoce cada archivo **por su contenido** —los nombres cambian—,
corre los módulos en el orden correcto (los `gen_ppt.js` después de su script de Python,
`gen_ppt_protocolos.js` después de copiar el dashboard, y `armar_suite.js` al final) y
**se detiene** si algún archivo viene más viejo que el ya cargado o si falta la planilla de NC
externas. Lo que no llega no se toca: ese módulo conserva su corte anterior.

Además **avisa —sin detenerse— cuando un archivo llega byte a byte idéntico** al del corte
anterior, comparando contra las huellas que deja en `cortes_procesados.json`. Es el chequeo que
antes había que hacer a mano con `md5sum` todas las semanas.

Talabre es el único que **procesa con uno solo de sus dos archivos**: el que falta conserva su
bloque y el panel declara de qué corte viene. Desde el 23-11-2026 el proyecto manda un libro
único (`STATUS_PROTOCOLIZACIÓN.xlsx`) y su registro de DT puede no venir.

`verificar_suite.py` revisa las tres PPT y la suite en tres anchos antes de enviar.
`dibujar_ppt.py` convierte las PPT a imágenes para mirarlas. `auditoria_datos.py` cruza la misma cifra en todas las capas —Excel, JSON, portada y PPT— y
además **contra el corte anterior**: hay cifras que solo pueden subir, y si una cae a cero no
es el proyecto retrocediendo sino una columna que se dejó de leer. Eso pasó sin que nadie lo
viera: la tarjeta verde de Desaladora venía en 25, 28, 29 y se publicó en **0** los cortes del
18-08, 25-08 y 01-09 porque al REPORTE le insertaron una columna. **Los cuatro lectores
resuelven sus columnas por el nombre del encabezado**, no por posición, y se detienen si falta
una esencial.

Los ocho documentos que entran, cómo se leen y en qué orden se inyectan están dibujados en
[`CADA_LUNES.md`](CADA_LUNES.md) §3.

### Peso y velocidad: lo que hay que respetar

*Pedido por el usuario (28-12-2026): un sistema más liviano, limpio y rápido.* La suite bajó de 14
a **3,3 MB** y la revisión completa de más de un minuto a 15 segundos. Se mantiene así:

- **Todo Excel se abre con [`qaqc_excel.py`](qaqc_excel.py)**, también en la auditoría: descarta los
  estilos con nombre (el REPORTE_GERENCIAL arrastra 52.000, 11 de sus 12 MB). Abrir uno con
  `load_workbook` directo cuesta hasta 10 segundos por archivo.
- **Toda PPT se entrega con [`entrega_ppt.js`](entrega_ppt.js)**. pptxgenjs guarda sin comprimir y
  repite el logo en cada lámina: la de Cierre QAQC pesaba 3,0 MB y ahora 190 KB, con las mismas láminas.
- **Los datos entran al HTML con [`qaqc_html.py`](qaqc_html.py)**, sin sangría. El `datos_*.json`
  suelto sí la lleva, porque es el que se lee y se compara.
- **`gen_ppt_protocolos.js` aligera el dashboard de Protocolos** al embeber el informe: quita su
  generador de PPT y sus fotos, que nadie puede abrir porque el botón está reemplazado. No toca nada
  más; el lector de Excel de «Cargar Archivo» sigue. Si el dashboard cambia y no encuentra
  exactamente lo que busca, lo deja entero y avisa.
- **Los mismos datos dan los mismos bytes** en las PPT y el historial: rehacer un corte no los ensucia en git.
- **Los logos viven una sola vez**, en `logos/`; pptxgenjs, una sola vez, en la raíz, y
  `actualizar_semana.py` lo instala solo si falta.
- `verificar_suite.py` avisa si la suite vuelve a pasar de 5 MB.

### Leer el corte, no solo cargarlo

*Pedido por el usuario (28-12-2026): analizar mejor los archivos, saber dónde buscar y entender la
data.* [`lectura.py`](lectura.py) corre con `--revisar` y responde cinco preguntas contra la semana
anterior: qué cambió en la forma del archivo, qué se movió ítem a ítem, a qué ritmo y si alcanza,
qué se contradice entre fuentes y quién tiene la pelota. **No toca ninguna cifra publicada.**

- **Se lee antes de informar el corte.** El resumen al usuario parte por lo que cambia el
  significado de una cifra, no por la cifra.
- **Una baja del atraso no es avance** hasta ver cuántos se cerraron y a cuántos les movieron la fecha.
- **Un hallazgo se prueba antes de decirlo.** El 28-12 parecía una contradicción que 77 P1 siguieran
  abiertos en carpetas aprobadas; 62 eran excepciones acordadas con el cliente.
- **Las entradas se miden cruzando cortes**, no por fecha de detección, que las subestima.
- **«Listo para revisión» no basta para decir que lo tiene el cliente.** En el log de MASA manda la
  última vuelta de revisión: campo `turno` de `datos_nc.json`.
- Qué trae cada hoja y qué parte se usa está en [`MAPA_DE_DATOS.md`](MAPA_DE_DATOS.md). Si `lectura.py`
  avisa que cambió algo que el panel no usa, se mira, se decide y se actualiza el mapa.

### Las semanas anteriores

[`historico/`](historico) guarda un archivo por corte con los datos de los tres módulos y la portada,
unos 20 KB cada uno, desde el 27-07-2026. Lo escribe `actualizar_semana.py` al armar la suite.
`python3 historico.py` compara el último corte con el anterior, `python3 historico.py 2026-12-21`
cualquier otro. **Para comparar semanas se usa esto, no `git show`**: con varios commits por lunes,
git comparaba el corte consigo mismo a medio armar. El punch ítem a ítem de los dos últimos cortes
va aparte, en `panel_control_TOP_P1/punch_historial.json.gz`.

Todo el procedimiento del lunes está en [`CADA_LUNES.md`](CADA_LUNES.md): qué pedir, a quién,
las trampas conocidas y qué mirar antes de enviar. Los comandos sueltos de cada módulo, que
siguen sirviendo para reprocesar uno solo, están más abajo.

**La suite refleja SIEMPRE cuántas carpetas están terminadas**, por proyecto y
consolidado, en «Detalle por proyecto». Terminada es la carpeta **aprobada** por el
cliente en Desaladora y Arqueros, y la que está **al 100% de avance (PEC)** en Talabre,
que no usa estados de aprobación: es la única cifra de carpeta comparable entre los
tres. `auditoria_datos.py` comprueba que esté y que sume. *Pedido del usuario
(01-12-2026): antes Talabre solo publicaba el tramo «sobre 95%», que dice cuántas están
cerca y no cuántas están listas.*

**Y SIEMPRE junto a ellas, cuántas faltan por cerrar** —universo menos terminadas—, en
todas partes donde aparezca una cifra de carpeta: la portada, las tarjetas de KPI y los
subtítulos de los tres proyectos, la vista comparada, la tabla cifra a cifra y las PPT.
«126 de 218» obliga a restar de cabeza para saber qué queda. La tabla comparada lleva
además un bloque **Carpetas de entrega** con universo, terminadas, % y las que faltan,
porque antes no decía nada de carpetas. *Pedido del usuario (21-12-2026).*

Al corte 21-12-2026: **201 terminadas de 449, faltan 248** —Desaladora 73 (faltan 22),
Talabre 126 (faltan 92), Arqueros 2 (faltan 134)—.

## 0 · `suite_qaqc/` — Suite QAQC (consola ejecutiva)

Reúne los dashboards de calidad en un solo archivo con portada que cruza **proyectos ×
módulos**: Protocolos, Cierre QAQC y No Conformidades. Los tres cubren los mismos tres
proyectos: Desaladora (P2416), Talabre (P2407) y Arqueros/MASA (P2342).

Ver [`suite_qaqc/README.md`](suite_qaqc/README.md). Punto de entrada:

```bash
cd suite_qaqc
cp <dashboard_protocolos_del_corte>.html modulos/protocolos.html   # el único que se copia
node armar_suite.js
```

**El informe de Protocolos se genera aquí, igual que los otros dos.** El dashboard llega de
otro equipo, pero su PPT la arma `suite_qaqc/gen_ppt_protocolos.js` sobre la copia del corte y
la deja embebida en el módulo. Antes el módulo traía su propio modal y generaba la PPT **en el
navegador** al apretar el botón: salía con otro formato y —lo importante— **lo que descargaba
el usuario no era lo que `verificar_suite.py` revisa**, porque no existía hasta ese clic. Ahora
los tres botones entregan de un clic un archivo ya verificado. Corre después de copiar el
dashboard y antes de `armar_suite.js`; `actualizar_semana.py` ya lo encadena.

**Cierre QAQC y No Conformidades NO se copian a `modulos/`.** El generador los toma en vivo
de `panel_control_TOP_P1/index.html` y `modulo_nc/index.html`. Si alguien deja una copia en
`modulos/`, esa copia **gana** y el módulo queda congelado en ese corte para siempre, sin que
nada avise. Protocolos sí se copia: llega de otro equipo y no se genera aquí.

**El dashboard de Protocolos SÍ se versiona** (`suite_qaqc/modulos/protocolos.html`).
Es el único insumo que no se puede regenerar desde aquí —llega armado del equipo de
Protocolos— y por eso es el único que se guarda: si se pierde, no hay corte.

Cada módulo va aislado en su propio iframe, así que se integran **sin reescribir ninguno**.
Detalle crítico: los módulos se empaquetan con un centinela en lugar de `</script`; escaparlos
como `<\/script>` **rompe Protocolos**, que ya trae esa secuencia propia. Está explicado en el
README.

## 1 · `modulo_nc/` — Control de No Conformidades

Módulo de la suite. **Dos** Excel de origen: el registro principal (`Data_NCR.xlsx`, hoja
«Observaciones») y la planilla de NC que el cliente MASA levanta en Arqueros.
Ver [`modulo_nc/README.md`](modulo_nc/README.md).

```bash
cd modulo_nc
python3 no_conformidades.py --data <Data_NCR.xlsx> --externas <Data_NCR*externas.xlsx>
node gen_ppt.js        # SIEMPRE al final: regenera la PPT y la embebe en el panel
```

El panel abre con **«Levantados en la última semana»** (cuántos, de qué disciplina, internos o
externos, y el detalle uno a uno). La ventana es la **semana calendario de lunes a domingo que
ya cerró** al corte —con `--hoy` el lunes 03-08 informa lunes 27-07 → domingo 02-08—, no los
últimos 7 días corridos. `--hoy` por defecto es el día en que se corre: si se reprocesa un
corte pasado hay que pasarlo, o se informa la semana equivocada.

**Son DOS archivos.** El registro principal trae, para Arqueros, solo lo que emite Besalco;
las NC que **el cliente MASA le levanta** vienen en su propia planilla (`--externas`, hoja
«Disposición NC-Externas»). Sin ella Arqueros se ve con 1 abierta y 98,9% de cierre en vez de
36 y 78%. El script avisa si no se pasa. Desde el corte 10-08-2026 esa planilla llega como
`Log_Control_NC_MASA_*.xlsm`, un libro con varias hojas; se sigue leyendo la misma.
**Sus columnas se resuelven por el encabezado de la fila 4, nunca por posición:** el cliente
las mueve —al 21-09-2026 insertó «Disciplina» y «Área» y corrió dos lugares todo lo demás, con
lo que las 43 cerradas se leyeron como abiertas—. Desde ese corte el log **sí trae disciplina**
y las 79 del cliente dejaron de ser «Sin especialidad».
*La numeración de MASA tiene huecos (al 10-08 faltan 13 números entre el 1 y el 84): **no son
registros perdidos**. La hoja «Data Externas» del mismo libro lista los mismos 71 con
numeración correlativa, así que los huecos son de la numeración del cliente.*

**Qué archivo alimenta a cada proyecto:** Talabre y Desaladora salen **solo** del
`Data_NCR` —ahí vienen sus internas, las del cliente y las de subcontrato—. Arqueros usa
`Data_NCR` **más** el log de MASA: del primero salen sus internas y las de subcontrato, y del
segundo **las del cliente, que el `Data_NCR` no trae**.

**En Arqueros, las NC del cliente se cuentan SOLO desde el log de MASA.** El registro
principal también trae alguna marcada «Externa Cliente», pero es una copia que se llena
aparte y llega a contradecir al log: al corte 10-08, `Calidad - 0063` figuraba **Cerrada**
en el registro y **«Listo para revisión»** en el log, siendo la misma NC. Manda el log, que
es el documento que se revisa con el cliente. La constante es
`PROYECTO_CLIENTE_SOLO_DEL_LOG` en `no_conformidades.py`; el script declara cuántas descartó
y el JSON las guarda en `control.clienteSoloDelLog`. *Pedido por el usuario (10-08-2026).*

**El atraso se mide contra el plazo de respuesta, no contra una fecha comprometida.** Hay
**10 días para responder una NC desde que se emite**; del día 11 en adelante corre atraso
(`PLAZO_RESPUESTA` en `no_conformidades.py`). Se cuenta sobre la fecha de emisión porque
**ninguna de las dos fuentes trae una fecha comprometida de cierre**: las columnas de fecha del
Excel solo se llenan al cerrar. Al corte, 50 de las 53 abiertas están fuera de plazo.
**Las opciones de mejora no entran al módulo** (`TIPOS_EXCLUIDOS`): son propuestas, no hallazgos
que corregir. El panel declara cuántas quedaron fuera.
*No volver a dar el atraso por «no calculable»: eso fue un error de criterio ya corregido.*

## 2 · `panel_control_TOP_P1/` — Control de Cierre QAQC

Entregable semanal de Besalco Montajes: panel HTML + PPT ejecutiva del cierre QAQC de tres
proyectos: **P2416 · Desaladora**, **P2407 · Talabre** y **P2342 · Arqueros** —código, nombre
y cliente exactamente como los escribe el módulo de Protocolos, que es la referencia de
identidad de toda la suite.

**Es el trabajo activo.** Antes de tocar nada ahí, leer
[`panel_control_TOP_P1/CLAUDE.md`](panel_control_TOP_P1/CLAUDE.md): tiene qué archivos pedir
cada semana, los comandos, las reglas de homologación entre proyectos (validadas por el
usuario, no cambiarlas sin avisar) y las trampas ya descubiertas en los archivos de origen.

Resumen de un vistazo:

```bash
cd panel_control_TOP_P1
python3 desaladora.py  --reporte <REPORTE_GERENCIAL_*> --punch <Listado_Puntos_Punch_*>
python3 talabre.py     --status  <STATUS_SUBSISTEMAS_TALABRE>  --dt <Detalle_de_TerminacionesBesalco>
python3 actualizar.py  <Estatus_Resumen_General_QAQC.xlsx>   # Arqueros (cliente MASA)
node gen_ppt.js        # SIEMPRE al final: regenera la PPT y la embebe en el panel
```

## 3 · Protocolos — dashboard corporativo

El tercer módulo de la suite. **No es un HTML que llega hecho**: se genera desde las matrices
de cada proyecto, con la pestaña de KPI, y en Talabre además con los CSV de Goformz. El
procedimiento completo está en el skill `hseq-dashboard-besalco`.

| Proyecto | Matriz · pestaña | Goformz |
|---|---|---|
| P2416 · Desaladora | `KPI` | no |
| P2407 · Talabre | `KPI` | **sí** — 7 grupos de CSV |
| P2342 · Arqueros | **`KPI-BSMT` y solo esa** | no |

**Arqueros: la pestaña es `KPI-BSMT`, nunca `KPI-MASA`.** El skill dice «probar ambas»; eso
**no aplica aquí**. `KPI-BSMT` es el conteo de Besalco y `KPI-MASA` el del cliente: miden cosas
distintas, y caer a la segunda cuando falta la primera publicaría la cifra equivocada sin que
nada avise. Si `KPI-BSMT` no está, hay que **detenerse y pedir la matriz correcta**, no buscar
un reemplazo. *Pedido por el usuario (10-08-2026).*

**Talabre: los `rv` se restan una sola vez.** `AP_neto = AP_bruto − rv`, con `rv` contado desde
los CSV de Goformz (campo «Comentarios VP» = Sí). El KPI usa el `AP` ya neto y el universo
suma `rv` aparte. Restarlo dos veces fue un error real y está documentado en el skill.

---

## Entorno

- **Chromium para Playwright:** no fijar la ruta. `verificar_suite.py` **busca el binario por
  su nombre** bajo `PLAYWRIGHT_BROWSERS_PATH` (`chromium()`), porque el contenedor la movió dos
  veces: cambió la versión —de `chromium-1194` a `chromium-1243`— y la carpeta —de
  `chrome-linux` a `chrome-linux64`—. Cada vez, con la ruta escrita a mano, el verificador
  caía con el cartel de «playwright install» en lugar de revisar nada.
- **Tras reciclarse el contenedor:** `python3` es el 3.11 pero el `pip` del sistema instala
  para el 3.13, así que las dependencias hay que poner con `python3 -m pip install openpyxl
  python-pptx playwright` y, si `python-pptx` falla al importar `PIL._imaging`, además
  `python3 -m pip install --force-reinstall Pillow`.
- **Las PPT se pueden dibujar:** `python3 dibujar_ppt.py` las convierte a imágenes con LibreOffice
  Impress y arma hojas de contacto. `verificar_suite.py` calcula además, sin dibujar, si algo se
  sale de la lámina, queda tapado, se monta o lleva punto decimal. *Antes se decía que aquí no se
  podía renderizar y por eso nadie veía las láminas: el logo azul sobre fondo azul, una tabla de
  costo con dos meses fuera y otra detrás de un panel salieron así durante meses (24-12-2026).*
