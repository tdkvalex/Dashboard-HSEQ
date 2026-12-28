# Cada lunes — actualización de la Suite QAQC

## Sin terminal — el Centro de Carga

Doble clic en **«Abrir Centro de Carga»** (`.command` en Mac/Linux, `.bat` en Windows).
Se abre una página local: se arrastran ahí los archivos del corte, muestra qué llegó
y qué falta, corre la actualización completa y deja la Suite lista para descargar.

**La carga está bloqueada hasta escribir la contraseña de administrador.** La primera
vez pide definirla, y para eso exige además un código que **solo se imprime en la
ventana negra** — así la elige quien levantó el servidor, no quien pase por el
navegador. De la contraseña se guarda solo su huella cifrada, en un archivo local que
no se versiona: el texto no queda escrito en ninguna parte. Si se olvida, se define
otra con `python3 centro_carga.py --clave`. La sesión dura 8 horas y hay un botón para
cerrarla antes.

Es la misma actualización de siempre —la página no calcula nada, le pasa los archivos
a `actualizar_semana.py` y muestra su salida—, así que los avisos, las trampas y el
orden de los pasos son idénticos. Y como llama al pipeline en vez de reimplementarlo,
cualquier cambio en las reglas lo hereda sin tocarse.

La página **no se envía al cliente**: el entregable sigue siendo
`suite_qaqc/Suite_QAQC.html`, un solo archivo que va por correo tal cual.

## Por terminal — lo mismo, en un comando

```bash
python3 actualizar_semana.py --entrada ~/Descargas/corte_04-01 --corte 2027-01-04 --revisar
```

Carga lo que llegó, arma la suite, corre la auditoría y la verificación, y termina con dos cosas: la
tabla de qué cambió contra la semana anterior y la **lectura del corte**, que dice qué significa
—ritmo, compromisos que no alcanzan, fechas movidas, quién tiene cada cosa— y si algún archivo trae
algo nuevo. Qué hay en cada archivo está en [`MAPA_DE_DATOS.md`](MAPA_DE_DATOS.md). Si los archivos llegan de a uno, se repite con la misma
carpeta: cada vez procesa lo que haya.

El Centro de Carga hace la carga y arma la suite, pero no la revisa: después de usarlo hay que
correr `verificar_suite.py` y `auditoria_datos.py <carpeta>`.

---

## 1 · Qué pedir, a quién

Todo a una misma carpeta. **Los nombres de archivo dan lo mismo**: el script
reconoce cada uno por su contenido, no por cómo se llame.

| Proyecto | A quién | Qué se pide | Cómo se reconoce |
|---|---|---|---|
| **P2416 · Desaladora** | Juan Vergara | `REPORTE_GERENCIAL_*.xlsx` **y** `Listado_Puntos_Punch_Consolidado_*.xlsx` | hojas «REPORTE GERENCIAL» y «LISTADO PUNCH ITEMS» |
| **P2407 · Talabre** | Mauricio Rocha | `STATUS_PROTOCOLIZACIÓN.xlsx` **y/o** `Detalle_de_TerminacionesBesalco.xlsx` — **basta uno** | hoja «STATUS» · hoja «DT» con más de 20 columnas |
| **P2342 · Arqueros** | José Muñoz | `Estatus_Resumen_General_QAQC.xlsx` | hojas «BD Caminatas-CTOP» + «BD Detalles Terminación» |
| **No Conformidades** | — | `Data_NCR*.xlsx` **y** la planilla de NC externas del cliente MASA | hoja «Observaciones» · hoja «Disposición NC-Externas» |
| **Protocolos** | el equipo del dashboard | el `.html` del dashboard actualizado | contiene `PROJECTS` y `NODE_HISTORY` |
| Arqueros · P1 y P2 abiertos | José Muñoz | `Detalles_de_terminación_-_P1.xlsx` | hoja «Punch list»: **solo lo abierto**, más nuevo que el estatus general |

> El libro de punch de Desaladora puede traer dos listados. Se lee la emisión más nueva y el script avisa cuál quedó fuera: conviene mirar ese aviso.

**Desaladora y No Conformidades necesitan SUS DOS archivos.** Con uno solo el
script no procesa ese módulo y lo dice.

**Talabre, en cambio, procesa con uno solo de los dos.** El que no llegue
conserva su bloque del corte anterior y el panel lo declara. Desde el
23-11-2026 el proyecto manda un libro único de PROTOCOLIZACIÓN y su registro de
DT puede no venir: está congelado desde el 02-11 porque el proyecto no ha
cerrado ningún DT, no porque falte el archivo. Ver
[`panel_control_TOP_P1/CLAUDE.md`](panel_control_TOP_P1/CLAUDE.md) §3.1.

**El listado de P1 y P2 abiertos de Arqueros manda en esas dos prioridades.**
*Indicado por el usuario (28-12-2026); antes era solo contraste.* El estatus
general sale días antes: el del 23-12 daba P1 en 100% y el listado del 28-12
traía 46 P1 y 244 P2 de la caminata de término de construcción que el general no
tenía. Se cruzan por número: lo que está en el listado toma su estatus, lo que
el general daba abierto y ya no está se cuenta cerrado. Como el listado no trae
lo cerrado, el total es un piso. **Si una semana llega el general sin el listado,
pedirlo**: el script avisa si por eso se pierden detalles.

**Lo que no llega no se toca.** Si Desaladora no mandó nada, su pestaña conserva
el corte anterior y el resto se actualiza igual. No hay que hacer nada especial.

---

## 2 · Las trampas que ya costaron un corte

**El `Programa_de_Caminatas.xlsm` de Talabre no es fuente.** Trae una hoja «DT»
que parece el registro completo pero es una foto vieja. El script compara la
emisión más nueva de cada candidato contra la que ya está cargada y **se detiene**
si el archivo viene más viejo. Si aparece ese aviso, pedir el archivo correcto.

**Un archivo repetido NO detiene el corte ni se pide de nuevo.** Si el proyecto
no actualizó, el corte se carga igual y ese módulo queda con el mismo avance y
el mismo dato de la semana anterior. Es lo que hay. El panel declara la fecha
del corte y el aviso de repetido queda en pantalla como constancia, pero no hay
que perseguir el archivo. *Criterio del usuario (14-12-2026), a propósito de
Talabre, que mandó el mismo STATUS dos semanas seguidas.*

**El archivo repetido.** Un archivo que llega byte a byte igual al del corte
anterior no rompe nada visible: el módulo recalcula lo mismo y el panel sale
entero, con el dato de la semana pasada y la fecha de hoy. Ha pasado de verdad
—el registro de DT de Talabre, el Estatus de MASA, y una vez un archivo rotulado
«Talabre» que era el libro de MASA—. El script guarda la huella de lo procesado
en `cortes_procesados.json` y **avisa** cuando reconoce un repetido. **No detiene
la corrida**, porque repetido no siempre es un error: el registro de DT de
Talabre está legítimamente congelado y el proyecto lo confirma en su propia hoja
de pendientes. Lo que sí detiene es un archivo más VIEJO que el cargado.

**Reprocesar un corte pasado SIN `--corte` cambia sus cifras.** El atraso se
calcula contra esa fecha, que por defecto es hoy. El 01-12-2026 pasó: se rearmó
el corte del 30-11 sin pasarla y los 275 ítems que Desaladora había
recomprometido justo al 30-11 volvieron a contar como atrasados —de 63 a 338—,
con la portada saltando de 159 a 434. Ahora el script lo **detiene**: si los
archivos son los mismos que ya se procesaron y la fecha es otra, lo dice y
nombra el `--corte` que corresponde.

**La planilla de NC externas no es opcional.** Sin ella Arqueros pierde las 36 NC
que le levanta MASA y aparece con 98,9% de cierre en vez de 78%. También detiene
la corrida.

**El dashboard de Protocolos es el único que no se puede regenerar aquí.** Llega
armado de otro equipo y vive en `suite_qaqc/modulos/protocolos.html`, que **sí se
versiona**, sin su generador de PPT, que aquí no se usa. Aun así, **guarda una copia fuera del repositorio cada vez que
llegue uno nuevo.** Si se pierde, la suite no se puede armar hasta que ese equipo
lo reenvíe — y el generador se detiene en vez de publicar Protocolos en 0 %, que
se lee como «sin avance» y no como «sin dato».

La suite armada (`suite_qaqc/Suite_QAQC.html`) **se versiona desde el 21-12-2026**
aunque se pueda regenerar: es la vía por la que el usuario la descarga cuando la
conversación no lo deja. Va en el mismo commit que el corte.

**La lámina «Dónde poner el esfuerzo» solo propone lo que tiene algo que
hacer.** Antes era una lista fija de cuatro puntos que se imprimía con la cifra
que tocara: el 21-12-2026 Arqueros pedía «recuperar los 0 P1 vencidos» y
«atacar el atraso del área 2000» con 0 abiertos, y Talabre «completar la
caminata 2» con 218/218. Ahora cada acción trae cuánto hay que hacer y con cero
no se imprime, así que la lámina puede salir con cuatro puntos, con dos o con
ninguno —y en ese caso lo dice—. `verificar_suite.py` falla si alguna acción
vuelve a referirse a una cantidad cero **o si propone trabajo de P3 o P4**, que
no se abordan mientras el cliente no formalice su ejecución.

**Los titulares de «LECTURA DEL PERÍODO» también salen de la cifra.** Eran
texto fijo y afirmaban cosas que el corte desmentía: en Arqueros «el cierre de
detalles P1 está prácticamente detenido y crece la deuda vencida» seguía
saliendo con P1 al 100% y 0 vencidos, y «las carpetas TOP siguen sin
aprobaciones» seguía saliendo con 2 aprobadas; en Desaladora «la deuda vencida
es la mitad de lo abierto» con el atraso en 40,8%. Ahora cada lectura elige su
titular con `lectura([...])` entre variantes con condición, y la lámina del
frente 3 de Arqueros habla de la prioridad que de verdad tiene trabajo abierto
—P2 al corte 21-12, no P1—. `verificar_suite.py` falla si alguna lámina vuelve
a calcular una proporción sobre cero («0 de 0 P1 abiertos (0%)»).

**El corte de la portada sale de `corteTexto`, no de `hoy`.** Son cosas distintas: `hoy` es
la fecha contra la que se calculan los atrasos y `corteTexto` la que declara el archivo de
origen. En Desaladora se separan —el REPORTE puede venir de días antes— y `armar_suite.js`
estaba anunciando el 24-08 cuando el reporte declaraba el 18-08. Los cuatro módulos se leen
ahora del mismo campo.

**Si se reprocesa un corte pasado, va `--corte`.** La ventana de «levantados en la
última semana» y los días de atraso se cuentan contra esa fecha; sin el parámetro
se usa el día en que se corre.

```bash
python3 actualizar_semana.py --entrada ~/Descargas/corte_03-08 --corte 2026-08-03
```

Cuando el script se detiene por un aviso no procesó nada: se corrige y se repite.
Si el aviso está entendido y se quiere seguir igual, se agrega `--igual`.

---

## 3 · Cómo circula un archivo, de la carpeta a la suite

Ocho documentos entran; uno sale. Nadie escribe una cifra a mano en ninguna parte.

```
CARPETA DEL CORTE                 SE LEE ASÍ                 PRODUCE            SE INYECTA EN
─────────────────────────────────────────────────────────────────────────────────────────────
REPORTE_GERENCIAL_*.xlsx    ─┐  hojas «REPORTE GERENCIAL»
Listado_Puntos_Punch_*.xlsx ─┴─▶ y «LISTADO PUNCH ITEMS»  ──▶ datos_desaladora  ─┐
                                 columnas por POSICIÓN                           │
STATUS_SUBSISTEMAS_*.xlsx   ─┐  hojas «STATUS» y «DT»                            │
Detalle_de_Terminaciones*   ─┴─▶ columnas por NOMBRE       ──▶ datos_talabre    ─┼─▶ panel_control_TOP_P1/
                                                                                 │      index.html
Estatus_Resumen_General_*   ───▶ «BD Caminatas-CTOP» +                            │   (3 bloques marcados)
                                 «BD Detalles Terminación»──▶ estatus_datos     ─┘        │
                                 columnas por POSICIÓN                                    ▼
                                                                                   node gen_ppt.js
Data_NCR*.xlsx              ─┐  «Observaciones»                                    embebe la PPT
NC externas del cliente     ─┴─▶ «Disposición NC-Externas» ──▶ datos_nc.json ──▶ modulo_nc/index.html
                                                                                          │
dashboard_protocolos.html   ───▶ se copia tal cual ─────────▶ modulos/protocolos.html      │
                                 node gen_ppt_protocolos.js ──▶ informe embebido           │
                                                                                          ▼
                                                            node armar_suite.js ──▶ Suite_QAQC.html
```

**El reconocimiento es por contenido, no por nombre.** `actualizar_semana.py` mira los
nombres de hoja de cada archivo de la carpeta y deduce su rol; solo cuando dos archivos
podrían ser el mismo rol —las dos hojas «DT» de Talabre— baja a mirar encabezados y ancho.
Por eso da igual cómo se llamen los archivos, y por eso un archivo que no encaja se informa
en vez de procesarse mal.

**El orden importa en dos puntos, y el script lo respeta solo:**

1. `gen_ppt.js` va **después** de los scripts de Python de su módulo. Regenera la PPT desde
   los JSON y la embebe en el `index.html`; correrlo antes deja el informe descargable
   desfasado respecto de las pestañas.
2. `armar_suite.js` va **al final de todo**. Empaqueta los `index.html` ya terminados.

**Nada se pisa entre módulos.** Cada script reemplaza solo su bloque marcado del
`index.html`; el resto del archivo no se toca. Los tres proyectos de Cierre QAQC escriben
bloques distintos del mismo archivo, así que corren **en serie**, no en paralelo.

**Lo que no llega, no se toca.** Cada módulo conserva su corte anterior, y por eso los tres
proyectos suelen quedar a fechas distintas: el panel lo declara con el aviso «cortes mixtos».

**Cuánto demora.** Cargar y armar un corte completo son unos **6 segundos**, y revisarlo otros 9. Si alguna vez se dispara, casi siempre es un Excel que llegó con
`styles.xml` inflado: `qaqc_excel.py` los descarta al vuelo y lo explica ahí mismo.

---

## 4 · Antes de enviar

`verificar_suite.py` revisa solo lo que se olvida a mano y **sale con error si
algo falla**:

- las tres PPT: numeración correlativa, logo visible en todas, etiquetas de
  gráfico legibles (≥4,5:1 contra el número blanco), nada fuera de la lámina,
  tapado, montado ni con más texto del que cabe, y porcentajes con coma;
- que cada desglose sume lo que dice su cifra («Faltan 22: 6 + 7 + 3 + 6»);
- que ninguna tabla esconda columnas dentro de su recuadro;
- la suite en 1366, 1920 y 2560 px: los tres módulos montan, se recorren todas
  sus pestañas, no hay desbordes horizontales ni errores de consola;
- que el botón «Descargar Informe» entregue un `.pptx` de verdad;
- que los detalles sumen lo mismo en los proyectos y en el consolidado.

Con `--rapido` corre solo a 1920 px, para una pasada corta.

`auditoria_datos.py` revisa lo otro: que **la misma cifra diga lo mismo en todas
las capas** —Excel, JSON de cada módulo, portada de la suite y texto de las PPT—,
que las partes sumen el total, que la semana informada vaya de lunes a domingo y
que el ritmo no tenga huecos. Pasándole la carpeta del corte agrega el cruce
contra el Excel de origen, que es el único capaz de pillar un error de lectura.
También sale con error si algo falla.

`historico.py` muestra qué cambió contra la semana anterior, módulo por módulo. Los cortes
publicados quedan en `historico/`, unos 20 KB cada uno.

`dibujar_ppt.py` convierte las tres PPT a imágenes en unos 8 segundos. Vale
mirarlas cuando cambia el formato o una cifra crece mucho: el texto del XML no
muestra una lámina mal armada.

Lo que **sí** hay que mirar a ojo:

1. **Los AVISOS de cada script.** Ahí aparecen los valores que no supo clasificar
   y los cruces que dejaron de cuadrar. Si sale uno nuevo, investigar antes de
   enviar: casi siempre es que el archivo de origen cambió.
2. **El corte de la franja superior.** Si los módulos quedaron a fechas distintas
   aparece el aviso «cortes mixtos» con el detalle al pasar el cursor.
3. **Una pasada por las pestañas**, sobre todo si algún proyecto cambió de formato.

---

## 5 · Si algo se rompe

| Síntoma | Causa probable |
|---|---|
| «no vino — se conserva el corte anterior» en un archivo que sí mandaste | el archivo no tiene las hojas esperadas: ábrelo y compara con la tabla de arriba |
| Un script avisa de columnas o valores no reconocidos | el proyecto cambió el formato del Excel. `talabre.py` resuelve columnas por nombre y aguanta; los demás usan posiciones fijas documentadas en `panel_control_TOP_P1/CLAUDE.md` §4 |
| «Falta … — la suite NO se escribió» | falta el HTML de ese módulo (casi siempre `modulos/protocolos.html`). Repónlo; la suite anterior sigue intacta. Armarla incompleta a propósito: `node armar_suite.js --sin-modulo` |
| Un módulo se quedó pegado en un corte viejo | hay una copia en `suite_qaqc/modulos/` que le gana al archivo en vivo. Solo `protocolos.html` debe estar ahí: borra `cierre_qaqc.html` o `no_conformidades.html` si aparecieron |
| La PPT no descarga desde el panel | se corrió `gen_ppt.js` antes que el script de Python. Repetir en orden — `actualizar_semana.py` lo hace solo |

El detalle de cada módulo está en su propio README:
[`panel_control_TOP_P1/`](panel_control_TOP_P1/README.md) ·
[`modulo_nc/`](modulo_nc/README.md) · [`suite_qaqc/`](suite_qaqc/README.md).
Las reglas de homologación entre proyectos —validadas con los jefes de calidad y
que **no se cambian sin avisar**— están en
[`panel_control_TOP_P1/CLAUDE.md`](panel_control_TOP_P1/CLAUDE.md) §3.
