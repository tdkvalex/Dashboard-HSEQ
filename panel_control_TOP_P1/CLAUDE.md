# Control de Cierre QAQC — runbook

Panel HTML + PPT ejecutiva del cierre QAQC de **tres proyectos** de Besalco Montajes.
Entregable semanal. Este archivo es la memoria operativa: qué archivos pedir, cómo
procesarlos y qué **no** volver a romper.

---

## 1 · Archivos que hay que pedir cada semana

| Proyecto | Archivos | Hojas que se leen |
|---|---|---|
| **Desaladora** | `REPORTE_GERENCIAL_AAAAMMDD.xlsx` **+** `Listado_Puntos_Punch_Consolidado_AAAA_MM_DD.xlsx` | `REPORTE GERENCIAL`, `Resumen  general` · `LISTADO PUNCH ITEMS` |
| **Talabre** | `STATUS_PROTOCOLIZACIÓN.xlsx` (antes `STATUS_SUBSISTEMAS_TALABRE`) **y/o** `Detalle_de_TerminacionesBesalco.xlsx` — basta uno, ver §3.1 | `STATUS` (y `Resumen`/`DT` como contraste) · `DT` |
| **Arqueros** (cliente MASA) | `Estatus_Resumen_General_QAQC.xlsx` | `BD Caminatas-CTOP`, `BD Detalles Terminación` |

**Desaladora emite sus dos archivos en días distintos, y eso es normal: el REPORTE GERENCIAL
sale los MARTES y el estatus de punch list los LUNES.** El corte bueno es el reporte de ese
martes actualizado con el punch del lunes siguiente, así que el punch siempre va unos días por
delante y los conteos de punch de los dos archivos no coinciden. **No es una incongruencia que
haya que resolver**: el panel usa el punch list —la fuente ítem a ítem y la más reciente—,
declara **las dos fechas** (`meta.corteTexto` y `meta.cortePunchTexto`) y lo explica en la nota
de fuentes. *Aclarado por el usuario (21-09-2026).*

Talabre cambió de archivos en el corte 03-08-2026 (antes: `TalabreSTATUS_PEC.xlsx` +
`TalabreCuadro_DT.xlsx`). El `Detalle_de_TerminacionesBesalco.xlsx` es el **registro completo**
del proyecto (2.024 DT, no solo los 480 pendientes) y cuadra exacto con la hoja STATUS, cosa
que el archivo anterior no lograba. `talabre.py` resuelve las columnas **por nombre de
encabezado** y detecta solo la fila donde empieza, así que soporta los dos formatos.
**OJO con `Programa_de_Caminatas.xlsm`**: trae una hoja «DT» pero es una foto vieja
(emisión hasta 19-06); no usarla como fuente.

**La identidad del proyecto sale del módulo de Protocolos**, que es la referencia de toda la
suite: mismo orden, mismo código, mismo nombre y mismo cliente, escritos igual.

| Código | Nombre | Cliente |
|---|---|---|
| `P2416` | Desaladora | ANTOFAGASTA MINERALS |
| `P2407` | Talabre | CODELCO |
| `P2342` | Arqueros | MASA |

La pestaña se rotula **`P2416 · Desaladora`** con el cliente debajo, y la versaleta se deja
solo en la pestaña corporativa, que no es un proyecto. En gráficos y encabezados de tabla va
el nombre solo, que es lo que cabe: para eso está el helper `etiq()`.
El id interno y el Excel de Arqueros siguen llamándose MASA; lo que cambia es cómo se muestra.

Desaladora y Talabre **necesitan sus dos archivos**: uno trae subsistemas/caminatas/carpetas
y el otro el detalle ítem a ítem. Con uno solo el proyecto queda incompleto.

Si falta un proyecto entero, no pasa nada: su pestaña queda deshabilitada y la PPT sale sin
sus láminas. El resumen corporativo se recalcula con los que haya.

---

## 2 · Comandos

**Lo normal es no correr esto a mano.** Desde la raíz del repositorio,
`python3 actualizar_semana.py --entrada <carpeta>` reconoce los archivos por su contenido,
corre los tres proyectos y la PPT en orden, y se detiene si algo viene viejo. Ver
[`CADA_LUNES.md`](../CADA_LUNES.md). Lo de abajo sirve para reprocesar un proyecto solo:

```bash
python3 desaladora.py --reporte /ruta/REPORTE_GERENCIAL_*.xlsx \
                      --punch   /ruta/Listado_Puntos_Punch_Consolidado_*.xlsx
python3 talabre.py    --status  /ruta/STATUS_PROTOCOLIZACION.xlsx \
                      --dt      /ruta/Detalle_de_TerminacionesBesalco.xlsx
python3 actualizar.py /ruta/Estatus_Resumen_General_QAQC.xlsx   # Arqueros
node gen_ppt.js        # SIEMPRE al final
```

`desaladora.py` y `talabre.py` aceptan `--hoy AAAA-MM-DD` para fijar la fecha con la que se
calculan los atrasos. **Usar la fecha del corte**, no la del día en que se corre, si se está
reprocesando una semana pasada.

`gen_ppt.js` va al final porque: regenera la PPT con los tres JSON, la **embebe** en
`index.html` (botón «Descargar Informe») y embebe los logos. Correrlo antes de actualizar un
proyecto deja el informe descargable desfasado respecto de las pestañas.

Los tres proyectos escriben **bloques distintos del mismo `index.html`**, así que corren en
serie: paralelizarlos haría que se pisaran. Los Excel se abren desde `qaqc_excel.py` (raíz del
repositorio), que descarta los estilos con nombre y lee en modo `read_only` — ninguna lectura
usa `max_row`, `.cell()` ni celdas combinadas, por eso es seguro. Si un módulo se copia suelto
a otra parte, cae solo a la apertura normal de openpyxl y sigue funcionando, más lento.

Cada script imprime un resumen y una sección **⚠ AVISOS**. Leerlos siempre: ahí aparecen los
valores nuevos que no reconoce y los cruces que dejaron de cuadrar.

---

## 3 · Reglas de homologación — NO cambiar sin avisar al usuario

Costaron trabajo establecerlas y el usuario las validó. Están explicadas en el panel
(desplegable «Cómo se homologaron los tres proyectos») y en el README.

- **Arqueros: `AREAS` es una lista fija (`2000/3000/4000/8000`) y lo que cae fuera no aparece en
  el desglose por área.** Al corte 28-09-2026 llegan **49 detalles sin área, 29 de ellos P1
  abiertos**: entran en los totales —que es lo correcto— pero la tabla por área suma 590
  mientras la tarjeta dice 619. **La hoja Resumen del cliente los omite igual**, así que el
  hueco se ve idéntico en las dos fuentes y por eso es fácil de no notar: sus cuatro áreas
  cuadran exacto con las mías y solo el total discrepa. `actualizar.py` lo declara en un aviso y
  en `fueraDeArea`, y `auditoria_datos.py` comprueba que áreas + fuera de área = total.
- **Arqueros: mientras el estatus no diga `Cerrado`, el detalle está ABIERTO.** `Trabajo
  requerido`, `Iniciado`, `Trabajo no aceptado`, `Listo para revisión` y `Listo para cerrar`
  son todos abiertos. Antes los dos últimos formaban un tercer grupo «en trámite» y el panel
  mostraba **menos abiertos que el propio Excel del cliente** —área 2000: 3 contra los 5 que
  declara su hoja Resumen—. Con la regla corregida los P1 abiertos cuadran área por área con
  MASA: 5 · 586 · 49 · 0 = **663**. Los que esperan revisión del cliente se siguen informando
  como **subconjunto** de los abiertos (`esperandoCliente`), porque esa pelota no es nuestra,
  pero no salen del conteo. *Regla del usuario (21-09-2026).*
- **Desaladora: «En revisión» no es un estado único — se declara de dónde viene.** El reporte
  marca `En Rev. AMSA` tanto a la carpeta que corrige un rechazo como a la que **ya tenía una
  revisión aprobada** y entró una nueva. Leído plano, un reingreso se ve como una aprobación
  perdida: al corte 23-11-2026 tres carpetas pasaron de `Aprobada` a `En revisión` y el
  comentario del propio certificado decía «Rev 0 Aprobada CC. Se ingresa Rev 1». **El estatus
  publicado sigue siendo el del documento** —es lo que ve el cliente— y la procedencia va como
  subcondición, igual que «con respuesta del cliente» en Arqueros: de las 12 en revisión, 4
  vienen de una revisión aprobada y 8 corrigen un rechazo. Se lee del comentario del
  certificado, que viene con forma estable («Rev X Aprobada|Rechazada. Se ingresa Rev Y»), y se
  mira lo que está **antes** de «se ingresa». Esa columna es **opcional**: si no llega, se avisa
  y se sigue. `auditoria_datos.py` comprueba que los tres cubos sumen las que están en revisión.
  *Criterio del usuario (23-11-2026).*
- **Talabre: se publica la recepción del listado de llaves**, un hito de subsistema que sale
  de la columna «Recepción Listado Llaves» de la hoja STATUS. El libro la trae como booleano.
  Va en su propio bloque `llaves` —global, porcentaje y por área—, no dentro de `carpetas`,
  porque no es un atributo de la carpeta. **Es opcional**: si el libro deja de traer la
  columna, el módulo publica `llaves: null` y el panel omite el hito, en vez de publicar
  ceros que se leerían como un retroceso. `auditoria_datos.py` comprueba que sume por área y
  que su universo sea el de subsistemas. *Pedido del usuario (21-12-2026): ese día el
  proyecto completó los 108 que faltaban —las ocho áreas de planta— y ninguna cifra publicada
  lo mostraba, porque el módulo no leía esa columna.*
- **Talabre: el tramo «≥95%» del avance PEC se publica ESTRICTO, no redondeado.** La hoja
  `Resumen` del proyecto declara 197 carpetas sobre 95% y el panel publica 163. No es un
  descuadre: **el proyecto redondea hacia arriba** —un 94,6% entra a su tramo— y nosotros
  usamos el valor estricto para no adelantar avance. Se guardan las dos cifras y el control de
  cruce las muestra juntas, de modo que la diferencia quede explicada en vez de parecer un
  error. Sus tramos 96/97/98/99/100% calzan uno a uno con los nuestros, lo que confirma el
  redondeo. *Ojo con `round()` de Python: redondea 94,5 a 94 —al par más cercano— y dejaba 3
  subsistemas fuera; el umbral correcto es `p >= 0.945`.*
- **Arqueros: el aviso de data incompleta se retiró el 23-11-2026.** Del 16-11 al 23-11 el
  panel declaró «DATA no completamente registrada por directrices internas del proyecto…»
  porque el proyecto no registraba todo. El usuario informó que ya se regularizó. El mecanismo
  queda: `AVISO_DATOS` en `actualizar.py` se activa escribiendo el texto y se apaga dejándolo
  vacío, sin tocar el HTML.
- **Arqueros: una carpeta TOP está ENTREGADA desde que está en manos del cliente**, es decir
  con estatus `En Revisión`, `Observada`, `Rechazada` o `Aprobada`. Dentro de las entregadas se
  distingue la subcondición **«con respuesta del cliente»** —`Observada`, `Rechazada`,
  `Aprobada`— de las que siguen en revisión sin pronunciamiento. Al corte 21-09: 37 entregadas,
  de ellas 20 con respuesta y 17 sin pronunciamiento. `En proceso` **no** es entregada: es la
  carpeta cuyo armado empezó y que todavía no se envía. *Criterio del usuario (21-09-2026).*
- **Arqueros, caminata `Reprogramar` = «Por programar».** La caminata tenía fecha y hay que
  volver a agendarla, así que está pendiente de programación. Apareció en el corte 21-09-2026
  en 3 subsistemas y, sin homologar, quedaba fuera de los tres tramos: la tarjeta decía 133 de
  136 y esos tres no figuraban en ninguna parte. `actualizar.py` avisa ahora si los tramos no
  suman el universo, con el estatus culpable por su nombre, y `auditoria_datos.py` lo comprueba.
- **Caminatas: se identifican por NÚMERO, nunca por el porcentaje que representan.**
  El «80%» de Arqueros no es el «80%» de otro proyecto. Arqueros: «80%» = Caminata 1, «100%» = Caminata 2.
- **Caminata vigente** = la que cada proyecto declara como su indicador:
  Arqueros → Caminata 2 · Talabre → Caminata 2 · **Desaladora → depende del tipo de subsistema**
  (Operables por la 2, Facility por la 1, según declara su hoja «Resumen general»).
- **Desaladora: los «Componente» NO son subsistemas del universo.** Son entregas parciales de
  un subsistema que ya está contado (`0587-ESL-201 Comp 1` cuelga de `0587-ESL-201`), así que
  sumarlos duplica alcance. El universo son Operables + Facility = **95**, igual que declara
  la hoja «Resumen general» del propio archivo. Los componentes se informan aparte, con su
  estado, en el bloque `componentes` del JSON y en «Control de calidad del dato».
  *Lo pidió Juan Vergara, jefe de calidad del proyecto (30-07-2026), y el usuario lo aprobó.*
  La constante es `FUERA_DEL_UNIVERSO` en `desaladora.py`.
- **Desaladora: el corte lo manda el REPORTE, los atrasos los manda el punch list.**
  Los dos archivos no vienen a la misma fecha: el REPORTE declara el corte oficial del
  proyecto (`meta.corte`) y el punch list suele ser posterior, porque se exporta el día que se
  arma el informe. El estado de cada ítem —cerrado o abierto— sale del punch, que es el más
  reciente, así que **el atraso se mide contra la fecha del punch** (`meta.hoy`, se pasa con
  `--hoy`), no contra la del reporte. La PPT lo dice en el pie: «Corte 11-08-2026 · Atrasos al
  17-08-2026». *Pedido por el usuario (17-08-2026).*
  Al corte 17-08 el ajuste no movió ninguna cifra —ningún abierto vencía en esos 6 días—,
  pero en una semana con vencimientos sí cambia los atrasados.
- **Detalles de terminación = punch list = DT.** Mismo concepto, se suman.
- **El % de cierre de detalles se mide sobre P1+P2, no sobre todas las prioridades.**
  Los P3 y P4 no se abordan mientras el cliente no formalice su ejecución, así que
  incluirlos mide algo que nadie gestiona. El detalle por prioridad sigue completo en la
  pestaña de cada proyecto. *Pedido por Mauricio Rocha (31-07-2026), aprobado por el usuario.*
  La constante es `PRIO_GESTION` en `index.html` y se replica en `gen_ppt.js` y en `armar_suite.js`:
  desde el 24-12-2026 el titular de la portada también es P1+P2 (antes sumaba todas las prioridades).
- **Arqueros: P1 y P2 salen del listado de abiertos** cuando llega (`--pendientes`), que es más nuevo
  que el estatus general; carpetas, caminatas y P3 siguen saliendo del general. `meta.corte` es la
  fecha del listado y `meta.corteGeneral` la del estatus. *Indicado por el usuario (28-12-2026).*
- **«Quién lo tiene» va en su propio bloque, no apretado en una celda** *(pedido del usuario,
  28-12-2026)*: por cada prioridad, cuántos hay abiertos, cuántos ya se enviaron y están **en revisión
  del cliente**, cuántos siguen **en poder de BSMT** y a qué área corresponde cada cantidad. En el panel
  es `tenencia()` y en la PPT `B.tenencia()` (`ppt_comun.js`). Las tablas de avance no repiten esos
  abiertos y **no llevan columna ESTADO** (la quitó el usuario el mismo día); el estado del proyecto
  solo se ve en la portada de la suite.
- **Lo que está en poder de BSMT se abre en plazo, atrasado y sin fecha** *(pedido del usuario,
  28-12-2026)*. «Sin fecha» va aparte porque sin fecha comprometida no se puede afirmar que esté en
  plazo: al 28-12 son 174 de los 184 de Arqueros. Cliente + los tres suman los abiertos, y la auditoría lo comprueba.
- **La PPT de Cierre QAQC trae solo P1 y P2** *(pedido del usuario, 28-12-2026)*: ni P0, ni P3, ni P4,
  tampoco dentro de un total («2.181 detalles» los sumaba). Un proyecto sin P1 ni P2 abiertos no lleva
  lámina de Frente 3. El panel sí las sigue mostrando, aparte: lo confirmó el usuario, no volver a preguntarlo. `verificar_suite.py` falla si reaparecen.
- **En las PPT los números van FUERA de las barras** *(pedido del usuario, 28-12-2026)*: `B.barras()` dibuja
  la barra y pone cada cifra en una columna alineada, con el color de su segmento. Dentro de un segmento
  angosto el número no cabía. Vale para las tres PPT; el verificador falla si vuelve un gráfico de barras nativo.
- **Ajustes informados a mano**: `ajustes_informados.json`. El 28-12-2026 el usuario informó que de las 58
  carpetas por cerrar de Talabre 45 están en revisión de Codelco y 13 en BSMT (el libro traía 16 y 42).
  Va atado a la huella de ese libro: con otro archivo se retira solo. No trae reparto por área, así que
  esas celdas van con «—»; no inventarlo. Panel, PPT y auditoría declaran que es informado.
- **El ancho del texto en las PPT lleva holgura** (`_holgura` en `ppt_metricas.json`): PowerPoint dibuja
  Cambria un 7% y Calibri un 3% más anchas que las métricas, medido sobre una captura del usuario.
- **P1 uno a uno, solo en el panel** *(pedido del usuario, 28-12-2026; en la PPT no)*: sección de detalle con
  los P1 abiertos agrupados por área, subsistema, disciplina o vencimiento, con buscador. Sale de `p1Abiertos`
  de cada JSON (`p1_uno_a_uno.py`) y la dibuja `p1UnoAUno()`. No lleva nombres de personas. «antes …» bajo el
  vencimiento es la fecha que tenía en el corte anterior.
  Se filtra por quién lo tiene (cliente / BSMT) y en Arqueros el área va escrita en título, encabezado y grupo:
  el sector solo («Molienda») no decía de qué área era *(pedido del usuario, mismo día)*.
- **Las tablas van en bloques**: un título mayor por tema —Caminatas, Carpetas · CRP, Detalles · DT— y
  una línea vertical donde empieza el siguiente *(idea dibujada por el usuario, 28-12-2026)*. En la PPT es
  `o.grupos` de `B.tabla`; en el panel, `agrupar()`. Toda tabla nueva de Cierre QAQC los lleva.
- **Desaladora, en revisión del cliente** = abierto con «Fecha Cierre Contratista» y sin validación. Al
  28-12 no hay ninguno. Si el listado no trae la columna, `declaraRevision` queda en falso y se dice.
- **Desaladora tiene una segunda etapa: Caminata 3 y carpeta TOP** (certificado PRECOM, tarjeta azul).
  *Pedida por el usuario (28-12-2026).* La llevan solo los 80 Operables. Va en su propio bloque
  (`etapa2`), su sección del panel y su lámina, y **nunca se suma a las carpetas terminadas**: es otro
  certificado del mismo subsistema. La carpeta TOP nace con la caminata: sin ella está «Sin iniciar».
- **Antes de decir «falta caminar» se mira el punch**, que se emite días después del reporte. El 28-12,
  8 subsistemas que el reporte daba por caminar ya tenían su punch de Caminata 3 levantado en un solo
  día. Cada Operable está en uno de cuatro pasos: `realizada`, `enPunch`, `listas` (con tarjeta verde) o
  `esperan`. La cifra oficial sigue siendo la del reporte; lo otro se declara al lado.
- **El libro de punch puede traer VARIOS listados.** Se lee el de «Fecha de Emisión» más nueva y, a
  igualdad, el de más ítems. El 28-12 venía la consolidada de siempre (3.598) y además «LISTADO PUNCH
  ITEMS 27.12» (3.704): se publicó primero la antigua. La auditoría ahora lo recuenta desde el Excel.
- **El atraso puede bajar sin cierres.** `movimiento_punch.py` guarda la foto de cada corte en
  `punch_historial.json.gz` y cruza ítem a ítem: el 28-12 el atraso P1+P2 bajó de 200 a 12 y 187 fueron
  cambios de fecha. Cuando pesan más que los cierres, panel, PPT y portada lo dicen.
- **La ruta crítica se nombra por lo que está en poder de BSMT**, no por los atrasados, por lo mismo.
- **Lo abierto se separa: por ejecutar y en revisión del cliente** («Listo para revisión» y «Listo para
  cerrar»). Sigue contando como abierto, pero va como grupo propio en tablas, gráficos, PPT y portada, y
  el foco no pide ejecutarlo. Hoy solo Arqueros lo declara. *Pedido por el usuario (28-12-2026).*
- **Sin fecha comprometida no es «en plazo».** Un detalle sin fecha nunca se atrasa: `sinFecha` los
  cuenta y el panel y la PPT los nombran.
- **Los P0 de Desaladora van aparte.** Se muestran con sus abiertos y atrasados, pero no entran
  al % de cierre, al estado ni a la lámina de foco. *Consultado y decidido por el usuario
  (28-12-2026): no volver a preguntarlo.*
- **Talabre: quién tiene cada carpeta que falta** sale de «Responsable Revisión» del libro
  (`carpetas.porCerrarDe` y `porCerrarDeArea`): en revisión del cliente o en manos de Besalco.
  Ojo: el libro trae además una columna «RESPONSABLE» que viene vacía; no es esa. La cifra del
  cliente se contrasta con «Carpetas en Rev. Codelco» de la hoja Resumen. *(28-12-2026)*
- **El estado se puntúa sobre el PEOR de P1 y P2**, por área y por proyecto, en el panel, la PPT y la
  portada. *Pedido por el usuario (21-12-2026).*
- **Una disciplina sin homologar se publica como «Otras»**, no se descarta: si no, el desglose suma
  menos que el total.
- **Talabre con el registro de DT conservado:** la antigüedad del atraso se corre al día del corte
  (`_envejecer`), porque un ítem abierto envejece aunque el archivo no llegue.
- **Caminatas: el semáforo mide sobre lo EXIGIBLE, no sobre el universo.** Una caminata con
  fecha agendada todavía por llegar **no es un incumplimiento al corte**: se descuenta del
  denominador (`exigible = total − agendadas en plazo`) y se informa aparte como
  **«programadas en plazo»** — descontarlas no puede significar esconderlas. Se guardan las
  dos cifras (`pct` sobre el universo y `pctExigible`) porque miden cosas distintas y el panel
  muestra ambas. *Pedido por Mauricio Rocha (31-07-2026), aprobado por el usuario.*
  La agendada cuya **fecha ya pasó** sin marcarse realizada queda **«Vencida»**: sigue siendo
  exigible (se agendó y no se hizo) y el panel la declara aparte cuando existe.
- **Talabre: los pozos se agrupan en POZOS, pero LÍNEAS IMPULSIÓN y PQS son áreas propias.**
  Las fuentes nuevas abren los pozos uno a uno (PBO-15…, PBBR-01…, PBN-01, TB-01/02): se
  reagrupan bajo POZOS, que es como siempre se reportó. La versión anterior, que derivaba el
  área desde el *sistema*, metía también LÍNEAS IMPULSIÓN (151 DT) y PQS (145 DT) dentro de
  POZOS; desde el corte 03-08-2026 cada una reporta lo suyo, igual que en la hoja STATUS.
  «ADUCCIÓN» se rotula «IMPULSIÓN ADUCCIÓN». La función es `area_canon()` en `talabre.py`.
- **«Sin base al corte»**: un área sin ningún detalle levantado **y** sin ninguna caminata
  vigente realizada no se puntúa. No hay nada medido, y pintarla del mismo rojo que un frente
  con atrasos reales desinforma. Al corte aplica a Cerro Verde/PS2 en Talabre.
- **Prioridades al dígito**: `P1A→P1`, `P2B→P2`, `P3C→P3`. `P0` (Desaladora) y `P4` (Talabre)
  se mantienen aparte.
- **Arqueros tiene un TERCER estado: «en trámite».** «Listo para revisión» y «Listo para
  cerrar» son trabajo ya hecho esperando al cliente: no es cerrado ni es abierto. Los otros
  dos proyectos no lo tienen. Por eso, en Arqueros y en el consolidado,
  **total = cerrados + abiertos + trámite**, y toda tarjeta que muestre las tres primeras
  cifras tiene que nombrar la cuarta — si no, el lector resta y le sobran ítems.
  Al corte son 10 en P1 y 85 en P1+P2. Lo mismo con las carpetas de Arqueros, que además de
  aprobadas/rechazadas/en revisión tienen **observadas** (1 al corte).
  `verificar_suite.py` revisa esto solo, en `revisar_desgloses()`.
- **«Vencido» (Arqueros) = «Atrasado» (Desaladora, Talabre)**: ítem **abierto** cuya fecha
  comprometida ya venció. Los abiertos **sin** fecha comprometida **no** se cuentan como
  atrasados; se informan aparte.
- **Disciplinas**: `CANERIAS→Piping` · `ELECTRICOS→Eléctrica` · `CIVIL` y
  `MOVIMIENTO DE TIERRAS→Obras Civiles` · `INSTRUMENTACION→Instrumentación y Control`.
- **Las carpetas NO se consolidan en una cifra única.** Desaladora y Arqueros miden *estado de
  aprobación*; Talabre mide *% de avance (PEC)*. Promediarlas daría un número sin significado.
  El resumen corporativo muestra la métrica nativa de cada uno y suma solo los dos comparables.

---

## 3.0 · P1 y P2 por separado, y por área

Los tres proyectos publican **P1 y P2 como frentes distintos**, no sumados: se gestionan con
plazos y responsables distintos y mirarlos juntos escondía dónde está cada uno. En el JSON:

| Proyecto | P1 | P2 | Caminatas y carpetas por área |
|---|---|---|---|
| Desaladora | `punch.p1PorArea` · `punch.porZona[z].P1` | `punch.p2PorArea` · `punch.porZona[z].P2` | `caminatasPorZona` · `carpetas.porZona` (Desaladora / EB-2) |
| Talabre | `dt.p1PorArea` | `dt.abiertosVivos.porArea[a].P2` | `caminatasPorArea` · `carpetas.porArea` |
| Arqueros | `dt.p1Area` | `dt.p2Area` | `cam.byArea` · `ctop.byArea` |

**Las zonas de Desaladora no son los códigos de área del punch.** El punch agrupa por
`0583A`, `4515A`…, mientras que el proyecto se lee por zona —Desaladora y EB-2—, así que
`punch.porZona` es la única vía de mirar cada frente por separado.

**En Talabre el abierto por área sale del libro del corte, no del registro.** La hoja «DT»
del libro de PROTOCOLIZACIÓN es el extracto de PENDIENTES y llega todas las semanas,
mientras que el registro de detalles no se emite desde el 02-11-2026 y su bloque se
conserva (§3.1). De ahí sale `dt.abiertosVivos` —total, por prioridad y por área—, que es
lo que el panel publica como desglose, y del registro siguen saliendo total y cerrados.
Las dos fuentes se contrastan **área por área y prioridad por prioridad**: si el proyecto
cierra un DT, ese contraste falla y avisa que el registro ya hace falta de verdad.
`dt.p2PorArea` solo aparece cuando llega un registro nuevo; mientras tanto el P2 por área
se lee del extracto, donde hoy es 0 en las nueve áreas —y eso lo confirman tres fuentes
independientes: el extracto, las columnas «DT P1»/«DT P2» de la hoja STATUS y el propio
registro (P1 444/444, P2 1.433/1.433)—.

**El subsistema del extracto trae el prefijo del sistema**: «SWP-1-3716E-06-001» contra
«3716E-06-001» en la hoja STATUS. Se cruza por el código y, si no cruza, por la UBICACIÓN,
que para los pozos trae el pozo (PBO-17) y `area_canon` agrupa en POZOS. Lo que no cruza
por ninguna de las dos vías se declara en vez de caer callado en «Sin área».

**La columna de abiertos de la tabla por área es la del ÁREA, no la de P1.** `semaforo[a][2]`
trae el bloque P1 porque es lo que puntúa el semáforo; usarlo en esa columna mostraba
«0 (0)» con P1 en 100% mientras el desglose de abajo traía 38.

**En Arqueros la tabla por área declara el estatus del circuito TOP** —aprobadas,
rechazadas, en revisión y observadas— y el hito 80% junto al 100%. Las aprobadas son la
cifra que estuvo clavada en cero más de cuatro meses: el total de entregadas no la muestra.
**El semáforo por área se puntúa sobre el PEOR de P1 y P2, en los tres proyectos.**
*Cambio pedido por el usuario (21-12-2026).* Antes medía solo P1 y dejaba «Al día» el área
8000 de Arqueros con su P2 en 25% de cierre y sus 3 abiertos vencidos. Los umbrales no
cambiaron: son los mismos que ya se aplicaban a P1 en cada proyecto, ahora sobre el frente
más caído. Al corte movió **una sola celda** —Arqueros 8000, de «Al día» a «Crítico»—:
en Desaladora las dos zonas dan el mismo veredicto por P1 y por P2, y en Talabre el P2
está en cero abierto en las nueve áreas.

En Talabre, mientras el registro conservado no traiga `p2PorArea`, el P2 se mide por los
abiertos del extracto del libro: un P2 abierto que todavía no se puede medir en cierre y
atraso fuerza «Atención» en vez de seguir leyéndose «Al día».

`auditoria_datos.py` comprueba el criterio en las dos puntas: ningún área «Al día» puede
tener un frente bajo 90% y ninguna con un frente bajo 50% puede estar fuera de «Crítico».

*Desglose pedido por el usuario (21-12-2026).*

## 3.1 · Talabre con uno solo de sus dos archivos

Talabre casi nunca manda los dos. **`talabre.py` corre con cualquiera de los dos**, y el que
falta conserva su bloque del corte anterior:

| Llega | Se recalcula | Se conserva del corte anterior | Lo declara |
|---|---|---|---|
| solo `--status` | subsistemas, caminatas, avance PEC, control, semáforo | el bloque de DT | `meta.corteDT` · `control.dtConservado` |
| solo `--dt` | DT, control, semáforo | subsistemas, caminatas, avance PEC | `meta.corteStatus` |
| ninguno | — | — | el script sale sin escribir nada |

**Desde el corte 23-11-2026 el proyecto manda un libro único**, `STATUS_PROTOCOLIZACIÓN.xlsx`,
con siete hojas: `STATUS` (lo que antes era `STATUS_SUBSISTEMAS_TALABRE`), `Resumen`, `TOP`,
`PEC`, `DT`, `LOG` e `Item`. **Su hoja `DT` no es el registro**: son solo los pendientes, sin
fecha de cierre ni de compromiso, así que no sirve como `--dt` y el clasificador la distingue
del registro por su ancho (10 columnas contra más de 20).

**El registro de DT lleva congelado desde el 02-11-2026** —llegó byte a byte idéntico cuatro
cortes seguidos— y eso **no es un archivo que no llega**: la hoja `DT` del libro recién emitido
declara 219 pendientes y son *los mismos 219 ítem por ítem*. El proyecto no ha cerrado un solo
DT desde entonces. Por eso conservar el bloque no es trabajar a ciegas: el contraste
«DT abiertos (hoja DT del archivo de STATUS)» compara cada semana lo conservado contra lo que
el proyecto declara hoy, y **si el proyecto cierra un DT ese contraste falla** y avisa que el
registro ya hace falta de verdad.

Tres cosas que lo hacen honesto:

- El JSON declara en `meta.corteStatus` / `meta.corteDT` de qué corte viene cada bloque
  conservado, y el script lo avisa por pantalla. `auditoria_datos.py` lo nota cuando difiere
  del corte.
- **El contraste contra la hoja DT del STATUS se omite**, no se pone en cero: inventar un cero
  parecería un descuadre de 36 y 63 abiertos que no existe.
- El semáforo por área **sí se recalcula**, porque mezcla DT fresco con caminatas y carpetas
  conservadas; dejarlo del corte anterior escondería el avance de los DT.

Desde `construir()` el código es **el mismo para los dos modos** —se bifurca solo al elegir de
dónde salen esos seis bloques y entra a `_armar()`—, así que no hay una segunda implementación
de las reglas que pueda divergir.

## 4 · Trampas ya descubiertas

### Columnas de origen (índices 0-based, ya resueltos en los scripts)
- **Punch de Desaladora**: `desaladora.py` ya **no usa índices fijos** — busca la hoja y las
  columnas **por nombre de encabezado** (`COLS_PUNCH` / `hoja_punch()`), igual que Talabre.
  El archivo cambió de formato en el corte 24-08-2026: el export nuevo llega con la hoja
  **`Worksheet`** en vez de `LISTADO PUNCH ITEMS`, sin las columnas «Foto» ni las de número de
  proyecto, y con sistema, subsistema, disciplina, categoría y fecha requerida corridas una o
  dos columnas. Con índices fijos el archivo se leía entero pero **con los datos cambiados de
  sitio**, sin que nada avisara. *Antes ya había pasado: la categoría tomaba los nombres de
  «Observación por».*
  Desde el corte 31-08-2026 el archivo trae un **tercer estado, `ATRASADO`**, además de
  `ABIERTO` y `CERRADO`: son abiertos que el propio proyecto marca fuera de plazo. Se
  respetan como atrasados sin mirar la fecha —los 10 del corte ya la tenían vencida, así que
  la cifra no cambió, pero un `ATRASADO` con fecha futura habría contado como en plazo,
  contradiciendo al archivo.
  Dos cosas más del formato nuevo que el script absorbe:
  **el subsistema y el área traen la descripción pegada** («0583-WR-206 PRE-FILTROS UF 3»)
  cuando el REPORTE usa el código pelado — se recorta al primer token (`codigo()`), o ningún
  subsistema cruza y los 98 salen huérfanos; y **la disciplina viene como `ELECTRICOS`**, que
  se suma a `DISC_MAP` junto a `ESTRUCTURAL` (sin eso, 221 ítems caían en «Otras»).
- **REPORTE GERENCIAL**: `desaladora.py` tampoco usa ya índices fijos. Su encabezado tiene
  **tres pisos** —bloque (fila 8), grupo (fila 9) y campo (fila 10)— y las columnas se
  resuelven con la clave `grupo|campo` (`COLS_REPORTE` / `cols_reporte()`); el bloque solo
  sirve para agrupar el punch. Datos desde la fila 11.
  El proyecto le agrega columnas: en el corte **15-09-2026** sumó un «RESUMEN TOTALES» al
  punch de la Caminata 1-2 y dos columnas al certificado (`Tipo`, `Días Caminata a Entrega`),
  con lo que el **estatus del certificado pasó de la 32 a la 35** y la **tarjeta verde de la
  34 a la 39**. Leído por posición, la 32 pasó a ser un total numérico: las **95 carpetas
  aparecieron «Sin entregar»** —39 de ellas aprobadas— y el panel habría publicado **0% de
  entrega** con el único rastro de un aviso «estatus no reconocido» por fila. El conteo de
  punch declarado por el reporte también se disparó (P1 2.290C/1.262A en vez de 890C/495A)
  porque el bloque de la Caminata 3 se había corrido.
  Dos redes, no una: si falta una columna esencial el archivo **no se lee**, y si el estatus
  de carpeta deja de reconocerse en **más del 10%** de los subsistemas el script **se
  detiene** —un estatus raro suelto es un dato del proyecto; que no se reconozca ninguno es
  estar leyendo la columna equivocada—. `auditoria_datos.py` reconta las carpetas resolviendo
  el encabezado por su cuenta y compara.
  Estatus que trae la columna: `Aprobada`, `Aprobada CC`, `En Rev. AMSA`, `Proceso BSMT`,
  `Rechazada` y vacío.
- **Talabre**: `talabre.py` ya **no usa índices fijos** — resuelve las columnas por nombre de
  encabezado y detecta la fila donde empieza (el registro de DT lo movió de la fila 1 a la 9,
  y la hoja STATUS insertó tres columnas de protocolos que corrieron DT P1/P2 de I/J a L/M).
  Cosas del formato nuevo que el script ya absorbe: prioridades como dígito suelto (`1`…`4`,
  no `P1`); sin columna STATUS ni DIAS ATRASO (se calculan con la regla homologada); la
  columna ÁREA de STATUS viene con celdas combinadas (el valor se arrastra hacia abajo);
  ya no hay hoja RESUMEN (se pierde ese contraste y el script avisa); la hoja «DT» del
  archivo de STATUS es el extracto de pendientes y se usa como contraste de los abiertos.

### Discrepancias reales entre archivos (no son bugs, se informan en pantalla)
- **Desaladora: los dos exports del punch NO traen las mismas fechas requeridas.** El
  `PunchList_*_final` de los cortes 24-08 y 31-08 y el `Listado_Puntos_Punch_Consolidado_*`
  del 07-09 discrepan en **273 ítems**, y el patrón dominante es `31-08 → 05-07` (102 ítems)
  y `31-08 → 06-07` (25): el export «final» mostraba fechas más tardías que las que trae el
  consolidado para los mismos ítems. El efecto sobre el atraso es enorme —14 atrasados con el
  «final» del 25-08 contra 318 con el consolidado del 07-09— y **no es avance ni retroceso de
  obra: es el archivo**. La serie coherente es la del consolidado (160 al 17-08 → 318 al
  07-09). **Pedir siempre el `Listado_Puntos_Punch_Consolidado_*`**; si llega un
  `PunchList_*_final`, avisar que el atraso de esa semana no es comparable con el resto.
- **Desaladora**: el reporte gerencial y el punch list **no cuadran** (945/441 vs 960/426;
  P0 41 vs 20). **Manda el punch list**, que es la fuente ítem a ítem.
- **Talabre**: con los archivos viejos la hoja STATUS y el registro de DT **no cuadraban**
  (P1 29 vs 22 · P2 296 vs 265) y mandaba el registro. Desde el corte 03-08-2026 cuadran, y
  cuando aparece una diferencia **pequeña conviene mirarla ítem a ítem antes de alarmarse**:
  al corte 10-08 el extracto declaraba 500 pendientes y el registro daba 498, y los dos de
  diferencia eran `1-3716C-008-DT-009` y `-013`, cerrados **ese mismo 10-08** después de que
  se generara el extracto. Ningún abierto del registro faltaba en el extracto. Si la
  diferencia es de decenas, entonces sí son archivos de cortes distintos.
- Ambos scripts **contrastan su cálculo contra los totales que declara el propio archivo** y
  avisan si dejan de cuadrar. Si aparece un aviso nuevo, investigar antes de publicar.

### Cálculo y presentación
- **Usar `pct1()`, no `round()`.** El `round()` de Python usa redondeo bancario
  (`round(51.25,1)` = 51.2) y el panel calcula en JS con `Math.round` (51.3). `pct1()` iguala
  ambos para que panel, JSON y PPT muestren la misma cifra.
- **El corte de la cabecera cambia por pestaña** (`CAB[p]().corte`): cada proyecto se actualiza
  cuando entrega sus archivos, así que no hay un corte único. La pestaña corporativa muestra el
  más reciente **más el aviso «cortes mixtos»** (`#corteNota`, con el detalle en el `title`),
  para que ese 03-08 no se lea como la fecha de los tres. Dentro de la suite, la franja de
  arriba **oculta su propio corte** al abrir un módulo: manda el del módulo, y así la fecha no
  aparece dos veces ni se contradice al cambiar de pestaña.
- **Talabre: el corte es `meta.hoy`**, la fecha de referencia de los atrasos. `meta.ultimaAgenda`
  guarda la caminata agendada más lejana, que es una **fecha futura** y no debe usarse como corte
  (hacía que el informe se descargara con fecha 10-08 en vez de 27-07).
- **Los componentes se reconocen por su CÓDIGO, no por su tipo.** En el reporte del
  18-08-2026 los tres seguían ahí —`0587-ESL-201 Comp 1`, `0587-EWS-201 Comp 1`,
  `4515-ESL-201-Comp 1`— pero el proyecto les cambió el tipo de «Componente» a «Operable»:
  la regla miraba solo el tipo, dejó de verlos y **el universo pasó de 95 a 98 en silencio**.
  Ahora manda el código (`RE_COMPONENTE`) y el reetiquetado se informa en AVISOS. Que la
  regla es la correcta lo confirma el propio archivo: con los componentes fuera, la caminata 2
  de Operable cuadra exacto contra lo que declara la hoja «Resumen general» (46/80); con ellos
  dentro daba 49/83.
- **Desaladora: el reporte gerencial trae 97 filas pero el universo es 95.** Las dos de
  diferencia son componentes (ver regla de homologación). `subsistemas.filasReporte` guarda el
  conteo bruto para que el cruce contra el archivo siga siendo trazable. El script verifica
  que esos componentes **no tengan punch asociado** —si algún día lo tienen, avisa—, porque
  entonces excluirlos escondería trabajo pendiente.

---

## 5 · PPT — formato fijo (21 láminas)

**Consolidado (1-3):** portada · los tres proyectos cifra a cifra · evolución de P1 y P2.
**Por proyecto, seis láminas iguales en los tres**, en el orden de las pestañas (Desaladora 4-9,
Talabre 10-15, Arqueros 16-21): portada · resumen · estado por área o zona · carpetas y
caminatas · detalles P1 y P2 · foco de gestión.

- **La base es compartida:** `ppt_comun.js`, en la raíz, da formato a las tres PPT de la suite
  (paleta, cabecera, tarjetas, tablas, lecturas, foco, pie). Un cambio de formato va ahí.
- **El texto se mide antes de escribirlo** con `ppt_metricas.json` (ancho de cada letra). El
  verificador usa el mismo archivo.
- **P1 y P2 van siempre separados**, con cierre, abiertos y atrasados. P3 y P4 se muestran como
  «fuera de gestión» y **no entran a la lámina de foco**; P0 (solo Desaladora) va aparte.
- **Los titulares salen del dato.** Cada lectura elige su frase según la cifra; con cero no se
  escribe. Nunca dejar una frase fija con un número adentro.
- **`historial_cierre.json`** guarda P1, P2 y carpetas por proyecto y corte: de ahí salen las
  curvas y las variaciones semanales. Los tres scripts registran su corte solos; se versiona.
- **Logo** blanco sobre fondo oscuro y de color sobre claro, siempre sin nada encima.
- **Etiqueta del proyecto** y **numeración** al pie, automáticas.
- **Etiquetas de gráficos**: constante `ETIQ` — blanco, negrita, 11 pt. Los colores de segmento
  deben dar **≥4,5:1 con texto blanco**: usar `goodD`, `blue`, `blueM`, `warnD`, `crit`,
  `neutral`. **Nunca** `track`, `blueL`, `warn` ni `good` como segmento con etiqueta encima:
  daban 1,3:1 a 3,4:1 y el número quedaba invisible.
- **Valores 0**: envolver en `z()` para que no se dibujen. PowerPoint los imprime pegados al
  eje, pisando la etiqueta vecina.


---

## 6 · index.html — bloques marcados

Los scripts reemplazan solo su bloque; el resto del archivo se edita a mano.

| Marca | La escribe | Contiene |
|---|---|---|
| `DATOS:INICIO/FIN` | `actualizar.py` | `const D` — Arqueros (su Excel se llama MASA) |
| `DESALADORA:INICIO/FIN` | `desaladora.py` | `const DES` |
| `TALABRE:INICIO/FIN` | `talabre.py` | `const TAL` |
| `LOGO:INICIO/FIN` | `gen_ppt.js` | `const LOGOS` — logos en base64 |
| `PPT:INICIO/FIN` | `gen_ppt.js` | `const PPTX` — la PPT en base64 |

El panel es **un solo archivo portable** (~0,7 MB): logos y PPT van embebidos para que se pueda
enviar por correo tal cual. **No romper esto** agregando referencias a archivos externos.

El **resumen corporativo se calcula en el navegador** desde `D`, `DES` y `TAL` (funciones
`homologar()` y `renderCORP()`). No hay un cuarto JSON: si cambia un proyecto, el consolidado
cambia solo.

---

## 7 · Cómo verificar antes de entregar

**Las PPT se pueden dibujar:** `python3 dibujar_ppt.py` las convierte a imágenes con LibreOffice
Impress y arma hojas de contacto. `verificar_suite.py` calcula además, sin dibujar, si algo se
sale de la lámina, queda tapado, se monta o lleva punto decimal. *Antes se decía que aquí no se
podía renderizar y por eso nadie veía las láminas: el logo azul sobre fondo azul, una tabla de
costo con dos meses fuera y otra detrás de un panel salieron así durante meses (24-12-2026).*

El panel se revisa con Playwright; el Chromium lo ubica `chromium()` de `verificar_suite.py`. Verificar en las 4 pestañas:
sin errores de consola, `scrollWidth == viewport` (sin desbordes) y que la descarga entregue
un PPTX que abra.

`box-sizing: border-box` está acotado a `.viz-root`; sin él el padding del `.wrap` se suma al
100% y la página desborda ~52 px.

El ancho del contenido es `max-width: clamp(1680px, 88vw, 2160px)` en `.wrap`. **El mismo
valor va en `modulo_nc/index.html`**: si se cambia en uno hay que cambiarlo en el otro, o los
dos módulos saltan de tamaño al cambiar de pestaña dentro de la suite. Protocolos no lleva
tope, por eso se ve más ancho. Al tocarlo, verificar `scrollWidth == viewport` en 1366, 1920,
2560 y 3440.

---

## 8 · Identidad visual

Misma que el **dashboard corporativo de Protocolos**: base oscura `#080d18`, superficies
`#0f1623`/`#141d2e`, bordes `#1d2d44`, acento dorado `#F8BD19`, **Rajdhani** para cifras y
titulares e **IBM Plex Sans** para el cuerpo. Oscuro por defecto; el modo claro oscurece el
dorado para que contraste sobre blanco.

La rampa del heatmap va de azul profundo (pocos) a azul brillante (muchos), con el texto
invertido (`k >= 3 ? '#0b0b0b' : '#e8eeff'`) para que contraste en ambos extremos.
