# Mapa de los archivos de cada lunes

Qué trae cada libro, dónde está cada dato y qué parte usa el panel. Levantado hoja por hoja el
28-12-2026. `lectura.py` lo vigila: avisa si aparece una hoja o columna, si desaparece una, o si
cambia algo que el panel no usa.

## Desaladora

**`Listado_Puntos_Punch_Consolidado`** — un ítem por fila, desde su detección.

| Hoja | Qué trae | Uso |
|---|---|---|
| «LISTADO PUNCH ITEMS …» | el punch. **Puede venir dos veces**: se lee la emisión más nueva | cifras de P0 a P3 |
| ↳ «Fecha Detección» y «Fecha Cierre Contratista» | cuándo nació y cuándo se cerró cada ítem. Vienen como **texto** | ritmo semanal y antigüedad real (`lectura.py`) |
| ↳ «Fecha Requerida Cierre» | el compromiso. **Se mueve en bloque**: no sirve sola para medir atraso | atrasados |
| ↳ «Comentario Seguimiento» | si empieza con «EXCEPCIÓN», el cliente aceptó dejarlo abierto | detalle P1; 78 de 277 al 28-12 |
| ↳ «Caminata» | 1 y 2 son construcción; **3 es precomisionamiento** | de dónde vienen los P2 nuevos |
| «Resumen GS» | cierres por día y subsistema, llevados a mano | contraste |
| Hojas ocultas | tablas de trabajo de septiembre y octubre, sin actualizar | no usar |

**`REPORTE_GERENCIAL`** — un subsistema por fila, en **dos etapas**.

| Bloque | Qué trae | Uso |
|---|---|---|
| Caminatas 1 y 2 · certificado CONSTRUCCIÓN (CRP) · tarjeta verde | la etapa de construcción | caminatas y carpetas del panel |
| Caminata 3 · certificado PRECOM (TOP) · tarjeta azul | la etapa siguiente, solo Operables | «Segunda etapa» del panel y su lámina en la PPT |
| «Comentarios CRP» | la historia de cada revisión con sus fechas | desde cuándo está rechazada una carpeta |
| 13 hojas ocultas (protocolos y uniones pendientes, soldadura…) | trabajo interno, varias de 2023 | no usar |

## Talabre — `STATUS_PROTOCOLIZACIÓN`

| Hoja | Qué trae | Uso |
|---|---|---|
| «STATUS» | un subsistema por fila: caminatas, % PEC, protocolos, DT, llaves | todo el módulo |
| ↳ «Responsable Revisión» | quién tiene la carpeta. La columna «RESPONSABLE» viene **vacía** | reparto Codelco / Besalco |
| ↳ «Última Entrega» | desde cuándo no se mueve | días de espera |
| ↳ «Entrega» y «Recepción Acta …» | marcadas en los 218, incluso en carpetas sin terminar | por confirmar qué significan |
| «PEC» | lo mismo por subsistema, con «Días Cliente» | contraste |
| «TOP» | las 9 carpetas por sistema: todas al 100% desde el 27-11 | **el panel no la muestra** |
| «DT» | solo los pendientes | contraste del registro conservado |
| «LOG» | protocolos por subsistema y estado | no usado |

## Arqueros (MASA)

| Archivo · hoja | Qué trae | Uso |
|---|---|---|
| `Estatus_Resumen` · «BD Detalles Terminación» | un detalle por fila, con «Fecha De Cierre» y «Fecha De Listo Para Revisión» | cifras; ritmo y días en el cliente |
| ↳ «BD Caminatas-CTOP» | carpeta TOP por subsistema y número de revisión | carpetas. «Fecha Tentativa» y «Observaciones» son de septiembre |
| `Detalles_de_terminación` · «Punch list» | solo los P1 y P2 abiertos, más nuevo que el general | manda en P1 y P2 |

## No Conformidades

| Archivo · hoja | Qué trae | Uso |
|---|---|---|
| `Data_NCR` · «Observaciones» | el registro principal | todo, menos lo que MASA levanta en Arqueros |
| `Log_Control_NC_MASA` · «Disposición NC-Externas» | cada NC con sus **vueltas**: fecha de Besalco, fecha de MASA y estatus | estado y **a quién le toca** |
| ↳ «Fecha MASA» | puede ser `=HOY()`: ahí no hay fecha | se descarta |
| «Data Externas» · «NC Externa» | las mismas 83, con vencimiento a 7 días y criticidad | no usado; el plazo que rige es el de 10 días |
| «NC» · «Data» | las internas y de subcontrato, ya contadas en `Data_NCR` | no usar: se duplicarían |
