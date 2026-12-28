/*
 * Genera la PPT ejecutiva de Protocolos desde `modulos/protocolos.html` y la
 * embebe en el propio módulo, igual que hacen los otros dos.
 *
 * Por qué existe
 * --------------
 * Protocolos llega armado de otro equipo y traía su propio camino de descarga:
 * un modal donde se elegía alcance y formato, y la PPT se generaba EN EL
 * NAVEGADOR al apretar el botón. Eso hacía dos cosas incómodas:
 *
 *   · el mazo salía distinto del de Cierre QAQC y No Conformidades —otra
 *     portada, otra tipografía, sin numeración ni etiqueta de proyecto—, y los
 *     tres viajan juntos en la misma suite;
 *   · lo que descargaba el usuario NO era lo que `verificar_suite.py` revisa,
 *     porque no existía hasta que alguien apretaba el botón. Los otros dos se
 *     generan aquí, se verifican y recién ahí se embeben.
 *
 * Este script iguala las dos cosas: arma el mazo con el mismo formato y lo deja
 * embebido, de modo que el botón descargue de un clic el archivo ya revisado.
 * Se corre DESPUÉS de copiar el dashboard del corte a `modulos/protocolos.html`
 * y ANTES de `armar_suite.js`.
 *
 * Uso:  node gen_ppt_protocolos.js
 */
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const K = require("../ppt_comun.js");
const E = require("../entrega_ppt.js");
const { C, nf, pc, pct, plural, lista, X0, ANCHO } = K;

const AQUI = __dirname;
const MOD = path.join(AQUI, "modulos", "protocolos.html");
const SALIDA = path.join(AQUI, "Informe_Protocolos.pptx");

// El bloque que este script inyecta en el módulo. Se reconoce por el centinela
// para poder reemplazarlo en cada corte sin acumular copias.
const MARCA_INI = "<!-- PPT-PROTOCOLOS:INICIO (lo escribe gen_ppt_protocolos.js — no editar) -->";
const MARCA_FIN = "<!-- PPT-PROTOCOLOS:FIN -->";

if (!fs.existsSync(MOD)) {
  console.log("No está modulos/protocolos.html — nada que hacer.");
  process.exit(0);
}
const HTML0 = fs.readFileSync(MOD, "utf8");

const pct1 = K.pctN;

// Escala del KPI — las mismas cinco bandas y los mismos rótulos que muestra el
// dashboard en su leyenda. El KPI es el % PENDIENTE sobre lo exigible: menos es
// mejor, al revés que un avance.
//
// Los colores no son los del panel sino los del mazo: el verde y el naranja de
// pantalla dan menos de 4,5:1 con texto blanco encima de un chip, y el número
// queda ilegible impreso. Las bandas y los nombres sí son idénticos.
const ESCALA = [
  { hasta: 0,   txt: "Cumple",       rango: "0%",       c: C.goodD },
  { hasta: 3,   txt: "Aceptable",    rango: "1%–3%",    c: C.blue },
  { hasta: 15,  txt: "Medianamente", rango: "4%–15%",   c: C.warnD },
  { hasta: 50,  txt: "Deficiente",   rango: "16%–50%",  c: C.copperD },
  { hasta: 100, txt: "No Cumple",    rango: "51%–100%", c: C.crit },
];
const SEM = (kpi) => {
  const b = ESCALA.find((x) => kpi <= x.hasta) || ESCALA[ESCALA.length - 1];
  return [b.c, b.txt];
};

// Glosario de estados, con los códigos que usa el propio dashboard. Va impreso
// en el mazo: quien lo recibe no siempre tiene el panel al lado.
const ESTADOS = [
  ["(P)",  "Pendiente",         "Actividad ejecutada o en ejecución sin protocolo."],
  ["(AP)", "Abierto Pendiente", "Protocolo abierto pendiente de cierre con actividad terminada."],
  ["(AE)", "Abierto Ejecución", "Actividad en ejecución con protocolo en proceso."],
  ["(C)",  "Cerrado",           "Actividad ejecutada con protocolización cerrada."],
  ["(S)",  "Sí Aplica",         "Actividad detectada y proyectada por protocolizar."],
  ["(RV)", "En Revisión",       "Protocolo en revisión del cliente (cuando aplique)."],
];

// Código corto de cada disciplina, el mismo que usaba el tablero anterior.
const COD_DISC = {
  "Topografía": "TOPO", "Obras Civiles": "OOCC", "Arquitectura": "ARQT",
  "Estructuras": "ESTR", "Mecánica": "MECA", "Piping": "PIPN",
  "Eléctrico": "ELEC", "Instrumentación": "INST", "Precomisionamiento": "PCOM",
};
const cod = (n) => COD_DISC[n] || String(n).slice(0, 4).toUpperCase();

// ---------- lectura del módulo ----------
/** Extrae un literal `const NOMBRE = {...}` / `let NOMBRE = [...]` contando
 *  llaves. Es el mismo lector que usa `armar_suite.js`: si cambia el formato
 *  del dashboard, los dos fallan igual y se arregla en un solo sitio. */
function literal(txt, nombre, abre) {
  const cierra = abre === "[" ? "]" : "}";
  const re = new RegExp("(?:const|let|var)\\s+" + nombre + "\\s*=\\s*");
  const m = re.exec(txt);
  if (!m) return null;
  let i = txt.indexOf(abre, m.index), n = 0, com = null;
  for (let j = i; j < txt.length; j++) {
    const c = txt[j], prev = txt[j - 1];
    if (com) { if (c === com && prev !== "\\") com = null; continue; }
    if (c === "'" || c === '"' || c === "`") { com = c; continue; }
    if (c === abre) n++;
    else if (c === cierra) { n--; if (n === 0) return txt.slice(i, j + 1); }
  }
  return null;
}
const litP = literal(HTML0, "PROJECTS", "{");
if (!litP) { console.log("No se encontró PROJECTS en protocolos.html — no se genera PPT."); process.exit(0); }
const PROJECTS = eval("(" + litP + ")");
const litH = literal(HTML0, "KPI_HISTORY", "[");
const KPI_HISTORY = litH ? eval("(" + litH + ")") : [];

// Suma recursiva igual que el `sumCh()` del dashboard: un nodo con hijos no
// aporta sus propios estados, solo el `rv`.
const acum = (filas, t) => {
  for (const r of filas || []) {
    if (r.children) { acum(r.children, t); t.rv += r.rv || 0; }
    else for (const k of ["S", "C", "P", "AP", "AE", "rv"]) t[k] += r[k] || 0;
  }
  return t;
};
const cero = () => ({ S: 0, C: 0, P: 0, AP: 0, AE: 0, rv: 0 });
/** Universo = S+C+P+AP+AE+rv · En falta = AP+P · Base KPI = AP+P+AE+C, que es
 * el universo sin el remanente (S) y sin lo que está en revisión (rv) ·
 *  KPI = en falta / base. Mismas definiciones que el panel y la portada. */
function metricas(t) {
  const universo = t.S + t.C + t.P + t.AP + t.AE + t.rv;
  const enFalta = t.AP + t.P;
  const base = t.AP + t.P + t.AE + t.C;
  return { ...t, universo, enFalta, base, avance: t.C + t.AE, remanente: t.S,
           kpi: pct1(enFalta, base) };
}

const PIDS = Object.keys(PROJECTS).filter((k) => (PROJECTS[k].status || "active") === "active");
const PROY = PIDS.map((id) => {
  const p = PROJECTS[id];
  const m = metricas(acum(p.rows, cero()));
  const disc = (p.rows || []).map((r) => {
    const d = metricas(acum([r], cero()));
    return { nombre: r.name || r.id, ...d };
  }).filter((d) => d.universo > 0);
  return { id, nombre: (p.name || id).replace(/^P\d+\s*—\s*/, "").replace(/^Proyecto\s+/i, ""),
           etiqueta: p.name || id, cliente: p.client || "", corte: p.updated || "", ...m, disc };
});
const TOT = metricas(PROY.reduce((a, x) => {
  for (const k of ["S", "C", "P", "AP", "AE", "rv"]) a[k] += x[k];
  return a;
}, cero()));

// El corte del mazo es el MÁS RECIENTE de los tres, no el del primer proyecto
// de la lista: los proyectos no siempre llegan el mismo día y la portada de la
// suite ya declara el más nuevo más el aviso de cortes mixtos. Las fechas del
// dashboard vienen como «13-sep-2026», así que hay que ordenarlas de verdad.
const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
const orden = (t) => {
  const m = /^(\d{1,2})-([a-zA-Z]{3})\w*-(\d{4})$/.exec(String(t || "").trim());
  if (!m) return "";
  const mes = MESES.indexOf(m[2].toLowerCase());
  return mes < 0 ? "" : `${m[3]}-${String(mes + 1).padStart(2, "0")}-${m[1].padStart(2, "0")}`;
};
const CORTES = [...new Set(PROY.map((x) => x.corte).filter(Boolean))]
  .sort((a, b) => orden(a).localeCompare(orden(b)));
const CORTE = CORTES.length ? CORTES[CORTES.length - 1] : "";
const CAP = `Fuente: dashboard de Protocolos · Corte ${CORTE}` +
  (CORTES.length > 1 ? ` · cortes mixtos: ${CORTES.join(" · ")}` : "") +
  ` · ${nf(TOT.universo)} protocolos`;


// ---------- lienzo ----------
const p = new pptxgen();
p.defineLayout({ name: "W", width: 13.333, height: 7.5 });
p.layout = "W";
p.author = "Gestión de Calidad";
p.title = "Control de Protocolos — Gestión de Calidad";
const B = K.crear(p, { cap: CAP });
const FORMULA = "KPI = (P) + (AP) sobre (P) + (AP) + (AE) + (C): es el % pendiente, así que menos es mejor.";

// ---------- historia ----------
const HIST = KPI_HISTORY.slice().sort((a, b) => String(a.date).localeCompare(String(b.date)));
const ULT = HIST[HIST.length - 1], PRE = HIST[HIST.length - 2], MES4 = HIST[Math.max(0, HIST.length - 5)];
const dia = (d) => `${String(d).slice(8, 10)}-${MESES[+String(d).slice(5, 7) - 1]}`;
const val = (h, id) => (h && h.kpi && h.kpi[id] != null ? h.kpi[id] : null);
const pts = (v) => `${Math.abs(Math.round(v * 100) / 100).toLocaleString("es-CL")} ${Math.abs(v) === 1 ? "punto" : "puntos"}`;
/** «baja 0,05 puntos» / «sube…» / «no se mueve». */
const mueve = (d) => (d === null ? "" : Math.abs(d) < 0.005 ? "no se mueve" : `${d < 0 ? "baja" : "sube"} ${pts(d)}`);
const dKpi = (id) => (val(ULT, id) === null || val(PRE, id) === null ? null : val(ULT, id) - val(PRE, id));
const colD = (d) => (d === null || Math.abs(d) < 0.005 ? C.ink2 : d < 0 ? C.goodD : C.crit);

/** Las partes en que se reparte el universo. (RV) va aparte cuando existe: sin
 *  ella la dona y la leyenda no sumaban 100%. */
const PARTES = (t) => [
  { n: "Avance (C+AE)", v: t.C + t.AE, c: C.blue }, { n: "En falta (AP+P)", v: t.AP + t.P, c: C.crit },
  { n: "Remanente (S)", v: t.S, c: "B8C4D0" }, { n: "En revisión (RV)", v: t.rv, c: C.warnD }];
function dona(s, t, x, y, d) {
  const pr = PARTES(t).filter((q) => q.v > 0);
  s.addChart(p.ChartType.doughnut, [{ name: "Universo", labels: pr.map((q) => q.n), values: pr.map((q) => q.v) }],
    { x, y, w: d, h: d, chartColors: pr.map((q) => q.c), holeSize: 64, showLegend: false, showValue: false, showPercent: false, dataBorder: { pt: 1, color: "FFFFFF" }, layout: { x: 0.02, y: 0.02, w: 0.96, h: 0.96 } });
  B.T(s, nf(t.universo), { x: x + d * 0.18, y: y + d * 0.4, w: d * 0.64, h: d * 0.2, fontFace: K.FH, fontSize: d > 1.8 ? 17 : 9.5, bold: true, align: "center", valign: "middle" });
}
/** La escala del KPI como cinco chips a todo el ancho. */
function escala(s, y) {
  B.T(s, "ESCALA DEL KPI · % PENDIENTE, MENOS ES MEJOR", { x: X0, y, w: 8, h: 0.22, fontSize: 9, bold: true, color: C.ink2, charSpacing: 1 });
  const g = 0.12, w = (ANCHO - g * 4) / 5;
  ESCALA.forEach((b, i) => B.pastilla(s, `${b.txt}  ${b.rango}`, b.c, X0 + i * (w + g), y + 0.27, w, 0.32));
}
const GLOSA = ESTADOS.map(([c, n]) => `${c} ${n}`).join("   ·   ");
const mayor = PROY.slice().sort((a, b) => b.enFalta - a.enFalta)[0];
let s, y;

// =====================================================================
// Portada · consolidado
// =====================================================================
s = p.addSlide();
B.portada(s, "CONTROL DE PROTOCOLOS", "Protocolos", `Estado de protocolización de los ${PROY.length} proyectos`,
  `Universo de ${nf(TOT.universo)} protocolos (${PROY.map((x) => `${x.nombre} ${nf(x.universo)}`).join(" · ")}).\n${FORMULA}`,
  [[pc(TOT.kpi), `KPI pendiente · ${SEM(TOT.kpi)[1]}`], [nf(TOT.enFalta), "En falta · (P) + (AP)"], [nf(TOT.C), `Cerrados · ${pct(TOT.C, TOT.universo)} del universo`], [nf(TOT.S), "Por ejecutar · (S)"]], `Corte: ${CORTE}`);

// ---------- disciplinas de los tres proyectos ----------
const porDisc = {};
PROY.forEach((x) => x.disc.forEach((d) => { const t = porDisc[d.nombre] || (porDisc[d.nombre] = cero()); for (const k of ["S", "C", "P", "AP", "AE", "rv"]) t[k] += d[k]; }));
const DISC = Object.entries(porDisc).map(([nombre, t]) => ({ nombre, ...metricas(t) })).sort((a, b) => b.enFalta - a.enFalta || b.base - a.base);
const conF = DISC.filter((d) => d.enFalta > 0);

// =====================================================================
// Resumen ejecutivo
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
B.cabeza(s, "Resumen ejecutivo", "Dónde está el pendiente de protocolos");
const est = SEM(TOT.kpi), dC = dKpi("CORP");
y = B.tarjetas(s, [
  { t: "KPI: % pendiente", p: pc(TOT.kpi), v: est[1], color: est[0], d: `${nf(TOT.enFalta)} en falta de ${nf(TOT.base)} exigibles`, delta: dC === null ? null : { txt: Math.abs(dC) < 0.005 ? `= sin cambio vs. ${dia(PRE.date)}` : `${dC > 0 ? "▲" : "▼"} ${pts(dC)} vs. ${dia(PRE.date)}`, color: colD(dC) } },
  { t: "En falta (P) + (AP)", p: nf(TOT.enFalta), v: `${nf(TOT.P)} en (P) · ${nf(TOT.AP)} en (AP)`, color: TOT.enFalta ? C.warnD : C.goodD, d: "Actividad hecha o en curso sin protocolo cerrado" },
  { t: "Cerrados (C)", p: nf(TOT.C), v: `${pct(TOT.C, TOT.universo)} del universo`, color: C.goodD, barra: { pct: pct1(TOT.C, TOT.universo) }, d: "Protocolización cerrada" },
  { t: "En ejecución (AE)", p: nf(TOT.AE), v: `${pct(TOT.AE, TOT.universo)} del universo`, color: C.blue, d: "Protocolo en proceso con la actividad en curso" },
  { t: "Por ejecutar (S)", p: nf(TOT.S), v: `${pct(TOT.S, TOT.universo)} del universo`, color: C.neutral, d: "Aplica, pero todavía no se exige: no entra al KPI" },
]);
// Cerrado del todo es más que «sin nada en falta»: tampoco queda nada en
// ejecución, en revisión ni por ejecutar.
const listo = (x) => x.universo > 0 && x.C === x.universo;
const cumple = PROY.filter((x) => x.kpi === 0), conResto = cumple.filter((x) => x.enFalta > 0), listos = PROY.filter(listo);
B.lecturas(s, "Lectura del corte", [
  dC !== null ? [`El pendiente corporativo ${mueve(dC)} en la semana.`, `Queda en ${pc(val(ULT, "CORP"))}; hace ${HIST.length > 4 ? "cuatro cortes" : "unos cortes"} era ${pc(val(MES4, "CORP"))}. ` + PIDS.map((id, i) => `${PROY[i].nombre} ${mueve(dKpi(id))}`).join(" · ") + "."]
    : [`El KPI corporativo es ${pc(TOT.kpi)}.`, est[1] + "."],
  listos.length ? [`${lista(listos.map((x) => x.nombre))} ${listos.length > 1 ? "tienen" : "tiene"} todos sus protocolos cerrados.`, listos.map((x) => `${nf(x.C)} de ${nf(x.universo)}${listos.length > 1 ? ` en ${x.nombre}` : ""}`).join(" · ") + ": no queda nada en falta, en ejecución ni por ejecutar."] : null,
  TOT.enFalta ? [`${mayor.nombre} concentra ${pct(mayor.enFalta, TOT.enFalta)} de lo que falta.`, `${nf(mayor.enFalta)} de ${nf(TOT.enFalta)} protocolos. ` + (() => { const d = mayor.disc.filter((q) => q.enFalta).sort((a, b) => b.enFalta - a.enFalta).slice(0, 3); return `Sus mayores pendientes: ${d.map((q) => `${q.nombre} ${nf(q.enFalta)}`).join(" · ")}.`; })()]
    : ["Ningún protocolo exigible está en falta.", ""],
  conResto.length ? [`${lista(conResto.map((x) => x.nombre))} ${conResto.length > 1 ? "cumplen" : "cumple"} por redondeo.`, conResto.map((x) => `${x.nombre} tiene ${plural(x.enFalta, "protocolo", "protocolos")} en falta sobre ${nf(x.base)}`).join(" · ") + ": el KPI da 0%, pero no está en cero."]
    : cumple.length > listos.length ? [`${lista(cumple.map((x) => x.nombre))} ${cumple.length > 1 ? "están" : "está"} en cero pendientes.`, ""] : null,
  TOT.S ? [`Quedan ${nf(TOT.S)} protocolos por ejecutar.`, `${PROY.filter((x) => x.S).sort((a, b) => b.S - a.S).map((x) => `${x.nombre} ${nf(x.S)}`).join(" · ")}. Cuando se ejecuten entrarán al KPI.`] : null,
].filter(Boolean), y + 0.2, 6.88);
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Semáforo por proyecto
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
const noC = PROY.filter((x) => x.kpi > 3);
y = B.cabeza(s, "Estado por proyecto", noC.length ? `${lista(noC.map((x) => x.nombre))} ${noC.length > 1 ? "están" : "está"} sobre el 3% pendiente` : "Los tres proyectos están en «Cumple» o «Aceptable»", FORMULA + " El (S) queda fuera porque aplica, pero todavía no se exige.");
// Mismas columnas y mismo orden que la tabla del dashboard.
const filP = (n, sub, x, e, d) => [{ txt: n, sub, bold: true, size: 13 }, nf(x.S), nf(x.AE), { txt: nf(x.AP), color: x.AP ? C.copperT : C.ink2, bold: !!x.AP }, { txt: nf(x.P), color: x.P ? C.copperT : C.ink2, bold: !!x.P }, nf(x.rv), nf(x.C), nf(x.universo),
  { txt: pc(x.kpi), bold: true, color: SEM(x.kpi)[0] }, d === null ? "—" : { txt: Math.abs(d) < 0.005 ? "=" : `${d > 0 ? "+" : "−"}${Math.abs(Math.round(d * 100) / 100).toLocaleString("es-CL")}`, color: colD(d), bold: true }, e];
const fP = PROY.map((x, i) => filP(x.nombre, `${x.id} · ${x.cliente}`, x, { pastilla: SEM(x.kpi)[1], color: SEM(x.kpi)[0] }, dKpi(PIDS[i])));
const tP = filP(`Los ${PROY.length} proyectos`, "consolidado", TOT, null, dC); tP.total = true; fP.push(tP);
y = B.tabla(s, [{ t: "PROYECTO", w: 2.5, al: "left" }, { t: "(S)", w: 0.85 }, { t: "(AE)", w: 0.85 }, { t: "(AP)", w: 0.8 }, { t: "(P)", w: 0.7 }, { t: "(RV)", w: 0.7 }, { t: "(C)", w: 0.95 }, { t: "UNIVERSO", w: 1.05 }, { t: "KPI", w: 0.8 }, { t: "VS. CORTE ANTERIOR", w: 1.0 }, { t: "ESTADO", w: 1.25, al: "center" }], fP, y, { rh: 0.72, pt: 13, ptSub: 10, y1: 5.55 });
escala(s, 5.72);
B.T(s, GLOSA, { x: X0, y: 6.5, w: ANCHO, h: 0.24, fontSize: 10, color: C.ink2, valign: "middle" });
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Pendiente por disciplina
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
y = B.cabeza(s, "Dónde está lo que falta", conF.length ? `${conF[0].nombre} tiene ${nf(conF[0].enFalta)} de los ${nf(TOT.enFalta)} en falta` : "Ninguna disciplina tiene protocolos en falta",
  conF.length ? `${nf(TOT.enFalta)} protocolos en (P) o (AP) repartidos en ${plural(conF.length, "disciplina", "disciplinas")}. El color dice de qué proyecto son.` : `Las ${DISC.length} disciplinas están al día.`);
if (conF.length) {
  const cp = [C.blue, C.copperD, C.goodD], de = (x, n) => (x.disc.find((q) => q.nombre === n) || { enFalta: 0 }).enFalta;
  const ser = PROY.map((x, i) => ({ x, c: cp[i % 3] })).filter(({ x }) => x.enFalta);
  B.barras(s, { x: X0, y, w: 6.7, h: Math.min(6.55 - y, 1.3 + conF.length * 0.62), unidad: "Disciplina", titulo: "En falta por disciplina y proyecto", wCol: 0.85, bloques: [{ series: ser.map((q) => ({ t: q.x.nombre, color: q.c })) }],
    filas: conF.map((d) => ({ t: d.nombre, v: [ser.map(({ x }) => de(x, d.nombre))] })) });
}
B.tabla(s, [{ t: "DISCIPLINA", w: 2.0, al: "left" }, { t: "EN FALTA", w: 0.9 }, { t: "KPI", w: 0.75 }, { t: "CERRADOS", w: 1.0 }, { t: "POR EJECUTAR (S)", w: 1.05 }, { t: "UNIVERSO", w: 1.0 }],
  DISC.map((d) => [{ txt: d.nombre, bold: true }, { txt: nf(d.enFalta), color: d.enFalta ? C.copperT : C.ink2, bold: !!d.enFalta }, { txt: pc(d.kpi), color: SEM(d.kpi)[0], bold: true }, nf(d.C), nf(d.S), nf(d.universo)]), y, { x: 7.4, ancho: 5.43, rh: 0.44, pt: 11.5, y1: 6.55 });
B.T(s, GLOSA, { x: X0, y: 6.66, w: ANCHO, h: 0.24, fontSize: 10, color: C.ink2, valign: "middle" });
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Tendencia
// =====================================================================
if (HIST.length >= 2) {
  s = p.addSlide(); B.lienzo(s, false);
  const h = HIST.slice(-14), lb = h.map((q) => dia(q.date).replace("-", " "));
  y = B.cabeza(s, "Cómo viene la curva", `El pendiente corporativo ${mueve(dC)}, a ${pc(val(ULT, "CORP"))}`, `Del corte del ${dia(PRE.date)} al del ${dia(ULT.date)}. La curva muestra los últimos ${nf(h.length)} cortes; menos es mejor.`);
  s.addChart(p.ChartType.line, [...PIDS.map((id, i) => ({ name: PROY[i].nombre, labels: lb, values: h.map((q) => val(q, id)) })), { name: "Corporativo", labels: lb, values: h.map((q) => val(q, "CORP")) }], {
    x: X0, y, w: ANCHO, h: 2.9, chartColors: [C.blue, C.copperD, C.goodD, C.navy], lineDataSymbol: "circle", lineDataSymbolSize: 6, lineSize: 2.5,
    showTitle: true, title: "% pendiente por corte", titleFontFace: K.FT, titleFontSize: 13, titleColor: C.ink, showLegend: true, legendPos: "r", legendFontFace: K.FT, legendFontSize: 11.5, legendColor: C.ink2,
    catAxisLabelFontFace: K.FT, catAxisLabelColor: C.ink2, catAxisLabelFontSize: 10, valAxisLabelFontFace: K.FT, valAxisLabelColor: C.ink2, valAxisLabelFontSize: 10, valAxisMinVal: 0, valAxisLineShow: false,
    valAxisLabelFormatCode: '0.0"%"', valGridLine: { color: "E4E9EF", style: "solid", size: 0.75 }, catGridLine: { style: "none" }, chartArea: { fill: { color: C.white } } });
  // Qué disciplina explica el movimiento de cada proyecto.
  const mov = (id) => { const a = (PRE.disc || {})[id] || {}, b = (ULT.disc || {})[id] || {};
    const d = Object.keys(b).filter((k) => a[k] != null).map((k) => [k.replace(/_/g, " "), b[k] - a[k]]).filter(([, v]) => Math.abs(v) >= 0.005).sort((p1, q1) => Math.abs(q1[1]) - Math.abs(p1[1])).slice(0, 3);
    return d.length ? d.map(([k, v]) => `${k} ${v < 0 ? "−" : "+"}${Math.abs(Math.round(v * 100) / 100).toLocaleString("es-CL")}`).join(" · ") : "Sin cambios por disciplina"; };
  const f = (n, id, txt) => [{ txt: n, bold: true }, pc(val(MES4, id) ?? 0), pc(val(PRE, id) ?? 0), { txt: pc(val(ULT, id) ?? 0), bold: true }, { txt: mueve(dKpi(id)), color: colD(dKpi(id)), bold: true }, txt];
  const ft = f("Corporativo", "CORP", ""); ft.total = true;
  B.tabla(s, [{ t: "PROYECTO", w: 1.8, al: "left" }, { t: dia(MES4.date).toUpperCase(), w: 0.9 }, { t: dia(PRE.date).toUpperCase(), w: 0.9 }, { t: dia(ULT.date).toUpperCase(), w: 0.9 }, { t: "EN LA SEMANA", w: 1.7 }, { t: "DISCIPLINAS QUE MÁS SE MOVIERON, EN PUNTOS", w: 5.6, al: "left" }],
    PIDS.map((id, i) => f(PROY[i].nombre, id, mov(id))).concat([ft]), y + 3.08, { rh: 0.42, pt: 12, y1: 6.88 });
  B.footer(s, false, CAP, "consolidado");
}

// =====================================================================
// Por proyecto
// =====================================================================
PROY.forEach((x, n) => {
  const e = SEM(x.kpi), ds = x.disc.slice().sort((a, b) => b.universo - a.universo), fal = ds.filter((d) => d.enFalta).sort((a, b) => b.enFalta - a.enFalta);
  s = p.addSlide();
  B.portada(s, `PROYECTO ${String(n + 1).padStart(2, "0")} · ${x.id}`, x.nombre, `${x.cliente || "Control de protocolos"} · Control de protocolos`,
    `Universo de ${nf(x.universo)} protocolos en ${plural(ds.length, "disciplina", "disciplinas")}.\n` + (listo(x) ? "Todos cerrados: no queda nada en falta ni por ejecutar." : x.enFalta ? `${nf(x.enFalta)} en falta de ${nf(x.base)} exigibles; ${nf(x.S)} todavía por ejecutar.` : `Ninguno en falta; ${nf(x.S)} todavía por ejecutar.`),
    [[pc(x.kpi), `KPI pendiente · ${e[1]}`], [nf(x.enFalta), "En falta · (P) + (AP)"], [nf(x.C), `Cerrados · ${pct(x.C, x.universo)} del universo`], [nf(x.S), "Por ejecutar · (S)"]], x.corte ? `Corte: ${x.corte}` : "");

  // Réplica de la banda del tablero anterior —matriz ESTATUS × DISCIPLINA, dona
  // de avance y una pastilla con su dona por disciplina—: es el corte que la
  // gente ya sabe leer.
  s = p.addSlide(); B.lienzo(s, false);
  y = B.cabeza(s, `${x.nombre} · ${x.cliente} · Indicadores`, listo(x) ? `Los ${nf(x.universo)} protocolos están cerrados` : !fal.length ? "Sin protocolos en falta" : fal.length === 1 ? (x.enFalta === 1 ? `El único en falta es de ${fal[0].nombre}` : `Los ${nf(x.enFalta)} en falta son de ${fal[0].nombre}`) : `${fal[0].nombre} es lo que más falta: ${nf(fal[0].enFalta)} de ${nf(x.enFalta)}`,
    fal.length > 1 ? `En falta por disciplina: ${fal.slice(0, 6).map((d) => `${d.nombre} ${nf(d.enFalta)}`).join(" · ")}.` : FORMULA);
  const FIL = [["(AE) Abierto en ejecución", "AE"], ["(AP) Abierto pendiente", "AP"], ["(C) Cerrado", "C"], ["(P) Pendiente", "P"], ["(S) Sí aplica", "S"]].concat(x.rv ? [["(RV) En revisión", "rv"]] : []);
  const fm = FIL.map(([t, k]) => [{ txt: t, size: 10.5 }, ...ds.map((d) => ({ txt: nf(d[k]), color: (k === "AP" || k === "P") && d[k] ? C.crit : d[k] ? C.ink : C.steel, bold: (k === "AP" || k === "P") && !!d[k] })), { txt: nf(x[k]), bold: true }]);
  const ft = ["Total", ...ds.map((d) => nf(d.universo)), nf(x.universo)]; ft.total = true; fm.push(ft);
  const wM = 8.05;
  const yM = B.tabla(s, [{ t: "ESTATUS", w: 2.3, al: "left" }, ...ds.map((d) => ({ t: cod(d.nombre), w: 0.78 })), { t: "TOTAL", w: 0.9 }], fm, y, { ancho: wM, rh: x.rv ? 0.275 : 0.33, pt: 10.5, y1: y + 2.75 });
  const xd = 8.75, hB = yM - y;
  B.caja(s, xd, y, 12.83 - xd, hB, C.white, { linea: "E1E7EE" });
  const dd = Math.min(2.0, hB - 0.3); dona(s, x, xd + 0.12, y + (hB - dd) / 2, dd);
  B.caja(s, xd + 2.25, y + 0.18, 1.65, 0.98, e[0], { radio: 0.08 });
  B.T(s, pc(x.kpi), { x: xd + 2.25, y: y + 0.24, w: 1.65, h: 0.5, fontFace: K.FH, fontSize: 25, bold: true, color: C.white, align: "center", valign: "middle" });
  B.T(s, `KPI · ${e[1]}`, { x: xd + 2.25, y: y + 0.76, w: 1.65, h: 0.28, fontSize: 10.5, bold: true, color: C.white, align: "center", valign: "middle" });
  PARTES(x).filter((q) => q.v || q.n.startsWith("En falta")).forEach((q, i) => {
    const yl = y + 1.3 + i * 0.26;
    B.caja(s, xd + 2.25, yl + 0.05, 0.13, 0.13, q.c, { radio: 0 });
    B.T(s, `${q.n.replace(/ \(.*/, "")} ${pct(q.v, x.universo)}`, { x: xd + 2.45, y: yl, w: 1.55, h: 0.23, fontSize: 10, color: C.ink2, valign: "middle" });
  });
  const yP = yM + 0.24, g = 0.1, wd = (ANCHO - g * (ds.length - 1)) / ds.length, hP = 6.5 - yP, dq = Math.min(1.3, wd - 0.12, hP - 0.82);
  ds.forEach((d, i) => {
    const xx = X0 + i * (wd + g), q = SEM(d.kpi);
    B.caja(s, xx, yP, wd, hP, C.white, { linea: "E1E7EE" }); B.caja(s, xx, yP, wd, 0.72, q[0], { radio: 0.06 });
    B.T(s, pc(d.kpi), { x: xx, y: yP + 0.06, w: wd, h: 0.34, fontFace: K.FH, fontSize: 16, bold: true, color: C.white, align: "center", valign: "middle" });
    B.T(s, d.nombre, { x: xx + 0.03, y: yP + 0.4, w: wd - 0.06, h: 0.26, fontSize: K.cuerpo(d.nombre, wd - 0.08, 0.18, 10, 7), color: C.white, align: "center", valign: "middle" });
    dona(s, d, xx + (wd - dq) / 2, yP + 0.72 + (hP - 0.72 - dq) / 2, dq);
  });
  B.T(s, `${GLOSA}. El número de cada dona es su universo.`, { x: X0, y: 6.6, w: ANCHO, h: 0.24, fontSize: 9.5, italic: true, color: C.ink2, valign: "middle" });
  B.footer(s, false, CAP, x.nombre);
});

// =====================================================================
// Guardar y embeber
// =====================================================================
/** Lo que el dashboard trae solo para su generador de PPT, que aquí no se usa.
 *
 *  Su botón queda reemplazado por el informe de este script y su ventana se
 *  quita, así que nada puede llegar a esa librería ni a las tres fotos de
 *  portada: 1,4 de los 3,2 MB que pesa. El logo se cambia por el mismo, en el
 *  tamaño en que se ve. Lo demás se deja tal cual, incluido el lector de Excel
 *  de «Cargar Archivo», que sigue funcionando.
 *
 *  Cada recorte se hace solo si encuentra exactamente lo que busca. Si el otro
 *  equipo cambia el dashboard, ese tramo se conserva entero y se avisa. */
function aligerar(html) {
  const antes = html.length, quedan = [];
  const quitar = (que, re, por) => {
    if ((html.match(new RegExp(re.source, re.flags + "g")) || []).length === 1) html = html.replace(re, por);
    else quedan.push(que);
  };
  quitar("la librería de PPT", /<script>\s*\/\* ═+ INLINED: PptxGenJS [\s\S]*?<\/script>\s*/, () => "");
  quitar("las fotos de portada", /const PROJ_IMAGES = \{[\s\S]*?\n\};/, () => "const PROJ_IMAGES = {};");
  quitar("el logo", /const LOGO_BESALCO = '[A-Za-z0-9+/=]+'/,
    () => `const LOGO_BESALCO = '${E.uriLogo(false).split(",")[1]}'`);
  if (quedan.length) console.log(`Aviso: el dashboard cambió y no se pudo aligerar ${quedan.join(" ni ")}; quedó entero.`);
  return { html, menos: antes - html.length };
}

const [dd, mm, aaaa] = E.partir(CORTE) || [];
E.escribir(p, {
  salida: SALIDA, corte: CORTE, laminas: B.laminas(),
  nombre: `Informe_Protocolos_${dd ? dd + mm + aaaa.slice(2) : "corte"}.pptx`,
}).then((meta) => {
  // Se reemplaza el bloque anterior si ya estaba: el dashboard llega nuevo cada
  // semana, pero si alguien corre esto dos veces no se acumulan copias.
  let html = HTML0;
  const a = html.indexOf(MARCA_INI);
  if (a >= 0) html = html.slice(0, a).trimEnd() + "\n" + html.slice(html.indexOf(MARCA_FIN, a) + MARCA_FIN.length).trimStart();
  else {
    const r = aligerar(html);
    html = r.html;
    console.log(`Dashboard aligerado en ${E.mb(r.menos)}: su generador de PPT ya no se usa.`);
  }
  const bloque = `
${MARCA_INI}
<script>
/* El informe ya generado y verificado, embebido igual que en Cierre QAQC y No
   Conformidades. El botón lo descarga de un clic: no se arma nada en el
   navegador, así que lo que baja el usuario es exactamente lo que revisó
   verificar_suite.py. */
const PPTX_PROT = ${JSON.stringify(meta)};
(function () {
  const b = document.getElementById('reportBtn');
  if (!b) return;
  // El modal de generación queda fuera: sobra cuando el archivo ya existe.
  b.removeAttribute('onclick');
  const m = document.getElementById('reportModal');
  if (m) m.remove();
  b.title = 'PPT del corte ' + PPTX_PROT.corte + ' · ' + PPTX_PROT.laminas + ' láminas · ' + PPTX_PROT.peso;
  b.addEventListener('click', function () {
    try {
      const bin = atob(PPTX_PROT.b64);
      const buf = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i);
      const url = URL.createObjectURL(new Blob([buf],
        { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
      const a = document.createElement('a');
      a.href = url; a.download = PPTX_PROT.nombre;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    } catch (e) {
      b.textContent = '⚠ No se pudo descargar';
      console.error(e);
    }
  });
})();
</script>
${MARCA_FIN}
`;
  const cierre = html.lastIndexOf("</body>");
  html = cierre >= 0 ? html.slice(0, cierre) + bloque.trimStart() + html.slice(cierre) : html + bloque;
  fs.writeFileSync(MOD, html, "utf8");
  console.log(`Informe embebido en modulos/protocolos.html (${meta.nombre} · ${meta.laminas} láminas · ${meta.peso}).`);
  if (CORTES.length > 1) console.log(`Aviso: cortes mixtos entre proyectos — ${CORTES.join(" · ")}`);
}).catch(E.fallar);
