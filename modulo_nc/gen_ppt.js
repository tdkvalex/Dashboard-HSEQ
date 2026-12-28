/*
 * Genera la PPT ejecutiva de No Conformidades desde datos_nc.json.
 * No contiene cifras escritas a mano: todo se lee de los datos.
 *
 * Usa la misma base que los otros dos mazos (ppt_comun.js): rejilla, logo,
 * tablas que no se salen, texto medido. Estructura: consolidado, y después
 * portada + estado + pendiente por proyecto. La lámina de pendiente se omite si
 * el proyecto no tiene abiertos ni movimiento: salía en blanco.
 *
 * Uso:  node gen_ppt.js     (correr siempre DESPUÉS de no_conformidades.py)
 */
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const K = require("../ppt_comun.js");
const { C, nf, pctN, pct, plural, corta, lista, z, BARRAS, soloSi, minimoVisible, X0, ANCHO, COLOR_EST } = K;

const AQUI = __dirname;
const D = JSON.parse(fs.readFileSync(path.join(AQUI, "datos_nc.json"), "utf8"));
const pc1 = (v) => (v == null ? "—" : K.pc(v));
const G = D.global, R = G.resumen, Q = D.control, OBRA = D.obra.resumen, SEM = G.semana;
const CAP = `Fuente: ${D.meta.fuente}, hoja «Observaciones», y log de NC del cliente MASA · Corte ${D.meta.corteTexto} · ${nf(Q.registros)} registros desde ${Q.rangoFechas[0]}`;

const p = new pptxgen();
p.defineLayout({ name: "W", width: 13.333, height: 7.5 });
p.layout = "W";
p.author = "Gestión de Calidad";
p.title = "Control de No Conformidades — Gestión de Calidad";
const B = K.crear(p, { aqui: AQUI, cap: CAP });

// Color por vía de emisión. La externa se abre en cliente y subcontrato porque
// no se gestionan igual: una compromete el contrato, la otra la absorbe Besalco.
const COL_EMI = { "Interna BSMT": C.blue, "Externa Cliente": C.warnD, "Externa Subcontrato": C.copperD, "Sin clasificar": C.neutral };
const EMISIONES = Object.keys(COL_EMI);
const emi = (k) => (D.etiquetasEmision || {})[k] || k;
const frase = (k) => (D.frasesEmision || {})[k] || k;
// Las TRES vías, nunca «internas y externas»: la del cliente compromete el
// contrato y la del subcontrato la absorbe Besalco. Lo que vale 0 no se escribe.
const desg = (v) => [v.internas ? plural(v.internas, "interna", "internas") : null, v.cliente ? `${nf(v.cliente)} del cliente` : null,
  v.subcontrato ? `${nf(v.subcontrato)} de subcontrato` : null].filter(Boolean).join(" · ");

const PROY = D.orden.map((k) => ({ k, ...D.proyectos[k] }));
const OBRAS = PROY.filter((x) => x.obra);
const foco = PROY.slice().sort((a, b) => b.resumen.abiertas - a.resumen.abiertas)[0];
// Se compara contra las del CLIENTE, no contra el total de externas: sumarle
// las del subcontrato —que Besalco emite— falsearía la comparación.
const masExternas = OBRAS.filter((x) => x.resumen.cliente > x.resumen.internas);
const conMed = OBRAS.filter((x) => x.resumen.medianaCierre != null);
const rapido = conMed.slice().sort((a, b) => a.resumen.medianaCierre - b.resumen.medianaCierre)[0];
const lento = conMed.slice().sort((a, b) => b.resumen.medianaCierre - a.resumen.medianaCierre)[0];
const ANT = G.antiguedad || {}, viejas = (ANT["181-365 días"] || 0) + (ANT["Más de un año"] || 0), anioMas = ANT["Más de un año"] || 0;
const CIE = SEM.cierres || [], POS = SEM.posteriores || [];
const colC = (v) => (v >= 95 ? C.goodD : v >= 85 ? C.warnD : C.crit);
/** «Arqueros: 12 · Desaladora: 2 · otros: 4». Lo que no cabe se declara: una lista
 *  recortada en silencio no suma el total que tiene al lado. */
const agrupa = (a, f, n = 4) => {
  const o = Object.entries(a.reduce((m, x) => { const k = f(x); m[k] = (m[k] || 0) + 1; return m; }, {})).sort((x, y) => y[1] - x[1]);
  const ver = o.length <= n + 1 ? o : o.slice(0, n), resto = o.slice(ver.length).reduce((q, [, v]) => q + v, 0);
  return ver.map(([k, v]) => `${k}: ${nf(v)}`).concat(resto ? [`otros: ${nf(resto)}`] : []).join(" · ");
};
const sinCierres = (n) => (n ? plural(n, "cierre", "cierres") : "ningún cierre");
/** «2 de 4 fuera de plazo» · «los 12 fuera de plazo». */
const fueraDe = (v) => !v.atrasadas ? `${plural(v.abiertas, "abierto", "abiertos")} dentro de plazo`
  : v.atrasadas === v.abiertas ? (v.abiertas === 1 ? "el único abierto, fuera de plazo" : `los ${nf(v.abiertas)} abiertos fuera de plazo`) : `${nf(v.atrasadas)} de ${nf(v.abiertas)} abiertos fuera de plazo`;
// El log de MASA no trae responsable: no es que nadie lo tenga asignado.
const quien = (a) => a.responsable === "Sin asignar" && a.proy === "ARQUEROS" && a.emision === "Externa Cliente" ? "sin responsable en el log de MASA" : String(a.responsable).replace(/\s*\n\s*/g, " y ");
let s;

// =====================================================================
// Portada · consolidado
// =====================================================================
s = p.addSlide();
B.portada(s, "GESTIÓN DE CALIDAD", "No Conformidades", `${D.meta.descripcion} · ${OBRAS.length} proyectos y Oficina Central`,
  `${nf(R.total)} hallazgos levantados entre ${Q.rangoFechas[0]} y ${Q.rangoFechas[1]} (${PROY.map((x) => `${x.nombre} ${nf(x.resumen.total)}`).join(" · ")}).\n` +
  "Estado de cierre, origen, antigüedad de lo que sigue abierto y velocidad de corrección.",
  [[pct(R.cerradas, R.total), "Hallazgos cerrados"], [nf(R.abiertas), `Siguen abiertos · ${nf(R.atrasadas)} fuera de plazo`],
   [`${nf(R.medianaCierre)} días`, "Mediana de cierre"], [nf(Math.round(R.costo)), "UF declaradas"]], `Corte: ${D.meta.corteTexto}`);

// =====================================================================
// Resumen ejecutivo
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
B.cabeza(s, "Resumen ejecutivo", "Estado global de los cuatro frentes");
let y = B.tarjetas(s, [
  { t: "Cierre de hallazgos", p: pct(R.cerradas, R.total), v: `${nf(R.cerradas)}/${nf(R.total)}`, color: colC(pctN(R.cerradas, R.total)), barra: { pct: pctN(R.cerradas, R.total) }, d: plural(R.abiertas, "abierto", "abiertos") },
  { t: "Siguen abiertos", p: nf(R.abiertas), v: `de ${nf(R.total)} levantados`, color: R.abiertas ? C.crit : C.goodD, barra: { pct: pctN(R.abiertas, R.total) }, d: Object.entries(G.porEstatus || {}).map(([k, v]) => `${k}: ${nf(v)}`).join(" · ") || "Ninguno" },
  { t: "Fuera de plazo", p: nf(R.atrasadas), v: `de ${nf(R.abiertas)} abiertos`, color: R.atrasadas ? C.crit : C.goodD, barra: { pct: pctN(R.atrasadas, R.abiertas) }, d: `Pasaron los ${nf(Q.plazoRespuesta)} días de respuesta` },
  { t: "Autodetección", p: pc1(G.autodeteccion), v: `${nf(R.internas)}/${nf(R.internas + R.externas)} clasificados`, color: C.blue, barra: { pct: G.autodeteccion }, d: "Los levanta Besalco antes que el cliente o un subcontrato" },
  { t: "Costo declarado", p: `${nf(Math.round(R.costo))}`, v: "UF", color: C.copperT, barra: { pct: pctN(R.conCosto, R.total) }, d: `${nf(R.conCosto)} de ${nf(R.total)} informan el costo: la cifra es un piso` },
]);
B.lecturas(s, "Lectura del período", [
  R.abiertas ? [`${foco.nombre} concentra el pendiente.`, `${nf(foco.resumen.abiertas)} de los ${nf(R.abiertas)} hallazgos abiertos (${pct(foco.resumen.abiertas, R.abiertas)}).` +
    (masExternas.some((x) => x.k === foco.k) ? ` Es de los frentes donde el cliente levanta más de lo que detecta Besalco: ${nf(foco.resumen.cliente)} contra ${nf(foco.resumen.internas)}.` : "")]
    : ["No quedan hallazgos abiertos.", `Los ${nf(R.total)} levantados están cerrados.`],
  R.atrasadas ? [`${nf(R.atrasadas)} de los ${nf(R.abiertas)} abiertos pasaron el plazo de respuesta.`, `El plazo es de ${nf(Q.plazoRespuesta)} días desde la emisión. ${viejas ? `${nf(viejas)} llevan más de 180 días abiertos` + (anioMas ? ` y ${nf(anioMas)} de ellos, más de un año.` : ".") : "Ninguno supera los 180 días."}`] : null,
  [SEM.total ? `La semana trajo ${plural(SEM.total, "hallazgo nuevo", "hallazgos nuevos")} y ${sinCierres(CIE.length)}.` : CIE.length ? `La semana no trajo hallazgos nuevos y se ${CIE.length === 1 ? "cerró uno" : `cerraron ${nf(CIE.length)}`}.` : "La semana no trajo hallazgos nuevos ni cierres.",
   `Del ${SEM.desde} al ${SEM.hasta}` + (SEM.total ? `: ${Object.entries(SEM.porProyecto).map(([k, v]) => `${k} ${nf(v.total)}`).join(" · ")}` + (SEM.cliente ? `. ${SEM.cliente === 1 ? "Uno lo levantó" : `${nf(SEM.cliente)} los levantó`} el cliente.` : ".") : ".") + (POS.length ? ` Después de esa ventana se ${POS.length === 1 ? "emitió 1 más" : `emitieron ${nf(POS.length)} más`} (${agrupa(POS, (x) => x.proy)}), que ya ${POS.length === 1 ? "está" : "están"} en el total.` : "")],
].filter(Boolean), y + 0.2, 6.88);
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Semáforo por frente
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
// El titular nombra lo crítico como crítico: «requieren atención» para todos
// escondía un frente en rojo en la misma lámina.
const enEst = (c) => lista(PROY.filter((x) => (D.semaforo[x.k] || [])[0] === c).map((x) => x.nombre)), enCrit = enEst("crit"), enWarn = enEst("warn");
const titEst = enCrit && enWarn ? `${enCrit} en crítico; ${enWarn} en atención` : enCrit ? `${enCrit} en estado crítico` : enWarn ? `${enWarn} en atención` : "Los cuatro frentes están al día";
y = B.cabeza(s, "Estado por frente", titEst,
  "Crítico: más de 15 abiertos o cierre bajo 85% · Atención: más de 3 abiertos o cierre bajo 95% · Al día en caso contrario.");
const filaS = (n, sub, v, est) => [{ txt: n, sub, bold: true, size: 13 }, nf(v.total), nf(v.cerradas),
  { txt: pct(v.cerradas, v.total), bold: true, color: colC(pctN(v.cerradas, v.total)) }, { txt: nf(v.abiertas), bold: true, color: v.abiertas ? C.crit : C.ink2 },
  { txt: nf(v.atrasadas), color: v.atrasadas ? C.crit : C.ink2 }, nf(v.internas), { txt: nf(v.cliente), bold: v.cliente > v.internas, color: v.cliente > v.internas ? C.copperT : C.ink }, nf(v.subcontrato), nf(Math.round(v.costo)), est];
const fS = PROY.map((x) => { const e = D.semaforo[x.k] || ["warn", "Atención"]; return filaS(x.nombre, x.obra ? `${x.codigo} · ${x.cliente}` : "no es obra", x.resumen, { pastilla: e[1], color: COLOR_EST[e[0]] }); });
const tS = filaS(`Los ${OBRAS.length} proyectos`, "sin Oficina Central", OBRA, null); tS.total = true; fS.push(tS);
y = B.tabla(s, [{ t: "FRENTE", w: 2.5, al: "left" }, { t: "LEVANTADOS", w: 1 }, { t: "CERRADOS", w: 0.95 }, { t: "% CIERRE", w: 0.95 }, { t: "ABIERTOS", w: 0.9 }, { t: "FUERA DE PLAZO", w: 0.95 },
  { t: "INTERNAS", w: 0.9 }, { t: "DEL CLIENTE", w: 0.95 }, { t: "DE SUBCONTRATO", w: 1.15 }, { t: "COSTO UF", w: 0.9 }, { t: "ESTADO", w: 1.15, al: "center" }], fS, y, { rh: 0.62, pt: 13, ptSub: 10, y1: 5.6 });
B.lecturas(s, "Qué se ve en la tabla", [
  masExternas.length ? [`En ${lista(masExternas.map((x) => x.nombre))} el cliente levanta más de lo que detecta Besalco.`, masExternas.map((x) => `${x.nombre}: ${nf(x.resumen.cliente)} del cliente contra ${nf(x.resumen.internas)} internas`).join(" · ") + "."] : ["En ningún frente el cliente levanta más de lo que detecta Besalco.", ""],
  [`La mediana de cierre es de ${nf(R.medianaCierre)} días.`, `El hallazgo que más demoró tomó ${nf(R.maxCierre)}.` + (Q.sinEspecialidad ? ` ${plural(Q.sinEspecialidad, "hallazgo no declara", "hallazgos no declaran")} especialidad.` : "")],
], y + 0.2, 6.88);
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// La semana: qué entró, qué se cerró y qué viene
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
y = B.cabeza(s, "Novedades del período", SEM.total ? `${plural(SEM.total, "hallazgo nuevo", "hallazgos nuevos")} y ${sinCierres(CIE.length)} en la semana` : CIE.length ? `Sin hallazgos nuevos y ${plural(CIE.length, "cierre", "cierres")} en la semana` : "Una semana sin movimiento",
  `Semana informada: lunes ${SEM.desde} a domingo ${SEM.hasta}.` + (SEM.total ? ` ${desg(SEM)}; ${SEM.abiertas === SEM.total ? "siguen abiertos" : `${nf(SEM.abiertas)} siguen abiertos`}.` : ""));
const TD = SEM.tendencia, lblT = TD.map((w) => `${w.acumulada ? `${w.semanas} sem. previas` : `${w.desde} al ${w.hasta}`}  (${nf(w.total)})`);
s.addChart(p.ChartType.bar, [{ name: "Ya cerrados", labels: lblT, values: TD.map((w) => z(w.total - w.abiertas)) }, { name: "Aún abiertos", labels: lblT, values: TD.map((w) => z(w.abiertas)) }],
  { ...BARRAS, x: X0, y, w: 6.6, h: 2.45, chartColors: [C.blue, C.crit], title: "Hallazgos levantados por semana", catAxisLabelFontSize: 10, barGapWidthPct: 35 });
[["LEVANTADOS", SEM.total, SEM.total ? Object.entries(SEM.porProyecto).map(([e, v]) => `${e}: ${nf(v.total)}`).join("\n") : "Ninguno en la semana", SEM.total ? C.crit : C.goodD],
 ["CERRADOS", CIE.length, CIE.length ? agrupa(CIE, (x) => x.proy).replace(/ · /g, "\n") : "Ninguno en la semana", CIE.length ? C.goodD : C.ink2],
 ["EMITIDOS DESPUÉS", POS.length, POS.length ? `${agrupa(POS, (x) => x.proy)}. Se informan el próximo corte` : `Ninguno entre el ${SEM.hasta} y el corte`, POS.length ? C.warnD : C.ink2]].forEach(([t, n, d, c], i) => {
  const w = (12.83 - 7.25 - 0.28) / 3, x = 7.25 + i * (w + 0.14);
  B.caja(s, x, y, w, 2.45, C.white, { linea: "E1E7EE" }); B.caja(s, x, y, w, 0.06, c, { radio: 0 });
  B.T(s, t, { x: x + 0.14, y: y + 0.18, w: w - 0.24, h: 0.24, fontSize: 9.5, bold: true, color: C.ink2, charSpacing: 0.5 });
  B.T(s, nf(n), { x: x + 0.14, y: y + 0.5, w: w - 0.24, h: 0.75, fontFace: K.FH, fontSize: 40, bold: true, color: c, valign: "middle" });
  B.T(s, d, { x: x + 0.14, y: y + 1.36, w: w - 0.24, h: 1.0, fontSize: 10.5, color: C.ink2, valign: "top" });
});
y += 2.62;
// Si hay más filas de las que caben se dice en el título: nunca se recorta callado.
const movs = [...(SEM.detalle || []).map((x) => ["Levantado", x.fecha, x, C.crit]), ...CIE.map((x) => ["Cerrado", x.cierre, x, C.goodD]), ...POS.map((x) => ["Emitido después", x.fecha, x, C.warnD])];
const MAXM = 6;
if (movs.length) {
  B.T(s, "UNO A UNO" + (movs.length > MAXM ? ` · SE LISTAN ${MAXM} DE ${nf(movs.length)}; EL RESTO ESTÁ EN EL PANEL` : ""), { x: X0, y, w: 11, h: 0.24, fontSize: 10.5, bold: true, color: C.copperT, charSpacing: 1 });
  B.tabla(s, [{ t: "MOVIMIENTO", w: 1.35, al: "left" }, { t: "FECHA", w: 0.95, al: "left" }, { t: "FRENTE", w: 1.0, al: "left" }, { t: "N°", w: 1.25, al: "left" }, { t: "ORIGEN", w: 1.5, al: "left" }, { t: "DISCIPLINA", w: 1.2, al: "left" }, { t: "TÍTULO", w: 5.0, al: "left" }],
    movs.slice(0, MAXM).map(([t, f, x, c]) => [{ txt: t, bold: true, color: c }, f, x.proy, x.n || "—", emi(x.emision), corta(x.especialidad, 18), { txt: corta(x.titulo, 105), multi: true, size: 10 }]), y + 0.28, { rh: 0.42, pt: 10.5, y1: 6.88 });
}
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Origen y tipo del hallazgo
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
const viaCl = G.porEmision["Externa Cliente"] || { total: 0 };
y = B.cabeza(s, "Origen del hallazgo", viaCl.total > R.internas ? `El cliente levanta ${pct(viaCl.total, R.total)} de los hallazgos` : `Besalco detecta ${pc1(G.autodeteccion)} de los hallazgos`,
  "Interna es autodetección: la levanta Besalco antes que nadie. La externa la levanta el cliente, y compromete el contrato, o un subcontrato.");
const vias = EMISIONES.filter((k) => (G.porEmision[k] || {}).total > 0), hG = 2.5;
const lblP = PROY.map((x) => `${x.nombre}  (${nf(x.resumen.total)})`);
s.addChart(p.ChartType.bar, vias.map((k) => ({ name: emi(k), labels: lblP, values: PROY.map((x) => z((x.porEmision[k] || {}).total || 0)) })),
  { ...BARRAS, barGrouping: "percentStacked", x: X0, y, w: 7.0, h: hG, chartColors: vias.map((k) => COL_EMI[k]), title: "Por frente y vía de emisión · cada barra es el 100% del frente", catAxisLabelFontSize: 11, barGapWidthPct: 45, legendFontSize: 10 });
const tipos = Object.entries(G.porTipo).sort((a, b) => b[1].total - a[1].total), lblTp = tipos.map(([t, v]) => `${corta(t, 22)}  ${nf(v.total)}`);
s.addChart(p.ChartType.bar, [{ name: "Cerrados", labels: lblTp, values: tipos.map(([, v]) => z(v.cerradas)) }, { name: "Abiertos", labels: lblTp, values: tipos.map(([, v]) => z(v.abiertas)) }],
  { ...BARRAS, x: 7.65, y, w: 5.18, h: hG, chartColors: [C.blue, C.crit], title: "Por tipo", catAxisLabelFontSize: 10, barGapWidthPct: 45, legendFontSize: 10, dataLabelFormatCode: soloSi(minimoVisible(tipos[0][1].total, 3)) });
y += hG + 0.2;
const filV = vias.map((k) => { const v = G.porEmision[k]; return [{ txt: emi(k), bold: true, color: COL_EMI[k] }, nf(v.total), nf(v.cerradas), pct(v.cerradas, v.total), { txt: v.abiertas ? nf(v.abiertas) : "—", color: v.abiertas ? C.crit : C.ink2 }, { txt: v.atrasadas ? nf(v.atrasadas) : "—", color: v.atrasadas ? C.crit : C.ink2 }, v.promedioCierre == null ? "—" : `${nf(v.promedioCierre)} días`]; });
const fT = ["Todas las vías", nf(R.total), nf(R.cerradas), pct(R.cerradas, R.total), nf(R.abiertas), nf(R.atrasadas), R.promedioCierre == null ? "—" : `${nf(R.promedioCierre)} días`]; fT.total = true; filV.push(fT);
B.tabla(s, [{ t: "VÍA DE EMISIÓN", w: 1.75, al: "left" }, { t: "LEVANTADAS", w: 0.95 }, { t: "CERRADAS", w: 0.85 }, { t: "% CIERRE", w: 0.8 }, { t: "ABIERTAS", w: 0.8 }, { t: "FUERA DE PLAZO", w: 0.85 }, { t: "PROMEDIO A CIERRE", w: 1.0 }], filV, y, { ancho: 7.0, rh: 0.36, pt: 11.5, y1: 6.88 });
B.caja(s, 7.65, y, 5.18, 6.88 - y, C.navy);
B.T(s, "AUTODETECCIÓN POR PROYECTO", { x: 7.95, y: y + 0.18, w: 4.6, h: 0.24, fontSize: 11, bold: true, color: C.copperL, charSpacing: 1.2 });
OBRAS.forEach((x, i) => {
  const w = 4.7 / OBRAS.length;
  B.T(s, pc1(x.autodeteccion), { x: 7.95 + i * w, y: y + 0.55, w: w - 0.1, h: 0.5, fontFace: K.FH, fontSize: 25, bold: true, color: x.autodeteccion < 30 ? C.warnL : C.white, valign: "middle" });
  B.T(s, `${x.nombre}\n${nf(x.resumen.internas)} de ${nf(x.resumen.internas + x.resumen.externas)}`, { x: 7.95 + i * w, y: y + 1.07, w: w - 0.1, h: 0.42, fontSize: 10.5, color: C.ice, valign: "top" });
});
B.T(s, "Bajo 30% en ámbar: la mayoría de los hallazgos llega desde afuera.", { x: 7.95, y: y + 1.62, w: 4.6, h: 0.3, fontSize: 9.5, italic: true, color: C.blueL, valign: "top" });
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Antigüedad y velocidad de cierre
// =====================================================================
s = p.addSlide(); B.lienzo(s, false);
y = B.cabeza(s, "Lo que sigue abierto", R.abiertas ? `${nf(R.atrasadas)} de ${nf(R.abiertas)} abiertos están fuera de plazo` : "No quedan hallazgos abiertos",
  `Hay ${nf(Q.plazoRespuesta)} días para responder una NC desde que se emite; del día ${nf(Q.plazoRespuesta + 1)} en adelante corre atraso. Se mide sobre la emisión: ninguna fuente trae una fecha comprometida de cierre.`);
const COL_ANT = { "1-30 días": C.goodD, "31-90 días": C.blue, "91-180 días": C.warnD, "181-365 días": C.copperD, "Más de un año": C.crit };
const tr = Object.entries(ANT).filter(([, v]) => v > 0), conAb = PROY.filter((x) => x.resumen.abiertas).sort((a, b) => b.resumen.abiertas - a.resumen.abiertas);
if (tr.length) {
  const lb = conAb.map((x) => `${x.nombre}  (${nf(x.resumen.abiertas)})`);
  s.addChart(p.ChartType.bar, tr.map(([t]) => ({ name: t, labels: lb, values: conAb.map((x) => z((x.antiguedad || {})[t] || 0)) })),
    { ...BARRAS, x: X0, y, w: 7.0, h: 2.55, chartColors: tr.map(([t]) => COL_ANT[t]), title: `Antigüedad de los ${nf(R.abiertas)} abiertos, por frente`, catAxisLabelFontSize: 12, barGapWidthPct: 45 });
  const resp = agrupa(D.abiertas, quien, 3), est = agrupa(D.abiertas, (a) => a.estatus, 4);
  B.caja(s, 7.65, y, 5.18, 2.55, C.navy);
  B.T(s, "QUIÉN LOS TIENE Y EN QUÉ ESTÁN", { x: 7.95, y: y + 0.18, w: 4.6, h: 0.24, fontSize: 11, bold: true, color: C.copperL, charSpacing: 1.2 });
  const tq = [["Por estatus", est], ["Por responsable", resp], ["Por disciplina", agrupa(D.abiertas, (a) => a.especialidad, 4)]];
  tq.forEach(([a, b], i) => {
    B.T(s, a, { x: 7.95, y: y + 0.52 + i * 0.66, w: 4.6, h: 0.22, fontSize: 10.5, bold: true, color: C.white });
    B.T(s, b, { x: 7.95, y: y + 0.74 + i * 0.66, w: 4.6, h: 0.4, fontSize: K.cuerpo(b, 4.6, 0.4, 11, 8.5), color: C.ice, valign: "top" });
  });
  y += 2.75;
}
const mej = rapido ? rapido.resumen.medianaCierre : null;
B.T(s, "VELOCIDAD DE CIERRE POR FRENTE", { x: X0, y, w: 8, h: 0.24, fontSize: 11, bold: true, color: C.copperT, charSpacing: 1.2 });
B.tabla(s, [{ t: "FRENTE", w: 2.2, al: "left" }, { t: "CERRADOS", w: 1.0 }, { t: "MEDIANA", w: 1.0 }, { t: "PROMEDIO", w: 1.0 }, { t: "EL MÁS LENTO", w: 1.1 }, { t: "ABIERTOS", w: 0.9 }, { t: "LECTURA", w: 4.6, al: "left" }], PROY.map((x) => {
  const v = x.resumen, veces = v.medianaCierre && mej ? v.medianaCierre / mej : null, dd = (n) => (n == null ? "—" : `${nf(n)} días`);
  const l = [x === rapido ? "El más rápido de los proyectos" : veces >= 2 && x.obra ? `Demora ${K.pc(Math.round(veces * 10) / 10).replace("%", "")} veces lo que ${rapido.nombre}` : null, v.abiertas ? fueraDe(v) : "sin pendientes"].filter(Boolean).join("; ");
  return [{ txt: x.nombre, bold: true }, nf(v.cerradas), dd(v.medianaCierre), dd(v.promedioCierre), dd(v.maxCierre), { txt: nf(v.abiertas), color: v.abiertas ? C.crit : C.ink2 }, { txt: l.charAt(0).toUpperCase() + l.slice(1), color: v.abiertas ? C.crit : C.ink2 }];
}), y + 0.28, { rh: 0.38, pt: 11.5, y1: 6.88 });
B.footer(s, false, CAP, "consolidado");

// =====================================================================
// Costo mensual por disciplina
// =====================================================================
// El monto se imputa al mes en que se LEVANTÓ la NC: la fuente no registra una
// fecha propia del costo. La cobertura va EN la lámina: sin ella, un mes en
// blanco se lee «no costó» cuando lo que dice es «nadie lo declaró».
// Oficina Central incluida, como en el resto del consolidado y en el panel: sin
// ella la lámina contaba 515 hallazgos y el panel 519.
const CM = Object.entries(D.global.costoMes || {}).sort((a, b) => a[0].localeCompare(b[0]));
const desdeM = CM.findIndex(([, v]) => v.costo > 0);
if (desdeM >= 0) {
  s = p.addSlide(); B.lienzo(s, false);
  const MES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
  const rot = (m, sep) => `${MES[+m.slice(5, 7) - 1]}${sep}${m.slice(2, 4)}`;
  // La matriz crece un mes por corte y llegó a salirse de la lámina: con 26
  // meses, noviembre y diciembre quedaban cortados. Ahora se muestran los
  // últimos MAXC uno a uno y los anteriores se suman en una columna «antes».
  const MAXC = 18, todos = CM.slice(desdeM), corte = Math.max(0, todos.length - MAXC), antes = todos.slice(0, corte), ult = todos.slice(corte);
  const col = (gr) => gr.reduce((o, [, v]) => { o.costo += v.costo; o.total += v.total; o.conMonto += v.conMonto; o.enCero = (o.enCero || 0) + v.enCero; o.sinDeclarar = (o.sinDeclarar || 0) + v.sinDeclarar; Object.entries(v.porEspecialidad).forEach(([e, c]) => { o.porEspecialidad[e] = (o.porEspecialidad[e] || 0) + c; }); return o; }, { costo: 0, total: 0, conMonto: 0, porEspecialidad: {} });
  const cols = [...(antes.length ? [[`hasta\n${rot(antes[antes.length - 1][0], " ")}`, col(antes)]] : []), ...ult.map(([m, v]) => [rot(m, "\n"), v])];
  const TT = col(todos), orden = Object.entries(TT.porEspecialidad).sort((a, b) => b[1] - a[1]), TOPN = 8, tops = orden.slice(0, TOPN).map(([e]) => e);
  let seco = 0; for (let i = todos.length - 1; i >= 0 && !todos[i][1].conMonto; i--) seco++;
  const pico = todos.slice().sort((a, b) => b[1].costo - a[1].costo)[0];
  y = B.cabeza(s, "Costo de la no conformidad", `${nf(Math.round(TT.costo))} UF declaradas, y es un piso`,
    `Entre ${rot(todos[0][0], "-")} y ${rot(todos[todos.length - 1][0], "-")}, solo ${nf(TT.conMonto)} de ${nf(TT.total)} hallazgos traen un monto. Se imputa al mes en que se levantó cada uno, porque la fuente no registra la fecha del costo.`);
  const CORTES = [50, 200, 500, 1500], nivel = (v) => (v <= 0 ? -1 : CORTES.filter((c) => v >= c).length);
  const RAMPA = [{ f: "BFDBFE", t: C.ink }, { f: "93C5FD", t: C.ink }, { f: "60A5FA", t: C.ink }, { f: "2E6FB5", t: C.white }, { f: "1E3A8A", t: C.white }];
  const wD = 2.05, wT = 0.75, wA = antes.length ? 0.6 : 0, wM = (ANCHO - wD - wT - wA) / ult.length;
  const celda = (v, bold) => { const k = nivel(v), c = k < 0 ? { f: "EFF2F6", t: C.steel } : RAMPA[k]; return { text: k < 0 ? "" : nf(Math.round(v)), options: { fill: { color: c.f }, color: c.t, bold: !!bold } }; };
  const enc = (t, al) => ({ text: t, options: { fill: { color: C.paper }, color: C.ink2, bold: true, fontSize: 8.5, align: al || "center", valign: "bottom" } });
  const rtl = (t, b) => ({ text: t, options: { fill: { color: C.paper }, color: C.ink, bold: !!b, align: "left", fontSize: 9.5 } });
  const tot = (t, dark) => ({ text: t, options: { fill: { color: dark ? C.navy : C.white }, color: dark ? C.white : C.ink, bold: true, align: "right" } });
  const otr = (v) => Object.entries(v.porEspecialidad).filter(([e]) => !tops.includes(e)).reduce((a, b) => a + b[1], 0);
  const filas = [[enc("DISCIPLINA", "left"), ...cols.map(([t]) => enc(t)), enc("TOTAL UF", "right")],
    ...tops.map((e) => [rtl(e), ...cols.map(([, v]) => celda(v.porEspecialidad[e] || 0)), tot(nf(Math.round(TT.porEspecialidad[e])))]),
    ...(orden.length > TOPN ? [[rtl(`Otras (${orden.length - TOPN})`), ...cols.map(([, v]) => celda(otr(v))), tot(nf(Math.round(otr(TT))))]] : []),
    [rtl("TOTAL DEL MES", true), ...cols.map(([, v]) => celda(v.costo, true)), tot(nf(Math.round(TT.costo)), true)],
    [{ text: "Con monto / levantadas", options: { fill: { color: C.paper }, color: C.ink2, align: "left", fontSize: 8.5 } },
     ...cols.map(([, v]) => ({ text: `${v.conMonto}/${v.total}`, options: { fill: { color: C.paper }, fontSize: 8, color: v.conMonto ? C.ink2 : C.crit, bold: !v.conMonto } })),
     { text: `${nf(TT.conMonto)}/${nf(TT.total)}`, options: { fill: { color: C.paper }, color: C.ink2, fontSize: 8.5, bold: true, align: "right" } }]];
  const rh = 0.27;
  s.addTable(filas, { x: X0, y, w: ANCHO, colW: [wD, ...(antes.length ? [wA] : []), ...ult.map(() => wM), wT], rowH: rh, fontFace: K.FT, fontSize: 9, align: "center", valign: "middle", border: { type: "solid", pt: 1, color: C.paper }, margin: 0.02 });
  y += rh * filas.length + 0.38;
  B.T(s, "UF POR CELDA", { x: X0, y, w: 1.1, h: 0.22, fontSize: 8.5, bold: true, color: C.ink2, charSpacing: 0.6, valign: "middle" });
  RAMPA.forEach((c, i) => { const x = 1.7 + i * 1.25;
    B.caja(s, x, y + 0.04, 0.15, 0.15, c.f, { radio: 0 });
    B.T(s, i === 0 ? `menos de ${nf(CORTES[0])}` : i === RAMPA.length - 1 ? `${nf(CORTES[i - 1])} o más` : `${nf(CORTES[i - 1])} a ${nf(CORTES[i] - 1)}`, { x: x + 0.21, y, w: 1.0, h: 0.23, fontSize: 9, color: C.ink2, valign: "middle" }); });
  y += 0.38;
  // «Declara 0» y «casilla vacía» van con la misma jerarquía: esa diferencia es
  // la que decide si la cifra es el costo del período o solo su piso.
  [[TT.conMonto, "declaran un monto", C.blue], [TT.enCero, "declaran 0: afirman que no costó", C.neutral], [TT.sinDeclarar, "dejan la casilla vacía: no se sabe", C.crit]].forEach(([n, t, c], i) => {
    const x = X0 + i * 4.15;
    B.caja(s, x, y, 0.05, 0.6, c, { radio: 0 });
    B.T(s, nf(n), { x: x + 0.17, y: y - 0.01, w: 0.95, h: 0.62, fontFace: K.FH, fontSize: 23, bold: true, color: C.ink, valign: "middle" });
    B.T(s, t, { x: x + 1.05, y, w: 2.9, h: 0.6, fontSize: 11, color: C.ink2, valign: "middle" });
  });
  B.T(s, (pico ? `El mes más caro es ${rot(pico[0], "-")}, con ${nf(Math.round(pico[1].costo))} UF. ` : "") + (seco > 1 ? `Los últimos ${nf(seco)} meses no traen ningún monto: es «sin declarar», no «sin costo».` : ""),
    { x: X0, y: y + 0.72, w: ANCHO, h: 0.26, fontSize: 10.5, italic: true, color: C.ink2, valign: "middle" });
  B.footer(s, false, CAP, "consolidado");
}

// =====================================================================
// Foco de gestión
// =====================================================================
s = p.addSlide(); B.lienzo(s, true);
y = B.cabeza(s, "Foco de gestión", "Dónde poner el esfuerzo esta semana", null, true);
// Los de más de 180 días van en fila propia solo si NO están ya en la de
// «listos para revisión»: si no, el mismo hallazgo se pedía dos veces.
const AB = D.abiertas, esperan = AB.filter((a) => /listo para/i.test(a.estatus)), v180 = AB.filter((a) => (a.dias || 0) > 180 && !esperan.includes(a));
const bes = AB.filter((a) => !/listo para/i.test(a.estatus)), resto = bes.filter((a) => !a.atrasada);
const bajaA = OBRAS.slice().sort((a, b) => a.autodeteccion - b.autodeteccion)[0], altaA = OBRAS.slice().sort((a, b) => b.autodeteccion - a.autodeteccion)[0];
// Último día para responder el abierto en plazo que vence primero.
const vence = resto.length ? (() => { const f = (x) => new Date(x.creada.split("-").reverse().join("-") + "T12:00:00Z"), m = new Date(Math.min(...resto.map(f))); m.setUTCDate(m.getUTCDate() + Q.plazoRespuesta); return m.toISOString().slice(0, 10).split("-").reverse().join("-"); })() : null;
const lin = (a) => `${agrupa(a, (x) => x.proyNombre)}\n${agrupa(a, (x) => x.especialidad, 4)}`;
B.foco(s, [
  { n: bes.length - resto.length, orden: 1, color: C.critL, t: "abiertos fuera de plazo que dependen de Besalco", d: `Pasaron los ${nf(Q.plazoRespuesta)} días de respuesta y todavía requieren trabajo o respuesta.`, donde: lin(bes.filter((a) => a.atrasada)) },
  { n: esperan.length, orden: 2, color: C.warnL, t: "listos para revisión: pedir el cierre al cliente", d: `El trabajo está hecho y falta el visto bueno.` + (esperan.some((a) => a.dias > 180) ? ` ${nf(esperan.filter((a) => a.dias > 180).length)} llevan más de 180 días abiertos.` : ""), donde: lin(esperan) },
  { n: resto.length, orden: 3, color: C.blueL, t: resto.length === 1 ? "abierto dentro de plazo" : "abiertos dentro de plazo", d: vence ? `El plazo del más antiguo termina el ${vence}: después de esa fecha se suma al atraso.` : "", donde: lin(resto) },
  { n: v180.length, orden: 4, color: C.copperL, t: "hallazgos con más de 180 días abiertos", d: `Es deuda antigua que no se cierra sola` + (anioMas ? `; ${nf(anioMas)} ${anioMas === 1 ? "supera" : "superan"} el año.` : "."), donde: `${agrupa(v180, (x) => x.proyNombre)}\nResponsable: ${agrupa(v180, quien, 2)}` },
], y, bajaA && bajaA.autodeteccion < 30 ? `De fondo: ${bajaA.nombre} detecta por su cuenta ${pc1(bajaA.autodeteccion)} de sus hallazgos, contra ${pc1(altaA.autodeteccion)} de ${altaA.nombre}. Lo que no se detecta adentro llega como NC del cliente.` : "");
B.footer(s, true, CAP, "consolidado");

// =====================================================================
// POR PROYECTO
// =====================================================================
OBRAS.forEach((X, idx) => {
  const v = X.resumen, W = X.semana, cie = W.cierres || [], pos = W.posteriores || [], nEsp = Object.keys(X.porEspecialidad).length;
  const abX = D.abiertas.filter((a) => a.proy === X.k), vX = ((X.antiguedad || {})["181-365 días"] || 0) + ((X.antiguedad || {})["Más de un año"] || 0);
  const semTxt = [W.total ? plural(W.total, "hallazgo nuevo", "hallazgos nuevos") : "sin hallazgos nuevos", cie.length ? plural(cie.length, "cierre", "cierres") : "sin cierres", pos.length ? `${nf(pos.length)} ${pos.length === 1 ? "emitido" : "emitidos"} después de la ventana` : null].filter(Boolean).join(" · ");

  s = p.addSlide();
  B.portada(s, `PROYECTO ${String(idx + 1).padStart(2, "0")}${X.codigo && X.codigo !== "—" ? " · " + X.codigo : ""}`, X.nombre, `${X.cliente} · ${D.meta.descripcion}`,
    `${nf(v.total)} hallazgos levantados · ${desg(v)} · ${nf(nEsp)} especialidades.\nSemana del ${W.desde} al ${W.hasta}: ${semTxt}.`,
    [[pct(v.cerradas, v.total), "Hallazgos cerrados"], [nf(v.abiertas), v.abiertas ? `Siguen abiertos · ${nf(v.atrasadas)} fuera de plazo` : "Siguen abiertos"],
     [v.medianaCierre == null ? "—" : `${nf(v.medianaCierre)} días`, "Mediana de cierre"], [pc1(X.autodeteccion), "Autodetección"]], `Corte: ${D.meta.corteTexto}`);

  // ---------------- estado ----------------
  s = p.addSlide(); B.lienzo(s, false);
  B.cabeza(s, `${X.nombre} · Estado de los hallazgos`, v.abiertas ? `${pct(v.cerradas, v.total)} cerrado, ${plural(v.abiertas, "hallazgo abierto", "hallazgos abiertos")}` : `Los ${nf(v.total)} hallazgos están cerrados`);
  let yy = B.tarjetas(s, [
    { t: "Hallazgos levantados", p: nf(v.total), v: `${nf(v.cerradas)} cerrados`, color: C.blue, d: desg(v) },
    { t: "Cierre", p: pct(v.cerradas, v.total), v: `${nf(v.cerradas)}/${nf(v.total)}`, color: colC(pctN(v.cerradas, v.total)), barra: { pct: pctN(v.cerradas, v.total) }, d: `Los ${OBRAS.length} proyectos: ${pct(OBRA.cerradas, OBRA.total)}` },
    { t: "Siguen abiertos", p: nf(v.abiertas), v: v.abiertas ? `${nf(v.atrasadas)} fuera de plazo` : "ninguno", color: v.abiertas ? C.crit : C.goodD, d: Object.entries(X.porEstatus || {}).map(([k, n]) => `${k}: ${nf(n)}`).join(" · ") || "Sin pendientes al corte" },
    { t: "Velocidad de cierre", p: v.medianaCierre == null ? "—" : nf(v.medianaCierre), v: "días de mediana", color: C.copperT, d: v.maxCierre == null ? "" : `El más lento tomó ${nf(v.maxCierre)} días` },
    { t: "La semana", p: `${nf(W.total)} / ${nf(cie.length)}`, v: "nuevos / cerrados", color: W.total > cie.length ? C.crit : cie.length ? C.goodD : C.neutral, d: `Del ${W.desde.slice(0, 5)} al ${W.hasta.slice(0, 5)}` + (pos.length ? ` · ${nf(pos.length)} más después` : "") },
  ]) + 0.2;
  const esp = Object.entries(X.porEspecialidad).sort((a, b) => b[1].total - a[1].total).slice(0, 8), mx = esp[0][1].total, hG2 = 6.88 - yy;
  const lE = esp.map(([e, w]) => `${corta(e, 18)}  ${nf(w.total)}`);
  s.addChart(p.ChartType.bar, [{ name: "Cerrados", labels: lE, values: esp.map(([, w]) => z(w.cerradas)) }, { name: "Abiertos", labels: lE, values: esp.map(([, w]) => z(w.abiertas)) }],
    { ...BARRAS, x: X0, y: yy, w: 7.9, h: hG2, chartColors: [C.blue, C.crit], title: nEsp > 8 ? `Las 8 especialidades con más hallazgos, de ${nf(nEsp)}` : "Hallazgos por especialidad", catAxisLabelFontSize: 10.5, barGapWidthPct: 35, dataLabelFormatCode: soloSi(minimoVisible(mx, 5.6)) });
  B.caja(s, 8.6, yy, 4.23, hG2, C.navy);
  B.T(s, "QUIÉN LOS LEVANTA", { x: 8.85, y: yy + 0.16, w: 3.7, h: 0.24, fontSize: 11, bold: true, color: C.copperL, charSpacing: 1.2 });
  const eV = EMISIONES.filter((k) => (X.porEmision[k] || {}).total > 0), rE = Math.min(0.56, (hG2 - 1.05) / eV.length);
  eV.forEach((k, i) => { const e = X.porEmision[k], ye = yy + 0.52 + i * rE;
    B.T(s, emi(k), { x: 8.85, y: ye, w: 1.95, h: 0.26, fontSize: 11.5, color: C.ice, valign: "middle" });
    B.T(s, e.abiertas ? plural(e.abiertas, "abierto", "abiertos") : "", { x: 10.7, y: ye, w: 0.95, h: 0.26, fontSize: 10, color: C.warnL, align: "right", valign: "middle" });
    B.T(s, nf(e.total), { x: 11.7, y: ye, w: 0.88, h: 0.26, fontFace: K.FH, fontSize: 15, bold: true, color: C.white, align: "right", valign: "middle" });
    B.caja(s, 8.85, ye + 0.3, 3.73, 0.07, C.navy3, { radio: 0 }); B.caja(s, 8.85, ye + 0.3, Math.max(0.03, 3.73 * e.total / v.total), 0.07, k === "Interna BSMT" ? C.blueL : k === "Externa Cliente" ? C.warnL : C.copperL, { radio: 0 }); });
  B.T(s, `Autodetección ${pc1(X.autodeteccion)} · módulo ${pc1(G.autodeteccion)}`, { x: 8.85, y: yy + hG2 - 0.42, w: 3.73, h: 0.28, fontSize: 11, bold: true, color: C.white, valign: "middle" });
  B.footer(s, false, CAP, X.nombre);

  // ---------------- pendiente y movimiento ----------------
  if (!abX.length && !W.total && !cie.length && !pos.length) return;
  s = p.addSlide(); B.lienzo(s, false);
  yy = B.cabeza(s, `${X.nombre} · Pendiente y movimiento`, abX.length ? `${plural(abX.length, "hallazgo abierto", "hallazgos abiertos")}, ${v.atrasadas === abX.length ? (v.atrasadas === 1 ? "fuera" : "todos fuera") : v.atrasadas ? nf(v.atrasadas) + " fuera" : "ninguno fuera"} de plazo` : "Sin hallazgos abiertos; esto se movió en la semana",
    `Semana del ${W.desde} al ${W.hasta}: ${semTxt}.` + (vX ? ` ${nf(vX)} de los abiertos superan los 180 días.` : ""));
  const mv = [...(W.detalle || []).map((x) => ["Nuevo", x.fecha, x, C.crit]), ...cie.map((x) => ["Cerrado", x.cierre, x, C.goodD])];
  const yCorte = mv.length ? 6.88 - 0.62 - 0.42 * Math.min(mv.length, 3) : 6.88;
  if (abX.length) {
    const cabe = Math.max(3, Math.floor((yCorte - yy - 0.6) / 0.36)), l = abX.slice(0, cabe);
    yy = B.tabla(s, [{ t: "N°", w: 0.95, al: "left" }, { t: "ORIGEN", w: 1.4, al: "left" }, { t: "DISCIPLINA", w: 1.15, al: "left" }, { t: "RESPONSABLE", w: 1.75, al: "left" }, { t: "ESTATUS", w: 1.4, al: "left" }, { t: "DÍAS ABIERTO", w: 0.75 }, { t: "TÍTULO", w: 4.9, al: "left" }],
      l.map((a) => [{ txt: a.n || "—", bold: true }, { txt: emi(a.emision), color: a.origen === "Interna" ? C.blue : C.copperT }, corta(a.especialidad, 18), { txt: corta(String(a.responsable).replace(/\s*\n\s*/g, " "), 44), multi: true }, a.estatus,
        { txt: nf(a.dias), bold: true, color: a.dias > 180 ? C.crit : a.atrasada ? C.warnD : C.ink }, { txt: corta(a.titulo, 110), multi: true, size: 10 }]), yy, { rh: 0.5, pt: 10.5, y1: abX.length > cabe ? yCorte - 0.3 : yCorte - 0.05 });
    B.T(s, (abX.length > cabe ? `Se listan los ${nf(cabe)} más antiguos de ${nf(abX.length)}; el resto está en el panel. ` : "") + "Días en rojo: más de 180. En ámbar: fuera de plazo.", { x: X0, y: yy + 0.04, w: 11, h: 0.24, fontSize: 9.5, italic: true, color: C.ink2, valign: "middle" });
    yy += 0.38;
  }
  if (mv.length) {
    B.T(s, "LO QUE SE MOVIÓ EN LA SEMANA" + (mv.length > 3 ? ` · 3 DE ${nf(mv.length)}` : ""), { x: X0, y: yy, w: 9, h: 0.24, fontSize: 10.5, bold: true, color: C.copperT, charSpacing: 1 });
    B.tabla(s, [{ t: "", w: 0.95, al: "left" }, { t: "FECHA", w: 1.0, al: "left" }, { t: "N°", w: 1.3, al: "left" }, { t: "DISCIPLINA", w: 1.3, al: "left" }, { t: "TARDÓ", w: 0.9 }, { t: "TÍTULO", w: 6.9, al: "left" }],
      mv.slice(0, 3).map(([t, f, x, c]) => [{ txt: t, bold: true, color: c }, f, x.n || "—", corta(x.especialidad, 18), x.dias == null || t === "Nuevo" ? "—" : `${nf(x.dias)} días`, { txt: corta(x.titulo, 120), multi: true, size: 10 }]), yy + 0.22, { rh: 0.4, pt: 10.5, y1: 6.9 });
  }
  B.footer(s, false, CAP, X.nombre);
});
console.log(`Láminas: ${B.laminas()} (consolidado + ${OBRAS.length} proyectos).`);

// =====================================================================
// Se escribe la PPT y se embebe en index.html para que el panel la ofrezca
// con el botón «Descargar Informe» sin depender de archivos sueltos.
// =====================================================================
const MARCA_INI = "<!-- === PPT:INICIO ===";
const MARCA_FIN = "<!-- === PPT:FIN === -->";

// Reemplaza un bloque marcado dentro de index.html. Devuelve el texto nuevo, o
// el original si las marcas no están (nunca deja el archivo a medias).
function reemplazar(txt, ini, fin, contenido) {
  const i = txt.indexOf(ini), f = txt.indexOf(fin);
  if (i === -1 || f === -1 || f < i) {
    console.log(`Aviso: no se encontraron las marcas ${ini.slice(9)} en index.html.`);
    return txt;
  }
  return txt.slice(0, i) + contenido + txt.slice(f);
}

// Los dos logos viajan embebidos en el panel: la versión blanca para el fondo
// oscuro y la de color para el modo claro. Se buscan igual que el de la PPT.
function bloqueLogos() {
  const uri = (f) => {
    const r = [path.join(AQUI, f), path.join(AQUI, "..", "panel_control_TOP_P1", f)]
      .find((x) => fs.existsSync(x));
    return r ? "data:image/png;base64," + fs.readFileSync(r).toString("base64") : null;
  };
  const L = { blanco: uri("besalco_logo_blanco.png"), color: uri("besalco_logo.png") };
  if (!L.blanco && !L.color) console.log("Aviso: no se encontró ningún logo para embeber.");
  return "<!-- === LOGO:INICIO === (logos embebidos por gen_ppt.js — no editar a mano) -->\n" +
    "<script>\nconst LOGOS = " + JSON.stringify(L) + ";\n<\/script>\n";
}

function embeber(archivo) {
  const html = path.join(AQUI, "index.html");
  if (!fs.existsSync(html)) {
    console.log("Aviso: no se encontró index.html; la PPT quedó solo como archivo.");
    return;
  }
  let txt = fs.readFileSync(html, "utf8");
  txt = reemplazar(txt, "<!-- === LOGO:INICIO ===", "<!-- === LOGO:FIN === -->", bloqueLogos());
  const bin = fs.readFileSync(archivo);
  // El nombre del archivo descargado lleva el corte en DDMMAA, para no pisar
  // informes de semanas distintas en la carpeta de descargas de quien lo abra.
  const [dd, mm, aaaa] = String(D.meta.corteTexto || "").split("-");
  const meta = {
    nombre: `Panel_NC_${dd && mm && aaaa ? dd + mm + aaaa.slice(2) : "actual"}.pptx`,
    corte: D.meta.corteTexto,
    laminas: B.laminas(),
    peso: `${(bin.length / 1024 / 1024).toFixed(1)} MB`,
    b64: bin.toString("base64"),
  };
  const bloque = MARCA_INI + " (la PPT del corte, embebida por gen_ppt.js — no editar a mano) -->\n" +
    "<script>\nconst PPTX = " + JSON.stringify(meta) + ";\n<\/script>\n";
  fs.writeFileSync(html, reemplazar(txt, MARCA_INI, MARCA_FIN, bloque), "utf8");
  console.log(`Informe y logos embebidos en index.html (${meta.nombre} · ${meta.laminas} láminas · ${meta.peso}).`);
}

const salida = path.join(AQUI, "Panel_No_Conformidades.pptx");
p.writeFile({ fileName: salida })
  .then((f) => { console.log("PPT generada:", f); embeber(salida); })
  .catch((e) => { console.error(e); process.exit(1); });
