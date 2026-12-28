/*
 * Base común de los tres mazos de la suite: Protocolos, Cierre QAQC y No
 * Conformidades.
 *
 * Por qué existe
 * --------------
 * Los tres generadores copiaban los mismos ayudantes y los mismos errores: el
 * logo azul sobre fondo azul y tapado por un círculo, el número rojo aunque
 * dijera 100%, la pastilla de estado fuera de la tabla. Peor: las cajas de
 * texto tenían alto fijo y nadie medía el texto, así que al crecer una frase se
 * montaba sobre la de abajo sin que ningún chequeo lo viera.
 *
 * Aquí el texto SE MIDE antes de ubicarlo. `ppt_metricas.json` trae el ancho de
 * cada carácter de Calibri y Cambria; con eso se sabe cuántas líneas ocupa y lo
 * que va debajo se corre lo que haga falta. `verificar_suite.py` usa el mismo
 * archivo, de modo que generador y verificador miden igual.
 *
 * Rejilla: contenido entre x=0,50 y x=12,83 (12,33 de ancho); el pie empieza en
 * y=7,08 y nada de contenido pasa de 6,95.
 */
const fs = require("fs");
const path = require("path");
const M = JSON.parse(fs.readFileSync(path.join(__dirname, "ppt_metricas.json"), "utf8"));

const FT = "Calibri", FH = "Cambria";
const X0 = 0.5, X1 = 12.83, ANCHO = X1 - X0;

const C = {
  navy: "12233B", navy2: "1B3252", navy3: "28456C", steel: "6E8CA8", ice: "DCE6F0",
  paper: "F4F6F9", white: "FFFFFF", ink: "1A2433", ink2: "56606E", linea: "D9DFE6",
  copper: "C87A32", copperL: "E3A55B", copperT: "A8611F",
  good: "2E9E5B", goodD: "1F7A44", goodL: "7FD6A2",
  warn: "E0A32E", warnD: "9A6B0F", warnL: "F0C05A",
  crit: "C0392B", critL: "F08A7E",
  blue: "2E6FB5", blueL: "9DBDE0", track: "D9DFE6", neutral: "5B6B7C",
  blueM: "3A6FA8", copperD: "8A5520",
};

// ---------- formato ----------
const nf = (n) => (n || 0).toLocaleString("es-CL");
const pctN = (a, b) => (b ? Math.round((1000 * a) / b) / 10 : 0);
/** Coma decimal SIEMPRE: «91.3%» y «0,3%» convivían en la misma lámina. */
const pc = (v) => Number(v).toLocaleString("es-CL") + "%";
const pct = (a, b) => pc(pctN(a, b));
/** «1 subsistema» · «5 subsistemas»: evita «1 facilities» y «1 levantados». */
const plural = (n, uno, muchos) => `${nf(n)} ${n === 1 ? uno : muchos}`;
const corta = (t, n) => {
  const v = String(t || "").trim();
  return v.length > n ? v.slice(0, n - 1).trimEnd() + "…" : v;
};
const signo = (d) => (d > 0 ? "+" : d < 0 ? "−" : "") + nf(Math.abs(d));
const lista = (a) => a.length < 2 ? a.join("") : a.slice(0, -1).join(", ") + " y " + a[a.length - 1];
/** Los valores 0 no se dibujan: PowerPoint imprime un «0» pegado al eje. */
const z = (v) => (v > 0 ? v : null);

// ---------- medición de texto ----------
/** Ancho en pulgadas de una línea. */
function ancho(txt, pt, o = {}) {
  const t = M[(o.fuente || FT) + (o.bold ? "-b" : "")];
  let w = 0;
  for (const ch of String(txt)) w += (t[ch] !== undefined ? t[ch] : 560);
  return (w / 1000) * pt / 72 + (o.esp || 0) * String(txt).length / 72;
}
/** Cuántas líneas ocupa un texto en una caja de `w` pulgadas. `tramos` permite
 *  mezclar negrita y normal en el mismo párrafo. */
function lineas(tramos, pt, w, o = {}) {
  const tr = typeof tramos === "string" ? [{ t: tramos, b: o.bold }] : tramos;
  let n = 1, x = 0;
  const esp = ancho(" ", pt, o);
  // 1,5% de margen: el motor de PowerPoint corta un poco antes que la suma.
  const lim = w * 0.985;
  tr.forEach(({ t, b }) => String(t).split("\n").forEach((par, i) => {
    if (i) { n++; x = 0; }
    par.split(/ +/).filter(Boolean).forEach((pal) => {
      const wp = ancho(pal, pt, { ...o, bold: b });
      if (x && x + esp + wp > lim) { n++; x = wp; } else x += (x ? esp : 0) + wp;
    });
  }));
  return n;
}
/** Alto en pulgadas que ocupa un texto. */
const alto = (tramos, pt, w, o = {}) => lineas(tramos, pt, w, o) * (o.linea || pt * 1.22) / 72;
/** El cuerpo más grande, entre `max` y `min`, con que el texto cabe en la caja. */
function cuerpo(tramos, w, h, max, min, o = {}) {
  for (let pt = max; pt > min; pt -= 0.5) if (alto(tramos, pt, w, o) <= h) return pt;
  return min;
}

/** Color de una cifra de avance según su estado, no según su posición en la
 *  lámina: «100%» de cierre salía en rojo porque la cuarta tarjeta era roja. */
const colorAvance = (pctv, atrasados) =>
  pctv >= 100 && !atrasados ? C.goodD
    : atrasados ? (pctv < 90 ? C.crit : C.warnD)
      : pctv < 50 ? C.crit : pctv < 80 ? C.warnD : C.blue;
const COLOR_EST = { good: C.goodD, warn: C.warnD, crit: C.crit, nd: C.neutral };

/** Cada lectura elige su titular según la cifra. La última variante es la de
 *  respaldo y va con `cuando: true`. */
const lectura = (variantes) => {
  const v = variantes.find((x) => x.cuando) || variantes[variantes.length - 1];
  return [v.h, v.d];
};

// Etiquetas de los gráficos: número blanco sobre segmentos de ≥4,5:1.
const ETIQ = { showValue: true, dataLabelPosition: "ctr", dataLabelFontFace: FT,
  dataLabelFontSize: 11, dataLabelColor: "FFFFFF", dataLabelFontBold: true };
const BARRAS = {
  barDir: "bar", barGrouping: "stacked", ...ETIQ,
  titleFontFace: FT, titleFontSize: 13, titleColor: C.ink, showTitle: true,
  showLegend: true, legendPos: "b", legendFontFace: FT, legendFontSize: 11, legendColor: C.ink2,
  catAxisLabelFontFace: FT, catAxisLabelColor: C.ink, catAxisLabelFontBold: true,
  catAxisLineShow: false, catAxisOrientation: "maxMin",
  valAxisHidden: true, valAxisLineShow: false,
  valGridLine: { style: "none" }, catGridLine: { style: "none" },
  chartArea: { fill: { color: C.white } },
};
/** Un segmento más angosto que su número lo dibuja encima del vecino («1» sobre
 *  «130»). Bajo este umbral el número no se imprime en la barra: el total y el
 *  detalle chico van escritos en la etiqueta de la fila. */
const soloSi = (minimo) => `[<${minimo}]"";#,##0`;
const minimoVisible = (maximo, anchoBarra) => Math.ceil(maximo * 0.20 / Math.max(anchoBarra, 0.5));

// =====================================================================
function crear(p, opt) {
  const carpeta = opt.logos || path.join(__dirname, "panel_control_TOP_P1");
  const archivo = (f) => [path.join(opt.aqui || carpeta, f), path.join(carpeta, f)]
    .find((r) => fs.existsSync(r));
  const LOGO = archivo("besalco_logo.png"), BLANCO = archivo("besalco_logo_blanco.png") || LOGO;
  if (!LOGO) console.log("Aviso: no se encontró besalco_logo.png — la PPT sale sin logo.");
  let n = 1;
  const T = (s, txt, o) => s.addText(txt, { fontFace: FT, margin: 0, color: C.ink, ...o });
  const caja = (s, x, y, w, h, color, o = {}) => s.addShape(
    o.radio === 0 ? p.ShapeType.rect : p.ShapeType.roundRect,
    { x, y, w, h, ...(o.radio === 0 ? {} : { rectRadius: o.radio || 0.06 }),
      fill: { color }, line: o.linea ? { color: o.linea, width: o.grosor || 1 } : { type: "none" },
      ...(o.sombra ? { shadow: { type: "outer", color: "9AA7B5", blur: 6, offset: 1.5, angle: 90, opacity: 0.22 } } : {}) });
  const dot = (s, x, y, color, d) => s.addShape(p.ShapeType.ellipse,
    { x, y, w: d || 0.14, h: d || 0.14, fill: { color }, line: { type: "none" } });
  const raya = (s, x, y, w, color, g) => s.addShape(p.ShapeType.line,
    { x, y, w, h: 0, line: { color: color || C.linea, width: g || 0.75 } });

  /** Fondo + logo. Los círculos van ANTES del logo y el logo sobre azul es el
   *  blanco: el de color no se veía y el círculo lo tapaba. */
  function lienzo(s, oscuro, portadaP) {
    s.background = { color: oscuro ? C.navy : C.paper };
    // Solo en las portadas: en el foco se confundían con las tarjetas, que son
    // del mismo azul.
    if (portadaP) { dot(s, 11.35, 4.9, C.navy2, 3.4); dot(s, 12.2, 2.35, C.navy2, 1.6); }
    if (LOGO) s.addImage({ path: oscuro ? BLANCO : LOGO,
      ...(oscuro ? { x: 9.45, y: 0.4, w: 3.38, h: 0.73 } : { x: 9.95, y: 0.3, w: 2.88, h: 0.62 }) });
  }
  function footer(s, oscuro, cap, proy) {
    const col = oscuro ? C.blueL : C.ink2;
    T(s, cap || opt.cap, { x: X0, y: 7.08, w: 9.4, h: 0.26, fontSize: 8.5, color: col });
    if (proy) T(s, `PROYECTO ${proy.toUpperCase()}`,
      { x: 9.9, y: 7.08, w: 2.45, h: 0.26, fontSize: 8.5, color: col, align: "right" });
    T(s, String(n++), { x: 12.43, y: 7.08, w: 0.4, h: 0.26, fontSize: 9, color: col, align: "right" });
  }
  /** Encabezado de lámina de contenido. Devuelve la `y` donde empieza lo demás. */
  function cabeza(s, kick, tit, baj, oscuro) {
    T(s, kick.toUpperCase(), { x: X0, y: 0.42, w: 9, h: 0.26, fontSize: 11, bold: true,
      color: oscuro ? C.copperL : C.copperT, charSpacing: 2 });
    const pt = cuerpo([{ t: tit, b: true }], 9.2, 0.62, 28, 20, { fuente: FH });
    T(s, tit, { x: X0, y: 0.7, w: 9.3, h: 0.6, fontFace: FH, fontSize: pt, bold: true,
      color: oscuro ? C.white : C.ink, valign: "middle" });
    if (!baj) return 1.5;
    const h = alto(baj, 13, ANCHO);
    T(s, baj, { x: X0, y: 1.36, w: ANCHO, h: h + 0.04, fontSize: 13, color: oscuro ? C.ice : C.ink2, valign: "top" });
    return 1.36 + h + 0.2;
  }
  function portada(s, num, nombre, descripcion, detalle, kpis, pie, cap) {
    lienzo(s, true, true);
    dot(s, 0.55, 1.33, C.copper, 0.2);
    T(s, num, { x: 0.87, y: 1.23, w: 8.3, h: 0.4, fontSize: 13, bold: true, color: C.copperL, charSpacing: 3, valign: "middle" });
    T(s, nombre, { x: 0.85, y: 1.75, w: 11.6, h: 1.0, fontFace: FH, fontSize: 46, bold: true, color: C.white, valign: "middle" });
    T(s, descripcion, { x: 0.87, y: 2.9, w: 10.4, h: 0.4, fontSize: 16, color: C.ice });
    T(s, detalle, { x: 0.87, y: 3.42, w: 10.2, h: 1.25, fontSize: 13.5, color: C.blueL, lineSpacing: 20, valign: "top" });
    const w = 11.3 / kpis.length;
    raya(s, 0.87, 5.05, 11.3, C.navy3, 1);
    kpis.forEach(([v, l], i) => {
      T(s, v, { x: 0.87 + i * w, y: 5.25, w: w - 0.15, h: 0.66, fontFace: FH, bold: true, color: C.copperL,
        fontSize: cuerpo([{ t: v, b: true }], w - 0.2, 0.7, 34, 20, { fuente: FH }), valign: "middle" });
      T(s, l, { x: 0.87 + i * w, y: 5.95, w: w - 0.2, h: 0.5, fontSize: 11.5, color: C.ice, valign: "top" });
    });
    T(s, pie, { x: 0.87, y: 6.62, w: 9, h: 0.28, fontSize: 11, italic: true, color: C.blueL });
    footer(s, true, cap);
  }

  /** Fila de tarjetas KPI. `{t, p, v, d, color, barra:{pct, atr}, delta}`.
   *  Reparte el ancho entre las que haya —4, 5 o 6— y devuelve la `y` final. */
  function tarjetas(s, cards, y0 = 1.5) {
    const gp = 0.14, cw = (ANCHO - gp * (cards.length - 1)) / cards.length, w = cw - 0.44;
    const hd = Math.max(...cards.map((c) => alto(c.d || "", 10, w, { linea: 12.5 })));
    const hay = cards.some((c) => c.delta), h = 1.82 + hd + (hay ? 0.26 : 0);
    cards.forEach((c, i) => {
      const x = X0 + i * (cw + gp), tx = x + 0.22, col = c.color || C.blue;
      caja(s, x, y0, cw, h, C.white, { radio: 0.06, linea: "E1E7EE", sombra: true });
      caja(s, x, y0 + 0.16, 0.055, 0.34, col, { radio: 0 });
      T(s, c.t, { x: tx, y: y0 + 0.14, w, h: 0.38, fontSize: cuerpo(c.t, w, 0.24, 12, 10), color: C.ink2, bold: true, valign: "middle" });
      T(s, c.p, { x: tx, y: y0 + 0.52, w, h: 0.66, fontFace: FH, bold: true, color: col, valign: "middle",
        fontSize: cuerpo([{ t: c.p, b: true }], w, 0.7, 34, 22, { fuente: FH }) });
      if (c.v) T(s, c.v, { x: tx, y: y0 + 1.18, w, h: 0.26, fontSize: 12.5, bold: true, color: C.ink, valign: "middle" });
      if (c.barra) {
        caja(s, tx, y0 + 1.5, w, 0.07, C.track, { radio: 0 });
        const a = Math.max(0, Math.min(100, c.barra.pct));
        if (a > 0) caja(s, tx, y0 + 1.5, w * a / 100, 0.07, col, { radio: 0 });
      }
      if (c.d) T(s, c.d, { x: tx, y: y0 + 1.66, w, h: hd + 0.04, fontSize: 10, color: C.ink2, lineSpacing: 12.5, valign: "top" });
      if (c.delta) T(s, c.delta.txt, { x: tx, y: y0 + h - 0.32, w, h: 0.22, fontSize: 9.5, bold: true, color: c.delta.color || C.ink2, valign: "middle" });
    });
    return y0 + h;
  }

  /** Recuadro de lectura: cada párrafo ocupa lo que mide, y el cuerpo baja si
   *  hace falta para que todos quepan. */
  function lecturas(s, rotulo, items, y0, y1 = 6.9) {
    const h = y1 - y0, w = ANCHO - 1.0, util = h - 0.62;
    let pt = 13;
    const mide = (q) => items.map(([a, b]) => alto([{ t: a, b: true }, { t: b }], q, w, { linea: q * 1.27 }));
    while (pt > 10 && mide(pt).reduce((a, b) => a + b, 0) + 0.1 * (items.length - 1) > util) pt -= 0.5;
    const hs = mide(pt), libre = util - hs.reduce((a, b) => a + b, 0);
    const gap = Math.min(0.26, libre / Math.max(items.length, 1));
    caja(s, X0, y0, ANCHO, h, C.navy);
    T(s, rotulo.toUpperCase(), { x: X0 + 0.3, y: y0 + 0.16, w: 7, h: 0.26, fontSize: 11, bold: true, color: C.copperL, charSpacing: 2 });
    let y = y0 + 0.5 + Math.max(0, (libre - gap * (items.length - 1)) / 2 - 0.06);
    items.forEach(([a, b], i) => {
      dot(s, X0 + 0.32, y + pt * 0.61 / 72 - 0.03, C.copper, 0.11);
      T(s, [{ text: a + " ", options: { bold: true, color: C.white } }, { text: b, options: { color: C.ice } }],
        { x: X0 + 0.6, y, w, h: hs[i] + 0.03, fontSize: pt, lineSpacing: pt * 1.27, valign: "top" });
      y += hs[i] + gap;
    });
  }

  const pastilla = (s, txt, color, x, y, w = 0.95, h = 0.3) => {
    caja(s, x, y, w, h, color, { radio: h / 2 });
    T(s, txt, { x, y, w, h, fontSize: cuerpo([{ t: txt, b: true }], w - 0.1, h, 10.5, 8), bold: true, color: C.white, align: "center", valign: "middle" });
  };

  /** Tabla con celdas de una o dos líneas.
   *  cols: [{t, w, al, t2}] — el ancho es RELATIVO y se reparte en `o.ancho`, así
   *  que ninguna columna puede quedar fuera de la tabla.
   *  celda: "txt" | {txt, sub, color, bold, size, subColor} | {pastilla, color}. */
  function tabla(s, cols, filas, y0, o = {}) {
    const x0 = o.x || X0, W = o.ancho || ANCHO, tot = cols.reduce((a, c) => a + c.w, 0);
    const pad = 0.08; let x = x0;
    const cs = cols.map((c) => { const w = c.w / tot * W, r = { ...c, x: x + pad, w: w - 2 * pad }; x += w; return r; });
    const ptE = o.ptEnc || 9.5, hE = Math.max(...cs.map((c) => alto([{ t: c.t, b: true }], ptE, c.w, { esp: 0.4 })));
    cs.forEach((c) => T(s, c.t, { x: c.x, y: y0, w: c.w, h: hE + 0.02, fontSize: ptE, bold: true, color: C.ink2,
      align: c.al || "right", valign: "bottom", charSpacing: 0.4 }));
    let y = y0 + hE + 0.07; raya(s, x0, y, W, C.steel, 1); y += 0.02;
    const pt = o.pt || 11.5, ptS = o.ptSub || 9.5;
    const haySub = filas.some((f) => f.some((c) => c && c.sub));
    const natural = Math.max(0.28, (pt * 1.22 + (haySub ? ptS * 1.25 : 0)) / 72 + 0.05);
    const rh = Math.max(natural, Math.min(o.rh || 0.4, ((o.y1 || 6.9) - y) / Math.max(filas.length, 1)));
    filas.forEach((f, i) => {
      const total = f.total;
      if (total) caja(s, x0, y, W, rh, "E6ECF3", { radio: 0 });
      else if (i % 2 === 1) caja(s, x0, y, W, rh, C.white, { radio: 0 });
      f.forEach((cel, j) => {
        if (cel == null || cel === "") return;
        const c = typeof cel === "object" ? cel : { txt: cel }, k = cs[j];
        if (c.pastilla) return pastilla(s, c.pastilla, c.color, k.x + Math.max(0, (k.w - 0.95) / 2), y + rh / 2 - 0.145, Math.min(0.95, k.w), 0.29);
        const b = c.bold || total, al = k.al || "right";
        // Sangría real: con espacios delante, el ancho se medía de menos y el texto se partía.
        if (c.ind) { const kk = { ...k, x: k.x + c.ind, w: k.w - c.ind }, pz = c.size || pt, hz = pz * 1.22 / 72;
          return T(s, String(c.txt), { x: kk.x, y: y + (rh - hz) / 2, w: kk.w, h: hz, bold: !!b, color: c.color || C.ink, align: al, valign: "middle",
            fontSize: cuerpo([{ t: String(c.txt), b }], kk.w, hz + 0.01, pz, 7.5) }); }
        const p1 = c.size || pt, h1 = p1 * 1.22 / 72, h2 = c.sub ? ptS * 1.25 / 72 : 0, y1 = y + (rh - h1 - h2) / 2;
        if (c.multi) return T(s, String(c.txt), { x: k.x, y, w: k.w, h: rh, fontSize: cuerpo(String(c.txt), k.w, rh - 0.04, p1, 8.5), color: c.color || C.ink, bold: !!b, align: al, valign: "middle" });
        T(s, String(c.txt), { x: k.x, y: y1, w: k.w, h: h1, bold: !!b, color: c.color || C.ink, align: al, valign: "middle",
          fontSize: cuerpo([{ t: String(c.txt), b }], k.w, h1 + 0.01, p1, 7.5) });
        if (c.sub) T(s, String(c.sub), { x: k.x, y: y1 + h1, w: k.w, h: h2, color: c.subColor || C.ink2, align: al, valign: "middle",
          fontSize: cuerpo(String(c.sub), k.w, h2 + 0.01, ptS, 7.5) });
      });
      y += rh; raya(s, x0, y, W);
    });
    return y;
  }

  /** «Dónde poner el esfuerzo»: filas ordenadas por URGENCIA, no por tamaño.
   *  item: {n, orden, t, d, donde, color}. Con n = 0 no entra: el informe no
   *  puede pedir trabajo sobre lo ya terminado. */
  function foco(s, items, y0, nota) {
    const todos = items.filter((f) => Number(f.n) > 0).sort((a, b) => a.orden - b.orden), v = todos.slice(0, 6);
    // Lo que no cabe en seis filas se nombra al pie: omitirlo sin decirlo se lee como «no hay más».
    if (todos.length > 6) nota = `Además: ${todos.slice(6).map((f) => `${nf(f.n)} ${f.t.split(":")[0]}`).join(" · ")}. ${nota || ""}`.trim();
    const y1 = nota ? 6.5 : 6.88;
    if (!v.length) {
      caja(s, X0, y0, ANCHO, 1.6, C.navy2);
      T(s, "Sin frentes pendientes al corte", { x: 0.9, y: y0 + 0.3, w: 11, h: 0.4, fontSize: 18, bold: true, color: C.white });
      T(s, "Caminatas, carpetas y detalles no dejan trabajo abierto que priorizar esta semana. El esfuerzo se sostiene en responder lo que el cliente devuelva.",
        { x: 0.9, y: y0 + 0.78, w: 11.4, h: 0.5, fontSize: 13, color: C.ice });
    } else {
      const gap = 0.13, h = Math.min(1.3, (y1 - y0 - gap * (v.length - 1)) / v.length);
      v.forEach((f, i) => {
        const y = y0 + i * (h + gap), xt = 2.45, wt = 5.75, xd = 8.65, wd = 3.93;
        caja(s, X0, y, ANCHO, h, C.navy2);
        caja(s, X0, y, 0.07, h, f.color, { radio: 0 });
        T(s, nf(f.n), { x: 0.72, y, w: 1.55, h, fontFace: FH, bold: true, color: f.color, align: "center", valign: "middle",
          fontSize: cuerpo([{ t: nf(f.n), b: true }], 1.5, 0.75, 36, 24, { fuente: FH }) });
        const hd = alto(f.d, 11.5, wt), hT = alto([{ t: f.t, b: true }], 15, wt), yt = y + Math.max(0.05, (h - hT - hd - 0.04) / 2);
        T(s, f.t, { x: xt, y: yt, w: wt, h: hT + 0.02, fontSize: 15, bold: true, color: C.white, valign: "top" });
        T(s, f.d, { x: xt, y: yt + hT + 0.04, w: wt, h: hd + 0.02, fontSize: 11.5, color: C.ice, valign: "top" });
        s.addShape(p.ShapeType.line, { x: 8.42, y: y + 0.18, w: 0, h: h - 0.36, line: { color: C.navy3, width: 1 } });
        const td = f.donde || "—", pd = cuerpo(td, wd, h - 0.42, 12, 9), hD = alto(td, pd, wd), y0d = y + (h - 0.22 - hD) / 2;
        T(s, "DÓNDE", { x: xd, y: y0d, w: 1.5, h: 0.2, fontSize: 8.5, bold: true, color: C.copperL, charSpacing: 1.5 });
        T(s, td, { x: xd, y: y0d + 0.21, w: wd, h: hD + 0.02, color: C.ice, valign: "top", fontSize: pd });
      });
    }
    if (nota) T(s, nota, { x: X0, y: 6.58, w: ANCHO, h: 0.34, fontSize: 10.5, italic: true, color: C.blueL, valign: "middle" });
  }

  /** Cierre por prioridad. Las que se gestionan van primero y a color; el resto,
   *  atenuado y rotulado como fuera de gestión. */
  function prioridades(s, x, y, w, h, filas, pies) {
    caja(s, x, y, w, h, C.navy);
    T(s, "CIERRE POR PRIORIDAD", { x: x + 0.25, y: y + 0.16, w: w - 0.5, h: 0.24, fontSize: 11, bold: true, color: C.copperL, charSpacing: 1.2 });
    let yy = y + 0.52; const wi = w - 0.5;
    const pinta = (f, chica) => {
      const pv = pctN(f.v.cerrados, f.v.total), col = chica ? C.steel : pv >= 100 ? C.good : f.v.atrasados ? (pv < 90 ? C.critL : C.warnL) : C.blueL;
      const pt = chica ? 10 : 13;
      T(s, f.k, { x: x + 0.25, y: yy, w: 0.95, h: 0.26, fontSize: pt, bold: true, color: chica ? C.blueL : C.white, valign: "middle" });
      T(s, `${nf(f.v.cerrados)}/${nf(f.v.total)}`, { x: x + 1.15, y: yy, w: wi - 2.0, h: 0.26, fontSize: pt - 1.5, color: chica ? C.blueL : C.ice, align: "right", valign: "middle" });
      T(s, pc(pv), { x: x + w - 1.1, y: yy, w: 0.85, h: 0.26, fontSize: pt, bold: true, color: chica ? C.blueL : C.white, align: "right", valign: "middle" });
      caja(s, x + 0.25, yy + 0.29, wi, chica ? 0.05 : 0.1, C.navy3, { radio: 0 });
      if (pv > 0) caja(s, x + 0.25, yy + 0.29, wi * pv / 100, chica ? 0.05 : 0.1, col, { radio: 0 });
      if (!chica) T(s, !f.v.abiertos ? "sin abiertos" : f.v.esperandoCliente ? `${nf(f.v.esperandoCliente)} en revisión · ${nf(f.v.abiertos - f.v.esperandoCliente)} en poder de BSMT`
        : `${plural(f.v.abiertos, "abierto", "abiertos")} · ${plural(f.v.atrasados, "atrasado", "atrasados")}`,
        { x: x + 0.25, y: yy + 0.42, w: wi, h: 0.2, fontSize: 10, color: f.v.atrasados ? col : C.ice, valign: "middle" });
      yy += chica ? 0.4 : 0.74;
    };
    filas.filter((f) => f.gestion).forEach((f) => pinta(f, false));
    const otras = filas.filter((f) => !f.gestion && f.v && f.v.total);
    if (otras.length) {
      T(s, "FUERA DEL % DE CIERRE", { x: x + 0.25, y: yy + 0.02, w: wi, h: 0.2, fontSize: 8.5, bold: true, color: C.blueL, charSpacing: 1.2 });
      yy += 0.25; otras.forEach((f) => pinta(f, true));
    }
    const ps = (pies || []).filter((q) => q && q[1]);
    if (ps.length) {
      const libre = y + h - yy - 0.12, tr = ([a, b]) => [{ t: a + "\n", b: true }, { t: b }];
      let pt = 12;
      const mide = (q) => ps.reduce((a, b) => a + alto(tr(b), q, wi) + 0.2, 0);
      while (pt > 8.5 && mide(pt) > libre) pt -= 0.5;
      const aire = Math.min(0.22, Math.max(0, (libre - mide(pt)) / ps.length));
      ps.forEach((b) => {
        raya(s, x + 0.25, yy + 0.04, wi, C.navy3, 1);
        const hb = alto(tr(b), pt, wi);
        T(s, [{ text: b[0] + "\n", options: { bold: true, color: C.copperL } }, { text: b[1], options: { color: C.ice } }],
          { x: x + 0.25, y: yy + 0.13, w: wi, h: hb + 0.02, valign: "top", fontSize: pt });
        yy += hb + 0.2 + aire;
      });
    }
  }

  /** «Quién lo tiene»: una tarjeta por prioridad con el total abierto, lo que
   *  revisa el cliente, lo que está en poder de BSMT y el reparto por área.
   *  grupos: [{t, v:{abiertos, cli, atr, atrCli}, extra, unidad, col, cero, filas:[{n, sub, nivel, abiertos, cli, atr}], pie}]
   *  Con una sola prioridad abierta la tarjeta ocupa todo el ancho. */
  function tenencia(s, grupos, y0, y1 = 6.88) {
    let y = y0;
    const con = grupos.filter((g) => g.v.abiertos);
    grupos.filter((g) => !g.v.abiertos).forEach((g) => {
      caja(s, X0, y, ANCHO, 0.62, C.white, { linea: "E1E7EE" });
      T(s, [{ text: "0", options: { fontFace: FH, fontSize: 24, bold: true, color: C.goodD } }, { text: `   ${g.t}`, options: { fontSize: 13, bold: true, color: C.ink } },
        { text: `   ${g.cero || ""}`, options: { fontSize: 11.5, color: C.ink2 } }], { x: X0 + 0.25, y, w: ANCHO - 0.5, h: 0.62, valign: "middle" });
      y += 0.76;
    });
    const gp = 0.2, w = (ANCHO - gp * (con.length - 1)) / Math.max(con.length, 1), h = y1 - y;
    con.forEach((g, i) => {
      const x = X0 + i * (w + gp), v = g.v, b = v.abiertos - v.cli, wi = w - 0.5, atrB = v.atr - (v.atrCli || 0);
      caja(s, x, y, w, h, C.white, { linea: "E1E7EE" });
      T(s, nf(v.abiertos), { x: x + 0.25, y: y + 0.12, w: 1.5, h: 0.62, fontFace: FH, fontSize: 36, bold: true, color: C.ink, valign: "middle" });
      T(s, g.t, { x: x + 0.25, y: y + 0.76, w: 1.5, h: 0.24, fontSize: cuerpo([{ t: g.t, b: true }], 1.5, 0.24, 12.5, 9), bold: true, color: C.ink, valign: "middle" });
      const x2 = x + 0.25 + wi * 0.29, x3 = x + 0.25 + wi * 0.645, wt = wi * 0.345 - 0.12;
      [[x2, v.cli, "En revisión del cliente", v.cli ? ["Ya enviados", v.atrCli ? plural(v.atrCli, "atrasado", "atrasados") : ""].filter(Boolean).join(" · ") : g.sinCli || "Ninguno enviado al corte", C.blue],
       [x3, b, "En poder de BSMT", b ? [g.sinAtraso ? "" : atrB ? plural(atrB, "atrasado", "atrasados") : "Ninguno atrasado", g.extra].filter(Boolean).join(" · ") : "Nada por trabajar", C.copperT]].forEach(([xx, n, l, d, col]) => {
        caja(s, xx, y + 0.18, 0.055, 0.82, col, { radio: 0 });
        T(s, nf(n), { x: xx + 0.15, y: y + 0.13, w: wt, h: 0.42, fontFace: FH, fontSize: 25, bold: true, color: col, valign: "middle" });
        T(s, l, { x: xx + 0.15, y: y + 0.55, w: wt, h: 0.22, fontSize: cuerpo([{ t: l, b: true }], wt, 0.22, 11.5, 9), bold: true, color: C.ink, valign: "middle" });
        if (d) T(s, d, { x: xx + 0.15, y: y + 0.78, w: wt, h: 0.22, fontSize: cuerpo(d, wt, 0.22, 10, 7.5), color: C.ink2, valign: "middle" });
      });
      const wb = (wi - (v.cli && b ? 0.04 : 0)) / v.abiertos;
      if (v.cli) caja(s, x + 0.25, y + 1.14, v.cli * wb, 0.12, C.blue, { radio: 0 });
      if (b) caja(s, x + 0.25 + (v.cli ? v.cli * wb + 0.04 : 0), y + 1.14, b * wb, 0.12, C.copperT, { radio: 0 });
      // Con pocas áreas las filas crecen; con muchas se aprietan hasta donde se lee.
      const mas = con.reduce((a, q) => Math.max(a, q.filas.length), 0), gr = mas <= 4 ? 1.25 : 1;
      const hP = g.pie ? alto(g.pie, 10, wi) + 0.06 : 0, cero = (n, color) => ({ txt: nf(n), color: n ? color : "9AA5B1", bold: !!n });
      tabla(s, [{ t: g.unidad.toUpperCase(), w: 3.0, al: "left" }, { t: g.col || "ABIERTOS", w: 0.9 }, { t: "EN REVISIÓN", w: 0.95 }, { t: "EN PODER DE BSMT", w: 0.95 }, ...(g.sinAtraso ? [] : [{ t: "ATRASADOS", w: 1.0 }])],
        g.filas.map((f) => [{ txt: f.n, ind: f.nivel ? 0.18 : 0, bold: !f.nivel, size: f.nivel ? 11 : 12.5, color: f.nivel ? C.ink2 : C.ink },
          ...[[f.abiertos, C.ink], [f.cli, C.blue], [f.abiertos - f.cli, C.copperT], ...(g.sinAtraso ? [] : [[f.atr, C.crit]])].map(([n, col], j) => ({ ...cero(n, col), bold: j ? !!n : !f.nivel, size: (f.nivel ? 11.5 : 13) * gr }))]),
        y + 1.42, { x: x + 0.25, ancho: wi, rh: mas <= 4 ? 0.62 : 0.4, pt: 11, ptEnc: 8.5, y1: y + h - 0.1 - hP });
      if (g.pie) T(s, g.pie, { x: x + 0.25, y: y + h - hP - 0.06, w: wi, h: hP, fontSize: 10, italic: true, color: C.ink2, valign: "middle" });
    });
  }

  return { T, caja, dot, raya, tenencia, lienzo, footer, cabeza, portada, tarjetas, lecturas, pastilla, tabla,
           foco, prioridades, laminas: () => n - 1 };
}

module.exports = { C, FT, FH, X0, X1, ANCHO, nf, pctN, pct, pc, plural, corta, signo, lista, z, ancho, lineas, alto, cuerpo,
  colorAvance, COLOR_EST, lectura, ETIQ, BARRAS, soloSi, minimoVisible, crear };
