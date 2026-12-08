// Genera la PPT guía de las sumarias (NIC 16 / NIC 36 / NIC 12 / NIC 23 / NIC 41).
// Uso: node build_ppt.js <sumarias.json> <salida.pptx> [--sin-notas]
const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");

const SKILL = "/root/.claude/skills/synced/5fb944b3-63d2-4b7f-a71d-a7460a8f8c15_e5df9ad1-5ade-473c-8458-a32818719b87/pptx";
const { applyTheme } = require(path.join(SKILL, "scripts/apply_theme.js"));

const [, , JSON_IN, OUT, FLAG] = process.argv;
const NOTAS = FLAG !== "--sin-notas";
const DATA = JSON.parse(fs.readFileSync(JSON_IN, "utf8"));

const THEME = {
  name: "Cosecha de Valor",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E1E1E", lt1: "FFFFFF", dk2: "1F5C3A", lt2: "EEF4EF",
    accent1: "2E7D4F", accent2: "9B1B30", accent3: "C9A227", accent4: "5B8C6A",
    accent5: "7A1426", accent6: "A7C4AE", hlink: "2E7D4F", folHlink: "9B1B30",
  },
};

// Preguntas guía: obligan a pensar, no entregan la respuesta.
const Q = {
  S01: ["¿Este huerto ya produce fruta comercial? ¿Qué implica eso para la norma aplicable?",
        "¿Qué costos son 'directamente atribuibles' a dejar el huerto en condiciones de producir?",
        "¿Por qué la cuenta donde acumulas estos costos todavía no se deprecia?"],
  S02: ["¿Existiría este costo si no estuvieras formando el huerto?",
        "¿Los gastos de la oficina central hacen crecer la planta?",
        "¿Qué contrapartida corresponde a cada costo: bodega, remuneraciones o proveedor?"],
  S03: ["¿Por qué un huerto que tarda años en producir puede ser un 'activo apto'?",
        "¿Qué haces con lo que rentaron los fondos del crédito mientras no se usaban?",
        "¿Hasta qué momento se capitalizan los intereses?"],
  S04: ["¿Es 'normal' perder el 10% del huerto por una helada? ¿Se capitaliza lo anormal?",
        "¿Cómo calculas el costo que corresponde a cada planta muerta?",
        "¿La reposición mejora el huerto o es necesaria para completarlo?"],
  S05: ["¿El huerto ya está en condiciones de operar como pretende la gerencia?",
        "¿Lo obtenido por vender esta fruta debería rebajar el costo de la plantación? ¿Qué cambió en 2022?",
        "¿Dónde queda reflejado el margen de esta venta?"],
  S06: ["¿Qué hecho define que la planta pasa de 'en formación' a 'en producción'?",
        "Desde este día, ¿qué pasa con la depreciación, los intereses y los costos de la temporada?",
        "¿Qué saldo debes traspasar y cómo lo reconstruyes desde S04?"],
  S07: ["¿Desde cuándo se deprecia una planta portadora?",
        "¿Por qué se resta el valor residual? ¿De dónde sale en un huerto?",
        "¿El gasto podría cargarse al costo de la fruta? ¿Cambia el resultado?"],
  S08: ["¿Qué hecho de este caso es un indicio de deterioro?",
        "¿Cuál de los dos valores define el monto recuperable? ¿Por qué el mayor?",
        "¿Por qué se usa una cuenta complementaria y no se rebaja el costo directamente?"],
  S09: ["¿Cuál es la nueva base para depreciar después de un deterioro?",
        "¿Cuántos años de vida útil quedan?",
        "¿Por qué cambia el gasto anual?"],
  S10: ["¿Qué valor libro tendría el huerto si nunca se hubiera deteriorado?",
        "¿Puedes reconocer todo el aumento del monto recuperable?",
        "Bajo el modelo del costo, ¿dónde se reconoce el reverso?"],
  S11: ["¿Qué significa 'eliminar' la depreciación acumulada contra el valor bruto? ¿Es un ingreso?",
        "¿El aumento de valor va a resultados o a otro resultado integral (ORI)?",
        "¿Se reexpresan los años anteriores al adoptar el modelo de revaluación?"],
  S12: ["¿La revaluación contable cambia la base tributaria en Chile?",
        "Si la partida original fue a ORI, ¿dónde va su impuesto diferido?",
        "¿Qué tasa aplica a esta empresa?"],
  S13: ["¿Qué factor deja el valor libro igual al valor razonable?",
        "En este método, ¿qué pasa con la depreciación acumulada?",
        "¿Cambia el superávit respecto de S11? ¿Por qué?"],
  S14: ["¿Sobre qué valor se calcula la depreciación después de revaluar?",
        "¿Qué parte del superávit se 'realiza' cada año con el uso?",
        "¿Ese traspaso pasa por el estado de resultados?"],
  S15: ["¿Contra qué cuenta va primero la disminución? ¿Hasta qué monto?",
        "¿Qué pasa con el impuesto diferido de la porción que fue a ORI?",
        "¿Por qué ahora aparece un activo por impuesto diferido?"],
  S16: ["¿Existe superávit previo de ESTE activo?",
        "¿Podrías usar el superávit de otra parcela o de otra clase de activos?",
        "¿Dónde se reconoce la disminución?"],
  S17: ["¿Qué parte del aumento revierte una pérdida que antes fue a resultados?",
        "¿Dónde va el exceso?",
        "¿Qué asientos debes hacer antes de revaluar?"],
  S18: ["¿El deterioro deja de evaluarse porque el huerto está revaluado?",
        "En un activo revaluado, ¿qué cuenta absorbe primero la pérdida?",
        "¿Qué pasa con el impuesto diferido de esa porción?"],
  S19: ["¿Qué porción del reverso devuelve una pérdida antes reconocida en resultados?",
        "¿Dónde va el resto del reverso?",
        "¿Qué impuesto diferido nace con la porción que va a ORI?"],
  S20: ["¿Cuál es el valor libro al momento de arrancar el huerto?",
        "¿La pérdida o ganancia en la baja es un ingreso ordinario?",
        "¿El superávit remanente pasa por el estado de resultados?"],
  S21: ["El árbol ya está capitalizado: ¿qué activo se beneficia de estos costos?",
        "¿Qué pasaría si al 31-12 aún no existiera fruta en el árbol?",
        "¿Cuáles son las contrapartidas de cada costo?"],
  S22: ["¿Cuál es el saldo del activo biológico antes del ajuste?",
        "¿El aumento es un superávit (ORI) o un resultado del periodo?",
        "¿Qué nivel de la jerarquía de NIIF 13 tiene este valor? ¿Por qué?"],
  S23: ["¿A qué valor se mide la fruta en el punto de cosecha?",
        "¿Qué haces con la diferencia respecto del valor al cierre?",
        "¿Qué norma rige desde que la fruta se separa del árbol?"],
  S24: ["¿Se aplica NIC 36 a la fruta medida a valor razonable?",
        "¿Cómo cuantificas la pérdida?",
        "¿Corresponde revelar el hecho?"],
  S25: ["¿El packing es un costo NIC 41 o NIC 2?",
        "¿Cuál es el costo total de la fruta vendida?",
        "¿Por qué el margen de la venta parece pequeño?"],
  S26: ["¿Un cambio de vida útil es un error o un cambio de estimación?",
        "¿Se corrige la depreciación de los años anteriores?",
        "¿Cuál es la nueva base y cuántos años quedan?"],
};

const BLOQUES = [
  ["A", "Plantación en formación", "La cuenta acumuladora: de la plantación a la planta productora"],
  ["B", "Modelo del costo", "Depreciación, deterioro, reverso y revisión de la vida útil"],
  ["C", "Modelo de revaluación", "Superávit en ORI, impuesto diferido y 'reversar la depreciación'"],
  ["D", "Deterioro en el modelo de revaluación", "Cuando el deterioro y el superávit se encuentran"],
  ["E", "La fruta (NIC 41)", "De la temporada a la venta: valor razonable a resultados"],
];

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Sumarias de contabilización – Plantas portadoras y fruta";
  pres.author = "Relator";
  const C = pres.SchemeColor;

  pres.defineSlideMaster({
    title: "PORTADA",
    background: { color: C.text2 },
    objects: [],
  });
  pres.defineSlideMaster({
    title: "SECCION",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.9, w: 11.7, h: 2.0, fontSize: 36, bold: true, color: C.background1, fontFace: THEME.headFontFace, valign: "bottom", align: "left" }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.95, w: 11.7, h: 0.9, fontSize: 20, color: C.accent6, fontFace: THEME.bodyFontFace, italic: true }, text: "" } },
    ],
    slideNumber: { x: 12.4, y: 7.0, w: 0.6, h: 0.3, fontSize: 10, color: C.accent6 },
  });
  pres.defineSlideMaster({
    title: "CONTENIDO",
    background: { color: C.background1 },
    margin: [0.5, 0.5, 0.5, 0.5],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 11.3, h: 1.0, fontSize: 26, bold: true, color: C.text2, fontFace: THEME.headFontFace, valign: "middle" }, text: "" } },
      { text: { text: "Sumarias NIC 16 · NIC 36 · NIC 41", options: { x: 0.5, y: 7.02, w: 6, h: 0.3, fontSize: 10, color: C.accent4, fontFace: THEME.bodyFontFace } } },
    ],
    slideNumber: { x: 12.4, y: 7.0, w: 0.6, h: 0.3, fontSize: 10, color: C.accent4 },
  });

  const badge = (s, code, x, y, d = 1.0) => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "badge" });
    s.addText(code, { x, y, w: d, h: d, align: "center", valign: "middle", fontSize: d > 0.9 ? 20 : 15, bold: true, color: C.background1, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  };
  const card = (s, x, y, w, h, fillC) =>
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fillC || C.background2 }, line: { color: fillC || C.background2 }, objectName: "card" });

  // ---------- Portada ----------
  pres.addSection({ title: "Inicio" });
  let s = pres.addSlide({ masterName: "PORTADA", sectionTitle: "Inicio" });
  s.addText("Sumarias de contabilización", { x: 0.8, y: 1.7, w: 11.5, h: 1.1, fontSize: 44, bold: true, color: C.background1, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText("Plantas portadoras (NIC 16 · 36 · 12 · 23) y fruta en el árbol (NIC 41)", { x: 0.8, y: 2.85, w: 11.5, h: 0.6, fontSize: 22, color: C.accent6, fontFace: THEME.bodyFontFace, isTextBox: true, margin: 0 });
  s.addText("26 casos guiados · Agrícola Los Aromos SpA (caso ficticio)", { x: 0.8, y: 3.55, w: 11.5, h: 0.5, fontSize: 16, italic: true, color: C.background1, isTextBox: true, margin: 0 });
  ["A", "B", "C", "D", "E"].forEach((b, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 1.25, y: 4.9, w: 0.95, h: 0.95, fill: { color: i % 2 ? C.accent1 : C.accent2 }, line: { color: C.background1, width: 1.5 }, objectName: "bloque" });
    s.addText(b, { x: 0.8 + i * 1.25, y: 4.9, w: 0.95, h: 0.95, align: "center", valign: "middle", fontSize: 24, bold: true, color: C.background1, isTextBox: true, margin: 0 });
  });
  s.addText("Formación · Costo · Revaluación · Deterioro · Fruta", { x: 0.8, y: 6.0, w: 8, h: 0.4, fontSize: 14, color: C.accent6, isTextBox: true, margin: 0 });
  if (NOTAS) s.addNotes("Versión con solución en las notas del orador. Proyecta en 'Vista del moderador' para ver la solución sin mostrarla a los alumnos. Para entregar a los alumnos usa la copia sin notas.");

  // ---------- Cómo trabajar ----------
  s = pres.addSlide({ masterName: "CONTENIDO", sectionTitle: "Inicio" });
  s.addText("Cómo trabajar cada sumaria", { placeholder: "title" });
  const pasos = [["1", "Lee el caso", "Contexto y datos: ¿qué ocurrió y en qué etapa está el huerto?"],
                 ["2", "Piensa", "Responde las preguntas guía antes de tocar el Excel"],
                 ["3", "Calcula", "Completa los cálculos en las celdas amarillas, redondeando al peso"],
                 ["4", "Contabiliza", "Arma el asiento: cuenta ▼, Debe y Haber; debe cuadrar"],
                 ["5", "Verifica", "El Excel marca ✔ o ✘ y desbloquea el fundamento"]];
  pasos.forEach(([n, t, d], i) => {
    const x = 0.5 + i * 2.5;
    card(s, x, 1.8, 2.25, 3.9);
    s.addShape(pres.shapes.OVAL, { x: x + 0.7, y: 2.05, w: 0.85, h: 0.85, fill: { color: i === 4 ? C.accent2 : C.accent1 }, line: { color: C.background1 }, objectName: "paso" });
    s.addText(n, { x: x + 0.7, y: 2.05, w: 0.85, h: 0.85, align: "center", valign: "middle", fontSize: 24, bold: true, color: C.background1, isTextBox: true, margin: 0 });
    s.addText(t, { x: x + 0.15, y: 3.1, w: 1.95, h: 0.5, align: "center", fontSize: 18, bold: true, color: C.text2, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(d, { x: x + 0.2, y: 3.7, w: 1.85, h: 1.8, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, valign: "top" });
  });
  s.addText("Regla de oro: antes de cargar o abonar, pregúntate qué activo existe hoy y qué norma lo rige.", { x: 0.5, y: 6.05, w: 12.3, h: 0.5, fontSize: 16, italic: true, color: C.accent2, isTextBox: true, margin: 0 });

  // ---------- Mapa ----------
  s = pres.addSlide({ masterName: "CONTENIDO", sectionTitle: "Inicio" });
  s.addText("Mapa de las 26 sumarias", { placeholder: "title" });
  BLOQUES.forEach(([b, n], i) => {
    const items = DATA.filter(d => d.bloque.startsWith(b));
    const x = 0.5 + i * 2.5;
    card(s, x, 1.6, 2.3, 5.1);
    badge(s, b, x + 0.75, 1.75, 0.8);
    s.addText(n, { x: x + 0.1, y: 2.65, w: 2.1, h: 0.75, align: "center", fontSize: 15, bold: true, color: C.text2, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(items.map((d, k) => ({ text: d.code, options: { bullet: false, breakLine: k < items.length - 1 } })),
      { x: x + 0.2, y: 3.5, w: 1.9, h: 3.0, align: "center", fontSize: 16, color: C.accent2, bold: true, isTextBox: true, margin: 0, valign: "top", paraSpaceAfter: 2 });
  });

  // ---------- Por bloque ----------
  for (const [b, nombre, sub] of BLOQUES) {
    const sec = `${b} · ${nombre}`;
    pres.addSection({ title: sec });
    s = pres.addSlide({ masterName: "SECCION", sectionTitle: sec });
    s.addText(`Bloque ${b} · ${nombre}`, { placeholder: "title" });
    s.addText(sub, { placeholder: "body" });
    const items = DATA.filter(d => d.bloque.startsWith(b));
    s.addText(items.map(d => d.code).join("   ·   "), { x: 0.8, y: 5.2, w: 11.7, h: 0.5, fontSize: 18, bold: true, color: C.background1, isTextBox: true, margin: 0 });

    for (const d of items) {
      const sol = () => {
        if (!NOTAS) return;
        const lines = [`SOLUCIÓN ${d.code} – ${d.titulo}`, "", "CÁLCULOS:"];
        d.calcs.forEach((c, i) => lines.push(`  ${i + 1}. ${c[0]}: ${c[1]}   (${c[2]})`));
        d.asientos.forEach((a, i) => {
          lines.push("", `ASIENTO ${i + 1} – ${a.glosa}:`);
          a.sol.forEach(l => lines.push(l[1] ? `  D  ${l[0]}  ${l[1]}` : `        H  ${l[0]}  ${l[2]}`));
        });
        lines.push("", "FUNDAMENTO: " + d.expl);
        return lines.join("\n");
      };

      // Lámina 1: el caso
      s = pres.addSlide({ masterName: "CONTENIDO", sectionTitle: sec });
      s.addText(`${d.code} · ${d.titulo}`, { placeholder: "title" });
      badge(s, d.code, 11.95, 0.35, 0.95);
      card(s, 0.5, 1.55, 4.6, 5.25);
      s.addText("EL CASO", { x: 0.75, y: 1.7, w: 4.1, h: 0.4, fontSize: 14, bold: true, color: C.accent2, isTextBox: true, margin: 0, charSpacing: 2 });
      s.addText(d.contexto, { x: 0.75, y: 2.15, w: 4.1, h: 3.7, fontSize: 15, color: C.text1, isTextBox: true, margin: 0, valign: "top" });
      s.addText(`Norma: ${d.norma}`, { x: 0.75, y: 5.95, w: 4.1, h: 0.7, fontSize: 12, italic: true, color: C.accent4, isTextBox: true, margin: 0, valign: "bottom" });
      s.addText("DATOS", { x: 5.5, y: 1.6, w: 7.3, h: 0.4, fontSize: 14, bold: true, color: C.accent2, isTextBox: true, margin: 0, charSpacing: 2 });
      const rows = d.datos.map((r, i) => [
        { text: r[0], options: { fontSize: 14, color: C.text1, fill: { color: i % 2 ? C.background1 : C.background2 } } },
        { text: r[1], options: { fontSize: 14, bold: true, color: C.text2, align: "right", fill: { color: i % 2 ? C.background1 : C.background2 } } },
      ]);
      s.addTable(rows, { x: 5.5, y: 2.05, w: 7.3, colW: [5.1, 2.2], rowH: 0.5, border: { type: "solid", pt: 0.5, color: "D9E5DC" }, valign: "middle", margin: [0.05, 0.1, 0.05, 0.1] });
      if (NOTAS) s.addNotes(sol());

      // Lámina 2: piensa y calcula
      s = pres.addSlide({ masterName: "CONTENIDO", sectionTitle: sec });
      s.addText(`${d.code} · Piensa antes de calcular`, { placeholder: "title" });
      badge(s, d.code, 11.95, 0.35, 0.95);
      s.addText("PREGUNTAS PARA DISCUTIR", { x: 0.5, y: 1.55, w: 6.4, h: 0.4, fontSize: 14, bold: true, color: C.accent2, isTextBox: true, margin: 0, charSpacing: 2 });
      (Q[d.code] || []).forEach((q, i) => {
        const y = 2.05 + i * 1.55;
        card(s, 0.5, y, 6.4, 1.35);
        s.addShape(pres.shapes.OVAL, { x: 0.7, y: y + 0.3, w: 0.75, h: 0.75, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "pregunta" });
        s.addText("?", { x: 0.7, y: y + 0.3, w: 0.75, h: 0.75, align: "center", valign: "middle", fontSize: 24, bold: true, color: C.background1, isTextBox: true, margin: 0 });
        s.addText(q, { x: 1.65, y: y + 0.1, w: 5.1, h: 1.15, fontSize: 15, color: C.text1, isTextBox: true, margin: 0, valign: "middle" });
      });
      s.addText("LO QUE DEBES CALCULAR", { x: 7.3, y: 1.55, w: 5.5, h: 0.4, fontSize: 14, bold: true, color: C.accent2, isTextBox: true, margin: 0, charSpacing: 2 });
      const n = d.calcs.length;
      const rh = Math.min(0.75, 4.9 / n);
      d.calcs.forEach((c, i) => {
        const y = 2.05 + i * rh;
        s.addShape(pres.shapes.OVAL, { x: 7.3, y: y + (rh - 0.42) / 2, w: 0.42, h: 0.42, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "num" });
        s.addText(String(i + 1), { x: 7.3, y: y + (rh - 0.42) / 2, w: 0.42, h: 0.42, align: "center", valign: "middle", fontSize: 14, bold: true, color: C.background1, isTextBox: true, margin: 0 });
        s.addText(c[0], { x: 7.85, y, w: 3.35, h: rh, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, valign: "middle" });
        s.addShape(pres.shapes.RECTANGLE, { x: 11.3, y: y + (rh - 0.45) / 2, w: 1.5, h: 0.45, fill: { color: "FFF2B3" }, line: { color: "D9C77A", width: 0.75 }, objectName: "casilla" });
        s.addText("$ ?", { x: 11.3, y: y + (rh - 0.45) / 2, w: 1.5, h: 0.45, align: "center", valign: "middle", fontSize: 14, color: "8A7A2E", isTextBox: true, margin: 0 });
      });
      if (NOTAS) s.addNotes(sol());

      // Lámina 3: arma el asiento
      s = pres.addSlide({ masterName: "CONTENIDO", sectionTitle: sec });
      const na = d.asientos.length;
      s.addText(`${d.code} · Arma ${na > 1 ? "los asientos" : "el asiento"}`, { placeholder: "title" });
      badge(s, d.code, 11.95, 0.35, 0.95);
      const cols = na === 1 ? 1 : 2;
      const tw = cols === 1 ? 9.0 : 6.0;
      const top = 1.5;
      const avail = 4.35;
      const rowsCount = Math.ceil(na / 2);
      const blockH = avail / rowsCount;
      d.asientos.forEach((a, i) => {
        const col = cols === 1 ? 0 : i % 2;
        const row = cols === 1 ? 0 : Math.floor(i / 2);
        const x = cols === 1 ? 0.5 : 0.5 + col * 6.3;
        const y = top + row * blockH;
        s.addText(`Asiento ${i + 1}: ${a.glosa}`, { x, y, w: tw, h: 0.4, fontSize: 14, bold: true, color: C.accent2, isTextBox: true, margin: 0 });
        const nrows = a.n;
        const rH = Math.min(0.45, (blockH - 0.6) / (nrows + 1));
        const hdr = ["Cuenta", "Debe", "Haber"].map(t => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 }, fontSize: 14, align: t === "Cuenta" ? "left" : "center" } }));
        const body = Array.from({ length: nrows }, () => [{ text: "" }, { text: "" }, { text: "" }]);
        s.addTable([hdr, ...body], { x, y: y + 0.42, w: tw, colW: cols === 1 ? [5.4, 1.8, 1.8] : [3.4, 1.3, 1.3], rowH: rH, border: { type: "solid", pt: 0.75, color: "BFBFBF" }, fill: { color: C.background1 }, fontSize: 14, valign: "middle" });
      });
      if (cols === 1) {
        card(s, 9.8, 1.9, 3.0, 2.6);
        s.addText("RECUERDA", { x: 10.0, y: 2.05, w: 2.6, h: 0.4, fontSize: 14, bold: true, color: C.accent2, isTextBox: true, margin: 0, charSpacing: 2 });
        s.addText("Total Debe = total Haber.\nEl Excel acepta las líneas en cualquier orden.", { x: 10.0, y: 2.5, w: 2.6, h: 1.8, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, valign: "top" });
      }
      card(s, 0.5, 5.95, 12.3, 0.9, "FCEEF0");
      s.addText([{ text: "Pista: ", options: { bold: true, color: C.accent2 } }, { text: d.pista, options: { color: C.text1 } }],
        { x: 0.7, y: 6.0, w: 11.9, h: 0.8, fontSize: 14, isTextBox: true, margin: 0, valign: "middle" });
      if (NOTAS) s.addNotes(sol());
    }
  }

  // ---------- Cierre ----------
  pres.addSection({ title: "Cierre" });
  s = pres.addSlide({ masterName: "PORTADA", sectionTitle: "Cierre" });
  s.addText("Cinco ideas para llevarse", { x: 0.8, y: 0.8, w: 11.7, h: 0.9, fontSize: 40, bold: true, color: C.background1, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  const ideas = [
    "El árbol es NIC 16 y la fruta es NIC 41: dos activos y dos cuentas acumuladoras distintas.",
    "'Plantaciones en formación' se cierra en la madurez productiva; desde ahí se deprecia.",
    "Al revaluar, la depreciación acumulada se elimina, pero el gasto por depreciación continúa.",
    "En un activo revaluado, el deterioro rebaja primero el superávit (ORI) y el exceso va a resultados.",
    "El superávit nunca se recicla a resultados; los cambios de valor de la fruta van siempre a resultados.",
  ];
  ideas.forEach((t, i) => {
    const y = 2.0 + i * 0.95;
    s.addShape(pres.shapes.OVAL, { x: 0.8, y, w: 0.7, h: 0.7, fill: { color: C.accent2 }, line: { color: C.background1 }, objectName: "idea" });
    s.addText(String(i + 1), { x: 0.8, y, w: 0.7, h: 0.7, align: "center", valign: "middle", fontSize: 20, bold: true, color: C.background1, isTextBox: true, margin: 0 });
    s.addText(t, { x: 1.75, y, w: 10.8, h: 0.7, fontSize: 18, color: C.background1, isTextBox: true, margin: 0, valign: "middle" });
  });

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("ok", OUT);
})();
