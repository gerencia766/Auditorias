/* =====================================================================
   PRESENTACIÓN DE RESULTADOS (PowerPoint editable)
   construirPresentacion(pptx, d): arma las diapositivas a partir de un
   objeto de datos plano (sin DOM), para poder probarlo fuera del navegador.
   La app arma "d" en exportPptx() (sst.html) y usa PptxGenJS 4.
   ===================================================================== */
(function (raiz) {
  "use strict";

  const C = {
    navy: "0B2440", blue: "1D71B8", teal: "05DEC2", ok: "2F7D4F", mej: "C58A2E", no: "C0392B",
    na: "7A7A72", gris: "6A7A8C", texto: "1F2D3D", suave: "56667C", linea: "E3E8EE", fondo: "F3F6FA", vacio: "E8EEF5",
    azulClaro: "A9C3DC"
  };
  const FONT = "Calibri";
  const W = 13.333, H = 7.5, MX = 0.6;               // diapositiva 16:9 y margen lateral

  const num = (v, dec) => Number(v || 0).toFixed(dec == null ? 1 : dec).replace(".", ",");
  const pctTxt = (v, dec) => num(v, dec) + " %";
  function corta(t, n) {
    t = String(t || "").replace(/\s+/g, " ").trim();
    if (t.length <= n) return t;
    const c = t.slice(0, n), i = c.lastIndexOf(" ");
    return (i > n * 0.6 ? c.slice(0, i) : c).replace(/[\s,.;:]+$/, "") + "…";
  }
  const colorCat = k => ({ ace: C.ok, mod: C.mej, crit: C.no }[k] || C.blue);
  const colorPct = p => p >= 86 ? C.ok : p >= 61 ? C.mej : C.no;
  const trozos = (arr, n) => { const out = []; for (let i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n)); return out; };

  function construirPresentacion(pptx, d) {
    pptx.layout = "LAYOUT_WIDE";
    pptx.author = "Saber Laboral S.A.S.";
    pptx.company = "Saber Laboral S.A.S.";
    pptx.title = `Resultados de auditoría ${d.corto} · ${d.empresa}`;
    pptx.subject = d.sistema;
    pptx.theme = { headFontFace: FONT, bodyFontFace: FONT };

    const pie = `Saber Laboral S.A.S. · Confidencial · ${d.empresa}`;
    pptx.defineSlideMaster({
      title: "CONTENIDO",
      background: { color: "FFFFFF" },
      objects: [
        { rect: { x: 0, y: 0, w: W, h: 0.09, fill: { color: C.teal } } },
        { line: { x: MX, y: H - 0.55, w: W - 2 * MX, h: 0, line: { color: C.linea, width: 1 } } },
        { text: { text: pie, options: { x: MX, y: H - 0.5, w: 9, h: 0.35, fontFace: FONT, fontSize: 10, color: C.gris } } }
      ],
      slideNumber: { x: W - MX - 0.6, y: H - 0.5, w: 0.6, h: 0.35, fontFace: FONT, fontSize: 10, color: C.gris, align: "right" }
    });

    const nueva = (kicker, titulo) => {
      const s = pptx.addSlide({ masterName: "CONTENIDO" });
      s.addText(kicker.toUpperCase(), { x: MX, y: 0.35, w: W - 2 * MX, h: 0.3, fontFace: FONT, fontSize: 11, bold: true, color: C.blue, charSpacing: 2, margin: 0 });
      s.addText(titulo, { x: MX, y: 0.65, w: W - 2 * MX, h: 0.7, fontFace: FONT, fontSize: 28, bold: true, color: C.navy, margin: 0, valign: "top" });
      return s;
    };
    const U = d.unidad;            // "Ítem" | "Paso"
    const u = U.toLowerCase();
    const plural = (n, a, b) => n === 1 ? a : b;

    /* ---------- 1. Portada ---------- */
    {
      const s = pptx.addSlide();
      s.background = { color: "FFFFFF" };
      const wIzq = 8.2;
      s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: wIzq, h: H, fill: { color: C.navy }, line: { type: "none" } });
      s.addShape(pptx.ShapeType.rect, { x: wIzq, y: 0, w: 0.1, h: H, fill: { color: C.teal }, line: { type: "none" } });
      s.addText("PRESENTACIÓN DE RESULTADOS", { x: 0.8, y: 0.9, w: 7, h: 0.35, fontFace: FONT, fontSize: 13, bold: true, color: C.teal, charSpacing: 3, margin: 0 });
      s.addText(`Auditoría al ${d.pesv ? "Plan Estratégico de Seguridad Vial" : "Sistema de Gestión de la Seguridad y Salud en el Trabajo"}`,
        { x: 0.8, y: 1.35, w: 7, h: 1.5, fontFace: FONT, fontSize: 30, bold: true, color: "FFFFFF", margin: 0, valign: "top" });
      s.addText(d.normas, { x: 0.8, y: 2.95, w: 7, h: 0.4, fontFace: FONT, fontSize: 13, color: C.azulClaro, margin: 0 });
      s.addText("EMPRESA AUDITADA", { x: 0.8, y: 4.05, w: 7, h: 0.3, fontFace: FONT, fontSize: 11, bold: true, color: C.azulClaro, charSpacing: 2, margin: 0 });
      s.addText(corta(d.empresa, 90), { x: 0.8, y: 4.35, w: 7, h: 1.0, fontFace: FONT, fontSize: 26, bold: true, color: "FFFFFF", margin: 0, valign: "top" });
      s.addText([d.nit ? `NIT ${d.nit}` : "", d.ubicacion].filter(Boolean).join(" · "),
        { x: 0.8, y: 5.4, w: 7, h: 0.35, fontFace: FONT, fontSize: 13, color: C.azulClaro, margin: 0 });
      s.addText([
        { text: d.fecha || "", options: { bold: true, color: "FFFFFF", breakLine: true } },
        { text: d.lider ? `Auditor líder: ${d.lider}` : "", options: { color: C.azulClaro } }
      ], { x: 0.8, y: 6.15, w: 7, h: 0.7, fontFace: FONT, fontSize: 13, margin: 0, valign: "top" });

      // logos a la derecha, apilados y centrados
      const logos = (d.logos || []).slice(0, 3);
      const xL = wIzq + 0.6, wL = W - xL - 0.6, maxH = logos.length > 2 ? 1.4 : 1.9;
      let yL = 1.0;
      logos.forEach(l => {
        const r = (l.w && l.h) ? l.w / l.h : 2;
        let w = wL, h = w / r; if (h > maxH) { h = maxH; w = h * r; }
        s.addImage({ data: l.data, x: xL + (wL - w) / 2, y: yL, w, h });
        yL += h + 0.5;
      });
      s.addText("Saber Laboral S.A.S.", { x: xL, y: H - 0.9, w: wL, h: 0.4, fontFace: FONT, fontSize: 14, bold: true, color: C.blue, align: "center", margin: 0 });
    }

    /* ---------- 2. Resultado global ---------- */
    {
      const s = nueva("Resultado global", `Cumplimiento ${d.pesv ? "del PESV" : "del SG-SST"}: ${pctTxt(d.pct)}`);
      const col = colorCat(d.cat.k);
      const pct = Math.max(0, Math.min(100, d.pct));
      s.addChart(pptx.ChartType.doughnut, [{ name: "Resultado", labels: ["Cumplimiento", "Brecha"], values: [+pct.toFixed(1), +(100 - pct).toFixed(1)] }], {
        x: MX, y: 1.6, w: 4.6, h: 4.6, holeSize: 72, chartColors: [col, C.vacio], showLegend: false, showLabel: false, showValue: false,
        showPercent: false, showTitle: false, dataBorder: { pt: 0, color: "FFFFFF" }
      });
      s.addText(pctTxt(d.pct), { x: MX + 0.8, y: 3.45, w: 3.0, h: 0.9, fontFace: FONT, fontSize: 34, bold: true, color: col, align: "center", valign: "middle", margin: 0 });
      s.addText(d.cat.label, { x: MX, y: 6.15, w: 4.6, h: 0.45, fontFace: FONT, fontSize: 18, bold: true, color: col, align: "center", margin: 0 });

      const xD = 5.9, wD = W - xD - MX;
      s.addText(`Se evaluaron ${d.n.evaluados} de ${d.n.total} ${d.pesv ? "pasos" : "estándares"} ${d.pesv ? "de la metodología" : "mínimos aplicables"}${d.pesv ? ` (${d.setTxt})` : ""}.` +
        (d.n.na ? ` ${d.n.na} ${plural(d.n.na, "no aplica", "no aplican")} para la empresa.` : ""),
        { x: xD, y: 1.75, w: wD, h: 0.8, fontFace: FONT, fontSize: 15, color: C.texto, margin: 0, valign: "top" });
      const kpis = [
        { n: d.n.cumple, l: plural(d.n.cumple, "Conforme", "Conformes"), c: C.ok },
        { n: d.n.mej, l: "Con oportunidad de mejora", c: C.mej },
        { n: d.n.no, l: plural(d.n.no, "No conformidad", "No conformidades"), c: C.no },
        { n: d.n.na, l: "No aplica", c: C.na }
      ];
      const gw = 0.25, kw = (wD - gw) / 2, kh = 1.45;
      kpis.forEach((k, i) => {
        const x = xD + (i % 2) * (kw + gw), y = 2.75 + Math.floor(i / 2) * (kh + gw);
        s.addShape(pptx.ShapeType.rect, { x, y, w: kw, h: kh, fill: { color: C.fondo }, line: { type: "none" } });
        s.addShape(pptx.ShapeType.rect, { x, y, w: 0.09, h: kh, fill: { color: k.c }, line: { type: "none" } });
        s.addText(String(k.n), { x: x + 0.3, y: y + 0.15, w: kw - 0.4, h: 0.7, fontFace: FONT, fontSize: 34, bold: true, color: k.c, margin: 0 });
        s.addText(k.l, { x: x + 0.3, y: y + 0.88, w: kw - 0.4, h: 0.4, fontFace: FONT, fontSize: 13, color: C.suave, margin: 0 });
      });
      const escala = d.pesv
        ? "Nivel de implementación: alta ≥ 86 %, media 61–85 %, baja ≤ 60 %."
        : "Valoración (Res. 0312 de 2019): aceptable > 85 %, moderadamente aceptable 61–85 %, crítico ≤ 60 %.";
      s.addText(escala + (d.n.pend ? `  Atención: ${d.n.pend} ${plural(d.n.pend, u, u + "s")} sin calificar; el resultado es parcial.` : ""),
        { x: xD, y: 6.15, w: wD, h: 0.5, fontFace: FONT, fontSize: 11, color: d.n.pend ? C.no : C.gris, margin: 0, valign: "top" });
    }

    /* ---------- 3. Resultados por estándar / fase ---------- */
    {
      const s = nueva(d.pesv ? "Resultados por fase y por paso" : "Resultados por estándar y ciclo PHVA",
        d.pesv ? "¿Dónde está más fuerte y más débil el PESV?" : "¿Dónde está más fuerte y más débil el sistema?");
      const ordenados = d.grupos.slice();
      const barOpts = (titulo) => ({
        barDir: "bar", catAxisOrientation: "maxMin", valAxisMinVal: 0, valAxisMaxVal: 100, valAxisMajorUnit: 25,
        chartColors: [C.blue], showValue: true, dataLabelFormatCode: '0"%"', dataLabelPosition: "outEnd", dataLabelFontSize: 12,
        dataLabelColor: C.navy, dataLabelFontBold: true, catAxisLabelFontSize: 12, catAxisLabelColor: C.texto, catAxisLabelFontFace: FONT,
        valAxisLabelFontSize: 10, valAxisLabelColor: C.gris, valGridLine: { color: C.linea, size: 1 }, catGridLine: { style: "none" },
        showLegend: false, showTitle: true, title: titulo, titleFontSize: 13, titleColor: C.suave, titleFontFace: FONT, barGapWidthPct: 60
      });
      const datos = arr => [{ name: "Cumplimiento (%)", labels: arr.map(g => g.nombre), values: arr.map(g => Math.round(g.pct)) }];
      if (!d.pesv) {
        s.addChart(pptx.ChartType.bar, datos(ordenados), { x: MX, y: 1.55, w: 7.3, h: 5.0, ...barOpts("Cumplimiento por estándar (%)") });
        s.addChart(pptx.ChartType.bar, datos(d.ciclos), {
          x: 8.1, y: 1.55, w: W - 8.1 - MX, h: 5.0, ...barOpts("Cumplimiento por ciclo PHVA (%)"), barDir: "col", catAxisOrientation: "minMax", chartColors: [C.teal]
        });
      } else {
        s.addChart(pptx.ChartType.bar, datos(ordenados), { x: MX, y: 1.55, w: 5.6, h: 5.0, ...barOpts("Cumplimiento por fase (%)") });
        // mapa de pasos
        const cols = 6, gx = 0.12, x0 = 6.6, wG = W - x0 - MX, cw = (wG - (cols - 1) * gx) / cols, ch = 0.82;
        s.addText("Resultado de cada paso", { x: x0, y: 1.6, w: wG, h: 0.35, fontFace: FONT, fontSize: 13, color: C.suave, align: "center", margin: 0 });
        const colV = { cumple: C.ok, no: C.no, mejora: C.mej, na: C.na };
        d.pasos.forEach((p, i) => {
          const x = x0 + (i % cols) * (cw + gx), y = 2.1 + Math.floor(i / cols) * (ch + gx);
          const bg = colV[p.v] || C.vacio, fg = p.v ? "FFFFFF" : C.suave;
          s.addShape(pptx.ShapeType.roundRect, { x, y, w: cw, h: ch, rectRadius: 0.08, fill: { color: bg }, line: { type: "none" } });
          s.addText(p.c, { x, y, w: cw, h: ch, fontFace: FONT, fontSize: 15, bold: true, color: fg, align: "center", valign: "middle", margin: 0 });
        });
        const filas = Math.ceil(d.pasos.length / cols), yLey = 2.1 + filas * (ch + gx) + 0.15;
        [["cumple", "Conforme"], ["mejora", "Con O.M."], ["no", "No conforme"], ["na", "No aplica"]].forEach(([k, l], i) => {
          const x = x0 + i * (wG / 4);
          s.addShape(pptx.ShapeType.rect, { x, y: yLey + 0.06, w: 0.18, h: 0.18, fill: { color: colV[k] }, line: { type: "none" } });
          s.addText(l, { x: x + 0.24, y: yLey, w: wG / 4 - 0.3, h: 0.3, fontFace: FONT, fontSize: 11, color: C.texto, margin: 0 });
        });
      }
      const debil = d.grupos.slice().sort((a, b) => a.pct - b.pct).filter(g => g.pct < 100).slice(0, 2);
      if (debil.length) s.addText(`Menor cumplimiento: ${debil.map(g => `${g.nombre} (${Math.round(g.pct)} %)`).join(" y ")}.`,
        { x: MX, y: 6.55, w: W - 2 * MX, h: 0.35, fontFace: FONT, fontSize: 13, bold: true, color: C.navy, margin: 0 });
    }

    /* ---------- 4. Fortalezas y debilidades ---------- */
    {
      const s = nueva("Balance de la auditoría", "Fortalezas y aspectos por mejorar");
      const wc = (W - 2 * MX - 0.4) / 2;
      [[d.fortalezas, "Fortalezas", C.ok], [d.debilidades, "Aspectos por mejorar", C.no]].forEach(([t, tit, col], i) => {
        const x = MX + i * (wc + 0.4), y = 1.6, h = 4.85;
        s.addShape(pptx.ShapeType.rect, { x, y, w: wc, h, fill: { color: C.fondo }, line: { type: "none" } });
        s.addShape(pptx.ShapeType.rect, { x, y, w: wc, h: 0.09, fill: { color: col }, line: { type: "none" } });
        s.addText(tit, { x: x + 0.3, y: y + 0.3, w: wc - 0.6, h: 0.45, fontFace: FONT, fontSize: 18, bold: true, color: col, margin: 0 });
        s.addText(corta(t || "—", 620), { x: x + 0.3, y: y + 0.9, w: wc - 0.6, h: h - 1.1, fontFace: FONT, fontSize: 16, color: C.texto, margin: 0, valign: "top", paraSpaceAfter: 6 });
      });
    }

    /* ---------- 5. Hallazgos (no conformidades y oportunidades de mejora) ---------- */
    const hallazgos = (lista, kicker, color, etiqueta) => {
      const grupos = trozos(lista, 3);
      grupos.forEach((g, gi) => {
        const s = nueva(kicker + (grupos.length > 1 ? ` · ${gi + 1} de ${grupos.length}` : ""),
          `${lista.length} ${etiqueta(lista.length)}`);
        const y0 = 1.55, hc = 1.55, gap = 0.12;
        g.forEach((h, i) => {
          const y = y0 + i * (hc + gap);
          s.addShape(pptx.ShapeType.rect, { x: MX, y, w: W - 2 * MX, h: hc, fill: { color: C.fondo }, line: { type: "none" } });
          s.addShape(pptx.ShapeType.rect, { x: MX, y, w: 0.09, h: hc, fill: { color }, line: { type: "none" } });
          s.addText([
            { text: `${U} ${h.c}  `, options: { bold: true, color } },
            { text: corta(h.d, 110), options: { bold: true, color: C.navy } }
          ], { x: MX + 0.3, y: y + 0.12, w: W - 2 * MX - 0.5, h: 0.4, fontFace: FONT, fontSize: 15, margin: 0, valign: "top" });
          const wHal = 6.6, xRec = MX + 0.3 + wHal + 0.3, wRec = W - MX - 0.2 - xRec;
          s.addText([
            { text: "Hallazgo: ", options: { bold: true, color: C.suave } },
            { text: corta(h.obs || "(sin hallazgo redactado)", 300), options: { color: C.texto } }
          ], { x: MX + 0.3, y: y + 0.55, w: wHal, h: hc - 0.65, fontFace: FONT, fontSize: 13.5, margin: 0, valign: "top" });
          s.addText([
            { text: "Recomendación: ", options: { bold: true, color: C.suave } },
            { text: corta(h.rec || "(sin recomendación)", 230), options: { color: C.texto } }
          ], { x: xRec, y: y + 0.55, w: wRec, h: hc - 0.65, fontFace: FONT, fontSize: 13.5, margin: 0, valign: "top" });
        });
      });
    };
    if (d.nc.length) hallazgos(d.nc, "Hallazgos · No conformidades", C.no, n => plural(n, "no conformidad", "no conformidades"));
    if (d.om.length) hallazgos(d.om, "Hallazgos · Oportunidades de mejora", C.mej, n => plural(n, "conformidad con oportunidad de mejora", "conformidades con oportunidad de mejora"));
    if (!d.nc.length && !d.om.length) {
      const s = nueva("Hallazgos", "No se registraron hallazgos");
      s.addText(`Todos los ${d.pesv ? "pasos" : "estándares"} evaluados resultaron conformes.`, { x: MX, y: 1.7, w: W - 2 * MX, h: 0.6, fontFace: FONT, fontSize: 18, color: C.texto, margin: 0 });
    }

    /* ---------- 6. Comparativo con la auditoría anterior ---------- */
    if (d.base) {
      const b = d.base;
      const s = nueva("Auditoría de seguimiento", `Comparativo con la auditoría anterior (${b.fecha || "—"})`);
      s.addChart(pptx.ChartType.bar, [
        { name: "Anterior", labels: b.grupos.map(g => g.nombre), values: b.grupos.map(g => Math.round(g.ant)) },
        { name: "Actual", labels: b.grupos.map(g => g.nombre), values: b.grupos.map(g => Math.round(g.act)) }
      ], {
        x: MX, y: 1.55, w: 8.2, h: 5.0, barDir: "bar", barGrouping: "clustered", catAxisOrientation: "maxMin",
        valAxisMinVal: 0, valAxisMaxVal: 100, valAxisMajorUnit: 25, chartColors: [C.azulClaro, C.blue],
        showValue: true, dataLabelFormatCode: '0"%"', dataLabelFontSize: 10, dataLabelColor: C.navy,
        catAxisLabelFontSize: 11, catAxisLabelColor: C.texto, valAxisLabelFontSize: 10, valAxisLabelColor: C.gris,
        valGridLine: { color: C.linea, size: 1 }, showLegend: true, legendPos: "b", legendFontSize: 12, barGapWidthPct: 50
      });
      const x = 9.2, w = W - x - MX, delta = d.pct - b.pct, colD = delta > 0 ? C.ok : delta < 0 ? C.no : C.gris;
      s.addText("Variación del resultado global", { x, y: 1.7, w, h: 0.35, fontFace: FONT, fontSize: 13, color: C.suave, margin: 0 });
      s.addText(`${delta > 0 ? "+" : ""}${num(delta)} pts`, { x, y: 2.05, w, h: 0.8, fontFace: FONT, fontSize: 38, bold: true, color: colD, margin: 0 });
      s.addText(`${pctTxt(b.pct)} → ${pctTxt(d.pct)}`, { x, y: 2.85, w, h: 0.4, fontFace: FONT, fontSize: 14, color: C.texto, margin: 0 });
      const ef = b.eficacia, tot = ef.eficaz + ef.parcial + ef.persiste + ef.pend;
      s.addText("Hallazgos anteriores", { x, y: 3.6, w, h: 0.35, fontFace: FONT, fontSize: 13, color: C.suave, margin: 0 });
      if (!tot) s.addText("La auditoría anterior no registró hallazgos.", { x, y: 4.0, w, h: 0.6, fontFace: FONT, fontSize: 13, color: C.texto, margin: 0 });
      else [[ef.eficaz, "Cerrados (acción eficaz)", C.ok], [ef.parcial, "Mejoraron parcialmente", C.mej], [ef.persiste, "Persisten", C.no], [ef.pend, "Por verificar", C.gris]]
        .filter(r => r[0]).forEach(([n, l, c], i) => {
          const y = 4.0 + i * 0.6;
          s.addText(String(n), { x, y, w: 0.7, h: 0.5, fontFace: FONT, fontSize: 24, bold: true, color: c, margin: 0 });
          s.addText(l, { x: x + 0.75, y: y + 0.05, w: w - 0.75, h: 0.45, fontFace: FONT, fontSize: 13, color: C.texto, margin: 0, valign: "middle" });
        });
    }

    /* ---------- 7. Plan de acción ---------- */
    if (d.nc.length) {
      const grupos = trozos(d.nc, 5);
      grupos.forEach((g, gi) => {
        const s = nueva("Plan de acción" + (grupos.length > 1 ? ` · ${gi + 1} de ${grupos.length}` : ""), "Acciones para cerrar las no conformidades");
        const cab = (t, al) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: C.navy }, align: al || "left" } });
        const filas = [[cab("N.º", "center"), cab(`${U} / no conformidad`), cab("Acción recomendada"), cab("Responsable"), cab("Fecha compromiso")]];
        g.forEach((h, i) => {
          const bg = i % 2 ? C.fondo : "FFFFFF";
          const cel = (t, o) => ({ text: t, options: Object.assign({ fill: { color: bg } }, o || {}) });
          filas.push([
            cel(String(gi * 5 + i + 1), { align: "center", bold: true }),
            cel([{ text: `${h.c} `, options: { bold: true, color: C.no } }, { text: corta(h.d, 90), options: { color: C.texto } }]),
            cel(corta(h.rec || "(sin recomendación registrada)", 210)),
            cel(""), cel("")
          ]);
        });
        s.addTable(filas, {
          x: MX, y: 1.55, w: W - 2 * MX, colW: [0.6, 3.6, 4.85, 1.5, 1.583], fontFace: FONT, fontSize: 12, color: C.texto,
          border: { type: "solid", pt: 0.75, color: C.linea }, valign: "top", margin: 0.08, autoPage: false
        });
        if (gi === grupos.length - 1) s.addText("La empresa define responsables y fechas de cumplimiento según sus procesos internos.",
          { x: MX, y: 6.55, w: W - 2 * MX, h: 0.3, fontFace: FONT, fontSize: 11, italic: true, color: C.gris, margin: 0 });
      });
    }

    /* ---------- 8. Conclusiones ---------- */
    {
      const s = nueva("Conclusiones", "Conclusiones de la auditoría");
      const tc = corta(d.conclusiones || "—", 950), fs = tc.length > 700 ? 17 : 19;
      s.addShape(pptx.ShapeType.rect, { x: MX, y: 1.6, w: 0.09, h: 4.7, fill: { color: colorCat(d.cat.k) }, line: { type: "none" } });
      s.addText(tc, { x: MX + 0.35, y: 1.6, w: W - 2 * MX - 0.35, h: 4.7, fontFace: FONT, fontSize: fs, color: C.texto, margin: 0, valign: "top", paraSpaceAfter: 8 });
    }

    /* ---------- 9. Cierre ---------- */
    {
      const s = pptx.addSlide();
      s.background = { color: C.navy };
      s.addShape(pptx.ShapeType.rect, { x: 0, y: H - 0.12, w: W, h: 0.12, fill: { color: C.teal }, line: { type: "none" } });
      s.addText("Gracias", { x: MX + 0.2, y: 1.2, w: 8, h: 1.1, fontFace: FONT, fontSize: 48, bold: true, color: "FFFFFF", margin: 0 });
      s.addText("Equipo auditor", { x: MX + 0.2, y: 2.75, w: 8, h: 0.35, fontFace: FONT, fontSize: 12, bold: true, color: C.teal, charSpacing: 2, margin: 0 });
      const aud = (d.auditores || []).slice(0, 4);
      s.addText(aud.length ? aud.map((a, i) => [
        { text: a.nombre, options: { bold: true, color: "FFFFFF", breakLine: !a.prof && i < aud.length - 1 } },
        ...(a.prof ? [{ text: `  ·  ${corta(a.prof, 70)}`, options: { color: C.azulClaro, breakLine: i < aud.length - 1 } }] : [])
      ]).flat() : "—", { x: MX + 0.2, y: 3.15, w: 11, h: 1.8, fontFace: FONT, fontSize: 16, margin: 0, valign: "top", paraSpaceAfter: 6 });
      s.addText("Saber Laboral S.A.S. · Consultoría en Seguridad y Salud en el Trabajo", { x: MX + 0.2, y: 5.6, w: 11, h: 0.4, fontFace: FONT, fontSize: 15, bold: true, color: "FFFFFF", margin: 0 });
      s.addText("Documento confidencial, de uso exclusivo de la empresa auditada. El informe de auditoría completo contiene el detalle de la evaluación y sus anexos.",
        { x: MX + 0.2, y: 6.05, w: 11.5, h: 0.6, fontFace: FONT, fontSize: 11, color: C.azulClaro, margin: 0, valign: "top" });
    }
    return pptx;
  }

  raiz.construirPresentacion = construirPresentacion;
  if (typeof module !== "undefined" && module.exports) module.exports = { construirPresentacion };
})(typeof window !== "undefined" ? window : globalThis);
