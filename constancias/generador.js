/*
 * Generador de constancias UVP (navegador y Node).
 *
 * Plantillas (carpeta constancias/):
 *   constancia.pdf               horizontal · una sola plantilla para curso y taller, diciembre y enero
 *   certificado-ia-agentica.pdf  vertical · solo «Introducción a la IA agéntica» (Certificado, 9 h)
 *
 * La constancia horizontal replica la «constancia bien realizada»: todo el texto variable se centra sobre
 * la misma columna blanca (CX) y respeta la distribución de la plantilla; no se imprime el renglón
 * «Impartido el…» (era uno de los errores de la «mal realizada»). Folio y QR de verificación van
 * en la esquina inferior derecha, fuera de la zona de firmas.
 *
 * Tipografía: Roboto (assets/fonts) con fontkit; si no se pudiera cargar, usa Helvetica con la misma distribución.
 * Regla de nombre: 3 h = TALLER; 2 h o de 4 a 12 h = CURSO.
 */
(function (root) {
  "use strict";

  const LIB = typeof PDFLib !== "undefined" ? PDFLib : (typeof require === "function" ? require("pdf-lib") : null);
  const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

  function partes(iso) { const [y, m, d] = String(iso || "").slice(0, 10).split("-").map(Number); return { y, m, d }; }
  function fechaLarga(iso) { const { y, m, d } = partes(iso); return y && m && d ? `${d} de ${MESES[m - 1]} de ${y}` : ""; }
  /* Formato de la plantilla oficial: «a 22 de diciembre 2026». */
  function fechaPlantilla(iso) { const { y, m, d } = partes(iso); return y && m && d ? `${d} de ${MESES[m - 1]} ${y}` : ""; }
  function horasTexto(h) { const n = Number(h); return n ? `${n % 1 ? n.toFixed(1) : n} ${n === 1 ? "hora" : "horas"}` : ""; }

  /* Se conserva por compatibilidad: «Impartido el 21 de diciembre de 2026» (ya no se imprime en la constancia). */
  function fechasTexto(fechas) {
    const list = (fechas || []).filter((f) => /^\d{4}-\d{2}-\d{2}/.test(f));
    if (!list.length) return "Modalidad autogestiva en la plataforma UVP Online";
    if (list.length === 1) return `Impartido el ${fechaLarga(list[0])}`;
    const grupos = [];
    list.forEach((f) => {
      const p = partes(f);
      const g = grupos[grupos.length - 1];
      if (g && g.m === p.m && g.y === p.y) g.d.push(p.d); else grupos.push({ m: p.m, y: p.y, d: [p.d] });
    });
    const unir = (a) => (a.length > 1 ? `${a.slice(0, -1).join(", ")} y ${a[a.length - 1]}` : String(a[0]));
    return "Impartido los días " + grupos.map((g) => `${unir(g.d)} de ${MESES[g.m - 1]} de ${g.y}`).join(" y ");
  }

  function tipoPorHoras(horas, tipo) {
    if (/certific/i.test(tipo || "")) return "CERTIFICADO";
    const h = Number(horas);
    if (h === 3) return "TALLER";
    if (h === 2 || (h >= 4 && h <= 12)) return "CURSO";
    return "REVISIÓN";
  }

  /* Archivo de plantilla: el certificado de IA agéntica es vertical; todo lo demás usa la plantilla horizontal única. */
  function elegirPlantilla(datos) {
    if (tipoPorHoras(datos.horas, datos.tipo) === "CERTIFICADO" || /certificado/i.test(datos.plantilla || "")) return "certificado-ia-agentica.pdf";
    return "constancia.pdf";
  }

  function lineas(font, texto, size, maxWidth) {
    const out = [];
    let actual = "";
    String(texto).split(/\s+/).filter(Boolean).forEach((p) => {
      const prueba = actual ? `${actual} ${p}` : p;
      if (font.widthOfTextAtSize(prueba, size) <= maxWidth || !actual) actual = prueba;
      else { out.push(actual); actual = p; }
    });
    if (actual) out.push(actual);
    return out;
  }

  /* Ajuste automático: reduce la letra y, si hace falta, parte en renglones hasta que quepa en el área. */
  function ajustar(font, texto, { size, min, maxWidth, maxLines }) {
    for (let s = size; s >= min; s -= 0.5) {
      const ls = lineas(font, texto, s, maxWidth);
      if (ls.length <= maxLines && ls.every((l) => font.widthOfTextAtSize(l, s) <= maxWidth)) return { size: s, lines: ls };
    }
    let ls = lineas(font, texto, min, maxWidth);
    if (ls.length > maxLines) { ls = ls.slice(0, maxLines); ls[maxLines - 1] = ls[maxLines - 1].replace(/\s*\S*$/, "…"); }
    return { size: min, lines: ls };
  }

  /* QR de verificación como PNG (requiere la biblioteca qrcode-generator en el navegador). */
  async function qrPng(texto) {
    const q = typeof qrcode !== "undefined" ? qrcode : (root.qrcode || null);
    if (!q || typeof document === "undefined") return null;
    const code = q(0, "M");
    code.addData(texto);
    code.make();
    const n = code.getModuleCount(), cell = 8, margin = 2;
    const canvas = document.createElement("canvas");
    canvas.width = canvas.height = (n + margin * 2) * cell;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.fillStyle = "#241237";
    for (let r = 0; r < n; r++) for (let c = 0; c < n; c++) if (code.isDark(r, c)) ctx.fillRect((c + margin) * cell, (r + margin) * cell, cell, cell);
    const b64 = canvas.toDataURL("image/png").split(",")[1];
    return Uint8Array.from(atob(b64), (ch) => ch.charCodeAt(0));
  }

  /**
   * @param {object} datos { nombre, curso, horas, fechas[], emision, folio, verificarUrl, tipo, rol }
   *        rol = "ponente" imprime «Por haber sido ponente en el curso/taller:».
   * @param {ArrayBuffer|Uint8Array} plantilla bytes de la plantilla elegida con elegirPlantilla()
   * @param {{light:ArrayBuffer, medium:ArrayBuffer, bold:ArrayBuffer}} [fuentes] Roboto; requiere fontkit cargado.
   */
  async function generarConstancia(datos, plantilla, fuentes) {
    if (!LIB) throw new Error("Biblioteca pdf-lib no disponible.");
    const { PDFDocument, StandardFonts, rgb } = LIB;
    const pdf = await PDFDocument.load(plantilla);
    const page = pdf.getPages()[0];
    const { width, height } = page.getSize();

    // Tipografías: Roboto si hay fontkit y archivos; si no, Helvetica (misma distribución).
    let light, medium, bold;
    const fk = typeof fontkit !== "undefined" ? fontkit : (root.fontkit || null);
    if (fuentes && fuentes.light && fuentes.medium && fuentes.bold && fk) {
      try {
        pdf.registerFontkit(fk);
        [light, medium, bold] = await Promise.all([fuentes.light, fuentes.medium, fuentes.bold].map((b) => pdf.embedFont(b, { subset: true })));
      } catch (e) { light = medium = bold = null; }
    }
    if (!light) {
      light = await pdf.embedFont(StandardFonts.Helvetica);
      medium = light;
      bold = await pdf.embedFont(StandardFonts.HelveticaBold);
    }
    const tinta = rgb(0.114, 0.114, 0.106);   // #1d1d1b, como la plantilla
    const negro = rgb(0, 0, 0);
    const gris = rgb(0.42, 0.4, 0.46);
    const morado = rgb(0.44, 0.19, 0.63);

    // `base` = posición de la línea base medida desde el borde superior de la página.
    const at = (texto, font, size, cx, base, color = tinta, align = "center") => {
      const w = font.widthOfTextAtSize(texto, size);
      const x = align === "center" ? cx - w / 2 : align === "right" ? cx - w : cx;
      page.drawText(texto, { x, y: height - base, size, font, color });
      return w;
    };
    const nombre = String(datos.nombre || "").trim().replace(/\s+/g, " ");
    const vertical = height > width;

    if (!vertical) {
      /* ---- Constancia horizontal: medidas tomadas de la «constancia bien realizada» ---- */
      const CX = 469.5;      // centro de la columna blanca (el mismo de «Se otorga la presente» y «Constancia»)
      const W = 462;         // ancho máximo del texto: no invade el arco de color de la izquierda
      const ponente = /ponente/i.test(datos.rol || "");
      const tipo = tipoPorHoras(datos.horas, datos.tipo) === "TALLER" ? "taller" : "curso";

      // «a: Nombre» en una sola línea centrada (si es muy largo, baja el tamaño y luego pasa a dos líneas)
      const n = ajustar(bold, `a: ${nombre}`, { size: 20.4, min: 12, maxWidth: W, maxLines: 2 });
      n.lines.forEach((l, i) => {
        const base = 214.9 + i * n.size * 1.16;
        if (i === 0 && /^a:\s/.test(l)) {
          const aW = bold.widthOfTextAtSize("a: ", n.size), rest = l.slice(3);
          const total = aW + bold.widthOfTextAtSize(rest, n.size);
          at("a:", bold, n.size, CX - total / 2, base, tinta, "left");
          at(rest, bold, n.size, CX - total / 2 + aW, base, negro, "left");
        } else at(l, bold, n.size, CX, base, negro);
      });

      at(ponente ? `Por haber sido ponente en el ${tipo}:` : `Por haber concluido satisfactoriamente el ${tipo}:`, light, 14.2, CX, 271.1);

      // Título de la actividad: hasta 2 renglones a tamaño pleno; si no cabe, achica y llega a 3
      let c = ajustar(medium, datos.curso || "", { size: 16.8, min: 13.5, maxWidth: W, maxLines: 2 });
      if (lineas(medium, datos.curso || "", c.size, W).length > 2) c = ajustar(medium, datos.curso || "", { size: 15, min: 10.5, maxWidth: W, maxLines: 3 });
      const lh = c.size * 1.607;
      c.lines.forEach((l, i) => at(l, medium, c.size, CX, 317.8 + i * lh));
      const last = 317.8 + (c.lines.length - 1) * lh;

      const horas = horasTexto(datos.horas);
      if (horas) at(`con una duración de ${horas}.`, light, 13.5, CX, Math.min(last + 23.2 * (c.size / 16.8), 391));
      // El lema ya está impreso en la plantilla (línea base 411); la fecha va debajo, como en la plantilla oficial
      const fecha = fechaPlantilla(datos.emision);
      if (fecha) at(`H. Puebla de Z. a ${fecha}`, light, 12.8, CX, 428.2);
      await sello(datos, { qrX: width - 72, qrTop: 540, qrSize: 46, textRight: width - 24, textTop: 596 });
    } else {
      // Certificado vertical (IA agéntica): solo nombre y fecha.
      const n = ajustar(light, nombre, { size: 22, min: 13, maxWidth: 440, maxLines: 2 });
      n.lines.forEach((l, i) => {
        const w = at(l, light, n.size, width / 2, 294 + i * n.size * 1.15, morado);
        if (i === n.lines.length - 1) page.drawLine({ start: { x: width / 2 - w / 2, y: height - (297 + i * n.size * 1.15) }, end: { x: width / 2 + w / 2, y: height - (297 + i * n.size * 1.15) }, thickness: 1, color: morado });
      });
      at(`H. Puebla de Z. a ${fechaLarga(datos.emision)}`, bold, 12, 499, 577, rgb(0, 0, 0), "right");
      await sello(datos, { qrX: 40, qrTop: 706, qrSize: 54, textLeft: 102, textTop: 748 });
    }

    async function sello(d, pos) {
      if (!d.folio) return;
      const url = d.verificarUrl || "";
      const png = url ? await qrPng(url) : null;
      if (png) {
        const img = await pdf.embedPng(png);
        page.drawImage(img, { x: pos.qrX, y: height - pos.qrTop - pos.qrSize, width: pos.qrSize, height: pos.qrSize });
      }
      const t1 = `Folio: ${d.folio}`;
      const t2 = "Escanea el QR para verificar su autenticidad";
      if (pos.textLeft) {
        at(t1, bold, 7.5, pos.textLeft, pos.textTop - 10, gris, "left");
        at(t2, light, 6.5, pos.textLeft, pos.textTop, gris, "left");
      } else {
        // horizontal: debajo del QR, alineado a su borde derecho
        at(t1, bold, 7, pos.textRight, pos.qrTop + pos.qrSize + 11, gris, "right");
        at("Verifica con el QR", light, 6, pos.textRight, pos.qrTop + pos.qrSize + 18.5, gris, "right");
      }
      pdf.setKeywords([String(d.folio)]);
    }

    pdf.setTitle(`Constancia - ${nombre}`);
    pdf.setAuthor("Universidad del Valle de Puebla");
    pdf.setSubject("Jornada de Formación y Superación Docente");
    return pdf.save();
  }

  const api = { generarConstancia, elegirPlantilla, fechaLarga, fechaPlantilla, fechasTexto, tipoPorHoras };
  root.GeneradorConstancia = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
