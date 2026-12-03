/* Didacteca · Documento de referencias (v3.1)
 * Arma un .docx con la plantilla de referencias del equipo, sin bibliotecas externas:
 *   Referencias (16 pt, negritas) › Propósito Formativo N (14 pt, negritas) ›
 *   BIBLIOGRÁFICAS / DIGITALES / HEMEROGRÁFICAS / FIGURAS / TABLAS (12 pt, negritas) ›
 *   entradas en Segoe UI 12, sangría francesa de 1.27 cm, alineadas a la izquierda.
 * Carta, márgenes de 3 cm, interlineado sencillo, 8 pt después.
 * Funciona en el panel y en Node (pruebas).
 */
(function (global) {
  "use strict";

  /* ---------- HTML de Word → tramos con cursiva ---------- */
  var ENT = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'", nbsp: " " };
  function decodificar(s) {
    return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, function (m, e) {
      if (e.charAt(0) === "#") { var c = e.charAt(1).toLowerCase() === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return isNaN(c) ? m : String.fromCodePoint(c); }
      return ENT.hasOwnProperty(e.toLowerCase()) ? ENT[e.toLowerCase()] : m;
    });
  }
  // html: lo que devuelve paragraph.getHtml() → [{t, i}]
  function tramosDeHtml(html) {
    html = String(html || "");
    var clasesCursiva = {};
    html.replace(/<style[^>]*>([\s\S]*?)<\/style>/gi, function (m, css) {
      css.replace(/([^{}]+)\{([^}]*)\}/g, function (mm, sel, decl) {
        if (/font-style\s*:\s*italic/i.test(decl)) sel.split(",").forEach(function (x) { var c = /\.([\w-]+)/.exec(x); if (c) clasesCursiva[c[1]] = true; });
      });
      return "";
    });
    var cuerpo = /<body[^>]*>([\s\S]*)<\/body>/i.exec(html);
    cuerpo = (cuerpo ? cuerpo[1] : html).replace(/<!--[\s\S]*?-->/g, "").replace(/<(style|script|head)[^>]*>[\s\S]*?<\/\1>/gi, "");
    var pila = [false], out = [], re = /<(\/?)([a-z0-9:]+)([^>]*)>|([^<]+)/gi, m;
    while ((m = re.exec(cuerpo))) {
      if (m[4] !== undefined) {
        var t = decodificar(m[4]).replace(/[\r\n\t]+/g, " ");
        if (!t) continue;
        var it = pila[pila.length - 1];
        if (out.length && out[out.length - 1].i === it) out[out.length - 1].t += t; else out.push({ t: t, i: it });
        continue;
      }
      var cierre = m[1] === "/", tag = m[2].toLowerCase(), attrs = m[3] || "";
      if (/^(br|img|hr|meta|link|o:p)$/.test(tag) || /\/\s*$/.test(attrs)) continue;
      if (cierre) { if (pila.length > 1) pila.pop(); continue; }
      var padre = pila[pila.length - 1], st = /style\s*=\s*("([^"]*)"|'([^']*)')/i.exec(attrs), cls = /class\s*=\s*("([^"]*)"|'([^']*)'|([\w-]+))/i.exec(attrs);
      var estilo = st ? (st[2] || st[3] || "") : "";
      var cursiva = padre;
      if (tag === "i" || tag === "em") cursiva = true;
      if (/font-style\s*:\s*italic/i.test(estilo)) cursiva = true;
      if (/font-style\s*:\s*normal/i.test(estilo)) cursiva = false;
      if (cls && String(cls[2] || cls[3] || cls[4] || "").split(/\s+/).some(function (c) { return clasesCursiva[c]; })) cursiva = true;
      pila.push(cursiva);
    }
    // espacios: uno solo y sin espacios al principio ni al final
    var tramos = out.map(function (x) { return { t: x.t.replace(/\s+/g, " "), i: x.i }; });
    while (tramos.length && !tramos[0].t.trim()) tramos.shift();
    while (tramos.length && !tramos[tramos.length - 1].t.trim()) tramos.pop();
    if (tramos.length) { tramos[0].t = tramos[0].t.replace(/^\s+/, ""); var u = tramos[tramos.length - 1]; u.t = u.t.replace(/\s+$/, ""); }
    for (var k = 1; k < tramos.length; k++) if (/\s$/.test(tramos[k - 1].t) && /^\s/.test(tramos[k].t)) tramos[k].t = tramos[k].t.replace(/^\s+/, "");
    return tramos.filter(function (x) { return x.t; });
  }

  // Quita del inicio lo que coincida con re («Fuente: », «1.8. ») aunque esté repartido entre tramos
  function recortarInicio(tramos, re) {
    var texto = tramos.map(function (x) { return x.t; }).join(""), m = re.exec(texto);
    if (!m || m.index !== 0) return tramos;
    var n = m[0].length, out = [];
    tramos.forEach(function (x) {
      if (n >= x.t.length) { n -= x.t.length; return; }
      out.push({ t: x.t.slice(n), i: x.i }); n = 0;
    });
    return out;
  }

  /* ---------- document.xml ---------- */
  function xml(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;" }[c]; }).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ""); }
  function run(t, o) {
    o = o || {};
    var pr = (o.b ? "<w:b/><w:bCs/>" : "") + (o.i ? "<w:i/><w:iCs/>" : "") + (o.sz ? "<w:sz w:val=\"" + o.sz + "\"/><w:szCs w:val=\"" + o.sz + "\"/>" : "");
    return "<w:r>" + (pr ? "<w:rPr>" + pr + "</w:rPr>" : "") + "<w:t xml:space=\"preserve\">" + xml(t) + "</w:t></w:r>";
  }
  function encabezado(t, sz, antes) {
    return "<w:p><w:pPr><w:keepNext/><w:spacing w:before=\"" + antes + "\" w:after=\"160\"/></w:pPr>" + run(t, { b: true, sz: sz }) + "</w:p>";
  }
  function entrada(e) {
    var r = (e.numero ? run(e.numero + ". ") : "") + (e.tramos && e.tramos.length ? e.tramos : [{ t: e.texto || "" }]).map(function (x) { return run(x.t, { i: x.i }); }).join("");
    return "<w:p><w:pPr><w:spacing w:after=\"160\"/><w:ind w:left=\"720\" w:hanging=\"720\"/></w:pPr>" + r + "</w:p>";
  }

  // datos: { titulo, agrupacion, apartados: [{titulo, entradas: [{numero, tramos|texto}]}] }
  function documentoXml(datos) {
    var c = encabezado(datos.titulo || "Referencias", 32, 0) + encabezado(datos.agrupacion || "", 28, 240);
    (datos.apartados || []).forEach(function (a) { c += encabezado(a.titulo, 24, 160); a.entradas.forEach(function (e) { c += entrada(e); }); });
    return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body>" + c +
      "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1701\" w:right=\"1701\" w:bottom=\"1701\" w:left=\"1701\" w:header=\"709\" w:footer=\"709\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>";
  }
  var ESTILOS = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
    "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:docDefaults>" +
    "<w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Segoe UI\" w:hAnsi=\"Segoe UI\" w:eastAsia=\"Segoe UI\" w:cs=\"Segoe UI\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/><w:lang w:val=\"es-MX\" w:eastAsia=\"en-US\" w:bidi=\"ar-SA\"/></w:rPr></w:rPrDefault>" +
    "<w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style></w:styles>";
  var TIPOS = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
    "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>";
  var RELS = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>";
  var DOC_RELS = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>";

  /* ---------- ZIP sin compresión ---------- */
  var CRC = (function () { var t = [], c; for (var n = 0; n < 256; n++) { c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function utf8(s) { return new TextEncoder().encode(s); }
  function zip(archivos) {
    var partes = [], central = [], off = 0;
    function u16(v) { return [v & 255, (v >>> 8) & 255]; }
    function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
    archivos.forEach(function (f) {
      var nom = utf8(f.nombre), dat = utf8(f.datos), crc = crc32(dat);
      var loc = [].concat(u32(0x04034b50), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(dat.length), u32(dat.length), u16(nom.length), u16(0));
      partes.push(new Uint8Array(loc), nom, dat);
      central.push(new Uint8Array([].concat(u32(0x02014b50), u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(dat.length), u32(dat.length), u16(nom.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off))), nom);
      off += loc.length + nom.length + dat.length;
    });
    var tamC = central.reduce(function (s, x) { return s + x.length; }, 0);
    var fin = new Uint8Array([].concat(u32(0x06054b50), u16(0), u16(0), u16(archivos.length), u16(archivos.length), u32(tamC), u32(off), u16(0)));
    var todo = partes.concat(central, [fin]), total = todo.reduce(function (s, x) { return s + x.length; }, 0), out = new Uint8Array(total), p = 0;
    todo.forEach(function (x) { out.set(x, p); p += x.length; });
    return out;
  }

  function crearDocx(datos) {
    return zip([
      { nombre: "[Content_Types].xml", datos: TIPOS },
      { nombre: "_rels/.rels", datos: RELS },
      { nombre: "word/document.xml", datos: documentoXml(datos) },
      { nombre: "word/_rels/document.xml.rels", datos: DOC_RELS },
      { nombre: "word/styles.xml", datos: ESTILOS }
    ]);
  }
  function base64(bytes) {
    if (typeof Buffer !== "undefined" && typeof window === "undefined") return Buffer.from(bytes).toString("base64");
    var s = "", T = 0x8000;
    for (var i = 0; i < bytes.length; i += T) s += String.fromCharCode.apply(null, bytes.subarray(i, i + T));
    return btoa(s);
  }

  var API = { tramosDeHtml: tramosDeHtml, recortarInicio: recortarInicio, documentoXml: documentoXml, crearDocx: crearDocx, base64: base64 };
  if (typeof module !== "undefined" && module.exports) module.exports = API;
  global.DidactecaReferencias = API;
})(typeof window !== "undefined" ? window : globalThis);
