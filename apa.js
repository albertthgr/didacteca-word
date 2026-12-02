/* Didacteca · Generador de referencias APA 7 a partir de un enlace
 * Datos: servicio de citas de Wikimedia (Citoid, formato Zotero) y, para
 * imágenes de Wikimedia Commons, la API de Commons. Ambos permiten consultas
 * desde el panel (CORS). Devuelve { html (con <i>), texto, aviso }.
 */
(function (global) {
  "use strict";

  var MESES = {
    es: ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"],
    en: ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
  };
  var TXT = {
    es: { sf: "s. f.", y: "y", foto: "Fotografía", imagen: "Imagen", ed: "ed." },
    en: { sf: "n.d.", y: "&", foto: "Photograph", imagen: "Image", ed: "ed." }
  };

  function esc(s) { return String(s).replace(/[&<>]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]; }); }
  function limpio(s) { return String(s || "").replace(/\s+/g, " ").trim(); }
  function sinPunto(s) { return limpio(s).replace(/[.\s]+$/, ""); }
  function quitarHtml(s) { var d = document.createElement("div"); d.innerHTML = s || ""; return limpio(d.textContent); }

  /* ---------- autores ---------- */
  function iniciales(nombre) {
    return limpio(nombre).split(/\s+/).filter(Boolean).map(function (p) {
      return p.split("-").map(function (q) { return q ? q.charAt(0).toUpperCase() + "." : ""; }).join("-");
    }).join(" ");
  }
  function autor(c) {
    if (c.name) return limpio(c.name);
    var ap = limpio(c.lastName), no = limpio(c.firstName);
    if (!ap) return no;
    return no ? ap + ", " + iniciales(no) : ap;
  }
  function autores(creators, idioma) {
    var lst = (creators || []);
    var aut = lst.filter(function (c) { return !c.creatorType || c.creatorType === "author" || c.creatorType === "artist"; });
    if (!aut.length) aut = lst.filter(function (c) { return c.creatorType === "editor"; });
    var n = aut.map(autor).filter(Boolean);
    if (!n.length) return "";
    if (n.length > 20) n = n.slice(0, 19).concat(["…", n[n.length - 1]]);
    var y = TXT[idioma].y;
    if (n.length === 1) return n[0];
    if (idioma === "en") return n.slice(0, -1).join(", ") + ", & " + n[n.length - 1];
    return n.slice(0, -1).join(", ") + " " + y + " " + n[n.length - 1];
  }

  /* ---------- fechas ---------- */
  function partesFecha(d) {
    d = limpio(d);
    if (!d) return null;
    var m = /^(\d{4})(?:-(\d{1,2})(?:-(\d{1,2}))?)?/.exec(d);
    if (m) return { a: +m[1], m: m[2] ? +m[2] : null, d: m[3] ? +m[3] : null };
    var t = Date.parse(d);
    if (!isNaN(t)) { var x = new Date(t); return { a: x.getUTCFullYear(), m: x.getUTCMonth() + 1, d: x.getUTCDate() }; }
    var y = /(\d{4})/.exec(d);
    return y ? { a: +y[1], m: null, d: null } : null;
  }
  function fecha(d, completa, idioma) {
    var p = partesFecha(d);
    if (!p) return "(" + TXT[idioma].sf + ")";
    if (!completa || !p.m) return "(" + p.a + ")";
    var mes = MESES[idioma][p.m - 1];
    if (idioma === "en") return "(" + p.a + ", " + mes + (p.d ? " " + p.d : "") + ")";
    return "(" + p.a + ", " + (p.d ? p.d + " de " : "") + mes + ")";
  }

  /* ---------- formato APA 7 ---------- */
  function enlace(item) {
    var doi = limpio(item.DOI);
    if (doi) return "https://doi.org/" + doi.replace(/^https?:\/\/(dx\.)?doi\.org\//i, "");
    return limpio(item.url);
  }

  function formatear(item, idioma) {
    idioma = idioma === "en" ? "en" : "es";
    var tipo = item.itemType || "webpage";
    var aut = autores(item.creators, idioma);
    var sitio = limpio(item.websiteTitle || item.publicationTitle || item.blogTitle || item.libraryCatalog || "");
    var titulo = sinPunto(item.title || "");
    if (sitio && titulo) titulo = titulo.replace(new RegExp("\\s*[|\\-–—:]\\s*" + sitio.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\s*$", "i"), "");
    var url = enlace(item), partes = [], html = [];
    var corta = ["journalArticle", "book", "report", "thesis", "artwork"].indexOf(tipo) >= 0;
    var f = fecha(item.date, !corta, idioma);

    function push(t, h) { partes.push(t); html.push(h || esc(t)); }

    if (tipo === "journalArticle") {
      var rev = limpio(item.publicationTitle);
      var vol = limpio(item.volume), num = limpio(item.issue), pag = limpio(item.pages).replace(/-/g, "–");
      if (aut) push(aut + " " + f + ".");
      push(titulo + ".");
      if (!aut) { partes.splice(0, 0); }
      var r = rev, rh = "<i>" + esc(rev) + "</i>";
      if (vol) { r += ", " + vol; rh += ", <i>" + esc(vol) + "</i>"; }
      if (num) { r += "(" + num + ")"; rh += "(" + esc(num) + ")"; }
      if (pag) { r += ", " + pag; rh += ", " + esc(pag); }
      if (rev) push(r + ".", rh + ".");
      if (!aut) { partes.splice(1, 0, f + "."); html.splice(1, 0, esc(f) + "."); }
    } else if (tipo === "book" || tipo === "report" || tipo === "thesis") {
      var ed = limpio(item.edition), edit = limpio(item.publisher || item.institution || item.university);
      var tt = titulo + (ed && !/^1/.test(ed) ? " (" + ed.replace(/\D+$/, "") + ".ª " + TXT[idioma].ed + ")" : "");
      if (aut) { push(aut + " " + f + "."); push(tt + ".", "<i>" + esc(titulo) + "</i>" + esc(tt.slice(titulo.length)) + "."); }
      else { push(tt + ".", "<i>" + esc(titulo) + "</i>" + esc(tt.slice(titulo.length)) + "."); push(f + "."); }
      if (edit && edit !== aut) push(sinPunto(edit) + ".");
    } else if (tipo === "artwork") {
      var tipoImg = item.medium || TXT[idioma].foto;
      var ti = titulo + " [" + tipoImg + "]";
      if (aut) { push(aut + " " + f + "."); push(ti + ".", "<i>" + esc(titulo) + "</i> [" + esc(tipoImg) + "]."); }
      else { push(ti + ".", "<i>" + esc(titulo) + "</i> [" + esc(tipoImg) + "]."); push(f + "."); }
      if (sitio) push(sinPunto(sitio) + ".");
    } else if (tipo === "newspaperArticle" || tipo === "magazineArticle") {
      var per = limpio(item.publicationTitle || sitio);
      if (aut) { push(aut + " " + f + "."); push(titulo + "."); }
      else { push(titulo + "."); push(f + "."); }
      if (per) push(per + ".", "<i>" + esc(per) + "</i>.");
    } else {
      // Página web, entrada de blog y demás
      if (aut) { push(aut + " " + f + "."); push(titulo + ".", "<i>" + esc(titulo) + "</i>."); }
      else { push(titulo + ".", "<i>" + esc(titulo) + "</i>."); push(f + "."); }
      if (sitio && sitio !== aut && sinPunto(sitio) !== sinPunto(titulo)) push(sinPunto(sitio) + ".");
    }
    if (url) push(url);
    return { texto: partes.join(" ").replace(/\.\./g, "."), html: html.join(" ").replace(/\.\./g, ".") };
  }

  /* ---------- Wikimedia Commons ---------- */
  function archivoCommons(url) {
    var m = /commons\.wikimedia\.org\/wiki\/(File:[^?#]+)/i.exec(url) || /wikipedia\.org\/wiki\/.*#\/media\/(File:[^?#]+)/i.exec(url);
    return m ? decodeURIComponent(m[1]) : null;
  }

  // «Edward S. Curtis» → { firstName: "Edward S.", lastName: "Curtis" }; organizaciones se dejan como nombre
  function comoPersona(n) {
    n = limpio(n);
    var p = n.split(" ");
    var org = /\b(museum|museo|library|biblioteca|archive|archivo|institute|instituto|universidad|university|department|government|gobierno|agency|agencia|foundation|fundación|office|press|studio|society|collection|colección|nasa|unesco)\b/i;
    if (p.length < 2 || p.length > 4 || org.test(n) || /,/.test(n) || !p.every(function (w) { return /^[A-ZÁÉÍÓÚÑ]/.test(w) || /^(de|del|van|von|da|la)$/.test(w); })) return { name: n };
    var i = p.length - 1;
    while (i > 1 && /^(de|del|van|von|da|la)$/.test(p[i - 1])) i--;
    return { firstName: p.slice(0, i).join(" "), lastName: p.slice(i).join(" ") };
  }

  async function datosCommons(url, archivo, idioma) {
    var api = "https://commons.wikimedia.org/w/api.php?action=query&format=json&origin=*&prop=imageinfo&iiprop=extmetadata&iiextmetadatalanguage=" +
      idioma + "&titles=" + encodeURIComponent(archivo.replace(/ /g, "_"));
    var r = await fetch(api);
    if (!r.ok) throw new Error("Commons " + r.status);
    var j = await r.json(), pages = (j.query && j.query.pages) || {}, p = pages[Object.keys(pages)[0]] || {};
    var md = (p.imageinfo && p.imageinfo[0] && p.imageinfo[0].extmetadata) || {};
    var val = function (k) { return md[k] ? quitarHtml(md[k].value) : ""; };
    var nombre = archivo.replace(/^File:/i, "").replace(/\.[a-z0-9]+$/i, "").replace(/_/g, " ");
    var artista = val("Artist");
    if (/^unknown|^desconocid/i.test(artista)) artista = "";
    return {
      itemType: "artwork",
      title: val("ObjectName") || nombre,
      creators: artista ? [comoPersona(artista.replace(/\s*\(.*?\)\s*$/, ""))] : [],
      date: val("DateTimeOriginal") || val("DateTime"),
      websiteTitle: "Wikimedia Commons",
      medium: TXT[idioma].foto,
      url: url
    };
  }

  /* ---------- Citoid (Zotero) ---------- */
  async function datosCitoid(url, idioma) {
    var dominio = idioma === "en" ? "en" : "es";
    var r = await fetch("https://" + dominio + ".wikipedia.org/api/rest_v1/data/citation/zotero/" + encodeURIComponent(url), { headers: { Accept: "application/json" } });
    if (!r.ok && r.status !== 520) throw new Error("Citoid " + r.status);
    var j = await r.json();
    var it = Array.isArray(j) ? j[0] : j;
    if (!it || !it.title) throw new Error("Sin datos");
    if (!it.url) it.url = url;
    return it;
  }

  function dominioDe(url) {
    try { return new URL(/^https?:/i.test(url) ? url : "https://" + url).hostname.replace(/^www\./, ""); } catch (e) { return url; }
  }

  async function generar(url, idioma) {
    idioma = idioma === "en" ? "en" : "es";
    var archivo = archivoCommons(url), item = null, aviso = "";
    try {
      item = archivo ? await datosCommons(url, archivo, idioma) : await datosCitoid(url, idioma);
    } catch (e) {
      if (archivo) { try { item = await datosCitoid(url, idioma); } catch (e2) {} }
    }
    if (!item) {
      // Sin datos: plantilla para completar
      var corch = idioma === "en" ? ["[Author]", "[Title]"] : ["[Autor]", "[Título]"];
      var f = "(" + TXT[idioma].sf + ")";
      return {
        texto: corch[0] + " " + f + ". " + corch[1] + ". " + dominioDe(url) + ". " + url,
        html: esc(corch[0]) + " " + esc(f) + ". <i>" + esc(corch[1]) + "</i>. " + esc(dominioDe(url)) + ". " + esc(url),
        aviso: "No se pudieron obtener los datos del enlace. Completa lo que está entre corchetes antes de reemplazar."
      };
    }
    var out = formatear(item, idioma);
    var faltan = [];
    if (!autores(item.creators, idioma)) faltan.push(idioma === "en" ? "autor" : "autor");
    if (!partesFecha(item.date)) faltan.push("fecha");
    out.aviso = faltan.length ? "Revisa la referencia: no se encontró " + faltan.join(" ni ") + " en la página." : "";
    return out;
  }

  global.DidactecaAPA = { generar: generar, formatear: formatear, autores: autores, fecha: fecha, comoPersona: comoPersona };
})(typeof window !== "undefined" ? window : globalThis);
