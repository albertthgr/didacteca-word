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
    es: { sf: "s.f.", y: "&", foto: "Fotografía", imagen: "Imagen", ed: "ed." },   // estilo de la casa: (s.f.), «&», [Imagen]
    en: { sf: "n.d.", y: "&", foto: "Photograph", imagen: "Image", ed: "ed." }
  };

  function esc(s) { return String(s).replace(/[&<>]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]; }); }
  function limpio(s) { return String(s || "").replace(/\s+/g, " ").trim(); }
  function conPunto(s) { s = limpio(s); return /[.]$/.test(s) ? s : s + "."; }
  function sinPunto(s) { return limpio(s).replace(/[.\s]+$/, ""); }
  function quitarHtml(s) { var d = document.createElement("div"); d.innerHTML = s || ""; return limpio(d.textContent); }

  /* ---------- autores ---------- */
  function iniciales(nombre) {
    return limpio(nombre).split(/\s+/).filter(Boolean).map(function (p) {
      return p.split("-").map(function (q) { return q ? q.charAt(0).toUpperCase() + "." : ""; }).join("-");
    }).join(" ");
  }
  // Instituciones, obras y grupos: no se invierten («The Florentine Codex», «Museo Nacional de Antropología»)
  var RE_ORG = /\b(museum|museo|library|biblioteca|archive|archivo|institute|instituto|universidad|university|college|colegio|escuela|school|department|departamento|government|gobierno|agency|agencia|foundation|fundación|fundacion|office|oficina|press|studio|estudio|society|sociedad|collection|colección|coleccion|codex|códice|codice|códex|encyclopedia|enciclopedia|wikipedia|team|equipo|staff|redacción|redaccion|editorial|editores|news|noticias|magazine|revista|journal|organization|organisation|organización|organizacion|association|asociación|asociacion|council|consejo|ministry|ministerio|secretaría|secretaria|comisión|comision|commission|center|centre|centro|group|grupo|company|compañía|inc|ltd|corp|nasa|unesco|unicef|onu|inegi|conacyt|sep|unam|ipn)\b|^(the|el|la|los|las|le|les|il|der|die|das)\s/i;
  function esOrg(n) { n = limpio(n); return RE_ORG.test(n) || /^[A-ZÁÉÍÓÚÑ]{2,}$/.test(n); }

  function autor(c) {
    if (c.name) return limpio(c.name);
    var ap = limpio(c.lastName), no = limpio(c.firstName);
    if (no && ap && esOrg(no + " " + ap)) return no + " " + ap;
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

  /* ---------- limpieza (v3.0) ---------- */
  // Nombres de sitios conocidos por dominio
  var SITIOS = [
    [/(^|\.)shutterstock\.com$/, "Shutterstock", true],
    [/(^|\.)commons\.wikimedia\.org$|(^|\.)upload\.wikimedia\.org$/, "Wikimedia Commons", true],
    [/(^|\.)freepik\.[a-z.]+$/, "Freepik", true],
    [/(^|\.)magnific\.com$/, "Magnific", true],
    [/(^|\.)pexels\.com$/, "Pexels", true],
    [/(^|\.)pxhere\.com$/, "PxHere", true],
    [/(^|\.)pixabay\.com$/, "Pixabay", true],
    [/(^|\.)unsplash\.com$/, "Unsplash", true],
    [/(^|\.)pixnio\.com$/, "Pixnio", true],
    [/(^|\.)deviantart\.com$/, "DeviantArt", true],
    [/(^|\.)flickr\.com$/, "Flickr", true],
    [/(^|\.)rawpixel\.com$/, "Rawpixel", true],
    [/(^|\.)stock\.adobe\.com$/, "Adobe Stock", true],
    [/(^|\.)istockphoto\.com$/, "iStock", true],
    [/(^|\.)vecteezy\.com$/, "Vecteezy", true],
    [/(^|\.)worldhistory\.org$/, "World History Encyclopedia"],
    [/(^|\.)khanacademy\.org$/, "Khan Academy"],
    [/(^|\.)gob\.mx$/, "Gobierno de México"],
    [/(^|\.)dle\.rae\.es$|(^|\.)rae\.es$/, "Real Academia Española"],
    [/(^|\.)inegi\.org\.mx$/, "Instituto Nacional de Estadística y Geografía"],
    [/(^|\.)unam\.mx$/, "Universidad Nacional Autónoma de México"],
    [/(^|\.)youtube\.com$|(^|\.)youtu\.be$/, "YouTube"],
    [/(^|\.)wikipedia\.org$/, "Wikipedia"]
  ];
  function sitioDe(url) {
    var d = dominioDe(url);
    for (var i = 0; i < SITIOS.length; i++) if (SITIOS[i][0].test(d)) return { nombre: SITIOS[i][1], banco: !!SITIOS[i][2] };
    return null;
  }

  // Quita parámetros de rastreo y deja los enlaces de Commons en su forma corta
  function limpiarURL(url) {
    url = limpio(url);
    try {
      var u = new URL(url);
      var t = /[?&]title=(File:[^&]+)/i.exec(u.search);
      if (/commons\.wikimedia\.org$/.test(u.hostname) && t) return "https://commons.wikimedia.org/wiki/" + t[1];
      ["trackingId", "fromView", "uselang", "fbclid", "gclid", "cnvx", "igsh", "si", "ref", "ref_src", "page", "position", "uuid", "query", "image_type"].forEach(function (k) {
        if (k === "page" && !/fromView/.test(u.href) && !/freepik|magnific/.test(u.hostname)) return;
        u.searchParams.delete(k);
      });
      Array.from(u.searchParams.keys()).forEach(function (k) { if (/^utm_/.test(k)) u.searchParams.delete(k); });
      if (/^#(fromView|:~:text|position|query)/.test(u.hash)) u.hash = "";
      var s = u.toString().replace(/\?$/, "");
      return s;
    } catch (e) { return url.replace(/[?&](trackingId|fromView|utm_\w+)=[^&#]*/g, "").replace(/#(fromView|:~:text).*$/, ""); }
  }

  // «A. Pérez, traducido por B. López (2010) ¡¡??» → «A. Pérez»
  function limpiarNombre(n) {
    n = limpio(n)
      .replace(/^(User|Usuario|Usuaria)\s*:\s*/i, "")
      .replace(/[,;]?\s*\b(traducid[oa]|traducción|traduccion|translated|translation|adaptad[oa]|adaptación|adapted|modificad[oa]|modified|vectori[sz]ad[oa]|vectori[sz]ed|derivative work|obra derivada|derivad[oa]|based on|basad[oa] en|own work|trabajo propio|edited|editad[oa])\b.*$/i, "")
      .replace(/\s*\([^)]*\)/g, "")
      .replace(/[¡!¿?*#_|]+/g, "")
      .replace(/\s{2,}/g, " ")
      .replace(/[\s,.;:\-–]+$/, "");
    if (/[A-ZÁÉÍÓÚÑ]$/.test(n) && /\s[A-ZÁÉÍÓÚÑ]$/.test(n)) n += ".";
    return limpio(n);
  }

  function capital(s) { s = limpio(s); return s ? s.charAt(0).toUpperCase() + s.slice(1) : s; }

  // Título de una página de banco de imágenes sin el sitio, medidas, identificadores ni etiquetas
  var BASURA_TITULO = /^(fotos?|im[aá]gen(es)?|vectores|vector|ilustraci[oó]n(es)?|psd)\s+(gratis|premium|de stock|de dominio p[uú]blico)$|^(gratis|premium|free|royalty[- ]free|stock (photo|vector|illustration|image)s?|[\d\s]+|\d{2,5}\s?[x×]\s?\d{2,5}|descarga gratuita|download free)$/i;
  function limpiarTitulo(t, sitio) {
    t = limpio(t);
    if (!t) return { titulo: "", etiquetas: false };
    var partes = t.split(/\s+[|\-–—]\s+|\s+[|\-–—]\s*$|^\s*[|\-–—]\s+/).map(limpio).filter(function (x) {
      if (!x) return false;
      if (sitio && x.toLowerCase().replace(/\.com$/, "") === sitio.toLowerCase()) return false;
      if (/^(shutterstock|freepik|magnific|pexels|pxhere|pixabay|unsplash|wikimedia commons)(\.com)?$/i.test(x)) return false;
      return !BASURA_TITULO.test(x);
    });
    t = partes.length ? partes[0] : "";
    t = t.replace(/^(fotos?|im[aá]gen(es)?|vectores?|ilustraci[oó]n(es)?)\s+(gratis|premium|de dominio p[uú]blico)\s*:\s*/i, "")
      .replace(/\s*[:\-–]?\s*(foto|fotografía|imagen|ilustración|vector|vídeo|video)\s+(de\s+)?(stock|gratis|premium)\b.*$/i, "")
      .replace(/\s+(stock\s+(photo|vector|illustration|image)|royalty[- ]free|free\s+(photo|vector)).*$/i, "")
      .replace(/\s*\d{2,5}\s?[x×]\s?\d{2,5}\b/g, "")
      .replace(/\s+\d{5,}\b/g, "")
      .replace(/[\s,:;\-–]+$/, "");
    // Lista de etiquetas («casa, árbol, río, cielo, …»): se toma la última y se avisa
    var items = t.split(/\s*,\s*/);
    var etiquetas = items.length >= 4 && items.every(function (x) { return x.split(/\s+/).length <= 3; });
    if (etiquetas) return { titulo: "", etiquetas: items.map(function (x) { return x.toLowerCase(); }).join(", ") };
    return { titulo: capital(t), etiquetas: "" };
  }

  // Título tomado de la dirección de un banco de imágenes (sin acentos; Shutterstock, en inglés)
  function tituloDeURL(url) {
    var m = /shutterstock\.com\/(?:[a-z-]+\/)?image-[a-z-]+\/([a-z0-9-]+?)-\d{5,}/i.exec(url) ||
            /(?:freepik\.[a-z.]+|magnific\.com)\/(?:[a-z]{2}\/)?[a-z-]+\/([a-z0-9-]+?)_\d+\.htm/i.exec(url) ||
            /pexels\.com\/(?:[a-z-]+\/)?(?:foto|photo|video)\/([a-z0-9-]+?)-\d+\/?$/i.exec(url) ||
            /pixabay\.com\/(?:[a-z]{2}\/)?(?:photos|illustrations|vectors|fotos|ilustraciones|vectores)\/([a-z0-9-]+?)-\d+\/?$/i.exec(url);
    return m ? capital(m[1].replace(/-/g, " ")) : "";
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
      if (aut) push(conPunto(aut) + " " + f + ".");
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
      if (aut) { push(conPunto(aut) + " " + f + "."); push(tt + ".", "<i>" + esc(titulo) + "</i>" + esc(tt.slice(titulo.length)) + "."); }
      else { push(tt + ".", "<i>" + esc(titulo) + "</i>" + esc(tt.slice(titulo.length)) + "."); push(f + "."); }
      if (edit && edit !== aut) push(sinPunto(edit) + ".");
    } else if (tipo === "artwork") {
      // Estilo de la casa: siempre [Imagen]; sin autor, el sitio va como autor (y se repite después)
      var tipoImg = idioma === "es" ? TXT.es.imagen : (item.medium || TXT.en.imagen);
      var ti = titulo + " [" + tipoImg + "]";
      var quien = aut || sinPunto(sitio);
      if (quien) { push(conPunto(quien) + " " + f + "."); push(ti + ".", "<i>" + esc(titulo) + "</i> [" + esc(tipoImg) + "]."); }
      else { push(ti + ".", "<i>" + esc(titulo) + "</i> [" + esc(tipoImg) + "]."); push(f + "."); }
      if (sitio) push(sinPunto(sitio) + ".");
    } else if (tipo === "newspaperArticle" || tipo === "magazineArticle") {
      var per = limpio(item.publicationTitle || sitio);
      if (aut) { push(conPunto(aut) + " " + f + "."); push(titulo + "."); }
      else { push(titulo + "."); push(f + "."); }
      if (per) push(per + ".", "<i>" + esc(per) + "</i>.");
    } else {
      // Página web, entrada de blog y demás
      if (aut) { push(conPunto(aut) + " " + f + "."); push(titulo + ".", "<i>" + esc(titulo) + "</i>."); }
      else { push(titulo + ".", "<i>" + esc(titulo) + "</i>."); push(f + "."); }
      if (sitio && sitio !== aut && sinPunto(sitio) !== sinPunto(titulo)) push(sinPunto(sitio) + ".");
    }
    if (url) push(url);
    return { texto: partes.join(" ").replace(/\.\./g, "."), html: html.join(" ").replace(/\.\./g, ".") };
  }

  /* ---------- Referencia desde campos (formulario «Completar datos», v3.1) ----------
   * c: { autor, fecha, titulo, desc, sitio, url } → { texto, html }
   * Estilo de la casa: sin autor, la imagen lleva el sitio como autor; la página web, el título primero. */
  function armar(c, idioma) {
    idioma = idioma === "en" ? "en" : "es";
    var ph = idioma === "en" ? { a: "[Author]", t: "[Title]" } : { a: "[Autor]", t: "[Título]" };
    var fe = limpio(c.fecha).replace(/^\(|\)\.?$/g, "");
    if (!fe || /^(s\.?\s?f\.?|n\.?\s?d\.?|sin fecha)$/i.test(fe)) fe = TXT[idioma].sf;
    var f = "(" + fe + ")";
    var tit = sinPunto(c.titulo) || ph.t, desc = limpio(c.desc), sitio = sinPunto(c.sitio), url = limpio(c.url);
    var quien = sinPunto(c.autor) ? limpio(c.autor) : (desc && sitio ? sitio : (desc ? ph.a : ""));
    var d = desc ? " [" + desc + "]" : "";
    var t = [], h = [];
    function push(a, b) { t.push(a); h.push(b === undefined ? esc(a) : b); }
    if (quien) { push(conPunto(quien) + " " + f + "."); push(tit + d + ".", "<i>" + esc(tit) + "</i>" + esc(d) + "."); }
    else { push(tit + d + ".", "<i>" + esc(tit) + "</i>" + esc(d) + "."); push(f + "."); }
    if (sitio && (desc || sitio !== sinPunto(quien)) && sitio !== tit) push(sitio + ".");
    if (url) push(url);
    return { texto: t.join(" ").replace(/\.\./g, "."), html: h.join(" ").replace(/\.\./g, ".") };
  }

  /* ---------- Enlace directo a un archivo de imagen ---------- */
  var RE_ARCHIVO_IMG = /\.(jpe?g|png|gif|webp|svg|bmp|tiff?|avif)(?:[?#].*)?$/i;
  // upload.wikimedia.org/wikipedia/commons/(thumb/)a/ab/Nombre.jpg(/800px-…) → página del archivo en Commons
  function paginaCommons(url) {
    var m = /upload\.wikimedia\.org\/wikipedia\/(?:commons|[a-z]{2,3})\/(?:thumb\/)?[0-9a-f]\/[0-9a-f]{2}\/([^\/?#]+)/i.exec(url);
    return m ? "https://commons.wikimedia.org/wiki/File:" + m[1] : null;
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
    if (p.length < 2 || p.length > 4 || esOrg(n) || /,/.test(n) || !p.every(function (w) { return /^[A-ZÁÉÍÓÚÑ]/.test(w) || /^(de|del|van|von|da|la)$/.test(w); })) return { name: n };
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
    var artista = limpiarNombre(val("Artist"));
    if (/^unknown|^desconocid|^anonymous|^an[oó]nimo/i.test(artista)) artista = "";
    return {
      itemType: "artwork",
      title: val("ObjectName") || nombre,
      creators: artista ? [comoPersona(artista)] : [],
      date: val("DateTimeOriginal") || val("DateTime"),
      websiteTitle: "Wikimedia Commons",
      medium: TXT[idioma].imagen,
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
    var original = url;
    url = limpiarURL(url);
    var pc = paginaCommons(url);
    if (pc) url = pc;
    else if (RE_ARCHIVO_IMG.test(url) && !archivoCommons(url)) {
      // Un archivo suelto no trae autor, título ni sitio: plantilla y aviso
      var e = idioma === "en" ? ["[Author]", "[Title]", "[Image]", "[Site]"] : ["[Autor]", "[Título]", "[" + TXT.es.imagen + "]", "[Sitio]"];
      return {
        texto: e[0] + " (" + TXT[idioma].sf + "). " + e[1] + " " + e[2] + ". " + e[3] + ". " + url,
        html: esc(e[0]) + " (" + esc(TXT[idioma].sf) + "). <i>" + esc(e[1]) + "</i> " + esc(e[2]) + ". " + esc(e[3]) + ". " + esc(url),
        url: url,
        campos: { autor: "", fecha: "", titulo: "", desc: TXT[idioma].imagen, sitio: "", url: url },
        aviso: "El enlace va directo a un archivo de imagen, no a una página: no trae autor, título ni sitio. Busca la página donde se publicó la imagen (la entrada del blog, la ficha del banco de imágenes) y usa ese enlace, o llena los datos en «Completar datos»."
      };
    }
    var archivo = archivoCommons(url), item = null, avisos = [];
    var sit = sitioDe(url);
    if (sit && sit.nombre === "Shutterstock" && /\/search\//i.test(url)) avisos.push("Es un enlace de búsqueda de Shutterstock: usa el enlace de la imagen.");
    try {
      item = archivo ? await datosCommons(url, archivo, idioma) : await datosCitoid(url, idioma);
    } catch (e) {
      if (archivo) { try { item = await datosCitoid(url, idioma); } catch (e2) {} }
    }
    // Bancos de imágenes: imagen con el nombre correcto del sitio y un título limpio
    // Páginas de imagen de World History Encyclopedia
    if (item && /worldhistory\.org\/images?\//i.test(url)) { item.itemType = "artwork"; item.websiteTitle = "World History Encyclopedia"; }
    if (sit && sit.banco && !archivo) {
      var deURL = tituloDeURL(url);
      var bruto = item ? limpio(item.title) : "", autorSitio = "";
      // DeviantArt: «Título by Autor on DeviantArt» / «Título por Autor en DeviantArt»
      if (sit.nombre === "DeviantArt") {
        var da = /^(.*?)\s+(?:by|por)\s+(.+?)\s+(?:on|en)\s+DeviantArt\s*$/i.exec(bruto);
        if (da) { bruto = da[1]; autorSitio = da[2]; }
        else { var du = /deviantart\.com\/([^\/?#]+)\/art\//i.exec(url); if (du) autorSitio = du[1]; }
        if (!bruto) { var ds = /\/art\/(.+?)-\d+\/?$/i.exec(url); if (ds) { bruto = ds[1].replace(/-/g, " "); avisos.push("El título se tomó de la dirección: revisa los acentos."); } }
      }
      var lt = limpiarTitulo(bruto, sit.nombre);
      var titulo = lt.titulo;
      if (sit.nombre === "Shutterstock" && deURL) { titulo = deURL; avisos.push("El título viene en inglés: tradúcelo al español."); }
      else if (!titulo && deURL) { titulo = deURL; avisos.push("El título se tomó de la dirección: revisa los acentos."); }
      else if (lt.etiquetas) { titulo = idioma === "en" ? "[Title]" : "[Título]"; avisos.push("La página solo trae etiquetas (" + lt.etiquetas + "): escribe un título descriptivo de la imagen en «Completar datos»."); }
      if (titulo) {
        var cre = ((item && item.creators) || []).map(function (c) { return c.name ? comoPersona(limpiarNombre(c.name)) : c; })
          .filter(function (c) { return !(c.name && c.name.toLowerCase() === sit.nombre.toLowerCase()); });
        if (!cre.length && autorSitio) cre = [{ name: limpiarNombre(autorSitio) }];
        item = { itemType: "artwork", title: titulo, creators: cre, date: item && item.date, websiteTitle: sit.nombre, url: url };
      }
    } else if (item && sit) {
      if (!item.websiteTitle || /\.[a-z]{2,4}$/i.test(item.websiteTitle)) item.websiteTitle = sit.nombre;
      if (item.title) item.title = limpiarTitulo(item.title, sit.nombre).titulo || item.title;
    } else if (item && item.websiteTitle) {
      // «www.ejemplo.com» → «ejemplo.com»; «Sitio - Lema del sitio» → «Sitio»
      item.websiteTitle = limpio(item.websiteTitle).replace(/^www\./i, "").replace(/\s+[-–—|]\s+.*$/, "");
    }
    if (item && item.creators) item.creators = item.creators.map(function (c) { return c.name ? { name: limpiarNombre(c.name), creatorType: c.creatorType } : c; });
    if (item) item.url = url;
    if (!item) {
      // Sin datos: plantilla para completar
      var corch = idioma === "en" ? ["[Author]", "[Title]"] : ["[Autor]", "[Título]"];
      var f = "(" + TXT[idioma].sf + ")";
      var nom = sit ? sit.nombre : dominioDe(url);
      var desc = sit && sit.banco ? " [" + TXT[idioma].imagen + "]" : "";
      return {
        texto: (sit && sit.banco ? nom + "." : corch[0]) + " " + f + ". " + corch[1] + desc + ". " + nom + ". " + url,
        html: esc(sit && sit.banco ? nom + "." : corch[0]) + " " + esc(f) + ". <i>" + esc(corch[1]) + "</i>" + esc(desc) + ". " + esc(nom) + ". " + esc(url),
        url: url,
        campos: { autor: "", fecha: "", titulo: "", desc: sit && sit.banco ? TXT[idioma].imagen : "", sitio: sit ? sit.nombre : dominioDe(url).replace(/^www\./, ""), url: url },
        aviso: "No se pudieron obtener los datos del enlace. Complétalos en «Completar datos» antes de reemplazar." + (avisos.length ? " " + avisos.join(" ") : "")
      };
    }
    var out = formatear(item, idioma);
    var faltan = [];
    if (!autores(item.creators, idioma)) faltan.push("autor");
    if (!partesFecha(item.date)) faltan.push("fecha");
    if (faltan.length) avisos.unshift("Revisa la referencia: no se encontró " + faltan.join(" ni ") + " en la página.");
    if (url !== limpio(original)) avisos.push("Se quitaron los parámetros de rastreo de la URL.");
    out.aviso = avisos.join(" ");
    out.url = url;
    // Campos editables solo para páginas web e imágenes (artículos, libros y notas conservan su formato)
    var tipoIt = item.itemType || "webpage";
    if (["journalArticle", "book", "report", "thesis", "newspaperArticle", "magazineArticle", "bookSection"].indexOf(tipoIt) < 0) {
      var corta = tipoIt === "artwork";
      var fe = partesFecha(item.date) ? fecha(item.date, !corta, idioma).replace(/^\(|\)$/g, "") : "";
      var st = sinPunto(item.websiteTitle || item.publicationTitle || item.blogTitle || "");
      var ti = sinPunto(item.title || "");
      if (st && ti) ti = ti.replace(new RegExp("\\s*[|\\-–—:]\\s*" + st.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\s*$", "i"), "");
      out.campos = { autor: autores(item.creators, idioma), fecha: fe, titulo: /^\[(Título|Title)\]$/.test(ti) ? "" : ti, desc: corta ? (idioma === "es" ? TXT.es.imagen : (item.medium || TXT.en.imagen)) : "", sitio: st, url: url };
    }
    return out;
  }

  global.DidactecaAPA = { generar: generar, formatear: formatear, armar: armar, limpiarURL: limpiarURL, limpiarNombre: limpiarNombre, limpiarTitulo: limpiarTitulo, tituloDeURL: tituloDeURL, sitioDe: sitioDe, autores: autores, fecha: fecha, comoPersona: comoPersona };
})(typeof window !== "undefined" ? window : globalThis);
