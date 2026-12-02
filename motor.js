/* Didacteca · Motor de Word (Office.js)
 * Equivale a las rutinas de Didacteca_Macros.bas: correcciones automáticas,
 * comentarios para revisión, formato de plantilla, colores, verificación
 * y atajos sobre la selección. Requiere Microsoft 365 o Word 2021 o posterior.
 */
(function (global) {
  "use strict";

  var R = global.DidactecaReglas;
  var LOTE = 120;
  var COLOR = { amarillo: "#FFFF00", morado: "#800080", verde: "#00FF00", turquesa: "#00FFFF" };
  var NO_REVISAR = ["VACIO", "FIGURA", "DE", "REFERENCIA", "FUENTE"];

  function soporta(set, ver) {
    try { return Office.context.requirements.isSetSupported(set, ver); } catch (e) { return false; }
  }

  function sumar(inf, cat, n) { if (n) inf[cat] = (inf[cat] || 0) + n; }

  /* ---------- lectura y clasificación de párrafos ---------- */
  async function cargarParrafos(ctx) {
    var pars = ctx.document.body.paragraphs;
    pars.load("items/text,items/isListItem,items/tableNestingLevel,items/leftIndent,items/font/bold,items/font/name");
    await ctx.sync();
    var vacios = [];
    pars.items.forEach(function (p, i) {
      if (!R.textoLimpio(p.text)) {
        var pics = p.inlinePictures;
        pics.load("items/width");
        vacios.push({ i: i, pics: pics });
      }
    });
    if (vacios.length) await ctx.sync();
    var fig = {};
    vacios.forEach(function (v) { fig[v.i] = v.pics.items.length > 0; });
    var estado = { enRefs: false };
    return pars.items.map(function (p, i) {
      var t = R.textoLimpio(p.text);
      var info = { figura: !!fig[i], enTabla: p.tableNestingLevel > 0, esLista: p.isListItem, sangriaIzq: p.leftIndent, negritas: p.font.bold };
      return { p: p, txt: p.text, t: t, tipo: R.tipoParrafo(info, t, estado), negritas: p.font.bold, fuente: p.font.name };
    });
  }

  /* ---------- ubicar un fragmento de un párrafo como rango de Word ----------
   * Office.js no permite crear un rango por posiciones, así que se busca el texto
   * dentro del párrafo y se elige la aparición que corresponde a la posición. */
  function clave(s) { return s.replace(/\^/g, "^^").replace(/\t/g, "^t").replace(/\x0B/g, "^l"); }
  function previas(texto, sub, hasta) {
    var k = 0, i = 0;
    while ((i = texto.indexOf(sub, i)) >= 0 && i < hasta) { k++; i += sub.length || 1; }
    return k;
  }
  function prepararLoc(par, texto, off, len) {
    var sub = texto.substr(off, len), OPC = { matchCase: true };
    if (!sub) return null;
    function cola(s, desde) { var col = par.search(clave(s), OPC); col.load("text"); return { col: col, sub: s, k: previas(texto, s, desde) }; }
    if (len <= 200) return [cola(sub, off)];
    return [cola(sub.slice(0, 80), off), cola(sub.slice(-80), off + len - 80)];
  }
  function resolverLoc(loc) {
    if (!loc) return null;
    var r = loc.map(function (c) { return c.col.items.filter(function (it) { return it.text === c.sub; })[c.k]; });
    if (r.some(function (x) { return !x; })) return null;
    return r.length === 1 ? r[0] : r[0].expandTo(r[1]);
  }

  // Ubica una lista de {x, off, len} y aplica fn(rango, item). Devuelve cuántos se aplicaron.
  async function enLotes(ctx, items, fn, inf, avance, etiqueta) {
    var hechos = 0;
    for (var i = 0; i < items.length; i += LOTE) {
      if (avance) avance(etiqueta + " " + Math.min(i + LOTE, items.length) + " de " + items.length + "…");
      var grupo = items.slice(i, i + LOTE);
      var locs;
      try {
        locs = grupo.map(function (it) { return prepararLoc(it.x.p, it.x.txt, it.off, it.len); });
        await ctx.sync();
      } catch (e) {
        // Algún texto no se pudo buscar: se reintenta uno por uno.
        locs = [];
        for (var j = 0; j < grupo.length; j++) {
          try { var l = prepararLoc(grupo[j].x.p, grupo[j].x.txt, grupo[j].off, grupo[j].len); await ctx.sync(); locs.push(l); }
          catch (e2) { locs.push(null); }
        }
      }
      var aplicados = [];
      grupo.forEach(function (it, j) {
        var r = resolverLoc(locs[j]);
        if (!r) { sumar(inf, "(no ubicados)", 1); return; }
        fn(r, it); aplicados.push(it);
      });
      await ctx.sync();
      hechos += aplicados.length;
      if (inf) aplicados.forEach(function (it) { if (it.cat) sumar(inf, it.cat, 1); });
    }
    return hechos;
  }

  /* ---------- mayúsculas sin perder el formato de cada palabra ---------- */
  async function aMayusculas(ctx, rangos) {
    var lst = [];
    rangos.forEach(function (r) { var tr = r.getTextRanges([" "], false); tr.load("text"); lst.push(tr); });
    if (!lst.length) return;
    await ctx.sync();
    lst.forEach(function (tr) {
      tr.items.forEach(function (w) { var up = w.text.toUpperCase(); if (up !== w.text) w.insertText(up, "Replace"); });
    });
    await ctx.sync();
  }

  /* ==========================================================================
   * CORRECCIONES AUTOMÁTICAS (solo casos sin ambigüedad)
   * ========================================================================== */
  async function corregir(grupos, opc, inf, avance) {
    await Word.run(async function (ctx) {
      var doc = ctx.document, previo = null;
      if (soporta("WordApi", "1.4")) {
        doc.load("changeTrackingMode");
        await ctx.sync();
        previo = doc.changeTrackingMode;
        doc.changeTrackingMode = opc.controlCambios ? "TrackAll" : "Off";
        await ctx.sync();
      }
      try {
        // 1. Lista de variantes (grafías del manual 5 y las que agregue el equipo)
        var tareas = [];
        grupos.filter(function (g) { return !g.manual; }).forEach(function (g) {
          var cat = "M5 " + (g.seccion || "Lista de variantes");
          g.variantes.forEach(function (v) {
            tareas.push({ de: v, a: g.preferida, palabra: true, cat: cat });
            if (g.soloMin[v]) return;
            var cv = R.capitalizar(v);
            if (cv !== v) tareas.push({ de: cv, a: R.capitalizar(g.preferida), palabra: true, cat: cat });
            if (v.toUpperCase() !== cv) tareas.push({ de: v.toUpperCase(), a: g.preferida.toUpperCase(), palabra: true, cat: cat });
          });
        });
        // 2. Términos históricos y abreviaturas (M3)
        R.CORRECCIONES_PALABRAS.forEach(function (grp) {
          grp.pares.forEach(function (p) { tareas.push({ de: p.de, a: p.a, palabra: grp.palabra, cat: grp.cat }); });
        });
        avance("Corrigiendo grafías y abreviaturas…");
        for (var i = 0; i < tareas.length; i += LOTE) {
          var grupo = tareas.slice(i, i + LOTE);
          grupo.forEach(function (t) {
            t.col = doc.body.search(clave(t.de), { matchCase: true, matchWholeWord: t.palabra });
            t.col.load("text");
          });
          await ctx.sync();
          grupo.forEach(function (t) {
            var n = 0;
            t.col.items.forEach(function (it) { if (it.text === t.de) { it.insertText(t.a, "Replace"); n++; } });
            sumar(inf, t.cat, n);
          });
          await ctx.sync();
        }
        // 3. Signos de puntuación y espacios (M1/M4), uno por uno
        for (var k = 0; k < R.CORRECCIONES_SIGNOS.length; k++) {
          var c = R.CORRECCIONES_SIGNOS[k];
          avance("Corrigiendo: " + c.cat.replace(/^M\d\s/, "") + "…");
          try {
            var col = doc.body.search(c.busca, { matchWildcards: c.comodines, matchCase: true });
            col.load("text");
            await ctx.sync();
            var n = 0;
            col.items.forEach(function (it) {
              var nt = c.cambiar(it.text);
              if (nt !== it.text) { it.insertText(nt, "Replace"); n++; }
            });
            await ctx.sync();
            sumar(inf, c.cat, n);
          } catch (e) {
            sumar(inf, "(regla omitida: " + c.cat + ")", 1);
          }
        }
      } finally {
        if (previo !== null) { doc.changeTrackingMode = previo; await ctx.sync(); }
      }
    });
  }

  /* ==========================================================================
   * COMENTARIOS PARA REVISIÓN (casos que requieren criterio del editor)
   * ========================================================================== */
  async function contarDidacteca(ctx) {
    var cs = ctx.document.body.getComments();
    cs.load("items/content");
    await ctx.sync();
    return cs.items.filter(function (c) { return (c.content || "").indexOf(R.CONFIG.ETIQUETA) === 0; });
  }

  async function borrarComentarios() {
    return Word.run(async function (ctx) {
      var lst = await contarDidacteca(ctx);
      lst.forEach(function (c) { c.delete(); });
      await ctx.sync();
      return lst.length;
    });
  }

  async function comentar(opc, inf, avance) {
    await Word.run(async function (ctx) {
      if (opc.borrarPrevios) {
        var previos = await contarDidacteca(ctx);
        previos.forEach(function (c) { c.delete(); });
        await ctx.sync();
        if (previos.length) inf["(comentarios previos borrados)"] = previos.length;
      }
      avance("Leyendo el documento…");
      var ps = await cargarParrafos(ctx);
      var pend = [];
      ps.forEach(function (x) {
        if (NO_REVISAR.indexOf(x.tipo) >= 0) return;
        var ms = R.marcasDeReglas(x.txt);
        if (x.tipo === "CUERPO") ms = ms.concat(R.marcasDeParrafo(x.txt, x.t));
        if (x.tipo === "TITULO") ms = ms.concat(R.marcasDeTitulo(x.txt, x.t, x.negritas));
        ms.forEach(function (m) {
          if (m.len > 0 && opc.categorias.indexOf(m.cat) >= 0) {
            pend.push({ x: x, off: m.off, len: m.len, cat: m.cat, texto: R.CONFIG.ETIQUETA + " · " + m.cat + "] " + m.comentario });
          }
        });
      });
      await enLotes(ctx, pend, function (r, it) { r.insertComment(it.texto); }, inf, avance, "Comentando");
    });
  }

  /* ==========================================================================
   * FORMATO DE PLANTILLA (manual 1) Y COLORES
   * ========================================================================== */
  async function formato(inf, avance) {
    await Word.run(async function (ctx) {
      var doc = ctx.document, cfg = R.CONFIG;
      avance("Aplicando estilo Normal…");
      if (soporta("WordApi", "1.5")) {
        try {
          var st = doc.getStyles().getByNameOrNullObject("Normal");
          st.load("isNullObject");
          await ctx.sync();
          if (!st.isNullObject) {
            st.font.name = "Segoe UI"; st.font.size = 12;
            st.paragraphFormat.alignment = "Justified";
            st.paragraphFormat.lineSpacing = 12;
            st.paragraphFormat.spaceBefore = 0;
            st.paragraphFormat.spaceAfter = cfg.ESPACIO_POSTERIOR;
            await ctx.sync();
          }
        } catch (e) { /* se aplica por párrafo */ }
      }
      doc.body.font.name = "Segoe UI";
      sumar(inf, "M1 Fuente Segoe UI aplicada al documento", 1);

      avance("Formateando párrafos…");
      var ps = await cargarParrafos(ctx);
      var previo = "TITULO", mayus = [];
      var SIN_SANGRIA_TRAS = ["TITULO", "DE", "TABLA", "FIGURA", "PIE", "FUENTE", "ENCABEZADO", "CITA"];
      ps.forEach(function (x) {
        var p = x.p;
        switch (x.tipo) {
          case "VACIO": break;
          case "TITULO":
            p.font.bold = true;
            if (x.t.slice(0, 2) === "T1") { mayus.push(p); p.font.size = 14; } else p.font.size = 12;
            p.firstLineIndent = 0;
            sumar(inf, "M1 Títulos formateados", 1);
            break;
          case "DE":
            mayus.push(p); p.font.bold = true; p.font.size = 12; p.firstLineIndent = 0;
            break;
          case "CUERPO":
            p.font.size = 12;
            p.alignment = "Justified";
            p.lineSpacing = 12;
            p.spaceBefore = 0;
            p.spaceAfter = cfg.ESPACIO_POSTERIOR;
            if (SIN_SANGRIA_TRAS.indexOf(previo) >= 0) {
              p.firstLineIndent = 0;
              sumar(inf, "M1 Párrafos sin sangría (primero tras título/elemento)", 1);
            } else {
              p.firstLineIndent = R.cmAPuntos(cfg.SANGRIA_CM);
              sumar(inf, "M1 Párrafos con sangría de " + cfg.SANGRIA_CM + " cm", 1);
            }
            break;
          case "PIE": case "FUENTE": case "ENCABEZADO": case "FIGURA":
            p.font.size = 12; p.firstLineIndent = 0;
            break;
          default: // TABLA, LISTA, CITA, REFERENCIA: se conserva su sangría
            p.font.size = 12;
        }
        if (x.tipo !== "VACIO") previo = x.tipo;
      });
      await ctx.sync();
      avance("Aplicando mayúsculas…");
      await aMayusculas(ctx, mayus);
      await secciones(ctx, ps, inf);
    });
  }

  // Manual 3: nombres de sección y ladillos
  async function secciones(ctx, ps, inf) {
    var lst = [];
    ps.forEach(function (x) {
      var ns = R.nombreSeccion(x.t);
      if (ns) { var col = x.p.search(clave(ns.base), { matchCase: false }); col.load("text"); lst.push({ col: col, ns: ns }); }
    });
    if (!lst.length) return;
    await ctx.sync();
    lst.forEach(function (o) { if (o.col.items.length) { o.col.items[0].insertText(o.ns.nuevo, "Replace"); sumar(inf, "M3 Nombres de sección y ladillos", 1); } });
    await ctx.sync();
  }

  // Manual 1: DE en amarillo, títulos en morado, fuentes y citas en verde
  async function colores(inf, avance) {
    await Word.run(async function (ctx) {
      avance("Aplicando colores…");
      var ps = await cargarParrafos(ctx), mayus = [], citas = [];
      ps.forEach(function (x) {
        var p = x.p;
        switch (x.tipo) {
          case "DE":
            mayus.push(p); p.font.bold = true; p.font.highlightColor = COLOR.amarillo;
            sumar(inf, "M1 Instrucciones para Diseño (amarillo)", 1); break;
          case "TITULO":
            p.font.bold = true; p.font.highlightColor = COLOR.morado;
            sumar(inf, "M1 Títulos (morado)", 1); break;
          case "FUENTE": case "REFERENCIA":
            p.font.highlightColor = COLOR.verde;
            sumar(inf, "M1 Fuentes y referencias (verde)", 1); break;
          case "CUERPO": case "LISTA": case "TABLA": case "CITA": case "PIE": case "ENCABEZADO":
            [R.RE.cita1, R.RE.cita2].forEach(function (re) {
              R.todas(re, x.txt).forEach(function (m) { citas.push({ x: x, off: m.index, len: m[0].length, cat: "M1 Citas en el texto (verde)" }); });
            });
        }
      });
      await ctx.sync();
      await aMayusculas(ctx, mayus);
      await enLotes(ctx, citas, function (r) { r.font.highlightColor = COLOR.verde; }, inf, avance, "Citas");
    });
  }

  /* ==========================================================================
   * VERIFICACIÓN DEL DOCUMENTO (manual 1)
   * ========================================================================== */
  async function verificar() {
    var res = { nombre: "", nombreOk: false, paginas: null, sinSegoe: 0 };
    var url = (Office.context.document && Office.context.document.url) || "";
    var nombre = url.split(/[\\/]/).pop().split("?")[0];
    try { nombre = decodeURIComponent(nombre); } catch (e) {}
    res.nombre = nombre;
    res.nombreOk = R.RE_ARCHIVO.test(nombre);
    await Word.run(async function (ctx) {
      if (soporta("WordApiDesktop", "1.2")) {
        try {
          var pages = ctx.document.activeWindow.activePane.pages;
          pages.load("items/index");
          await ctx.sync();
          res.paginas = pages.items.length;
        } catch (e) { res.paginas = null; }
      }
      var ps = await cargarParrafos(ctx);
      res.sinSegoe = ps.filter(function (x) { return x.t && x.fuente !== "Segoe UI"; }).length;
    });
    return res;
  }

  /* ==========================================================================
   * ATAJOS SOBRE LA SELECCIÓN
   * ========================================================================== */
  async function seleccion(tipo) {
    await Word.run(async function (ctx) {
      var r = ctx.document.getSelection();
      r.load("text");
      await ctx.sync();
      if (!r.text) { r = r.paragraphs.getFirst(); r.load("text"); await ctx.sync(); }
      if (tipo === "de") { r.font.bold = true; r.font.highlightColor = COLOR.amarillo; await ctx.sync(); await aMayusculas(ctx, [r]); }
      else if (tipo === "titulo") { r.font.bold = true; r.font.highlightColor = COLOR.morado; }
      else if (tipo === "fuente") { r.font.highlightColor = COLOR.verde; }
      else if (tipo === "digital") { r.font.highlightColor = COLOR.turquesa; }
      await ctx.sync();
    });
  }

  async function insertar(car) {
    await Word.run(async function (ctx) {
      var r = ctx.document.getSelection().insertText(car, "Replace");
      r.select("End");
      await ctx.sync();
    });
  }

  global.DidactecaMotor = {
    soporta: soporta, corregir: corregir, comentar: comentar, borrarComentarios: borrarComentarios,
    contarComentarios: function () { return Word.run(async function (ctx) { return (await contarDidacteca(ctx)).length; }); },
    formato: formato, colores: colores, verificar: verificar, seleccion: seleccion, insertar: insertar,
    clave: clave
  };
})(typeof window !== "undefined" ? window : globalThis);
