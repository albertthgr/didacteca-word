/* Didacteca · Motor de Word (Office.js)
 * Equivale a las rutinas de Didacteca_Macros.bas: correcciones automáticas,
 * comentarios para revisión, formato de plantilla, colores, verificación
 * y atajos sobre la selección. Requiere Microsoft 365 o Word 2021 o posterior.
 */
(function (global) {
  "use strict";

  var R = global.DidactecaReglas;
  var LOTE = 120;
  var COLOR = { amarillo: "#FFFF00", fucsia: "#FF00FF", verde: "#00FF00", turquesa: "#00FFFF" };
  var SUBRAYADO = "#FF0000";
  var NO_REVISAR = ["VACIO", "FIGURA", "DE", "REFERENCIA", "FUENTE", "FICHA"];

  function soporta(set, ver) {
    try { return Office.context.requirements.isSetSupported(set, ver); } catch (e) { return false; }
  }

  function sumar(inf, cat, n) { if (n) inf[cat] = (inf[cat] || 0) + n; }

  /* ---------- lectura y clasificación de párrafos ---------- */
  async function cargarParrafos(ctx, opc) {
    var pars = ctx.document.body.paragraphs;
    pars.load("items/text,items/isListItem,items/tableNestingLevel,items/leftIndent,items/font/bold,items/font/name,items/style");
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
    var listas = {};
    if (opc && opc.listas) {
      var pend = [];
      pars.items.forEach(function (p, i) {
        if (p.isListItem) { var li = p.listItemOrNullObject; li.load("listString"); pend.push({ i: i, li: li }); }
      });
      if (pend.length) {
        try { await ctx.sync(); pend.forEach(function (o) { if (!o.li.isNullObject) listas[o.i] = o.li.listString || ""; }); }
        catch (e) { /* sin viñetas: se usa solo el texto */ }
      }
    }
    var estado = { enRefs: false };
    return pars.items.map(function (p, i) {
      var t = R.textoLimpio(p.text);
      var info = { figura: !!fig[i], enTabla: p.tableNestingLevel > 0, esLista: p.isListItem, sangriaIzq: p.leftIndent, negritas: p.font.bold, estilo: p.style };
      return { p: p, txt: p.text, t: t, tipo: R.tipoParrafo(info, t, estado), negritas: p.font.bold, fuente: p.font.name, listString: listas[i] || "", esLista: p.isListItem, enTabla: info.enTabla };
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

  // Párrafos (de la lista xs) que contienen un objeto de ecuación de Word: no se tocan ni se comentan (v3.1)
  async function conEcuacion(ctx, xs) {
    var unicos = xs.filter(function (x, k) { return xs.indexOf(x) === k; }), con = [];
    for (var i = 0; i < unicos.length; i += LOTE) {
      var g = unicos.slice(i, i + LOTE), ox = g.map(function (x) { return x.p.getOoxml(); });
      try { await ctx.sync(); } catch (e) { g.forEach(function (x) { con.push(x); }); continue; }   // si no se puede leer, mejor no tocar
      g.forEach(function (x, k) { if (/<m:oMath/.test(ox[k].value || "")) con.push(x); });
    }
    return con;
  }
  // Como enLotes, pero sin repartir las ediciones de un mismo párrafo entre lotes (se ubican todas antes de cambiar el texto)
  async function enLotesPorParrafo(ctx, items, fn, inf, avance, etiqueta, lectura) {
    var lote = [], hechos = 0;
    for (var i = 0; i < items.length; i++) {
      var j = i; while (j + 1 < items.length && items[j + 1].x === items[i].x) j++;
      var grupo = items.slice(i, j + 1);
      if (lote.length && lote.length + grupo.length > LOTE) { hechos += await enLotes(ctx, lote, fn, inf, avance, etiqueta, lectura) || 0; lote = []; }
      lote = lote.concat(grupo); i = j;
    }
    if (lote.length) hechos += await enLotes(ctx, lote, fn, inf, avance, etiqueta, lectura) || 0;
    return hechos;
  }

  /* v3.1: controles de contenido protegidos. El texto dentro de un control bloqueado («Contenido bloqueado»)
   * o de una lista desplegable/cuadro combinado no se puede editar: Word responde GeneralException.
   * Devuelve, para cada rango o párrafo, true si se puede editar (revisa el control y hasta 3 controles que lo contienen). */
  async function editables(ctx, objs) {
    var ok = objs.map(function () { return true; });
    if (!soporta("WordApi", "1.3")) return ok;
    var act = [];
    objs.forEach(function (o, i) { if (o && o.parentContentControlOrNullObject) act.push({ i: i, cc: o.parentContentControlOrNullObject }); });
    for (var nivel = 0; nivel < 4 && act.length; nivel++) {
      act.forEach(function (a) { a.cc.load("isNullObject,cannotEdit,type"); });
      try { await ctx.sync(); } catch (e) { return ok; }
      var sig = [];
      act.forEach(function (a) {
        if (a.cc.isNullObject) return;
        if (a.cc.cannotEdit || a.cc.type === "DropDownList" || a.cc.type === "ComboBox") { ok[a.i] = false; return; }
        sig.push({ i: a.i, cc: a.cc.parentContentControlOrNullObject });
      });
      act = sig;
    }
    return ok;
  }

  /* v3.1: quita los casos que tocan texto en superíndice o subíndice (exponentes «10⁻⁷» ya formateados, «vagua»).
   * partes(it) da los tramos [off, len] del párrafo que deben estar en texto normal. */
  async function sinIndices(ctx, items, partes, inf) {
    var rev = [];
    items.forEach(function (it) { partes(it).forEach(function (pt) { if (pt && pt[1] > 0) rev.push({ x: it.x, off: pt[0], len: pt[1], it: it }); }); });
    if (!rev.length) return items;
    await enLotes(ctx, rev, function (r, c) { r.font.load("superscript,subscript"); c.f = r.font; }, {}, null, "", true);
    rev.forEach(function (c) { if (!c.f || c.f.superscript !== false || c.f.subscript !== false) c.it.indice = true; });
    var fuera = items.filter(function (it) { return it.indice; }).length;
    if (fuera && inf) sumar(inf, "(sin tocar: superíndice o subíndice)", fuera);
    return items.filter(function (it) { return !it.indice; });
  }
  // Primer carácter que no es espacio desde «desde» (hacia adelante)
  function noEspacio(t, desde, hasta) { for (var k = desde; k < (hasta === undefined ? t.length : hasta); k++) if (!/\s/.test(t[k])) return k; return -1; }

  // Ubica una lista de {x, off, len} y aplica fn(rango, item). Devuelve cuántos se aplicaron.
  // lectura = true cuando fn no cambia el texto (comentar, seleccionar, leer formato): no se revisan los controles protegidos.
  async function enLotes(ctx, items, fn, inf, avance, etiqueta, lectura) {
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
      var aplicados = [], rsG = grupo.map(function (it, j) { return resolverLoc(locs[j]); });
      var okG = lectura ? null : await editables(ctx, rsG);
      grupo.forEach(function (it, j) {
        var r = rsG[j];
        if (!r) { sumar(inf, "(no ubicados)", 1); return; }
        if (okG && !okG[j]) { sumar(inf, "(sin cambiar: control de contenido protegido)", 1); return; }
        fn(r, it); aplicados.push(it);
      });
      try { await ctx.sync(); }
      catch (eL) {
        // v3.1: si Word rechaza el lote (GeneralException), se reintenta uno por uno y se salta el que falle.
        // Lo que Word ya aplicó del lote ya no se encuentra (el texto cambió) y no se repite.
        console.warn("Lote rechazado, reintento uno por uno:", eL && eL.debugInfo ? eL.debugInfo : eL);
        var reint = aplicados; aplicados = [];
        for (var k = 0; k < reint.length; k++) {
          try {
            var lk = prepararLoc(reint[k].x.p, reint[k].x.txt, reint[k].off, reint[k].len); await ctx.sync();
            var rk = resolverLoc(lk); if (!rk) continue;
            if (reint[k].texto) {   // comentario: si ya entró antes del error, no se duplica
              var cs = rk.getComments(); cs.load("items/content,items/id"); await ctx.sync();
              var ya = cs.items.filter(function (c) { return c.content === reint[k].texto; })[0];
              if (ya) { reint[k].com = ya; aplicados.push(reint[k]); continue; }
            }
            reint[k].com = undefined;
            fn(rk, reint[k]); await ctx.sync(); aplicados.push(reint[k]);
          } catch (eK) { sumar(inf, "(omitidos por error de Word)", 1); }
        }
      }
      hechos += aplicados.length;
      if (inf) aplicados.forEach(function (it) { if (it.cat) sumar(inf, it.cat, 1); });
    }
    return hechos;
  }

  /* ---------- zonas protegidas (v3.0) ----------
   * Ninguna corrección ni comentario toca el texto de una URL ni los párrafos de
   * «Creador de actividades» / «Activity maker» (sección con línea decorativa ● ● ●). */
  var RE_CREADOR = /creador de actividades|activity maker/i;
  // Zonas protegidas: URL, correos e instrucciones a Diseño dentro del párrafo
  function zonasURL(txt) { return R.todas(RE_NO_PALABRA, txt).map(function (m) { return [m.index, m.index + m[0].length]; }).concat(R.zonasDE(txt)); }
  function enZona(zonas, off, len) { return zonas.some(function (z) { return off < z[1] && off + len > z[0]; }); }
  function saltar(txt, off, len) { return RE_CREADOR.test(txt) || enZona(zonasURL(txt), off, len); }
  function escRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }

  // Reemplazos con búsqueda de Word que respetan las zonas protegidas.
  // tareas: [{ busca, opciones, re (RegExp global equivalente en JS), aplicar(rango) → true si cambió, cat, filtro? }]
  // filtro(txt, off, len) → false para saltar una coincidencia según su contexto (obliga a buscar párrafo por párrafo)
  // Si ninguna coincidencia cae en una zona protegida se busca en todo el documento (rápido);
  // si no, se busca párrafo por párrafo y se saltan las apariciones protegidas.
  async function reemplazarProtegido(ctx, tareas, inf, avance, etiqueta) {
    function ocurrencias(re, txt) { return R.todas(re, txt).map(function (m) { return [m.index, m[0].length]; }); }
    for (var i = 0; i < tareas.length; i += LOTE) {
      if (avance && etiqueta) avance(etiqueta);
      // El texto se vuelve a leer en cada lote: los lotes anteriores pudieron cambiarlo
      var pars = ctx.document.body.paragraphs;
      pars.load("items/text");
      await ctx.sync();
      var ps = pars.items.map(function (p) { return { p: p, txt: p.text, creador: RE_CREADOR.test(p.text), zonas: zonasURL(p.text) }; });
      var grupo = tareas.slice(i, i + LOTE);
      grupo.forEach(function (t) {
        var cand = ps.filter(function (x) { return ocurrencias(t.re, x.txt).length > 0; });
        t.cols = [];
        if (!cand.length) return;
        var riesgo = !!t.filtro || cand.some(function (x) {
          return x.creador || (x.zonas.length && ocurrencias(t.re, x.txt).some(function (o) { return enZona(x.zonas, o[0], o[1]); }));
        });
        if (!riesgo) {
          var col = ctx.document.body.search(t.busca, t.opciones); col.load("text");
          t.cols.push({ col: col, x: null });
        } else {
          cand.forEach(function (x) {
            if (x.creador) return;
            var c = x.p.search(t.busca, t.opciones); c.load("text");
            t.cols.push({ col: c, x: x });
          });
        }
      });
      try { await ctx.sync(); }
      catch (e) { grupo.forEach(function (t) { if (t.cols.length) sumar(inf, "(regla omitida: " + t.cat + ")", 1); t.cols = []; }); continue; }
      // v3.1: no se toca el texto de controles de contenido protegidos
      var todosR = [];
      grupo.forEach(function (t) { t.cols.forEach(function (c) { c.col.items.forEach(function (it) { todosR.push(it); }); }); });
      var okR = await editables(ctx, todosR), bloq = [];
      todosR.forEach(function (it, k) { if (!okR[k]) bloq.push(it); });
      grupo.forEach(function (t) {
        var n = 0;
        t.cols.forEach(function (c) {
          var items = c.col.items, permitidos = items;
          if (c.x && (c.x.zonas.length || t.filtro)) {
            var occ = ocurrencias(t.re, c.x.txt);
            if (occ.length !== items.length) { sumar(inf, t.filtro ? "(omitidos: no se pudo ubicar el contexto)" : "(omitidos junto a una URL)", items.length); return; }
            permitidos = items.filter(function (it, k) { return !enZona(c.x.zonas, occ[k][0], occ[k][1]) && (!t.filtro || t.filtro(c.x.txt, occ[k][0], occ[k][1])); });
          }
          permitidos.forEach(function (it) { if (bloq.indexOf(it) >= 0) { sumar(inf, "(sin cambiar: control de contenido protegido)", 1); return; } if (t.aplicar(it)) n++; });
        });
        sumar(inf, t.cat, n);
      });
      await ctx.sync();
    }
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
        if (opc.ingles) {
          // Modo inglés: pronombre I y extranjerismos sin diacríticos (no se aplica la lista del español)
          R.EN_CORRECCIONES_PALABRAS.forEach(function (grp) {
            grp.pares.forEach(function (p) {
              tareas.push({ de: p.de, a: p.a, palabra: grp.palabra, cat: grp.cat });
              if (grp.mayusculas && R.capitalizar(p.de) !== p.de) tareas.push({ de: R.capitalizar(p.de), a: R.capitalizar(p.a), palabra: grp.palabra, cat: grp.cat });
            });
          });
        }
        if (!opc.ingles) grupos.filter(function (g) { return !g.manual; }).forEach(function (g) {
          var cat = "M5 " + (g.seccion || "Lista de variantes");
          g.variantes.forEach(function (v) {
            tareas.push({ de: v, a: g.preferida, palabra: true, cat: cat });
            if (g.soloMin[v]) return;
            var cv = R.capitalizar(v);
            if (cv !== v) tareas.push({ de: cv, a: R.capitalizar(g.preferida), palabra: true, cat: cat });
            if (v.toUpperCase() !== cv) tareas.push({ de: v.toUpperCase(), a: g.preferida.toUpperCase(), palabra: true, cat: cat });
          });
        });
        // 2. Términos históricos y abreviaturas (M3); leyes, teorías y teoremas; en modo ciencias, leyes y elementos químicos
        if (!opc.ingles) {
          var grs = R.CORRECCIONES_PALABRAS.concat(R.CORRECCIONES_ENUNCIADOS, opc.exactas ? R.CORRECCIONES_LEYES.concat(R.CORRECCIONES_ELEMENTOS) : []);
          grs.forEach(function (grp) {
            grp.pares.forEach(function (p) { tareas.push({ de: p.de, a: p.a, palabra: grp.palabra, cat: grp.cat, filtro: grp.filtro }); });
          });
        }
        avance("Corrigiendo grafías y abreviaturas…");
        var LW = "A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9";
        await reemplazarProtegido(ctx, tareas.map(function (t) {
          return { cat: t.cat, filtro: t.filtro, busca: clave(t.de), opciones: { matchCase: true, matchWholeWord: t.palabra },
            re: new RegExp((t.palabra ? "(?<![" + LW + "])" : "") + escRe(t.de) + (t.palabra ? "(?![" + LW + "])" : ""), "g"),
            aplicar: function (it) { if (it.text !== t.de) return false; it.insertText(t.a, "Replace"); return true; } };
        }), inf);
        // 3. Punto final en viñetas (M4; en inglés depende de la estructura y se comenta)
        if (!opc.ingles) {
        avance("Revisando viñetas…");
        var pars = doc.body.paragraphs;
        pars.load("items/text,items/isListItem,items/style");
        await ctx.sync();
        var nv = 0, okV = await editables(ctx, pars.items);
        pars.items.forEach(function (p, iV) {
          if (!okV[iV]) return;
          var t = R.textoLimpio(p.text);
          var esVineta = p.isListItem || R.RE_VINETA_MANUAL.test(t);
          if (!esVineta || R.RE.de.test(t) || R.RE.estiloDE.test(p.style || "") || RE_CREADOR.test(t) || /\s$/.test(p.text.replace(/\r$/, ""))) return;
          if (R.necesitaPunto(t)) { p.insertText(".", "End"); nv++; }
        });
        await ctx.sync();
        sumar(inf, "M4 Punto final en viñetas", nv);
        }

        // 3b. Instrucción a Diseño unificada: «Diseño. Agrega…», «DISEÑO:», «DE.» → «DE: agrega…» (v3.1)
        if (!opc.ingles) {
          var psD = await cargarParrafos(ctx), itemsD = [];
          psD.forEach(function (x) { var d = R.disenoConPunto(x.txt); if (d) itemsD.push({ x: x, off: d.off, len: d.len, nuevo: d.nuevo, cat: d.cat }); });
          if (itemsD.length) await enLotes(ctx, itemsD, function (r, it) { r.insertText(it.nuevo, "Replace"); }, inf, avance, "Instrucciones a Diseño");
          // Pie de figura: «Figura 5.1: Título» → «FIGURA 5.1. Título» (v3.1)
          var psF = await cargarParrafos(ctx), itemsF = [];
          psF.forEach(function (x) {
            if (["REFERENCIA", "FICHA", "DE"].indexOf(x.tipo) >= 0) return;
            var f = R.formatoPieFigura(x.txt); if (f) itemsF.push({ x: x, off: f.off, len: f.len, nuevo: f.nuevo, cat: f.cat });
          });
          if (itemsF.length) await enLotes(ctx, itemsF, function (r, it) { r.insertText(it.nuevo, "Replace"); }, inf, avance, "Pies de figura");
        }

        // 4. Números con letra → cifras (no en modo inglés: allí del uno al diez van con letra); también en instrucciones a Diseño (v3.1)
        if (!opc.ingles) {
          avance("Cambiando números con letra por cifras…");
          var psN = await cargarParrafos(ctx), itemsN = [];
          psN.forEach(function (x) {
            if (["TITULO", "REFERENCIA", "FICHA", "VACIO", "FIGURA"].indexOf(x.tipo) >= 0) return;
            R.numerosEnLetra(x.txt).forEach(function (n) { if (saltar(x.txt, n.off, n.len)) return; itemsN.push({ x: x, off: n.off, len: n.len, cifra: n.cifra, cat: "M1 Números con letra a cifras" }); });
          });
          await enLotes(ctx, itemsN, function (r, it) { r.insertText(it.cifra, "Replace"); }, inf, avance, "Números");
        }

        // 4a. Ciencias (v3.1): todo guion de matemáticas → signo menos (U+2212) y espacios alrededor de los operadores.
        //     Los párrafos con formato de ecuación de Word no se tocan.
        if (opc.exactas) {
          avance("Signo menos y espacios en expresiones…");
          var psM = await cargarParrafos(ctx), itemsM = [];
          psM.forEach(function (x) {
            if (["TITULO", "DE", "REFERENCIA", "FICHA", "VACIO", "FIGURA", "FUENTE"].indexOf(x.tipo) >= 0) return;
            R.expresionesCiencias(x.txt).forEach(function (u) { if (saltar(x.txt, u.off, u.len)) return; itemsM.push({ x: x, off: u.off, len: u.len, nuevo: u.nuevo, cat: u.cat }); });
          });
          var ecM = await conEcuacion(ctx, itemsM.map(function (it) { return it.x; }));
          itemsM = itemsM.filter(function (it) { return ecM.indexOf(it.x) < 0; });
          if (ecM.length) sumar(inf, "(párrafos con ecuación de Word sin tocar)", ecM.length);
          // v3.1: el signo y lo que lo sigue deben ir en texto normal; un exponente «⁻⁷» ya formateado no se toca
          itemsM = await sinIndices(ctx, itemsM, function (it) {
            var t = it.x.txt, o = noEspacio(t, it.off, it.off + it.len), o2 = noEspacio(t, it.off + it.len);
            return [o >= 0 ? [o, 1] : null, o2 >= 0 ? [o2, 1] : null];
          }, inf);
          await enLotesPorParrafo(ctx, itemsM, function (r, it) { r.insertText(it.nuevo, "Replace"); }, inf, avance, "Signo menos y espacios");
        }

        // 4b. Espacio fino (¼ de espacio, U+2005) entre cifra y símbolo de unidad: 40 °C, 5 km
        if (!opc.ingles) {
          avance("Espacio fino entre cifras y unidades…");
          var psU = await cargarParrafos(ctx), itemsU = [];
          psU.forEach(function (x) {
            if (["DE", "REFERENCIA", "FICHA", "VACIO", "FIGURA"].indexOf(x.tipo) >= 0) return;
            R.espaciosUnidades(x.txt, opc.exactas).forEach(function (u) { if (saltar(x.txt, u.off, u.len)) return; itemsU.push({ x: x, off: u.off, len: u.len, nuevo: u.nuevo, cat: "M1 Espacio fino entre cifra y unidad", uOff: u.uOff, uLen: u.uLen, unaLetra: u.unaLetra, supOff: u.supOff, supLen: u.supLen }); });
          });
          if (opc.exactas) { var ecU = await conEcuacion(ctx, itemsU.map(function (it) { return it.x; })); itemsU = itemsU.filter(function (it) { return ecU.indexOf(it.x) < 0; }); }
          // v3.1: la cifra debe ir en texto normal («10⁻⁷ m»: el 7 del exponente no es la cantidad)
          itemsU = await sinIndices(ctx, itemsU, function (it) { var t = it.x.txt, k = it.off; while (k < it.uOff && /[\d.,]/.test(t[k])) k++; return [[it.off, k - it.off]]; }, inf);
          // v3.1: decide por formato. Una unidad de una letra en cursiva es una variable; «25 m2» solo es área si el 2 va en superíndice.
          var revF = [];
          itemsU.forEach(function (it) {
            if (it.unaLetra) revF.push({ x: it.x, off: it.uOff, len: it.uLen, it: it, que: "italic" });
            if (it.supOff !== undefined) revF.push({ x: it.x, off: it.supOff, len: it.supLen, it: it, que: "superscript" });
          });
          if (revF.length) {
            await enLotes(ctx, revF, function (r, c) { r.font.load("italic,superscript"); c.r = r; }, {}, null, "", true);
            revF.forEach(function (c) {
              var f = c.r && c.r.font; if (!f) { c.it.descartar = true; return; }
              if (c.que === "italic" && f.italic !== false) c.it.descartar = true;            // cursiva (o mezcla): variable
              if (c.que === "superscript" && f.superscript !== true) c.it.descartar = true;   // «m2» sin superíndice: no es área
            });
            itemsU = itemsU.filter(function (it) { return !it.descartar; });
          }
          await enLotesPorParrafo(ctx, itemsU, function (r, it) { r.insertText(it.nuevo, "Replace"); }, inf, avance, "Unidades");
        }

        // 4b2. Ciencias: exponente con carácter especial («x⁴», «m²») → cifra normal con formato de superíndice (v3.1)
        if (opc.exactas) {
          var psS = await cargarParrafos(ctx), itemsS = [];
          psS.forEach(function (x) {
            if (["DE", "REFERENCIA", "FICHA", "VACIO", "FIGURA"].indexOf(x.tipo) >= 0) return;
            R.superindicesEspeciales(x.txt).forEach(function (u) { if (saltar(x.txt, u.off, u.len)) return; itemsS.push({ x: x, off: u.off, len: u.len, nuevo: u.nuevo, cat: u.cat }); });
          });
          var ecS = await conEcuacion(ctx, itemsS.map(function (it) { return it.x; }));
          itemsS = itemsS.filter(function (it) { return ecS.indexOf(it.x) < 0; });
          await enLotesPorParrafo(ctx, itemsS, function (r, it) {
            var nr = r.insertText(it.nuevo, "Replace") || r;
            if (nr.font) nr.font.superscript = true;
          }, inf, avance, "Superíndices");
        }

        // 4c. Punto final en celdas de tabla (materiales y contenido; no en encabezados, química, cifras ni tablas para llenar) (v3.1)
        if (!opc.ingles) {
          avance("Punto final en celdas de tabla…");
          var psT = await cargarParrafos(ctx), itemsT = [];
          // Corridas de párrafos de tabla (cualquier párrafo fuera de tabla las separa); cada tabla se juzga por sus propias celdas
          var corridas = [], cur = null;
          psT.forEach(function (x) { if (x.enTabla) { if (!cur) { cur = []; corridas.push(cur); } cur.push(x); } else cur = null; });
          corridas.forEach(function (run) {
            var txts = run.map(function (x) { return x.t; }), primeras = txts.filter(Boolean).slice(0, 6);
            var plantilla = primeras.some(function (c) { return /^(Objetivo|Meta educativa|Contenidos? formativos?)$/i.test(c); });
            var evaluacion = primeras.some(function (c) { return /^(Escala estimativa|Lista de cotejo|R[uú]brica|Transversalidad|PE\s*\d+)/i.test(c); });
            var vacias = txts.filter(function (t) { return !t; }).length;
            if (evaluacion || (!plantilla && vacias >= 2)) return;     // evaluación, transversalidad y tablas para llenar
            run.forEach(function (x, k) {
              if (!x.t || x.esLista || x.negritas === true || ["DE", "FUENTE", "TITULO"].indexOf(x.tipo) >= 0) return;
              if (!plantilla && k === 0) return;                        // primera celda: título o encabezado
              if (!R.celdaNecesitaPunto(x.t, plantilla) || /\s$/.test(x.txt.replace(/\r$/, ""))) return;
              itemsT.push(x);
            });
          });
          {
            var okT = await editables(ctx, itemsT.map(function (x) { return x.p; }));
            itemsT = itemsT.filter(function (x, k) { return okT[k]; });
            itemsT.forEach(function (x) { x.p.insertText(".", "End"); });
            await ctx.sync();
            sumar(inf, "M4 Punto final en celdas de tabla", itemsT.length);
          }
        }

        // 4d. Ciencias: párrafo que termina en coma antes de una ecuación → dos puntos (v3.1)
        if (opc.exactas) {
          var psC = await cargarParrafos(ctx), candC = [];
          psC.forEach(function (x, i) {
            if (!x.t || !/,\s*$/.test(x.txt) || ["TITULO", "DE", "REFERENCIA", "FICHA"].indexOf(x.tipo) >= 0) return;
            var j = i + 1; while (j < psC.length && !psC[j].t) j++;
            if (j < psC.length) candC.push({ x: x, sig: psC[j] });
          });
          var ecC = await conEcuacion(ctx, candC.map(function (c) { return c.sig; }));
          var itemsC = candC.filter(function (c) { return ecC.indexOf(c.sig) >= 0 || R.pareceEcuacion(c.sig.t); }).map(function (c) {
            var off = c.x.txt.replace(/\s*$/, "").length - 1; return { x: c.x, off: off, len: 1, cat: "EX Dos puntos antes de una ecuación" };
          });
          await enLotes(ctx, itemsC, function (r) { r.insertText(":", "Replace"); }, inf, avance, "Dos puntos");
        }

        // 5. Signos de puntuación y espacios (M1/M4), uno por uno
        var signos = opc.ingles
          ? R.CORRECCIONES_SIGNOS.filter(function (c) { return R.EN_SIGNOS_FUERA.indexOf(c.cat) < 0; }).concat(R.EN_CORRECCIONES_SIGNOS)
          : R.CORRECCIONES_SIGNOS;
        for (var k = 0; k < signos.length; k++) {
          var c = signos[k];
          avance("Corrigiendo: " + c.cat.replace(/^M\d\s/, "") + "…");
          await reemplazarProtegido(ctx, [{ cat: c.cat, busca: c.busca, opciones: { matchWildcards: c.comodines, matchCase: true }, re: c.js,
            aplicar: (function (cc) { return function (it) { var nt = cc.cambiar(it.text); if (nt === it.text) return false; it.insertText(nt, "Replace"); return true; }; })(c) }], inf);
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

  // Borra los comentarios de Didacteca y quita el subrayado rojo que acompaña a los de mayúsculas.
  async function borrarLista(ctx, lst) {
    var prefs = [R.CONFIG.ETIQUETA + " · " + R.C.MAY, R.CONFIG.ETIQUETA + " · " + R.C.ENM, R.CONFIG.ETIQUETA + " · " + R.C.ORT];
    lst.forEach(function (c) {
      var cont = c.content || "";
      if (prefs.some(function (p) { return cont.indexOf(p) === 0; })) { try { c.getRange().font.underline = "None"; } catch (e) {} }
      c.delete();
    });
    await ctx.sync();
  }

  async function borrarComentarios() {
    return Word.run(async function (ctx) {
      var lst = await contarDidacteca(ctx);
      await borrarLista(ctx, lst);
      return lst.length;
    });
  }

  /* Decisiones del panel de revisión (v3.1): «ap» aprobado, «ig» ignorado. Se guardan en esta computadora;
   * la clave es categoría + fragmento + texto alrededor, así sobrevive a que cambie la posición del párrafo. */
  var K_DEC = "didacteca.revision.decisiones", MAX_DEC = 5000;
  function leerDec() { try { return JSON.parse(localStorage.getItem(K_DEC) || "{}") || {}; } catch (e) { return {}; } }
  function guardarDec(d) {
    try { var ks = Object.keys(d); if (ks.length > MAX_DEC) ks.slice(0, ks.length - MAX_DEC).forEach(function (k) { delete d[k]; }); localStorage.setItem(K_DEC, JSON.stringify(d)); } catch (e) {}
  }
  function claveCom(it) {
    var t = it.x.txt, a = Math.max(0, it.off - 30);
    return it.cat + "|" + t.substr(it.off, it.len) + "|" + t.substr(a, it.off - a + it.len + 30).replace(/\s+/g, " ").trim();
  }
  function decidir(clave, d) { var dec = leerDec(); if (d) { delete dec[clave]; dec[clave] = d; } else delete dec[clave]; guardarDec(dec); }
  function contarDecisiones() { var d = leerDec(), n = { ap: 0, ig: 0 }; Object.keys(d).forEach(function (k) { if (n[d[k]] !== undefined) n[d[k]]++; }); return n; }
  function olvidarDecisiones() { try { localStorage.removeItem(K_DEC); } catch (e) {} }

  async function buscarComentario(ctx, id) {
    var cs = ctx.document.body.getComments(); cs.load("items/id,items/content"); await ctx.sync();
    for (var i = 0; i < cs.items.length; i++) if (cs.items[i].id === id) return cs.items[i];
    return null;
  }
  async function irAComentario(id) {
    return Word.run(async function (ctx) { var c = await buscarComentario(ctx, id); if (!c) return false; c.getRange().select(); await ctx.sync(); return true; });
  }
  async function quitarComentario(id) {
    return Word.run(async function (ctx) { var c = await buscarComentario(ctx, id); if (!c) return false; await borrarLista(ctx, [c]); return true; });
  }

  function marca(x, m) {
    return { x: x, off: m.off, len: m.len, cat: m.cat, mayus: !!m.mayus, texto: R.CONFIG.ETIQUETA + " · " + m.cat + "] " + m.comentario };
  }
  function enPrimeraPalabra(x, cat, comentario) { return marca(x, R.marcaPrimeraPalabra(x.txt, cat, comentario)); }

  async function comentar(opc, inf, avance) {
    await Word.run(async function (ctx) {
      if (opc.borrarPrevios) {
        var previos = await contarDidacteca(ctx);
        await borrarLista(ctx, previos);
        if (previos.length) inf["(comentarios previos borrados)"] = previos.length;
      }
      avance("Leyendo el documento…");
      var ps = await cargarParrafos(ctx, { listas: opc.exactas });
      var C = R.C, EX = R.EX;
      var pend = [];        // comentarios directos
      var formato = [];     // comentarios que dependen del formato del texto (superíndice, negritas)
      var ecuacion = {};    // índice de párrafo → marcas que se descartan si ya hay objeto de ecuación
      var tablas = [];      // corridas de párrafos de tabla
      var est = { enEjemplo: false, enSolucion: false, solX: null, tieneR: false, enActividad: false };
      var tabla = null, prevNE = null, nTabla = 0, ladillo = null;
      function cerrarLadillo() {
        var l = ladillo; ladillo = null;
        if (!l || !l.primero) return;
        if (l.chars < 400 || l.chars > 450) {
          pend.push(enPrimeraPalabra(l.primero, C.ENE, "Los ladillos (subheads) tienen entre 400 y 450 caracteres; este tiene " + l.chars + "."));
        }
      }

      function cerrarEjemplo() {
        // (A), (D) y (R) son solo la leyenda de la estructura (v3.0): ya no se pide marcar el resultado
        est.enEjemplo = est.enSolucion = false; est.solX = null; est.tieneR = false;
      }

      function cerrarTabla(siguiente) {
        var t = tabla; tabla = null; tablas.push(t);
        if (t.plantilla) return;   // tabla de la plantilla o de cuestionario
        if (t.enEjemplo) return;   // v3.1: las tablas de ejemplos y soluciones no llevan título ni fuente
        if (t.enActividad) {}      // v3.1: las tablas para llenar de las actividades no llevan fuente
        else if (!siguiente || siguiente.tipo !== "FUENTE") {
          pend.push(enPrimeraPalabra(t.primero, C.EXT, "Debajo de toda tabla va la fuente: «Fuente: elaboración propia.» o, si el contenido es retomado, «Fuente: Apellido, año.»"));
        } else if (!EX.fuenteOk.test(siguiente.t)) {
          pend.push(enPrimeraPalabra(siguiente, C.EXT, "Formato de la fuente: «Fuente: elaboración propia.» o «Fuente: Apellido, año.»"));
        }
        if (t.enActividad && t.titulo) {
          pend.push(enPrimeraPalabra(t.titulo, C.EXT, "En las actividades, las tablas no se titulan."));
        } else if (!t.enActividad && !t.titulo) {
          pend.push(enPrimeraPalabra(t.primero, C.EXT, "Falta el título de la tabla: «TABLA #.#. TÍTULO», en mayúsculas y negritas."));
        } else if (t.titulo) {
          var nt = R.notasTituloTabla(t.titulo.t, t.titulo.negritas);
          if (nt.length) pend.push(enPrimeraPalabra(t.titulo, C.EXT, nt.join(" ")));
        }
      }

      ps.forEach(function (x, i) {
        // ---- Estructura de Exactas: regiones de ejemplo, solución, actividad y tablas
        if (opc.exactas) {
          // Se usa la posición en tabla (no el tipo): «Fuente:» y «DE:» dentro de una tabla tienen su propio tipo
          if (tabla && !x.enTabla && x.t) cerrarTabla(x);
          if (x.enTabla && x.t && !tabla) {
            var tit = prevNE && EX.tablaTitulo.test(prevNE.t) ? prevNE : (EX.tablaTitulo.test(x.t) ? x : null);
            // v3.1: también es de actividad si la presenta una indicación al estudiante o «DE: DEJAR ESPACIO…»
            // (una actividad puede traer su propio título T2, que corta la región de actividad)
            var paraLlenar = false;
            for (var jj = i - 1, vistos = 0; jj >= 0 && vistos < 3; jj--) {
              if (!ps[jj].t || ps[jj].enTabla) continue;
              vistos++;
              if (EX.tablaParaLlenar.test(ps[jj].t.replace(/^(DE|Diseño|DISEÑO)\s*[:.,]\s*/, ""))) { paraLlenar = true; break; }
            }
            tabla = { primero: x, titulo: tit, enActividad: est.enActividad || paraLlenar, enEjemplo: est.enEjemplo || est.enSolucion, k: nTabla++, plantilla: EX.tablaPlantilla.test(x.t), celdas: 0 };
          }
          if (tabla && x.enTabla && x.t && tabla.celdas++ < 6 && EX.tablaPlantilla.test(x.t)) tabla.plantilla = true;   // v3.1
          if (x.tipo === "TITULO" || x.tipo === "DE") { cerrarEjemplo(); if (x.tipo === "TITULO") est.enActividad = false; }
          if (x.t && x.t.length < 60 && EX.actividad.test(x.t)) { cerrarEjemplo(); est.enActividad = true; }
          // La solución termina con un encabezado que no es «Inciso» o con un párrafo de prosa largo
          if (est.enSolucion && x !== est.solX && x.t && !EX.ejemplo.test(x.t) &&
              ((x.tipo === "ENCABEZADO" && !EX.inciso.test(x.t)) ||
               (x.tipo === "CUERPO" && !x.listString && !EX.pasoManual.test(x.t) && x.t.split(/\s+/).length >= 25))) cerrarEjemplo();
          if (x.t.length < 250 && EX.ejemplo.test(x.t)) {
            cerrarEjemplo(); est.enEjemplo = true;
            var nte = R.notasTituloEjemplo(x.t);
            if (nte.length) pend.push(enPrimeraPalabra(x, C.EXJ, nte.join(" ")));
            var gt = R.marcaGerundioTitulo(x.txt, x.t); if (gt) pend.push(marca(x, gt));   // v3.1
          } else if (est.enEjemplo && !est.enSolucion && EX.solucion.test(x.t)) {
            est.enSolucion = true; est.solX = x;
            var w = /^\S+/.exec(x.t)[0].replace(/[^A-Za-zÁÉÍÓÚáéíóúñÑ]/g, "");
            var off = x.txt.indexOf(w);
            if (off >= 0) formato.push({ x: x, off: off, len: w.length, cat: C.EXJ, props: ["bold", "italic"],
              ok: function (f) { return f.bold === true && f.italic === true; },
              texto: R.CONFIG.ETIQUETA + " · " + C.EXJ + "] «Solución» va siempre en negritas y cursivas." });
          }
        }
        if (x.t) prevNE = x;

        // ---- Modo inglés: ladillos (entre «DE: … LADILLO/SUBHEAD» y la siguiente instrucción DE:)
        if (opc.ingles) {
          if (x.tipo === "DE") {
            if (ladillo) cerrarLadillo();
            if (/LADILLO|SUBHEAD/i.test(x.t) && !/TERMINA|FIN/i.test(x.t)) ladillo = { primero: null, chars: 0, n: 0 };
          } else if (ladillo && x.t) {
            if (!ladillo.primero) ladillo.primero = x;
            ladillo.chars += x.t.length + (ladillo.n ? 1 : 0); ladillo.n++;
          }
          if (x.tipo === "REFERENCIA" && R.RE_EN_SUSCRIPCION.test(x.txt)) {
            pend.push(enPrimeraPalabra(x, C.ENR, "Las lecturas no deben provenir de sitios con suscripción (The New York Times, The Guardian…)."));
          }
        }
        if (NO_REVISAR.indexOf(x.tipo) >= 0 || RE_CREADOR.test(x.t)) return;

        var ms;
        if (opc.ingles) {
          // ---- Reglas de la guía editorial de Inglés (no se aplican las del español)
          ms = [];
          R.marcasIngles(x.txt, x.t, x.tipo).forEach(function (m) {
            var tx = R.CONFIG.ETIQUETA + " · " + m.cat + "] " + m.comentario;
            var f = null;
            if (m.sup === "no") f = { props: ["superscript"], ok: function (ft) { return ft.superscript !== true; } };
            else if (m.negritas) f = { props: ["bold"], ok: function (ft) { return ft.bold === true; } };
            else if (m.ejemplo === "palabra") f = { props: ["bold", "italic"], ok: function (ft) { return ft.bold === true && ft.italic !== true; } };
            else if (m.ejemplo === "texto" || m.cursiva) f = { props: ["italic"], ok: function (ft) { return ft.italic === true; } };
            if (f) formato.push({ x: x, off: m.off, len: m.len, cat: m.cat, props: f.props, ok: f.ok, texto: tx });
            else ms.push(m);
          });
          if (x.tipo === "CUERPO") ms = ms.concat(R.marcasParrafoIngles(x.txt, x.t));
          if (x.tipo === "TITULO") ms = ms.concat(R.marcasTituloIngles(x.txt, x.t));
          if (x.esLista || R.RE_VINETA_MANUAL.test(x.t)) { var mv = R.marcaVinetaIngles(x.txt, x.t); if (mv) ms.push(mv); }
        } else {
          // ---- Reglas generales (manuales 1 a 11)
          ms = R.marcasDeReglas(x.txt);
          if (est.enSolucion) ms = ms.filter(function (m) { return m.cat !== C.RED; }); // la solución usa "nosotros"
          if (x.tipo === "CUERPO") ms = ms.concat(R.marcasDeParrafo(x.txt, x.t));
        }

        // ---- Reglas de Exactas
        // Exactas: la resta lleva signo menos; «que:» al final y «: (» antes de una operación son normales
        if (opc.exactas) {
          var menos = R.menosEnExactas(x.txt);
          ms = ms.filter(function (m) {
            if (/^No se ponen dos puntos tras/.test(m.comentario)) return false;   // v3.1: «se obtiene que:» antes de una ecuación
            if (/^Tras dos puntos va minúscula/.test(m.comentario) && R.formulaTrasDosPuntos(x.txt, m.off)) return false;
            if (/^Si es un diálogo/.test(m.comentario) && /^[\-–]\s*[\da-zA-Z(]/.test(x.txt.slice(m.off)) && !/^[\-–]\s*[A-Za-zÁÉÍÓÚáéíóúñ]{2}/.test(x.txt.slice(m.off))) {
              m.cat = C.EXN; m.comentario = "En ciencias, la resta y los negativos llevan signo menos (−, U+2212), no guion. La corrección automática lo cambia.";
            }
            if (/^La coma, el punto y coma y los dos puntos nunca/.test(m.comentario) && /^[:]\s*\(\s*[0-9\-–−√π]/.test(x.txt.substr(m.off, m.len + 3))) return false;
            if (/^Guion entre espacios/.test(m.comentario) && menos.some(function (u) { return u.off >= m.off && u.off < m.off + m.len; })) {
              m.cat = C.EXN; m.comentario = "En Exactas, la resta y los negativos llevan signo menos (−, U+2212), no guion. La corrección automática lo cambia.";
            }
            return true;
          });
        }
        if (opc.exactas && ["CUERPO", "LISTA", "ENCABEZADO", "TABLA", "CITA", "PIE"].indexOf(x.tipo) >= 0) {
          // Ciencias: «sp.», «spp.», «aff.» y unidades tras una cifra van en redondas
          R.marcasCiencias(x.txt).forEach(function (m) {
            if (enZona(zonasURL(x.txt), m.off, m.len)) return;
            formato.push({ x: x, off: m.off, len: m.len, cat: m.cat, props: ["italic"],
              ok: function (f) { return f.italic !== true; }, texto: R.CONFIG.ETIQUETA + " · " + m.cat + "] " + m.comentario });
          });
          R.marcasExactas(x.txt, x.t, { inicioNumero: x.tipo === "CUERPO" && !est.enSolucion && !x.listString }).forEach(function (m) {
            if (m.ecuacion) (ecuacion[i] = ecuacion[i] || []).push(m);
            else if (m.sup) formato.push({ x: x, off: m.off, len: m.len, cat: m.cat, props: ["superscript"],
              ok: function (f) { return f.superscript === true; }, texto: R.CONFIG.ETIQUETA + " · " + m.cat + "] " + m.comentario });
            else ms.push(m);
          });
          if (est.enSolucion && x !== est.solX && !EX.inciso.test(x.t)) {
            var gp = R.marcaGerundioPaso(x.txt, x.t); if (gp) ms.push(gp);   // v3.1: pasos en primera persona del plural
            var numerado = EX.pasoManual.test(x.t) || /^\d+[.)]$/.test(x.listString);
            if (numerado) {
              var rp = R.revisarPaso(x.t);
              if (rp.esR) est.tieneR = true;
              if (rp.notas.length) ms.push(R.marcaPrimeraPalabra(x.txt, C.EXJ, rp.notas.join(" ")));
            }
          } else if (est.enEjemplo && !est.enSolucion && !EX.ejemplo.test(x.t)) {
            ms = ms.concat(R.marcasEnunciado(x.txt, x.t, x.listString));
          }
        }

        var zu = zonasURL(x.txt);
        ms.forEach(function (m) { if (m.len > 0 && !enZona(zu, m.off, m.len)) pend.push(marca(x, m)); });
      });
      if (tabla) cerrarTabla(null);
      cerrarEjemplo();
      if (ladillo) cerrarLadillo();

      // Numeración de figuras, tablas y ejemplos
      if (opc.numeracion) {
        var url = (Office.context.document && Office.context.document.url) || "", archivo = url.split(/[\\/]/).pop();
        try { archivo = decodeURIComponent(archivo); } catch (e) {}
        var rn = R.revisarNumeracion(ps, archivo);
        var tiposN = Array.isArray(opc.numeracion) ? opc.numeracion : ["figura", "tabla", "ejemplo"];   // v3.1: por tipo
        rn.marcas.forEach(function (m) { if (!m.k || tiposN.indexOf(m.k) >= 0) pend.push(marca(ps[m.i], m)); });
        opc.salidaNumeracion = rn.resumen;
      }

      if (opc.exactas) {
        // Títulos de columna en mayúsculas
        if (tablas.length) {
          try {
            var tbs = ctx.document.body.tables;
            tbs.load("items/values,items/nestingLevel");
            await ctx.sync();
            var top = tbs.items.filter(function (tb) { return tb.nestingLevel === 1; });
            tablas.forEach(function (t) {
              if (t.plantilla || t.enEjemplo) return;   // v3.1: tampoco en tablas de ejemplos y soluciones
              // v3.1: se empareja por el texto de la primera celda (las tablas en cuadros de texto descuadran la posición)
              var norm = function (v) { return String(v || "").replace(/\s+/g, " ").trim(); };
              var tb = top.filter(function (tt) {
                var pc = [].concat.apply([], tt.values || []).map(norm).filter(Boolean)[0];
                return pc && pc === norm(t.primero.t);
              })[0] || (top[t.k] && [].concat.apply([], top[t.k].values || []).map(norm).filter(Boolean)[0] === norm(t.primero.t) ? top[t.k] : null);
              if (!tb || !tb.values || !tb.values.length) return;
              var v = tb.values, r = EX.tablaTitulo.test(String(v[0][0] || "").trim()) ? 1 : 0;
              var enc = (v[r] || []).map(function (c) { return String(c).trim(); }).filter(Boolean);
              // v3.1: solo cuenta una palabra en minúsculas de 2 letras o más («Condición»); no «GRx» (subíndice) ni una variable sola («x»)
              if (enc.some(function (c) { return /[a-záéíóúüñ]{2,}/.test(c); })) {
                pend.push(enPrimeraPalabra(t.primero, C.EXT, "Los títulos de columna van en mayúsculas y negritas."));
              }
            });
          } catch (e) { /* sin acceso a tablas */ }
        }
        // Ecuaciones tecleadas: se descartan si el párrafo ya contiene un objeto de ecuación
        var idx = Object.keys(ecuacion);
        if (idx.length) {
          avance("Revisando ecuaciones…");
          var ox = idx.map(function (i) { return { i: i, r: ps[i].p.getOoxml() }; });
          try { await ctx.sync(); } catch (e) { ox.forEach(function (o) { o.r = { value: "" }; }); }
          ox.forEach(function (o) {
            if (/<m:oMath/.test(o.r.value || "")) return;
            ecuacion[o.i].forEach(function (m) { pend.push(marca(ps[o.i], m)); });
          });
        }
      }


      // Ortografía: comentario con sugerencias (hasta 3 por palabra) y subrayado rojo en todas
      if (opc.revisor) {
        avance("Revisando ortografía…");
        var desc = await ortografiaEn(ctx, opc.revisor, opc), sug = 0;
        desc.forEach(function (g) {
          var s = sug < 200 ? opc.revisor.sugerir(g.palabra, 4) : [];
          sug++;
          var txtC = "Palabra no reconocida por el diccionario" + (g.casos.length > 1 ? " (aparece " + g.casos.length + " veces)" : "") + "." +
            (s.length ? " ¿Quisiste decir: " + s.join(", ") + "?" : "") + " Si es correcta, agrégala a las palabras aceptadas.";
          g.casos.forEach(function (c, i) {
            pend.push({ x: c.x, off: c.off, len: c.len, cat: C.ORT, mayus: true,
              texto: R.CONFIG.ETIQUETA + " · " + C.ORT + "] " + txtC });
          });
        });
      }

      if (opc.exactas) {   // v3.1: el formato de ecuación de Word no se comenta
        var ecP = await conEcuacion(ctx, pend.concat(formato).map(function (it) { return it.x; }).filter(Boolean));
        if (ecP.length) { pend = pend.filter(function (it) { return ecP.indexOf(it.x) < 0; }); formato = formato.filter(function (it) { return ecP.indexOf(it.x) < 0; }); }
      }
      pend = pend.filter(function (it) { return opc.categorias.indexOf(it.cat) >= 0; });
      formato = formato.filter(function (it) { return opc.categorias.indexOf(it.cat) >= 0; });
      // Decisiones de revisiones anteriores: lo ignorado no se vuelve a comentar; lo aprobado se comenta sin preguntar
      var dec = leerDec(), nIg = 0;
      var porDecision = function (it) { it.clave = claveCom(it); if (dec[it.clave] === "ig") { nIg++; return false; } it.aprobado = dec[it.clave] === "ap"; return true; };
      pend = pend.filter(porDecision); formato = formato.filter(porDecision);
      if (nIg) inf["(ignorados en revisiones anteriores)"] = nIg;
      // v3.1: lenguaje incluyente, máximo 3 comentarios por documento (los primeros en el texto)
      var MAX_INC = 3, ordenP = function (it) { return ps.indexOf(it.x) * 100000 + it.off; };
      var inc = pend.concat(formato).filter(function (it) { return it.cat === C.INC; }).sort(function (a, b) { return ordenP(a) - ordenP(b); });
      if (inc.length > MAX_INC) {
        var fuera = inc.slice(MAX_INC);
        pend = pend.filter(function (it) { return fuera.indexOf(it) < 0; }); formato = formato.filter(function (it) { return fuera.indexOf(it) < 0; });
        inf["(lenguaje incluyente: solo los 3 primeros)"] = fuera.length + " sin comentar";
      }
      var colorSub = soporta("WordApiDesktop", "1.3");
      await enLotes(ctx, pend, function (r, it) {
        it.com = r.insertComment(it.texto);
        try { it.com.load("id"); } catch (e) {}
        if (it.mayus && it.cat !== C.ENM) { r.font.underline = "Wave"; if (colorSub) r.font.underlineColor = SUBRAYADO; }   // v3.1: EN Mayúsculas sin subrayado
      }, inf, avance, "Comentando", true);
      var hechosF = formato.length ? await segunFormato(ctx, formato, inf, avance) : [];
      // Lista para el panel de revisión
      opc.salidaComentarios = pend.concat(hechosF).map(function (it) {
        var id = null; try { id = it.com && it.com.id; } catch (e) {}
        if (!id) return null;
        var t = it.x.txt, a = Math.max(0, it.off - 40);
        return { id: id, clave: it.clave, cat: it.cat, aprobado: !!it.aprobado, texto: it.texto.replace(/^[^\]]*\]\s*/, ""),
          antes: t.slice(a, it.off), frag: t.substr(it.off, it.len), despues: t.substr(it.off + it.len, 40) };
      }).filter(Boolean);
    });
  }

  // Ubica cada fragmento, lee su formato y comenta solo si no cumple it.ok(font).
  async function segunFormato(ctx, items, inf, avance) {
    var todos = [];
    for (var i = 0; i < items.length; i += LOTE) {
      avance("Revisando formato " + Math.min(i + LOTE, items.length) + " de " + items.length + "…");
      var grupo = items.slice(i, i + LOTE), locs;
      try { locs = grupo.map(function (it) { return prepararLoc(it.x.p, it.x.txt, it.off, it.len); }); await ctx.sync(); }
      catch (e) { continue; }
      var rs = grupo.map(function (it, j) { var r = resolverLoc(locs[j]); if (r) r.font.load(it.props.join(",")); return r; });
      await ctx.sync();
      var hechos = [];
      grupo.forEach(function (it, j) { if (rs[j] && !it.ok(rs[j].font)) { it.com = rs[j].insertComment(it.texto); try { it.com.load("id"); } catch (e) {} hechos.push(it); } });
      await ctx.sync();
      hechos.forEach(function (it) { sumar(inf, it.cat, 1); });
      todos = todos.concat(hechos);
    }
    return todos;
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
      var mayus = [];
      // La sangría no se modifica: cada párrafo conserva la que ya tiene.
      ps.forEach(function (x) {
        var p = x.p;
        switch (x.tipo) {
          case "VACIO": break;
          case "TITULO":
            p.font.bold = true;
            if (/^T1/i.test(x.t)) { mayus.push(p); p.font.size = 14; } else p.font.size = 12;
            sumar(inf, "M1 Títulos formateados", 1);
            break;
          case "DE":
            mayus.push(p); p.font.bold = true; p.font.size = 12;
            break;
          case "CUERPO":
            p.font.size = 12;
            p.alignment = "Justified";
            p.lineSpacing = 12;
            p.spaceBefore = 0;
            p.spaceAfter = cfg.ESPACIO_POSTERIOR;
            sumar(inf, "M1 Párrafos de cuerpo formateados", 1);
            break;
          default:
            p.font.size = 12;
        }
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

  // Manual 1: DE en amarillo, títulos en fucsia, fuentes y citas en verde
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
            p.font.bold = true; p.font.highlightColor = COLOR.fucsia;
            sumar(inf, "M1 Títulos (fucsia)", 1); break;
          case "FUENTE": case "REFERENCIA": case "FICHA":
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
  // Tipografía y párrafos que exceden el máximo de renglones (estimado)
  async function verificar() {
    var res = { sinSegoe: 0, largos: [] };
    await Word.run(async function (ctx) {
      var ps = await cargarParrafos(ctx);
      res.sinSegoe = ps.filter(function (x) { return x.t && x.fuente !== "Segoe UI"; }).length;
      var cfg = R.CONFIG;
      ps.forEach(function (x) {
        if (x.tipo !== "CUERPO") return;
        var n = Math.ceil(x.t.length / cfg.CARACTERES_POR_RENGLON);
        if (n > cfg.MAX_RENGLONES) res.largos.push({ inicio: x.t.split(/\s+/).slice(0, 7).join(" "), renglones: n });
      });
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
      else if (tipo === "titulo") { r.font.bold = true; r.font.highlightColor = COLOR.fucsia; }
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


  /* ==========================================================================
   * APA: reemplazar enlaces por referencias
   * ========================================================================== */
  var RE_URL = /(https?:\/\/|www\.)[^\s<>"“”«»]+/g;
  // Verde en cualquier tono (#00FF00, #00B050, #70AD47, #92D050…) o nombre de color con «green»
  function esVerde(c) {
    if (!c) return false;
    c = String(c).toUpperCase();
    if (c.indexOf("GREEN") >= 0) return true;
    var m = /^#?([0-9A-F]{2})([0-9A-F]{2})([0-9A-F]{2})$/.exec(c);
    if (!m) return false;
    var r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
    return g >= 90 && g > r + 30 && g > b + 30;
  }

  // Devuelve todos los enlaces del documento, en orden: [{pi, off, len, url, contexto, clave}]
  async function enlacesEn(ctx, soloVerde) {
    enlacesEn.yaConReferencia = 0;
    var pars = ctx.document.body.paragraphs;
    pars.load("items/text");
    await ctx.sync();
    var cand = [];
    // Filtro (v3.0): un enlace que ya va dentro de una referencia («Apellido, I. (año). Título. … URL»)
    // no se propone; solo se cuentan para el reporte.
    var RE_YA_REF = /\((?:\d{4}[a-z]?(?:,[^)]{0,30})?|s\.\s?f\.|n\.\s?d\.)\)\.\s+\S/;
    pars.items.forEach(function (p, pi) {
      var txt = p.text, vistos = {};
      R.todas(RE_URL, txt).forEach(function (m) {
        var url = m[0].replace(/[.,;:)\]}»”’]+$/, "");
        vistos[url] = (vistos[url] || 0) + 1;
        if (RE_YA_REF.test(txt.slice(0, m.index))) { enlacesEn.yaConReferencia = (enlacesEn.yaConReferencia || 0) + 1; return; }
        var a = Math.max(0, m.index - 60), b = Math.min(txt.length, m.index + url.length + 60);
        cand.push({ p: p, pi: pi, txt: txt, off: m.index, len: url.length, url: url,
          contexto: (a > 0 ? "…" : "") + txt.slice(a, b) + (b < txt.length ? "…" : ""),
          clave: pi + "|" + url + "|" + vistos[url] });
      });
    });
    if (!soloVerde || !cand.length) return cand;
    var verdes = [];
    for (var i = 0; i < cand.length; i += LOTE) {
      var grupo = cand.slice(i, i + LOTE), locs;
      try { locs = grupo.map(function (c) { return prepararLoc(c.p, c.txt, c.off, c.len); }); await ctx.sync(); }
      catch (e) { continue; }
      var rs = grupo.map(function (c, j) { var r = resolverLoc(locs[j]); if (r) r.font.load("highlightColor,color"); return r; });
      await ctx.sync();
      // Verde = texto en color verde o resaltado en verde
      grupo.forEach(function (c, j) { if (rs[j] && (esVerde(rs[j].font.color) || esVerde(rs[j].font.highlightColor))) verdes.push(c); });
    }
    return verdes;
  }

  async function ubicarEnlace(ctx, e) {
    var pars = ctx.document.body.paragraphs;
    pars.load("items/text");
    await ctx.sync();
    var p = pars.items[e.pi];
    if (!p || p.text.substr(e.off, e.len) !== e.url) throw new Error("El enlace ya no está en esa posición. Pulsa «Siguiente enlace».");
    var loc = prepararLoc(p, p.text, e.off, e.len);
    await ctx.sync();
    var r = resolverLoc(loc);
    if (!r) throw new Error("No se pudo ubicar el enlace en el documento.");
    return r;
  }

  // Lista los enlaces y selecciona el primero que no se haya omitido.
  async function siguienteEnlace(soloVerde, omitidos, clavePreferida) {
    return Word.run(async function (ctx) {
      var lst = await enlacesEn(ctx, soloVerde);
      var pend = lst.filter(function (e) { return omitidos.indexOf(e.clave) < 0 && omitidos.indexOf(e.pi + "|" + e.url) < 0; });
      var actual = pend[0] || null;
      if (clavePreferida) actual = lst.filter(function (e) { return e.clave === clavePreferida; })[0] || null;
      if (actual) { var r = await ubicarEnlace(ctx, actual); r.select(); await ctx.sync(); }
      return { total: lst.length, yaConReferencia: enlacesEn.yaConReferencia || 0, pendientes: pend.length, actual: actual ? { pi: actual.pi, off: actual.off, len: actual.len, url: actual.url, contexto: actual.contexto, clave: actual.clave } : null };
    });
  }

  // Reemplaza el enlace por la referencia (HTML con cursivas) y conserva fuente, tamaño y resaltado.
  async function reemplazarEnlace(e, html, texto) {
    await Word.run(async function (ctx) {
      var r = await ubicarEnlace(ctx, e);
      r.font.load("name,size,highlightColor,color");
      await ctx.sync();
      var f = { name: r.font.name, size: r.font.size, hl: r.font.highlightColor, color: r.font.color };
      var nuevo;
      try { nuevo = r.insertHtml(html, "Replace"); await ctx.sync(); }
      catch (err) { nuevo = r.insertText(texto, "Replace"); await ctx.sync(); }
      if (f.name) nuevo.font.name = f.name;
      if (f.size) nuevo.font.size = f.size;
      if (f.color) nuevo.font.color = f.color;
      nuevo.font.highlightColor = f.hl || null;
      nuevo.select("End");
      await ctx.sync();
    });
  }


  /* ==========================================================================
   * ORTOGRAFÍA (diccionario completo)
   * ========================================================================== */
  var RE_PALABRA = /[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+(?:['’][A-Za-z]+)*/g;
  var RE_NO_PALABRA = /(https?:\/\/|www\.)\S+|\S+@\S+\.\S+/g;

  // Palabras desconocidas de un párrafo: [{off, len, palabra}]
  function desconocidasEn(txt, revisor, memo) {
    var zonas = zonasURL(txt);
    var out = [];
    R.todas(RE_PALABRA, txt).forEach(function (m) {
      var w = m[0], i = m.index;
      if (w.length < 3) return;
      if (zonas.some(function (z) { return i >= z[0] && i < z[1]; })) return;
      if (/\d/.test(txt.charAt(i - 1)) || /\d/.test(txt.charAt(i + w.length))) return;   // 5km, H2O
      if (w === w.toUpperCase()) return;                                               // siglas
      if (/[A-ZÁÉÍÓÚÑ]/.test(w.slice(1))) return;                                      // iPhone, McDonald
      var cap = w.charAt(0) !== w.charAt(0).toLowerCase();
      if (cap) {
        var antes = txt.slice(0, i);
        var inicio = /^\s*(?:\d+[.)]\s+|[a-zA-Z][.)]\s+|[•◦▪●\-–—]\s*)?["“«(¿¡]*$/.test(antes) || /[.!?…:]["”»)]?\s+["“«(¿¡]*$/.test(antes);
        if (!inicio) return;                                                           // nombre propio
      }
      var k = w.replace(/’/g, "'");
      if (!(k in memo)) memo[k] = revisor.correcta(k);
      if (!memo[k]) out.push({ off: i, len: w.length, palabra: w });
    });
    return out;
  }

  async function ortografiaEn(ctx, revisor, opc) {
    var ps = await cargarParrafos(ctx), memo = {}, porPalabra = {};
    ps.forEach(function (x) {
      if (NO_REVISAR.indexOf(x.tipo) >= 0 || RE_CREADOR.test(x.t) || x.tipo === "TITULO" && /^T1(\s*[.:]|\s)/i.test(x.t)) return;
      desconocidasEn(x.txt, revisor, memo).forEach(function (d) {
        var k = d.palabra.toLowerCase();
        (porPalabra[k] = porPalabra[k] || { palabra: d.palabra, casos: [] }).casos.push({ x: x, off: d.off, len: d.len });
      });
    });
    return Object.keys(porPalabra).map(function (k) { return porPalabra[k]; });
  }

  // Lista para la pestaña Palabras → Ortografía
  async function palabrasDesconocidas(revisor) {
    return Word.run(async function (ctx) {
      var lst = await ortografiaEn(ctx, revisor, {});
      return lst.sort(function (a, b) { return b.casos.length - a.casos.length || a.palabra.localeCompare(b.palabra); })
        .map(function (g) { return { palabra: g.palabra, n: g.casos.length }; });
    });
  }

  // Cambia todas las apariciones de una palabra (palabra completa, mismas mayúsculas)
  async function cambiarPalabra(palabra, nueva) {
    return Word.run(async function (ctx) {
      var col = ctx.document.body.search(clave(palabra), { matchCase: false, matchWholeWord: true });
      col.load("text");
      await ctx.sync();
      var n = 0;
      col.items.forEach(function (it) {
        if (it.text.toLowerCase() !== palabra.toLowerCase()) return;
        it.insertText(R.adaptar(it.text, nueva), "Replace"); n++;
      });
      await ctx.sync();
      return n;
    });
  }

  async function irAPalabra(palabra, indice) {
    return Word.run(async function (ctx) {
      var col = ctx.document.body.search(clave(palabra), { matchCase: false, matchWholeWord: true });
      col.load("text");
      await ctx.sync();
      var lst = col.items.filter(function (it) { return it.text.toLowerCase() === palabra.toLowerCase(); });
      if (!lst.length) return 0;
      lst[indice % lst.length].select();
      await ctx.sync();
      return lst.length;
    });
  }

  // Documento de referencias (v3.1): junta las referencias del manuscrito con su formato (cursivas)
  async function datosReferencias(nombreArchivo) {
    return Word.run(async function (ctx) {
      var ps = await cargarParrafos(ctx);
      var r = R.recolectarReferencias(ps, nombreArchivo);
      var D = global.DidactecaReferencias;
      var htmls = r.entradas.map(function (e) { return ps[e.i].p.getHtml(); });
      var conHtml = true;
      try { await ctx.sync(); } catch (e) { conHtml = false; }
      r.entradas.forEach(function (e, k) {
        var tr = conHtml ? D.tramosDeHtml(htmls[k].value) : [];
        if (!tr.length) tr = [{ t: ps[e.i].txt, i: false }];
        if (e.quitar) tr = D.recortarInicio(tr, /^\s*Fuentes?\s*[:.]\s*/i);
        if (e.numero) tr = D.recortarInicio(tr, /^\s*(Figura|Tabla)?\s*\d+\.\d+\.?\s+/i);
        e.tramos = tr;
        e.texto = tr.map(function (x) { return x.t; }).join("");
      });
      return { agrupacion: r.agrupacion, apartados: R.ordenarApartados(r.entradas), omitidas: r.omitidas, total: r.entradas.length };
    });
  }

  /* Corrector de numeración (v3.1): plan de cambios y aplicación uno por uno o todos */
  async function planNumeracion(nombreArchivo) {
    return Word.run(async function (ctx) { return R.planNumeracion(await cargarParrafos(ctx), nombreArchivo); });
  }
  // Posición actual del número viejo en el párrafo (la más cercana a la original, como número completo)
  function ubicarNumero(x, c, usados) {
    var re = new RegExp("(^|[^\\d.#])(" + c.de.replace(/[.#]/g, "\\$&") + ")(?![\\d#]|\\.\\d)", "g"), mejor = -1, m;
    while ((m = re.exec(x.txt))) {
      var o = m.index + m[1].length;
      if (usados.indexOf(c.i + ":" + o) >= 0) continue;
      if (mejor < 0 || Math.abs(o - c.off) < Math.abs(mejor - c.off)) mejor = o;
    }
    return mejor;
  }
  async function itemsNumeracion(ctx, cambios) {
    var ps = await cargarParrafos(ctx), items = [], usados = [];
    cambios.forEach(function (c) {
      var x = ps[c.i]; if (!x) return;
      var o = ubicarNumero(x, c, usados); if (o < 0) return;
      usados.push(c.i + ":" + o);
      items.push({ x: x, off: o, len: c.de.length, nuevo: c.a, cat: "Numeración corregida" });
    });
    return items;
  }
  async function aplicarNumeracion(cambios) {
    return Word.run(async function (ctx) {
      var items = await itemsNumeracion(ctx, cambios), inf = {};
      await enLotesPorParrafo(ctx, items, function (r, it) { r.insertText(it.nuevo, "Replace"); }, inf, null, "");
      return inf["Numeración corregida"] || 0;
    });
  }
  async function irANumeracion(c) {
    return Word.run(async function (ctx) {
      var items = await itemsNumeracion(ctx, [c]), inf = {};
      if (items.length) await enLotes(ctx, items, function (r) { r.select(); }, inf, null, "", true);
      return items.length;
    });
  }

  /* Fracciones apiladas (v3.1): se insertan como ecuación de Word */
  function xmlEsc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;" }[c]; }); }
  function ooxmlFraccion(num, den) {
    var r = function (t) { return '<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>' + xmlEsc(t) + "</m:t></m:r>"; };
    var doc = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p>' +
      "<m:oMath><m:f><m:num>" + r(num) + "</m:num><m:den>" + r(den) + "</m:den></m:f></m:oMath></w:p></w:body></w:document>";
    return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' +
      '</pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>' +
      doc + "</pkg:xmlData></pkg:part></pkg:package>";
  }
  // Panel de revisión: convierte el fragmento del comentario en fracción apilada y quita el comentario.
  async function fraccionEnComentario(id, num, den) {
    return Word.run(async function (ctx) {
      var c = await buscarComentario(ctx, id); if (!c) return false;
      var r = c.getRange(); var ox = r.getOoxml(); await ctx.sync();
      if (/<m:oMath/.test(ox.value)) return false;
      c.delete();
      r.insertOoxml(ooxmlFraccion(num, den), "Replace");
      await ctx.sync();
      return true;
    });
  }

  global.DidactecaMotor = {
    fraccionEnComentario: fraccionEnComentario,
    planNumeracion: planNumeracion, aplicarNumeracion: aplicarNumeracion, irANumeracion: irANumeracion,
    datosReferencias: datosReferencias,
    soporta: soporta, corregir: corregir, comentar: comentar, borrarComentarios: borrarComentarios,
    irAComentario: irAComentario, quitarComentario: quitarComentario, decidir: decidir, contarDecisiones: contarDecisiones, olvidarDecisiones: olvidarDecisiones,
    contarComentarios: function () { return Word.run(async function (ctx) { return (await contarDidacteca(ctx)).length; }); },
    formato: formato, colores: colores, verificar: verificar, seleccion: seleccion, insertar: insertar,
    siguienteEnlace: siguienteEnlace, reemplazarEnlace: reemplazarEnlace,
    palabrasDesconocidas: palabrasDesconocidas, cambiarPalabra: cambiarPalabra, irAPalabra: irAPalabra,
    clave: clave
  };
})(typeof window !== "undefined" ? window : globalThis);
