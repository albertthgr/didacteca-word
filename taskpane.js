/* Didacteca · Interfaz del panel */
(function () {
  "use strict";

  var R = window.DidactecaReglas, M = window.DidactecaMotor;
  var MAX_CASOS = 200;
  var K_PERSONAL = "didacteca.lista.personal";
  var K_BASE = "didacteca.lista.baseEquipo";
  var K_EXACTAS = "didacteca.exactas";
  var K_INGLES = "didacteca.ingles";
  var LISTA_RESPALDO = "# Lista mínima (no se pudo cargar lista.txt)\n? julio: joule\n? julios: joules\n";

  var grupos = [];
  var resultados = [];
  var textoEquipo = null;
  var hay14 = true;

  var $ = function (id) { return document.getElementById(id); };

  /* ---------- utilidades ---------- */
  function guardarLS(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }
  function leerLS(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
  function borrarLS(k) { try { localStorage.removeItem(k); } catch (e) {} }

  function esc(s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function aviso(id, txt, error) {
    $(id).innerHTML = txt ? '<div class="aviso' + (error ? " error" : "") + '">' + txt + "</div>" : "";
  }
  function mensaje(txt, error) { aviso("mensaje", txt, error); }

  var ocupadoN = 0;
  function ocupado(si) {
    ocupadoN += si ? 1 : -1;
    var b = ocupadoN > 0;
    Array.prototype.forEach.call(document.querySelectorAll("main button"), function (x) { x.disabled = b || x.dataset.fijo === "1"; });
  }
  function textoError(e) { return esc(e && e.message ? e.message : e); }

  // Botón que pide un segundo clic (Word no permite ventanas de confirmación).
  function conConfirmacion(boton, textoConfirmar, accion) {
    if (boton.dataset.armado === "1") { boton.dataset.armado = ""; boton.textContent = boton.dataset.original; boton.classList.remove("confirmar"); accion(); return; }
    boton.dataset.original = boton.textContent;
    boton.dataset.armado = "1";
    boton.textContent = textoConfirmar;
    boton.classList.add("confirmar");
    setTimeout(function () {
      if (boton.dataset.armado !== "1") return;
      boton.dataset.armado = "";
      boton.textContent = boton.dataset.original;
      boton.classList.remove("confirmar");
    }, 4000);
  }

  /* ==========================================================================
   * PESTAÑA REVISAR
   * ========================================================================== */
  // Se revisan siempre todas las categorías (generales y de Exactas).
  function categoriasElegidas() { return R.CATEGORIAS.concat(R.CATEGORIAS_EX, R.CATEGORIAS_EN); }

  function tabla(inf) {
    var claves = Object.keys(inf);
    var normales = claves.filter(function (k) { return k.charAt(0) !== "("; });
    var notas = claves.filter(function (k) { return k.charAt(0) === "("; });
    if (!normales.length) return '<p class="nota" style="margin:0">No se encontraron casos.</p>';
    var tot = 0;
    var filas = normales.sort().map(function (k) { tot += inf[k]; return "<tr><td>" + esc(k) + '</td><td class="n">' + inf[k] + "</td></tr>"; }).join("");
    var html = "<table>" + filas + '<tr><td><strong>Total</strong></td><td class="n">' + tot + "</td></tr></table>";
    if (notas.length) {
      html += '<p class="nota" style="margin:6px 0 0">' + notas.map(function (k) {
        if (k === "(no ubicados)") return inf[k] + " caso(s) no se pudieron ubicar en el documento (campos, revisiones o texto oculto).";
        if (k === "(comentarios previos borrados)") return "Se borraron " + inf[k] + " comentario(s) previos de Didacteca.";
        return esc(k.replace(/[()]/g, ""));
      }).join("<br>") + "</p>";
    }
    return html;
  }

  function bloqueNumeracion(r, problemas) {
    var nombres = { figura: "Figuras", tabla: "Tablas", ejemplo: "Ejemplos" };
    var h = "<table>";
    ["figura", "tabla", "ejemplo"].forEach(function (k) {
      var l = r[k], txt = l.length ? (l.length > 12 ? l.slice(0, 12).join(", ") + "… (" + l.length + ")" : l.join(", ")) : "—";
      h += "<tr><td>" + nombres[k] + '</td><td class="n" style="font-weight:400;white-space:normal;text-align:right">' + esc(txt) + "</td></tr>";
    });
    h += "</table>";
    h += '<p class="nota" style="margin:6px 0 0">' + (problemas
      ? '<span class="mal">' + problemas + " problema(s) de numeración</span>, marcados con comentarios «Numeración» en el documento."
      : '<span class="ok">Numeración correcta.</span>') + "</p>";
    return h;
  }

  function bloqueVerificacion(v) {
    var c = R.CONFIG, h = "<table>";
    h += "<tr><td>Tipografía</td><td class=\"n " + (v.sinSegoe ? "mal\">" + v.sinSegoe + " párr. sin Segoe UI" : "ok\">Segoe UI") + "</td></tr>";
    h += "<tr><td>Párrafos de más de " + c.MAX_RENGLONES + " renglones</td><td class=\"n " + (v.largos.length ? "mal\">" + v.largos.length : "ok\">Ninguno") + "</td></tr>";
    h += "</table>";
    var notas = [];
    if (v.largos.length) {
      notas.push(v.largos.slice(0, 8).map(function (l) { return "• «" + esc(l.inicio) + "…» (≈" + l.renglones + ")"; }).join("<br>") +
        (v.largos.length > 8 ? "<br>… y " + (v.largos.length - 8) + " más." : ""));
      notas.push("Renglones estimados a " + c.CARACTERES_POR_RENGLON + " caracteres por renglón.");
    }
    if (v.sinSegoe) notas.push("Usa «Aplicar formato de plantilla» en la pestaña Formato.");
    if (notas.length) h += '<p class="nota" style="margin:6px 0 0">' + notas.join("<br>") + "</p>";
    return h;
  }

  async function revisar() {
    var hacerCorr = $("op-corr").checked, hacerCom = $("op-com").checked && hay14, hacerVer = $("op-ver").checked;
    if (!hacerCorr && !hacerCom && !hacerVer) { $("reporte").innerHTML = '<div class="aviso error">Marca al menos una opción.</div>'; return; }
    var avance = function (t) { $("avance").textContent = t; };
    var html = "";
    $("reporte").innerHTML = "";
    ocupado(true);
    try {
      if (hacerCorr) {
        var infC = {};
        await M.corregir(grupos, { controlCambios: $("op-cc").checked && hay14, ingles: $("op-ingles").checked }, infC, avance);
        html += '<div class="bloque"><h3>Correcciones automáticas</h3>' + tabla(infC) + "</div>";
        $("reporte").innerHTML = html;
      }
      if (hacerCom) {
        var infM = {};
        var opcM = { categorias: categoriasElegidas(), borrarPrevios: $("op-borrar").checked, exactas: $("op-exactas").checked && !$("op-ingles").checked, numeracion: $("op-num").checked, ingles: $("op-ingles").checked };
        await M.comentar(opcM, infM, avance);
        html += '<div class="bloque"><h3>Comentarios para revisión</h3>' + tabla(infM) + "</div>";
        if (opcM.salidaNumeracion) html += '<div class="bloque"><h3>Numeración</h3>' + bloqueNumeracion(opcM.salidaNumeracion, infM["Numeración"] || 0) + "</div>";
        $("reporte").innerHTML = html;
      }
      if (hacerVer) {
        avance("Verificando el documento…");
        var v = await M.verificar();
        html += '<div class="bloque"><h3>Verificación</h3>' + bloqueVerificacion(v) + "</div>";
        $("reporte").innerHTML = html;
      }
      avance("Revisión terminada.");
    } catch (e) {
      console.error(e);
      avance("");
      $("reporte").innerHTML = html + '<div class="aviso error">Ocurrió un error: ' + textoError(e) + "</div>";
    } finally { ocupado(false); }
  }

  async function quitarComentarios() {
    ocupado(true);
    try {
      var n = await M.borrarComentarios();
      $("avance").textContent = n + " comentario(s) de Didacteca eliminado(s).";
    } catch (e) { $("avance").textContent = "Error: " + (e.message || e); }
    finally { ocupado(false); }
  }

  /* ==========================================================================
   * PESTAÑA FORMATO
   * ========================================================================== */
  async function ejecutarFormato(conPlantilla) {
    var avance = function (t) { aviso("msg-formato", esc(t)); };
    var inf = {};
    ocupado(true);
    try {
      if (conPlantilla) await M.formato(inf, avance);
      await M.colores(inf, avance);
      $("msg-formato").innerHTML = '<div class="bloque" style="margin-top:10px"><h3>' + (conPlantilla ? "Formato aplicado" : "Colores aplicados") + "</h3>" + tabla(inf) + "</div>";
    } catch (e) { console.error(e); aviso("msg-formato", "Ocurrió un error: " + textoError(e), true); }
    finally { ocupado(false); }
  }

  /* ==========================================================================
   * PESTAÑA LISTA
   * ========================================================================== */
  // La lista efectiva = lista del equipo (hoja de Google o lista.txt) + palabras agregadas en esta computadora
  // que todavía no aparecen en la del equipo (pendientes de aprobación).
  var K_LOCALES = "didacteca.lista.locales";
  var K_CACHE_HOJA = "didacteca.lista.cacheHoja";
  var K_NOMBRE = "didacteca.nombre";
  var origenEquipo = "";
  function hojaURL() { return (window.DIDACTECA_CONFIG && window.DIDACTECA_CONFIG.hojaURL) || ""; }

  function claveVar(v) { return String(v).trim().replace(/^!/, "").toLowerCase(); }

  function aplicarLista() {
    var eq = R.parseLista(textoEquipo || LISTA_RESPALDO).grupos;
    var enEquipo = {};
    eq.forEach(function (g) { g.origen = "equipo"; g.variantes.forEach(function (v) { enEquipo[claveVar(v)] = true; }); });
    // Las locales que ya aprobó la coordinación se quitan solas de la lista local
    var loc = R.parseLista(leerLS(K_LOCALES) || "").grupos;
    var vigentes = loc.filter(function (g) { return !g.variantes.every(function (v) { return enEquipo[claveVar(v)]; }); });
    if (vigentes.length !== loc.length) guardarLS(K_LOCALES, textoDeGrupos(vigentes));
    vigentes.forEach(function (g) { g.origen = "local"; g.seccion = CAT_LOCAL; });
    grupos = eq.concat(vigentes);
    $("editor").value = leerLS(K_LOCALES) || "";
    var manuales = grupos.filter(function (g) { return g.manual; }).length;
    var est = eq.length + " del equipo (" + origenEquipo + ")" + (vigentes.length ? " · " + vigentes.length + " agregada(s) aquí, en revisión" : "") +
      " · " + (grupos.length - manuales) + " con corrección automática.";
    $("estado-lista").innerHTML = est;
    pintarLista();
  }

  function textoDeGrupos(gs) {
    return gs.map(function (g) {
      return (g.manual ? "? " : "") + g.preferida + ": " + g.variantes.map(function (v) { return (g.soloMin[v] ? "!" : "") + v; }).join(", ");
    }).join("\n") + (gs.length ? "\n" : "");
  }

  var catFiltro = null, catNueva = null;
  var CAT_LOCAL = "Agregadas en esta computadora (en revisión)";

  function categorias() {
    var orden = [], n = {};
    grupos.forEach(function (g) { var c = g.seccion || "Sin categoría"; if (!(c in n)) { n[c] = 0; orden.push(c); } n[c]++; });
    return orden.map(function (c) { return { nombre: c, n: n[c] }; });
  }

  function pintarChips() {
    var cats = categorias();
    if (catFiltro && !cats.some(function (c) { return c.nombre === catFiltro; })) catFiltro = null;
    var h = '<button class="chip-cat' + (catFiltro ? "" : " activo") + '" data-cat="">Todas<span class="n">' + grupos.length + "</span></button>";
    cats.forEach(function (c) {
      h += '<button class="chip-cat' + (catFiltro === c.nombre ? " activo" : "") + '" data-cat="' + esc(c.nombre) + '">' +
        esc(c.nombre.replace(/\s*\(.*?\)\s*$/, "")) + '<span class="n">' + c.n + "</span></button>";
    });
    $("chips-cat-filtro").innerHTML = h;
    var deEquipo = cats.filter(function (c) { return c.nombre !== CAT_LOCAL && !/^LISTA DE VARIANTES|^Formato|^Singular|^La línea/i.test(c.nombre); });
    if (catNueva && !deEquipo.some(function (c) { return c.nombre === catNueva; }) && catNueva !== "Otras") catNueva = null;
    var f = deEquipo.map(function (c) {
      return '<button class="chip-cat' + (catNueva === c.nombre ? " activo" : "") + '" data-cat="' + esc(c.nombre) + '">' + esc(c.nombre.replace(/\s*\(.*?\)\s*$/, "")) + "</button>";
    }).join("") + '<button class="chip-cat' + (catNueva === "Otras" ? " activo" : "") + '" data-cat="Otras">Otras</button>';
    $("chips-cat-form").innerHTML = f;
  }

  function pintarLista() {
    pintarChips();
    var filtro = R.normaliza($("filtro-lista").value || "");
    var html = "", seccion = null, n = 0;
    grupos.forEach(function (g, gi) {
      var todo = [g.preferida].concat(g.variantes).join(" ");
      if (filtro && R.normaliza(todo).indexOf(filtro) < 0) return;
      if (catFiltro && (g.seccion || "Sin categoría") !== catFiltro) return;
      n++;
      if (g.seccion !== seccion) { seccion = g.seccion; html += '<div class="seccion-lista">' + esc(seccion || "Sin categoría") + "</div>"; }
      html += '<div class="grupo"><div class="txt"><strong>' + esc(g.preferida) + "</strong> ← " +
        esc(g.variantes.map(function (v) { return v + (g.soloMin[v] ? " (minúscula)" : ""); }).join(", ")) + "</div>" +
        '<span class="etq">' + (g.origen === "local" ? "en revisión" : (g.manual ? "manual" : "automática")) + "</span>" +
        (g.origen === "local" ? '<button class="quitar" data-gi="' + gi + '" title="Quitar de esta computadora">×</button>' : "") + "</div>";
    });
    $("lista-grupos").innerHTML = html || '<p class="nota" style="margin:6px 0">No hay coincidencias.</p>';
    $("n-lista").textContent = "(" + (filtro || catFiltro ? n + " de " : "") + grupos.length + ")";
  }

  function guardarLocales(txt, aviso_) {
    guardarLS(K_LOCALES, txt);
    aplicarLista();
    if (aviso_) aviso("aviso-lista", aviso_);
    resultados = []; pintar();
  }

  async function enviarAHoja(pref, vars, automatica) {
    var url = hojaURL();
    if (!url) return { ok: false, sinHoja: true };
    try {
      var r = await fetch(url, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ preferida: pref, variantes: vars.join(", "), automatica: automatica ? "Sí" : "No", agrego: leerLS(K_NOMBRE) || "",
          categoria: catNueva && catNueva !== "Otras" ? catNueva : "Agregadas en el panel" }) });
      return await r.json();
    } catch (e) { return { ok: false, red: true }; }
  }

  async function agregarPalabra() {
    var nombre = $("nombre-editor").value.trim();
    if (hojaURL() && !nombre) { aviso("msg-agregar", "Escribe tu nombre para que la coordinación sepa quién propone la palabra.", true); $("nombre-editor").focus(); return; }
    guardarLS(K_NOMBRE, nombre);
    var pref = $("nueva-pref").value.trim().replace(/[:,#?!]/g, "");
    var vars = $("nueva-var").value.split(",").map(function (v) { return v.trim().replace(/[:#?!]/g, ""); })
      .filter(function (v) { return v && v.toLowerCase() !== pref.toLowerCase(); });
    if (!pref || !vars.length) { aviso("msg-agregar", "Escribe la forma correcta y al menos una variante distinta.", true); return; }
    var repetidas = vars.filter(function (v) {
      return grupos.some(function (g) { return g.variantes.some(function (x) { return claveVar(x) === claveVar(v); }); });
    });
    if (repetidas.length) { aviso("msg-agregar", "Ya está en la lista: " + esc(repetidas.join(", ")) + ".", true); return; }
    var auto = $("nueva-auto").checked;
    ocupado(true);
    aviso("msg-agregar", "Enviando…");
    var r = await enviarAHoja(pref, vars, auto);
    ocupado(false);
    if (!r.ok && r.error) { aviso("msg-agregar", esc(r.error), true); return; }
    var linea = (auto ? "" : "? ") + pref + ": " + vars.join(", ");
    guardarLocales((leerLS(K_LOCALES) || "").replace(/\s*$/, "\n") + linea + "\n");
    $("nueva-pref").value = ""; $("nueva-var").value = "";
    var desc = "<strong>" + esc(pref) + "</strong> ← " + esc(vars.join(", "));
    if (r.ok) aviso("msg-agregar", "Enviada a la coordinación: " + desc + ". Ya se aplica en tu computadora; para el resto del equipo, cuando se apruebe en la hoja.");
    else if (r.sinHoja) aviso("msg-agregar", "Agregada en esta computadora: " + desc + ".");
    else aviso("msg-agregar", "No se pudo enviar a la hoja (sin conexión). Se guardó solo en esta computadora: " + desc + ".", true);
    $("nueva-pref").focus();
  }

  function quitarGrupo(gi) {
    var g = grupos[gi]; if (!g || g.origen !== "local") return;
    var resto = R.parseLista(leerLS(K_LOCALES) || "").grupos.filter(function (x) {
      return !(x.preferida === g.preferida && x.variantes.join(",") === g.variantes.join(","));
    });
    guardarLocales(textoDeGrupos(resto), "Se quitó «" + esc(g.preferida) + "» de esta computadora." +
      (hojaURL() ? " Si ya se envió a la hoja, la coordinación puede marcarla como «Rechazada»." : ""));
  }

  // Convierte las filas aprobadas de la hoja al formato de lista
  function textoDeHoja(filas) {
    var out = [], sec = null;
    filas.filter(function (f) { return String(f.estado).trim().toLowerCase() === "aprobada"; }).forEach(function (f) {
      var cat = String(f.categoria || "Sin categoría").trim();
      if (cat !== sec) { sec = cat; out.push("", "# " + cat); }
      var auto = !/^no$/i.test(String(f.automatica).trim());
      out.push((auto ? "" : "? ") + String(f.preferida).trim().replace(/:/g, "") + ": " + String(f.variantes).trim());
    });
    return out.join("\n") + "\n";
  }

  async function cargarEquipo() {
    var url = hojaURL();
    if (url) {
      try {
        var r = await fetch(url + (url.indexOf("?") < 0 ? "?" : "&") + "t=" + Date.now());
        var j = await r.json();
        if (j && j.ok && j.filas) {
          textoEquipo = textoDeHoja(j.filas); origenEquipo = "hoja de Google";
          guardarLS(K_CACHE_HOJA, textoEquipo);
          return textoEquipo;
        }
      } catch (e) { /* se usa la copia guardada o lista.txt */ }
      var cache = leerLS(K_CACHE_HOJA);
      if (cache) { textoEquipo = cache; origenEquipo = "copia guardada de la hoja"; return cache; }
    }
    try {
      var rt = await fetch("lista.txt", { cache: "no-store" });
      if (!rt.ok) throw new Error(rt.status);
      textoEquipo = await rt.text(); origenEquipo = "lista.txt";
      return textoEquipo;
    } catch (e) { textoEquipo = null; origenEquipo = "lista mínima"; return null; }
  }

  async function iniciarLista() {
    $("nombre-editor").value = leerLS(K_NOMBRE) || "";
    $("fila-nombre").classList.toggle("oculto", !hojaURL());
    var equipo = await cargarEquipo();
    // Versiones anteriores guardaban una lista personal completa: se conservan solo las palabras que no están en la del equipo
    var personal = leerLS(K_PERSONAL);
    if (personal && equipo) {
      var enEq = {};
      R.parseLista(equipo).grupos.forEach(function (g) { g.variantes.forEach(function (v) { enEq[claveVar(v)] = true; }); });
      var propias = R.parseLista(personal).grupos.filter(function (g) { return !g.variantes.every(function (v) { return enEq[claveVar(v)]; }); });
      if (propias.length) guardarLS(K_LOCALES, (leerLS(K_LOCALES) || "") + textoDeGrupos(propias));
      borrarLS(K_PERSONAL); borrarLS(K_BASE);
    }
    aplicarLista();
    if (!equipo) aviso("aviso-lista", "No se pudo cargar la lista del equipo; se usa una lista mínima.", true);
  }

  function guardarLista() { guardarLocales($("editor").value, "Se guardaron las palabras de esta computadora."); }

  async function restaurarLista() {
    await cargarEquipo();
    borrarLS(K_LOCALES);
    aplicarLista();
    aviso("aviso-lista", "Se recargó la lista del equipo y se quitaron las palabras agregadas en esta computadora.");
    resultados = []; pintar();
  }

  async function actualizarLista() {
    ocupado(true);
    await cargarEquipo();
    ocupado(false);
    aplicarLista();
    aviso("aviso-lista", "Lista actualizada desde " + origenEquipo + ".");
    resultados = []; pintar();
  }

  /* ==========================================================================
   * PESTAÑA VARIANTES
   * ========================================================================== */
  function opcBusqueda(g, f) { return { matchCase: !!(g.soloMin && g.soloMin[f]), matchWholeWord: true }; }
  function ambito(ctx) { return $("solo-seleccion").checked ? ctx.document.getSelection() : ctx.document.body; }
  function buscarEn(amb, g, f) { var r = amb.search(M.clave(f), opcBusqueda(g, f)); r.load("text"); return r; }

  function contar(gs) {
    return Word.run(async function (ctx) {
      var amb = ambito(ctx), pend = [];
      gs.forEach(function (g, gi) {
        [g.preferida].concat(g.variantes).forEach(function (f) { pend.push({ gi: gi, f: f, r: buscarEn(amb, g, f) }); });
      });
      await ctx.sync();
      var res = gs.map(function (g) { return { g: g, conteos: {}, totalVar: 0, abierto: false, casos: null, omit: {} }; });
      pend.forEach(function (p) {
        var n = p.r.items.length;
        res[p.gi].conteos[p.f] = n;
        if (p.f !== res[p.gi].g.preferida) res[p.gi].totalVar += n;
      });
      return res;
    });
  }

  async function buscar() {
    if (!grupos.length) { mensaje("La lista está vacía. Agrega grupos en la pestaña Lista.", true); return; }
    var filtro = $("palabra").value.trim(), gs = grupos;
    if (filtro) {
      var n = R.normaliza(filtro);
      gs = grupos.filter(function (g) {
        return [g.preferida].concat(g.variantes).some(function (f) { return R.normaliza(f) === n; });
      });
      if (!gs.length) {
        mensaje("«" + esc(filtro) + "» no está en la lista. Agrégala en la pestaña Lista, por ejemplo: <code>" + esc(filtro) + ": variante</code>", true);
        resultados = []; pintar(); return;
      }
    }
    mensaje(""); ocupado(true);
    try {
      resultados = await contar(gs);
      resultados.sort(function (a, b) { return b.totalVar - a.totalVar; });
      pintar();
    } catch (e) { console.error(e); mensaje("Ocurrió un error: " + textoError(e), true); }
    finally { ocupado(false); }
  }

  function cargarCasos(res) {
    var g = res.g;
    return Word.run(async function (ctx) {
      var amb = ambito(ctx);
      var lst = g.variantes.map(function (f) { return { f: f, r: buscarEn(amb, g, f) }; });
      await ctx.sync();
      var casos = [];
      lst.forEach(function (x) { x.r.items.forEach(function (it, i) { casos.push({ f: x.f, i: i, texto: it.text, antes: "", despues: "", clave: x.f + "|#" + i }); }); });
      res.casos = casos;
      res.recortado = casos.length > MAX_CASOS;
      var conCtx = [];
      lst.forEach(function (x) {
        x.r.items.forEach(function (it, i) {
          if (conCtx.length >= MAX_CASOS) return;
          var p = it.paragraphs.getFirst();
          var a = p.getRange("Start").expandTo(it.getRange("Start"));
          var d = it.getRange("End").expandTo(p.getRange("End"));
          a.load("text"); d.load("text");
          conCtx.push({ f: x.f, i: i, a: a, d: d });
        });
      });
      try { await ctx.sync(); } catch (e) { return; }
      conCtx.forEach(function (c) {
        var caso = casos.filter(function (k) { return k.f === c.f && k.i === c.i; })[0];
        if (!caso) return;
        var a = c.a.text.replace(/\s+/g, " "), d = c.d.text.replace(/\s+/g, " ").trim();
        caso.antes = a.length > 50 ? "…" + a.slice(-50) : a;
        caso.despues = d ? " " + (d.length > 50 ? d.slice(0, 50) + "…" : d) : "";
        if (/^[,.;:)»”]/.test(c.d.text)) caso.despues = caso.despues.replace(/^ /, "");
        caso.clave = c.f + "|" + caso.antes + "|" + caso.despues;
      });
    });
  }

  async function refrescar(res) {
    var r = await contar([res.g]);
    res.conteos = r[0].conteos;
    res.totalVar = r[0].totalVar;
    if (res.abierto && res.totalVar) await cargarCasos(res); else res.casos = null;
  }

  function conItem(g, f, i, fn) {
    return Word.run(async function (ctx) {
      var r = buscarEn(ambito(ctx), g, f);
      await ctx.sync();
      var it = r.items[i];
      if (!it) throw new Error("La palabra ya no está en esa posición. Vuelve a buscar.");
      fn(it);
      await ctx.sync();
    });
  }

  function sobreVariantes(lista, fn) {
    return Word.run(async function (ctx) {
      var amb = ambito(ctx), cols = [];
      lista.forEach(function (res) { res.g.variantes.forEach(function (f) { cols.push({ res: res, r: buscarEn(amb, res.g, f) }); }); });
      await ctx.sync();
      cols.forEach(function (c) { c.r.items.forEach(function (it) { fn(it, c.res); }); });
      await ctx.sync();
    });
  }

  async function cambiarSinOmitidos(res) {
    await cargarCasos(res);
    var porCambiar = res.casos.filter(function (c) { return !res.omit[c.clave]; });
    await Word.run(async function (ctx) {
      var amb = ambito(ctx), cols = {};
      res.g.variantes.forEach(function (f) { cols[f] = buscarEn(amb, res.g, f); });
      await ctx.sync();
      porCambiar.forEach(function (c) {
        var it = cols[c.f].items[c.i];
        if (it) it.insertText(R.adaptar(it.text, res.g.preferida), "Replace");
      });
      await ctx.sync();
    });
  }

  async function accion(promesa, ok) {
    ocupado(true);
    try { await promesa(); if (ok) mensaje(ok); pintar(); }
    catch (e) { console.error(e); mensaje("Ocurrió un error: " + textoError(e), true); }
    finally { ocupado(false); }
  }

  function pintar() {
    var cont = $("resultados");
    if (!resultados.length) {
      cont.innerHTML = ""; $("resumen").innerHTML = ""; $("herramientas").classList.add("oculto");
      return;
    }
    var conVar = resultados.filter(function (r) { return r.totalVar > 0; });
    var visibles = $("palabra").value.trim() !== "" ? resultados : conVar;
    var totalCasos = conVar.reduce(function (s, r) { return s + r.totalVar; }, 0);

    $("resumen").innerHTML = conVar.length
      ? "<strong>" + conVar.length + "</strong> de " + resultados.length + " grupos con variantes por corregir (" + totalCasos + " casos)."
      : "<strong>Sin variantes.</strong> Se revisaron " + resultados.length + " grupos.";
    $("herramientas").classList.toggle("oculto", !conVar.length);

    if (!visibles.length) { cont.innerHTML = '<div class="vacio">Todo coincide con la lista ✓</div>'; return; }

    cont.innerHTML = "";
    visibles.forEach(function (res) {
      var g = res.g, card = document.createElement("div");
      card.className = "tarjeta" + (res.totalVar ? " alerta" : "");
      var chips = '<span class="chip pref">' + esc(g.preferida) + " ×" + (res.conteos[g.preferida] || 0) + "</span>";
      g.variantes.forEach(function (f) {
        var n = res.conteos[f] || 0;
        chips += '<span class="chip' + (n ? " mal" : "") + '">' + esc(f) + " ×" + n + "</span>";
      });
      var html = '<div class="pref">' + esc(g.preferida) + "<small>forma preferida" + (g.manual ? " · revisión manual" : "") + "</small></div>" +
        '<div class="chips">' + chips + "</div>";
      if (res.totalVar) {
        html += '<div class="fila">' +
          '<button class="btn chico" data-a="ver">' + (res.abierto ? "Ocultar casos" : "Ver casos (" + (res.totalVar - Object.keys(res.omit).length) + ")") + "</button>" +
          '<button class="btn chico" data-a="resaltar">Resaltar</button>' +
          '<button class="btn chico peligro" data-a="todo">Cambiar todo a «' + esc(g.preferida) + "»</button></div>";
      }
      card.innerHTML = html;

      if (res.abierto && res.casos) {
        var casos = document.createElement("div");
        casos.className = "casos";
        var nOmit = 0;
        res.casos.slice(0, MAX_CASOS).forEach(function (c) {
          if (res.omit[c.clave]) { nOmit++; return; }
          var fila = document.createElement("div");
          fila.className = "caso";
          fila.title = "Clic para ir a esta palabra en el documento";
          fila.innerHTML = '<div class="txt">' + esc(c.antes) + "<mark>" + esc(c.texto) + "</mark>" + esc(c.despues) + "</div>" +
            '<div style="display:flex;flex-direction:column;gap:4px">' +
            '<button class="btn chico" data-c="cambiar">→ ' + esc(R.adaptar(c.texto, g.preferida)) + "</button>" +
            '<button class="btn chico" data-c="omitir">Omitir</button></div>';
          fila.querySelector('[data-c="omitir"]').addEventListener("click", function (ev) {
            ev.stopPropagation();
            res.omit[c.clave] = true;
            pintar();
          });
          fila.addEventListener("click", function () {
            conItem(g, c.f, c.i, function (it) { it.select(); }).catch(function (e) { mensaje(textoError(e), true); });
          });
          fila.querySelector('[data-c="cambiar"]').addEventListener("click", function (ev) {
            ev.stopPropagation();
            fila.classList.add("hecho");
            accion(async function () {
              await conItem(g, c.f, c.i, function (it) { it.insertText(R.adaptar(it.text, g.preferida), "Replace"); });
              await refrescar(res);
            });
          });
          casos.appendChild(fila);
        });
        if (nOmit) {
          var mo = document.createElement("div");
          mo.className = "nota";
          mo.innerHTML = nOmit + " caso(s) omitido(s); «Cambiar todo» no los toca. <a href=\"#\" data-c=\"mostrar\">Mostrar de nuevo</a>";
          mo.querySelector("a").addEventListener("click", function (ev) { ev.preventDefault(); ev.stopPropagation(); res.omit = {}; pintar(); });
          casos.appendChild(mo);
        }
        if (res.recortado) {
          var m = document.createElement("div");
          m.className = "nota"; m.textContent = "Se muestran los primeros " + MAX_CASOS + " casos.";
          casos.appendChild(m);
        }
        card.appendChild(casos);
      }

      card.addEventListener("click", function (ev) {
        var b = ev.target.closest("button[data-a]");
        if (!b) return;
        var a = b.dataset.a;
        if (a === "ver") {
          if (res.abierto) { res.abierto = false; pintar(); return; }
          res.abierto = true;
          accion(function () { return cargarCasos(res); });
        } else if (a === "resaltar") {
          accion(function () { return sobreVariantes([res], function (it) { it.font.highlightColor = "Yellow"; }); }, "Variantes resaltadas en amarillo.");
        } else if (a === "todo") {
          var omitidos = Object.keys(res.omit).length;
          conConfirmacion(b, "¿Cambiar " + (res.totalVar - omitidos) + " casos? Clic para confirmar", function () {
            accion(async function () {
              if (omitidos) await cambiarSinOmitidos(res);
              else await sobreVariantes([res], function (it) { it.insertText(R.adaptar(it.text, res.g.preferida), "Replace"); });
              await refrescar(res);
            }, "Listo: se unificó a «" + esc(res.g.preferida) + "»" + (omitidos ? " (se respetaron " + omitidos + " omitido(s))" : "") + ".");
          });
        }
      });
      cont.appendChild(card);
    });
  }


  /* ==========================================================================
   * PESTAÑA APA
   * ========================================================================== */
  var apa = { actual: null, omitidos: [], hechos: [], reemplazados: 0, historial: [] };

  // Deja solo texto y cursivas (y negritas) del contenido pegado o generado
  function limpiarReferencia(nodo) {
    function rec(n) {
      if (n.nodeType === 3) return esc(n.nodeValue.replace(/\s+/g, " "));
      if (n.nodeType !== 1) return "";
      var dentro = Array.prototype.map.call(n.childNodes, rec).join("");
      var tag = n.nodeName.toLowerCase(), st = n.getAttribute("style") || "";
      var cursiva = tag === "i" || tag === "em" || /font-style:\s*italic/i.test(st);
      var negrita = tag === "b" || tag === "strong" || /font-weight:\s*(bold|[6-9]00)/i.test(st);
      if (cursiva) dentro = "<i>" + dentro + "</i>";
      if (negrita) dentro = "<b>" + dentro + "</b>";
      if (/^(p|div|br|li)$/.test(tag)) dentro += " ";
      return dentro;
    }
    var html = Array.prototype.map.call(nodo.childNodes, rec).join("").replace(/\s+/g, " ").trim();
    return { html: html, texto: (nodo.innerText || nodo.textContent || "").replace(/\s+/g, " ").trim() };
  }

  function pintarAPA(res) {
    apa.actual = res.actual;
    var tipo = $("apa-verde").checked ? "en verde" : "en el documento";
    var est = res.pendientes + " por revisar de " + res.total + " enlace(s) " + tipo + " · " + apa.reemplazados + " reemplazado(s) · " + apa.omitidos.length + " omitido(s)";
    $("apa-estado").innerHTML = est;
    $("apa-actual").classList.toggle("oculto", !res.actual);
    if (!res.actual) {
      aviso("apa-msg", res.total ? "No quedan enlaces por revisar (los omitidos se pueden retomar con «Volver a empezar»)." : "No se encontraron enlaces " + tipo + ".");
      $("apa-siguiente").textContent = "Buscar enlaces";
      return;
    }
    aviso("apa-msg", "");
    if (apa.historial[apa.historial.length - 1] !== res.actual.clave) apa.historial.push(res.actual.clave);
    $("apa-anterior").dataset.fijo = apa.historial.length < 2 ? "1" : "";
    $("apa-anterior").disabled = apa.historial.length < 2;
    $("apa-siguiente").textContent = "Siguiente enlace";
    $("apa-url").textContent = res.actual.url;
    $("apa-contexto").textContent = res.actual.contexto;
    $("apa-ref").innerHTML = "";
  }

  async function apaSiguiente() {
    ocupado(true);
    try { pintarAPA(await M.siguienteEnlace($("apa-verde").checked, apa.omitidos.concat(apa.hechos))); }
    catch (e) { console.error(e); aviso("apa-msg", "Ocurrió un error: " + textoError(e), true); }
    finally { ocupado(false); }
  }

  async function apaReemplazar() {
    if (!apa.actual) return;
    var ref = limpiarReferencia($("apa-ref"));
    if (!ref.texto) { aviso("apa-msg", "Pega la referencia en APA antes de reemplazar.", true); return; }
    ocupado(true);
    try {
      await M.reemplazarEnlace(apa.actual, ref.html, ref.texto);
      apa.reemplazados++;
      // Los enlaces que trae la propia referencia ya no se vuelven a proponer
      var pi = apa.actual.pi;
      (ref.texto.match(/(https?:\/\/|www\.)[^\s<>"“”«»]+/g) || []).forEach(function (u) {
        apa.hechos.push(pi + "|" + u.replace(/[.,;:)\]}»”’]+$/, ""));
      });
      pintarAPA(await M.siguienteEnlace($("apa-verde").checked, apa.omitidos.concat(apa.hechos)));
      if (apa.actual) aviso("apa-msg", "Enlace reemplazado. Sigue el próximo.");
    } catch (e) { console.error(e); aviso("apa-msg", "Ocurrió un error: " + textoError(e), true); }
    finally { ocupado(false); }
  }

  async function apaGenerar() {
    if (!apa.actual) return;
    var b = $("apa-generar");
    b.disabled = true; b.textContent = "Generando…";
    try {
      var r = await window.DidactecaAPA.generar(apa.actual.url, $("op-ingles").checked ? "en" : "es");
      $("apa-ref").innerHTML = r.html;
      aviso("apa-msg", r.aviso ? esc(r.aviso) : "Referencia generada. Revísala y pulsa «Reemplazar».", !!r.aviso);
    } catch (e) { console.error(e); aviso("apa-msg", "No se pudo generar la referencia: " + textoError(e), true); }
    finally { b.disabled = false; b.textContent = "Generar referencia"; }
  }

  async function apaAnterior() {
    if (apa.historial.length < 2) return;
    apa.historial.pop();
    var previa = apa.historial[apa.historial.length - 1];
    apa.omitidos = apa.omitidos.filter(function (k) { return k !== previa; });
    ocupado(true);
    try {
      var res = await M.siguienteEnlace($("apa-verde").checked, apa.omitidos.concat(apa.hechos), previa);
      if (!res.actual) { apa.historial.pop(); res = await M.siguienteEnlace($("apa-verde").checked, apa.omitidos.concat(apa.hechos)); aviso("apa-msg", "El enlace anterior ya no está (quizá ya se reemplazó)."); }
      pintarAPA(res);
    } catch (e) { console.error(e); aviso("apa-msg", "Ocurrió un error: " + textoError(e), true); }
    finally { ocupado(false); }
  }

  function iniciarAPA() {
    $("apa-siguiente").addEventListener("click", apaSiguiente);
    $("apa-reemplazar").addEventListener("click", apaReemplazar);
    $("apa-generar").addEventListener("click", apaGenerar);
    $("apa-anterior").addEventListener("click", apaAnterior);
    $("apa-omitir").addEventListener("click", function () {
      if (apa.actual) apa.omitidos.push(apa.actual.clave);
      apaSiguiente();
    });
    $("apa-reiniciar").addEventListener("click", function () { apa.omitidos = []; apa.reemplazados = 0; apa.historial = []; apaSiguiente(); });
    $("apa-verde").addEventListener("change", function () { apa.omitidos = []; apa.historial = []; });
  }


  /* ==========================================================================
   * INICIO
   * ========================================================================== */
  function cambiarPestana(cual) {
    Array.prototype.forEach.call(document.querySelectorAll("nav button"), function (b) { b.classList.toggle("activo", b.dataset.tab === cual); });
    ["revisar", "variantes", "lista", "formato", "apa"].forEach(function (t) { $("panel-" + t).classList.toggle("oculto", t !== cual); });
  }

  function revisarVersion() {
    if (!window.Office || !Office.context || !Office.context.requirements) return;
    if (!M.soporta("WordApi", "1.3")) {
      aviso("aviso-version", "Esta versión de Word no es compatible con el panel. Se necesita Microsoft 365 o Word 2021 o posterior.", true);
      return;
    }
    if (!M.soporta("WordApi", "1.4")) {
      hay14 = false;
      $("op-com").checked = false; $("op-com").disabled = true;
      $("op-cc").checked = false; $("op-cc").disabled = true;
      $("op-borrar").disabled = true; $("btn-quitar-com").disabled = true; $("btn-quitar-com").dataset.fijo = "1";
      aviso("aviso-version", "Esta versión de Word no permite que los complementos agreguen comentarios ni activen el control de cambios. Las demás funciones sí están disponibles.", true);
    }
  }

  function aplicarModoIngles() {
    var on = $("op-ingles").checked;
    document.body.classList.toggle("modo-ingles", on);
    $("estado-ingles").textContent = on ? "Activado" : "Desactivado";
    $("subtitulo").textContent = on ? "Coordinación de Edición · Modo inglés" : "Coordinación de Edición";
  }

  function iniciarExactas() {
    var guardado = leerLS(K_EXACTAS), nombre = "";
    try { nombre = decodeURIComponent(((Office.context.document && Office.context.document.url) || "").split(/[\\/]/).pop()); } catch (e) {}
    $("op-exactas").checked = guardado !== null ? guardado === "1" : /matem|exactas/i.test(nombre);
    $("op-exactas").addEventListener("change", function () { guardarLS(K_EXACTAS, this.checked ? "1" : "0"); });
    var gIng = leerLS(K_INGLES);
    $("op-ingles").checked = gIng !== null ? gIng === "1" : /ingl[eé]s|english/i.test(nombre);
    aplicarModoIngles();
    $("op-ingles").addEventListener("change", function () { guardarLS(K_INGLES, this.checked ? "1" : "0"); aplicarModoIngles(); });
  }

  function iniciar() {
    Array.prototype.forEach.call(document.querySelectorAll("nav button"), function (b) {
      b.addEventListener("click", function () { cambiarPestana(b.dataset.tab); });
    });
    $("op-corr").addEventListener("change", function () { $("op-cc").disabled = !this.checked || !hay14; });
    $("op-com").addEventListener("change", function () { $("op-borrar").disabled = !this.checked; });
    $("btn-revisar").addEventListener("click", revisar);
    $("btn-quitar-com").addEventListener("click", function () {
      conConfirmacion(this, "¿Borrar los comentarios de Didacteca? Clic para confirmar", quitarComentarios);
    });

    $("btn-formato").addEventListener("click", function () {
      conConfirmacion(this, "Se cambiará el formato de todo el documento. Clic para confirmar", function () { ejecutarFormato(true); });
    });
    $("btn-colores").addEventListener("click", function () { ejecutarFormato(false); });
    Array.prototype.forEach.call(document.querySelectorAll("[data-sel]"), function (b) {
      b.addEventListener("click", function () { M.seleccion(b.dataset.sel).catch(function (e) { aviso("msg-formato", textoError(e), true); }); });
    });
    Array.prototype.forEach.call(document.querySelectorAll("[data-ins]"), function (b) {
      b.addEventListener("click", function () { M.insertar(b.dataset.ins).catch(function (e) { aviso("msg-formato", textoError(e), true); }); });
    });

    $("btn-buscar").addEventListener("click", buscar);
    $("palabra").addEventListener("keydown", function (e) { if (e.key === "Enter") buscar(); });
    $("btn-resaltar-todo").addEventListener("click", function () {
      accion(function () { return sobreVariantes(resultados.filter(function (r) { return r.totalVar > 0; }), function (it) { it.font.highlightColor = "Yellow"; }); }, "Variantes resaltadas en amarillo.");
    });
    $("btn-quitar-resaltado").addEventListener("click", function () {
      accion(function () { return sobreVariantes(resultados, function (it) { it.font.highlightColor = null; }); }, "Se quitó el resaltado de las variantes.");
    });

    $("btn-guardar").addEventListener("click", guardarLista);
    $("btn-actualizar-lista").addEventListener("click", actualizarLista);
    $("btn-agregar").addEventListener("click", agregarPalabra);
    $("nueva-var").addEventListener("keydown", function (e) { if (e.key === "Enter") agregarPalabra(); });
    $("nueva-pref").addEventListener("keydown", function (e) { if (e.key === "Enter") $("nueva-var").focus(); });
    $("filtro-lista").addEventListener("input", pintarLista);
    $("chips-cat-filtro").addEventListener("click", function (e) {
      var b = e.target.closest(".chip-cat"); if (!b) return;
      catFiltro = b.dataset.cat || null; pintarLista();
    });
    $("chips-cat-form").addEventListener("click", function (e) {
      var b = e.target.closest(".chip-cat"); if (!b) return;
      catNueva = catNueva === b.dataset.cat ? null : b.dataset.cat; pintarChips();
    });
    $("lista-grupos").addEventListener("click", function (e) {
      var b = e.target.closest("button.quitar"); if (!b) return;
      conConfirmacion(b, "¿Quitar?", function () { quitarGrupo(+b.dataset.gi); });
    });
    $("btn-restaurar").addEventListener("click", function () {
      conConfirmacion(this, "¿Quitar tus palabras de esta computadora? Clic para confirmar", restaurarLista);
    });

    revisarVersion();
    iniciarAPA();
    iniciarExactas();
    iniciarLista();
  }

  if (window.Office && Office.onReady) {
    Office.onReady(function (info) {
      if (info.host && info.host !== Office.HostType.Word) aviso("aviso-version", "Este complemento funciona solo en Word.", true);
      iniciar();
    });
  } else {
    document.addEventListener("DOMContentLoaded", iniciar);
  }
})();
