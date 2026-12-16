/* Didacteca · Interfaz del panel */
(function () {
  "use strict";

  var R = window.DidactecaReglas, M = window.DidactecaMotor;
  var MAX_CASOS = 200;
  var K_PERSONAL = "didacteca.lista.personal";
  var K_BASE = "didacteca.lista.baseEquipo";
  var K_EXACTAS = "didacteca.exactas";
  var K_INGLES = "didacteca.ingles";
  var LISTA_RESPALDO = "# Unidades de medida (ciencias)\njulio: !joule\njulios: !joules\n";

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
  // Dependencias visibles (v3.0): las opciones hijas se deshabilitan y se ven en gris si su opción madre está desmarcada
  function dependencias() {
    function fija(id, activa) {
      var c = $(id); if (!c) return;
      c.disabled = !activa;
      var l = c.closest("label"); if (l) l.classList.toggle("deshabilitada", !activa);
    }
    fija("op-cc", $("op-corr").checked && hay14);
    var com = $("op-com").checked && hay14;
    fija("op-com", hay14);
    fija("op-borrar", com);
    fija("op-num", hay14);
    var num = $("op-num").checked && hay14;
    ["op-num-fig", "op-num-tab", "op-num-ej"].forEach(function (id) { fija(id, num); });
    fija("btn-num-plan", num);
  }

  // Estados del botón «Revisar documento»: normal, procesando, deshabilitado y finalizado
  function estadoBotonRevisar(estado) {
    var b = $("btn-revisar"); if (!b) return;
    var t = b.querySelector(".txt");
    b.classList.remove("procesando", "listo");
    clearTimeout(estadoBotonRevisar.t);
    if (estado === "procesando") { b.classList.add("procesando"); t.textContent = "Revisando…"; }
    else if (estado === "listo") {
      b.classList.add("listo"); t.textContent = "Revisión terminada ✓";
      estadoBotonRevisar.t = setTimeout(function () { estadoBotonRevisar("normal"); }, 2500);
    } else t.textContent = "Revisar documento";
  }

  function ocupado(si) {
    ocupadoN += si ? 1 : -1;
    var b = ocupadoN > 0;
    Array.prototype.forEach.call(document.querySelectorAll("main button"), function (x) { x.disabled = b || x.dataset.fijo === "1"; });
  }
  // v3.1: con GeneralException, Word dice además en qué operación falló (debugInfo.errorLocation)
  function textoError(e) {
    var t = e && e.message ? e.message : String(e);
    var loc = e && e.debugInfo && e.debugInfo.errorLocation;
    return esc(t + (loc ? " (" + loc + ")" : ""));
  }

  // Botón que pide un segundo clic (Word no permite ventanas de confirmación).
  // Cambia el texto de un botón sin borrar su ícono (v3.0)
  function textoBoton(b, t) { var sp = b.querySelector("span"); if (sp && b.querySelector("svg")) sp.textContent = t; else b.textContent = t; }

  function conConfirmacion(boton, textoConfirmar, accion) {
    if (boton.dataset.armado === "1") { boton.dataset.armado = ""; boton.innerHTML = boton.dataset.original; boton.classList.remove("confirmar"); accion(); return; }
    boton.dataset.original = boton.innerHTML;
    boton.dataset.armado = "1";
    textoBoton(boton, textoConfirmar);
    boton.classList.add("confirmar");
    setTimeout(function () {
      if (boton.dataset.armado !== "1") return;
      boton.dataset.armado = "";
      boton.innerHTML = boton.dataset.original;
      boton.classList.remove("confirmar");
    }, 4000);
  }

  /* ==========================================================================
   * PESTAÑA REVISAR
   * ========================================================================== */
  // Se revisan siempre todas las categorías (generales y de Exactas).
  // Numeración por tipo (v3.1): figuras, tablas y, en modo ciencias, ejemplos
  function tiposNumeracion() {
    var t = [];
    if (!$("op-num").checked) return t;
    if ($("op-num-fig").checked) t.push("figura");
    if ($("op-num-tab").checked) t.push("tabla");
    if ($("op-num-ej").checked && document.body.classList.contains("modo-ciencias")) t.push("ejemplo");
    return t;
  }
  // «Comentarios sobre manual» da todas las categorías; la numeración se suma si hay algún tipo marcado
  function categoriasElegidas() {
    var cats = $("op-com").checked ? R.CATEGORIAS.concat(R.CATEGORIAS_EX, R.CATEGORIAS_EN) : [];
    cats = cats.filter(function (c) { return c !== R.C.NUM; });
    if (tiposNumeracion().length) cats.push(R.C.NUM);
    return cats;
  }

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

  // Sello de verificación con los colores de la marca (v3.1)
  var SELLO = '<svg class="sello-ok" viewBox="0 0 48 48" aria-label="Sin errores"><path d="M24.00 6.50 Q30.41 0.06 32.75 8.84 Q41.52 6.48 39.16 15.25 Q47.94 17.59 41.50 24.00 Q47.94 30.41 39.16 32.75 Q41.52 41.52 32.75 39.16 Q30.41 47.94 24.00 41.50 Q17.59 47.94 15.25 39.16 Q6.48 41.52 8.84 32.75 Q0.06 30.41 6.50 24.00 Q0.06 17.59 8.84 15.25 Q6.48 6.48 15.25 8.84 Q17.59 0.06 24.00 6.50 Z" style="fill:var(--marca-verde)"/><path d="M15.5 24.5l6 6 11-12" fill="none" style="stroke:var(--marca-azul)" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  function bloqueNumeracionOk() { return '<div class="bloque bloque-ok"><h3>Numeración ' + SELLO + "</h3></div>"; }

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

  // Formato (v3.0): acciones que se ejecutan con un clic
  async function aplicarColores() {
    var avance = function (t) { $("avance").textContent = t; };
    ocupado(true);
    try {
      var inf = {};
      await M.colores(inf, avance);
      avance("");
      $("reporte").innerHTML = '<div class="bloque"><h3>Colores aplicados</h3>' + tabla(inf) + "</div>";
    } catch (e) { console.error(e); avance(""); $("reporte").innerHTML = '<div class="aviso error">Ocurrió un error: ' + textoError(e) + "</div>"; }
    finally { ocupado(false); }
  }

  async function verificarDocumento() {
    var avance = function (t) { $("avance").textContent = t; };
    ocupado(true);
    try {
      avance("Verificando el documento…");
      var v = await M.verificar();
      avance("");
      $("reporte").innerHTML = '<div class="bloque"><h3>Verificación</h3>' + bloqueVerificacion(v) + "</div>";
    } catch (e) { console.error(e); avance(""); $("reporte").innerHTML = '<div class="aviso error">Ocurrió un error: ' + textoError(e) + "</div>"; }
    finally { ocupado(false); }
  }

  async function revisar() {
    var hacerCorr = $("op-corr").checked, hacerCom = ($("op-com").checked || tiposNumeracion().length > 0) && hay14;
    if (!hacerCorr && !hacerCom) { $("reporte").innerHTML = '<div class="aviso error">Marca al menos una opción.</div>'; return; }
    var paso = "";
    var avance = function (t) { if (t) paso = t; $("avance").textContent = t; };
    var html = "";
    $("reporte").innerHTML = "";
    ocupado(true);
    estadoBotonRevisar("procesando");
    var terminoBien = false;
    try {
      if (hacerCorr) {
        var infC = {};
        await M.corregir(gruposVisibles(), { controlCambios: $("op-cc").checked && hay14, ingles: $("op-ingles").checked, exactas: $("op-exactas").checked && !$("op-ingles").checked }, infC, avance);
        html += '<div class="bloque"><h3>Correcciones automáticas</h3>' + tabla(infC) + "</div>";
        $("reporte").innerHTML = html;
      }
      if (hacerCom) {
        var infM = {};
        var opcM = { categorias: categoriasElegidas(), borrarPrevios: $("op-com").checked && $("op-borrar").checked, exactas: $("op-exactas").checked && !$("op-ingles").checked, numeracion: tiposNumeracion().length ? tiposNumeracion() : false, ingles: $("op-ingles").checked };
        // La ortografía se revisa en Palabras → Ortografía (v3.1)
        await M.comentar(opcM, infM, avance);
        html += '<div class="bloque"><h3>Comentarios para revisión</h3>' + tabla(infM) + "</div>";
        // Sin errores de numeración, el bloque se reduce al título y el sello (v3.1)
        if (opcM.salidaNumeracion) html += (infM["Numeración"] || 0) ? '<div class="bloque"><h3>Numeración</h3>' + bloqueNumeracion(opcM.salidaNumeracion, infM["Numeración"]) + "</div>" : bloqueNumeracionOk();
        $("reporte").innerHTML = html;
        iniciarPanelRev(opcM.salidaComentarios || []);
      }
      avance("Revisión terminada.");
      terminoBien = true;
    } catch (e) {
      console.error(e);
      avance("");
      $("reporte").innerHTML = html + '<div class="aviso error">Ocurrió un error: ' + textoError(e) + (paso ? "<br><small>Paso: " + esc(paso) + "</small>" : "") + "</div>";
    } finally { ocupado(false); estadoBotonRevisar(terminoBien ? "listo" : "normal"); }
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
   * PESTAÑA LISTA
   * ========================================================================== */
  // La lista efectiva = lista del equipo (lista.txt) + palabras agregadas en esta computadora
  // que todavía no aparecen en la del equipo.
  var K_LOCALES = "didacteca.lista.locales";
  var origenEquipo = "";

  // Grupos «(ciencias)»: solo con el modo ciencias activado y fuera del modo inglés (v3.1)
  function visible(g) { return !g.ciencias || ($("op-exactas").checked && !$("op-ingles").checked); }
  function gruposVisibles() { return grupos.filter(visible); }

  function claveVar(v) { return String(v).trim().replace(/^!/, "").toLowerCase(); }

  function aplicarLista() {
    var eq = R.parseLista(textoEquipo || LISTA_RESPALDO).grupos;
    var enEquipo = {};
    eq.forEach(function (g) { g.origen = "equipo"; g.variantes.forEach(function (v) { enEquipo[claveVar(v)] = true; }); });
    // Las palabras locales que ya se subieron a lista.txt se quitan solas de la lista local
    var loc = R.parseLista(leerLS(K_LOCALES) || "").grupos;
    var vigentes = loc.filter(function (g) { return !g.variantes.every(function (v) { return enEquipo[claveVar(v)]; }); });
    if (vigentes.length !== loc.length) guardarLS(K_LOCALES, textoDeGrupos(vigentes));
    vigentes.forEach(function (g) { g.origen = "local"; if (!g.seccion) g.seccion = CAT_LOCAL; });
    grupos = eq.concat(vigentes);
    $("editor").value = leerLS(K_LOCALES) || "";
    var manuales = grupos.filter(function (g) { return g.manual; }).length;
    var est = eq.length + " del equipo (" + origenEquipo + ")" + (vigentes.length ? " · " + vigentes.length + " agregada(s) en esta computadora" : "") +
      " · " + (grupos.length - manuales) + " con corrección automática.";
    $("estado-lista").innerHTML = est;
    pintarLista();
  }

  function textoDeGrupos(gs) {
    var sec = null, out = [];
    gs.forEach(function (g) {
      if (g.seccion && g.seccion !== sec) { sec = g.seccion; out.push("# " + sec); }
      out.push((g.manual ? "? " : "") + g.preferida + ": " + g.variantes.map(function (v) { return (g.soloMin[v] ? "!" : "") + v; }).join(", "));
    });
    return out.join("\n") + (out.length ? "\n" : "");
  }

  var catFiltro = null, catNueva = null;
  var CAT_LOCAL = "Agregadas en esta computadora";

  function categorias() {
    var orden = [], n = {};
    gruposVisibles().forEach(function (g) { var c = g.seccion || "Sin categoría"; if (!(c in n)) { n[c] = 0; orden.push(c); } n[c]++; });
    return orden.map(function (c) { return { nombre: c, n: n[c] }; });
  }

  function pintarChips() {
    var cats = categorias();
    if (catFiltro && !cats.some(function (c) { return c.nombre === catFiltro; })) catFiltro = null;
    var h = '<button class="chip-cat' + (catFiltro ? "" : " activo") + '" data-cat="">Todas<span class="n">' + gruposVisibles().length + "</span></button>";
    cats.forEach(function (c) {
      h += '<button class="chip-cat' + (catFiltro === c.nombre ? " activo" : "") + '" data-cat="' + esc(c.nombre) + '">' +
        esc(c.nombre.replace(/\s*\(.*?\)\s*$/, "")) + '<span class="n">' + c.n + "</span></button>";
    });
    $("chips-cat-filtro").innerHTML = h;
    var deEquipo = cats.filter(function (c) { return c.nombre !== CAT_LOCAL && !/^LISTA DE VARIANTES|^Formato|^Singular|^La línea/i.test(c.nombre); });
    if (catNueva && !deEquipo.some(function (c) { return c.nombre === catNueva; }) && catNueva !== "Otras") catNueva = null;
    // Desplegable de categoría para agregar una palabra (v3.0; antes eran botones)
    var f = '<option value="">Elige una categoría…</option>' + deEquipo.map(function (c) {
      return '<option value="' + esc(c.nombre) + '"' + (catNueva === c.nombre ? " selected" : "") + ">" + esc(c.nombre.replace(/\s*\(.*?\)\s*$/, "")) + "</option>";
    }).join("") + '<option value="Otras"' + (catNueva === "Otras" ? " selected" : "") + ">Otras</option>";
    $("sel-cat-form").innerHTML = f;
  }

  function pintarLista() {
    pintarChips();
    var filtro = R.normaliza($("filtro-lista").value || "");
    var html = "", seccion = null, n = 0;
    grupos.forEach(function (g, gi) {
      if (!visible(g)) return;
      var todo = [g.preferida].concat(g.variantes).join(" ");
      if (filtro && R.normaliza(todo).indexOf(filtro) < 0) return;
      if (catFiltro && (g.seccion || "Sin categoría") !== catFiltro) return;
      n++;
      if (g.seccion !== seccion) { seccion = g.seccion; html += '<div class="seccion-lista">' + esc(seccion || "Sin categoría") + "</div>"; }
      html += '<div class="grupo"><div class="txt"><strong>' + esc(g.preferida) + "</strong> ← " +
        esc(g.variantes.map(function (v) { return v + (g.soloMin[v] ? " (minúscula)" : ""); }).join(", ")) + "</div>" +
        '<span class="etq">' + (g.origen === "local" ? "solo aquí" : (g.manual ? "manual" : "automática")) + "</span>" +
        (g.origen === "local" ? '<button class="quitar" data-gi="' + gi + '" title="Quitar de esta computadora">×</button>' : "") + "</div>";
    });
    $("lista-grupos").innerHTML = html || '<p class="nota" style="margin:6px 0">No hay coincidencias.</p>';
    $("n-lista").textContent = "(" + (filtro || catFiltro ? n + " de " : "") + gruposVisibles().length + ")";
  }

  function guardarLocales(txt, aviso_) {
    guardarLS(K_LOCALES, txt);
    aplicarLista();
    if (aviso_) aviso("aviso-lista", aviso_);
    resultados = []; pintar();
  }

  function agregarPalabra() {
    var pref = $("nueva-pref").value.trim().replace(/[:,#?!]/g, "");
    var vars = $("nueva-var").value.split(",").map(function (v) { return v.trim().replace(/[:#?!]/g, ""); })
      .filter(function (v) { return v && v.toLowerCase() !== pref.toLowerCase(); });
    if (!pref || !vars.length) { aviso("msg-agregar", "Escribe la forma correcta y al menos una variante distinta.", true); return; }
    var repetidas = vars.filter(function (v) {
      return grupos.some(function (g) { return g.variantes.some(function (x) { return claveVar(x) === claveVar(v); }); });
    });
    if (repetidas.length) { aviso("msg-agregar", "Ya está en la lista: " + esc(repetidas.join(", ")) + ".", true); return; }
    var linea = ($("nueva-auto").checked ? "" : "? ") + pref + ": " + vars.join(", ");
    var cat = catNueva && catNueva !== "Otras" ? catNueva : CAT_LOCAL;
    guardarLocales((leerLS(K_LOCALES) || "").replace(/\s*$/, "\n") + "# " + cat + "\n" + linea + "\n");
    $("nueva-pref").value = ""; $("nueva-var").value = "";
    aviso("msg-agregar", "Agregada en esta computadora: <strong>" + esc(pref) + "</strong> ← " + esc(vars.join(", ")) + ".");
    $("nueva-pref").focus();
  }

  function quitarGrupo(gi) {
    var g = grupos[gi]; if (!g || g.origen !== "local") return;
    var resto = R.parseLista(leerLS(K_LOCALES) || "").grupos.filter(function (x) {
      return !(x.preferida === g.preferida && x.variantes.join(",") === g.variantes.join(","));
    });
    guardarLocales(textoDeGrupos(resto), "Se quitó «" + esc(g.preferida) + "» de esta computadora.");
  }

  async function cargarEquipo() {
    try {
      var rt = await fetch("lista.txt", { cache: "no-store" });
      if (!rt.ok) throw new Error(rt.status);
      textoEquipo = await rt.text(); origenEquipo = "lista.txt";
      return textoEquipo;
    } catch (e) { textoEquipo = null; origenEquipo = "lista mínima"; return null; }
  }

  async function iniciarLista() {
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
    if (!grupos.length) { mensaje("La lista está vacía. Agrega grupos en «Lista de variantes», más abajo.", true); return; }
    var filtro = $("palabra").value.trim(), gs = gruposVisibles();
    if (filtro) {
      var n = R.normaliza(filtro);
      gs = gruposVisibles().filter(function (g) {
        return [g.preferida].concat(g.variantes).some(function (f) { return R.normaliza(f) === n; });
      });
      if (!gs.length) {
        mensaje("«" + esc(filtro) + "» no está en la lista. Agrégala en «Lista de variantes», más abajo, por ejemplo: <code>" + esc(filtro) + ": variante</code>", true);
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
    var est = res.pendientes + " por revisar de " + res.total + " enlace(s) " + tipo + " · " + apa.reemplazados + " reemplazado(s) · " + apa.omitidos.length + " omitido(s)" +
      (res.yaConReferencia ? " · " + res.yaConReferencia + " ya con referencia (no se proponen)" : "");
    $("apa-estado").innerHTML = est;
    $("apa-actual").classList.toggle("oculto", !res.actual);
    if (!res.actual) {
      aviso("apa-msg", res.total ? "No quedan enlaces por revisar (los omitidos se pueden retomar con «Volver a empezar»)." : "No se encontraron enlaces " + tipo + ".");
      textoBoton($("apa-siguiente"), "Buscar enlaces");
      return;
    }
    aviso("apa-msg", "");
    if (apa.historial[apa.historial.length - 1] !== res.actual.clave) apa.historial.push(res.actual.clave);
    $("apa-anterior").dataset.fijo = apa.historial.length < 2 ? "1" : "";
    $("apa-anterior").disabled = apa.historial.length < 2;
    textoBoton($("apa-siguiente"), "Siguiente enlace");
    $("apa-url").textContent = res.actual.url;
    $("apa-contexto").textContent = res.actual.contexto;
    $("apa-ref").innerHTML = "";
    apaFormulario(null);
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
    // Filtro (v3.0): no se reemplaza un enlace por una plantilla sin completar
    if (/\[(Autor|Título|Author|Title|Sitio|Site)\]/.test(ref.texto)) { aviso("apa-msg", "La referencia tiene datos sin completar ([Autor], [Título], [Sitio]). Complétalos o pulsa «Omitir».", true); return; }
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

  // Formulario «Completar datos» (v3.1): aparece con los datos que dio la página y se abre si falta algo
  var CAMPOS_APA = ["autor", "fecha", "titulo", "desc", "sitio"];
  function apaFormulario(campos) {
    apa.campos = campos || null;
    $("apa-form").classList.toggle("oculto", !campos);
    if (!campos) return;
    CAMPOS_APA.forEach(function (k) { $("apa-f-" + k).value = campos[k] || ""; });
    var faltan = !campos.titulo || !campos.fecha || (!campos.autor && !(campos.desc && campos.sitio));
    $("apa-form").open = faltan;
    apaMarcarFaltantes();
  }
  function apaMarcarFaltantes() {
    ["autor", "fecha", "titulo"].forEach(function (k) {
      var v = $("apa-f-" + k).value.trim();
      var falta = !v && !(k === "autor" && $("apa-f-desc").value && $("apa-f-sitio").value.trim());
      $("apa-f-" + k).classList.toggle("falta", falta);
    });
  }
  function apaDesdeFormulario() {
    if (!apa.campos) return;
    var c = { url: apa.campos.url };
    CAMPOS_APA.forEach(function (k) { c[k] = $("apa-f-" + k).value; });
    $("apa-ref").innerHTML = window.DidactecaAPA.armar(c, $("op-ingles").checked ? "en" : "es").html;
    apaMarcarFaltantes();
  }

  async function apaGenerar() {
    if (!apa.actual) return;
    var b = $("apa-generar");
    b.disabled = true; textoBoton(b, "Generando…");
    try {
      var r = await window.DidactecaAPA.generar(apa.actual.url, $("op-ingles").checked ? "en" : "es");
      $("apa-ref").innerHTML = r.html;
      apaFormulario(r.campos);
      aviso("apa-msg", r.aviso ? esc(r.aviso) : "Referencia generada. Revísala y pulsa «Reemplazar».", !!r.aviso);
    } catch (e) { console.error(e); aviso("apa-msg", "No se pudo generar la referencia: " + textoError(e), true); }
    finally { b.disabled = false; textoBoton(b, "Generar referencia"); }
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

  /* Documento de referencias (v3.1) */
  function nombreDocumento() {
    var n = "";
    try { n = decodeURIComponent(((Office.context.document && Office.context.document.url) || "").split(/[\\/]/).pop()); } catch (e) {}
    return n;
  }
  async function generarDocReferencias() {
    ocupado(true);
    var res = $("doc-refs-res");
    res.innerHTML = '<p class="nota">Juntando las referencias…</p>';
    try {
      var archivo = nombreDocumento();
      var d = await M.datosReferencias(archivo);
      if (!d.total) { res.innerHTML = '<p class="nota" style="margin:6px 0 0"><span class="mal">No se encontraron referencias.</span> Se buscan en la sección de referencias y en las líneas «Fuente:» con autor y año o con enlace.</p>'; return; }
      var agr = $("ref-agrupacion").value.trim() || d.agrupacion.texto;
      var D = window.DidactecaReferencias;
      var bytes = D.crearDocx({ titulo: "Referencias", agrupacion: agr, apartados: d.apartados });
      var b64 = D.base64(bytes);
      var nombre = (archivo.replace(/\.docx?$/i, "") || "Documento") + "_Referencias.docx";
      var h = "<table>";
      d.apartados.forEach(function (a) { h += "<tr><td>" + esc(a.titulo.charAt(0) + a.titulo.slice(1).toLowerCase()) + '</td><td class="n">' + a.entradas.length + "</td></tr>"; });
      h += "</table>";
      h += '<p class="nota" style="margin:6px 0 0">Agrupación: <strong>' + esc(agr) + "</strong>" + (d.agrupacion.origen === "archivo" && !$("ref-agrupacion").value.trim() ? " (tomada del nombre del archivo)" : "") + ".";
      if (d.omitidas.elaboracion) h += " Se omitieron " + d.omitidas.elaboracion + " «Elaboración propia».";
      if (d.omitidas.sinDatos) h += " Se omitieron " + d.omitidas.sinDatos + " fuente(s) sin año ni enlace.";
      h += " Revisa la clasificación: el panel la deduce (si lleva volumen o DOI, hemerográfica; si lleva URL, digital; si no, bibliográfica).</p>";
      var url = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
      h += '<p class="nota" style="margin:6px 0 0"><a href="' + url + '" download="' + esc(nombre) + '">Descargar ' + esc(nombre) + "</a></p>";
      var abierto = false;
      if (Office.context.requirements.isSetSupported("WordApi", "1.3")) {
        try { await Word.run(async function (ctx) { ctx.application.createDocument(b64).open(); await ctx.sync(); }); abierto = true; } catch (e) { console.error(e); }
      }
      res.innerHTML = (abierto ? '<p class="nota" style="margin:6px 0"><span class="ok">Se abrió el documento de referencias en una ventana nueva.</span> Guárdalo como «' + esc(nombre) + "».</p>" :
        '<p class="nota" style="margin:6px 0">Esta versión de Word no deja abrir un documento nuevo desde el panel: descárgalo con el enlace.</p>') + h;
    } catch (e) {
      console.error(e);
      res.innerHTML = '<div class="aviso error">No se pudo generar el documento: ' + textoError(e) + "</div>";
    } finally { ocupado(false); }
  }

  /* Panel de revisión de comentarios (v3.1): solo aparece si quedan comentarios por decidir.
   * Aprobar: el comentario se queda y la próxima revisión lo pone sin preguntar.
   * Omitir: se queda y se pasa al siguiente; no se recuerda nada.
   * Ignorar: se borra y no se vuelve a comentar en revisiones siguientes. */
  var rev = { lista: [], i: 0, n: { ap: 0, om: 0, ig: 0 } };
  function iniciarPanelRev(salida) {
    var panel = $("rev-panel");
    rev.lista = salida.filter(function (c) { return !c.aprobado; });
    rev.i = 0; rev.n = { ap: 0, om: 0, ig: 0 };
    if (!rev.lista.length) { panel.classList.add("oculto"); panel.innerHTML = ""; return; }
    pintarRev();
  }
  function pintarRev() {
    var panel = $("rev-panel"); panel.classList.remove("oculto");
    var guard = M.contarDecisiones(), pie = (guard.ap + guard.ig) ? '<p class="nota rev-pie">Guardadas en esta computadora: ' + guard.ap + " aprobada(s), " + guard.ig +
      ' ignorada(s). <button class="enlace" id="rev-olvidar" type="button">Olvidarlas</button></p>' : "";
    if (rev.i >= rev.lista.length) {
      panel.innerHTML = "<h3>Revisión de comentarios</h3><p class=\"nota\" style=\"margin:0\">Listo: " + rev.n.ap + " aprobado(s), " + rev.n.om + " omitido(s), " + rev.n.ig + " ignorado(s)" + (rev.n.fr ? ", " + rev.n.fr + " fracción(es) convertida(s)" : "") + "." +
        '</p><div class="botones" style="margin-top:6px"><button class="btn chico" id="rev-cerrar" type="button">Cerrar</button></div>' + pie;
      $("rev-cerrar").onclick = function () { panel.classList.add("oculto"); };
    } else {
      var c = rev.lista[rev.i];
      // Comentario de fracción con diagonal: convertidor a fracción apilada (✓ convierte, ✗ rechaza y no vuelve a salir)
      var fr = /fracciones van en formato de ecuación/i.test(c.texto) && /^\s*(\d+)\s?\/\s?(\d+)\s*$/.exec(c.frag);
      var conv = fr ? '<div class="frac-form"><div class="frac-apilada"><input type="text" id="frac-num" inputmode="numeric" aria-label="Numerador" value="' + esc(fr[1]) +
        '"><span class="frac-raya"></span><input type="text" id="frac-den" inputmode="numeric" aria-label="Denominador" value="' + esc(fr[2]) + '"></div>' +
        '<button class="btn-icono chico simbolo" id="frac-ok" type="button" title="Convertir en fracción apilada" aria-label="Convertir en fracción apilada"><span style="color:var(--marca-verde)">✓</span></button>' +
        '<button class="btn-icono chico simbolo" id="frac-no" type="button" title="Rechazar: dejar con diagonal y no volver a comentar" aria-label="Rechazar"><span style="color:var(--alerta)">✗</span></button></div>' : "";
      panel.innerHTML = "<h3>Revisión de comentarios</h3><strong>" + (rev.i + 1) + " de " + rev.lista.length + "</strong> · " + esc(c.cat) +
        '<div class="ctx">…' + esc(c.antes) + "<mark>" + esc(c.frag) + "</mark>" + esc(c.despues) + '…</div><p class="rev-txt">' + esc(c.texto) + "</p>" + conv +
        '<div class="botones"><button class="btn chico" id="rev-ir" type="button">Ir</button>' +
        '<button class="btn chico primario" id="rev-aprobar" type="button">Aprobar</button>' +
        '<button class="btn chico" id="rev-omitir" type="button">Omitir</button>' +
        '<button class="btn chico" id="rev-ignorar" type="button">Ignorar</button></div>' + pie;
      M.irAComentario(c.id).catch(function (e) { console.error(e); });
      $("rev-ir").onclick = function () { M.irAComentario(c.id).catch(function (e) { console.error(e); }); };
      $("rev-aprobar").onclick = function () { M.decidir(c.clave, "ap"); rev.n.ap++; rev.i++; pintarRev(); };
      $("rev-omitir").onclick = function () { rev.n.om++; rev.i++; pintarRev(); };
      if (fr) {
        $("frac-ok").onclick = async function () {
          var n = $("frac-num").value.trim(), d = $("frac-den").value.trim(); if (!n || !d) return;
          var ok = false; try { ok = await M.fraccionEnComentario(c.id, n, d); } catch (e) { console.error(e); }
          if (ok) { rev.n.fr = (rev.n.fr || 0) + 1; rev.i++; pintarRev(); }
        };
        $("frac-no").onclick = async function () {
          try { await M.quitarComentario(c.id); } catch (e) { console.error(e); }
          M.decidir(c.clave, "ig"); rev.n.ig++; rev.i++; pintarRev();
        };
      }
      $("rev-ignorar").onclick = async function () {
        try { await M.quitarComentario(c.id); } catch (e) { console.error(e); }
        M.decidir(c.clave, "ig"); rev.n.ig++; rev.i++; pintarRev();
      };
    }
    var o = $("rev-olvidar");
    if (o) o.onclick = function () { M.olvidarDecisiones(); pintarRev(); };
  }

  /* Corrector de numeración paso a paso (v3.1) */
  var numPlan = [], numIdx = 0, numHechos = 0;
  var NUM_T = { figura: "Figura", tabla: "Tabla", ejemplo: "Ejemplo" };
  function pintarNum() {
    var nav = $("num-nav"); nav.classList.remove("oculto");
    if (numIdx >= numPlan.length) {
      if (!numPlan.length && !numHechos) {   // sin errores: solo «Numeración» y el sello
        nav.innerHTML = '<div class="num-ok">Numeración ' + SELLO + "</div>";
        return;
      }
      nav.innerHTML = '<p class="nota" style="margin:0">Listo: ' + numHechos + " cambio(s) aplicado(s)" + (numPlan.length ? ", " + numPlan.length + " omitido(s)" : "") + "." +
        '</p><div class="botones" style="margin-top:6px"><button class="btn chico" id="num-cerrar" type="button">Cerrar</button></div>';
      $("num-cerrar").onclick = function () { nav.classList.add("oculto"); };
      return;
    }
    var c = numPlan[numIdx], i0 = c.ctx.indexOf(c.de, Math.max(0, Math.min(30, c.off)));
    if (i0 < 0) i0 = c.ctx.indexOf(c.de);
    var ctxH = esc(c.ctx.slice(0, i0)) + "<del>" + esc(c.de) + "</del> <ins>" + esc(c.a) + "</ins>" + esc(c.ctx.slice(i0 + c.de.length));
    nav.innerHTML = '<strong>' + (numIdx + 1) + " de " + numPlan.length + "</strong> · " + (c.tipo === "pie" ? "Pie de " + c.k : "Mención en el texto") + " · " + NUM_T[c.k] + " " + esc(c.de) + " → " + esc(c.a) +
      '<div class="ctx">…' + ctxH + '…</div><div class="botones">' +
      '<button class="btn chico" id="num-ir" type="button">Ir</button><button class="btn chico primario" id="num-cambiar" type="button">Cambiar</button>' +
      '<button class="btn chico" id="num-omitir" type="button">Omitir</button><button class="btn chico" id="num-todos" type="button">Cambiar los ' + (numPlan.length - numIdx) + ' restantes</button></div>';
    $("num-ir").onclick = function () { M.irANumeracion(c).catch(function (e) { console.error(e); }); };
    $("num-omitir").onclick = function () { numIdx++; pintarNum(); };
    $("num-cambiar").onclick = async function () {
      try { numHechos += await M.aplicarNumeracion([c]); numPlan.splice(numIdx, 1); } catch (e) { console.error(e); numIdx++; }
      pintarNum();
    };
    $("num-todos").onclick = async function () {
      try { numHechos += await M.aplicarNumeracion(numPlan.slice(numIdx)); numPlan.splice(numIdx); } catch (e) { console.error(e); }
      pintarNum();
    };
  }
  async function planNum() {
    var nav = $("num-nav"); nav.classList.remove("oculto"); nav.innerHTML = '<p class="nota" style="margin:0">Revisando la numeración…</p>';
    try {
      var tiposN = tiposNumeracion();
      if (!tiposN.length) { nav.innerHTML = '<p class="nota" style="margin:0">Marca al menos un tipo (figuras, tablas o ejemplos).</p>'; return; }
      numPlan = (await M.planNumeracion(nombreDocumento())).filter(function (c) { return tiposN.indexOf(c.k) >= 0; }); numIdx = 0; numHechos = 0;
      pintarNum();
    } catch (e) { console.error(e); nav.innerHTML = '<div class="aviso error">No se pudo revisar la numeración: ' + textoError(e) + "</div>"; }
  }

  function iniciarAPA() {
    $("btn-num-plan").addEventListener("click", planNum);
    $("btn-doc-refs").addEventListener("click", generarDocReferencias);
    $("btn-info-cache").addEventListener("click", function () {
      var abrir = $("info-cache").classList.contains("oculto");
      $("info-cache").classList.toggle("oculto", !abrir);
      this.setAttribute("aria-expanded", abrir ? "true" : "false");
    });
    $("apa-siguiente").addEventListener("click", apaSiguiente);
    $("apa-reemplazar").addEventListener("click", apaReemplazar);
    $("apa-generar").addEventListener("click", apaGenerar);
    CAMPOS_APA.forEach(function (k) { $("apa-f-" + k).addEventListener(k === "desc" ? "change" : "input", apaDesdeFormulario); });
    $("apa-anterior").addEventListener("click", apaAnterior);
    $("apa-omitir").addEventListener("click", function () {
      if (apa.actual) apa.omitidos.push(apa.actual.clave);
      apaSiguiente();
    });
    $("apa-reiniciar").addEventListener("click", function () { apa.omitidos = []; apa.reemplazados = 0; apa.historial = []; apaSiguiente(); });
    $("apa-verde").addEventListener("change", function () { apa.omitidos = []; apa.historial = []; });
  }



  /* ==========================================================================
   * ORTOGRAFÍA
   * ========================================================================== */
  var K_ACEPTADAS = "didacteca.aceptadas";
  var aceptadasEquipo = null, orto = { lista: [], ignoradas: {}, indice: {} };

  async function cargarRevisor() {
    var idioma = $("op-ingles").checked ? "en" : "es";
    var rev = await window.DidactecaOrtografia.cargar(idioma);
    if (aceptadasEquipo === null) {
      try { var r = await fetch("aceptadas.txt", { cache: "no-store" }); aceptadasEquipo = r.ok ? await r.text() : ""; }
      catch (e) { aceptadasEquipo = ""; }
    }
    var palabras = (aceptadasEquipo + "\n" + (leerLS(K_ACEPTADAS) || "")).split(/\r?\n/)
      .map(function (l) { return l.trim(); }).filter(function (l) { return l && l.charAt(0) !== "#"; });
    // Las formas preferidas de la lista de variantes también son correctas
    grupos.forEach(function (g) { g.preferida.split(/\s+/).forEach(function (w) { palabras.push(w); }); });
    palabras.forEach(function (w) { rev.agregar(w); rev.agregar(w.toLowerCase()); });
    return rev;
  }

  function aceptarPalabra(w) {
    var act = (leerLS(K_ACEPTADAS) || "").split(/\r?\n/).filter(Boolean);
    if (act.indexOf(w) < 0) act.push(w);
    guardarLS(K_ACEPTADAS, act.join("\n"));
  }

  async function revisarOrtografia() {
    ocupado(true);
    $("orto-estado").textContent = "Cargando el diccionario…";
    try {
      var rev = await cargarRevisor();
      $("orto-estado").textContent = "Revisando el documento…";
      var lst = await M.palabrasDesconocidas(rev);
      orto.lista = lst.map(function (g) { g.sugerencias = rev.sugerir(g.palabra, 4); return g; });
      orto.ignoradas = {}; orto.indice = {};
      pintarOrto();
    } catch (e) { console.error(e); $("orto-estado").innerHTML = '<span class="mal">No se pudo revisar: ' + textoError(e) + "</span>"; }
    finally { ocupado(false); }
  }

  function pintarOrto() {
    var vis = orto.lista.filter(function (g) { return !orto.ignoradas[g.palabra.toLowerCase()]; });
    var total = vis.reduce(function (s, g) { return s + g.n; }, 0);
    $("orto-estado").innerHTML = vis.length ? "<strong>" + vis.length + "</strong> palabra(s) por revisar (" + total + " apariciones)." : "<strong>Sin faltas de ortografía.</strong>";
    var cont = $("orto-lista"); cont.innerHTML = "";
    vis.forEach(function (g) {
      var d = document.createElement("div"); d.className = "orto";
      d.innerHTML = '<div class="pal">' + esc(g.palabra) + "<small>×" + g.n + "</small></div>" +
        '<div class="sugs">' + (g.sugerencias.length ? g.sugerencias.map(function (s, i) {
          return '<button class="btn chico" data-o="cambiar" data-i="' + i + '">→ ' + esc(R.adaptar(g.palabra, s)) + "</button>";
        }).join("") : '<span class="nota" style="margin:0">Sin sugerencias</span>') + "</div>" +
        '<div class="fila"><button class="btn chico" data-o="ir">Ir</button>' +
        '<button class="btn chico" data-o="aceptar">Aceptar palabra</button>' +
        '<button class="btn chico" data-o="ignorar">Omitir</button></div>';
      d.addEventListener("click", function (ev) {
        var b = ev.target.closest("button[data-o]"); if (!b) return;
        var o = b.dataset.o, k = g.palabra.toLowerCase();
        if (o === "ir") {
          orto.indice[k] = (orto.indice[k] || 0);
          M.irAPalabra(g.palabra, orto.indice[k]++).catch(function (e) { $("orto-estado").textContent = textoError(e); });
        } else if (o === "ignorar") { orto.ignoradas[k] = true; pintarOrto(); }
        else if (o === "aceptar") { aceptarPalabra(g.palabra); orto.ignoradas[k] = true; pintarOrto(); }
        else if (o === "cambiar") {
          var nueva = g.sugerencias[+b.dataset.i];
          ocupado(true);
          M.cambiarPalabra(g.palabra, nueva).then(function (n) {
            orto.ignoradas[k] = true; pintarOrto();
            $("orto-estado").innerHTML += "<br>Se cambiaron " + n + " aparición(es) de «" + esc(g.palabra) + "» por «" + esc(nueva) + "».";
          }).catch(function (e) { $("orto-estado").textContent = textoError(e); }).then(function () { ocupado(false); });
        }
      });
      cont.appendChild(d);
    });
  }

  function iniciarOrto() {
    $("seg-variantes").addEventListener("click", function () {
      this.classList.add("activo"); $("seg-orto").classList.remove("activo");
      $("vista-variantes").classList.remove("oculto"); $("vista-orto").classList.add("oculto");
    });
    $("seg-orto").addEventListener("click", function () {
      this.classList.add("activo"); $("seg-variantes").classList.remove("activo");
      $("vista-orto").classList.remove("oculto"); $("vista-variantes").classList.add("oculto");
    });
    $("btn-orto").addEventListener("click", revisarOrtografia);
  }

  /* ==========================================================================
   * INICIO
   * ========================================================================== */
  function cambiarPestana(cual) {
    Array.prototype.forEach.call(document.querySelectorAll("nav button"), function (b) { b.classList.toggle("activo", b.dataset.tab === cual); });
    ["revisar", "variantes", "formato", "apa"].forEach(function (t) { $("panel-" + t).classList.toggle("oculto", t !== cual); });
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
      dependencias();
      aviso("aviso-version", "Esta versión de Word no permite que los complementos agreguen comentarios ni activen el control de cambios. Las demás funciones sí están disponibles.", true);
    }
  }

  function aplicarModoIngles() {
    var on = $("op-ingles").checked;
    document.body.classList.toggle("modo-ingles", on);
    $("estado-ingles").textContent = on ? "Activado" : "Desactivado";
    $("subtitulo").textContent = on ? "Coordinación de Edición · Modo inglés" : ($("op-exactas").checked ? "Coordinación de Edición · Modo ciencias" : "Coordinación de Edición");
    // En modo inglés no se usa la pestaña APA
    if (on && !$("panel-apa").classList.contains("oculto")) cambiarPestana("revisar");
    if (grupos.length) pintarLista();   // los grupos «(ciencias)» se ocultan en modo inglés
    document.body.classList.toggle("modo-ciencias", $("op-exactas").checked && !on);
  }

  // Modo ciencias (v3.1): interruptor para los criterios de Exactas (antes, casilla en Comentarios)
  function aplicarModoCiencias() {
    var on = $("op-exactas").checked;
    document.body.classList.toggle("modo-ciencias", on && !$("op-ingles").checked);
    $("estado-ciencias").textContent = on ? "Activado" : "Desactivado";
    if (!$("op-ingles").checked) $("subtitulo").textContent = on ? "Coordinación de Edición · Modo ciencias" : "Coordinación de Edición";
    if (catFiltro && !gruposVisibles().some(function (g) { return (g.seccion || "Sin categoría") === catFiltro; })) catFiltro = "";
    if (grupos.length) pintarLista();
  }

  function iniciarExactas() {
    var guardado = leerLS(K_EXACTAS), nombre = "";
    try { nombre = decodeURIComponent(((Office.context.document && Office.context.document.url) || "").split(/[\\/]/).pop()); } catch (e) {}
    $("op-exactas").checked = guardado !== null ? guardado === "1" : /matem|exactas|(^|[_\s-])(PM|Mate)[-_\s]|c[aá]lculo|f[ií]sica|qu[ií]mica|CNE[yY]T/i.test(nombre);
    aplicarModoCiencias();
    $("op-exactas").addEventListener("change", function () { guardarLS(K_EXACTAS, this.checked ? "1" : "0"); aplicarModoCiencias(); });
    var gIng = leerLS(K_INGLES);
    $("op-ingles").checked = gIng !== null ? gIng === "1" : /ingl[eé]s|english/i.test(nombre);
    aplicarModoIngles();
    $("op-ingles").addEventListener("change", function () { guardarLS(K_INGLES, this.checked ? "1" : "0"); aplicarModoIngles(); });
  }

  function iniciar() {
    Array.prototype.forEach.call(document.querySelectorAll("nav button"), function (b) {
      b.addEventListener("click", function () { cambiarPestana(b.dataset.tab); });
    });
    $("op-corr").addEventListener("change", dependencias);
    $("op-com").addEventListener("change", dependencias);
    $("op-num").addEventListener("change", dependencias);
    dependencias();
    $("btn-revisar").addEventListener("click", revisar);
    $("btn-quitar-com").addEventListener("click", function () {
      conConfirmacion(this, "¿Borrar los comentarios de Didacteca? Clic para confirmar", quitarComentarios);
    });

    $("btn-colores").addEventListener("click", aplicarColores);
    $("btn-verificar").addEventListener("click", verificarDocumento);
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
    $("sel-cat-form").addEventListener("change", function () { catNueva = this.value || null; });
    $("lista-grupos").addEventListener("click", function (e) {
      var b = e.target.closest("button.quitar"); if (!b) return;
      conConfirmacion(b, "¿Quitar?", function () { quitarGrupo(+b.dataset.gi); });
    });
    $("btn-restaurar").addEventListener("click", function () {
      conConfirmacion(this, "¿Quitar tus palabras de esta computadora? Clic para confirmar", restaurarLista);
    });

    revisarVersion();
    iniciarOrto();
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
