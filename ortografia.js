/* Didacteca · Revisor ortográfico
 * Lee diccionarios en formato Hunspell (.aff + .dic) y comprueba palabras.
 * Diccionarios: LibreOffice es_MX (GPL/LGPL/MPL) y en_US (SCOWL), en /diccionarios.
 * Soporta: sufijos y prefijos, sufijos con continuación (dos niveles),
 * prefijo + sufijo cruzados, REP/MAP/TRY para sugerencias.
 */
(function (global) {
  "use strict";

  function Revisor(aff, dic) {
    this.pal = new Map();      // palabra → banderas (string)
    this.sfx = [];             // reglas de sufijo
    this.pfx = [];             // reglas de prefijo
    this.porFinal = new Map(); // última letra de lo agregado → reglas de sufijo
    this.sfxVacios = [];       // sufijos que no agregan nada
    this.rep = []; this.map = []; this.try = ""; this.iconv = [];
    this.leerAff(aff);
    this.leerDic(dic);
  }

  function regexCond(cond, alFinal) {
    if (!cond || cond === ".") return null;
    try { return new RegExp(alFinal ? cond + "$" : "^" + cond); } catch (e) { return null; }
  }

  Revisor.prototype.leerAff = function (aff) {
    var lineas = aff.split(/\r?\n/), cab = {};
    for (var i = 0; i < lineas.length; i++) {
      var l = lineas[i].replace(/\s+#.*$/, "").trim();
      if (!l || l.charAt(0) === "#") continue;
      var p = l.split(/\s+/);
      var t = p[0];
      if (t === "TRY") this.try = p[1] || "";
      else if (t === "REP" && p.length >= 3) this.rep.push([p[1].replace(/_/g, " "), p[2].replace(/_/g, " ")]);
      else if (t === "MAP" && p.length >= 2 && !/^\d+$/.test(p[1])) this.map.push(p[1]);
      else if (t === "ICONV" && p.length >= 3) this.iconv.push([p[1], p[2]]);
      else if (t === "SFX" || t === "PFX") {
        var flag = p[1];
        if (p.length === 4 && /^[YN]$/.test(p[2])) { cab[t + flag] = p[2] === "Y"; continue; }
        var strip = p[2] === "0" ? "" : p[2];
        var addFull = p[3] || "";
        var cont = "";
        var k = addFull.indexOf("/");
        if (k >= 0) { cont = addFull.slice(k + 1); addFull = addFull.slice(0, k); }
        var add = addFull === "0" ? "" : addFull;
        var regla = { flag: flag, strip: strip, add: add, cont: cont, cross: !!cab[t + flag], cond: regexCond(p[4], t === "SFX") };
        if (t === "SFX") {
          this.sfx.push(regla);
          if (!add) this.sfxVacios.push(regla);
          else {
            var c = add.slice(-1);
            if (!this.porFinal.has(c)) this.porFinal.set(c, []);
            this.porFinal.get(c).push(regla);
          }
        } else this.pfx.push(regla);
      }
    }
  };

  Revisor.prototype.leerDic = function (dic) {
    var lineas = dic.split(/\r?\n/);
    for (var i = 1; i < lineas.length; i++) {
      var l = lineas[i];
      if (!l) continue;
      var k = l.indexOf("/"), pal, fl = "";
      if (k > 0) { pal = l.slice(0, k); fl = l.slice(k + 1).split(/\s/)[0]; }
      else pal = l.split(/\s/)[0];
      if (!pal) continue;
      var prev = this.pal.get(pal);
      this.pal.set(pal, prev ? prev + fl : fl);
    }
  };

  Revisor.prototype.agregar = function (p) { if (p && !this.pal.has(p)) this.pal.set(p, ""); };

  function tiene(flags, f) { return flags !== undefined && flags.indexOf(f) >= 0; }

  // Reglas de sufijo cuyo texto agregado coincide con el final de w
  Revisor.prototype.sufijosDe = function (w) {
    var lst = this.porFinal.get(w.slice(-1)) || [];
    return lst.filter(function (r) { return w.length > r.add.length && w.slice(-r.add.length) === r.add; }).concat(this.sfxVacios);
  };

  function quitarSufijo(w, r) {
    var base = w.slice(0, w.length - r.add.length) + r.strip;
    if (!base || (r.cond && !r.cond.test(base))) return null;
    return base;
  }

  // ¿w = base + sufijo (uno o dos niveles)? exigeFlag: la base además debe tener esa bandera (prefijo cruzado)
  Revisor.prototype.porSufijo = function (w, exigeFlag) {
    var reglas = this.sufijosDe(w);
    for (var i = 0; i < reglas.length; i++) {
      var r = reglas[i];
      if (exigeFlag && !r.cross) continue;
      var base = quitarSufijo(w, r);
      if (!base) continue;
      var fl = this.pal.get(base);
      if (tiene(fl, r.flag) && (!exigeFlag || tiene(fl, exigeFlag))) return true;
      // Dos niveles: base + r1 (con continuación r.flag) + r
      if (!r.add) continue;
      var internas = this.sufijosDe(base);
      for (var j = 0; j < internas.length; j++) {
        var r1 = internas[j];
        if (!r1.add || r1.cont.indexOf(r.flag) < 0) continue;
        var base1 = quitarSufijo(base, r1);
        if (!base1) continue;
        var fl1 = this.pal.get(base1);
        if (tiene(fl1, r1.flag) && (!exigeFlag || tiene(fl1, exigeFlag))) return true;
      }
    }
    return false;
  };

  Revisor.prototype.formaValida = function (w) {
    if (this.pal.has(w)) return true;
    if (this.porSufijo(w)) return true;
    for (var i = 0; i < this.pfx.length; i++) {
      var p = this.pfx[i];
      if (p.add && w.indexOf(p.add) !== 0) continue;
      var resto = p.strip + w.slice(p.add.length);
      if (!resto || (p.cond && !p.cond.test(resto))) continue;
      if (tiene(this.pal.get(resto), p.flag)) return true;
      if (p.cross && this.porSufijo(resto, p.flag)) return true;
    }
    return false;
  };

  Revisor.prototype.correcta = function (w) {
    this.iconv.forEach(function (c) { w = w.split(c[0]).join(c[1]); });
    if (this.formaValida(w)) return true;
    var min = w.toLowerCase();
    var cap = min.charAt(0).toUpperCase() + min.slice(1);
    if (w === cap || w === w.toUpperCase()) {
      if (this.formaValida(min)) return true;
      if (w === w.toUpperCase() && this.formaValida(cap)) return true;
    }
    return false;
  };

  /* ---------- sugerencias ---------- */
  Revisor.prototype.sugerir = function (w, max) {
    max = max || 5;
    palabraActual = w;
    var vistos = {}, out = [], self = this;
    var min = w.toLowerCase(), esCap = w.charAt(0) !== min.charAt(0), esMay = w.length > 1 && w === w.toUpperCase();
    function ajustar(s) { return esMay ? s.toUpperCase() : esCap ? s.charAt(0).toUpperCase() + s.slice(1) : s; }
    function probar(c) {
      if (!c || vistos[c] || c === min) return;
      vistos[c] = true;
      if (self.formaValida(c)) out.push(ajustar(c));
    }
    // 1. Tabla REP (errores típicos)
    this.rep.forEach(function (r) {
      var i = min.indexOf(r[0]);
      while (i >= 0 && out.length < max) { probar(min.slice(0, i) + r[1] + min.slice(i + r[0].length)); i = min.indexOf(r[0], i + 1); }
    });
    // 2. Acentos (MAP): cambiar una vocal por su variante con o sin tilde; quitar todas y poner una
    var grupos = this.map.map(function (g) { return g.toLowerCase(); });
    function variantes(ch) { for (var k = 0; k < grupos.length; k++) if (grupos[k].indexOf(ch) >= 0) return grupos[k].split(""); return null; }
    for (var i = 0; i < min.length; i++) {
      var vs = variantes(min[i]);
      if (vs) vs.forEach(function (v) { probar(min.slice(0, i) + v + min.slice(i + 1)); });
    }
    var sinTildes = min.normalize("NFD").replace(/[́]/g, "").normalize("NFC");
    probar(sinTildes);
    for (var j = 0; j < sinTildes.length; j++) {
      var vj = variantes(sinTildes[j]);
      if (vj) vj.forEach(function (v) { probar(sinTildes.slice(0, j) + v + sinTildes.slice(j + 1)); });
    }
    if (out.length >= max) { palabraActual = w; return ordenar(out).slice(0, max); }
    // 3. Una edición: quitar, intercambiar, cambiar, insertar una letra
    var letras = (this.try || "abcdefghijklmnopqrstuvwxyz").toLowerCase().replace(/(.)(?=.*\1)/g, "");
    for (var a = 0; a < min.length && out.length < max; a++) probar(min.slice(0, a) + min.slice(a + 1));
    for (var b = 0; b < min.length - 1 && out.length < max; b++) probar(min.slice(0, b) + min[b + 1] + min[b] + min.slice(b + 2));
    // intercambio de dos letras separadas por una (desición → decisión)
    for (var b2 = 0; b2 < min.length - 2 && out.length < max; b2++) probar(min.slice(0, b2) + min[b2 + 2] + min[b2 + 1] + min[b2] + min.slice(b2 + 3));
    for (var c = 0; c < min.length && out.length < max; c++)
      for (var d = 0; d < letras.length && out.length < max; d++) probar(min.slice(0, c) + letras[d] + min.slice(c + 1));
    for (var e = 0; e <= min.length && out.length < max; e++)
      for (var f = 0; f < letras.length && out.length < max; f++) probar(min.slice(0, e) + letras[f] + min.slice(e));
    // 4. Palabra pegada: separar en dos
    for (var g = 2; g < min.length - 1 && out.length < max; g++) {
      var x = min.slice(0, g), y = min.slice(g);
      if (self.formaValida(x) && self.formaValida(y) && !vistos[x + " " + y]) { vistos[x + " " + y] = true; out.push(ajustar(x + " " + y)); }
    }
    return ordenar(out).slice(0, max);
  };

  // Primero las que empiezan con la misma letra que la palabra original (sin contar tildes)
  function base(ch) { return (ch || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, ""); }
  var palabraActual = "";
  function ordenar(lst) {
    var p0 = base(palabraActual.charAt(0));
    return lst.map(function (w, i) { return { w: w, i: i, ok: base(w.charAt(0)) === p0 ? 0 : 1 }; })
      .sort(function (a, b) { return a.ok - b.ok || a.i - b.i; }).map(function (o) { return o.w; });
  }

  /* ---------- carga desde el sitio ---------- */
  var cache = {};
  function cargar(idioma) {
    var id = idioma === "en" ? "en" : "es-MX";
    if (!cache[id]) {
      cache[id] = Promise.all([
        fetch("diccionarios/" + id + ".aff").then(function (r) { if (!r.ok) throw new Error("aff " + r.status); return r.text(); }),
        fetch("diccionarios/" + id + ".dic").then(function (r) { if (!r.ok) throw new Error("dic " + r.status); return r.text(); })
      ]).then(function (t) { return new Revisor(t[0], t[1]); })
        .catch(function (e) { delete cache[id]; throw e; });
    }
    return cache[id];
  }

  var API = { Revisor: Revisor, cargar: cargar };
  if (typeof module !== "undefined" && module.exports) module.exports = API;
  global.DidactecaOrtografia = API;
})(typeof window !== "undefined" ? window : globalThis);
