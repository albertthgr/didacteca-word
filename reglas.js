/* Didacteca · Reglas editoriales (manuales 1 a 11)
 * Traducción a JavaScript del módulo VBA Didacteca_Macros.bas v1.0.
 * Los patrones y los textos de los comentarios son los mismos de las macros.
 * Este archivo no toca Word: solo contiene datos, expresiones y funciones puras.
 */
(function (global) {
  "use strict";

  /* ---------- Umbrales (equivalen a las constantes del módulo VBA) ---------- */
  var CONFIG = {
    PAG_MIN: 20,
    PAG_MAX: 40,
    MAX_RENGLONES: 14,   // v3.1: 14 renglones (decisión de la Coordinación de Edición)
    CARACTERES_POR_RENGLON: 80,   // estimación: Word no da renglones por párrafo en Office.js
    MAX_PALABRAS_ORACION: 60,
    MAX_QUE_ORACION: 4,
    ESPACIO_POSTERIOR: 8,
    ETIQUETA: "[Didacteca"
  };

  var L = "A-Za-zÁÉÍÓÚÜÑáéíóúüñ";
  var W = "[a-záéíóúñ]";
  var RAYA = "—", GMEDIO = "–", ELIPSIS = "…", CA = "“", CC = "”";

  var M_NORMAL = 0, M_CRUDO = 1, M_FINAL = 2;

  /* ---------- Categorías ---------- */
  var C = {
    PER: "M7 Perífrasis",
    EST: "M8-9 Economía y estilo",
    PUN: "M4 Puntuación",
    MAY: "M2-3 Mayúsculas",
    ACE: "M5 Acentuación",
    CON: "M6 Construcción",
    INC: "M11 Lenguaje incluyente",
    RED: "M10 Redacción",
    PAR: "M1/M6-9 Párrafo",
    TIT: "M1/M4 Títulos",
    EXN: "EX Números y operaciones",
    EXE: "EX Ecuaciones",
    EXJ: "EX Ejemplos",
    EXT: "EX Tablas",
    EXC: "EX Nombres científicos y unidades",
    NUM: "Numeración",
    ORT: "Ortografía",
    REF: "Citas y referencias",
    LRF: "APA Lista de referencias",
    ENP: "EN Puntuación",
    ENM: "EN Mayúsculas",
    ENN: "EN Números",
    ENT: "EN Tipografía",
    ENR: "EN Recursos",
    ENE: "EN Extensión"
  };
  var CATEGORIAS = [C.PER, C.PUN, C.MAY, C.ACE, C.INC, C.PAR, C.NUM, C.ORT, C.REF];
  var CATEGORIAS_EX = [C.EXN, C.EXE, C.EXJ, C.EXT, C.EXC];
  var CATEGORIAS_EN = [C.ENP, C.ENM, C.ENN, C.ENT, C.ENR, C.ENE, C.NUM];

  /* ---------- Reglas para comentarios ---------- */
  var REGLAS = [];
  function regla(cat, modo, patron, comentario, ignorarMayus) {
    if (ignorarMayus === undefined) ignorarMayus = true;
    var src = modo === M_NORMAL ? "(^|[^" + L + "])(" + patron + ")(?![" + L + "])" : patron;
    REGLAS.push({ cat: cat, modo: modo, re: new RegExp(src, "g" + (ignorarMayus ? "i" : "")), comentario: comentario });
  }

  var s;

  // M7 Perífrasis verbal
  regla(C.PER, M_NORMAL, "se proced(ió|e|en|ieron|erá) a|proced(er|imos|ió) a",
    "Perífrasis innecesaria: usa el verbo simple. Ej.: “Se analizaron los datos” en lugar de “Se procedió a realizar el análisis de los datos”.");
  regla(C.PER, M_NORMAL, "llev" + W + "* a cabo",
    "Perífrasis: “llevar a cabo + sustantivo” suele sustituirse por el verbo pleno. Ej.: “El estudio evaluó la muestra” en lugar de “llevó a cabo una evaluación”.");
  s = "(hizo|hace|hacen|hicieron|hacer|realiz" + W + "*|efectu" + W + "*|efectú" + W + "*) (una|la|el|un|las|los) " +
      "(revisión|revisiones|evaluación|aplicación|análisis|implementación|descripción|comparación|lectura|selección|medición|investigación)";
  regla(C.PER, M_NORMAL, s,
    "Nominalización con verbo comodín: usa el verbo pleno. Ej.: “Se revisó la bibliografía” en lugar de “Se hizo una revisión de la bibliografía”.");
  regla(C.PER, M_NORMAL, "d(a|an|io|ieron|ar|ará|arán) inicio", "Perífrasis: “dar inicio” puede sustituirse por “iniciar” o “comenzar”.");
  regla(C.PER, M_NORMAL, "tiene(n)? la intención de", "Perífrasis: “tener la intención de” puede sustituirse por “pretender”.");
  regla(C.PER, M_NORMAL, "(llegar|llega|llegan|llegó|llegaron|permiten llegar|permite llegar) a la conclusión de",
    "Perífrasis: usa “concluir” o “mostrar”. Ej.: “Los resultados muestran que…”.");
  regla(C.PER, M_NORMAL, "es posible (observar|apreciar|notar|identificar|ver)", "Perífrasis: “Es posible observar” puede sustituirse por “Se observa”.");
  regla(C.PER, M_NORMAL, "se encuentra(n)? en condiciones de", "Perífrasis: “se encuentra en condiciones de” puede sustituirse por “puede”.");
  regla(C.PER, M_NORMAL, "para poder " + W + "+(ar|er|ir)", "Perífrasis “para poder + infinitivo”: suele bastar “para + infinitivo”.");
  regla(C.PER, M_NORMAL, "acostumbra(ba|ban|n|ron)? a", "Perífrasis: prefiere el verbo simple. Ej.: “comían” en lugar de “acostumbraban a comer”.");

  // M4 Puntuación
  regla(C.PUN, M_CRUDO, ", porque",
    "No se escribe coma ante “porque” cuando expresa la causa real de lo enunciado. Revisa si es explicativa.");
  // v3.1: se quitó el comentario de coma ante «para» / «para que» (finalidad)
  regla(C.PUN, M_NORMAL, "que:", "No se ponen dos puntos tras “que” en estilo indirecto. Ej.: “Juan dijo que vendría mañana”.");
  regla(C.PUN, M_NORMAL, "(de|para|en|con|por|entre|sobre|hacia|desde|según|sin|hasta):\\s",
    "Nunca se escriben dos puntos para separar una preposición de los elementos que introduce.");
  regla(C.PUN, M_CRUDO, "[^,\\s(] (etc\\.|etcétera)", "“Etcétera” va precedido de coma y sin conjunción.");
  regla(C.PUN, M_CRUDO, " (y|e|o|u|ni),? etc", "No va conjunción antes de “etcétera”.");
  regla(C.PUN, M_CRUDO, ",[.;:]|[;:],", "Coma junto a punto, punto y coma o dos puntos: elimina uno de los signos.");
  regla(C.PUN, M_CRUDO, "(^|[^" + L + "])([" + L + "]{2,}) \\2(?![" + L + "])",
    "Palabra repetida: revisa si es errata (la duplicación enfática, como “café café”, sí es válida).");
  regla(C.PUN, M_CRUDO, "\\([^()]*\\([^()]*\\)", "No se coloca un paréntesis dentro de otro: usa corchetes en el interior.");
  regla(C.PUN, M_CRUDO, "[,;:]\\s*[(\\[]", "La coma, el punto y coma y los dos puntos nunca van antes de un paréntesis o corchete.");
  // v3.1: no se marca cuando el punto es de una abreviatura: (s.f.), (etc.), (et al.), (p. 3, cf.)…
  var ABREV_PAR = "s\\.\\s?f|n\\.\\s?d|etc|et al|cf|pp?|ed|eds|vol|vols|núm|trad|comp|comps|coord|coords|ibid|ibíd|cit|a\\.\\s?C|d\\.\\s?C|aprox|fig|figs|cap|caps|ss|sigs|Dr|Dra|Sr|Sra|Ud|Uds|[A-ZÁÉÍÓÚÑ]";
  regla(C.PUN, M_CRUDO, "[^.](?<!(?:^|[^" + L + "])(?:" + ABREV_PAR + "))\\.\\)", "El punto va después del paréntesis de cierre. Ignora si es el punto de una abreviatura.");
  regla(C.PUN, M_CRUDO, "^\\s*[-" + GMEDIO + "]\\s?[¿¡A-ZÁÉÍÓÚÑ]",
    "Si es un diálogo, ábrelo con raya (—, Alt+0151), no con guion. Para acotaciones usa guion medio (–, Alt+0150).");
  regla(C.PUN, M_CRUDO, "[" + L + "] [-" + GMEDIO + "] [" + L + "]",
    "Guion entre espacios: si es un inciso o acotación, usa rayas; si une palabras, escribe el guion sin espacios.");
  regla(C.PUN, M_NORMAL, "(anti|pre|pro|post|pos|sub|super|ultra|semi|multi|inter|auto|micro|macro|mini|neo|pseudo|seudo|extra|contra|ex)-[a-záéíóúñ]{3,}",
    "El prefijo unido a una palabra común se escribe sin guion (antiinflamatorio, expresidente).", false);
  regla(C.MAY, M_CRUDO, "(?<!^\\s*(?:[Tt][1-4]|TP)\\s*):\\s[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+",   // no aplica al «T1:» de un título
    "Tras dos puntos va minúscula, salvo cita textual, nombre propio o saludo de carta.", false);
  regla(C.PUN, M_CRUDO, "[^\\d\\s]:\\s[^.:]*[^\\d\\s]:\\s", "No se deben acumular dos pares de dos puntos en una sola oración.");
  regla(C.PUN, M_CRUDO, "(\\.\\.\\.|" + ELIPSIS + ")[" + L + "¿¡]",
    "Los puntos suspensivos van pegados a la palabra anterior y separados de la siguiente.");

  // M2-3 Mayúsculas
  s = "(^|[^" + L + "])([a-záéíóúñ]+,? )(Presidente|Presidenta|Director|Directora|Subdirector|Subdirectora|" +
      "Rector|Rectora|Gobernador|Gobernadora|Secretario|Secretaria|Coordinador|Coordinadora|Coronel|" +
      "General|Capitán|Teniente|Papa|Rey|Reina|Príncipe|Princesa|Jefe|Jefa|Ministro|Ministra|Senador|" +
      "Senadora|Diputado|Diputada|Alcalde|Alcaldesa|Emperador|Emperatriz|Obispo|Cardenal|" +
      "Licenciado|Licenciada|Doctor|Doctora|Maestro|Maestra|Profesor|Profesora|Bachiller)(?![" + L + "])";
  regla(C.MAY, M_FINAL, s,
    "Los cargos, títulos y grados se escriben con minúscula, aun cuando se dirigen a la persona (el director general, la rectora). Las abreviaturas sí llevan mayúscula (Lic., Dr.).", false);
  s = "(^|[^" + L + "])([a-záéíóúñ]+,? )(Humanidad|Naturaleza|Universo|Patria|Bandera|Misa|Sistema Solar|Estrella Polar)(?![" + L + "])";
  regla(C.MAY, M_FINAL, s,
    "Mayúscula reverencial o subjetiva: son nombres comunes y van con minúscula (universo, sistema solar, patria).", false);
  // Disciplinas y ramas del conocimiento (manual 2): minúscula, salvo como materia reglada.
  // No se marca el nombre de asignatura seguido de número (Ciencias Sociales II, Física 1).
  s = "(^|[^" + L + "])(la |las |el |los |de la |de las |del |de los |de |en |para la |para las |para el )(" +
      "Física|Química|Biología|Historia|Geografía|Filosofía|Literatura|Sociología|Psicología|Economía|" +
      "Antropología|Ética|Bioética|Ontología|Epistemología|Metafísica|Estética|Teología|Lógica|Astronomía|" +
      "Ecología|Matemática|Matemáticas|Arqueología|Lingüística|Geología|Informática|Estadística|Pedagogía|" +
      "Medicina|Ingeniería|Arquitectura|Álgebra|Aritmética|Geometría|Trigonometría|Botánica|Zoología|" +
      "Genética|Anatomía|Fisiología|Derecho|Ciencia Política|Ciencias Políticas|Ciencias Naturales|" +
      "Ciencias Sociales|Humanidades)(?![" + L + "])(?!\\s+(?:[IVX]+|\\d+)(?![" + L + "0-9]))";
  regla(C.MAY, M_FINAL, s,
    "Las disciplinas van con minúscula; solo llevan mayúscula como asignatura o estudio reglado (profesor de Matemáticas, licenciatura en Física).", false);
  s = "(^|[^" + L + "])([a-záéíóúñ]+ )(Cubismo|Clasicismo|Enciclopedismo|Futurismo|Expresionismo|Impresionismo|" +
      "Surrealismo|Dadaísmo|Realismo|Naturalismo|Neoclasicismo|Fauvismo|Muralismo|Positivismo)(?![" + L + "])";
  regla(C.MAY, M_FINAL, s,
    "Los movimientos de un solo ámbito van con minúscula (cubismo, impresionismo). Mayúscula solo para los de amplio alcance (Renacimiento, Ilustración, Romanticismo).", false);
  s = "(^|[^" + L + "])([a-záéíóúñ]+ )(Paleolítico|Neolítico|Mesolítico|Cenozoico|Mesozoico|Paleozoico|" +
      "Precámbrico|Cretácico|Cretáceo|Jurásico|Triásico|Pérmico|Cámbrico|Ordovícico|Ordoviciense|Silúrico|" +
      "Devónico|Carbonífero|Pleistoceno|Plioceno|Mioceno|Oligoceno|Eoceno|Paleoceno|Holoceno|" +
      "Magdaleniense|Musteriense|Auriñaciense)(?![" + L + "])";
  regla(C.MAY, M_FINAL, s,
    "Periodos prehistóricos y eras geológicas van con minúscula, salvo en textos científicos especializados.", false);
  s = "Revolución Industrial|Revolución Proletaria|Revolución Burguesa|Siglo de Oro|Siglo de las Luces|" +
      "Siglo de los Normandos|Edad de Piedra|Edad de los Metales|Edad del Bronce|Edad del Hierro|" +
      "Edad del Cobre|Edad de Oro|Edad de Plata|Era Cristiana|Guerras Púnicas|Guerra Civil|Primera Cruzada|Guerra de Reforma";
  regla(C.MAY, M_NORMAL, s,
    "Denominación genérica, descriptiva o metafórica: va con minúscula (revolución industrial, siglo de oro, guerras púnicas, guerra civil).", false);
  regla(C.MAY, M_FINAL, "(^|[^" + L + "])([a-záéíóúñ]+ )(Guerra|Batalla)(?= de)",
    "“Guerra” y “batalla” van con minúscula; la mayúscula es para el término específico (la guerra de los Treinta Años). Excepción: antonomasias (la Gran Guerra, la Segunda Guerra Mundial).", false);
  regla(C.MAY, M_FINAL, "(^|[^" + L + "])((?:[A-ZÁÉÍÓÚÑ]\\.\\s?){3,})",
    "Las siglas se escriben sin puntos ni espacios (ONU, no O.N.U.). Ignora si son iniciales de un nombre o un plural abreviado (EE. UU.).", false);
  regla(C.MAY, M_FINAL, "(^|[^" + L + "])((?:No|no|Num|num)\\.\\s?\\d+|N[°º]\\s?\\d+)",
    "La abreviatura de número es “núm.”.", false);

  // Mayúsculas: casos adicionales (manuales 2 y 3; RAE, Ortografía 2010)
  // palabra en minúscula antes del término; se excluye «Nombre de/del …» y «5 de …» (Cinco de Mayo, América del Sur)
  var PREV = "(^|[^" + L + "])([a-záéíóúñ]+,? )(?<!(?:[A-ZÁÉÍÓÚÑ0-9][" + L + "0-9]* )(?:de|del|de la) )";
  regla(C.MAY, M_FINAL, PREV + "(Lunes|Martes|Miércoles|Jueves|Viernes|Sábado|Domingo|Enero|Febrero|Marzo|Abril|Mayo|Junio|Julio|Agosto|Septiembre|Setiembre|Octubre|Noviembre|Diciembre)(?![" + L + "])",
    "Los días de la semana y los meses se escriben con minúscula, salvo que formen parte de un nombre propio (avenida Cinco de Mayo, Revolución de Octubre).", false);
  regla(C.MAY, M_FINAL, PREV + "(Primavera|Verano|Otoño|Invierno)(?![" + L + "])",
    "Las estaciones del año se escriben con minúscula.", false);
  regla(C.MAY, M_FINAL, PREV + "(Norte|Sur|Este|Oeste|Oriente|Poniente|Noreste|Noroeste|Sureste|Suroeste|Septentrión|Mediodía)(?![" + L + "])",
    "Los puntos cardinales van con minúscula cuando indican dirección (al norte, el sureste del país). Llevan mayúscula solo si forman parte de un nombre propio (América del Sur, Polo Norte).", false);
  regla(C.MAY, M_FINAL, PREV + "(Mexicanos?|Mexicanas?|Españoles|Española?s?|Ingleses|Inglesa?s?|Franceses|Francesa?s?|Alemanes|Alemana?s?|Italianos?|Italianas?|Europeos?|Europeas?|Americanos?|Americanas?|Latinoamericanos?|Latinoamericanas?|Africanos?|Africanas?|Asiáticos?|Asiáticas?|Indígenas?|Mexicas?|Aztecas?|Olmecas?|Toltecas?|Zapotecos?|Zapotecas?|Mixtecos?|Mixtecas?|Purépechas?|Tarascos?|Otomíes|Huastecos?|Totonacas?|Chichimecas?|Náhuatl|Inglés|Francés|Alemán|Portugués|Latín|Griego)(?![" + L + "])",
    "Los gentilicios, los nombres de pueblos y los nombres de lenguas se escriben con minúscula (los mexicas, la cultura olmeca, el náhuatl). Excepción: nombre de asignatura (la materia de Español).", false);
  regla(C.MAY, M_FINAL, PREV + "(Gerente|Juez|Jueza|Magistrado|Magistrada|Fiscal|Embajador|Embajadora|Canciller|Arzobispo|Sacerdote|Ingeniero|Ingeniera|Arquitecto|Arquitecta|Supervisor|Supervisora|Inspector|Inspectora|Tesorero|Tesorera|Regidor|Regidora|Síndico|Síndica|Comandante|Sargento|Almirante|Virrey|Virreina|Faraón|Zar|Sultán|Califa|Pontífice|Abad|Abadesa)(?![" + L + "])",
    "Los cargos, títulos y profesiones se escriben con minúscula (el gobernador, la jueza, el virrey). Las abreviaturas sí llevan mayúscula (Ing., Arq.).", false);
  regla(C.MAY, M_FINAL, PREV + "(Simbolismo|Constructivismo|Minimalismo|Existencialismo|Racionalismo|Empirismo|Idealismo|Materialismo|Estructuralismo|Funcionalismo|Conductismo|Neoliberalismo|Liberalismo|Socialismo|Comunismo|Capitalismo|Feminismo|Nacionalismo|Colonialismo|Imperialismo)(?![" + L + "])",
    "Las corrientes, doctrinas e ideologías se escriben con minúscula (el liberalismo, el conductismo, el capitalismo).", false);
  regla(C.MAY, M_FINAL, PREV + "(Ley|Reglamento|Constitución|Tratado|Decreto|Acuerdo|Código)(?= (de|del|para|sobre)\\s[a-záéíóúñ])",
    "Revisa: si es una mención genérica, va en minúscula (la ley de la oferta y la demanda); el nombre oficial de una ley o documento lleva mayúscula en las palabras significativas (Ley General de Educación).", false);

  // M5 Acentuación
  regla(C.ACE, M_NORMAL, "mas", "“Mas” sin tilde es conjunción adversativa (equivale a “pero”). Si indica cantidad, escribe “más”.");
  regla(C.ACE, M_NORMAL, "si mism[oa]s?", "Pronombre: “sí mismo” lleva tilde.");
  regla(C.ACE, M_NORMAL, "mi mism[oa]", "Pronombre: “mí misma/mismo” lleva tilde.");

  // M11 Lenguaje incluyente
  s = "Didacteca no adopta la barra (/), la arroba (@) ni la terminación -e. Usa vocabulario neutro " +
      "(estudiante, alumnado, personal docente) o desdoblamiento (las y los estudiantes). Si el contenido " +
      "lo requiere, notifica a Coordinación y Dirección.";
  regla(C.INC, M_NORMAL, W + "+(o|e)s?/(a|as)", s);
  regla(C.INC, M_NORMAL, W + "+\\((a|as|os|o|es)\\)", s);
  regla(C.INC, M_NORMAL, W + "+@s?", s);
  regla(C.INC, M_NORMAL, "todes|elles|niñes|alumnes|compañeres|maestres|chiques|amigues|nosotres|hijes|les estudiantes", s);
  s = "(los) (alumnos|profesores|maestros|egresados|tutores|integrantes|coordinadores|directores|asesores|" +
      "beneficiarios|trabajadores|evaluadores|orientadores|jefes|estudiantes|docentes|niños|ciudadanos|" +
      "usuarios|lectores|participantes|compañeros)";
  regla(C.INC, M_NORMAL, s,
    "Masculino genérico: valora vocabulario neutro (alumnado, profesorado, personal docente, comunidad estudiantil, persona beneficiaria) o desdoblamiento (las y los egresados; las tutoras y los tutores).");
  regla(C.INC, M_NORMAL, "día del (maestro|estudiante|niño|alumno)",
    "Denominación incluyente: Día de las maestras y los maestros; Día de las y los estudiantes.");
  s = "discapacitad[oa]s?|minusválid[oa]s?|incapacitad[oa]s?|capacidades diferentes|necesidades especiales|" +
      "diversidad funcional|vive(n)? con (una )?discapacidad|personas? (normal|normales|sana|sanas)|" +
      "retrasad[oa]s?( mental(es)?)?|subnormal(es)?|anormal(es)?|deformes?|enferm[oa]s? mental(es)?|" +
      "dementes?|trastornad[oa]s?|perturbad[oa]s?|lisiad[oa]s?|loc[oa]s?";
  regla(C.INC, M_NORMAL, s,
    "Lenguaje inapropiado sobre discapacidad (si se refiere a personas): usa “persona con discapacidad”, “persona con [tipo de discapacidad]” o “persona sin discapacidad”. Repórtalo al área de Pedagogía.");
  regla(C.INC, M_NORMAL, "padec(e|en|er|ió|ieron)|sufr(e|en|ir|ió|ieron) (de )?(una )?(discapacidad|autismo|ceguera|sordera|parálisis|síndrome)|aquejad[oa]s?|afligid[oa]s?",
    "Usa “tener” o “presentar” en lugar de “padecer”, “sufrir” o “aquejado”.");
  regla(C.INC, M_NORMAL, "indi[oa]s?|personas? de color|dialectos?( indígenas?)?",
    "Usa “personas, pueblos o comunidades indígenas”, “personas afrodescendientes” y “lenguas originarias”.");
  regla(C.INC, M_NORMAL, "nuestr[oa]s (pueblos|comunidades|indígenas|etnias)",
    "Evita expresiones de apropiación (nuestros pueblos): pueden invisibilizar la autonomía de los pueblos y comunidades.");
  regla(C.INC, M_NORMAL, "denigr" + W + "*", "Término con connotación discriminatoria: sustitúyelo (desacreditar, menospreciar, desprestigiar).");
  s = "chachas?|sirvientas?|muchachas? (del|de) servicio|indigentes?|vagabund[oa]s?|sintechos?|viejit[oa]s?|" +
      "viejill[oa]s?|prostitutas?|presos?|convict[oa]s?|gord[oa]s?|gordit[oa]s?";
  regla(C.INC, M_NORMAL, s,
    "Expresión estigmatizante: usa “trabajadoras y trabajadores del hogar”, “persona en situación de calle”, “personas adultas mayores”, “persona privada de la libertad”, “persona con sobrepeso u obesidad”.");

  /* ---------- Correcciones automáticas fijas (M3) ---------- */
  // Las grafías del manual 5 viven en lista.txt (pestaña Lista) y se aplican desde ahí.
  function pares(txt) {
    return txt.split("|").map(function (p) { var kv = p.split("="); return { de: kv[0], a: kv[1] }; });
  }
  var CORRECCIONES_PALABRAS = [
    { cat: "M3 Términos históricos", palabra: true, pares: pares(
      "Revolución Francesa=Revolución francesa|Revolución Cubana=Revolución cubana|" +
      "Revolución Rusa=Revolución rusa|Revolución Inglesa=Revolución inglesa|" +
      "Revolución Mexicana=Revolución mexicana|Imperio Romano=Imperio romano|" +
      "Imperio Francés=Imperio francés|Imperio Ruso=Imperio ruso|Imperio Español=Imperio español|" +
      "Imperio Mexicano=Imperio mexicano|Imperio Otomano=Imperio otomano|" +
      "Imperio Bizantino=Imperio bizantino|Imperio Británico=Imperio británico") },
    { cat: "M3 Abreviaturas", palabra: false, pares: pares(
      "a.C.=a. C.|d.C.=d. C.|a.m.=a. m.|p.m.=p. m.|E.E.U.U.=EE. UU.|EE.UU.=EE. UU.|" +
      "RR.HH.=RR. HH.|FF.AA.=FF. AA.|DD.HH.=DD. HH.|RR.EE.=RR. EE.") },
    { cat: "M3 Abreviaturas", palabra: true, pares: pares(
      "EEUU=EE. UU.|RRHH=RR. HH.|FFAA=FF. AA.|DDHH=DD. HH.|RREE=RR. EE.") },
    { cat: "M1 Fuente: elaboración propia", palabra: false, pares: pares("Fuente: Elaboración=Fuente: elaboración") }
  ];

  /* ---------- Correcciones de puntuación (M1/M4) ----------
   * busca: patrón de búsqueda de Word (el mismo de las macros);
   * cambiar: función que recibe el texto encontrado y devuelve el corregido
   * (si devuelve el mismo texto, no se toca).
   * js: expresión equivalente en JavaScript; sirve para saber en qué párrafos puede haber
   * coincidencias y no tocar URL ni «Creador de actividades» (v3.0). */
  var CORRECCIONES_SIGNOS = [
    { cat: "M4 Comillas francesas a dobles", busca: "« ", comodines: false, js: /« /g, cambiar: function () { return CA; } },
    { cat: "M4 Comillas francesas a dobles", busca: "«", comodines: false, js: /«/g, cambiar: function () { return CA; } },
    { cat: "M4 Comillas francesas a dobles", busca: " »", comodines: false, js: / »/g, cambiar: function () { return CC; } },
    { cat: "M4 Comillas francesas a dobles", busca: "»", comodines: false, js: /»/g, cambiar: function () { return CC; } },
    { cat: "M4 Comillas rectas a tipográficas", busca: '"([!"^13]@)"', comodines: true, js: /"[^"\r]+"/g,
      cambiar: function (t) { return /^"[^"\r]+"$/.test(t) ? CA + t.slice(1, -1) + CC : t; } },
    { cat: "M1 Espacios dobles", busca: " {2,}", comodines: true, js: / {2,}/g,
      cambiar: function (t) { return /^ {2,}$/.test(t) ? " " : t; } },
    { cat: "M4 Espacio antes de signo de cierre", busca: " ([,.;:\\)\\]\\?\\!" + ELIPSIS + CC + "])", comodines: true, js: new RegExp(" [,.;:)\\]?!" + ELIPSIS + CC + "]", "g"),
      cambiar: function (t) { return t.length === 2 && t.charAt(0) === " " ? t.charAt(1) : t; } },
    { cat: "M4 Espacio después de signo de apertura", busca: "([\\(\\[¿¡" + CA + "]) ", comodines: true, js: new RegExp("[(\\[¿¡" + CA + "] ", "g"),
      cambiar: function (t) { return t.length === 2 && t.charAt(1) === " " ? t.charAt(0) : t; } },
    { cat: "M4 Punto después de comillas de cierre", busca: "([!.])." + CC + "([!.])", comodines: true, js: new RegExp("[^.]\\." + CC + "[^.]", "g"),
      cambiar: function (t) { return t.length === 4 && t.charAt(1) === "." && t.charAt(2) === CC ? t.charAt(0) + CC + "." + t.charAt(3) : t; } },
    { cat: "M4 Punto tras ? o !", busca: "([\\?\\!]).([!.])", comodines: true, js: /[?!]\.[^.]/g,
      cambiar: function (t) { return t.length === 3 && t.charAt(1) === "." ? t.charAt(0) + t.charAt(2) : t; } },
    { cat: "M4 Rangos numéricos sin espacios", busca: "([0-9]) - ([0-9])", comodines: true, js: /[0-9] - [0-9]/g,
      cambiar: function (t) { return /^\d - \d$/.test(t) ? t.charAt(0) + "-" + t.charAt(4) : t; } }
  ];

  /* ---------- Clasificación de párrafos ---------- */
  var RE = {
    titulo: /^(T[1-4]|TP)(\s*[.:]|\s|$)/i,   // T1 Título, T1. Título, T1: Título (también t1)
    refs: /^([Tt][1-4]\s*[.:]?\s+)?(REFERENCIAS|Referencias|FUENTES|Fuentes|BIBLIOGRAFÍA|Bibliografía|FUENTES CONSULTADAS|Fuentes consultadas|REFERENCES|References|BIBLIOGRAPHY|Bibliography)\s*:?\s*$/,
    // Instrucción para Diseño: «DE:» (manual 1) y las variantes en uso: DE COLOCAR…, De:, de:, DISEÑO:, Diseño:, DISEÑO,
    de: /^(?:(?:DE|De|de|DISEÑO|Diseño|diseño)\s*[:,]|(?:DE|DISEÑO)\s+[A-ZÁÉÍÓÚÑ]{2,})/,
    estiloDE: /^D\s+Instrucci[oó]n/i,
    fuente: /^Fuentes?\s*[:.]/,
    // Ficha APA suelta (la referencia va debajo del párrafo): «Apellido, I. (2020). …», «Institución. (2019). …»
    ficha: /^[A-ZÁÉÍÓÚÑ][^()]{1,80}\.?\s*\((\d{4}[a-z]?|s\.\s?f\.)\)\.\s+\S/,
    pie: /^(Figura|FIGURA|Tabla|TABLA|Gráfica|GRÁFICA|Imagen|IMAGEN|Esquema|ESQUEMA)\s*(\d+|#)/,
    mente: new RegExp("(^|[^" + L + "])([a-záéíóúñ]{3,}mente)(?![" + L + "])", "gi"),
    ger: new RegExp("(^|[^" + L + "])([a-záéíóúñ]{2,}(ando|iendo|yendo|ándo|iéndo|yéndo)(se|lo|la|los|las|le|les|me|te|nos)?)(?![" + L + "])", "gi"),
    que: new RegExp("(^|[^" + L + "])que(?![" + L + "])", "gi"),
    oracion: new RegExp("[^.!?\\r" + ELIPSIS + "]+[.!?" + ELIPSIS + "]*", "g"),
    palabra: /[^\s]+/g,
    cita1: new RegExp("\\([^()]*[" + L + "\\]][^()]*,\\s*(\\d{4}[a-z]?|s\\.\\s?f\\.)[^()]{0,40}\\)", "g"),
    cita2: new RegExp("[A-ZÁÉÍÓÚÑ][" + L + "\\-]+( (y|&|e) [A-ZÁÉÍÓÚÑ][" + L + "\\-]+| et al\\.)? \\((\\d{4}[a-z]?|s\\.\\s?f\\.)\\)", "g")
  };

  var CONECTORES = ["es decir", "además", "asimismo", "sin embargo", "por lo tanto", "por tanto",
    "por otra parte", "por otro lado", "en este sentido", "de igual manera", "de igual forma",
    "no obstante", "por ello", "por eso", "por su parte", "en consecuencia", "finalmente",
    "también", "así", "entonces"];
  var RE_CON = CONECTORES.map(function (c) { return new RegExp("(^|[^" + L + "])" + c + "(?![" + L + "])", "gi"); });

  function contar(re, t) { re.lastIndex = 0; var n = 0; while (re.exec(t)) { n++; if (re.lastIndex === 0) break; } re.lastIndex = 0; return n; }
  function todas(re, t) { re.lastIndex = 0; var out = [], m; while ((m = re.exec(t))) { out.push(m); if (m[0] === "") re.lastIndex++; } re.lastIndex = 0; return out; }

  function textoLimpio(s) {
    return s.replace(/\r/g, "").replace(/\x07/g, "").replace(/\x01/g, "").replace(/[\x0B\t]/g, " ").trim();
  }

  // info: {figura, enTabla, esLista, sangriaIzq (pt), negritas}
  // estado: {enRefs} se conserva entre párrafos
  function tipoParrafo(info, t, estado) {
    if (!t.length) return info.figura ? "FIGURA" : "VACIO";
    if (info.estilo && RE.estiloDE.test(info.estilo)) return "DE";   // estilo «D Instrucción» de la plantilla de Pedagogía
    if (info.enTabla && RE.fuente.test(t)) return "FUENTE";   // «Fuente: …» dentro de tabla también es fuente
    if (info.enTabla && RE.de.test(t)) return "DE";           // y también la instrucción para Diseño
    if (info.enTabla) return "TABLA";
    if (RE.titulo.test(t)) { estado.enRefs = RE.refs.test(t); return "TITULO"; }
    if (RE.refs.test(t)) { estado.enRefs = true; return "ENCABEZADO"; }
    if (RE.de.test(t)) return "DE";
    if (RE.pie.test(t) && !estado.enRefs) return "PIE";
    if (estado.enRefs) return "REFERENCIA";
    if (RE.fuente.test(t)) return "FUENTE";
    if (t.length < 400 && RE.ficha.test(t)) return "FICHA";   // no activa estado.enRefs: solo ese párrafo
    if (info.esLista) return "LISTA";
    if (info.sangriaIzq > cmAPuntos(0.5)) return "CITA";
    if (t.length < 120 && info.negritas === true && t.charAt(t.length - 1) !== ".") return "ENCABEZADO";
    return "CUERPO";
  }

  function cmAPuntos(cm) { return cm * 72 / 2.54; }

  /* ---------- Análisis de un párrafo: devuelve marcas {off, len, cat, comentario} ---------- */
  function marcasDeReglas(txt) {
    var out = [];
    REGLAS.forEach(function (r) {
      todas(r.re, txt).forEach(function (m) {
        var off, len;
        if (r.modo === M_NORMAL) { off = m.index + m[1].length; len = m[0].length - m[1].length; }
        else if (r.modo === M_CRUDO) { off = m.index; len = m[0].length; }
        else { var ult = m[m.length - 1] || ""; len = ult.length; off = m.index + m[0].length - len; }
        if (len > 0) out.push({ off: off, len: len, cat: r.cat, comentario: r.comentario, mayus: r.cat === C.MAY });
      });
    });
    return out;
  }

  function contarGerundios(t) {
    var EXCLUIR = "|cuando|cuándo|mando|comando|bando|blando|nefando|fernando|orlando|rolando|";
    return todas(RE.ger, t).filter(function (m) { return EXCLUIR.indexOf("|" + m[2].toLowerCase() + "|") < 0; }).length;
  }

  function marcasDeParrafo(txt, t) {
    var out = [], notas = "";
    // M1: extensión (estimada) de renglones
    if (t.length > 650) {
      var n = Math.ceil(t.length / CONFIG.CARACTERES_POR_RENGLON);
      if (n > CONFIG.MAX_RENGLONES) {
        notas += "Excede " + CONFIG.MAX_RENGLONES + " renglones (≈" + n + "): une, separa o reorganiza la información en un esquema (manual 1). ";
      }
    }
    // M7: oraciones extensas o con exceso de subordinación
    todas(RE.oracion, txt).forEach(function (m) {
      var np = contar(RE.palabra, m[0]), q = contar(RE.que, m[0]);
      if (np > CONFIG.MAX_PALABRAS_ORACION || q >= CONFIG.MAX_QUE_ORACION) {
        var sTrim = m[0].trim();
        var off = m.index + (m[0].length - m[0].replace(/^\s+/, "").length);
        out.push({ off: off, len: sTrim.length, cat: C.PAR,
          comentario: "Oración extensa (" + np + " palabras, " + q + " “que”): posible sobresubordinación. Sepárala en oraciones independientes con sujeto + verbo + predicado (manual 7)." });
      }
    });
    // M9: conectores repetidos
    var rep = [];
    CONECTORES.forEach(function (c, i) {
      var k = contar(RE_CON[i], t);
      var umbral = (c === "también" || c === "así" || c === "entonces") ? 3 : 2;
      if (k >= umbral) rep.push("“" + c + "” ×" + k);
    });
    if (rep.length) notas += "Conectores repetidos: " + rep.join(", ") + ". Alterna o elimina (manual 9). ";
    var k = contar(RE.mente, t);
    if (k >= 3) notas += k + " adverbios en -mente: posible cacofonía (manual 9). ";
    k = contarGerundios(t);
    if (k >= 3) notas += k + " gerundios: evita su uso excesivo (manual 6). ";
    if (notas) out.push(marcaPrimeraPalabra(txt, C.PAR, "Párrafo: " + notas.trim()));
    return out;
  }

  function marcasDeTitulo(txt, t, negritas) {
    var notas = "";
    if (t.slice(-1) === "." && t.slice(-3) !== "...") notas += "Los títulos no llevan punto final (manual 4). ";
    var cuerpo = t.replace(RE.titulo, "").trim();
    if (t.slice(0, 2) === "T1" && cuerpo !== cuerpo.toUpperCase()) notas += "El T1 va en mayúsculas (manual 1). ";
    if (negritas !== true) notas += "Los títulos van en negritas (manual 1). ";
    return notas ? [marcaPrimeraPalabra(txt, C.TIT, notas.trim())] : [];
  }

  function marcaPrimeraPalabra(txt, cat, comentario) {
    var m = /\S+/.exec(txt);
    return { off: m ? m.index : 0, len: m ? m[0].length : 0, cat: cat, comentario: comentario };
  }

  /* ---------- Formato: nombres de sección y ladillos (manual 3) ---------- */
  var SECCIONES = ["Actividad Estratégica", "Evaluación Formativa", "Evaluación Sumativa", "Evaluación Diagnóstica", "Creador de Actividades"];
  var LADILLOS = ["NUEVA INFORMACIÓN", "RUTA DIGITAL", "PRINCIPIO NEM", "PENSAMIENTO CRÍTICO"];

  function nombreSeccion(t) {
    if (!t.length || t.length >= 45) return null;
    var base = t;
    if (/[:.]$/.test(base)) base = base.slice(0, -1);
    var nuevo = null, bl = base.toLowerCase();
    SECCIONES.concat(LADILLOS).forEach(function (s) { if (s.toLowerCase() === bl) nuevo = s; });
    if (!nuevo && bl.slice(0, 10) === "actividad " && /^\d+$/.test(base.slice(10).trim())) nuevo = "Actividad " + base.slice(10).trim();
    return nuevo && nuevo !== base ? { base: base, nuevo: nuevo } : null;
  }

  /* ---------- Verificación del nombre de archivo (manual 1) ---------- */
  var RE_ARCHIVO = /^(SNB|CONALEP|SABES|SEGEY|COBAY|Militarizado|SEER)_[^_\s]+(_[IVX]+)?_.*(Progresión|Propósito|Unidad|Submódulo|Anexos|Referencias)[^_\s]*_[A-ZÁÉÍÓÚÑ]{2,4}\.(docx|docm|doc)$/;

  /* ---------- Lista de variantes (lista.txt) ----------
   * preferida: variante, variante
   * ? al inicio de la línea: solo revisión manual (no se corrige en automático)
   * ! antes de una variante: solo en minúscula (p. ej., !junior no toca "Junior") */
  function parseLista(txt) {
    var out = [], errores = [], seccion = "";
    txt.split(/\r?\n/).forEach(function (linea, i) {
      var t = linea.trim();
      if (!t) return;
      if (t.charAt(0) === "#") { seccion = t.replace(/^#+\s*/, ""); return; }
      var manual = false;
      if (t.charAt(0) === "?") { manual = true; t = t.slice(1).trim(); }
      var k = t.indexOf(":");
      if (k < 0) { errores.push(i + 1); return; }
      var pref = t.slice(0, k).trim();
      var vars = [], soloMin = {};
      t.slice(k + 1).split(",").forEach(function (v) {
        v = v.trim();
        var sm = v.charAt(0) === "!";
        if (sm) v = v.slice(1).trim();
        if (!v || v.toLowerCase() === pref.toLowerCase()) return;
        vars.push(v);
        if (sm) soloMin[v] = true;
      });
      if (!pref || !vars.length) { errores.push(i + 1); return; }
      out.push({ preferida: pref, variantes: vars, soloMin: soloMin, manual: manual, seccion: seccion, linea: i, ciencias: /\(ciencias\)/i.test(seccion) });
    });
    return { grupos: out, errores: errores };
  }

  function capitalizar(s) { return s ? s.charAt(0).toUpperCase() + s.slice(1) : s; }

  // Ajusta la forma preferida a las mayúsculas de la palabra original.
  function adaptar(orig, nueva) {
    if (!orig) return nueva;
    if (orig.length > 1 && orig === orig.toUpperCase() && orig !== orig.toLowerCase()) return nueva.toUpperCase();
    var c = orig.charAt(0);
    if (c !== c.toLowerCase()) return capitalizar(nueva);
    return nueva;
  }

  function normaliza(s) { return s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().trim(); }


  /* ==========================================================================
   * CRITERIOS DE EXACTAS (Matemáticas · Criterios editoriales, nov. 2026)
   * ========================================================================== */
  var LETRA = "A-Za-zÁÉÍÓÚÜÑáéíóúüñ";
  var UNIDADES = "kg|g|mg|m|cm|mm|km|s|min|h|N|J|W|Pa|mol|K|A|V|C|Hz|L";
  var EX = {
    ejemplo: /^Ejemplo\s+\d/i,
    ejemploOk: /^Ejemplo\s+\d+\.\d+\.\s+(.+)$/,
    solucion: /^Soluci[oó]n\b/i,
    inciso: /^Inciso\s+[A-Z]\b/i,
    actividad: /^(Actividad|Evaluación|Creador de Actividades)\b/i,
    // Indicación al estudiante o instrucción a Diseño que presenta una tabla para llenar (v3.1)
    tablaParaLlenar: /^(Complet(a|en)|Llen(a|en)|Registr(a|en)|Anot(a|en)|Escrib(e|an)|Contest(a|en)|Respond(e|an)|Relacion(a|en)|Clasific(a|quen)|Calcul(a|en)|Organic(en)|Organiza|Identific(a|quen)|Ordenen|Ordena)\b|DEJAR\s+(\d+\s+)?(ESPACIO|L[IÍ]NEAS)|ESPACIO PARA (LA|LAS) RESPUESTA|tabla para (las )?respuestas|espacio para responder/i,
    pasoManual: /^(\d+)[.)]\s+/,
    marcaPaso: /\((A|D|R)\)\.?\s*$/,
    tablaTitulo: /^TABLA\s+\d/i,
    // Tablas de la plantilla o de cuestionario: no se les pide título, fuente ni encabezados en mayúsculas
    tablaPlantilla: /^(Meta educativa|Propósito formativo|Enunciado del propósito( formativo)?|Contenidos?( formativos?)?|Objetivo( de la unidad)?|Recomendaciones para la enseñanza|Herramientas|Participación|Escenario|Formato|Temas fundamentales|Tipo|Enfoque|Criterios?|Niveles?( de desempeño)?|Indicadores?|PE\s*\d+|Transversalidad)\s*$|^(Escala estimativa|Lista de cotejo|R[uú]brica|Resuelve situaciones)|^¿/i,
    tablaOk: /^TABLA \d+\.\d+\. [^a-záéíóúñ]+$/,
    fuenteOk: /^Fuente:\s+(elaboración propia\.?|.+,\s*(\d{4}[a-z]?|s\.\s?f\.)\.?)$/,
    incisoMal: /^([a-z][.)]|[A-Z][.\-])\s/,
    nosotros: new RegExp("(^|[^" + LETRA + "])(calculamos|obtenemos|tenemos|podemos|sabemos|consideramos|vamos|queremos|necesitamos|debemos|observamos|analizamos|sumamos|restamos|multiplicamos|dividimos|identificamos|aplicamos|resolvemos|sustituimos|despejamos|demostramos|probamos|confirmamos)(?![" + LETRA + "])", "gi")
  };
  var NO_INFINITIVO = "|primer|tercer|cualquier|lugar|mujer|poder|deber|ayer|placer|hogar|mar|par|bar|ser|ir|";

  var REGLAS_EX = [
    // v3.1: solo si el número tras la x no está en superíndice («5x²y» es una potencia, no «5 x 2»)
    { cat: C.EXN, re: /(\d)\s*[xX]\s*(\d)/g, exponente: true,
      comentario: "Si es una multiplicación, usa el aspa (×, U+00D7): 5 × 3 = 15. Si es una potencia, escribe el exponente en superíndice." },
    { cat: C.EXN, re: /[\w)]\s*\*\s*[\w(]/g,
      comentario: "El asterisco no es signo de multiplicación: usa aspa (×) entre números, punto centrado (·) entre unidades, paréntesis entre expresiones —(3x)(2x² + 1)— o ningún signo entre variables (A = bh)." },
    { cat: C.EXN, re: new RegExp("(^|[^" + LETRA + "])((" + UNIDADES + ")\\s*[.\\-]\\s*(" + UNIDADES + "))(?![" + LETRA + "])", "g"), grupo: 2,
      comentario: "Entre unidades se usa el punto centrado (·, U+00B7; Alt+250): kg · m²." },
    { cat: C.EXN, re: /[\w)]\^\s*[\w(\-]/g,
      comentario: "Escribe las potencias con superíndice (o en formato de ecuación si hay potencia sobre potencia), no con el signo ^." },
    { cat: C.EXE, re: /√|∫|∑|Σ|\blim\b|\bsqrt\b/g, ecuacion: true,
      comentario: "Fracciones, raíces, integrales, límites, sumatorias y potencia sobre potencia van en formato de ecuación (Insertar → Ecuación)." },
    { cat: C.EXE, re: /(^|[^\d\/])(\d+\s?\/\s?\d+)(?![\d\/])/g, grupo: 2, ecuacion: true,
      comentario: "Las fracciones van en formato de ecuación (Insertar → Ecuación), no con barra." }
  ];
  var RE_SUP = new RegExp("(^|[^" + LETRA + "])(mm|cm|dm|km|m|s)([23])(?![0-9" + LETRA + "])", "g");

  // Marcas de texto de Exactas. Las que llevan ecuacion:true se descartan si el párrafo
  // ya tiene un objeto de ecuación; las que llevan sup:true se comprueban contra el superíndice.
  function marcasExactas(txt, t, opc) {
    var out = [];
    if (opc.inicioNumero && /^\d/.test(t) && !EX.pasoManual.test(t) && contar(/[a-záéíóúñ]{4,}/gi, t) >= 2) {
      out.push(marcaPrimeraPalabra(txt, C.EXN,
        "Ningún párrafo debe iniciar con un número: antepón una palabra. Ej.: “La expresión 2x + 5 = 15 es una ecuación de primer grado”."));
    }
    REGLAS_EX.forEach(function (r) {
      todas(r.re, txt).forEach(function (m) {
        var g = r.grupo ? m[r.grupo] : m[0];
        var off = r.grupo ? m.index + m[0].length - g.length : m.index;
        if (r.exponente) { out.push({ off: m.index + m[0].length - 1, len: 1, cat: r.cat, comentario: r.comentario, sup: true }); return; }
        out.push({ off: off, len: g.length, cat: r.cat, comentario: r.comentario, ecuacion: !!r.ecuacion });
      });
    });
    todas(RE_SUP, txt).forEach(function (m) {
      out.push({ off: m.index + m[1].length + m[2].length, len: 1, cat: C.EXN, sup: true,
        comentario: "Exponente sin superíndice: escribe " + m[2] + (m[3] === "2" ? "²" : "³") + " (Inicio → Superíndice, o Ctrl+Mayús+=)." });
    });
    return out;
  }

  function notasTituloEjemplo(t) {
    var m = EX.ejemploOk.exec(t), notas = [];
    if (!m) return ["Formato del título: «Ejemplo #.#. Título» (número de progresión o propósito y número de ejemplo, cada uno seguido de punto)."];
    var titulo = m[1].trim();
    if (contar(/\S+/g, titulo) > 20) notas.push("El título del ejemplo no debe exceder 20 palabras.");
    if (/\.$/.test(titulo) && !/\.\.\.$/.test(titulo)) notas.push("El título del ejemplo no lleva punto final.");
    return notas;
  }

  // Proceso numerado de la solución
  function revisarPaso(t) {
    var notas = [], esR = false;
    // (A), (D) y (R) son solo la leyenda que explica la estructura: no van en el documento
    if (EX.marcaPaso.test(t)) notas.push("Quita la marca (A), (D) o (R): es solo la leyenda de la estructura y no va en el documento.");
    var cuerpo = t.replace(EX.pasoManual, "");
    var w = ((new RegExp("^[" + LETRA + "]+")).exec(cuerpo) || [""])[0].toLowerCase();
    var esInfinitivo = /(ar|er|ir)$/.test(w) && w.length > 3 && NO_INFINITIVO.indexOf("|" + w + "|") < 0;
    if (w === "se" || esInfinitivo) notas.push("Redacta los procesos en presente y primera persona del plural (identificamos, sumamos, obtenemos).");
    return { notas: notas, esR: esR };
  }

  function marcasEnunciado(txt, t, listString) {
    var out = [];
    todas(EX.nosotros, txt).forEach(function (m) {
      out.push({ off: m.index + m[1].length, len: m[2].length, cat: C.EXJ,
        comentario: "El enunciado del ejemplo va en estilo impersonal; la primera persona del plural se reserva para la solución." });
    });
    var marca = listString ? listString + " " : t.slice(0, 3);
    if (EX.incisoMal.test(marca)) {
      out.push(marcaPrimeraPalabra(txt, C.EXJ, "Los incisos del enunciado se escriben con mayúscula, paréntesis y negritas: A), B), C)."));
    }
    return out;
  }

  function notasTituloTabla(t, negritas) {
    var notas = [];
    if (!EX.tablaOk.test(t)) notas.push("Formato del título: «TABLA #.#. TÍTULO», todo en mayúsculas (número de progresión o propósito y número de tabla).");
    if (negritas !== true) notas.push("El título de la tabla va en negritas.");
    return notas;
  }

  var SEGEY = ["Fase 1", "Fase 2", "Fase 3", "Actividad diagnóstica", "Actividad de cierre", "Lista de cotejo",
    "Evaluación de reflexión", "Repaso", "Actividad formativa"];

  var INDICADORES = [
    "La redacción y ortografía son correctas en el contenido.",
    "Las actividades presentan congruencia en su contenido y persona verbal.",
    "El contenido cuenta con una división de párrafos alineada al manual editorial.",
    "Se incluyen todas las citas y referencias utilizadas en el contenido.",
    "Las imágenes cuentan con su cita, referencia y enlace de origen.",
    "La extensión de los ladillos cuenta con el número de caracteres establecido.",
    "Las evaluaciones y rúbricas están redactadas en el tiempo verbal establecido.",
    "Identificación adecuada de títulos y subtítulos.",
    "Las instrucciones para diseño son claras.",
    "Homologación del uso de términos técnicos dentro del texto.",
    "Las políticas editoriales se respetan."
  ];

  /* ==========================================================================
   * NUMERACIÓN DE FIGURAS, TABLAS Y EJEMPLOS
   * pars: [{t, txt, tipo}] en orden; nombreArchivo da la progresión o propósito
   * por defecto (Progresión3 → 3) hasta que un encabezado «Progresión N» lo cambie.
   * ========================================================================== */
  var NUM_TIPOS = {
    figura: { T: "Figura", art: "la", pl: "figuras" },
    tabla: { T: "Tabla", art: "la", pl: "tablas" },
    ejemplo: { T: "Ejemplo", art: "el", pl: "ejemplos" }
  };
  var NUM_EN = { figure: "figura", table: "tabla", example: "ejemplo" };
  var RE_NUM_CAP = /^(Figura|Tabla|Ejemplo|Figure|Table|Example)\s+(\d+)(?:\.(\d+))?/i;
  var RE_NUM_PROSA = /^(Figura|Tabla|Ejemplo|Figure|Table|Example)\s+\d+(\.\d+)?\s+(muestra|presenta|indica|resume|contiene|ilustra|se|es|son|shows|presents|is|are|lists)\b/i;
  var RE_NUM_SEC = /^(?:T[1-4]\.?\s+)?(Progresión|Propósito|Unidad|Submódulo)\s+(\d+)\b/i;
  var RE_NUM_REF = new RegExp("(^|[^" + L + "])(figura|tabla|ejemplo|figure|table|example)s?\\s+(\\d+)\\.(\\d+)", "gi");

  function revisarNumeracion(pars, nombreArchivo) {
    var mf = /(Progresión|Propósito|Unidad|Submódulo)(\d+)/i.exec(nombreArchivo || "");
    var sec = mf ? { nombre: mf[1].toLowerCase(), n: +mf[2] } : null;
    var ult = {}, existen = {}, marcas = [], refs = [];
    var resumen = { figura: [], tabla: [], ejemplo: [] };

    pars.forEach(function (p, i) {
      var t = p.t;
      if (!t || p.tipo === "DE" || p.tipo === "REFERENCIA" || p.tipo === "FICHA") return;
      var ms = RE_NUM_SEC.exec(t);
      if (ms && t.length < 80) { sec = { nombre: ms[1].toLowerCase(), n: +ms[2] }; return; }

      var mc = RE_NUM_CAP.exec(t);
      if (mc && t.length < 300 && !RE_NUM_PROSA.test(t)) {
        var k = mc[1].toLowerCase(); k = NUM_EN[k] || k; var info = NUM_TIPOS[k];
        var a = +mc[2], b = mc[3] !== undefined ? +mc[3] : null;
        var etiqueta = b === null ? String(a) : a + "." + b;
        var off = p.txt.indexOf(mc[0]); if (off < 0) off = 0;
        var add = function (c) { marcas.push({ i: i, off: off, len: mc[0].length, cat: C.NUM, k: k, comentario: c }); };
        resumen[k].push(etiqueta);
        if (b === null) {
          add("«" + mc[0] + "» debe numerarse con el formato " + info.T + " #.# (número de " +
              (sec ? sec.nombre : "progresión o propósito") + " y número de " + k + ").");
          return;
        }
        existen[k + " " + etiqueta] = true;
        if (sec && a !== sec.n) { add("Está en " + sec.nombre + " " + sec.n + ": la numeración debería ser " + sec.n + ".x, no " + etiqueta + "."); return; }
        var clave = k + "|" + a, prev = ult[clave];
        if (prev === undefined) {
          if (b !== 1) add("La numeración de " + info.pl + " " + a + ".x empieza en " + etiqueta + "; debería empezar en " + a + ".1.");
        } else if (b === prev) add(info.T + " " + etiqueta + " repetida: ya hay otra con ese número.");
        else if (b < prev) add(info.T + " " + etiqueta + " fuera de orden: aparece después de " + a + "." + prev + ".");
        else if (b > prev + 1) add("Salto en la numeración: después de " + a + "." + prev + " sigue " + etiqueta +
          " (falta " + a + "." + (prev + 1) + (b - prev > 2 ? " a " + a + "." + (b - 1) : "") + ").");
        ult[clave] = Math.max(prev || 0, b);
        return;
      }
      todas(RE_NUM_REF, p.txt).forEach(function (m) {
        var kr = m[2].toLowerCase(); kr = NUM_EN[kr] || kr;
        refs.push({ i: i, off: m.index + m[1].length, len: m[0].length - m[1].length, k: kr, etiqueta: m[3] + "." + m[4] });
      });
    });

    refs.forEach(function (r) {
      if (existen[r.k + " " + r.etiqueta]) return;
      marcas.push({ i: r.i, off: r.off, len: r.len, cat: C.NUM, k: r.k,
        comentario: "Se menciona " + NUM_TIPOS[r.k].art + " " + r.k + " " + r.etiqueta + ", pero no existe en el documento." });
    });
    return { resumen: resumen, marcas: marcas };
  }


  /* ---------- Corrector de numeración (v3.1) ----------
   * Propone el número correcto de cada pie (Figura/Tabla/Ejemplo N.k, en orden dentro de la
   * progresión o propósito) y actualiza las menciones del texto que apuntaban al número viejo.
   * Devuelve [{i, off, len, de, a, k, tipo: "pie"|"mencion", ctx}]. */
  var RE_PIE_NUM = /^(Figura|Tabla|Ejemplo|Fig\.)\s*(\d+|#)(?:\.\s?(\d+|#))?/i;
  var RE_PIE_NUM_ANTES = /^((\d+|#)\.\s?(\d+|#))\.?\s+(FIGURA|TABLA|Figura|Tabla)\b/;   // «5.2 TABLA DE LAS REGLAS»
  var RE_PIE_PROSA = /^(Figura|Tabla|Ejemplo)\s+[\d#]+(\.[\d#]+)?\s+(muestra|presenta|indica|resume|contiene|ilustra|se|es|son)\b/i;
  function planNumeracion(pars, nombreArchivo) {
    var ag = identificarAgrupacion(pars, nombreArchivo), n = ag.n && /^\d+$/.test(ag.n) ? +ag.n : null;
    var cont = {}, mapa = {}, cambios = [], pies = {};
    function ctx(txt, off, len) { return txt.slice(Math.max(0, off - 30), off + len + 40); }
    pars.forEach(function (p, i) {
      var t = p.t;
      if (!t || p.tipo === "REFERENCIA" || p.tipo === "FICHA") return;
      var ms = RE_NUM_SEC.exec(t);
      if (ms && t.length < 80) { n = +ms[2]; cont = {}; return; }
      if (p.tipo === "DE") return;
      var mc = RE_PIE_NUM.exec(t), ma = !mc && RE_PIE_NUM_ANTES.exec(t), k, viejo, off;
      if (mc) {
        if (t.length > 300 || RE_PIE_PROSA.test(t) || mc[3] === undefined) return;   // «Tabla 1» suelto: lo comenta la revisión
        k = mc[1].toLowerCase(); k = k === "fig." ? "figura" : k;
        viejo = mc[0].slice(mc[0].search(/[\d#]/));
        off = p.txt.indexOf(mc[0]); if (off < 0) return; off += mc[0].length - viejo.length;
      } else if (ma && t.length < 300) {
        k = ma[4].toLowerCase(); viejo = ma[1];
        off = p.txt.indexOf(ma[1]); if (off < 0) return;
      } else return;
      var ma2 = /^(\d+|#)/.exec(viejo);
      if (n === null && /^\d+$/.test(ma2[1])) n = +ma2[1];
      if (n === null) return;
      cont[k] = (cont[k] || 0) + 1;
      var nuevo = n + "." + cont[k];
      pies[i] = true;
      var limpio = viejo.replace(/\s/g, "");
      if (/^\d+\.\d+$/.test(limpio) && !((k + "|" + limpio) in mapa)) mapa[k + "|" + limpio] = nuevo;
      if (viejo !== nuevo) cambios.push({ i: i, off: off, len: viejo.length, de: viejo, a: nuevo, k: k, tipo: "pie", ctx: ctx(p.txt, off, viejo.length) });
    });
    pars.forEach(function (p, i) {
      if (!p.t || pies[i] || p.tipo === "REFERENCIA" || p.tipo === "FICHA") return;
      todas(RE_NUM_REF, p.txt).forEach(function (m) {
        var k = m[2].toLowerCase(); k = NUM_EN[k] || k;
        var viejo = m[3] + "." + m[4], nuevo = mapa[k + "|" + viejo];
        if (!nuevo || nuevo === viejo) return;
        var off = m.index + m[0].length - viejo.length;
        cambios.push({ i: i, off: off, len: viejo.length, de: viejo, a: nuevo, k: k, tipo: "mencion", ctx: ctx(p.txt, off, viejo.length) });
      });
    });
    cambios.sort(function (x, y) { return x.i - y.i || x.off - y.off; });
    return cambios;
  }

  /* ---------- Pie de figura: «FIGURA #.#. Título» (v3.1, automático) ---------- */
  function formatoPieFigura(txt) {
    if (RE_PIE_PROSA.test(txt.trim())) return null;
    var m = /^(\s*)(Figura|FIGURA|figura|Fig\.|FIG\.)\s*([\d#]+\.[\d#]+)\s*(?:[.:\-–—]\s*|\s+)(?=\S)/.exec(txt);
    if (!m) return null;
    var nuevo = "FIGURA " + m[3] + ". ";
    var de = m[0].slice(m[1].length);
    return de === nuevo ? null : { off: m[1].length, len: de.length, nuevo: nuevo, cat: "M1 Pie de figura: FIGURA #.#." };
  }

  /* ---------- Punto final en viñetas ----------
   * Devuelve true si el elemento de lista es una frase u oración sin punto final.
   * No toca los que terminan en . : ; ? ! … ni los que solo contienen cifras o fórmulas. */
  var RE_VINETA_MANUAL = /^[•◦▪●]\s+/;
  function necesitaPunto(t) {
    var c = t.replace(RE_VINETA_MANUAL, "").trim();
    if (!c) return false;
    if (/[.:;?!…]["”»’)\]]*$/.test(c)) return false;
    if (/[,]$/.test(c)) return false;
    if (!(new RegExp("[" + L + "]{3,}")).test(c)) return false;   // solo cifras o expresiones
    return true;
  }

  /* ==========================================================================
   * MODO INGLÉS (Inglés · Guía editorial)
   * En este modo no se aplican las reglas del español.
   * ========================================================================== */
  var EN_STOP = /\b(the|and|of|to|in|is|are|with|for|your|you|this|that|a|an|it|on)\b/gi;
  function esIngles(t) { return contar(EN_STOP, t) >= 3; }

  var EN_EXCL_DIALOGO = "|example|note|answer|answers|source|fuente|nota|instructions|title|diseño|de|hint|tip|key|model|option|step|question|exercise|activity|actividad|ejemplo|reading|listening|writing|speaking|vocabulary|grammar|remember|vocabulario|link|enlace|audio|track|figure|table|figura|tabla|solution|warning|advertencia|correct|incorrect|correcto|incorrecto|sources|referencias|references|";
  var EN_EXTRANJERISMOS = ["deja vu", "cafe", "cliche", "doppelganger", "per se", "status quo", "ad hoc", "vice versa", "faux pas", "bon appetit", "a la carte", "alter ego", "bona fide", "de facto", "in situ", "et al"];

  var EN_REGLAS = [
    { cat: C.ENN, re: /(^|[^\w.,:\/$#\-–—])(?<!(?:to|[–—]) ?)(?<!(?:page|unit|chapter|exercise|activity|figure|table|example|level|lesson|step|part|section|grade|number|track|audio|question|item|module|block|phase|fase|actividad|figura|tabla|ejemplo|no\.|p\.|pp\.) )([1-9]|10)(?![\w.,:%°\/\-–—]|\s?[–—]|\s?to\s+\d|\s?(?:%|°|cm|mm|km|kg|m|g|s|h|min|a\.m\.|p\.m\.|am|pm)\b)/gi, grupo: 2,
      comentario: "Del uno al diez, con letra (Write four sentences), salvo que la naturaleza del texto exija cifras." },
    { cat: C.ENN, re: /\b([1-9])(st|nd|rd|th)\b/g,
      comentario: "Del primero al noveno, con letra (first, third, ninth). Desde el décimo, con cifras y sin superíndice (10th, 21st)." },
    { cat: C.ENN, re: /(^|[^\d,.])(\d+,\d{1,2})(?![\d,])/g, grupo: 2,
      comentario: "En inglés, el separador decimal es el punto y el de miles, la coma (3.5; 1,000)." },
    { cat: C.ENN, re: /(^|[^\d.,])(\d{1,3}(?:\.\d{3})+)(?![\d.,])/g, grupo: 2,
      comentario: "En inglés, el separador de miles es la coma y el decimal, el punto (1,000; 3.5)." },
    { cat: C.ENP, re: /(\d|[ap]\.m\.)\s*[–—\-]\s*\d/g,
      comentario: "Los rangos se expresan con to, no con guion: 5 to 10 lines; 6:00 a.m. to 6:00 p.m." },
    { cat: C.ENP, re: /\s[–—]\s|[A-Za-z]—[A-Za-z]/g,
      comentario: "En inglés, los guiones solo unen los elementos de palabras compuestas (a baker-owner). No uses raya ni guion medio en el texto." },
    { cat: C.ENP, re: /\b[A-Za-z]+, (?:[A-Za-z]+ )?[A-Za-z]+( and| or) [A-Za-z]+/g, grupo: 1,
      comentario: "Didacteca usa la coma de Oxford antes de la conjunción final: but, at, of, and in." },
    { cat: C.ENP, re: /[“"][\w'\-]+[,.]?[”"]\s*,?\s*(?:and\s+|or\s+)?[“"][\w'\-]+/g,
      comentario: "Las comillas no sirven para dar énfasis; su uso responde a una función sintáctica. Correcto: Write a paragraph with but, at, of, and in." },
    { cat: C.ENP, re: /(^|[.!?]\s+)(Therefore|However|Moreover|Furthermore|Consequently|Nevertheless|Meanwhile|Finally|Additionally|In addition|For example|For instance|In conclusion|In fact|On the other hand|Firstly|Secondly|Lastly)(?=\s+[A-Za-z])/g, grupo: 2,
      comentario: "Después de una palabra o frase introductoria va coma: Therefore, I plan to quit smoking." },
    { cat: C.ENM, re: /(^|[^A-Za-z'])(monday|tuesday|wednesday|thursday|friday|saturday|sunday|january|february|april|june|july|september|october|november|december|english|spanish|french|german|italian|portuguese|chinese|japanese|mexican|american|european|african|asian|british|latin american|christmas|easter|thanksgiving|halloween|independence day|bible|koran|quran|talmud|cold war|world war|great depression|arab spring)(?![A-Za-z])/g, grupo: 2, mayus: true,
      comentario: "En inglés llevan mayúscula los días, meses, idiomas, nacionalidades y grupos étnicos, festividades, textos sagrados y periodos o acontecimientos históricos (Monday, English, Christmas, the Bible, Cold War)." }
  ];

  var RE_EN_DIALOGO = /^([A-Za-zÁÉÍÓÚáéíóúÑñ]+):\s+(\S)/;
  var RE_EN_SUSCRIPCION = /(nytimes\.com|theguardian\.com|wsj\.com|washingtonpost\.com|ft\.com|economist\.com|newyorker\.com|bloomberg\.com|The New York Times|The Guardian|The Wall Street Journal|The Washington Post|Financial Times|The Economist)/;
  var EN_MENORES = "|a|an|the|and|but|or|nor|for|so|yet|at|by|in|of|on|to|up|as|off|per|via|vs|";

  function marcasIngles(txt, t, tipo) {
    var out = [];
    EN_REGLAS.forEach(function (r) {
      todas(r.re, txt).forEach(function (m) {
        var g = r.grupo ? m[r.grupo] : m[0];
        if (!g) return;
        var off = r.grupo ? m.index + m[0].indexOf(g, r.grupo === 1 ? 0 : m[1] ? m[1].length : 0) : m.index;
        out.push({ off: off, len: g.length, cat: r.cat, comentario: r.comentario, mayus: !!r.mayus });
      });
    });
    // Ordinales desde 10: sin superíndice (se comprueba el formato)
    todas(/\b(\d{2,})(st|nd|rd|th)\b/g, txt).forEach(function (m) {
      out.push({ off: m.index + m[1].length, len: m[2].length, cat: C.ENN, sup: "no",
        comentario: "Los ordinales se escriben sin superíndice: 10th, 21st." });
    });
    // Diálogos
    var md = RE_EN_DIALOGO.exec(t);
    if (md && md[1].length <= 15 && EN_EXCL_DIALOGO.indexOf("|" + md[1].toLowerCase() + "|") < 0) {
      var off0 = txt.indexOf(md[1]);
      if (md[1] !== md[1].toUpperCase()) {
        out.push({ off: off0, len: md[1].length, cat: C.ENR, comentario: "En los diálogos, el nombre del personaje va en altas y negritas: PETER: Hi, Laura." });
      } else {
        out.push({ off: off0, len: md[1].length, cat: C.ENR, negritas: true, comentario: "En los diálogos, el nombre del personaje va en negritas." });
      }
      if (md[2] !== md[2].toUpperCase()) out.push({ off: txt.indexOf(md[2], off0 + md[1].length), len: 1, cat: C.ENR, comentario: "Después de los dos puntos, el parlamento inicia con mayúscula." });
    }
    // Ejemplo: «Example» en negritas sin cursivas; el texto del ejemplo en cursivas
    var me = /\bExample:\s*/.exec(txt);
    if (me) {
      out.push({ off: me.index, len: 7, cat: C.ENR, ejemplo: "palabra", comentario: "«Example» va en negritas y sin cursivas." });
      var resto = txt.slice(me.index + me[0].length).replace(/\s+$/, "");
      if (resto) out.push({ off: me.index + me[0].length, len: Math.min(resto.length, 200), cat: C.ENR, ejemplo: "texto", comentario: "El texto del ejemplo va en cursivas." });
    }
    // Extranjerismos en cursivas
    EN_EXTRANJERISMOS.forEach(function (w) {
      todas(new RegExp("(^|[^A-Za-z])(" + w.replace(/ /g, "\\s") + ")(?![A-Za-z])", "gi"), txt).forEach(function (m) {
        out.push({ off: m.index + m[1].length, len: m[2].length, cat: C.ENT, cursiva: true, comentario: "Los extranjerismos van en cursivas y sin marcas diacríticas del idioma de origen (deja vu, cafe, cliche)." });
      });
    });
    // Acentos del español en texto explicativo en inglés
    if (tipo !== "TABLA" && !me && esIngles(t)) {
      todas(/(^|[^A-Za-zÁÉÍÓÚáéíóúÑñü])([A-Za-z]*[ÁÉÍÓÚáéíóú][A-Za-zÁÉÍÓÚáéíóúñ]*)/g, txt).forEach(function (m) {
        out.push({ off: m.index + m[1].length, len: m[2].length, cat: C.ENT,
          comentario: "En contenidos explicativos y lecturas en inglés se prescinde de la acentuación gráfica del español (Mexico). Solo se usa en oraciones de ejemplo, tablas y figuras cuando evita ambigüedad." });
      });
    }
    // Fuentes de suscripción
    if (RE_EN_SUSCRIPCION.test(txt) && (/https?:\/\/|www\./.test(txt) || /\(\d{4}\)/.test(txt))) {
      out.push(marcaPrimeraPalabra(txt, C.ENR, "Las lecturas no deben provenir de sitios con suscripción (The New York Times, The Guardian…)."));
    }
    return out;
  }

  // Título en inglés: mayúscula inicial salvo palabras menores fuera del inicio
  function marcasTituloIngles(txt, t) {
    var cuerpo = t.replace(RE.titulo, "").trim();
    if (!cuerpo || cuerpo === cuerpo.toUpperCase() || contar(/\b(the|of|and|to|in|with|for|your|a|an|how|what|my)\b/gi, cuerpo) < 1) return [];
    var palabras = cuerpo.split(/\s+/), mal = [];
    palabras.forEach(function (w, i) {
      var limpia = w.replace(/^[^A-Za-z]+|[^A-Za-z'\-]+$/g, "");
      if (!limpia) return;
      var menor = EN_MENORES.indexOf("|" + limpia.toLowerCase() + "|") >= 0;
      var esMay = limpia.charAt(0) === limpia.charAt(0).toUpperCase();
      var antes = i > 0 ? palabras[i - 1] : "";
      var tras2p = /:$/.test(antes);
      if (i === 0 || tras2p) { if (!esMay) mal.push(limpia); }
      else if (menor) { if (esMay) mal.push(limpia); }
      else if (!esMay) mal.push(limpia);
    });
    if (!mal.length) return [];
    return [marcaPrimeraPalabra(txt, C.ENM, "Título en inglés: mayúscula inicial en cada palabra, salvo artículos, preposiciones y conjunciones de tres letras o menos fuera del inicio (The Art of Being a Shadow). Revisa: " + mal.join(", ") + ".")];
  }

  // Párrafo en inglés: solo extensión y oraciones largas
  function marcasParrafoIngles(txt, t) {
    var out = [];
    if (t.length > 650) {
      var n = Math.ceil(t.length / CONFIG.CARACTERES_POR_RENGLON);
      if (n > CONFIG.MAX_RENGLONES) out.push(marcaPrimeraPalabra(txt, C.ENE, "Extensión saturada (≈" + n + " renglones): divide el párrafo y dosifica la información (lenguaje claro y sintético)."));
    }
    todas(RE.oracion, txt).forEach(function (m) {
      var np = contar(RE.palabra, m[0]);
      if (np > 45) {
        var sTrim = m[0].trim(), off = m.index + (m[0].length - m[0].replace(/^\s+/, "").length);
        out.push({ off: off, len: sTrim.length, cat: C.ENE, comentario: "Oración extensa (" + np + " palabras): usa oraciones de estructura sencilla." });
      }
    });
    return out;
  }

  // Elemento de lista en inglés: sustantivos sin punto; oraciones completas con punto
  function marcaVinetaIngles(txt, t) {
    var c = t.replace(RE_VINETA_MANUAL, "").trim();
    if (!c || !/[A-Za-z]{3,}/.test(c)) return null;
    var palabras = contar(/\S+/g, c), conPunto = /\.["”')\]]*$/.test(c), cierre = /[.:;?!…,]["”')\]]*$/.test(c);
    if (!cierre && palabras >= 5) return marcaPrimeraPalabra(txt, C.ENP, "En listas, las oraciones completas llevan punto final.");
    if (conPunto && palabras <= 3) return marcaPrimeraPalabra(txt, C.ENP, "En listas, los sustantivos o grupos nominales van sin punto final.");
    return null;
  }

  function pares2(txt) { return pares(txt); }
  var EN_CORRECCIONES_PALABRAS = [
    { cat: "EN Pronombre I", palabra: true, mayusculas: false, pares: pares2("i=I|i'm=I'm|i've=I've|i'll=I'll|i'd=I'd") },
    { cat: "EN Extranjerismos sin diacríticos", palabra: true, mayusculas: true, pares: pares2(
      "café=cafe|cafés=cafes|cliché=cliche|clichés=cliches|déjà vu=deja vu|déja vu=deja vu|doppelgänger=doppelganger|" +
      "naïve=naive|façade=facade|fiancé=fiance|fiancée=fiancee|entrée=entree|protégé=protege|rôle=role|México=Mexico") }
  ];
  var EN_SIGNOS_FUERA = ["M4 Punto después de comillas de cierre", "M4 Rangos numéricos sin espacios"];
  var EN_CORRECCIONES_SIGNOS = [
    { cat: "EN Punto y coma dentro de las comillas", busca: CC + "[.,]", comodines: true, js: new RegExp(CC + "[.,]", "g"),
      cambiar: function (t) { return t.length === 2 && t.charAt(0) === CC ? t.charAt(1) + CC : t; } },
    { cat: "EN Apóstrofe recto (U+0027)", busca: "[A-Za-z][’´′][A-Za-z]", comodines: true, js: /[A-Za-z][’´′][A-Za-z]/g,
      cambiar: function (t) { return t.length === 3 ? t.charAt(0) + "'" + t.charAt(2) : t; } },
    { cat: "EN Signo de pesos sin espacio", busca: "$ [0-9]", comodines: true, js: /\$ [0-9]/g,
      cambiar: function (t) { return /^\$ \d$/.test(t) ? "$" + t.charAt(2) : t; } }
  ];

  /* ==========================================================================
   * SIGNO MENOS EN EXACTAS (v3.0)
   * En Exactas la resta y el negativo llevan signo menos (−, U+2212), no guion ni guion medio.
   * - Entre espacios, si a los lados hay una cifra o una variable de una letra: 3x – y, 4 - 2
   * - Pegado tras «…», «)» o «]» y antes de cifra o paréntesis: 0.333…–0.111…
   * - Negativo tras =, (, [, operador o coma: x = -3, (–2)
   * No se tocan los guiones dentro de palabras (físico-químico) ni los rangos de cifras pegadas (1910-1920).
   * ========================================================================== */
  var MENOS = "\u2212";
  // Operandos: cifra, paréntesis, variable de una letra o término algebraico con cifras (2ab, 3xy, x2)
  var OP_FIN = "(?:[0-9)\\]²³¹⁰⁴-⁹…π]|(?<![" + L + "])[A-Za-z]|(?<![" + L + "0-9])[A-Za-z0-9]*[0-9][A-Za-z]{1,3})";
  var OP_INI = "(?:[0-9(\\[√π]|[A-Za-z](?![" + L + "])|[A-Za-z]{1,3}[0-9])";
  var RE_MENOS = new RegExp(
    "(?<=" + OP_FIN + " )[-–](?= " + OP_INI + ")" +                       // binario con espacios
    "|(?<=[…)\\]²³])–(?=[0-9(])" +                                       // pegado tras … ) ]
    "|(?<=(?:^|[=(\\[,+×÷·<>≤≥≈])\\s?)[-–](?=" + OP_INI + ")", "g");     // negativo
  function menosEnExactas(txt) {
    return todas(RE_MENOS, txt).map(function (m) { return { off: m.index, len: 1, nuevo: MENOS }; });
  }

  /* ==========================================================================
   * ESPACIO FINO ENTRE CIFRA Y SÍMBOLO DE UNIDAD (v3.0)
   * Entre la cifra y el símbolo va ¼ de espacio de Word (U+2005): 40 °C, 5 km, 250 mL, 15 %.
   * Se cambia el espacio normal, el de no separación o el fino que ya haya. Sin espacio
   * solo se corrige «°C», «°F», «%» y «‰» (40°C, 15%), porque «2m» o «3h» pueden ser álgebra.
   * Las unidades de una sola letra mayúscula (A, V, N, J, W, K) solo con Exactas.
   * ========================================================================== */
  var ESPACIO_FINO = "\u2005";
  var UNIDADES = ["km/h", "m/s", "kWh", "km²", "m²", "m³", "cm²", "cm³", "mm²", "kHz", "MHz", "GHz", "kPa", "mol",
    "min", "kg", "mg", "µg", "km", "cm", "mm", "µm", "nm", "mL", "ml", "dL", "cL", "ha", "ms", "kJ", "kW", "Hz", "Pa",
    "KB", "MB", "GB", "TB", "dB", "°C", "°F", "%", "‰", "m", "g", "s", "h", "L"];
  var UNIDADES_EX = ["A", "V", "N", "J", "W", "K"];
  function reUnidades(lista) {
    var u = lista.slice().sort(function (a, b) { return b.length - a.length; })
      .map(function (x) { return x.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&"); }).join("|");
    // v3.1: el grupo 4 captura un exponente pegado («25 m2»); el motor solo lo acepta si está en superíndice
    return new RegExp("(?<![" + L + "0-9.,])(\\d+(?:[.,]\\d+)*)([ \\u00A0\\u2009\\u202F]|(?=°[CF]|%|‰))(" + u + ")(\\d{0,2})(?![" + L + "0-9²³/])", "g");
  }
  var RE_UNIDAD = reUnidades(UNIDADES), RE_UNIDAD_EX = reUnidades(UNIDADES.concat(UNIDADES_EX));
  // v3.1: cada caso dice dónde está la unidad (uOff, uLen) y, si la sigue una cifra, dónde (supOff, supLen),
  // para que el motor compruebe el formato: una unidad de una letra en cursiva es una variable («2 m + 3 n»)
  // y «25 m2» solo es metro cuadrado si el 2 está en superíndice.
  function espaciosUnidades(txt, exactas) {
    var out = [];
    todas(exactas ? RE_UNIDAD_EX : RE_UNIDAD, txt).forEach(function (m) {
      var unaLetra = m[3].length === 1 && /[A-Za-z]/.test(m[3]);
      var fin = m.index + m[0].length;
      if (unaLetra) {
        // Contexto algebraico: «2 m + 3 n», «3 n + 2 m», «2 m − n»
        if (/^\s*[+\-−×·=<>≤≥]\s*(?:\d+(?:[.,]\d+)?\s*)?[A-Za-z](?![A-Za-z])/.test(txt.slice(fin))) return;
        if (/(?:^|[^A-Za-z0-9])[A-Za-z]\s*[+\-−×·=<>≤≥]\s*$/.test(txt.slice(0, m.index))) return;   // «3 n + 2 m»
      }
      var len = m[1].length + m[2].length + m[3].length;
      var it = { off: m.index, len: len, nuevo: m[1] + ESPACIO_FINO + m[3], uOff: m.index + m[1].length + m[2].length, uLen: m[3].length, unaLetra: unaLetra };
      if (m[4]) { it.supOff = it.uOff + it.uLen; it.supLen = m[4].length; }
      if (it.nuevo === txt.substr(it.off, it.len)) return;
      out.push(it);
    });
    return out;
  }

  /* ==========================================================================
   * NÚMEROS CON LETRA → CIFRAS
   * No se tocan: uno/una/un, el número al inicio de oración o pegado a una viñeta,
   * los títulos, las citas entre comillas ni los nombres propios (Cinco de Mayo).
   * ========================================================================== */
  var NUM_VAL = {
    dos: 2, tres: 3, cuatro: 4, cinco: 5, seis: 6, siete: 7, ocho: 8, nueve: 9,
    diez: 10, once: 11, doce: 12, trece: 13, catorce: 14, quince: 15,
    "dieciséis": 16, dieciseis: 16, diecisiete: 17, dieciocho: 18, diecinueve: 19,
    veinte: 20, "veintiún": 21, veintiuno: 21, veintiuna: 21, "veintidós": 22, veintidos: 22, "veintitrés": 23, veintitres: 23,
    veinticuatro: 24, veinticinco: 25, "veintiséis": 26, veintiseis: 26, veintisiete: 27, veintiocho: 28, veintinueve: 29,
    treinta: 30, cuarenta: 40, cincuenta: 50, sesenta: 60, setenta: 70, ochenta: 80, noventa: 90,
    cien: 100, ciento: 100, doscientos: 200, doscientas: 200, trescientos: 300, trescientas: 300,
    cuatrocientos: 400, cuatrocientas: 400, quinientos: 500, quinientas: 500, seiscientos: 600, seiscientas: 600,
    setecientos: 700, setecientas: 700, ochocientos: 800, ochocientas: 800, novecientos: 900, novecientas: 900,
    mil: 1000
  };
  // «un», «uno» y «una» solo cuentan dentro de un compuesto (treinta y un, cuarenta y una…)
  var NUM_UNO = { un: 1, uno: 1, una: 1 };
  var NUM_PAL = Object.keys(NUM_VAL).concat(Object.keys(NUM_UNO)).sort(function (a, b) { return b.length - a.length; }).join("|");
  var RE_NUM_LETRA = new RegExp("(^|[^" + L + "])((?:" + NUM_PAL + ")(?:\\s+(?:y\\s+)?(?:" + NUM_PAL + "))*)(?![" + L + "])", "gi");

  function valorNumero(frase) {
    var toks = frase.toLowerCase().split(/\s+/), total = 0, actual = 0, ultimo = Infinity, previoY = false;
    for (var i = 0; i < toks.length; i++) {
      var t = toks[i];
      if (t === "y") {
        // «y» solo entre decena (30-90) y unidad
        if (!(ultimo >= 30 && ultimo <= 90 && ultimo % 10 === 0)) return null;
        previoY = true; continue;
      }
      var v = NUM_VAL[t] !== undefined ? NUM_VAL[t] : NUM_UNO[t];
      if (v === undefined) return null;
      if (v === 1 && !previoY && !(i > 0 && toks[i - 1] !== "y" && false)) {
        if (!previoY) return null;   // «un/uno/una» sueltos no se convierten
      }
      if (previoY && !(v >= 1 && v <= 9)) return null;
      if (!previoY && ultimo >= 30 && ultimo <= 90 && ultimo % 10 === 0 && v < 10 && actual % 100 !== 0) return null; // «treinta dos»
      previoY = false;
      if (v === 1000) { actual = (actual || 1) * 1000; total += actual; actual = 0; ultimo = 1000; continue; }
      if (v >= ultimo && ultimo !== 1000) return null;    // orden descendente: dos tres, diez cinco…
      if (t === "cien" && i < toks.length - 1 && toks[i + 1] !== "mil") return null; // «cien veinte» no; es «ciento veinte»
      actual += v; ultimo = v;
    }
    if (previoY) return null;
    var n = total + actual;
    if (toks.length === 1 && (toks[0] === "mil" || toks[0] === "cien")) return null; // «mil veces», «cien por ciento»: se dejan
    return n >= 2 ? n : null;
  }

  // Devuelve [{off, len, cifra}] para un párrafo (txt) que no sea título
  function numerosEnLetra(txt, esVineta) {
    var out = [];
    todas(RE_NUM_LETRA, txt).forEach(function (m) {
      var frase = m[2], off = m.index + m[1].length;
      var v = valorNumero(frase.replace(/\s+/g, " "));
      if (v === null) return;
      // Nombre propio: mayúscula fuera del inicio de oración
      var antes = txt.slice(0, off);
      var inicio = /^\s*(?:\d+[.)]\s+|[a-zA-Z][.)]\s+|[•◦▪●\-–—]\s*)?$/.test(antes) || /[.!?…:]["”»)]?\s+$/.test(antes) || /[¿¡(]\s*$/.test(antes);
      if (inicio) return;                                         // inicio de oración o pegado a una viñeta
      if (/^[A-ZÁÉÍÓÚÑ]/.test(frase)) return;                      // nombre propio (Cinco de Mayo, Los Tres Reyes)
      var abiertas = (antes.match(/[“«]/g) || []).length - (antes.match(/[”»]/g) || []).length;
      var rectas = (antes.match(/"/g) || []).length % 2;
      if (abiertas > 0 || rectas) return;                          // dentro de una cita
      var cifra = v >= 10000 ? String(v).replace(/\B(?=(\d{3})+(?!\d))/g, " ") : String(v);
      out.push({ off: off, len: frase.length, cifra: cifra });
    });
    return out;
  }

  /* ==========================================================================
   * CITAS Y REFERENCIAS HUÉRFANAS (APA)
   * Clave de cada obra: primer apellido (o primera palabra del autor) + año.
   * ========================================================================== */
  var ANIO = "(\\d{4}[a-z]?|s\\.\\s?f\\.|n\\.d\\.)";
  var MAY = "A-ZÁÉÍÓÚÑ";
  var RE_PAREN = /\(([^()]*?(?:\d{4}[a-z]?|s\.\s?f\.|n\.d\.)[^()]*)\)/g;
  var RE_NARRATIVA = new RegExp("((?:[" + MAY + "][" + L + "'\\-]+)(?:\\s+(?:(?:de|del|la|las|los|y|e|&)\\s+)?[" + MAY + "][" + L + "'\\-]+){0,5})(\\s+et\\s+al\\.)?\\s*\\(" + ANIO + "(?:,\\s*pp?\\.\\s*[\\d–\\-]+)?\\)", "g");
  var IGNORAR_AUTOR = /^(elaboración|elaboracion|fuente|ver|véase|cfr|p|pp|tabla|figura|cap|vol|no|núm|siglo|años?|entre|desde|hacia|en|de|del|la|el|los|las|y|o|a|fig|art|apud|cit)$/i;

  function normAnio(a) { a = a.replace(/\s+/g, "").toLowerCase(); return a === "n.d." ? "s.f." : a; }
  function claveCita(autor, anio) {
    var w = (autor.match(new RegExp("[" + MAY + "][" + L + "'\\-]+")) || [""])[0];
    return normaliza(w) + "|" + normAnio(anio);
  }

  // Citas de un párrafo: [{off, len, clave, etiqueta}]
  function citasEn(txt) {
    var out = [], usados = [];
    todas(RE_PAREN, txt).forEach(function (m) {
      var dentro = m[1], base = m.index + 1, pos = 0;
      dentro.split(";").forEach(function (parte) {
        var ini = dentro.indexOf(parte, pos); pos = ini + parte.length;
        var mm = new RegExp("^\\s*(.*?[" + L + "].*?)(?:\\s+et\\s+al\\.)?\\s*,\\s*" + ANIO + "(?:\\s*,.*)?\\s*$").exec(parte);
        if (!mm) return;
        var autor = mm[1].trim();
        if (/^(elaboración propia|elaboracion propia)/i.test(autor) || IGNORAR_AUTOR.test(autor.split(/\s+/)[0])) return;
        if (!new RegExp("^[" + MAY + "]").test(autor) || /^[IVXLCDM]+$/.test(autor.split(/\s+/)[0])) return;
        var o = base + ini + parte.indexOf(autor);
        out.push({ off: o, len: parte.trim().length - (parte.trim().indexOf(autor)), clave: claveCita(autor, mm[2]), etiqueta: autor + ", " + mm[2] });
        usados.push([m.index, m.index + m[0].length]);
      });
    });
    todas(RE_NARRATIVA, txt).forEach(function (m) {
      if (usados.some(function (u) { return m.index >= u[0] && m.index < u[1]; })) return;
      var autor = m[1];
      // quitar palabras de inicio de oración que no son autor (Según García → García)
      var partes = autor.split(/\s+/);
      while (partes.length > 1 && IGNORAR_AUTOR.test(partes[0]) || partes.length > 1 && /^(Según|Como|Para|De|En|Por|Así|Asimismo|Además|Sin|Con|Ante|Tras|Desde|According|As)$/.test(partes[0])) partes.shift();
      autor = partes.join(" ");
      if (IGNORAR_AUTOR.test(partes[0]) || /^[IVXLCDM]+$/.test(partes[0]) || /^(Siglo|Capítulo|Unidad|Bloque|Progresión|Propósito)$/i.test(partes[0])) return;
      var off = m.index + m[0].indexOf(autor);
      out.push({ off: off, len: m.index + m[0].length - off, clave: claveCita(autor, m[3]), etiqueta: autor + " (" + m[3] + ")" });
    });
    return out;
  }

  // Línea de «Fuente: Apellido, año; Apellido, año.»
  function citasDeFuente(txt) {
    var m = /^\s*Fuentes?\s*:\s*/i.exec(txt);
    if (!m) return [];
    var out = [], cuerpo = txt.slice(m[0].length), base = m[0].length, pos = 0;
    cuerpo.split(";").forEach(function (parte) {
      var ini = cuerpo.indexOf(parte, pos); pos = ini + parte.length;
      var mm = new RegExp("^\\s*(.*?)\\s*,\\s*" + ANIO + "\\.?\\s*$").exec(parte);
      if (!mm) return;
      var autor = mm[1].replace(/^(elaboraci[oó]n propia\s+)?(con base en|a partir de|basad[oa] en)\s+/i, "").trim();
      if (/^elaboraci[oó]n propia$/i.test(autor)) return;
      if (!new RegExp("^[" + MAY + "]").test(autor)) return;
      out.push({ off: base + ini + parte.indexOf(autor), len: autor.length, clave: claveCita(autor, mm[2]), etiqueta: autor + ", " + mm[2] });
    });
    return out;
  }

  function claveReferencia(t) {
    var a = new RegExp("\\(" + ANIO + "[^)]*\\)").exec(t);
    if (!a) return null;
    var autor = t.slice(0, a.index);
    if (!new RegExp("[" + MAY + "]").test(autor)) return null;
    return claveCita(autor, a[1]);
  }

  // pars: [{t, txt, tipo}] → { marcas: [{i, off, len, comentario}], resumen }
  function citasHuerfanas(pars, ingles) {
    var citas = [], refs = [], marcas = [];
    pars.forEach(function (p, i) {
      if (!p.t || p.tipo === "DE" || p.tipo === "TITULO" || p.tipo === "FICHA") return;
      if (p.tipo === "REFERENCIA") {
        var k = claveReferencia(p.t);
        if (k) refs.push({ i: i, clave: k, txt: p.txt });
        return;
      }
      var lst = p.tipo === "FUENTE" ? citasDeFuente(p.txt) : citasEn(p.txt);
      lst.forEach(function (c) { c.i = i; citas.push(c); });
    });
    var resumen = { citas: citas.length, referencias: refs.length, citasSinRef: 0, refsSinCita: 0, sinSeccion: !refs.length };
    if (!refs.length) return { marcas: marcas, resumen: resumen };
    var claveRef = {}, apellidoRef = {};
    refs.forEach(function (r) { claveRef[r.clave] = true; var ap = r.clave.split("|")[0]; (apellidoRef[ap] = apellidoRef[ap] || []).push(r.clave.split("|")[1]); });
    var citadas = {};
    citas.forEach(function (c) {
      citadas[c.clave] = true;
      if (claveRef[c.clave]) return;
      var ap = c.clave.split("|")[0], otros = apellidoRef[ap];
      resumen.citasSinRef++;
      marcas.push({ i: c.i, off: c.off, len: c.len, comentario: "Cita sin referencia: no hay una entrada para «" + c.etiqueta + "» en las referencias." +
        (otros ? " Hay una del mismo autor con año " + otros.join(", ") + ": revisa el año." : "") });
    });
    refs.forEach(function (r) {
      if (citadas[r.clave]) return;
      resumen.refsSinCita++;
      var m = /\S+/.exec(r.txt);
      marcas.push({ i: r.i, off: m ? m.index : 0, len: m ? m[0].length : 0, comentario: "Referencia sin citar: esta obra no se cita en el texto (ni en las líneas de «Fuente:»)." });
    });
    return { marcas: marcas, resumen: resumen };
  }


  /* ==========================================================================
   * REVISIÓN DE LA LISTA DE REFERENCIAS (APA, estilo de la casa)
   * Solo comentarios. Estilo de la casa: (s.f.), «&» entre autores, [Imagen].
   * ========================================================================== */
  var SITIOS_TYPO = [
    [/Wikipedia\s+Commons/g, "Wikimedia Commons"],
    [/Shut+e?t?r+s?tock|Shuterstock|Shutterstok|Shuttestock|Shuttertsock/g, "Shutterstock", /^Shutterstock$/],
    [/Wiki?meda\s+Commons|Wikimedia\s+Comons/g, "Wikimedia Commons"],
    [/Freepick|Free\s?pik(?=[.\s])/g, "Freepik", /^Freepik$/],
    [/Pexel(?=[.\s])|Pexles/g, "Pexels"],
    [/Pixaby|Pixbay/g, "Pixabay"]
  ];
  var RE_RASTREO = /[?&#](?:trackingId|fromView|utm_[a-z]+|uselang|fbclid|gclid|cnvx)=|#:~:text=/;

  // pars: [{t, txt, tipo}] → [{i, off, len, comentario}]
  function revisarListaRefs(pars) {
    var marcas = [];
    function marca(i, off, len, c) { marcas.push({ i: i, off: off, len: Math.max(1, len), comentario: c }); }
    pars.forEach(function (p, i) {
      if (p.tipo !== "REFERENCIA" && p.tipo !== "FICHA") return;
      var t = p.txt;
      if (!t || !/\S/.test(t)) return;
      var urlIni = t.search(/https?:\/\//); if (urlIni < 0) urlIni = t.length;
      var anio = /\((\d{4}[a-z]?(?:,[^)]{0,30})?|s\.\s?f\.|n\.\s?d\.)\)/.exec(t);
      // Nombres de sitios mal escritos
      SITIOS_TYPO.forEach(function (st) {
        todas(new RegExp(st[0].source, "g"), t.slice(0, urlIni)).forEach(function (m) {
          if (st[2] && st[2].test(m[0])) return;
          marca(i, m.index, m[0].length, "Nombre del sitio: se escribe «" + st[1] + "».");
        });
      });
      // Sin fecha: estilo de la casa (s.f.)
      todas(/\(s\.\s+f\.\)|\(n\.\s?d\.\)|\(sin fecha\)|\(S\.\s?f\.\)/g, t).forEach(function (m) {
        marca(i, m.index, m[0].length, "Sin fecha: escribe «(s.f.)».");
      });
      if (anio) {
        var aut = t.slice(0, anio.index);
        // « y » entre autores → «&»
        todas(/([A-ZÁÉÍÓÚÑ]\.)\s+y\s+(?=[A-ZÁÉÍÓÚÑ][a-záéíóúñ'\-]+,)/g, aut).forEach(function (m) {
          var o = m.index + m[1].length;
          marca(i, o, m[0].length - m[1].length, "Entre el penúltimo y el último autor va «&», no «y».");
        });
        // Autor sin punto antes del año: «Autor (2021)»
        if (/[A-Za-záéíóúñÁÉÍÓÚÑ0-9)]\s*$/.test(aut) && aut.trim() && !/\.\s*$/.test(aut) && !/^[\d.\s]+$/.test(aut)) {
          var fin = aut.replace(/\s+$/, "").length, ini = aut.slice(0, fin).search(/\S+$/);
          marca(i, ini, fin - ini, "Falta el punto después del autor: «Autor. (año).»");
        }
        // Falta el punto después del año
        var tras = anio.index + anio[0].length;
        if (/^\s+[A-ZÁÉÍÓÚÑ¿¡"«*]/.test(t.slice(tras))) marca(i, anio.index, anio[0].length, "Falta el punto después de la fecha: «(año).»");
      }
      // Punto antes del corchete: «Título. [Imagen]»
      todas(/[A-Za-záéíóúñÁÉÍÓÚÑ0-9)»"]\.\s*\[[^\]]{2,30}\]/g, t.slice(0, urlIni)).forEach(function (m) {
        var o = m.index + 1;
        marca(i, o, m[0].length - 1, "Quita el punto antes del corchete: «Título [Imagen].»");
      });
      // Dominio en lugar del nombre del sitio: «www.ejemplo.com.», «pxhere.com.»
      todas(/(^|\s)((?:www\.)?[a-z0-9-]+(?:\.[a-z0-9-]+)*\.(?:com|org|net|edu|gob|mx|es|info)(?:\.[a-z]{2})?)\.(?=\s|$)/g, t.slice(0, urlIni)).forEach(function (m) {
        marca(i, m.index + m[1].length, m[2].length, "Escribe el nombre del sitio, no su dominio (por ejemplo, «PxHere», no «pxhere.com»).");
      });
      // Título copiado tal cual de la página
      todas(/(?:^|[\s.:])((?:Fotos?|Im[aá]gen(?:es)?|Vectore?s?|Ilustraci[oó]n(?:es)?)\s+(?:gratis|premium|de stock)\b|\b(?:por|by)\s+\S+\s+(?:en|on)\s+DeviantArt\b|\b\d{3,5}\s?[x×]\s?\d{3,5}\b)/gi, t.slice(0, urlIni)).forEach(function (m) {
        marca(i, m.index + m[0].indexOf(m[1]), m[1].length, "El título parece copiado de la página (etiquetas, «Imagen gratis», medidas o «por… en DeviantArt»): escribe el título de la obra.");
      });
      // Descripción en minúscula
      todas(/\[(imagen|fotografía|ilustración|infografía|video|vídeo|mapa|gráfica|pintura)\]/g, t).forEach(function (m) {
        marca(i, m.index, m[0].length, "La descripción va con mayúscula inicial: «[" + m[1].charAt(0).toUpperCase() + m[1].slice(1) + "]».");
      });
      // Dobles espacios (se marca la palabra anterior, los espacios y la siguiente)
      todas(/\S+( {2,})\S+/g, t.slice(0, urlIni)).forEach(function (m) {
        marca(i, m.index, m[0].length, "Hay dos o más espacios seguidos.");
      });
      // URL
      var url = t.slice(urlIni);
      if (url) {
        if (RE_RASTREO.test(url)) {
          var u = /\S+/.exec(url);
          marca(i, urlIni, u ? u[0].length : 8, "Quita los parámetros de rastreo de la URL (trackingId, fromView, utm…): deja solo la dirección de la página.");
        }
        todas(/https?:\/\/\s+\S|https?:\/\/[\w.-]*\.\s+(?:org|com|mx|es|net|gob)\b/g, url).forEach(function (m) {
          marca(i, urlIni + m.index, m[0].length, "La URL está partida por un espacio.");
        });
        if (/^\S+\.(jpe?g|png|gif|webp|bmp|avif)(?:[?#]\S*)?\s*$/i.test(url) && !/\/wiki\/(File|Archivo|Imagen|Image):/i.test(url)) {
          var ua = /\S+/.exec(url);
          marca(i, urlIni, ua[0].length, /upload\.wikimedia\.org/i.test(url) ?
            "El enlace va al archivo de la imagen: usa el de su página en Wikimedia Commons (commons.wikimedia.org/wiki/File:…)." :
            "El enlace va directo al archivo de la imagen: usa el de la página donde se publicó.");
        }
                if (/shutterstock\.com\/\w*\/?search\//i.test(url)) marca(i, urlIni, Math.min(url.length, 40), "Es un enlace de búsqueda: usa el enlace de la imagen.");
      }
    });
    return marcas;
  }

  /* Instrucción a Diseño dentro de un párrafo (v3.1): «Texto… – DISEÑO: GENERAR QR.»
   * Desde la marca hasta el final del párrafo no se corrige ni se comenta. */
  var RE_DE_EN_LINEA = /(?:^|[\s(])((?:DE|DISEÑO|Diseño)\s*[:,]|DISEÑO\s+[A-ZÁÉÍÓÚÑ]{2,})|[–—\-]\s*((?:De|de|diseño)\s*[:,])/;
  function zonasDE(txt) {
    var m = RE_DE_EN_LINEA.exec(txt || "");
    if (!m) return [];
    var ini = m.index + m[0].indexOf(m[1] || m[2]);
    // incluye la raya o el guion que separa la instrucción del texto
    var antes = /\s*[–—\-]?\s*$/.exec(txt.slice(0, ini));
    return [[antes ? antes.index : ini, txt.length]];
  }

  /* ==========================================================================
   * DOCUMENTO DE REFERENCIAS (v3.1)
   * Plantilla del equipo: Referencias › Propósito Formativo N › BIBLIOGRÁFICAS,
   * DIGITALES, HEMEROGRÁFICAS, FIGURAS, TABLAS. Alfabético en las tres primeras;
   * figuras y tablas con su número («1.8. ») en orden numérico.
   * ========================================================================== */
  var APARTADOS = [["BIB", "BIBLIOGRÁFICAS"], ["DIG", "DIGITALES"], ["HEM", "HEMEROGRÁFICAS"], ["FIG", "FIGURAS"], ["TAB", "TABLAS"]];
  var RE_AGRUPACION = /^\W*(pr[oó]p[oó]sitos?\s+formativos?|progresi[oó]n(?:\s+de\s+aprendizaje)?|unidad|subm[oó]dulo)\s+(\d+|[IVXL]+)\b/i;

  function nombreAgrupacion(tipo, n) {
    var k = normaliza(tipo).replace(/\s+de\s+aprendizaje$/, "");
    var nom = /^proposito/.test(k) ? "Propósito Formativo" : /^progresion/.test(k) ? "Progresión" : /^unidad/.test(k) ? "Unidad" : "Submódulo";
    return nom + " " + n;
  }
  // Primer título de la primera página («PROPÓSITO FORMATIVO 1»); si no, el nombre del archivo
  function identificarAgrupacion(pars, nombreArchivo) {
    var vistos = 0;
    for (var i = 0; i < pars.length && vistos < 15; i++) {
      var t = pars[i].t || "";
      if (!t) continue;
      vistos++;
      var m = RE_AGRUPACION.exec(t);
      if (m && t.length < 80) return { texto: nombreAgrupacion(m[1], m[2]), n: m[2], origen: "documento" };
    }
    var a = String(nombreArchivo || "");
    var f = /(Progresi[oó]n|Prop[oó]sito|Unidad|Subm[oó]dulo)[\s_-]*(\d+)/i.exec(a) || (/(?:^|[_\s-])PF[\s_-]*(\d+)(?=[_\s.-]|$)/i.exec(a) ? ["", "Propósito", /(?:^|[_\s-])PF[\s_-]*(\d+)/i.exec(a)[1]] : null);
    if (f) return { texto: nombreAgrupacion(f[1], f[2]), n: f[2], origen: "archivo" };
    return { texto: "Propósito Formativo [N]", n: null, origen: "" };
  }

  // Apartado de una referencia de la sección de referencias (94 % de acierto con la base del equipo)
  function clasificarReferencia(t) {
    if (/,\s*\d+\s*\(\d+[^)]*\)|\bvol\.|\bnúm\.|\bRevista\b|\bJournal\b|\bGaceta\b|\bperiódico\b|\bnewspaper\b|\bMagazine\b/i.test(t)) return "HEM";
    if (/https?:\/\/|www\./i.test(t) && !/https?:\/\/(dx\.)?doi\.org/i.test(t)) return "DIG";
    if (/doi\.org/i.test(t)) return "HEM";
    return "BIB";
  }

  function claveOrden(t) { return normaliza(String(t).replace(/^[\s\d.]+/, "")).replace(/[^a-z0-9 ]+/g, ""); }

  /* pars: [{t, txt, tipo, enTabla}] → { agrupacion, entradas: [{i, apartado, quitar, numero}], omitidas }
   *  - i: párrafo de origen; quitar: caracteres del inicio que no van («Fuente: »);
   *  - numero: «1.8» en figuras y tablas. */
  function recolectarReferencias(pars, nombreArchivo) {
    var ag = identificarAgrupacion(pars, nombreArchivo);
    var n = ag.n || "1", cont = { FIG: 0, TAB: 0 }, ultimo = null, imagenUsada = -1, entradas = [], omitidas = { elaboracion: 0, sinDatos: 0 }, vistas = {};
    pars.forEach(function (p, i) {
      var t = p.t || "";
      if (!t) return;
      var cap = RE_NUM_CAP.exec(t);
      if (cap && t.length < 300 && !RE_NUM_PROSA.test(t)) {
        var k = cap[1].toLowerCase(); k = NUM_EN[k] || k;
        if (k === "figura" || k === "tabla") ultimo = { ap: k === "tabla" ? "TAB" : "FIG", num: cap[3] !== undefined ? cap[2] + "." + cap[3] : null, i: i };
        return;
      }
      if (p.tipo === "REFERENCIA") {
        if (vistas[claveOrden(t)]) return;
        vistas[claveOrden(t)] = true;
        entradas.push({ i: i, apartado: clasificarReferencia(t), quitar: 0 });
        return;
      }
      var mf = /^\s*Fuentes?\s*[:.]\s*/i.exec(p.txt || "");
      var esFuente = p.tipo === "FUENTE" || mf;
      var esFicha = p.tipo === "FICHA";
      if (!esFuente && !esFicha) return;
      var cuerpo = mf ? (p.txt || "").slice(mf[0].length) : (p.txt || "");
      // Figura: hay una imagen en los 6 párrafos anteriores, un pie «Figura» cerca o la referencia es de una imagen.
      // Tabla: pie «Tabla» cerca. Si no, es la fuente de un texto y va con las demás referencias.
      var cerca = ultimo && i - ultimo.i <= 12;
      var hayImagen = false;
      for (var j = Math.max(imagenUsada + 1, i - 6); j < i; j++) if (pars[j].tipo === "FIGURA") hayImagen = true;   // cada imagen, una sola fuente
      var ap = cerca ? ultimo.ap : (hayImagen || /\[(imagen|fotograf[ií]a|ilustraci[oó]n|infograf[ií]a|mapa|pintura|esquema|diagrama|gr[aá]fica)\]/i.test(cuerpo) ? "FIG" : null);
      var numero = null;
      if (ap) { cont[ap]++; numero = cerca && ultimo.num ? ultimo.num : n + "." + cont[ap]; if (hayImagen) imagenUsada = i - 1; }
      ultimo = null;
      if (/^\s*elaboraci[oó]n propia/i.test(cuerpo)) { omitidas.elaboracion++; return; }
      if (!/\(\s*(\d{4}|s\.\s?f\.|n\.\s?d\.)/.test(cuerpo) && !/https?:\/\//.test(cuerpo)) { omitidas.sinDatos++; return; }
      if (!ap) {
        if (vistas[claveOrden(cuerpo)]) return;
        vistas[claveOrden(cuerpo)] = true;
        ap = clasificarReferencia(cuerpo);
      }
      entradas.push({ i: i, apartado: ap, quitar: mf ? mf[0].length : 0, numero: numero });
    });
    return { agrupacion: ag, entradas: entradas, omitidas: omitidas };
  }

  // entradas con texto → apartados ordenados según la plantilla
  function ordenarApartados(entradas) {
    var out = [];
    APARTADOS.forEach(function (a) {
      var l = entradas.filter(function (e) { return e.apartado === a[0]; });
      if (!l.length) return;
      if (a[0] === "FIG" || a[0] === "TAB") l.sort(function (x, y) {
        var px = String(x.numero || "0.0").split(".").map(Number), py = String(y.numero || "0.0").split(".").map(Number);
        return px[0] - py[0] || (px[1] || 0) - (py[1] || 0);
      });
      else l.sort(function (x, y) { return claveOrden(x.texto).localeCompare(claveOrden(y.texto), "es"); });
      out.push({ clave: a[0], titulo: a[1], entradas: l });
    });
    return out;
  }

  /* ==========================================================================
   * CIENCIAS (v3.1) · manual «Ciencias Exactas: manual de edición»
   * ========================================================================== */
  // A mitad de oración: la palabra va después de otra en minúscula, una cifra o una coma (no al inicio)
  function aMitadDeOracion(txt, off) {
    var antes = txt.slice(0, off);
    // El inicio de un inciso o viñeta («a) Zinc», «1. Oxígeno», «• Azufre») es inicio de oración
    if (/^\s*(?:\(?[a-zA-Z0-9]{1,3}[.)]|[•◦▪●○■‣\-–—])\s+$/.test(antes)) return false;
    return /[a-záéíóúüñ0-9,;)»”]\s+$/.test(antes);
  }

  // Elementos químicos: nombres comunes, con minúscula aunque vengan de un nombre propio (RAE, 2010, p. 507).
  // Fuera: Mercurio (planeta), Plata, Oro, Cobre, Hierro, Indio y Estaño, que también son nombres propios frecuentes.
  var ELEMENTOS = ("hidrógeno helio litio berilio boro carbono nitrógeno oxígeno flúor neón sodio magnesio aluminio silicio fósforo azufre cloro argón " +
    "potasio calcio escandio titanio vanadio cromo manganeso cobalto níquel cinc zinc galio germanio arsénico selenio bromo kriptón criptón " +
    "rubidio estroncio itrio circonio zirconio niobio molibdeno tecnecio rutenio rodio paladio cadmio antimonio telurio yodo xenón " +
    "cesio bario lantano cerio praseodimio neodimio prometio samario europio gadolinio terbio disprosio holmio erbio tulio iterbio lutecio " +
    "hafnio tantalio wolframio tungsteno renio osmio iridio platino talio plomo bismuto polonio astato radón francio radio actinio torio " +
    "protactinio uranio neptunio plutonio americio curio berkelio californio einstenio fermio mendelevio nobelio laurencio rutherfordio " +
    "dubnio seaborgio bohrio hasio meitnerio darmstatio roentgenio copernicio nihonio flerovio moscovio livermorio teneso oganesón").split(" ");
  var CORRECCIONES_ELEMENTOS = [{ cat: "M3 Elementos químicos en minúscula", palabra: true, filtro: aMitadDeOracion,
    pares: ELEMENTOS.filter(function (e) { return e !== "radio" && e !== "curio"; }).map(function (e) { return { de: capitalizar(e), a: e }; }) }];

  // Leyes, teorías, principios y teoremas: minúscula; solo el nombre propio conserva la mayúscula (RAE, 2010, p. 501)
  function minusc(par) { return par.split("|").map(function (p) { return { de: p, a: p.toLowerCase() }; }); }
  var ENUNCIADOS_FIJOS = "Teoría de la Relatividad|Teoría General de la Relatividad|Teoría Especial de la Relatividad|Teoría de la Evolución|" +
    "Teoría Celular|Teoría Atómica|Teoría Cinética|Teoría Cuántica|Teoría Cinético-Molecular|Teoría de Cuerdas|Teoría del Caos|" +
    "Teoría de la Deriva Continental|Teoría de la Tectónica de Placas|Teoría Heliocéntrica|Teoría Geocéntrica|Teoría de Conjuntos|" +
    "Teoría de Números|Teoría de Grafos|Teoría de la Probabilidad|Principio de Conservación de la Energía|Principio de Conservación de la Masa|" +
    "Principio de Incertidumbre|Principio de Exclusión";
  var CORRECCIONES_ENUNCIADOS = [
    { cat: "M3 Leyes, teorías y teoremas en minúscula", palabra: true, filtro: aMitadDeOracion, pares: minusc(ENUNCIADOS_FIJOS) },
    // «el Teorema de Pitágoras» → «el teorema de Pitágoras»: solo la palabra genérica
    { cat: "M3 Leyes, teorías y teoremas en minúscula", palabra: true, filtro: aMitadDeOracion,
      pares: minusc("Teorema de|Teoremas de|Principio de|Principios de|Postulado de|Postulados de|Conjetura de|Axioma de|Axiomas de") },
    // «la Teoría de Darwin»: solo si sigue un nombre propio (si no, puede ser el título de un libro)
    { cat: "M3 Leyes, teorías y teoremas en minúscula", palabra: true,
      filtro: function (txt, off, len) { return aMitadDeOracion(txt, off) && /^\s*[A-ZÁÉÍÓÚÑ]/.test(txt.slice(off + len)); }, pares: minusc("Teoría de|Teorías de") }
  ];
  // Leyes: solo en modo ciencias (fuera de él, «Ley de…» suele ser el nombre de una ley jurídica)
  var CORRECCIONES_LEYES = [
    { cat: "M3 Leyes, teorías y teoremas en minúscula", palabra: true, filtro: aMitadDeOracion,
      pares: minusc("Ley de la Gravitación Universal|Ley de Gravitación Universal|Ley de la Gravedad|Ley de Conservación de la Masa|Ley de Conservación de la Energía|" +
        "Leyes de la Termodinámica|Primera Ley de la Termodinámica|Segunda Ley de la Termodinámica|Tercera Ley de la Termodinámica|Ley Cero de la Termodinámica|" +
        "Ley de las Proporciones Definidas|Ley de las Proporciones Múltiples|Ley de los Gases Ideales|Ley Periódica") },
    { cat: "M3 Leyes, teorías y teoremas en minúscula", palabra: true, filtro: aMitadDeOracion,
      pares: minusc("Primera Ley de|Segunda Ley de|Tercera Ley de|Ley Cero de|Leyes de|Ley de") }
  ];

  // Marcas de formato (se comentan si el texto está en cursiva):
  //  - «sp.», «spp.» y «aff.» de los nombres científicos van en redondas;
  //  - los símbolos de unidades después de una cifra van en redondas.
  var UNIDADES_REDONDA = "km/h|m/s|kWh|km²|m²|m³|cm²|cm³|mm²|kHz|MHz|GHz|kPa|mol|min|kg|mg|µg|km|cm|mm|µm|nm|mL|ml|dL|cL|ha|ms|kJ|kW|Hz|Pa|kB|KB|MB|GB|TB|dB|°C|°F|ppm|m|g|s|h|L|K|N|J|W|V|A";
  // v3.1: el número no va pegado a una letra («πr2h»: exponente, no cantidad)
  var RE_UNIDAD_TRAS_CIFRA = new RegExp("((?<![A-Za-zÁÉÍÓÚáéíóúñÑπ\\d.,])\\d+(?:[.,]\\d+)?([\\s\\u00A0\\u2005\\u2009]?))(" + UNIDADES_REDONDA.replace(/\//g, "\\/") + ")(?![A-Za-zÁÉÍÓÚáéíóúñÑ0-9²³])", "g");
  function marcasCiencias(txt) {
    var out = [];
    todas(/([A-ZÁÉÍÓÚ][a-zé]+)\s+(sp|spp|aff)\.(?=[\s,;:)]|$)/g, txt).forEach(function (m) {
      var off = m.index + m[0].length - m[2].length - 1;
      out.push({ off: off, len: m[2].length + 1, cat: C.EXC, redonda: true,
        comentario: "«" + m[2] + ".» va en redondas, aunque el nombre científico vaya en cursiva (Boletus spp.)." });
    });
    todas(RE_UNIDAD_TRAS_CIFRA, txt).forEach(function (m) {
      if (m[3].length === 1 && /[A-Za-z]/.test(m[3])) return;   // v3.1: una m o una h en cursiva casi siempre es una variable bien escrita
      out.push({ off: m.index + m[1].length, len: m[3].length, cat: C.EXC, redonda: true,
        comentario: "Los símbolos de las unidades van en redondas, no en cursiva (25 kg, 3 ml)." });
    });
    return out;
  }


  /* ---------- Ciencias v3.1 (2): signo menos y espacios alrededor de operadores ----------
   * En ciencias el guion nunca se usa en matemáticas: todo guion (- o –) es signo menos (−), salvo
   * palabras unidas, códigos (COVID-19), rangos de años o páginas, nombres químicos con localizadores
   * (2-metilpropano), fechas y teléfonos, y viñetas escritas a mano. Los operadores binarios
   * (=, +, −, ×, ·, →, ⇌, <, >, ≤, ≥) llevan un espacio a cada lado; el signo de un negativo, no.
   * Devuelve ediciones pequeñas [{off, len, nuevo, cat}] que solo abarcan el operador y sus espacios
   * (así no se pierde el formato de los operandos). */
  var EL_SIMBOLOS = "H He Li Be B C N O F Ne Na Mg Al Si P S Cl Ar K Ca Sc Ti V Cr Mn Fe Co Ni Cu Zn Ga Ge As Se Br Kr Rb Sr Y Zr Nb Mo Tc Ru Rh Pd Ag Cd In Sn Sb Te I Xe Cs Ba La Ce Pr Nd Pm Sm Eu Gd Tb Dy Ho Er Tm Yb Lu Hf Ta W Re Os Ir Pt Au Hg Tl Pb Bi Po At Rn Fr Ra Ac Th Pa U Np Pu Am Cm Bk Cf Es Fm Md No Lr".split(" ");
  var LET = "A-Za-zÁÉÍÓÚÜÑáéíóúüñ";
  var RE_OP_CIENCIAS = /( *)([=+\-–−×·→⇌<>≤≥])( *)/g;
  var FIN_OPERANDO = /[0-9A-Za-zÁÉÍÓÚÜÑáéíóúüñ)\]}²³¹⁰⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉′'π∞!%°]/;
  var INI_OPERANDO = /[0-9A-Za-zÁÉÍÓÚÜÑáéíóúüñ(\[{√π∞]/;
  var CAT_MENOS = "EX Signo menos en lugar de guion", CAT_OPERADORES = "EX Espacios alrededor de operadores";
  function contextoMatematico(txt) { return /[=<>≤≥×·→⇌]/.test(txt) || /(?:^|[^A-Za-z])[a-z]\d*\s*[+\-−–]\s*\d*[a-z](?![a-z])/.test(txt); }
  function expresionesCiencias(txt) {
    var out = [], mat = contextoMatematico(txt), m;
    var urls = todas(/(https?:\/\/|www\.)\S+|\S+@\S+\.\S+/g, txt).map(function (u) { return [u.index, u.index + u[0].length]; });
    RE_OP_CIENCIAS.lastIndex = 0;
    while ((m = RE_OP_CIENCIAS.exec(txt))) {
      var sp1 = m[1], op = m[2], sp2 = m[3], i = m.index, opIni = i + sp1.length, fin = opIni + 1 + sp2.length;
      if (urls.some(function (z) { return opIni >= z[0] && opIni < z[1]; })) continue;
      var antes = txt.slice(0, i), despues = txt.slice(fin), pegado = txt.slice(opIni + 1);
      var L = antes.slice(-1), R0 = despues.charAt(0);
      var palIzq = (antes.match(new RegExp("[" + LET + "]+$")) || [""])[0], palDer = (despues.match(new RegExp("^[" + LET + "]+")) || [""])[0];
      var guion = op === "-" || op === "–";
      var simbolo = /(?:^|[^A-Za-z])[A-Z][a-z]?\d*$/.test(antes) && sp1 === "";
      // Carga de un ion («Fe3+», «Cl- y», «H+ (ac)»): el + no se toca; el guion pasa a signo menos sin espacios
      if ((op === "+" || guion || op === "−") && simbolo && (pegado === "" || /^[\s,.;:)\]]/.test(pegado))) {
        if (guion) out.push({ off: opIni, len: 1, nuevo: "−", cat: CAT_MENOS });
        continue;
      }
      if (op === "+" && /^\s*\((ac|aq|s|l|g)\)/.test(pegado)) continue;
      if (guion) {
        if (palIzq.length >= 2 && palDer.length >= 2) continue;                       // físico-químico, ion - electrón
        if (sp1 === "" && sp2 === "" && /(?:^|[^A-Za-z])[A-Z]$/.test(antes) && /^[A-Z](?![A-Za-z])/.test(despues)) continue; // segmento A–P
        if (sp1 === "" && sp2 === "") {
          if (/[A-Z]{2,}$/.test(antes) && /\d/.test(R0)) continue;                     // COVID-19, PE-1
          if (palIzq.length >= 2 && /\d/.test(R0)) continue;                           // covid-19
          if (/[\d,]$/.test(antes) && palDer.length >= 3) continue;                     // 2-metilpropano, 1,2-dicloroetano
        }
        var nI = antes.match(/\d+$/), nD = despues.match(/^\d+/);
        if (nI && nD) {
          if (/^\d{4}$/.test(nI[0]) && /^\d{4}$/.test(nD[0])) continue;                 // 1642-1727
          if (/\b(pp?|págs?|páginas?)\.?\s*[\d\s\-–,]*$/i.test(antes)) continue;          // pp. 27-30
          if (/\d+[\-–]\d+[\-–]\d+/.test(txt.slice(Math.max(0, i - 12), fin + 12))) continue; // fechas, teléfonos
          if (!mat) continue;                                                           // «2-3 horas»: rango
        }
        if (!antes.trim() && sp2 && palDer.length >= 2) continue;                       // viñeta «- Texto»
      }
      var signo = op === "+" || guion || op === "−";
      // Signo de un negativo: al inicio, tras un signo, un paréntesis o una palabra («por −1»); nunca en =, ×, ·, →…
      // «y −9», «de +7 a +2»: conjunción o preposición suelta y el signo pegado al número
      var conj = sp1 !== "" && /[^\s=+\-−–<>≤≥×·(\[]\s+[yeoua]$/.test(antes) && /^[\da-zA-Z(√π∞]/.test(despues) && !/^[a-zA-Z][a-zA-Z]/.test(despues);
      var unario = signo && (!L || conj || /[(\[{,;:=<>≤≥+\-−–×·→⇌∈±]/.test(L) || palIzq.length >= 2 && !(palIzq.length <= 2 && EL_SIMBOLOS.indexOf(palIzq) >= 0) && !/^(sen|cos|tan|log|ln|kg|mg|km|cm|mm|ml|mol)$/i.test(palIzq));
      var hayDer = INI_OPERANDO.test(R0) || (!unario && /[−\-–+]/.test(R0));
      if (unario) {
        if (!(guion || op === "−") || !hayDer) continue;
        if (palDer.length >= 2 && !/^(sen|cos|tan|log|ln|exp)/.test(palDer)) continue;  // «-ción»: no es un número
        var nu = sp1 + "−";
        if (nu !== m[0]) out.push({ off: i, len: m[0].length, nuevo: nu, cat: guion ? CAT_MENOS : CAT_OPERADORES });
        continue;
      }
      if (!FIN_OPERANDO.test(L) || !hayDer) continue;
      var nb = " " + (guion ? "−" : op) + " ";
      if (nb !== m[0]) out.push({ off: i, len: m[0].length, nuevo: nb, cat: guion ? CAT_MENOS : CAT_OPERADORES });
    }
    // Aspa: «5 x 3» → «5 × 3» (la x entre dos números y separada por espacios; «5x3» puede ser 5x³ y solo se comenta)
    todas(/(\d)( +)[xX]( +)(?=\d)/g, txt).forEach(function (a) {
      var o = a.index + 1;
      if (urls.some(function (z) { return o >= z[0] && o < z[1]; })) return;
      out.push({ off: o, len: a[0].length - 1, nuevo: " × ", cat: "EX Aspa en lugar de x" });
    });
    return out;
  }

  /* ---------- Ciencias v3.1: exponentes con carácter especial → cifra normal con formato de superíndice ----------
   * «x⁴» (U+2074) → «x4» con el 4 en superíndice. Los subíndices especiales (₀…₉) no se tocan. */
  var SUP_ESPECIAL = { "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9", "⁺": "+", "⁻": "−" };
  function superindicesEspeciales(txt) {
    var urls = todas(/(https?:\/\/|www\.)\S+/g, txt).map(function (u) { return [u.index, u.index + u[0].length]; });
    return todas(/[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+/g, txt).filter(function (m) {
      return !urls.some(function (z) { return m.index >= z[0] && m.index < z[1]; });
    }).map(function (m) {
      return { off: m.index, len: m[0].length, nuevo: m[0].split("").map(function (c) { return SUP_ESPECIAL[c]; }).join(""), cat: "EX Superíndice tipográfico en lugar de carácter especial" };
    });
  }

  /* ---------- v3.1 (3): instrucción a Diseño unificada en «DE:» ----------
   * «DISEÑO:», «Diseño:», «diseño:», «DISEÑO.», «Diseño.», «diseño.» y «DE.» al inicio del párrafo → «DE: ».
   * «DE» solo cuenta con punto pegado: la preposición en mayúsculas («DE LA ROSA», «TABLA DE…») nunca lo lleva.
   * Después va minúscula, salvo que la instrucción esté toda en mayúsculas. */
  function disenoConPunto(txt) {
    var m = /^(\s*)((?:DISEÑO|Diseño|diseño)\s*[:.]|DE\s*\.)(\s*)(\S)/.exec(txt);
    if (!m) return null;
    var resto = txt.slice(m[0].length - 1), mayus = resto.replace(/[^A-Za-zÁÉÍÓÚÑáéíóúñ]/g, "");
    var todoMayus = mayus.length > 3 && mayus === mayus.toUpperCase();
    var letra = todoMayus ? m[4] : m[4].toLowerCase();
    var off = m.index + m[1].length, len = m[0].length - m[1].length;
    var nuevo = "DE: " + letra;
    if (nuevo === txt.substr(off, len)) return null;
    return { off: off, len: len, nuevo: nuevo, cat: "M4 Instrucción a Diseño como «DE:»" };
  }

  /* ---------- Ciencias v3.1 (5): gerundios en la solución y en los títulos de ejemplo ---------- */
  var NO_GERUNDIO = /^(cuando|mando|comando|bando|blando|nefando|fernando|orlando|rolando|segundo|mundo|profundo|rotundo|fecundo|iracundo)$/i;
  var NO_NOSOTROS = /^(gramos|kilogramos|miligramos|microgramos|decagramos|hectogramos|tramos|ramos|reclamos|extremos|supremos|remos|primos|racimos|animos)$/i;
  function primerGerundio(t) {
    var m = /^[\s¡¿"“(]*(?:(?:\d+|[a-zA-Z])[.)]\s+)?([A-Za-zÁÉÍÓÚáéíóúñ]+(?:ando|iendo|yendo))\b/.exec(t);
    return m && !NO_GERUNDIO.test(m[1]) ? m[1] : null;
  }
  function tieneNosotros(t) {
    return (t.match(/[a-zñ]+(?:amos|emos|imos)\b/gi) || []).some(function (w) { return !/[áéíóú]/i.test(w) && !NO_NOSOTROS.test(w); });
  }
  function marcaGerundioPaso(txt, t) {
    var g = primerGerundio(t);
    if (!g || tieneNosotros(t)) return null;
    var off = txt.indexOf(g);
    return { off: off < 0 ? 0 : off, len: g.length, cat: C.EXJ,
      comentario: "En la solución, los pasos van en primera persona del plural: «" + capitalizar(g.replace(/(ando)$/i, "amos").replace(/(iendo|yendo)$/i, "imos")) + "…», no «" + g + "…»." };
  }
  function marcaGerundioTitulo(txt, t) {
    var m = /^Ejemplo\s+[\d#]+(?:\.[\d#]+)?\.?\s+(\S+)/i.exec(t);
    if (!m || !/(ando|iendo|yendo)$/i.test(m[1]) || NO_GERUNDIO.test(m[1])) return null;
    var off = txt.indexOf(m[1]);
    return { off: off < 0 ? 0 : off, len: m[1].length, cat: C.EXJ, comentario: "El título del ejemplo no empieza con gerundio: usa un sustantivo («Determinación de…», no «Determinando…»)." };
  }

  /* ---------- Ciencias v3.1 (1d): tras dos puntos viene una fórmula, un símbolo, una variable o un número ---------- */
  function formulaTrasDosPuntos(txt, off) {
    var d = txt.slice(off).replace(/^:\s*/, "");
    return /^(?:[A-Z][a-z]?(?:\d|[A-Z(₀-₉]|\s*[=+−→:;,)]|$)|[a-z](?![a-záéíóúñ])|[\d−\-+(])/.test(d);
  }

  /* ---------- Ciencias v3.1 (6): punto final en celdas de tabla ---------- */
  function esFormulaQuimica(tok) {
    if (!/^[A-Z][A-Za-z0-9₀-₉()]*$/.test(tok) || !/[0-9₀-₉]|[A-Z][a-z]?[A-Z]/.test(tok)) return false;
    var sims = tok.match(/[A-Z][a-z]?/g) || [];
    return sims.length > 0 && sims.every(function (x) { return EL_SIMBOLOS.indexOf(x) >= 0; });
  }
  function celdaQuimica(t) {
    if (/[=→⇌]|\([+−\-]\d\)|[₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]/.test(t)) return true;
    return t.split(/[\s,;:]+/).some(esFormulaQuimica);
  }
  // plantilla: tabla de la plantilla (Objetivo/Herramientas, Meta educativa), donde el contenido corto también lleva punto
  function celdaNecesitaPunto(t, plantilla) {
    t = (t || "").replace(/\s+$/, "");
    if (!plantilla && t.split(/\s+/).length < 4) return false;                   // etiquetas cortas de tablas informativas
    if (plantilla && /^(Participación|Escenario|Herramientas|Objetivo|Recomendaciones.*|Meta educativa|Contenidos? formativos?|Propósito formativo|Enunciado.*)$/i.test(t)) return false;
    if (!t || !/[A-Za-zÁÉÍÓÚáéíóúñÑ]{2,}/.test(t)) return false;                 // cifras, símbolos, variables solas
    if (/[.?!…:;»”")\]]$/.test(t)) return false;
    if (t === t.toUpperCase()) return false;                                      // títulos de columna en mayúsculas
    if (/^(TABLA|Tabla)\s+[\d#]/.test(t) || /^https?:\/\//.test(t)) return false;
    if (celdaQuimica(t)) return false;
    if (/^[\d\s.,]+\s*[A-Za-zµ°%²³\/]{1,4}$/.test(t)) return false;              // 3 ml, 25 kg
    return true;
  }

  /* ---------- Ciencias v3.1 (7): renglón que es una ecuación escrita como texto ---------- */
  function pareceEcuacion(t) {
    t = (t || "").trim();
    if (!t || t.length > 160 || !/[=<>≤≥→⇌]/.test(t)) return false;
    return (t.match(/[A-Za-zÁÉÍÓÚáéíóúñ]{4,}/g) || []).length <= 2;
  }

  var API = {
    superindicesEspeciales: superindicesEspeciales,
    planNumeracion: planNumeracion, formatoPieFigura: formatoPieFigura,
    expresionesCiencias: expresionesCiencias, disenoConPunto: disenoConPunto, marcaGerundioPaso: marcaGerundioPaso, marcaGerundioTitulo: marcaGerundioTitulo,
    tieneNosotros: tieneNosotros, formulaTrasDosPuntos: formulaTrasDosPuntos, celdaNecesitaPunto: celdaNecesitaPunto, pareceEcuacion: pareceEcuacion,
    marcasCiencias: marcasCiencias, aMitadDeOracion: aMitadDeOracion, ELEMENTOS: ELEMENTOS,
    CORRECCIONES_ELEMENTOS: CORRECCIONES_ELEMENTOS, CORRECCIONES_ENUNCIADOS: CORRECCIONES_ENUNCIADOS, CORRECCIONES_LEYES: CORRECCIONES_LEYES,
    revisarListaRefs: revisarListaRefs, zonasDE: zonasDE, identificarAgrupacion: identificarAgrupacion, clasificarReferencia: clasificarReferencia,
    recolectarReferencias: recolectarReferencias, ordenarApartados: ordenarApartados, APARTADOS: APARTADOS,
    CONFIG: CONFIG, C: C, CATEGORIAS: CATEGORIAS, CATEGORIAS_EX: CATEGORIAS_EX, REGLAS: REGLAS, RE: RE,
    EX: EX, marcasExactas: marcasExactas, notasTituloEjemplo: notasTituloEjemplo, revisarPaso: revisarPaso,
    marcasEnunciado: marcasEnunciado, notasTituloTabla: notasTituloTabla, SEGEY: SEGEY, INDICADORES: INDICADORES,
    marcaPrimeraPalabra: marcaPrimeraPalabra, revisarNumeracion: revisarNumeracion,
    CATEGORIAS_EN: CATEGORIAS_EN, citasHuerfanas: citasHuerfanas, citasEn: citasEn, numerosEnLetra: numerosEnLetra, valorNumero: valorNumero, marcasIngles: marcasIngles, marcasTituloIngles: marcasTituloIngles, marcasParrafoIngles: marcasParrafoIngles,
    marcaVinetaIngles: marcaVinetaIngles, EN_CORRECCIONES_PALABRAS: EN_CORRECCIONES_PALABRAS, EN_CORRECCIONES_SIGNOS: EN_CORRECCIONES_SIGNOS,
    EN_SIGNOS_FUERA: EN_SIGNOS_FUERA, RE_EN_SUSCRIPCION: RE_EN_SUSCRIPCION, necesitaPunto: necesitaPunto, RE_VINETA_MANUAL: RE_VINETA_MANUAL, espaciosUnidades: espaciosUnidades, menosEnExactas: menosEnExactas, ESPACIO_FINO: ESPACIO_FINO,
    CORRECCIONES_PALABRAS: CORRECCIONES_PALABRAS, CORRECCIONES_SIGNOS: CORRECCIONES_SIGNOS,
    RE_ARCHIVO: RE_ARCHIVO, todas: todas,
    textoLimpio: textoLimpio, tipoParrafo: tipoParrafo, cmAPuntos: cmAPuntos,
    marcasDeReglas: marcasDeReglas, marcasDeParrafo: marcasDeParrafo, marcasDeTitulo: marcasDeTitulo,
    nombreSeccion: nombreSeccion, parseLista: parseLista, adaptar: adaptar, capitalizar: capitalizar, normaliza: normaliza
  };
  if (typeof module !== "undefined" && module.exports) module.exports = API;
  global.DidactecaReglas = API;
})(typeof window !== "undefined" ? window : globalThis);
