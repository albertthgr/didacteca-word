# Complemento Didacteca para Word · v3.1

Panel lateral de revisión editorial alineado a los 11 manuales de Didacteca. Reúne en un solo lugar lo que hacían las macros (`Didacteca_Macros.bas`) y la búsqueda de variantes, y funciona en Word para Windows, Mac y Word en la web.

**Requisito:** Microsoft 365 o Word 2021 o posterior. En versiones anteriores, el panel avisa qué funciones no están disponibles.

## Qué hace cada pestaña

| Pestaña | Equivale a (macros) | Qué hace |
| --- | --- | --- |
| **Revisar** | `DID_RevisionCompleta`, `DID_CorreccionesAutomaticas`, `DID_MarcarParaRevision`, `DID_VerificarDocumento`, `DID_QuitarComentariosDidacteca` | Correcciones automáticas (con control de cambios opcional), comentarios `[Didacteca · M#]` con la regla del manual y verificación de tipografía y de párrafos de más de 14 renglones. El reporte aparece en el panel. |
| **Variantes** | (nueva) | Busca cada grupo de la lista, muestra los casos en contexto y permite cambiarlos uno por uno, omitirlos o cambiar todos (los omitidos no se tocan). |
| **Palabras → Variantes** (incluye la lista) | Grafías del manual 5 de `EjecutarCorrecciones` | Debajo de la búsqueda de variantes está la lista única de variantes (antes era la pestaña Lista); se oculta al pasar a Ortografía. Alimenta las variantes y las correcciones automáticas. Al agregar una palabra, la categoría se elige en un desplegable. |
| **Formato** | `DID_Sel…`, `DID_Insertar…` | Formato a la selección (DE, título, fuente, respuesta digital) e insertar aspa, punto centrado, signo menos, flecha, ✓ y ✗. Con el modo ciencias, en lugar de flecha, ✓ y ✗ aparecen π, θ, α, β, flecha de reacción y ⇌. El formato de plantilla se quitó en la v3.0; los colores (`DID_AplicarResaltados`) y la verificación pasaron a Revisar → Formato como botones «Colores» y «Verificar», que se ejecutan con un clic. |

## Reglas

Las reglas, los umbrales y los textos de los comentarios son los del módulo VBA v1.0, traducidos a JavaScript en `reglas.js`:

- **Correcciones automáticas:** grafías de `lista.txt` (M5), términos históricos y abreviaturas (M3), comillas, espacios dobles, espacios junto a signos, punto tras comillas o tras ? y !, y rangos numéricos (M1/M4).
- **Comentarios:** M2-3, M4, M5, M7 y M11, más la revisión por párrafo (extensión, oraciones largas, conectores repetidos, -mente, gerundios). Se quitaron, a petición de la coordinación, los comentarios de economía y estilo (M8-9), construcción (M6), redacción (M10) y títulos.
- **Mayúsculas:** además del comentario, el texto se marca con subrayado ondulado rojo (en Word en la web y en Mac el subrayado sale del color del texto). Se detectan cargos y profesiones, disciplinas, movimientos y corrientes, periodos prehistóricos, días, meses, estaciones, puntos cardinales, gentilicios y lenguas, siglas con puntos, mayúscula tras dos puntos y menciones genéricas de leyes. «Quitar comentarios de Didacteca» también quita el subrayado.
- **Punto final en viñetas:** la corrección automática agrega punto a los elementos de lista que terminan sin signo. No toca los que terminan en dos puntos, coma, punto y coma, interrogación o exclamación, ni los que solo tienen cifras o fórmulas.
- **Títulos:** se reconocen «T1 Título», «T1. Título» y «T1: Título» (también en minúscula, «t1:»). La mayúscula tras los dos puntos de «T1:» no se comenta.
- **Instrucciones para Diseño:** se reconocen «DE:» (manual 1) y las variantes en uso: «DE COLOCAR…» (sin dos puntos), «De:», «de:», «DISEÑO:», «Diseño:» y «DISEÑO,». «De esta forma,…» o «De la Rosa, M.» no cuentan, porque los dos puntos o la coma deben ir pegados. Los párrafos que empiezan con INICIA, TERMINA o FIN, o los que están todos en mayúsculas, se tratan como texto normal.
- **Disciplinas (manual 2):** minúscula para toda disciplina o rama del conocimiento (incluidas ontología, bioética, epistemología, derecho, ciencias sociales…), también tras «las», «los» o «para la». No se marca el nombre de asignatura seguido de número (Ciencias Sociales II).
- **Instrucción a Diseño como «DE:»** (v3.1, automático): al inicio del párrafo, «DISEÑO:», «Diseño:», «diseño:», «DISEÑO.», «Diseño.», «diseño.» y «DE.» pasan a «DE: », con minúscula después (salvo instrucción en mayúsculas). «DE» sin punto pegado no se toca, para no confundirlo con la preposición en mayúsculas («DE LA ROSA», «TABLA DE…»). Los números con letra también pasan a cifras dentro de las instrucciones a Diseño.
- **Punto final en celdas de tabla** (v3.1, automático): en las tablas Objetivo y Meta educativa, el contenido que no va en negritas («Parejas», «Aula», «Regla», «Lápiz»); en las demás tablas, las celdas de 4 palabras o más. No en títulos ni encabezados, celdas de química (fórmulas, ecuaciones, flechas, números de oxidación), cifras con unidad, tablas para llenar ni tablas de evaluación o transversalidad.
- **Tablas de la plantilla** (meta educativa, PE, Objetivo, Escala estimativa, Transversalidad, Lista de cotejo, Rúbrica) no se revisan en Exactas; las tablas de las actividades no piden título ni fuente. Una tabla es de actividad si va dentro de una sección «Actividad…» o «Evaluación…», o si la presenta una indicación al estudiante («Completen la tabla…», «Registra lo que observan…», «Llenen la ficha…») o «DE: DEJAR ESPACIO…», aunque la actividad tenga su propio título T2. Las tablas dentro de un ejemplo o de su solución tampoco llevan título ni fuente, ni reciben el comentario de encabezados. El comentario «Los títulos de columna van en mayúsculas» solo sale si un encabezado trae una palabra en minúsculas de dos letras o más («Condición»); no por subíndices («GRx») ni variables solas («x»). El título y la fuente se piden en las tablas del desarrollo del tema.
- **Zonas protegidas:** ninguna corrección automática ni comentario toca el texto de una URL, los párrafos de «Creador de actividades» o «Activity maker», ni una instrucción a Diseño dentro de un párrafo de texto («… enlace pendiente – DISEÑO: Generar QR.»): se protege desde la marca DE:, DISEÑO: o Diseño: (o «– De:») hasta el final del párrafo. Las mayúsculas del nombre de la sección se siguen corrigiendo desde Formato.
- **Fuentes:** «Fuente:» dentro de una tabla también se trata como fuente. «Fuente: Elaboración propia» se corrige a «elaboración».
- **Fichas sueltas:** un párrafo corto que empieza como ficha APA («Apellido, I. (2020). …», «Institución. (2019). …») se trata como referencia aunque no haya sección de referencias: no se revisa y se pinta de verde.
- **No se revisan:** instrucciones para Diseño, referencias, fichas sueltas, líneas de «Fuente:», párrafos de «Creador de actividades», párrafos vacíos y figuras.
- Los umbrales se cambian en `CONFIG`, al inicio de `reglas.js`.

### Diferencias con las macros

- **Renglones por párrafo:** Word no da este dato a los complementos, así que se estima con `CARACTERES_POR_RENGLON` (80) y el comentario lo indica con «≈». Igual que antes, solo se miden los párrafos de más de 650 caracteres.
- **Verificación:** solo revisa la tipografía (Segoe UI) y lista los párrafos de más de 14 renglones (estimados). Ya no revisa nombre de archivo, número de páginas ni estructura SEGEY.
- **Las líneas «Fuente:»** ya no se comentan; las macros generaban ahí falsos positivos («Tras dos puntos va minúscula»).
- **Deshacer:** Ctrl+Z deshace por pasos, no toda la revisión de una vez. Con control de cambios activado, puedes rechazar las correcciones desde Revisar → Rechazar.
- **Mayúsculas en DE y T1:** se convierten palabra por palabra para conservar cursivas y negritas internas.

## Ortografía

Revisor ortográfico propio con diccionario completo: el de LibreOffice para español de México y el de inglés de EE. UU. en modo inglés (carpeta `diccionarios`, con sus licencias). No depende de LanguageTool ni del corrector de Word.

- La ortografía se revisa solo en **Palabras → Ortografía** (v3.1: se quitó la opción de Revisar, que hacía la misma revisión con comentarios en el documento).
- **Palabras → Ortografía:** lista de palabras desconocidas con su número de apariciones y sugerencias. Por palabra: cambiar todas por una sugerencia, ir a cada aparición, aceptar la palabra u omitirla.
- No se revisan nombres propios (mayúscula fuera de inicio de oración), siglas, palabras pegadas a cifras, enlaces, correos, instrucciones DE: ni referencias.
- **Palabras aceptadas:** `aceptadas.txt` (equipo) más las que cada quien acepta en su computadora; las formas preferidas de la lista de variantes se aceptan solas.

## Números con letra → cifras

La corrección automática cambia los números escritos con letra por cifras (tres → 3, veinticinco → 25, ciento veinte → 120). No se tocan: «un», «uno» y «una»; el número al inicio de oración o pegado a una viñeta (1.); los títulos; las citas entre comillas; los nombres propios (Cinco de Mayo); ni «mil» o «cien» sueltos. En modo inglés no se aplica (allí del uno al diez van con letra).

## Espacio fino entre cifra y unidad

La corrección automática pone ¼ de espacio de Word (U+2005) entre la cifra y el símbolo de unidad o el porcentaje: 40 °C, 5 km, 250 mL, 90 km/h, 2 m², 15 %. Cambia el espacio normal, el de no separación o el fino que ya haya; sin espacio solo corrige «40°C», «40°F», «15%» y «15‰», porque «2m» o «3h» pueden ser álgebra. Las unidades de una sola letra mayúscula (A, V, N, J, W, K) solo se corrigen con el modo ciencias. No toca URL, grados de ángulo (45°) ni el modo inglés.

## Modo inglés (materias de Inglés)

Interruptor **Modo inglés** al inicio de la pestaña Revisar; cuando está activo, el panel cambia a tonos azules. Se marca sola si el nombre del archivo contiene «Inglés» o «English», y el panel recuerda tu elección. Con el modo activo **no se aplican las reglas del español** (lista de variantes, abreviaturas como «a. m.», punto fuera de las comillas, mayúsculas del español, etc.) y en su lugar se aplica *Inglés · Guía editorial*:

**Correcciones automáticas**
- Punto y coma dentro de las comillas de cierre (“…unavailable.”).
- Apóstrofe recto ' (U+0027) en lugar de ’, ´ o ′ (don't, Peter's).
- Pronombre I en mayúscula (i, i'm, i've…).
- Extranjerismos sin diacríticos del idioma de origen y Mexico sin tilde (cafe, cliche, deja vu, doppelganger).
- Signo de pesos pegado a la cifra ($500).

**Comentarios**
- **EN Números:** del uno al diez con letra; ordinales del primero al noveno con letra y, desde 10th, sin superíndice; coma para miles y punto para decimales.
- **EN Puntuación:** rangos con *to* (5 to 10), guiones solo en palabras compuestas, coma de Oxford, comillas usadas para énfasis, coma tras palabra introductoria (Therefore,), y en listas: oraciones completas con punto y grupos nominales sin punto.
- **EN Mayúsculas** (solo comentario, sin subrayado): días, meses, idiomas, nacionalidades, festividades, textos sagrados y acontecimientos históricos en minúscula; títulos que no siguen el uso de mayúsculas del inglés (The Art of Being a Shadow).
- **EN Tipografía:** extranjerismos en cursivas; acentos del español en texto explicativo en inglés.
- **EN Recursos:** diálogos (PERSONAJE: en altas y negritas, parlamento con mayúscula), «Example» en negritas sin cursivas y el ejemplo en cursivas, lecturas de sitios con suscripción.
- **EN Extensión:** párrafos saturados, oraciones de más de 45 palabras y ladillos fuera de 400 a 450 caracteres (el texto entre una instrucción «DE: … LADILLO» o «SUBHEAD» y la siguiente instrucción DE:).

La numeración de figuras, tablas y ejemplos también reconoce *Figure*, *Table* y *Example*. Siguen siendo revisión manual: claridad de las instrucciones, cursivas en títulos de obras y publicaciones, negritas en estructuras gramaticales, títulos de audios y transcripción de puzzles.

## Pestaña APA: enlaces → referencias

- **Filtro:** no se proponen los enlaces que ya van dentro de una referencia («Apellido, I. (año). Título. … URL»); el reporte los cuenta aparte. Si no se obtienen datos, la plantilla con [Autor] y [Título] no se puede reemplazar hasta completarla. Sin fecha se escribe «(s.f.)».

Recorre los enlaces del documento (por defecto, los que están en verde, ya sea el texto o el resaltado) uno por uno:

1. **Buscar enlaces** selecciona el primero en el documento y lo muestra en el panel.
2. **Generar referencia** arma la referencia en APA 7 con los datos de la página (autor, fecha, título, sitio). Usa el servicio de citas de Wikipedia (Citoid), que reconoce páginas web, artículos de revista con DOI, notas de periódico y libros; para imágenes de Wikimedia Commons consulta autor y fecha de la imagen. En modo inglés la arma en inglés (n.d., March 5, &).
3. Revisa la referencia en el recuadro (se puede editar) y pulsa **Reemplazar**: el enlace se cambia por la referencia con cursivas, la misma fuente y el resaltado.
4. **Omitir** pasa al siguiente sin cambiar nada; **Anterior** regresa al enlace previo; **Volver a empezar** retoma los omitidos.

Si la página no da autor o fecha, el panel lo avisa; si no se pudo leer, deja una plantilla con [Autor] y [Título] para completar. Los títulos se copian como vienen de la página: revisa que estén en formato de oración.

**Estilo de la casa (v3.1):** «(s.f.)», «&» antes del último autor y «[Imagen]» en todas las imágenes, con el título en cursiva y el sitio en redondas. Si la imagen no tiene autor, el sitio va como autor y se repite al final: «Freepik. (s.f.). *Título* [Imagen]. Freepik. URL».

- **URL limpia:** se quitan los parámetros de rastreo (trackingId, fromView, utm…, uselang) y los enlaces de Commons quedan en la forma /wiki/File:….
- **Sitios conocidos:** el dominio se traduce al nombre correcto (Shutterstock, Wikimedia Commons, Freepik, Magnific, Pexels, PxHere, Pixabay, Unsplash, Pixnio, DeviantArt, Flickr, Rawpixel, Adobe Stock, iStock, Vecteezy, World History Encyclopedia, Khan Academy, Gobierno de México, RAE, INEGI, UNAM, YouTube).
- **Bancos de imágenes:** se tratan siempre como imagen. El título se limpia (sin nombre del sitio, medidas, identificadores ni «Fotos gratis»); si la página solo trae etiquetas, deja [Título] (no se puede reemplazar hasta escribirlo) y muestra las etiquetas como pista. En DeviantArt el autor y el título se separan de «Título por Autor en DeviantArt». Si el sitio no es conocido, se quita «www.» y el lema del sitio («Sitio - Lema» → «Sitio»). En Shutterstock el título se toma de la dirección y viene en inglés: el panel pide traducirlo. En Freepik, Magnific, Pexels y Pixabay, si la página no responde, el título se toma de la dirección y hay que revisar los acentos.
- **Enlace directo a un archivo de imagen** (.jpg, .png, .gif…): si es de upload.wikimedia.org se cambia por la página del archivo en Commons; si no, el panel deja la plantilla con [Autor], [Título] y [Sitio] y pide buscar la página donde se publicó la imagen.
- **Instituciones y obras como autor:** no se invierten. Se reconocen por palabras como Museo, Instituto, Universidad, Biblioteca, Codex/Códice, Encyclopedia, Gobierno, Secretaría, Centro, Grupo o Equipo, por empezar con artículo («The Florentine Codex», «El Colegio de México») o por ir en siglas (NASA, INEGI). Las páginas de imagen de World History Encyclopedia se tratan como imagen.
- **Autores de Commons:** se quitan «traducido por…», «trabajo propio», signos sueltos y paréntesis, y el nombre se invierte a «Apellido, I.».

**Completar datos (v3.1):** en páginas web e imágenes, debajo de la referencia aparece el desplegable «Completar datos» con Autor, Fecha, Título, Descripción y Sitio, ya llenos con lo que dio la página. Se abre solo cuando falta algo (los campos vacíos se marcan en amarillo) y la referencia se vuelve a armar mientras escribes, con el estilo de la casa. Si la fecha queda vacía se escribe (s.f.); si una imagen no tiene autor, va el sitio. Artículos de revista, libros y notas de periódico no lo muestran, para no perder su formato. Escribir en el formulario reemplaza lo que se haya editado a mano en el recuadro.


## Documento de referencias (v3.1)

Botón **«Generar documento de referencias»** en la pestaña **APA**. Junta las referencias del manuscrito y abre un documento nuevo con la plantilla del equipo (si la versión de Word no lo permite, ofrece descargarlo como `Nombre_Referencias.docx`):

- **Plantilla:** carta, márgenes de 3 cm, Segoe UI 12, interlineado sencillo y 8 pt después. «Referencias» (16 pt, negritas) › «Propósito Formativo N» o «Progresión N» (14 pt, negritas) › BIBLIOGRÁFICAS, DIGITALES, HEMEROGRÁFICAS, FIGURAS, TABLAS (12 pt, negritas; solo los que tienen entradas). Entradas con sangría francesa de 1.27 cm, alineadas a la izquierda, con sus cursivas.
- **Propósito o progresión:** el primer título de la primera página («PROPÓSITO FORMATIVO 1», «Progresión 3», aun con erratas); si no está, el nombre del archivo (Propósito1, PF1). Se puede escribir a mano en el panel.
- **Qué entra:** la sección de referencias y las líneas «Fuente:» con autor y año o con enlace. «Elaboración propia» no entra.
- **Figuras y tablas:** una «Fuente:» va a Figuras si hay una imagen justo antes (cada imagen cuenta una vez), un pie «Figura» cerca o si la referencia es de una imagen ([Imagen], [Fotografía]…); va a Tablas si hay un pie «Tabla» cerca. Llevan el número del pie o, si no hay, el de su orden («5.1.», «5.2.»…), en orden numérico.
- **Las demás:** volumen y número o DOI → Hemerográficas; URL → Digitales; sin URL → Bibliográficas (94 % de acierto con las listas del equipo). Orden alfabético y sin repetidas.
- El documento se arma tal como están las referencias en el manuscrito: conviene pasar antes la pestaña APA para que estén completas.

## Numeración de figuras, tablas y ejemplos

Apartado **Numeración** de Revisar (casilla «Revisar numeración» y, debajo, Figuras, Tablas y, en modo ciencias, Ejemplos). Revisa los pies y títulos que empiezan con «Figura», «Tabla» o «Ejemplo» y deja comentarios «Numeración» cuando:

- falta el formato #.# (p. ej., «Figura 3» en lugar de «Figura 1.3»);
- el primer número no coincide con la progresión o el propósito (se toma del nombre del archivo o del último encabezado «Progresión N» / «Propósito N»);
- la numeración no empieza en .1, salta un número, se repite o va fuera de orden;
- el texto menciona una figura, tabla o ejemplo que no existe («como se ve en la figura 1.6»).

El reporte muestra además la secuencia encontrada de cada tipo.


**Corregir numeración paso a paso (v3.1):** botón debajo de la casilla de numeración, en Revisar. Propone el número correcto de cada pie (Figura, Tabla o Ejemplo N.k, en orden dentro de la progresión o propósito; N sale del primer título de la primera página o del nombre del archivo) y actualiza las menciones del texto y de las instrucciones a Diseño que apuntaban al número viejo («la figura 5.3» → «la figura 5.2»). Reconoce los marcadores «#.#», los títulos con el número por delante («5.2 TABLA…») y con espacio («TABLA 5. 6»). Cada cambio se puede ver (Ir), aplicar (Cambiar), saltar (Omitir) o aplicar con todos los que quedan. Los pies sin formato N.M («Tabla 1») no se cuentan: los comenta la revisión.

**Pies de figura (v3.1, corrección automática):** «Figura 5.1: Título», «figura 5.1 Título» o «Fig. 5.1. Título» → «FIGURA 5.1. Título». No toca las frases que empiezan con «Figura 5.1 muestra…».

**Opciones (v3.1):** en Revisar → Correcciones, el apartado «Comentarios y verificaciones» tiene «Comentarios sobre manual» y, dependiendo de ella, «Borrar antes los comentarios previos de Didacteca». La numeración tiene su propio apartado, «Numeración», con la casilla general «Revisar numeración» y, debajo, Figuras, Tablas y, solo en modo ciencias, Ejemplos; el corrector paso a paso usa los mismos tipos. Para revisar solo la numeración, desmarca «Comentarios sobre manual».

## Modo ciencias (criterios de Exactas)


Con el modo ciencias también se usan los grupos de la lista cuya categoría lleva «(ciencias)»: hoy, **Unidades de medida** (joule → julio, hertz → hercio, watt → vatio, ampere → amperio, coulomb → culombio, volt → voltio, ohm → ohmio, farad → faradio, henry → henrio, erg → ergio, dyne → dina, curie → curio, röntgen → roentgen, con sus plurales). Solo se cambian en minúscula, para no tocar a Watt, Hertz, Ohm o Curie. Sin el modo ciencias esos grupos no se corrigen ni aparecen en Palabras.
Se activan con el interruptor **Modo ciencias**, arriba de Revisar, debajo del de modo inglés (v3.1; antes era una casilla en «Comentarios»). Sirve para correcciones y comentarios. Se activa solo si el nombre del archivo contiene Matem, Exactas, PM, Mate, Cálculo, Física, Química o CNEyT, y el panel recuerda tu elección. En modo inglés no aparece. Fuente: *Matemáticas · Criterios editoriales* (nov. 2026).

| Categoría | Qué revisa |
| --- | --- |
| **EX Números y operaciones** | Párrafo que inicia con número; «x» o «*» como multiplicación (debe ser ×); unidades unidas con punto o guion (debe ser ·); potencias con ^; m2, cm3, s2… sin superíndice. |
| **EX Ecuaciones** | Fracciones con barra, √, ∫, Σ, lim tecleados como texto. Se omiten si el párrafo ya tiene un objeto de ecuación. |
| **EX Ejemplos** | Título «Ejemplo #.#. Título» (máx. 20 palabras, sin punto final); enunciado impersonal e incisos A), B), C); «Solución» en negritas y cursivas; cada proceso numerado en primera persona del plural y terminado en (A), (D) o (R); que la solución tenga un resultado (R). En la solución no se aplica la regla de estilo impersonal del manual 10. |
| **EX Tablas** | Título «TABLA #.#. TÍTULO» en mayúsculas y negritas (en actividades, sin título); títulos de columna en mayúsculas; «Fuente: elaboración propia.» o «Fuente: Apellido, año.» debajo de cada tabla. |

Además:

- **Formato → Insertar:** botones para aspa (×), punto centrado (·) y signo menos (−).

Siguen siendo revisión manual: si un procedimiento debe ir con o sin formato de ecuación (sumas, restas y ecuaciones lineales van sin formato), la numeración continua o independiente entre incisos, los verbos de resultado y las guías de referencias y fuentes sugeridas (están como códigos QR en la presentación).



**Ciencias (v3.1, manual «Ciencias Exactas: manual de edición»):**

- **Colores:** con el modo ciencias el panel cambia a tinto (como el modo inglés cambia a azul) y se oculta el interruptor de modo inglés; para volver a verlo, desactiva el modo ciencias.
- **Leyes, teorías y teoremas en minúscula** (corrección automática, solo a mitad de oración; el nombre propio conserva la mayúscula): «el Teorema de Pitágoras» → «el teorema de Pitágoras», «el Principio de Arquímedes» → «el principio de Arquímedes», también postulado, axioma y conjetura; una lista de teorías («la Teoría de la Relatividad» → «la teoría de la relatividad», celular, atómica, de la evolución…); «Teoría de» solo si sigue un nombre propio («la teoría de Darwin»), para no tocar títulos de libros. Esto aplica siempre. **Solo en modo ciencias:** «la Ley de Ohm» → «la ley de Ohm», «la Primera Ley de Newton» → «la primera ley de Newton» (fuera de él, «Ley de…» suele ser una ley jurídica).
- **Elementos químicos en minúscula** (modo ciencias, a mitad de oración; el inicio de un inciso «a) Zinc» cuenta como inicio de oración): «el Oxígeno» → «el oxígeno», 113 nombres. Quedan fuera Mercurio, Plata, Oro, Cobre, Hierro, Indio, Estaño, Radio y Curio, que también son nombres propios frecuentes.
- **En redondas** (comentario «EX Nombres científicos y unidades» si van en cursiva): «sp.», «spp.» y «aff.» tras un género (Boletus spp.), y los símbolos de unidades después de una cifra (25 kg, 3 ml, 30 °C). Solo las unidades de dos letras o más (kg, km, ml, °C…): una m o una h en cursiva casi siempre es una variable bien escrita.
- **Unidad o variable** (espacio fino): las unidades de una letra (m, g, s, h, L, K, N, J, W, V, A) solo reciben espacio fino si van en redondas y no forman parte de una expresión («2 m + 3 n», «−8m⁶n³»). En cursiva son variables. «25 m2» solo recibe espacio fino si el 2 está en superíndice (metro cuadrado).
- **Insertar:** π, θ, α, β, flecha de reacción (→) y reacción reversible (⇌), en lugar de flecha, ✓ y ✗.
- **Signo menos y espacios** (corrección automática): en ciencias el guion nunca se usa en matemáticas, así que todo guion (- o –) pasa a signo menos (−), salvo palabras unidas («físico-químico»), códigos («COVID-19»), rangos de años y páginas («1642-1727», «pp. 27-30»), nombres químicos con localizadores («2-metilpropano»), segmentos («A–P»), fechas, teléfonos, URL y viñetas. Los operadores =, +, −, ×, ·, →, ⇌, <, >, ≤, ≥ llevan un espacio a cada lado («1+1=2» → «1 + 1 = 2»); el signo de un negativo va pegado («= −2», «por −1», «y −9»). No se tocan las cargas de los iones («Fe3+», «H+ (ac)») ni los estados de oxidación («(+1)»).
- **Superíndice tipográfico** (automático): los exponentes escritos con carácter especial (⁰ ¹ ² ³ ⁴ ⁵ ⁶ ⁷ ⁸ ⁹ ⁺ ⁻, por ejemplo «x⁴», «m²», «Fe³⁺») pasan a cifra o signo normal con formato de superíndice de Word, que se ve del tamaño y la altura correctos en Segoe UI. Va después del espacio fino («25 m²» recibe primero su espacio). Los subíndices especiales (₀ … ₉) no se tocan.
- **Formato de ecuación de Word:** los párrafos con una ecuación de Word no se corrigen ni se comentan; quedan para revisión manual. Los exponentes y subíndices que faltan (x2 sin superíndice, CO2 sin subíndice) también son manuales.
- **Coma antes de una ecuación → dos puntos** (automático): «Despejamos x y obtenemos,» seguido de una ecuación → «…obtenemos:».
- **Gerundios** (comentario «EX Ejemplos»): en la solución de un ejemplo, el paso que empieza con gerundio («Factorizando,») y no tiene ningún verbo en primera persona del plural; y el título de ejemplo que empieza con gerundio («Determinando…» → «Determinación de…»).
- **Términos:** «intercepción» → «intersección» (lista, categoría de ciencias).
- **Aspa:** «5 x 3» o «20 X 30 cm» (x entre números, con espacios) → «5 × 3» en automático. Pegada («5x3») puede ser 5x³: solo se comenta, y solo si el número que sigue a la x no está en superíndice («5x²y» es una potencia).
- **Menos ruido:** sin comentario de «que:», ni de minúscula tras dos puntos antes de una fórmula, símbolo, variable o número («NaCl: Cl = −1»); un guion pegado a una cifra recibe el comentario del signo menos, no el de raya de diálogo.

## Qué hay en la carpeta

| Archivo | Para qué sirve |
| --- | --- |
| `manifest.xml` | Le dice a Word dónde está el complemento. Es el archivo que se instala. |
| `taskpane.html`, `taskpane.js` | El panel. |
| `reglas.js` | Reglas, umbrales y textos de los comentarios. |
| `motor.js` | Las operaciones sobre el documento. |
| `lista.txt` | Lista de variantes del equipo. |
| `apa.js` | Generador de referencias APA. |
| `referencias.js` | Documento de referencias: lee las cursivas del HTML de Word y arma el .docx con la plantilla (sin bibliotecas). |
| `ortografia.js`, `diccionarios/` | Revisor ortográfico y diccionarios (español de México e inglés). |
| `aceptadas.txt` | Palabras que el revisor ortográfico acepta para todo el equipo. |
| `commands.html`, `assets/` | Archivos técnicos e íconos. |

## 1. Publicar la carpeta (una sola vez)

Word solo carga complementos desde una dirección `https://`. Lo más sencillo es GitHub Pages:

1. Crea una cuenta en github.com y un repositorio **público** llamado `didacteca-word`.
2. Sube todos los archivos de esta carpeta (incluida `assets/`) con **Add file → Upload files**.
3. Ve a **Settings → Pages**. En *Branch* elige `main` y `/ (root)`, y guarda.
4. En uno o dos minutos el sitio queda en `https://TU-USUARIO.github.io/didacteca-word/`.
5. En `manifest.xml`, reemplaza **todas** las apariciones de `USUARIO` por tu nombre de usuario de GitHub.

Si ya publicaste la v1.0, basta con subir los archivos nuevos encima. Word toma los cambios la próxima vez que abra el panel, sin reinstalar.

## 2. Instalar en Word

**Word en la web:** Inicio → Complementos → Más complementos → Mis complementos → *Cargar mi complemento* → `manifest.xml`.

**Word para Windows:**
1. Pon `manifest.xml` en una carpeta compartida (clic derecho → Propiedades → Compartir) y anota la ruta, por ejemplo `\\MI-PC\didacteca`.
2. Archivo → Opciones → Centro de confianza → Configuración del Centro de confianza → Catálogos de complementos de confianza.
3. Pega la ruta, pulsa *Agregar catálogo*, marca *Mostrar en el menú* y acepta.
4. Reinicia Word. Insertar → Mis complementos → *Carpeta compartida* → Didacteca.

**Word para Mac:** copia `manifest.xml` en `~/Library/Containers/com.microsoft.Word/Data/Documents/wef` (crea `wef` si no existe), reinicia Word y ve a Insertar → Mis complementos.

**Para todo el equipo (cuenta empresarial de Microsoft 365):** Centro de administración → Configuración → Aplicaciones integradas → *Cargar aplicaciones personalizadas* → `manifest.xml`.

El botón **Didacteca** aparece en la pestaña **Inicio**.

## 3. Flujo recomendado

1. Trabaja sobre una copia del manuscrito.
2. **Revisar** → deja marcadas las tres opciones y el control de cambios → *Revisar documento*.
3. Acepta o rechaza las correcciones marcadas y atiende los comentarios `[Didacteca · …]`.
4. **Revisar → Formato → Colores** cuando el texto esté limpio (instrucciones en amarillo, títulos en fucsia, fuentes, fichas y citas en verde). **Verificar** revisa la tipografía y los párrafos largos.
5. Antes de entregar: **Revisar** → *Quitar comentarios de Didacteca*.

## 4. Editar la lista de variantes

En **Palabras → Variantes**, sección «Lista de variantes»: escribe la forma correcta y su variante, elige si se corrige automáticamente y pulsa *Agregar a la lista*. Los botones de categoría filtran la lista; puedes buscar y quitar con × las palabras que agregaste. Tus palabras también se editan en «Mis palabras como texto (avanzado)».

Formato del archivo `lista.txt`:

```
# Nombre del bloque (aparece como categoría en el reporte)
forma preferida: variante, otra variante
periodo: período
? julio: joule        ← solo revisión manual (no se corrige en automático)
júnior: !junior       ← solo en minúscula (no toca «Junior»)
```

- Singular y plural van en líneas separadas.
- Si el nombre de la categoría lleva **«(ciencias)»** («# Unidades de medida (ciencias)»), el grupo solo se usa con el modo ciencias.
- **Autores (nombres en español):** Immanuel Kant, Karl Marx, Friedrich Nietzsche, Fiódor Dostoievski, León Tolstói, Antón Chéjov, Nikolái Gógol, Máximo Gorki, León Trotski, Iósif Stalin, Mijaíl Gorbachov, Piotr Chaikovski y Aleksandr Solzhenitsyn. Van con nombre completo para no tocar las fichas («Kant, E.»).
- **Lista del equipo:** edita `lista.txt` en GitHub (lápiz → *Commit changes*). Todos la reciben al abrir el panel.
- **Palabras propias:** lo que agregas en la pestaña *Lista* se guarda solo en esa computadora y se suma a la lista del equipo, que se sigue actualizando. Cuando una palabra tuya se sube a `lista.txt`, la copia local se quita sola.

## Si no ves los cambios del panel

Word guarda una copia del panel. Cierra Word por completo, borra el **contenido** de esta carpeta y vuelve a abrirlo (al pie del panel, el botón ⓘ junto a «Actualiza el panel de vez en cuando…» muestra estos pasos):

- Windows: `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef` (tecla Windows + R, pega la ruta y Enter).
- Después, abre Word y vuelve a activar el complemento: **Complementos > + Complementos > Carpeta compartida > Didacteca**.
- Word en la web: borra la caché del navegador.

## Pendiente de validar

Se probó con un Word simulado (reglas, correcciones, comentarios, formato y variantes). Falta probarlo en Word real con una copia de un manuscrito y ajustar los falsos positivos, igual que estaba pendiente con las macros. Siguen siendo revisión manual: respuestas en turquesa, uso de cursivas y negritas, jerarquía de viñetas, imperativo en actividades, persona gramatical en instrumentos de evaluación, coherencia y adecuación.

### Panel de revisión de comentarios (v3.1)
Después de **Revisar documento**, si quedaron comentarios por decidir, aparece un panel que los recorre uno por uno y lleva el cursor a cada uno:
- **Aprobar**: el comentario se queda y las revisiones siguientes lo ponen sin preguntar.
- **Omitir**: se queda y se pasa al siguiente; no se recuerda nada.
- **Ignorar**: se borra y no se vuelve a comentar en revisiones siguientes.

En los comentarios de fracción con diagonal («3/4»), el panel muestra la fracción apilada con numerador y denominador editables: **✓** la convierte en fracción de ecuación de Word y quita el comentario; **✗** la deja con diagonal, quita el comentario y no lo vuelve a poner.

Las decisiones se guardan solo en esta computadora (no en el documento ni en GitHub) y se pueden olvidar desde el pie del panel. Si no hay comentarios, el panel no aparece.

### Lenguaje incluyente (v3.1)
Se comentan como máximo 3 casos por documento (los 3 primeros en el texto); el reporte dice cuántos más se dejaron sin comentar.

### Controles de contenido protegidos (v3.1)
El texto dentro de un control de contenido bloqueado («No se puede editar el contenido») o de una lista desplegable o cuadro combinado no se corrige: Word no lo permite y respondía «GeneralException». Esos casos se cuentan en el reporte como «(sin cambiar: control de contenido protegido)». Los comentarios sí se ponen.

### Superíndices y subíndices (v3.1)
El signo menos, los espacios alrededor de operadores y el espacio fino no tocan texto en superíndice o subíndice: un exponente ya formateado («5.89 × 10⁻⁷ m») no se lee como resta («10 − 7») ni como cantidad con unidad («7 m»). Esos casos se cuentan como «(sin tocar: superíndice o subíndice)».
