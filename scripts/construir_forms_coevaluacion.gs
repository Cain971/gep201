/**
 * construir_forms_coevaluacion.gs — GEP201
 *
 * Genera los 4 Google Forms de coevaluación (RP1, RP2, RP3, TF) a partir de la
 * pestaña "Nomina" del Sheet de notas, instala el trigger onFormSubmit de ESTE
 * proyecto en cada uno y los mueve a la carpeta de Drive del curso.
 *
 * USO:  ejecutar construirFormsCoevaluacion()  VARIAS VECES.
 *   Cada corrida construye UN solo Form (el siguiente que falte) — así ninguna
 *   corrida se pasa del límite de 6 minutos de Apps Script. Además, en cada
 *   corrida verifica/repara el trigger de los Forms ya creados.
 *   El log dice cuántos faltan. Repetir hasta que diga "LISTO".
 *
 *   Si una corrida se corta a media construcción de un Form, ese Form queda
 *   en la RAÍZ de "Mi unidad" (no en la carpeta). Borrarlo a mano y volver a
 *   ejecutar.
 *
 * Regenerar en un semestre nuevo:
 *   1. Actualizar la pestaña Nomina (pegar el CSV nuevo de Moodle).
 *   2. Renombrar/archivar los Forms del semestre anterior.
 *   3. Ejecutar construirFormsCoevaluacion() las veces que haga falta.
 *
 * Depende de:  SHEET_ID, properCase() y COEVAL_Q1_TITULO definidos en Code.gs,
 * y de onFormSubmit() en el mismo proyecto.
 */

// Subcarpeta "2026-2" en Drive (0. Proyectos Claude Code/activos/docencia/gep201/; antes "GEP201 2026-2"). Se ubica por ID, no por nombre.
// En un semestre nuevo: crear "20XX-Y" junto a ella y poner aquí su id.
const COEVAL_FOLDER_ID = '1Ba5nB9av4-jJ8kMbUTaoDl1uT2jVdm0X';

const COEVAL_INSTRUMENTOS = [
  { tag: 'RP1', label: 'Reporte Parcial 1 (RP1)' },
  { tag: 'RP2', label: 'Reporte Parcial 2 (RP2)' },
  { tag: 'RP3', label: 'Reporte Parcial 3 (RP3)' },
  { tag: 'TF',  label: 'Trabajo Final (TF)' },
];

function coevalTitulo_(instr) {
  return 'Coevaluación de contribución grupal — ' + instr.label;
}

function coevalPortada_(label) {
  return [
    'Coevaluación de contribución grupal — ' + label,
    'GEP201 · Gestión Financiera del Estado',
    '',
    'Esta evaluación es anónima y forma parte del sistema de calificación individual del curso. Tu nombre no será visible para tus compañeros ni aparecerá asociado a tus respuestas en ningún reporte.',
    '',
    '¿Para qué sirve?',
    'La nota que el profesor asigna al trabajo grupal se ajusta individualmente según la contribución real de cada integrante. Esta evaluación es el mecanismo para hacer esa distinción de forma justa y transparente.',
    '',
    'Reglas importantes:',
    '• Asigna un puntaje distinto a cada compañero — no se permiten puntajes repetidos.',
    '• Evalúa solo a tus compañeros, no a ti mismo.',
    '• El plazo para completar este formulario se indica en el correo del profesor.',
    '• No completar el formulario en el plazo establecido tendrá consecuencias en tu propia calificación individual.',
  ].join('\n');
}

// Guía orientativa — visible en la pantalla donde el alumno asigna los puntajes.
const COEVAL_GUIA_SECCION = [
  'Asigna un puntaje de 0 a 100 a cada compañero según su contribución real. Usa un puntaje DISTINTO para cada persona.',
  '',
  // Una línea por franja (≤ 45 caracteres: cabe sin partirse también en celular).
  '80–100 · Excepcional: lideró y aportó calidad',
  '60–79 · Sólida: cumplió bien y a tiempo',
  '40–59 · Irregular: cumplió a medias o tarde',
  '0–39 · Mínima: no cumplió o aportó poco',
].join('\n');

const COEVAL_DECLARACION_HELP =
  'Al enviar confirmo que: (1) asigné un puntaje distinto a cada compañero; ' +
  '(2) los puntajes reflejan honestamente la contribución real de cada persona; ' +
  '(3) entiendo que las evaluaciones falsas o coordinadas pueden ser detectadas y afectar mi propia calificación.';


// Roster desde Nomina, ordenado por grupo y luego por nombre (igual que el
// dropdown de 2026-1). Nombre en formato "Apellidos, Nombres".
function coevalRosterOrdenado_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const values = ss.getSheetByName('Nomina').getDataRange().getValues();
  const roster = [];
  for (let i = 1; i < values.length; i++) {
    if (!values[i][2]) continue;
    roster.push({
      nombre: properCase(values[i][1]) + ', ' + properCase(values[i][0]),
      grupo: String(values[i][4]).trim(),
    });
  }
  roster.sort(function(a, b) {
    if (a.grupo !== b.grupo) return a.grupo < b.grupo ? -1 : 1;
    return a.nombre < b.nombre ? -1 : (a.nombre > b.nombre ? 1 : 0);
  });
  return roster;
}

// Busca el Form de un instrumento dentro de la carpeta del curso.
function coevalBuscarForm_(folder, instr) {
  const it = folder.getFilesByName(coevalTitulo_(instr));
  return it.hasNext() ? it.next() : null;
}

// Garantiza que exista exactamente un trigger onFormSubmit para ese formId.
function coevalAsegurarTrigger_(formId) {
  const existe = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onFormSubmit' && t.getTriggerSourceId() === formId;
  });
  if (existe) return 'trigger ok';
  ScriptApp.newTrigger('onFormSubmit').forForm(FormApp.openById(formId)).onFormSubmit().create();
  return 'trigger CREADO';
}

// Construye un Form completo y lo mueve a la carpeta del curso.
function coevalConstruirUnForm_(instr, roster, folder) {
  const numValidation = FormApp.createTextValidation()
    .setHelpText('Debe ser un número entre 0 y 100.')
    .requireNumberBetween(0, 100)
    .build();

  const form = FormApp.create(coevalTitulo_(instr));
  form.setTitle(coevalTitulo_(instr));   // título interno del Form (lo lee onFormSubmit)
  form.setDescription(coevalPortada_(instr.label));
  form.setProgressBar(true);
  try { form.setShowLinkToRespondAgain(false); } catch (x) {}
  try { form.setRequireLogin(true); } catch (x) {}
  try { form.setLimitOneResponsePerUser(true); } catch (x) {}
  try { form.setAllowResponseEdits(true); } catch (x) {}
  try {
    form.setEmailCollectionType(FormApp.EmailCollectionType.VERIFIED);
  } catch (x) {
    try { form.setCollectEmail(true); } catch (y) {}
  }

  // Q1 primero. Las opciones se agregan al final, cuando ya existen las
  // referencias a cada sección.
  const q1 = form.addListItem().setTitle(COEVAL_Q1_TITULO).setRequired(true);

  // Una sección (page break) por evaluador. Nunca ve su propio nombre.
  const seccionPorNombre = {};
  roster.forEach(function (ev, idx) {
    const pb = form.addPageBreakItem()
      .setTitle(ev.grupo)
      .setHelpText(COEVAL_GUIA_SECCION);

    // Al completar la sección anterior por avance lineal, saltar a "Enviar"
    // en vez de caer en la sección del siguiente evaluador.
    if (idx > 0) pb.setGoToPage(FormApp.PageNavigationType.SUBMIT);

    roster
      .filter(function (o) { return o.grupo === ev.grupo && o.nombre !== ev.nombre; })
      .forEach(function (mate) {
        form.addTextItem()
          .setTitle(mate.nombre)          // el título ES el nombre del evaluado
          .setRequired(true)
          .setValidation(numValidation);
      });

    form.addCheckboxItem()
      .setTitle('Declaración de honestidad')
      .setHelpText(COEVAL_DECLARACION_HELP)
      .setChoiceValues(['Confirmo'])
      .setRequired(true);

    seccionPorNombre[ev.nombre] = pb;
  });

  // Opciones de Q1: "GRUPO N: Apellidos, Nombres" → sección del evaluador.
  q1.setChoices(roster.map(function (ev) {
    return q1.createChoice(ev.grupo + ': ' + ev.nombre, seccionPorNombre[ev.nombre]);
  }));

  // Mover de la raíz de Drive a la carpeta del curso (recién ahora: si algo
  // falla antes, el Form queda en la raíz y es fácil de detectar y borrar).
  const file = DriveApp.getFileById(form.getId());
  folder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);
}


function construirFormsCoevaluacion() {
  const roster = coevalRosterOrdenado_();
  if (roster.length < 2) throw new Error('Nomina vacía o con menos de 2 alumnos.');
  const folder = DriveApp.getFolderById(COEVAL_FOLDER_ID);

  // 1. Construir el SIGUIENTE Form que falte (solo uno por corrida).
  let construido = null;
  for (let i = 0; i < COEVAL_INSTRUMENTOS.length; i++) {
    if (coevalBuscarForm_(folder, COEVAL_INSTRUMENTOS[i])) continue;
    coevalConstruirUnForm_(COEVAL_INSTRUMENTOS[i], roster, folder);
    construido = COEVAL_INSTRUMENTOS[i].tag;
    break;
  }

  // 2. Asegurar el trigger onFormSubmit en cada Form ya existente.
  const estado = [];
  let faltan = 0;
  COEVAL_INSTRUMENTOS.forEach(function (instr) {
    const file = coevalBuscarForm_(folder, instr);
    if (!file) { estado.push(instr.tag + ': FALTA'); faltan++; return; }
    const f = FormApp.openById(file.getId());
    if (f.getTitle() !== coevalTitulo_(instr)) f.setTitle(coevalTitulo_(instr));  // reparar título
    estado.push(instr.tag + ': ' + coevalAsegurarTrigger_(file.getId()) +
      '  ·  título="' + f.getTitle() + '"' +
      '  ·  responder: ' + f.getPublishedUrl());
  });

  Logger.log(
    (construido ? ('Form construido en esta corrida: ' + construido) : 'Ningún Form nuevo en esta corrida.') +
    '\n\n' + estado.join('\n') + '\n\n' +
    (faltan ? ('>>> Faltan ' + faltan + ' Form(s). Vuelve a ejecutar construirFormsCoevaluacion().')
            : '>>> LISTO: los 4 Forms existen y tienen trigger onFormSubmit.')
  );
}


/**
 * Verificación de SOLO LECTURA (no escribe nada): para cada uno de los 4 Forms,
 * comprueba que cada nombre (opciones de Q1 y títulos de casilla) encuentre su
 * fila en Ajustes_Coeval con la misma lógica que usa onFormSubmit, que el grupo
 * coincida, y que el Form tenga su trigger. Correr antes de abrir cada coevaluación.
 */
function coevalVerificarForms() {
  const roster = coevalRoster_(SpreadsheetApp.openById(SHEET_ID));
  const folder = DriveApp.getFolderById(COEVAL_FOLDER_ID);
  const triggers = ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'onFormSubmit'; })
    .map(function (t) { return t.getTriggerSourceId(); });
  const out = ['Filas en Ajustes_Coeval: ' + Object.keys(roster).length];

  COEVAL_INSTRUMENTOS.forEach(function (instr) {
    const file = coevalBuscarForm_(folder, instr);
    if (!file) { out.push(instr.tag + ': FORM NO ENCONTRADO'); return; }
    const form = FormApp.openById(file.getId());
    const problemas = [];
    let casillas = 0;
    form.getItems().forEach(function (it) {
      const titulo = String(it.getTitle()).trim();
      if (titulo === COEVAL_Q1_TITULO) {
        it.asListItem().getChoices().forEach(function (c) {
          const v = c.getValue(), sep = v.indexOf(': ');
          const r = roster[coevalClave_(v.slice(sep + 2))];
          if (!r) problemas.push('Q1 sin fila: "' + v + '"');
          else if (r.grupo !== v.slice(0, sep)) problemas.push('Q1 grupo distinto: "' + v + '" vs ' + r.grupo);
        });
      } else if (it.getType() === FormApp.ItemType.TEXT) {
        casillas++;
        if (!roster[coevalClave_(titulo)]) problemas.push('casilla sin fila: "' + titulo + '"');
      }
    });
    out.push(instr.tag + ': ' + casillas + ' casillas · trigger ' +
      (triggers.indexOf(file.getId()) >= 0 ? 'OK' : 'FALTA') +
      ' · acepta respuestas: ' + (form.isAcceptingResponses() ? 'sí' : 'NO') +
      ' · respuestas: ' + form.getResponses().length +
      (problemas.length ? '\n   ✗ ' + problemas.join('\n   ✗ ') : ' · nombres OK'));
  });
  Logger.log(out.join('\n'));
}


/**
 * Reaplica la portada (coevalPortada_) a los 4 Forms y deja aceptando
 * respuestas SOLO a los instrumentos de COEVAL_ABIERTOS. No toca preguntas,
 * secciones ni respuestas. Editar COEVAL_ABIERTOS y volver a ejecutar al abrir
 * la coevaluación siguiente.
 */
const COEVAL_ABIERTOS = ['RP1', 'RP2'];

function coevalAplicarPortadaYEstado() {
  const folder = DriveApp.getFolderById(COEVAL_FOLDER_ID);
  const out = [];
  COEVAL_INSTRUMENTOS.forEach(function (instr) {
    const file = coevalBuscarForm_(folder, instr);
    if (!file) { out.push(instr.tag + ': FORM NO ENCONTRADO'); return; }
    const form = FormApp.openById(file.getId());
    form.setDescription(coevalPortada_(instr.label));
    const abierto = COEVAL_ABIERTOS.indexOf(instr.tag) >= 0;
    form.setAcceptingResponses(abierto);
    // Mensaje de Form cerrado: Forms lo rechaza a veces ("Invalid data updating
    // form"); es cosmético, así que no debe cortar la corrida.
    if (!abierto) try { form.setCustomClosedFormMessage(
      'Esta coevaluación no está abierta. El profesor avisará por correo cuándo completarla.'); } catch (x) {}
    out.push(instr.tag + ': portada actualizada · ' + (abierto ? 'ABIERTO' : 'cerrado'));
  });
  Logger.log(out.join('\n'));
}


/**
 * Reaplica la guía de puntajes (COEVAL_GUIA_SECCION) a todas las secciones de
 * los Forms de COEVAL_GUIA_EN. Solo cambia el texto de ayuda de cada sección.
 */
const COEVAL_GUIA_EN = ['RP1', 'RP2', 'RP3', 'TF'];

function coevalAplicarGuia() {
  const folder = DriveApp.getFolderById(COEVAL_FOLDER_ID);
  const out = [];
  COEVAL_GUIA_EN.forEach(function (tag) {
    const instr = COEVAL_INSTRUMENTOS.filter(function (x) { return x.tag === tag; })[0];
    const file = instr && coevalBuscarForm_(folder, instr);
    if (!file) { out.push(tag + ': FORM NO ENCONTRADO'); return; }
    const secciones = FormApp.openById(file.getId()).getItems(FormApp.ItemType.PAGE_BREAK);
    secciones.forEach(function (it) { it.asPageBreakItem().setHelpText(COEVAL_GUIA_SECCION); });
    out.push(tag + ': guía actualizada en ' + secciones.length + ' secciones');
  });
  Logger.log(out.join('\n'));
}


/**
 * Quita a UN alumno de UN Form de coevaluación (p. ej. alguien que sale del
 * grupo y que el docente evalúa aparte). Hace tres cosas:
 *   1. lo saca de las opciones de Q1 (ya no puede elegirse como evaluador);
 *   2. borra su sección de evaluador completa;
 *   3. borra la casilla con su nombre en la sección de cada compañero.
 * No toca respuestas ya enviadas ni el resto del Form.
 *
 * @param {string}  tag     'RP1' | 'RP2' | 'RP3' | 'TF'
 * @param {string}  nombre  "Apellidos, Nombres" (tildes/mayúsculas da igual)
 * @param {boolean} aplicar false = SIMULACRO (solo informa); true = borra
 *
 * Los nombres NO se escriben en este archivo (el repo es público): se llama
 * desde un envoltorio pegado solo en el editor de Apps Script, p. ej.
 *   function quitarAlumnoRP2_simular() { coevalQuitarAlumno('RP2', 'Apellidos, Nombres', false); }
 *   function quitarAlumnoRP2()         { coevalQuitarAlumno('RP2', 'Apellidos, Nombres', true);  }
 * Correr SIEMPRE primero el simulacro y revisar el log.
 */
function coevalQuitarAlumno(tag, nombre, aplicar) {
  const instr = COEVAL_INSTRUMENTOS.filter(function (x) { return x.tag === tag; })[0];
  if (!instr) throw new Error('Instrumento desconocido: ' + tag);
  const file = coevalBuscarForm_(DriveApp.getFolderById(COEVAL_FOLDER_ID), instr);
  if (!file) throw new Error('Form no encontrado: ' + tag);
  const form = FormApp.openById(file.getId());
  const clave = coevalClave_(nombre);
  const items = form.getItems();
  const out = [(aplicar ? 'APLICANDO' : 'SIMULACRO') + ' · ' + tag + ' · "' + nombre + '"'];

  // --- Q1: localizar la opción del alumno y su sección ---
  let q1 = null;
  items.forEach(function (it) {
    if (String(it.getTitle()).trim() === COEVAL_Q1_TITULO) q1 = it.asListItem();
  });
  if (!q1) throw new Error('No encontré la pregunta Q1 "' + COEVAL_Q1_TITULO + '".');
  const choices = q1.getChoices();
  const nombreDeOpcion = function (c) { const v = c.getValue(); return coevalClave_(v.slice(v.indexOf(': ') + 2)); };
  const opcion = choices.filter(function (c) { return nombreDeOpcion(c) === clave; })[0];
  if (!opcion) {
    throw new Error('No hay opción en Q1 para "' + nombre + '". Opciones: ' +
      choices.map(function (c) { return c.getValue(); }).join(' | '));
  }
  out.push('Q1: opción a quitar → "' + opcion.getValue() + '"  (' + choices.length + ' → ' + (choices.length - 1) + ' opciones)');

  // --- Índices a borrar ---
  const borrar = {};   // índice → descripción
  const pb = opcion.getPageNavigationType() === FormApp.PageNavigationType.GO_TO_PAGE ? opcion.getGotoPage() : null;
  if (pb) {
    const ini = items.map(function (it) { return it.getId(); }).indexOf(pb.getId());
    let fin = items.length;
    for (let i = ini + 1; i < items.length; i++) {
      if (items[i].getType() === FormApp.ItemType.PAGE_BREAK) { fin = i; break; }
    }
    for (let i = ini; i < fin; i++) borrar[i] = 'sección propia: ' + items[i].getType() + ' "' + items[i].getTitle() + '"';
  } else {
    out.push('⚠ La opción de Q1 no apunta a una sección; no se borra sección propia.');
  }
  items.forEach(function (it, i) {
    if (it.getType() === FormApp.ItemType.TEXT && coevalClave_(it.getTitle()) === clave && !(i in borrar)) {
      borrar[i] = 'casilla en la sección de un compañero';
    }
  });
  const idxs = Object.keys(borrar).map(Number).sort(function (a, b) { return b - a; });
  out.push('Elementos a borrar (' + idxs.length + '):');
  idxs.slice().reverse().forEach(function (i) { out.push('   · [' + i + '] ' + borrar[i]); });

  if (aplicar) {
    // 1) Q1 sin la opción (conservando la navegación de las demás).
    q1.setChoices(choices
      .filter(function (c) { return nombreDeOpcion(c) !== clave; })
      .map(function (c) {
        return c.getPageNavigationType() === FormApp.PageNavigationType.GO_TO_PAGE
          ? q1.createChoice(c.getValue(), c.getGotoPage())
          : q1.createChoice(c.getValue());
      }));
    // 2) Borrar de atrás hacia adelante (los índices bajos no se mueven).
    idxs.forEach(function (i) { form.deleteItem(i); });
    // 3) Reafirmar la navegación de las secciones (todas menos la primera → Enviar).
    form.getItems(FormApp.ItemType.PAGE_BREAK).forEach(function (it, k) {
      if (k > 0) it.asPageBreakItem().setGoToPage(FormApp.PageNavigationType.SUBMIT);
    });
    out.push('✔ Hecho. Corre coevalVerificarForms() para confirmar.');
  } else {
    out.push('(Simulacro: no se cambió nada. Si todo se ve bien, vuelve a correr con aplicar = true.)');
  }
  Logger.log(out.join('\n'));
}


/**
 * DIAGNÓSTICO de solo lectura de la cadena Form → Sheet, útil después de quitar
 * a un alumno de un grupo (ver coevalQuitarAlumno). No escribe nada.
 *   1. Hojas y datos ya recibidos en "Coevaluacion" (por instrumento).
 *   2. Cuánto aparece el alumno retirado en esos datos (como evaluador/evaluado).
 *   3. Su fila en Ajustes_Coeval y Consolidacion, y errores (#DIV/0!, #VALUE!…)
 *      en Ajustes_Coeval / Consolidacion / Vista_PAIDEIA.
 *   4. Para cada Form: que cada evaluador (opción de Q1) tenga una sección con
 *      exactamente los compañeros que Ajustes_Coeval dice que tiene su grupo
 *      (sin el retirado, si ese Form ya no lo incluye), y que cada casilla
 *      encuentre su fila (lo que necesita onFormSubmit para escribir).
 * @param {string} nombreRetirado "Apellidos, Nombres" (se pasa desde un
 *   envoltorio del editor: los nombres no se escriben en este archivo público).
 */
function coevalDiagnosticoSheet(nombreRetirado) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const clave = coevalClave_(nombreRetirado || '');
  const out = ['DIAGNÓSTICO Form → Sheet (solo lectura)'];

  // 1-2. Hoja Coevaluacion
  const co = ss.getSheetByName('Coevaluacion');
  if (!co) { out.push('✗ No existe la hoja Coevaluacion'); Logger.log(out.join('\n')); return; }
  const cv = co.getDataRange().getValues();
  out.push('Hojas: ' + ss.getSheets().map(function (s) { return s.getName(); }).join(', '));
  out.push('Coevaluacion: ' + Math.max(cv.length - 1, 0) + ' filas · encabezado: ' + cv[0].join(' | '));
  const porInstr = {};
  for (let i = 1; i < cv.length; i++) {
    const ins = String(cv[i][1]).trim(); if (!ins) continue;
    const o = porInstr[ins] || (porInstr[ins] = { filas: 0, evaluadores: {}, comoEvaluador: 0, comoEvaluado: 0 });
    o.filas++;
    o.evaluadores[coevalClave_(cv[i][2])] = true;
    if (clave && coevalClave_(cv[i][2]) === clave) o.comoEvaluador++;
    if (clave && coevalClave_(cv[i][4]) === clave) o.comoEvaluado++;
  }
  Object.keys(porInstr).forEach(function (k) {
    const o = porInstr[k];
    out.push('  ' + k + ': ' + o.filas + ' filas · ' + Object.keys(o.evaluadores).length + ' evaluadores' +
      (clave ? ' · retirado: evaluó en ' + o.comoEvaluador + ' filas, evaluado en ' + o.comoEvaluado : ''));
  });
  if (!Object.keys(porInstr).length) out.push('  (sin respuestas todavía)');

  // 3. Fila del retirado y errores en hojas de fórmulas
  ['Ajustes_Coeval', 'Consolidacion', 'Vista_PAIDEIA'].forEach(function (nombreHoja) {
    const sh = ss.getSheetByName(nombreHoja);
    if (!sh) { out.push('✗ No existe la hoja ' + nombreHoja); return; }
    const vals = sh.getDataRange().getDisplayValues();
    const errores = [];
    let filaRetirado = null;
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < vals[r].length; c++) {
        if (/^#(N\/A|VALUE|REF|DIV\/0|NAME|NUM|NULL|ERROR)/i.test(vals[r][c])) {
          errores.push(sh.getRange(r + 1, c + 1).getA1Notation() + '=' + vals[r][c]);
        }
        if (clave && c < 3 && filaRetirado === null && coevalClave_(vals[r][c]) === clave) filaRetirado = r;
      }
    }
    out.push(nombreHoja + ': ' + (vals.length) + ' filas · errores: ' +
      (errores.length ? errores.length + ' → ' + errores.slice(0, 15).join(', ') : 'ninguno'));
    if (filaRetirado !== null) {
      out.push('  fila del retirado (' + (filaRetirado + 1) + '): ' + vals[filaRetirado].join(' | '));
    }
  });

  // 4. Cada Form: secciones vs. grupos de Ajustes_Coeval
  const rosterAC = coevalRoster_(ss);
  const miembros = {};
  Object.keys(rosterAC).forEach(function (k) {
    const g = rosterAC[k].grupo; (miembros[g] = miembros[g] || []).push(k);
  });
  const folder = DriveApp.getFolderById(COEVAL_FOLDER_ID);
  COEVAL_INSTRUMENTOS.forEach(function (instr) {
    const file = coevalBuscarForm_(folder, instr);
    if (!file) { out.push(instr.tag + ': FORM NO ENCONTRADO'); return; }
    const form = FormApp.openById(file.getId());
    const items = form.getItems();
    const peersPorSeccion = {};
    let actual = null, casillasSinFila = 0;
    items.forEach(function (it) {
      if (it.getType() === FormApp.ItemType.PAGE_BREAK) { actual = it.getId(); peersPorSeccion[actual] = []; }
      else if (it.getType() === FormApp.ItemType.TEXT && actual !== null) {
        const k = coevalClave_(it.getTitle());
        if (!rosterAC[k]) casillasSinFila++;
        peersPorSeccion[actual].push(k);
      }
    });
    let q1 = null;
    items.forEach(function (it) { if (String(it.getTitle()).trim() === COEVAL_Q1_TITULO) q1 = it.asListItem(); });
    const choices = q1.getChoices();
    const incluyeRetirado = !!clave && choices.some(function (c) {
      return coevalClave_(c.getValue().slice(c.getValue().indexOf(': ') + 2)) === clave;
    });
    const problemas = [];
    choices.forEach(function (c) {
      const v = c.getValue(), sep = v.indexOf(': ');
      const ev = coevalClave_(v.slice(sep + 2)), grupo = v.slice(0, sep);
      const pg = c.getPageNavigationType() === FormApp.PageNavigationType.GO_TO_PAGE ? c.getGotoPage() : null;
      if (!pg || !peersPorSeccion[pg.getId()]) { problemas.push('sin sección: "' + v + '"'); return; }
      const esperado = (miembros[grupo] || []).filter(function (k) {
        return k !== ev && (incluyeRetirado || k !== clave);
      }).sort();
      const real = peersPorSeccion[pg.getId()].slice().sort();
      if (esperado.join('|') !== real.join('|')) {
        problemas.push('compañeros distintos para "' + v + '": esperados ' + esperado.length + ', en el Form ' + real.length);
      }
    });
    out.push(instr.tag + ': ' + choices.length + ' evaluadores · retirado ' + (incluyeRetirado ? 'SIGUE en el Form' : 'ya no está') +
      ' · casillas sin fila: ' + casillasSinFila +
      (problemas.length ? '\n   ✗ ' + problemas.join('\n   ✗ ') : ' · secciones = grupos del Sheet ✔'));
  });
  Logger.log(out.join('\n'));
}


/**
 * Utilitario: lista los triggers onFormSubmit instalados por este proyecto.
 */
function coevalListarTriggers() {
  const t = ScriptApp.getProjectTriggers()
    .filter(function (x) { return x.getHandlerFunction() === 'onFormSubmit'; });
  Logger.log('Triggers onFormSubmit: ' + t.length);
  t.forEach(function (x) { Logger.log('  ' + x.getUniqueId() + '  source=' + x.getTriggerSourceId()); });
}
