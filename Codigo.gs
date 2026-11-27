/******************************************************
 * INSUMOS MANUALES DE ESTIMACIÓN (FLUJO INDEPENDIENTE)
 *
 * Genera una hoja por curso objetivo ofertado en el período,
 * filtrando por carrera objetivo, con un formato compacto para
 * análisis manual y cuatro valores resumen:
 *   - HABILITADOS
 *   - REPRUEBAN
 *   - PASAN
 *   - PASAN PRIMER INGRESO (alumnos de Plan Común que se estima elegirán esta
 *     especialidad y aprobarán el prerrequisito compartido; no forman parte del
 *     listado por RUT porque su CUMPLIMIENTO MALLA aún no proyecta este curso)
 ******************************************************/

const MANUAL_CONFIG = {
  SHEET_CUMPLIMIENTO: 'CUMPLIMIENTO MALLA',
  SHEET_HISTORICO: 'HISTORICO REPROBADOS',
  SHEET_INSCRITOS: 'RAMOS INSCRITOS POR PERIODO',
  SHEET_INSCRITOS_ESPEJO: 'RAMOS INSCRITOS ESPEJO',
  EQUIV_SHEETS: ['ICC', 'ICI', 'ICE', 'IOC', 'ICA', 'ICQ'],
  VALID_MAJORS: ['ING', 'ICA', 'ICC', 'ICQ', 'IOC', 'ICI', 'ICE'],
  HEADER_ALIASES: {
    CODIGO: ['CODIGO', 'Código', 'CODIGO 2026', 'Código 2026'],
    TITULO: ['TITULO', 'Título', 'Curso', 'Asignatura', 'ASIGNATURA', 'NOMBRE ASIGNATURA'],
    REQUISITOS: ['Requisitos'],
    SECCIONES_10: ['Secciones Sem 10'],
    SECCIONES_20: ['Secciones Sem 20'],
    RUT: ['RUT'],
    CATALOGO: ['CATALOGO', 'PERIODO CATALOGO', 'PER. CATALOGO'],
    CARRERA: ['CARRERA'],
    PROGRAMA: ['PROGRAMA'],
    MENCION: ['MENCION', 'MENCIÓN'],
    NOTA: ['NOTA'],
    ESTADO: ['ESTADO', 'ESTADO CURSO', 'ESTADO_CURSO'],
    // Columnas que agrega BBDD MAESTRA CENTRALIZADA en RA311_ENRIQUECIDO (opcionales):
    ESTADO_ASIGNATURA: ['ESTADO ASIGNATURA'],
    VECES_REPROBADA: ['VECES REPROBADA'],
    PE_VIGENTE: ['PE VIGENTE'],
    CAMBIO_PE: ['CAMBIO A PE NUEVO'],
    REGLA: ['REGLA'],
    DESCRIPCION_REGLA: ['DESCRIPCION REGLA', 'DESCRIPCIÓN REGLA'],
    MATERIA: ['MATERIA'],
    CURSO: ['CURSO'],
    ASIGNATURA: ['ASIGNATURA']
  },
  HOMOLOGATION_HEADER_KEYWORDS: [
    'HOMOLOG',
    'CODIGO PE OLD',
    'CODIGO HOMOLOGADO',
    'CURSO HOMOLOGADO',
    'CODIGOS BANNER',
    'COINCIDENCIA',
    'LISTA CRUZADA'
  ]
};

/******************************************************
 * PLANIFICACIÓN DE SECCIONES POR SEMESTRE (PRESUPUESTO -> CUPOS)
 *
 * Flujo de dos pasos, pensado para correr después de generar los
 * insumos manuales (arriba) y de llenar a mano la celda "CUPOS" en
 * cada hoja de curso de los archivos "CUPOS <periodo> <carrera>":
 *   1) "Armar planificación de secciones": lee la hoja PRESUPUESTO,
 *      y para cada curso crea una fila por sección según el número
 *      de secciones de la columna del período (ej. columna 202710),
 *      en una hoja nueva "PROGRAMACION <periodo>".
 *   2) "Completar CUPOS desde archivos generados": para cada curso de
 *      esa hoja, busca su archivo externo "CUPOS <periodo> <carrera>"
 *      (la carrera se deduce del prefijo del código), encuentra la
 *      hoja del curso, lee el valor que se haya escrito a mano en la
 *      fila "CUPOS", y lo reparte en partes iguales entre las
 *      secciones de ese curso (el resto de la división, si lo hay,
 *      se asigna a las primeras secciones para que la suma cuadre
 *      exactamente con el total).
 ******************************************************/
const PLANNING_CONFIG = {
  SHEET_PRESUPUESTO: 'PRESUPUESTO',
  SHEET_CONSOLIDADO_NRC: 'CONSOLIDADO NRC',
  SECCIONES_SHEET_PREFIX: 'PROGRAMACION '
};

/******************************************************
 * CONFIGURACIÓN TRANSVERSAL (hoja "CONFIGURACION")
 *
 * El período objetivo es el mismo durante todo el proceso (generar
 * insumos manuales, armar la planificación de secciones y completar
 * CUPOS), así que en vez de preguntarlo cada vez se guarda una sola
 * vez en la hoja "CONFIGURACION" y de ahí se lee en los tres pasos.
 * Si todavía no está configurado, se pregunta la primera vez (igual
 * que antes) y la respuesta queda guardada para las próximas.
 ******************************************************/
const SHARED_CONFIG = {
  SHEET_CONFIGURACION: 'CONFIGURACION',
  LABEL_PERIODO: 'PERIODO OBJETIVO'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Insumos Manuales')
    .addItem('Configurar período objetivo', 'configurarPeriodoObjetivoStandalone')
    .addItem('Configurar catálogos por carrera', 'configurarCatalogosPorCarreraStandalone')
    .addItem('Configurar elección de especialidad', 'configurarEleccionEspecialidadStandalone')
    .addItem('Configurar homologaciones no equivalentes', 'configurarHomologacionesNoEquivalentesStandalone')
    .addItem('Revisar equivalencias', 'revisarEquivalenciasStandalone')
    .addSeparator()
    .addItem('Generar insumos manuales', 'generateManualEstimationInputsStandalone')
    .addSeparator()
    .addItem('1) Armar planificación de secciones (PRESUPUESTO)', 'generateSeccionesPlanificacionStandalone')
    .addItem('2) Completar CUPOS desde archivos generados', 'completarCuposDesdeArchivosGeneradosStandalone')
    .addToUi();
}

// Lee el período objetivo ya configurado en la hoja CONFIGURACION. Devuelve '' si la
// hoja no existe, no tiene la fila esperada, o el valor guardado no tiene formato YYYYPP.
function readConfiguredTargetPeriod_(ss) {
  const sh = ss.getSheetByName(SHARED_CONFIG.SHEET_CONFIGURACION);
  if (!sh) return '';
  const values = sh.getDataRange().getValues();
  for (let r = 0; r < values.length; r++) {
    const label = normalizeManualTitleKey_(values[r][0]);
    if (label === normalizeManualTitleKey_(SHARED_CONFIG.LABEL_PERIODO)) {
      const value = String(values[r][1] || '').trim();
      return /^\d{6}$/.test(value) ? value : '';
    }
  }
  return '';
}

// Guarda el período objetivo en la hoja CONFIGURACION, creándola (con encabezado y
// descripción) si todavía no existe.
function writeConfiguredTargetPeriod_(ss, period) {
  let sh = ss.getSheetByName(SHARED_CONFIG.SHEET_CONFIGURACION);
  if (!sh) {
    sh = ss.insertSheet(SHARED_CONFIG.SHEET_CONFIGURACION);
    sh.getRange(1, 1, 1, 3).setValues([['PARÁMETRO', 'VALOR', 'DESCRIPCIÓN']]);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
    sh.getRange(2, 1, 1, 3).setValues([[
      SHARED_CONFIG.LABEL_PERIODO,
      period,
      'Período que se está programando (formato YYYYPP, ej. 202710). Se usa en todo el proceso: generación de insumos manuales, planificación de secciones y completado de CUPOS.'
    ]]);
    sh.setFrozenRows(1);
    autoResizeAllColumns_(sh);
    return;
  }
  const values = sh.getDataRange().getValues();
  for (let r = 0; r < values.length; r++) {
    const label = normalizeManualTitleKey_(values[r][0]);
    if (label === normalizeManualTitleKey_(SHARED_CONFIG.LABEL_PERIODO)) {
      sh.getRange(r + 1, 2).setValue(period);
      return;
    }
  }
  sh.getRange(values.length + 1, 1, 1, 2).setValues([[SHARED_CONFIG.LABEL_PERIODO, period]]);
}

// Devuelve el período objetivo ya configurado sin preguntar nada; si todavía no está
// configurado, pregunta una sola vez con el prompt dado y guarda la respuesta para que
// los demás pasos del proceso no vuelvan a preguntar. Devuelve '' si el usuario cancela
// o ingresa un valor inválido (el llamador debe simplemente retornar en ese caso).
function getOrPromptTargetPeriod_(ss, ui, promptTitle, promptMessage) {
  const configured = readConfiguredTargetPeriod_(ss);
  if (configured) return configured;

  const resp = ui.prompt(promptTitle, promptMessage, ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return '';

  const period = String(resp.getResponseText()).trim();
  if (!/^\d{6}$/.test(period)) {
    ui.alert('Período inválido. Debe tener formato YYYYPP, por ejemplo 202710.');
    return '';
  }
  writeConfiguredTargetPeriod_(ss, period);
  return period;
}

/******************************************************
 * FUENTES EN OTROS ARCHIVOS (filas "FUENTE ..." de la hoja CONFIGURACION)
 *
 * Por defecto cada hoja de datos (CUMPLIMIENTO MALLA, HISTORICO REPROBADOS, catálogos, hojas
 * de homologación, ...) se lee del mismo archivo donde corre el script. Para no mantener
 * copias pegadas a mano, cualquiera de ellas puede leerse directamente desde otro archivo de
 * Drive —por ejemplo, el de BBDD MAESTRA CENTRALIZADA— agregando filas a CONFIGURACION:
 *
 *   PARÁMETRO                    | VALOR (ID o URL del archivo) | HOJA EN ESE ARCHIVO (opcional)
 *   FUENTE CUMPLIMIENTO MALLA    | 1AbC...                       | RA311_ENRIQUECIDO
 *   FUENTE HOMOLOGACIONES        | 1XyZ...                       |
 *   FUENTE CATALOGOS             | 1Def...                       |
 *
 * "FUENTE <nombre de hoja>" redirige esa hoja puntual. Además hay dos grupos:
 *   - FUENTE HOMOLOGACIONES: todas las hojas de homologación por carrera (ICI, IOC, ...).
 *   - FUENTE CATALOGOS: todas las hojas cuyo nombre empieza con "CATALOGO" y PE VIGENTES.
 * Si la tercera columna está vacía, se busca una hoja con el mismo nombre en el otro archivo.
 * Una fila de hoja puntual tiene prioridad sobre la de su grupo. Las hojas que el script
 * escribe (PROGRAMACION, hojas de configuración, reportes) siempre quedan en este archivo.
 ******************************************************/
const SOURCE_CONFIG = {
  PREFIX: 'FUENTE ',
  GROUP_HOMOLOGACIONES: 'HOMOLOGACIONES',
  GROUP_CATALOGOS: 'CATALOGOS'
};

// Caché por ejecución: especificaciones leídas de CONFIGURACION y archivos ya abiertos.
let SOURCE_SPECS_CACHE_ = null;
const SOURCE_SPREADSHEET_CACHE_ = {};

function extractDriveFileId_(value) {
  const s = String(value || '').trim();
  const m = s.match(/\/d\/([a-zA-Z0-9_-]{20,})/) || s.match(/^([a-zA-Z0-9_-]{20,})$/);
  return m ? m[1] : '';
}

// { 'CUMPLIMIENTO MALLA': {fileId, sheetName}, 'HOMOLOGACIONES': {...}, ... } (claves normalizadas)
function readSourceSpecs_(ss) {
  if (SOURCE_SPECS_CACHE_) return SOURCE_SPECS_CACHE_;
  const specs = {};
  const sh = ss.getSheetByName(SHARED_CONFIG.SHEET_CONFIGURACION);
  if (sh) {
    sh.getDataRange().getValues().forEach(row => {
      const label = normalizeManualTitleKey_(row[0]);
      if (label.indexOf(SOURCE_CONFIG.PREFIX) !== 0) return;
      const key = label.slice(SOURCE_CONFIG.PREFIX.length).trim();
      const fileId = extractDriveFileId_(row[1]);
      const sheetName = String(row[2] || '').trim();
      // VALOR vacío + nombre de hoja: otra hoja de ESTE archivo (p. ej. CUMPLIMIENTO MALLA ->
      // RA311_ENRIQUECIDO cuando BBDD corre en la misma planilla).
      if (!key || (!fileId && !sheetName)) return;
      specs[key] = { fileId, sheetName };
    });
  }
  SOURCE_SPECS_CACHE_ = specs;
  return specs;
}

// Especificación de fuente que aplica a `sheetName` ({fileId, sheetName}), o null si se lee
// del archivo activo.
function getSourceSpec_(ss, sheetName) {
  const specs = readSourceSpecs_(ss);
  const key = normalizeManualTitleKey_(sheetName);
  let spec = specs[key];
  let group = '';
  if (!spec) {
    if (MANUAL_CONFIG.EQUIV_SHEETS.map(normalizeManualTitleKey_).indexOf(key) >= 0) group = SOURCE_CONFIG.GROUP_HOMOLOGACIONES;
    else if (key.indexOf('CATALOGO') === 0 || key === normalizeManualTitleKey_(PE_VIGENTES_CONFIG.SHEET)) group = SOURCE_CONFIG.GROUP_CATALOGOS;
    if (group) spec = specs[group];
  }
  if (!spec) return null;
  // En una fila de grupo, la tercera columna no aplica (cada hoja conserva su nombre).
  return { fileId: spec.fileId, sheetName: (!group && spec.sheetName) ? spec.sheetName : String(sheetName) };
}

// Hoja de datos a leer para `sheetName`: la del archivo configurado en CONFIGURACION (filas
// FUENTE) o, si no hay, la del archivo activo. null si no existe.
function getSourceSheet_(ss, sheetName) {
  const spec = getSourceSpec_(ss, sheetName);
  if (!spec) return ss.getSheetByName(sheetName);
  if (!spec.fileId) return ss.getSheetByName(spec.sheetName);
  let ext = SOURCE_SPREADSHEET_CACHE_[spec.fileId];
  if (!ext) {
    try {
      ext = SpreadsheetApp.openById(spec.fileId);
    } catch (e) {
      throw new Error('No se pudo abrir el archivo configurado para "' + sheetName + '" (' + spec.fileId + '): ' + e.message);
    }
    SOURCE_SPREADSHEET_CACHE_[spec.fileId] = ext;
  }
  return ext.getSheetByName(spec.sheetName);
}

// Menú "Configurar período objetivo": permite fijar o cambiar el período de forma
// explícita, sin tener que pasar por ninguno de los tres pasos del proceso.
function configurarPeriodoObjetivoStandalone() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const current = readConfiguredTargetPeriod_(ss);

  const resp = ui.prompt(
    'Configurar período objetivo',
    'Ingresa el período a programar (formato YYYYPP, por ejemplo 202710).' +
      (current ? ' Período actual configurado: ' + current + '.' : ''),
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const period = String(resp.getResponseText()).trim();
  if (!/^\d{6}$/.test(period)) {
    ui.alert('Período inválido. Debe tener formato YYYYPP, por ejemplo 202710.');
    return;
  }
  writeConfiguredTargetPeriod_(ss, period);
  ui.alert('Período objetivo configurado: ' + period + '. Los tres pasos del proceso usarán este período sin volver a preguntarlo.');
}

/******************************************************
 * ELECCIÓN DE ESPECIALIDAD (hoja "ELECCION ESPECIALIDAD")
 *
 * Los alumnos cursan primero un tronco de Plan Común (carrera "ING" en
 * CUMPLIMIENTO MALLA) y recién eligen su especialidad (ICI, IOC, ICE,
 * ICC, ICA, ICQ) al final de ese tramo. Mientras un alumno sigue en
 * Plan Común, su malla no exige todavía los cursos propios de una
 * especialidad puntual, así que nunca aparece como "DEBE" un curso de
 * especialidad — aunque esté rindiendo, ahora mismo, el prerrequisito
 * (de Plan Común) que lo habilitaría si eligiera esa especialidad.
 *
 * La hoja ELECCION ESPECIALIDAD guarda, por especialidad, cuántos
 * alumnos se estima que la elegirán en el período objetivo. Esa
 * proporción (N de la especialidad / total estimado entre todas) se
 * usa para sumar al PASAN de un curso de especialidad la fracción
 * esperada de alumnos de Plan Común que rinden un prerrequisito común
 * y podrían terminar eligiendo justo esa especialidad.
 ******************************************************/
const ESPECIALIDAD_CONFIG = {
  SHEET_ELECCION_ESPECIALIDAD: 'ELECCION ESPECIALIDAD',
  HEADER_CARRERA: 'CARRERA',
  HEADER_N_ESTIMADO: 'N ESTIMADO',
  CARRERA_PLAN_COMUN: 'ING'
};

// Crea la hoja ELECCION ESPECIALIDAD (con una fila por especialidad y N ESTIMADO en
// blanco) si todavía no existe. No sobreescribe nada si ya existe.
function ensureEleccionEspecialidadSheet_(ss) {
  let sh = ss.getSheetByName(ESPECIALIDAD_CONFIG.SHEET_ELECCION_ESPECIALIDAD);
  if (sh) return sh;

  sh = ss.insertSheet(ESPECIALIDAD_CONFIG.SHEET_ELECCION_ESPECIALIDAD);
  const especialidades = MANUAL_CONFIG.VALID_MAJORS.filter(m => m !== ESPECIALIDAD_CONFIG.CARRERA_PLAN_COMUN);
  sh.getRange(1, 1, 1, 3).setValues([[ESPECIALIDAD_CONFIG.HEADER_CARRERA, ESPECIALIDAD_CONFIG.HEADER_N_ESTIMADO, 'DESCRIPCIÓN']]);
  sh.getRange(1, 1, 1, 3).setFontWeight('bold');
  sh.getRange(2, 1, especialidades.length, 2).setValues(especialidades.map(m => [m, '']));
  sh.getRange(2, 3).setValue(
    'Cantidad estimada de alumnos de Plan Común que elegirán cada especialidad en el período objetivo. ' +
    'Se usa para sumar, al PASAN de cursos de especialidad, la fracción de alumnos de Plan Común que ' +
    'rinden un prerrequisito común y podrían elegir esa especialidad.'
  );
  sh.setFrozenRows(1);
  autoResizeAllColumns_(sh);
  return sh;
}

// Menú "Configurar elección de especialidad": crea la hoja si falta y la deja activa
// para que el usuario complete los N ESTIMADO a mano.
function configurarEleccionEspecialidadStandalone() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ensureEleccionEspecialidadSheet_(ss);
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(
    'Completa la columna "' + ESPECIALIDAD_CONFIG.HEADER_N_ESTIMADO + '" en la hoja "' +
    ESPECIALIDAD_CONFIG.SHEET_ELECCION_ESPECIALIDAD + '" con la cantidad estimada de alumnos de Plan Común ' +
    'que elegirán cada especialidad en el período objetivo.'
  );
}

// Índice { byCarrera: {ICI: N, ...}, total } a partir de ELECCION ESPECIALIDAD, sumando
// los N ESTIMADO de todas las especialidades. Crea la hoja (vacía) si todavía no existe.
// Devuelve null si no hay ningún N ESTIMADO cargado todavía (no hay información para
// estimar), en cuyo caso el cálculo de PASAN se mantiene igual que siempre.
function buildEleccionEspecialidadIndex_(ss) {
  ensureEleccionEspecialidadSheet_(ss);
  const rows = readSheetObjects_(ss, ESPECIALIDAD_CONFIG.SHEET_ELECCION_ESPECIALIDAD);
  if (!rows.length) return null;

  const byCarrera = {};
  let total = 0;
  rows.forEach(row => {
    const carrera = String(row[ESPECIALIDAD_CONFIG.HEADER_CARRERA] || '').trim().toUpperCase();
    if (!carrera) return;
    const n = toNumber_(row[ESPECIALIDAD_CONFIG.HEADER_N_ESTIMADO]);
    if (!n) return;
    byCarrera[carrera] = (byCarrera[carrera] || 0) + n;
    total += n;
  });
  if (total <= 0) return null;
  return { byCarrera, total };
}

/******************************************************
 * CATÁLOGOS POR CARRERA (hoja "CONFIGURACION CATALOGOS")
 *
 * Las carreras cambian de malla con el tiempo, y no todas lo hacen al
 * mismo ritmo: por ejemplo, desde el período 202610 ICI, IOC, ICA,
 * ICQ, ICE e ICC se rigen por el catálogo "CATALOGO PE2026", pero el
 * próximo año ICI, IOC e ICA podrían pasar a regirse por un catálogo
 * nuevo ("CATALOGO PE2027") mientras las demás carreras siguen en
 * PE2026. En vez de codificar estas reglas en el programa, esta hoja
 * permite configurarlas: cada fila indica, para una carrera (o
 * "TODAS" como comodín) y un rango de períodos de catálogo
 * [CATALOGO DESDE, CATALOGO HASTA], en qué hoja está el catálogo
 * correspondiente.
 *
 * Las filas se evalúan EN ORDEN, de arriba hacia abajo, y gana la
 * PRIMERA que calce (carrera + rango de período). Por eso una regla
 * específica de una carrera puntual debe ir ANTES que las filas
 * "TODAS" que actúan como respaldo general. CATALOGO HASTA puede
 * dejarse en blanco para "sin límite superior" (vigente hasta nuevo
 * aviso). Así, para que ICI/IOC/ICA pasen a "CATALOGO PE2027" desde
 * 202710, basta con agregar tres filas nuevas (una por carrera, con
 * CATALOGO DESDE=202710 y HASTA en blanco) por ENCIMA de las filas
 * "TODAS" existentes — nada de esto requiere tocar el código.
 *
 * Si la hoja no existe todavía, se crea automáticamente con una
 * semilla que reproduce el comportamiento histórico (todas las
 * carreras: CATALOGO PE2026 desde 202610 en adelante, CATALOGO OLD
 * antes de eso), para no romper nada en archivos ya en uso.
 ******************************************************/
const CATALOG_CONFIG = {
  SHEET_CONFIGURACION_CATALOGOS: 'CONFIGURACION CATALOGOS',
  HEADER_CARRERA: 'CARRERA',
  HEADER_CATALOGO_DESDE: 'CATALOGO DESDE',
  HEADER_CATALOGO_HASTA: 'CATALOGO HASTA',
  HEADER_HOJA: 'HOJA CATALOGO',
  WILDCARD_CARRERA: 'TODAS',
  // Semilla / respaldo: reproduce el comportamiento histórico (threshold único) si la
  // hoja de configuración todavía no cubre una combinación carrera+período puntual.
  DEFAULT_THRESHOLD: 202610,
  DEFAULT_SHEET_NEW: 'CATALOGO PE2026',
  DEFAULT_SHEET_OLD: 'CATALOGO OLD'
};

// Crea la hoja CONFIGURACION CATALOGOS (con la semilla que reproduce el comportamiento
// histórico: TODAS las carreras en CATALOGO PE2026 desde 202610, CATALOGO OLD antes) si
// todavía no existe. No sobreescribe nada si ya existe.
function ensureCatalogConfigSheet_(ss) {
  let sh = ss.getSheetByName(CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS);
  if (sh) return sh;

  sh = ss.insertSheet(CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS);
  const headers = [
    CATALOG_CONFIG.HEADER_CARRERA,
    CATALOG_CONFIG.HEADER_CATALOGO_DESDE,
    CATALOG_CONFIG.HEADER_CATALOGO_HASTA,
    CATALOG_CONFIG.HEADER_HOJA,
    'NOTAS'
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sh.getRange(2, 1, 2, 4).setValues([
    [CATALOG_CONFIG.WILDCARD_CARRERA, CATALOG_CONFIG.DEFAULT_THRESHOLD, '', CATALOG_CONFIG.DEFAULT_SHEET_NEW],
    [CATALOG_CONFIG.WILDCARD_CARRERA, '', CATALOG_CONFIG.DEFAULT_THRESHOLD - 1, CATALOG_CONFIG.DEFAULT_SHEET_OLD]
  ]);
  sh.getRange(2, 5).setValue(
    'Filas evaluadas de arriba hacia abajo: gana la PRIMERA que calce con la carrera y el período de catálogo del alumno. ' +
    'Agrega filas de una carrera puntual POR ENCIMA de estas filas "' + CATALOG_CONFIG.WILDCARD_CARRERA + '" para que tengan prioridad. ' +
    'Ej.: para que ICI, IOC y ICA pasen a "CATALOGO PE2027" desde el período 202710, agrega 3 filas (una por carrera) con ' +
    'CATALOGO DESDE=202710, CATALOGO HASTA en blanco, HOJA CATALOGO=CATALOGO PE2027, ubicadas antes de estas dos filas.'
  );
  sh.setFrozenRows(1);
  autoResizeAllColumns_(sh);
  return sh;
}

// Menú "Configurar catálogos por carrera": crea la hoja si falta y la deja activa para
// que el usuario agregue/edite las reglas a mano.
function configurarCatalogosPorCarreraStandalone() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ensureCatalogConfigSheet_(ss);
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(
    'En la hoja "' + CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS + '" puedes indicar, por carrera y rango de períodos de ' +
    'catálogo (' + CATALOG_CONFIG.HEADER_CATALOGO_DESDE + ' / ' + CATALOG_CONFIG.HEADER_CATALOGO_HASTA + '), en qué hoja está ' +
    'el catálogo correspondiente.\n\n' +
    'Las filas se evalúan en orden, de arriba hacia abajo, usando la PRIMERA que calce: para una carrera específica, agrega su ' +
    'fila ANTES de las filas "' + CATALOG_CONFIG.WILDCARD_CARRERA + '" (que aplican por defecto a cualquier carrera no indicada ' +
    'explícitamente más arriba). ' + CATALOG_CONFIG.HEADER_CATALOGO_HASTA + ' puede dejarse en blanco para "sin límite superior".\n\n' +
    'Ejemplo: para que ICI, IOC y ICA pasen a regirse por "CATALOGO PE2027" desde el período 202710 en adelante, agrega tres ' +
    'filas (una por carrera) con ' + CATALOG_CONFIG.HEADER_CATALOGO_DESDE + '=202710, ' + CATALOG_CONFIG.HEADER_CATALOGO_HASTA +
    ' en blanco y ' + CATALOG_CONFIG.HEADER_HOJA + '=CATALOGO PE2027, ubicadas antes de las filas "' + CATALOG_CONFIG.WILDCARD_CARRERA + '".'
  );
}

// Lee CONFIGURACION CATALOGOS (creándola con la semilla si falta) y la convierte en una
// lista ordenada de reglas { carrera, desde, hasta, hoja }, en el mismo orden de las
// filas de la hoja (ese orden es la prioridad: gana la primera que calce).
function buildCatalogConfigRules_(ss) {
  // Si este archivo no tiene su propia CONFIGURACION CATALOGOS pero sí hay una hoja PE VIGENTES
  // (la de BBDD MAESTRA CENTRALIZADA, local o vía FUENTE CATALOGOS), se usa esa: así ambos
  // proyectos comparten una sola definición de qué catálogo rige a cada carrera.
  if (!ss.getSheetByName(CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS)) {
    const fromPeVigentes = buildCatalogRulesFromPeVigentes_(ss);
    if (fromPeVigentes && fromPeVigentes.length) return fromPeVigentes;
  }
  ensureCatalogConfigSheet_(ss);
  const rows = readSheetObjects_(ss, CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS);
  const rules = [];
  rows.forEach(row => {
    const hoja = String(row[CATALOG_CONFIG.HEADER_HOJA] || '').trim();
    if (!hoja) return;
    const carreraRaw = String(row[CATALOG_CONFIG.HEADER_CARRERA] || '').trim().toUpperCase();
    const desdeRaw = row[CATALOG_CONFIG.HEADER_CATALOGO_DESDE];
    const hastaRaw = row[CATALOG_CONFIG.HEADER_CATALOGO_HASTA];
    rules.push({
      carrera: carreraRaw,
      desde: (desdeRaw === '' || desdeRaw === null || desdeRaw === undefined) ? null : toNumber_(desdeRaw),
      hasta: (hastaRaw === '' || hastaRaw === null || hastaRaw === undefined) ? null : toNumber_(hastaRaw),
      hoja
    });
  });
  return rules;
}

// Hoja PE VIGENTES de BBDD MAESTRA CENTRALIZADA. Columnas: CARRERA (una o varias, separadas
// por coma, con códigos Banner INGI/INGO/... o directamente ICI/IOC/...), CATALOGO_DESDE,
// CATALOGO_HASTA (vacío = sin límite), FAMILIA, ETIQUETA_MENSAJE, HOJA_CATALOGO. Misma regla
// de prioridad que CONFIGURACION CATALOGOS: gana la primera fila que calce.
const PE_VIGENTES_CONFIG = {
  SHEET: 'PE VIGENTES',
  BANNER_CAREER_TO_MAJOR: { INGI: 'ICI', INGO: 'IOC', INGA: 'ICA', INGE: 'ICE', INGC: 'ICC', INGQ: 'ICQ', ING: 'ING' }
};

// Reglas { carrera, desde, hasta, hoja } a partir de PE VIGENTES, o null si la hoja no existe
// o no tiene el formato esperado.
function buildCatalogRulesFromPeVigentes_(ss) {
  const sh = getSourceSheet_(ss, PE_VIGENTES_CONFIG.SHEET);
  if (!sh) return null;
  const values = sh.getDataRange().getValues();
  let h = -1;
  for (let i = 0; i < Math.min(10, values.length); i++) {
    const row = values[i].map(normalizeManualTitleKey_);
    if (row.indexOf('HOJA_CATALOGO') >= 0 || row.indexOf('HOJA CATALOGO') >= 0) { h = i; break; }
  }
  if (h < 0) return null;
  const H = values[h].map(normalizeManualTitleKey_);
  const col = names => names.map(n => H.indexOf(n)).find(j => j >= 0);
  const iCarrera = col(['CARRERA']);
  const iDesde = col(['CATALOGO_DESDE', 'CATALOGO DESDE']);
  const iHasta = col(['CATALOGO_HASTA', 'CATALOGO HASTA']);
  const iHoja = col(['HOJA_CATALOGO', 'HOJA CATALOGO']);
  if (iCarrera === undefined || iHoja === undefined) return null;

  const rules = [];
  for (let r = h + 1; r < values.length; r++) {
    const hoja = String(values[r][iHoja] || '').trim();
    const carreras = String(values[r][iCarrera] || '').split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
    if (!hoja || !carreras.length) continue;
    const desdeRaw = iDesde === undefined ? '' : values[r][iDesde];
    const hastaRaw = iHasta === undefined ? '' : values[r][iHasta];
    const desde = (desdeRaw === '' || desdeRaw === null) ? null : toNumber_(desdeRaw);
    const hasta = (hastaRaw === '' || hastaRaw === null) ? null : toNumber_(hastaRaw);
    carreras.forEach(c => {
      rules.push({ carrera: PE_VIGENTES_CONFIG.BANNER_CAREER_TO_MAJOR[c] || c, desde, hasta, hoja });
    });
  }
  return rules;
}

// Nombres de hoja de catálogo distintos referenciados por las reglas, en el orden en que
// aparecen por primera vez (de arriba hacia abajo). Por convención, las reglas de
// carreras puntuales/más nuevas se ubican arriba de las reglas "TODAS" de respaldo, así
// que sheetNames[0] representa el catálogo más específico/reciente configurado — se usa
// como catálogo "preferido" por defecto (equivalente al antiguo sesgo hacia PE2026) para
// desempatar selección de fila representativa, título estándar, etc.
function getDistinctCatalogSheetNamesFromRules_(rules) {
  const seen = new Set();
  const out = [];
  (rules || []).forEach(rule => {
    if (!rule.hoja || seen.has(rule.hoja)) return;
    seen.add(rule.hoja);
    out.push(rule.hoja);
  });
  return out;
}

// Resuelve, para una carrera y un período de catálogo puntuales, qué hoja de catálogo
// aplica según CONFIGURACION CATALOGOS: recorre las reglas en orden y devuelve la hoja de
// la PRIMERA que calce (carrera exacta, o comodín "TODAS"/en blanco; período dentro de
// [desde, hasta], ambos límites opcionales). Devuelve '' si ninguna regla calza.
function resolveCatalogSheetName_(rules, carrera, catalogPeriod) {
  const carreraNorm = String(carrera || '').trim().toUpperCase();
  const period = toNumber_(catalogPeriod);
  for (let i = 0; i < (rules || []).length; i++) {
    const rule = rules[i];
    const ruleCarrera = String(rule.carrera || '').trim().toUpperCase();
    const isWildcard = !ruleCarrera || ruleCarrera === CATALOG_CONFIG.WILDCARD_CARRERA;
    if (!isWildcard && ruleCarrera !== carreraNorm) continue;
    if (rule.desde !== null && period < rule.desde) continue;
    if (rule.hasta !== null && period > rule.hasta) continue;
    if (!rule.hoja) continue;
    return rule.hoja;
  }
  return '';
}

// Igual que resolveCatalogSheetName_, pero si CONFIGURACION CATALOGOS no cubre la
// combinación (por ejemplo, la hoja se vació o quedó incompleta), recurre al mismo
// threshold global que usaba el sistema antes de esta configuración, para que el cálculo
// nunca quede sin ningún catálogo asignado.
function resolveCatalogSheetNameWithFallback_(rules, carrera, catalogPeriod) {
  const resolved = resolveCatalogSheetName_(rules, carrera, catalogPeriod);
  if (resolved) return resolved;
  const period = toNumber_(catalogPeriod);
  return period < CATALOG_CONFIG.DEFAULT_THRESHOLD ? CATALOG_CONFIG.DEFAULT_SHEET_OLD : CATALOG_CONFIG.DEFAULT_SHEET_NEW;
}

// Lee, para cada hoja de catálogo distinta referenciada por las reglas, sus filas crudas
// (sin indexar todavía) etiquetadas con __PLAN_TYPE = nombre de la hoja. Se usa como paso
// previo compartido por los distintos flujos (insumos manuales y planificación de
// secciones) antes de construir equivalencias e índices.
function readRawRowsForCatalogSheets_(ss, sheetNames) {
  const rawRowsBySheet = {};
  (sheetNames || []).forEach(name => {
    rawRowsBySheet[name] = readCatalogSheetObjects_(ss, name).map(r => Object.assign({}, r, { __PLAN_TYPE: name }));
  });
  return rawRowsBySheet;
}

// Lee una hoja de catálogo tolerando los dos formatos en uso: el de CUPOS (encabezados en la
// fila 1 y columna CODIGO) y el de los catálogos compartidos con BBDD MAESTRA CENTRALIZADA
// (encabezados en alguna de las primeras 15 filas y el código partido en MATERIA + CURSO). Si
// la hoja no trae CODIGO, se arma como MATERIA + CURSO de 4 dígitos (p. ej. ING + 1205).
function readCatalogSheetObjects_(ss, sheetName) {
  const sh = getSourceSheet_(ss, sheetName);
  if (!sh) return readSheetObjects_(ss, sheetName); // mismo error descriptivo de siempre
  const values = sh.getDataRange().getValues();
  if (!values.length) return [];
  const codeAliases = MANUAL_CONFIG.HEADER_ALIASES.CODIGO.map(normalizeManualTitleKey_);
  let h = 0;
  for (let i = 0; i < Math.min(15, values.length); i++) {
    const row = values[i].map(normalizeManualTitleKey_);
    if (row.some(x => codeAliases.indexOf(x) >= 0) || (row.indexOf('MATERIA') >= 0 && row.indexOf('CURSO') >= 0)) { h = i; break; }
  }
  const headers = values[h].map(v => String(v || '').trim());
  const hasCodeColumn = headers.some(x => MANUAL_CONFIG.HEADER_ALIASES.CODIGO.indexOf(x) >= 0);
  const iMateria = headers.map(normalizeManualTitleKey_).indexOf('MATERIA');
  const iCurso = headers.map(normalizeManualTitleKey_).indexOf('CURSO');
  return values.slice(h + 1).map(row => {
    const obj = {};
    headers.forEach((hd, j) => { if (hd && !(hd in obj)) obj[hd] = row[j]; });
    if (!hasCodeColumn && iMateria >= 0 && iCurso >= 0) {
      const materia = String(row[iMateria] || '').trim().toUpperCase();
      let curso = String(row[iCurso] || '').trim();
      if (/^\d+$/.test(curso)) curso = curso.padStart(4, '0');
      if (materia && curso) obj['CODIGO'] = materia + curso;
    }
    return obj;
  });
}

// Lee el estado de malla. CUPOS necesita una fila por REGLA (formato RA311): si la hoja
// CUMPLIMIENTO MALLA (o su FUENTE) no tiene la columna REGLA —p. ej. es un histórico de cursos
// en vez del cumplimiento de malla— todas las hojas saldrían sin alumnos y sin aviso. En ese
// caso se usa RA311_ENRIQUECIDO (o RA311) si existe en este archivo, avisándolo; si no existe
// ninguna, se detiene con un error que explica qué falta.
function readCumplimientoRows_(ss) {
  const hasRegla = rows => rows.length > 0 && MANUAL_CONFIG.HEADER_ALIASES.REGLA.some(a => Object.prototype.hasOwnProperty.call(rows[0], a));
  let rows = [];
  let missingError = null;
  try { rows = readSheetObjects_(ss, MANUAL_CONFIG.SHEET_CUMPLIMIENTO); } catch (e) { missingError = e; }
  if (hasRegla(rows)) return { rows, note: '' };

  const alternativas = ['RA311_ENRIQUECIDO', 'RA311'];
  for (let i = 0; i < alternativas.length; i++) {
    if (!ss.getSheetByName(alternativas[i])) continue;
    const alt = readSheetObjects_(ss, alternativas[i]);
    if (hasRegla(alt)) {
      return {
        rows: alt,
        note: 'Aviso: "' + MANUAL_CONFIG.SHEET_CUMPLIMIENTO + '" ' + (missingError ? 'no existe' : 'no tiene la columna REGLA') +
          ', así que se usó la hoja "' + alternativas[i] + '". Para dejarlo explícito, agrega en CONFIGURACION la fila ' +
          '"FUENTE CUMPLIMIENTO MALLA" con VALOR vacío y "' + alternativas[i] + '" en la tercera columna.'
      };
    }
  }
  throw new Error(
    'La hoja "' + MANUAL_CONFIG.SHEET_CUMPLIMIENTO + '" ' + (missingError ? 'no existe' : 'no tiene la columna REGLA') +
    '. CUPOS necesita el cumplimiento de malla con una fila por regla (reporte RA311, idealmente RA311_ENRIQUECIDO de ' +
    'BBDD MAESTRA CENTRALIZADA). Agrega esa hoja o configura "FUENTE CUMPLIMIENTO MALLA" en CONFIGURACION.'
  );
}

function generateManualEstimationInputsStandalone() {
  const ui = SpreadsheetApp.getUi();
  const sourceSs = SpreadsheetApp.getActiveSpreadsheet();

  const targetPeriod = getOrPromptTargetPeriod_(
    sourceSs, ui,
    'Insumos manuales de estimación',
    'Ingresa el período objetivo (por ejemplo 202620):'
  );
  if (!targetPeriod) return;

  const respMajor = ui.prompt(
    'Insumos manuales de estimación',
    'Ingresa la carrera objetivo (ING, ICA, ICC, ICQ, IOC, ICI, ICE):',
    ui.ButtonSet.OK_CANCEL
  );
  if (respMajor.getSelectedButton() !== ui.Button.OK) return;

  const targetMajor = String(respMajor.getResponseText()).trim().toUpperCase();
  if (MANUAL_CONFIG.VALID_MAJORS.indexOf(targetMajor) === -1) {
    ui.alert('Carrera inválida. Debe ser una de: ' + MANUAL_CONFIG.VALID_MAJORS.join(', '));
    return;
  }

  const catalogRules = buildCatalogConfigRules_(sourceSs);
  const sheetNames = getDistinctCatalogSheetNamesFromRules_(catalogRules);
  if (!sheetNames.length) {
    ui.alert('La hoja "' + CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS + '" no tiene ninguna fila con "' + CATALOG_CONFIG.HEADER_HOJA + '" configurada.');
    return;
  }
  const rawRowsBySheet = readRawRowsForCatalogSheets_(sourceSs, sheetNames);
  const preferredSheetName = sheetNames[0];

  const cumplimientoRead = readCumplimientoRows_(sourceSs);
  const cumplimientoRows = cumplimientoRead.rows;
  const historicoRows = readSheetObjects_(sourceSs, MANUAL_CONFIG.SHEET_HISTORICO);
  const inscritosRows = readSheetObjects_(sourceSs, MANUAL_CONFIG.SHEET_INSCRITOS);
  const inscritosEspejoRows = readSheetObjects_(sourceSs, MANUAL_CONFIG.SHEET_INSCRITOS_ESPEJO);

  const equivCtx = buildEquivalenceContext_(sourceSs, sheetNames, rawRowsBySheet, historicoRows);
  const directEquivLookup = equivCtx.directEquivLookup;
  const equivMap = equivCtx.equivMap;

  const catalogs = {};
  sheetNames.forEach(name => { catalogs[name] = buildCatalogIndex_(rawRowsBySheet[name], name, equivMap); });

  const activeStudents = buildStudentIndexFromCumplimiento_(cumplimientoRows, catalogRules);
  const currentEnrollments = buildCurrentEnrollmentIndex_(inscritosRows, activeStudents, equivMap, targetPeriod, catalogRules);
  const mirrorEnrollments = buildCurrentEnrollmentIndex_(inscritosEspejoRows, activeStudents, equivMap, getMirrorPeriod_(targetPeriod), catalogRules);
  const historico = buildHistoricalIndex_(historicoRows, equivMap, equivCtx.exclusions);
  const cumplimientoResolved = buildResolvedCumplimientoRowsForManual_(
    cumplimientoRows,
    equivMap,
    catalogs,
    targetPeriod,
    targetMajor,
    catalogRules
  );

  // PRESUPUESTO se calcula ANTES de armar los targets: si tiene secciones > 0 para un
  // código en este período, ese curso se considera ofertado aunque la casilla "Secciones
  // Sem 10/20" del catálogo no esté marcada (ver isRowConsideredOfferedForTargets_) — la
  // planificación real manda por sobre una casilla de catálogo potencialmente desactualizada.
  const presupuestoSecciones = buildPresupuestoSeccionesIndex_(sourceSs, targetPeriod);

  let targets = buildManualInputTargets_(catalogs, targetPeriod, targetMajor, directEquivLookup, presupuestoSecciones, sheetNames, catalogRules, equivMap);
  if (!targets.length) {
    ui.alert('No se encontraron cursos objetivo ofertados para el período ' + targetPeriod + ' y carrera ' + targetMajor + '.');
    return;
  }

  // Si PRESUPUESTO tiene una fila para el curso y su columna del período objetivo es 0 o
  // está vacía, no se genera su hoja de estimación (no se dictará ese período). Un curso
  // que simplemente no aparece en PRESUPUESTO no se excluye por falta de información.
  let excluidosPorPresupuesto = 0;
  if (presupuestoSecciones) {
    targets = targets.filter(target => {
      // Se suman las secciones de TODOS los códigos del curso que aparecen en PRESUPUESTO, no
      // solo las del primero: un curso puede venir con un código de plan antiguo en 0 y el
      // vigente con secciones (o un código ajeno unido por una homologación), y quedarse con el
      // primero en orden alfabético lo excluía por error.
      const codes = (target.codeList && target.codeList.length ? target.codeList : [target.repCode]).map(normalizeCode_).filter(Boolean);
      let secciones;
      codes.forEach(c => {
        if (!Object.prototype.hasOwnProperty.call(presupuestoSecciones, c)) return;
        secciones = (secciones || 0) + (presupuestoSecciones[c] || 0);
      });
      if (secciones === undefined) return true;
      if (secciones > 0) return true;
      excluidosPorPresupuesto++;
      return false;
    });
  }
  if (!targets.length) {
    ui.alert('Todos los cursos objetivo para ' + targetMajor + ' en ' + targetPeriod + ' tienen 0 secciones (o vacío) en PRESUPUESTO para ese período.');
    return;
  }

  // ELECCION ESPECIALIDAD: estimación de cuántos alumnos de Plan Común (carrera "ING",
  // sin especialidad aún declarada) elegirán cada especialidad. Se usa para sumar, al
  // PASAN de un curso de especialidad, la fracción estimada de alumnos de Plan Común
  // que rendirán un prerrequisito común y luego podrían elegir justo esta especialidad.
  // Si la hoja no existe o no tiene ningún N ESTIMADO cargado, la mejora simplemente no
  // se aplica (se mantiene el cálculo de siempre).
  const eleccionEspecialidad = buildEleccionEspecialidadIndex_(sourceSs);

  const outputSs = createManualOutputSpreadsheet_(sourceSs, targetPeriod, targetMajor);

  targets.forEach(target => {
    writeManualInputSheetForTarget_(
      outputSs,
      target,
      targetPeriod,
      targetMajor,
      catalogs,
      historico,
      currentEnrollments,
      mirrorEnrollments,
      cumplimientoResolved,
      activeStudents,
      directEquivLookup,
      eleccionEspecialidad,
      sheetNames,
      equivCtx.exclusions,
      catalogRules
    );
  });

  cleanupManualOutputSpreadsheet_(outputSs);
  ui.alert(
    'Se generó el archivo "' + outputSs.getName() + '" con ' + targets.length + ' hojas para ' + targetMajor + ' en el período ' + targetPeriod + '.' +
    (cumplimientoRead.note ? '\n\n' + cumplimientoRead.note : '') +
    (excluidosPorPresupuesto ? '\n\nCursos excluidos por tener 0 secciones (o vacío) en PRESUPUESTO para ' + targetPeriod + ': ' + excluidosPorPresupuesto + '.' : '')
  );
}

function generateSeccionesPlanificacionStandalone() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const targetPeriod = getOrPromptTargetPeriod_(
    ss, ui,
    'Planificación de secciones',
    'Ingresa el período a planificar (por ejemplo 202710). Debe existir una columna con ese nombre en PRESUPUESTO:'
  );
  if (!targetPeriod) return;

  const presupuestoRows = readSheetObjects_(ss, PLANNING_CONFIG.SHEET_PRESUPUESTO);
  if (!presupuestoRows.length) {
    ui.alert('La hoja "' + PLANNING_CONFIG.SHEET_PRESUPUESTO + '" está vacía o no existe.');
    return;
  }
  if (!Object.prototype.hasOwnProperty.call(presupuestoRows[0], targetPeriod)) {
    ui.alert('La hoja "' + PLANNING_CONFIG.SHEET_PRESUPUESTO + '" no tiene una columna llamada "' + targetPeriod + '".');
    return;
  }

  const catalogRules = buildCatalogConfigRules_(ss);
  const sheetNames = getDistinctCatalogSheetNamesFromRules_(catalogRules);
  if (!sheetNames.length) {
    ui.alert('La hoja "' + CATALOG_CONFIG.SHEET_CONFIGURACION_CATALOGOS + '" no tiene ninguna fila con "' + CATALOG_CONFIG.HEADER_HOJA + '" configurada.');
    return;
  }
  const rawRowsBySheet = readRawRowsForCatalogSheets_(ss, sheetNames);
  const preferredSheetName = sheetNames[0];
  const allCatalogRows = [].concat.apply([], sheetNames.map(name => rawRowsBySheet[name]));

  // Mismo mecanismo de equivalencias/homologación que usa la generación de insumos
  // manuales, para poder encontrar el histórico de un código bajo su nombre anterior
  // cuando la combinación CODIGO+SECCION no exista tal cual en el período espejo.
  const historicoRows = readSheetObjects_(ss, MANUAL_CONFIG.SHEET_HISTORICO);
  const equivCtx = buildEquivalenceContext_(ss, sheetNames, rawRowsBySheet, historicoRows);
  const directEquivLookup = equivCtx.directEquivLookup;
  const equivMap = equivCtx.equivMap;

  const mirrorPeriod = getMirrorPeriod_(targetPeriod);
  const consolidadoIndex = buildConsolidadoNrcIndex_(ss);
  const ramosEspejoByNrc = buildRamosEspejoNrcIndex_(ss);

  const outRows = [['CODIGO', 'CURSO', 'PLAN', 'SECCION', 'CUPOS', 'INSCRITOS ESPEJO ' + mirrorPeriod]];
  let cursosConSecciones = 0;
  let seccionesCreadas = 0;
  let sinCursoEnCatalogo = 0;
  let sinSeccionesEnPeriodo = 0;
  let seccionesSinInscritosEspejo = 0;

  presupuestoRows.forEach(presRow => {
    const cursoNombre = String(presRow['CURSO'] || '').trim();
    const codigoCrudo = normalizeCode_(presRow['CODIGO']);
    let catalogRow = codigoCrudo ? findCatalogRowByCode_(codigoCrudo, allCatalogRows) : null;
    if (!catalogRow && cursoNombre) catalogRow = findCatalogRowByTitle_(cursoNombre, allCatalogRows);
    if (!catalogRow) { sinCursoEnCatalogo++; return; }

    const secciones = Math.round(toNumber_(presRow[targetPeriod]));
    if (!secciones || secciones <= 0) { sinSeccionesEnPeriodo++; return; }

    const finalCode = normalizeCode_(getFieldByAliases_(catalogRow, MANUAL_CONFIG.HEADER_ALIASES.CODIGO)) || codigoCrudo;
    // Nombre del PE vigente de la carrera (el mismo que usa la hoja de curso en "CUPOS
    // <período> <carrera>"), aunque PRESUPUESTO traiga el código o nombre de un plan anterior.
    const finalTitle = String(
      getVigenteTitleForCode_(finalCode, allCatalogRows, equivMap, catalogRules, targetPeriod) ||
      getFieldByAliases_(catalogRow, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || cursoNombre || finalCode
    ).trim();

    cursosConSecciones++;
    for (let s = 1; s <= secciones; s++) {
      const inscritosEspejo = findInscritosEspejoParaSeccion_(consolidadoIndex, ramosEspejoByNrc, finalCode, s, mirrorPeriod, equivMap, directEquivLookup);
      if (inscritosEspejo === null) seccionesSinInscritosEspejo++;
      outRows.push([finalCode, finalTitle, catalogRow.__PLAN_TYPE || '', s, '', inscritosEspejo === null ? '' : inscritosEspejo]);
      seccionesCreadas++;
    }
  });

  const sheetName = PLANNING_CONFIG.SECCIONES_SHEET_PREFIX + targetPeriod;
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);
  const sh = ss.insertSheet(sheetName);
  sh.getRange(1, 1, outRows.length, outRows[0].length).setValues(outRows);
  sh.getRange(1, 1, 1, outRows[0].length).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (outRows.length > 1) sh.getRange(1, 1, outRows.length, outRows[0].length).createFilter();
  autoResizeAllColumns_(sh);

  ui.alert(
    'Se generó la hoja "' + sheetName + '" con ' + seccionesCreadas + ' secciones para ' + cursosConSecciones + ' cursos.\n\n' +
    'Filas de PRESUPUESTO omitidas por no reconocer el curso en el catálogo (código o nombre): ' + sinCursoEnCatalogo + '.\n' +
    'Cursos reconocidos sin secciones para ' + targetPeriod + ' (columna vacía o 0): ' + sinSeccionesEnPeriodo + '.\n' +
    'Secciones sin inscritos del período espejo ' + mirrorPeriod + ' encontrados (ni directo ni por homologación): ' + seccionesSinInscritosEspejo + '.'
  );
}

// Índice de la hoja CONSOLIDADO NRC para buscar rápido por PERIODO+CODIGO+SECCION, y
// por PERIODO+LISTA CRUZADA (para agrupar NRCs de secciones cruzadas entre dos códigos).
// CONSOLIDADO NRC se usa SOLO para identificar qué NRC(s) corresponden a una combinación
// CODIGO+SECCION y con qué otros NRC(s) están cruzados (vía LISTA CRUZADA) — no se usa su
// columna INSCRITOS, porque no siempre coincide exactamente con el conteo real de alumnos
// (ver RAMOS INSCRITOS ESPEJO, que es la referencia oficial para el conteo).
function buildConsolidadoNrcIndex_(ss) {
  const rows = readSheetObjects_(ss, PLANNING_CONFIG.SHEET_CONSOLIDADO_NRC);
  const byCodeSeccionPeriodo = {};
  const byListaCruzada = {};

  rows.forEach(row => {
    const periodo = String(row['PERIODO'] || '').trim();
    const materia = String(row['MATERIA'] || '').trim();
    const curso = String(row['CURSO'] || '').trim();
    const code = normalizeCode_((materia + curso).replace(/\s+/g, ''));
    const secc = String(row['SECC.'] || '').trim();
    const nrc = String(row['NRC'] || '').trim();
    if (!periodo || !code || !secc || !nrc) return;
    const listaCruzada = String(row['LISTA CRUZADA'] || '').trim();

    const key = periodo + '|' + code + '|' + secc;
    if (!byCodeSeccionPeriodo[key]) byCodeSeccionPeriodo[key] = [];
    byCodeSeccionPeriodo[key].push({ nrc, listaCruzada });

    if (listaCruzada) {
      const lcKey = periodo + '|' + listaCruzada;
      if (!byListaCruzada[lcKey]) byListaCruzada[lcKey] = new Set();
      byListaCruzada[lcKey].add(nrc);
    }
  });

  return { byCodeSeccionPeriodo, byListaCruzada };
}

// Índice de la hoja RAMOS INSCRITOS ESPEJO (referencia oficial de inscritos): para cada
// NRC, el conjunto de RUT (deduplicado) de alumnos inscritos en ese NRC.
function buildRamosEspejoNrcIndex_(ss) {
  const rows = readSheetObjects_(ss, MANUAL_CONFIG.SHEET_INSCRITOS_ESPEJO);
  const rutsByNrc = {};
  rows.forEach(row => {
    const nrc = String(row['NRC'] || '').trim();
    const rut = normalizeRut_(row['RUT']);
    if (!nrc || !rut) return;
    if (!rutsByNrc[nrc]) rutsByNrc[nrc] = new Set();
    rutsByNrc[nrc].add(rut);
  });
  return rutsByNrc;
}

// Todos los códigos que el sistema de equivalencias/homologación considera "el mismo
// curso" que `code` (mismo canónico en equivMap, o vinculados directamente en las hojas
// EQUIV_SHEETS), incluyendo el propio código.
function getEquivalentCodesForCode_(code, equivMap, directEquivLookup) {
  const norm = normalizeCode_(code);
  const out = new Set();
  if (norm) out.add(norm);
  const canonical = equivMap[norm];
  if (canonical) {
    Object.keys(equivMap).forEach(k => { if (equivMap[k] === canonical) out.add(k); });
  }
  getDirectEquivalenceSetForCode_(norm, directEquivLookup).forEach(c => out.add(c));
  return Array.from(out);
}

// Identifica, usando SOLO CONSOLIDADO NRC (topología), qué NRC(s) del período espejo
// corresponden a un CODIGO+SECCION puntual:
//   1) Busca la combinación exacta en CONSOLIDADO NRC para ese período.
//   2) Si no existe (código distinto por homologación entre planes), la busca bajo
//      cualquiera de sus códigos equivalentes, misma sección.
//   3) Si la fila encontrada tiene LISTA CRUZADA, el NRC de esa sección no está solo:
//      se agrupa con todos los NRC de ese período que comparten la misma LISTA CRUZADA.
// Devuelve null si no se encuentra ninguna combinación (ni directa ni por homologación).
function findNrcsParaSeccion_(consolidadoIndex, code, seccion, mirrorPeriod, equivMap, directEquivLookup) {
  const seccKey = String(seccion).trim();
  let matches = consolidadoIndex.byCodeSeccionPeriodo[mirrorPeriod + '|' + normalizeCode_(code) + '|' + seccKey] || [];

  if (!matches.length) {
    const equivalentes = getEquivalentCodesForCode_(code, equivMap, directEquivLookup);
    for (let i = 0; i < equivalentes.length && !matches.length; i++) {
      matches = consolidadoIndex.byCodeSeccionPeriodo[mirrorPeriod + '|' + equivalentes[i] + '|' + seccKey] || [];
    }
  }
  if (!matches.length) return null;

  const listaCruzada = matches[0].listaCruzada;
  const nrcs = new Set();
  if (listaCruzada && consolidadoIndex.byListaCruzada[mirrorPeriod + '|' + listaCruzada]) {
    consolidadoIndex.byListaCruzada[mirrorPeriod + '|' + listaCruzada].forEach(nrc => nrcs.add(nrc));
  } else {
    matches.forEach(m => nrcs.add(m.nrc));
  }
  return nrcs;
}

// Inscritos del período espejo para un CODIGO+SECCION puntual. CONSOLIDADO NRC se usa
// solo para identificar el o los NRC de esa sección (y sus pares cruzados vía LISTA
// CRUZADA); el conteo real de alumnos viene de RAMOS INSCRITOS ESPEJO (referencia
// oficial), uniendo por RUT los alumnos de todos esos NRC para no duplicar a quien
// aparezca en más de uno. Devuelve null si no se encuentra ninguna combinación.
function findInscritosEspejoParaSeccion_(consolidadoIndex, ramosEspejoByNrc, code, seccion, mirrorPeriod, equivMap, directEquivLookup) {
  const nrcs = findNrcsParaSeccion_(consolidadoIndex, code, seccion, mirrorPeriod, equivMap, directEquivLookup);
  if (!nrcs) return null;

  const rutsUnificados = new Set();
  nrcs.forEach(nrc => {
    const set = ramosEspejoByNrc[nrc];
    if (set) set.forEach(rut => rutsUnificados.add(rut));
  });
  return rutsUnificados.size;
}

function completarCuposDesdeArchivosGeneradosStandalone() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const targetPeriod = getOrPromptTargetPeriod_(
    ss, ui,
    'Completar CUPOS',
    'Ingresa el período ya planificado (por ejemplo 202710). Debe existir la hoja "' + PLANNING_CONFIG.SECCIONES_SHEET_PREFIX + 'XXXXXX" correspondiente:'
  );
  if (!targetPeriod) return;

  const sheetName = PLANNING_CONFIG.SECCIONES_SHEET_PREFIX + targetPeriod;
  const sh = ss.getSheetByName(sheetName);
  if (!sh) {
    ui.alert('No existe la hoja "' + sheetName + '". Primero corre "1) Armar planificación de secciones".');
    return;
  }

  const values = sh.getDataRange().getValues();
  if (values.length < 2) {
    ui.alert('La hoja "' + sheetName + '" no tiene filas de secciones.');
    return;
  }

  const headerRow = values[0];
  const colCodigo = headerRow.indexOf('CODIGO');
  const colCurso = headerRow.indexOf('CURSO');
  const colCupos = headerRow.indexOf('CUPOS');
  if (colCodigo === -1 || colCurso === -1 || colCupos === -1) {
    ui.alert('La hoja "' + sheetName + '" no tiene el formato esperado (columnas CODIGO, CURSO, ..., CUPOS).');
    return;
  }

  const rowIndicesByCode = {};
  for (let r = 1; r < values.length; r++) {
    const code = normalizeCode_(values[r][colCodigo]);
    if (!code) continue;
    if (!rowIndicesByCode[code]) rowIndicesByCode[code] = [];
    rowIndicesByCode[code].push(r);
  }

  const spreadsheetCache = {};
  const sheetByCodeCache = {};
  let seccionesActualizadas = 0;
  let sinCarreraValida = 0;
  let sinArchivoExterno = 0;
  let sinHojaDeCurso = 0;
  let sinCuposAsignadoAun = 0;
  const archivosNoEncontrados = new Set();

  // Primero se resuelve la hoja de curso de cada código y se juntan las secciones por HOJA, no
  // por código: un mismo curso puede venir en PRESUPUESTO con códigos de distintos planes (p. ej.
  // ICI3104 con 1 sección e ICI3103 con 2, ambos "Métodos Estadísticos"), y su CUPOS —uno solo,
  // escrito en su única hoja— debe repartirse entre TODAS esas secciones, no asignarse completo a
  // cada código.
  const groupsBySheet = {};
  const groupOrder = [];
  Object.keys(rowIndicesByCode).forEach(code => {
    const rowIdxs = rowIndicesByCode[code];
    const cursoTitle = String(values[rowIdxs[0]][colCurso] || '').trim();
    const major = extractCodePrefix_(code);
    if (MANUAL_CONFIG.VALID_MAJORS.indexOf(major) === -1) { sinCarreraValida++; return; }

    const fileName = 'CUPOS ' + targetPeriod + ' ' + major;
    let extSs = spreadsheetCache[fileName];
    if (extSs === undefined) {
      extSs = findSpreadsheetByName_(fileName);
      spreadsheetCache[fileName] = extSs;
    }
    if (!extSs) { sinArchivoExterno++; archivosNoEncontrados.add(fileName); return; }

    let courseSheet = findSheetByCourseTitle_(extSs, cursoTitle);
    if (!courseSheet) {
      // Respaldo por código: cada hoja de curso lista en su fila "CURSO" todos los códigos de
      // la familia (p. ej. "ICI3102 / ICI3103 / ICI3104 - Métodos Estadísticos").
      const cacheKey = extSs.getId();
      if (!sheetByCodeCache[cacheKey]) sheetByCodeCache[cacheKey] = buildCourseSheetIndexByCode_(extSs);
      courseSheet = sheetByCodeCache[cacheKey][code] || null;
    }
    if (!courseSheet) { sinHojaDeCurso++; return; }

    const key = extSs.getId() + '|' + courseSheet.getName();
    if (!groupsBySheet[key]) { groupsBySheet[key] = { sheet: courseSheet, rowIdxs: [] }; groupOrder.push(key); }
    rowIdxs.forEach(r => groupsBySheet[key].rowIdxs.push(r));
  });

  groupOrder.forEach(key => {
    const group = groupsBySheet[key];
    const cuposValue = readCuposValueFromCourseSheet_(group.sheet);
    if (!cuposValue || cuposValue <= 0) { sinCuposAsignadoAun++; return; }
    // Orden de la hoja PROGRAMACION, para que el resto vaya a las primeras secciones listadas.
    const rowIdxs = group.rowIdxs.slice().sort((a, b) => a - b);
    const distribuidos = distribuirCuposEnSecciones_(cuposValue, rowIdxs.length);
    rowIdxs.forEach((r, i) => {
      sh.getRange(r + 1, colCupos + 1).setValue(distribuidos[i]);
    });
    seccionesActualizadas += rowIdxs.length;
  });

  ui.alert(
    'CUPOS actualizados en ' + seccionesActualizadas + ' secciones.\n\n' +
    'Cursos con código sin carrera válida: ' + sinCarreraValida + '.\n' +
    'Cursos sin archivo externo "CUPOS ' + targetPeriod + ' <carrera>" encontrado: ' + sinArchivoExterno +
      (archivosNoEncontrados.size ? ' (' + Array.from(archivosNoEncontrados).join(', ') + ')' : '') + '.\n' +
    'Cursos sin su propia hoja dentro del archivo externo: ' + sinHojaDeCurso + '.\n' +
    'Cursos con CUPOS aún vacío (falta llenarlo a mano en el archivo externo): ' + sinCuposAsignadoAun + '.'
  );
}

// Índice CODIGO (normalizado) -> número de secciones para el período objetivo, según la
// hoja PRESUPUESTO (misma resolución CODIGO/nombre-como-respaldo que usa la planificación
// de secciones). Devuelve null si la hoja PRESUPUESTO no existe, está vacía, o no tiene
// una columna para ese período — en esos casos no hay información para filtrar, así que
// el llamador no debe excluir ningún curso.
function buildPresupuestoSeccionesIndex_(ss, targetPeriod) {
  const presupuestoRows = readSheetObjects_(ss, PLANNING_CONFIG.SHEET_PRESUPUESTO);
  if (!presupuestoRows.length) return null;
  if (!Object.prototype.hasOwnProperty.call(presupuestoRows[0], targetPeriod)) return null;

  const catalogRules = buildCatalogConfigRules_(ss);
  const sheetNames = getDistinctCatalogSheetNamesFromRules_(catalogRules);
  const rawRowsBySheet = readRawRowsForCatalogSheets_(ss, sheetNames);
  const allCatalogRows = [].concat.apply([], sheetNames.map(name => rawRowsBySheet[name]));

  // PRESUPUESTO puede traer MÁS DE UNA fila para el mismo curso (p. ej. "Bases de Datos" y
  // "Bases de Datos (HI)" — distintos grupos/secciones del mismo código de catálogo
  // ICC3204). Si se sobrescribe byCode[finalCode] en vez de sumar, la fila procesada al
  // final gana y puede pisar con un 0 las secciones reales de otra fila del mismo curso,
  // excluyendo por error un curso que sí se dicta ese período. Por eso las secciones de
  // todas las filas que resuelven al mismo código se SUMAN.
  const byCode = {};
  presupuestoRows.forEach(presRow => {
    const cursoNombre = String(presRow['CURSO'] || '').trim();
    const codigoCrudo = normalizeCode_(presRow['CODIGO']);
    let catalogRow = codigoCrudo ? findCatalogRowByCode_(codigoCrudo, allCatalogRows) : null;
    if (!catalogRow && cursoNombre) catalogRow = findCatalogRowByTitle_(cursoNombre, allCatalogRows);
    const finalCode = normalizeCode_(catalogRow ? getFieldByAliases_(catalogRow, MANUAL_CONFIG.HEADER_ALIASES.CODIGO) : '') || codigoCrudo;
    if (!finalCode) return;
    const secciones = Math.round(toNumber_(presRow[targetPeriod]));
    byCode[finalCode] = (Object.prototype.hasOwnProperty.call(byCode, finalCode) ? byCode[finalCode] : 0) + secciones;
  });

  return byCode;
}

function findCatalogRowByCode_(code, allCatalogRows) {
  const norm = normalizeCode_(code);
  if (!norm) return null;
  return allCatalogRows.find(r => normalizeCode_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.CODIGO)) === norm) || null;
}

function findCatalogRowByTitle_(title, allCatalogRows) {
  const key = normalizeManualTitleKey_(title);
  if (!key) return null;
  return allCatalogRows.find(r => normalizeManualTitleKey_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO)) === key) || null;
}

// Busca, entre todos los archivos de Drive con ese nombre exacto, la hoja de cálculo
// más recientemente modificada (por si hubiera copias/duplicados).
function findSpreadsheetByName_(fileName) {
  const it = DriveApp.getFilesByName(fileName);
  let best = null;
  while (it.hasNext()) {
    const f = it.next();
    if (f.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
    if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f;
  }
  return best ? SpreadsheetApp.openById(best.getId()) : null;
}

// El nombre de la hoja de curso en el archivo externo (buildSafeSheetName_) puede venir
// truncado a 99 caracteres o con un sufijo " (2)" si hubo colisión de nombres; por eso,
// cuando no hay una hoja con el título EXACTO, se admite además una coincidencia por
// inicio del título normalizado. Pero esa coincidencia por prefijo solo es válida si cae
// en un límite de palabra real (el carácter siguiente no es letra ni dígito): dos cursos
// pueden compartir el mismo prefijo de título sin ser el mismo curso — p. ej. "Finanzas I"
// es literalmente el inicio de "Finanzas II" (el "I" que sigue es parte del número romano
// "II", no un corte de truncamiento) — y sin este resguardo, buscar la hoja de "Finanzas
// II" podía devolver la hoja de "Finanzas I" (o viceversa) según el orden de las hojas,
// mezclando los CUPOS de un curso con los del otro. Por la misma razón, la coincidencia
// exacta se intenta primero en TODAS las hojas antes de recurrir a cualquier prefijo: así,
// si la hoja exacta sí existe, nunca se prefiere por error una coincidencia parcial solo
// por aparecer antes en la lista de hojas.
// El truncamiento real de buildSafeSheetName_ corta a los 99 caracteres SIN respetar
// límites de palabra, así que exigir un límite de palabra estricto rechazaría también los
// truncamientos genuinos que caen a mitad de una palabra. Para no perder esos casos (que
// solo ocurren cuando el nombre truncado ronda esa longitud), se acepta igual el prefijo
// cuando el más corto de los dos títulos está cerca del límite de truncamiento — un título
// de curso real (como "Finanzas I", con ~10 caracteres) nunca llega a esa longitud por sí
// solo, así que este resguardo no reabre el problema de "Finanzas I" vs "Finanzas II".
const SHEET_NAME_TRUNCATION_LEN_ = 99;
function isTitlePrefixAtWordBoundary_(prefix, full) {
  if (!prefix || !full) return false;
  if (full.indexOf(prefix) !== 0) return false;
  if (full.length === prefix.length) return true;
  if (!/[A-Z0-9]/.test(full.charAt(prefix.length))) return true;
  return Math.min(prefix.length, full.length) >= SHEET_NAME_TRUNCATION_LEN_ - 10;
}

function findSheetByCourseTitle_(spreadsheet, cursoTitle) {
  const key = normalizeManualTitleKey_(cursoTitle);
  if (!key) return null;
  const sheets = spreadsheet.getSheets();

  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (normalizeManualTitleKey_(sh.getName()) === key) return sh;
  }

  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    const normName = normalizeManualTitleKey_(sh.getName());
    if (!normName) continue;
    if (isTitlePrefixAtWordBoundary_(key, normName) || isTitlePrefixAtWordBoundary_(normName, key)) return sh;
  }
  return null;
}

// Índice código -> hoja de curso de un archivo "CUPOS <período> <carrera>", leyendo la fila 1
// ("CURSO" | "<códigos separados por ' / '> - <título>") de cada hoja. Un código que aparece
// en más de una hoja se descarta del índice (ambiguo), para no escribir CUPOS de otro curso.
function buildCourseSheetIndexByCode_(spreadsheet) {
  const byCode = {};
  const ambiguous = new Set();
  spreadsheet.getSheets().forEach(sh => {
    const head = sh.getRange(1, 1, 1, 2).getValues()[0];
    if (String(head[0] || '').trim().toUpperCase() !== 'CURSO') return;
    const codesPart = String(head[1] || '').split(' - ')[0];
    const codes = Array.from(new Set((codesPart.toUpperCase().replace(/\s+/g, '').match(/[A-Z]{3}\d{4}/g) || [])));
    codes.forEach(code => {
      if (byCode[code] && byCode[code] !== sh) ambiguous.add(code);
      else byCode[code] = sh;
    });
  });
  ambiguous.forEach(code => { delete byCode[code]; });
  return byCode;
}

// Recorre la columna A de la hoja de curso buscando la fila cuya etiqueta sea "CUPOS"
// (en vez de asumir una posición fija) y devuelve el número escrito en la celda de al
// lado.
function readCuposValueFromCourseSheet_(sheet) {
  const values = sheet.getDataRange().getValues();
  for (let r = 0; r < values.length; r++) {
    if (String(values[r][0] || '').trim().toUpperCase() === 'CUPOS') {
      return toNumber_(values[r][1]);
    }
  }
  return null;
}

// Reparte `cupos` en `secciones` partes lo más iguales posible. El resto de la división
// entera se asigna a las primeras secciones, para que la suma cuadre exactamente con el
// total (ej. 91 cupos en 3 secciones -> 31, 30, 30).
function distribuirCuposEnSecciones_(cupos, secciones) {
  const total = Math.round(cupos);
  const base = Math.floor(total / secciones);
  let resto = total - base * secciones;
  const out = [];
  for (let i = 0; i < secciones; i++) {
    out.push(base + (resto > 0 ? 1 : 0));
    if (resto > 0) resto--;
  }
  return out;
}

// PRESUPUESTO es la fuente de verdad sobre si un curso se dicta realmente en el período
// objetivo: si tiene una fila para ese código con secciones > 0 ahí, el curso se considera
// ofertado ese período aunque la casilla "Secciones Sem 10/20" del catálogo no lo tenga
// marcado (esa casilla puede estar desactualizada frente a la planificación real). Si
// PRESUPUESTO no tiene información para el código (no aparece, o no hay hoja PRESUPUESTO
// cargada), se usa solo la casilla del catálogo, igual que siempre.
function isCodeBudgetedInPresupuesto_(code, presupuestoSecciones) {
  if (!presupuestoSecciones) return false;
  const norm = normalizeCode_(code);
  if (!norm) return false;
  return Object.prototype.hasOwnProperty.call(presupuestoSecciones, norm) && presupuestoSecciones[norm] > 0;
}

function isRowConsideredOfferedForTargets_(row, targetPeriod, presupuestoSecciones) {
  return isRowOfferedInTargetPeriod_(row, targetPeriod) || isCodeBudgetedInPresupuesto_(row.__CODE, presupuestoSecciones);
}

// Una hoja por CURSO, no por título: los códigos de la carrera objetivo se agrupan en familias
// (ver groupCatalogRowsIntoFamilies_) que unen tanto los códigos que las equivalencias tratan
// como el mismo curso (mismo __CANONICAL, p. ej. ICI3102/ICI3103/ICI3104) como los códigos
// distintos con el mismo título exacto (comportamiento de siempre). Así un curso renombrado
// entre planes ("Métodos Estadísticos para la Gestión" -> "Métodos Estadísticos") queda en una
// sola hoja en vez de dos con la población partida.
//
// La fila representativa —de la que salen el nombre de la hoja, el texto de Requisitos y el
// semestre— es la del PE VIGENTE para la carrera objetivo: el catálogo que CONFIGURACION
// CATALOGOS asigna a esa carrera para el período objetivo (el que rige a quien ingresa hoy).
// Si la familia no tiene fila en ese catálogo, se usa el criterio anterior (catálogo preferido).
function buildManualInputTargets_(catalogs, targetPeriod, targetMajor, directEquivLookup, presupuestoSecciones, sheetNames, catalogRules, equivMap) {
  const out = [];
  const names = sheetNames && sheetNames.length ? sheetNames : Object.keys(catalogs);
  const preferredSheetName = names[0];
  const vigenteSheetName = resolveCatalogSheetNameWithFallback_(catalogRules || [], targetMajor, targetPeriod);
  const combinedRows = [].concat.apply([], names.map(name => (catalogs[name] && catalogs[name].rows) || []));
  const majorRows = combinedRows.filter(r => String(r.__CODE || '').trim().startsWith(targetMajor));
  const isOffered = r => isRowConsideredOfferedForTargets_(r, targetPeriod, presupuestoSecciones);
  const titleOf = r => String(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || '').trim();

  groupCatalogRowsIntoFamilies_(majorRows).forEach(familyRows => {
    const offeredFamilyRows = familyRows.filter(isOffered);
    if (!offeredFamilyRows.length) return;

    // Dentro del catálogo vigente se prefieren las filas con semestre asignado en la carrera:
    // un mismo código puede repetirse como variante sin semestre (p. ej. "Métodos Estadísticos
    // (HI)" junto a "Métodos Estadísticos", ambos ICI3104), y esa variante no debe definir
    // nombre, requisitos ni semestre de la hoja.
    const hasSemester = r => getSemesterNumberForMajor_(r, targetMajor) > 0;
    const vigenteRows = familyRows
      .filter(r => r.__PLAN_TYPE === vigenteSheetName && titleOf(r))
      .sort((a, b) => (hasSemester(b) ? 1 : 0) - (hasSemester(a) ? 1 : 0));
    const representativeRow =
      vigenteRows.find(isOffered) ||
      vigenteRows[0] ||
      offeredFamilyRows.find(r => r.__PLAN_TYPE === preferredSheetName && titleOf(r)) ||
      offeredFamilyRows.find(r => titleOf(r)) ||
      offeredFamilyRows[0];

    const standardTitle = titleOf(representativeRow) || representativeRow.__CODE;
    // Además de los códigos con fila de catálogo, se suman los códigos de planes anteriores que
    // las equivalencias unen a esta familia (mismo canónico, misma carrera) aunque su plan no
    // esté cargado como catálogo (p. ej. ICI3102 de PE2016): un alumno cuya REGLA aún trae ese
    // código también debe el curso.
    const familyCanonicals = new Set(familyRows.map(r => normalizeCode_(r.__CANONICAL)).filter(Boolean));
    const codeSet = new Set(familyRows.map(r => normalizeCode_(r.__CODE)).filter(Boolean));
    Object.keys(equivMap || {}).forEach(k => {
      if (familyCanonicals.has(equivMap[k]) && String(k).startsWith(targetMajor)) codeSet.add(k);
    });
    const codeList = Array.from(codeSet).sort();

    out.push({
      repCode: representativeRow.__CODE,
      canonicalCode: representativeRow.__CANONICAL,
      title: standardTitle,
      planSource: representativeRow.__PLAN_TYPE,
      vigenteSheetName: vigenteSheetName,
      row: representativeRow,
      codeList: codeList,
      titleKey: normalizeManualTitleKey_(standardTitle)
    });
  });

  return out.sort((a, b) => String(a.repCode).localeCompare(String(b.repCode)));
}

// Agrupa filas de catálogo en familias de "mismo curso": dos filas van juntas si comparten
// código canónico (__CANONICAL, según equivalencias/homologaciones ya filtradas por
// HOMOLOGACIONES NO EQUIVALENTES) o si tienen exactamente el mismo título normalizado. La unión
// es transitiva. Devuelve un arreglo de familias (cada una, un arreglo de filas) en el orden
// de aparición de su primera fila.
function groupCatalogRowsIntoFamilies_(rows) {
  const parent = rows.map((_, i) => i);
  const find = i => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  const union = (a, b) => { const ra = find(a), rb = find(b); if (ra !== rb) parent[Math.max(ra, rb)] = Math.min(ra, rb); };
  const firstByKey = {};
  rows.forEach((r, i) => {
    const keys = [];
    const canonical = normalizeCode_(r.__CANONICAL || r.__CODE);
    if (canonical) keys.push('C|' + canonical);
    const titleKey = normalizeManualTitleKey_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO));
    if (titleKey) keys.push('T|' + titleKey);
    keys.forEach(k => {
      if (firstByKey[k] === undefined) firstByKey[k] = i;
      else union(i, firstByKey[k]);
    });
  });
  const byRoot = {};
  const order = [];
  rows.forEach((r, i) => {
    const root = find(i);
    if (!byRoot[root]) { byRoot[root] = []; order.push(root); }
    byRoot[root].push(r);
  });
  return order.map(root => byRoot[root]);
}

// Nombre del curso en el PE vigente de su carrera (deducida del prefijo del código), buscando
// en la misma familia de "mismo curso" que usa buildManualInputTargets_ (mismo canónico según
// equivMap, mismo prefijo). Se usa en la planificación de secciones para que el título de la
// hoja PROGRAMACION coincida con el nombre de la hoja de curso del archivo "CUPOS <período>
// <carrera>". Devuelve '' si no encuentra nada.
function getVigenteTitleForCode_(code, allRawCatalogRows, equivMap, catalogRules, targetPeriod) {
  const norm = normalizeCode_(code);
  if (!norm) return '';
  const major = extractCodePrefix_(norm);
  const canonical = equivMap[norm] || norm;
  const vigenteSheetName = resolveCatalogSheetNameWithFallback_(catalogRules || [], major, targetPeriod);
  const family = (allRawCatalogRows || []).filter(r => {
    const c = normalizeCode_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.CODIGO));
    return c && extractCodePrefix_(c) === major && (c === norm || (equivMap[c] || c) === canonical);
  });
  const titleOf = r => String(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || '').trim();
  const vigente = family.filter(r => r.__PLAN_TYPE === vigenteSheetName && titleOf(r));
  const row =
    vigente.find(r => normalizeCode_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.CODIGO)) === norm) ||
    vigente[0] ||
    null;
  return row ? titleOf(row) : '';
}

function createManualOutputSpreadsheet_(sourceSs, targetPeriod, targetMajor) {
  const fileName = 'CUPOS ' + targetPeriod + ' ' + targetMajor;
  const outputSs = SpreadsheetApp.create(fileName);
  const outputFile = DriveApp.getFileById(outputSs.getId());
  const sourceFile = DriveApp.getFileById(sourceSs.getId());
  const parents = sourceFile.getParents();

  if (parents.hasNext()) {
    const parentFolder = parents.next();
    parentFolder.addFile(outputFile);
    try {
      DriveApp.getRootFolder().removeFile(outputFile);
    } catch (e) {}
  }

  const firstSheet = outputSs.getSheets()[0];
  if (firstSheet) firstSheet.setName('_TMP_');
  return outputSs;
}

function cleanupManualOutputSpreadsheet_(outputSs) {
  const tmp = outputSs.getSheetByName('_TMP_');
  if (tmp && outputSs.getSheets().length > 1) {
    outputSs.deleteSheet(tmp);
  }
}

function getMirrorPeriod_(targetPeriod) {
  return String(Number(targetPeriod) - 100);
}

// Los períodos van en pares YYYYPP con PP en {10, 20} (p. ej. 202610, 202620).
// El período inmediatamente anterior a 202710 es 202620 (no 202700): si el período
// objetivo es "10" (primer semestre), el anterior es "20" del año previo (-90); si es
// "20" (segundo semestre), el anterior es "10" del mismo año (-10).
function getPreviousPeriod_(period) {
  const num = Number(period);
  const suffix = String(period).slice(-2);
  return String(suffix === '10' ? num - 90 : num - 10);
}

function buildResolvedCumplimientoRowsForManual_(rows, equivMap, catalogs, targetPeriod, targetMajor, catalogRules) {
  const out = [];

  rows.forEach(row => {
    const rut = normalizeRut_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.RUT));
    if (!rut) return;

    const desc = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.DESCRIPCION_REGLA) || '').trim();
    const regla = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.REGLA) || '').trim();
    const nota = toNumber_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.NOTA));

    const reglaCode = normalizeCode_(extractCodeFromRule_(regla));
    const materia = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.MATERIA) || '').trim();
    const curso = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CURSO) || '').trim();
    // "CURSO INSCRITO PERIODO ACTUAL" de RA311_ENRIQUECIDO NO se usa como código cursado: BBDD
    // a veces asigna a una regla un curso distinto por casos excepcionales (p. ej. una
    // Concentración Tecnológica), y sumarlo haría contar en REPRUEBAN a todos los inscritos de
    // ese otro curso. El estado CURSANDO de la regla sí se toma de BBDD (ESTADO ASIGNATURA).
    const actualCode = normalizeCode_((materia + curso).replace(/\s+/g, '')) || normalizeCode_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.ASIGNATURA));

    if (!reglaCode && !actualCode) return;

    const canonical = equivMap[reglaCode || actualCode] || reglaCode || actualCode;
    const estadoCurso = normalizeManualEstadoCurso_(row, nota, targetPeriod);

    const studentCareerRaw = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CARRERA) || '').trim();
    const studentProgramRaw = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.PROGRAMA) || '').trim();
    const studentMajor = inferMajor_(studentCareerRaw, studentProgramRaw);
    const studentCatalogPeriod = toNumber_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CATALOGO));

    out.push({
      rut,
      canonical,
      reglaCode: reglaCode || '',
      actualCode: actualCode || '',
      code: reglaCode || actualCode || '',
      descripcionRegla: desc,
      titleResolved: desc,
      estadoCurso: String(estadoCurso || '').trim(),
      nota,
      regla,
      studentPlan: resolveCatalogSheetNameWithFallback_(catalogRules, studentMajor, studentCatalogPeriod),
      studentCareer: studentCareerRaw,
      studentCatalog: getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CATALOGO) || '',
      // Información de BBDD MAESTRA CENTRALIZADA (vacía si la fuente es un CUMPLIMIENTO MALLA simple)
      hasEnriched: Object.prototype.hasOwnProperty.call(row, MANUAL_CONFIG.HEADER_ALIASES.ESTADO_ASIGNATURA[0]),
      vecesReprobada: toNumber_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.VECES_REPROBADA)),
      peVigente: String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.PE_VIGENTE) || '').trim(),
      cambioPe: String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CAMBIO_PE) || '').trim()
    });
  });

  return out;
}


// Estado de una fila de CUMPLIMIENTO MALLA. Si la fuente es RA311_ENRIQUECIDO (BBDD MAESTRA
// CENTRALIZADA), manda su columna ESTADO ASIGNATURA: BBDD ya asignó cada inscripción del
// período a una sola regla pendiente (incluidas Herramientas Interdisciplinares y
// Concentraciones Tecnológicas) y reconoce convalidaciones sin nota. CURSANDO se rotula como
// "CURSANDO <período anterior al objetivo>", igual que los inscritos de RAMOS INSCRITOS POR
// PERIODO. Sin esa columna se usa el criterio de siempre (nota >= 4 -> APROBADO).
function normalizeManualEstadoCurso_(row, nota, targetPeriod) {
  const enriched = normalizeText_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.ESTADO_ASIGNATURA));
  if (enriched) {
    if (enriched.indexOf('APROBADO') === 0) return 'APROBADO';
    if (enriched.indexOf('CURSANDO') === 0) return 'CURSANDO ' + getPreviousPeriod_(targetPeriod);
    return 'DEBE';
  }
  if (nota >= 4) return 'APROBADO';
  return 'DEBE';
}


function writeManualInputSheetForTarget_(ss, target, targetPeriod, targetMajor, catalogs, historico, currentEnrollments, mirrorEnrollments, cumplimientoResolved, activeStudents, directEquivLookup, eleccionEspecialidad, sheetNames, exclusions, catalogRules) {
  const targetRow = target.row;
  const targetCanonical = target.canonicalCode;
  const targetTitle = target.title;
  const names = (sheetNames && sheetNames.length) ? sheetNames : Object.keys(catalogs);
  const preferredSheetName = names[0];

  // Ordena los catálogos para buscar títulos de requisitos: primero el propio catálogo del
  // curso objetivo (target.planSource, ahora el NOMBRE de hoja que CONFIGURACION CATALOGOS
  // le asignó), luego el resto en el orden configurado — generaliza el antiguo esquema
  // binario OLD/PE2026 a cualquier cantidad de catálogos.
  function orderCatalogsStartingWith_(firstName) {
    const ordered = [];
    if (firstName && catalogs[firstName]) ordered.push(catalogs[firstName]);
    names.forEach(n => { if (n !== firstName && catalogs[n]) ordered.push(catalogs[n]); });
    return ordered;
  }

  const reqText = String(getFieldByAliases_(targetRow, MANUAL_CONFIG.HEADER_ALIASES.REQUISITOS) || '').trim();
  // Los nombres de curso dentro de Requisitos pueden referirse a una alternativa que solo
  // existe en OTRO catálogo (p. ej. un curso reemplazado tras un cambio de malla, que solo
  // aparece en el catálogo antiguo aunque el curso objetivo se resuelva contra el nuevo).
  // Por eso se buscan los títulos en todos los catálogos configurados, priorizando el
  // propio plan del curso objetivo.
  const catalogsOrdered = orderCatalogsStartingWith_(target.planSource);
  const parsedReq = parseRequisites_(reqText, catalogsOrdered);

  // El mismo curso objetivo puede tener un texto de Requisitos DISTINTO en cada catálogo
  // (p. ej. "Métodos Estadísticos para la Gestión": el plan antiguo exige "Probabilidades
  // y Estadística" y el nuevo exige "Estadística Aplicada" para la misma exigencia). Cada
  // alumno se rige por el catálogo de SU PROPIO plan (resuelto vía CONFIGURACION
  // CATALOGOS), no necesariamente por el catálogo que usa target.planSource — así que
  // basarse solo en el texto de Requisitos del catálogo del curso objetivo subestima a los
  // alumnos de otros planes (su prerrequisito real nunca queda entre las exigencias
  // evaluadas). Para corregirlo, se busca la versión del curso objetivo en CADA OTRO
  // catálogo configurado (misma familia de título, distinto código, ver target.codeList) y
  // se fusionan las exigencias de todos los textos de Requisitos, posición por posición,
  // acumulando un catálogo a la vez. Si el número de exigencias no coincide entre dos
  // catálogos (redacciones estructuralmente distintas, caso raro), ese catálogo en
  // particular no se fusiona, para no emparejar exigencias no relacionadas.
  let mergedClauses = parsedReq.clauses;
  names.filter(n => n !== target.planSource).forEach(otherSheetName => {
    const otherCatalog = catalogs[otherSheetName];
    if (!otherCatalog) return;
    const counterpartCode = (target.codeList || []).find(c => {
      const norm = normalizeCode_(c);
      if (norm === normalizeCode_(targetRow.__CODE)) return false;
      return (otherCatalog.byCanonical && otherCatalog.byCanonical[norm]) || (otherCatalog.byCode && otherCatalog.byCode[norm]);
    });
    const counterpartRow = counterpartCode
      ? (otherCatalog.byCanonical && otherCatalog.byCanonical[counterpartCode]) ||
        (otherCatalog.byCode && otherCatalog.byCode[counterpartCode]) || null
      : (otherCatalog.byCanonical && otherCatalog.byCanonical[targetCanonical]) || null;
    if (!counterpartRow) return;
    const counterpartReqText = String(getFieldByAliases_(counterpartRow, MANUAL_CONFIG.HEADER_ALIASES.REQUISITOS) || '').trim();
    const counterpartCatalogsOrdered = orderCatalogsStartingWith_(otherSheetName);
    const counterpartParsed = parseRequisites_(counterpartReqText, counterpartCatalogsOrdered);
    if ((counterpartParsed.clauses || []).length === (mergedClauses || []).length) {
      mergedClauses = mergeRequisiteClausesAcrossCatalogs_(mergedClauses, counterpartParsed.clauses);
    }
  });
  parsedReq.clauses = mergedClauses;

  const allCatalogRows = [].concat.apply([], names.map(n => (catalogs[n] && catalogs[n].rows) || []));
  const targetApprovalCodes = Array.from(new Set((target.codeList || [target.repCode]).map(normalizeCode_).filter(Boolean))).sort();
  const targetEnrollmentCodes = filterObservedEnrollmentCodes_(
    getObservedActualCodesForReglaCodes_(cumplimientoResolved, targetApprovalCodes, targetApprovalCodes),
    targetApprovalCodes, allCatalogRows, exclusions);

  // prereqCanonicalsOrdered/prereqMetaByCanonical trackean los prerrequisitos de PRIMER
  // NIVEL del curso objetivo (los que aparecen directamente en su Requisitos) — son los
  // que se muestran como columnas en la hoja y en la tabla de TASAS, sin cambios respecto
  // a antes. allTrackedCanonicals además incluye, solo para efectos de POBLACIÓN (nunca de
  // columnas visibles), los códigos adicionales que hace falta trackear para evaluar un
  // prerrequisito "(p)" (concurrente): el alumno puede cumplir esa exigencia si aprobó el
  // prerrequisito O si está HABILITADO para inscribirlo (cumple los requisitos propios de
  // ESE curso) — y para saberlo hace falta el estado del alumno en esos requisitos propios
  // también, en cascada si esos a su vez vienen marcados "(p)".
  const prereqCanonicalsOrdered = [];
  const prereqMetaByCanonical = {};
  const allTrackedCanonicals = [];

  function registerPrereqCode_(canonicalCode, fallbackTitle) {
    if (!canonicalCode) return null;
    if (prereqMetaByCanonical[canonicalCode]) return prereqMetaByCanonical[canonicalCode];
    let prereqRow = null;
    for (let i = 0; i < names.length && !prereqRow; i++) {
      const cat = catalogs[names[i]];
      if (!cat) continue;
      prereqRow = (cat.byCanonical && cat.byCanonical[canonicalCode]) || (cat.byCode && cat.byCode[canonicalCode]) || null;
    }
    const prereqTitle = String(fallbackTitle || (prereqRow ? getFieldByAliases_(prereqRow, MANUAL_CONFIG.HEADER_ALIASES.TITULO) : '') || '').trim();
    const prereqSeedCode = prereqRow ? prereqRow.__CODE : canonicalCode;
    // Mismo criterio de "mismo curso" que los cursos objetivo (groupCatalogRowsIntoFamilies_):
    // título idéntico O mismo código canónico — así un prerrequisito renombrado entre planes
    // (p. ej. "Métodos Estadísticos para la Gestión" / "Métodos Estadísticos") reconoce como
    // aprobado a quien lo cumplió bajo cualquiera de sus códigos.
    const prereqTitleKey = normalizeManualTitleKey_(prereqTitle || getFieldByAliases_(prereqRow || {}, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || '');
    const prereqCodeList = Array.from(new Set(allCatalogRows
      .filter(r =>
        (prereqTitleKey && normalizeManualTitleKey_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO)) === prereqTitleKey) ||
        normalizeCode_(r.__CANONICAL) === normalizeCode_(canonicalCode))
      .map(r => normalizeCode_(r.__CODE))
      .filter(Boolean))).sort();
    // Nombre visible: el del PE vigente de la carrera objetivo (el mismo criterio que el nombre
    // de la hoja), con el catálogo preferido como respaldo.
    const prereqStandardTitle =
      getStandardCatalogTitleForCodes_(prereqCodeList, allCatalogRows, [target.vigenteSheetName, preferredSheetName]) ||
      prereqTitle || prereqSeedCode;
    const meta = {
      canonicalCode,
      code: prereqSeedCode,
      title: prereqStandardTitle,
      row: prereqRow,
      approvalCodeList: prereqCodeList,
      enrollmentCodeList: [],
      // null = todavía no se necesitó calcularlo (ningún "(p)" lo referenció); [] = se
      // calculó y el curso simplemente no tiene requisitos propios (siempre habilitado).
      ownRequisiteClauses: null
    };
    prereqMetaByCanonical[canonicalCode] = meta;
    allTrackedCanonicals.push(canonicalCode);
    return meta;
  }

  (parsedReq.clauses || []).forEach(clause => {
    (clause.alternatives || []).forEach(alt => {
      alt.codes.forEach((canonicalCode, idx) => {
        if (!canonicalCode || prereqMetaByCanonical[canonicalCode]) return;
        registerPrereqCode_(canonicalCode, alt.titles[idx]);
        prereqCanonicalsOrdered.push(canonicalCode);
      });
    });
  });

  const visitedForOwnRequisites = new Set();
  function registerOwnRequisitesIfConcurrent_(canonicalCode) {
    if (visitedForOwnRequisites.has(canonicalCode)) return;
    visitedForOwnRequisites.add(canonicalCode);
    const meta = prereqMetaByCanonical[canonicalCode];
    if (!meta || !meta.row) return;
    const ownReqText = String(getFieldByAliases_(meta.row, MANUAL_CONFIG.HEADER_ALIASES.REQUISITOS) || '').trim();
    if (!ownReqText) { meta.ownRequisiteClauses = []; return; }
    const ownCatalogsOrdered = orderCatalogsStartingWith_(meta.row.__PLAN_TYPE);
    const ownParsed = parseRequisites_(ownReqText, ownCatalogsOrdered);
    meta.ownRequisiteClauses = ownParsed.clauses || [];
    meta.ownRequisiteClauses.forEach(ownClause => {
      (ownClause.alternatives || []).forEach(ownAlt => {
        ownAlt.codes.forEach((ownCode, ownIdx) => {
          registerPrereqCode_(ownCode, ownAlt.titles[ownIdx]);
          if (ownAlt.concurrent && ownAlt.concurrent[ownIdx]) registerOwnRequisitesIfConcurrent_(ownCode);
        });
      });
    });
  }

  (parsedReq.clauses || []).forEach(clause => {
    (clause.alternatives || []).forEach(alt => {
      alt.codes.forEach((canonicalCode, idx) => {
        if (alt.concurrent && alt.concurrent[idx]) registerOwnRequisitesIfConcurrent_(canonicalCode);
      });
    });
  });

  allTrackedCanonicals.forEach(prCanonical => {
    const meta = prereqMetaByCanonical[prCanonical];
    meta.enrollmentCodeList = filterObservedEnrollmentCodes_(
      getObservedActualCodesForReglaCodes_(cumplimientoResolved, meta.approvalCodeList || [], meta.approvalCodeList || [meta.code]),
      meta.approvalCodeList || [meta.code], allCatalogRows, exclusions);
  });

  const byRut = {};
  function ensureRutRecord_(rut) {
    if (!byRut[rut]) {
      byRut[rut] = { rut, carrera: '', catalogo: '', peVigente: '', cambioPe: '', vecesReprobadaTarget: 0, target: null, prereqs: {} };
    }
    return byRut[rut];
  }

  // 1) CUMPLIMIENTO MALLA aporta APROBADO / DEBE. Es la fuente de la verdad sobre quién
  // debe/aprobó el curso objetivo: si CUMPLIMIENTO MALLA no lo vincula a un alumno, ese
  // alumno simplemente no es parte de la población del curso — no se filtra además por
  // las columnas de carrera del catálogo (esas columnas describen la ruta estándar, pero
  // CUMPLIMIENTO MALLA puede legítimamente vincular el curso a un alumno por otra vía, p.
  // ej. un complementario/interdisciplinario).
  //
  // Esa vinculación la determina EXCLUSIVAMENTE REGLA, nunca el código realmente cursado
  // (MATERIA+CURSO) por sí solo: REGLA identifica la EXIGENCIA real del plan del alumno a
  // la que corresponde esta fila, mientras que el código real es solo lo que efectivamente
  // cursó para satisfacerla (a veces un curso equivalente distinto). Un alumno puede haber
  // cursado el curso objetivo como ELECTIVO DE ESPECIALIDAD (u otra exigencia genérica) sin
  // que dicho curso sea SU exigencia de "target": ahí REGLA no coincide aunque el código
  // realmente cursado sí lo haga, y ese alumno no debe sumarse a la población (así haya
  // aprobado el curso). El código real solo se usa, cuando REGLA YA vinculó al alumno, para
  // decidir el ESTADO: si coincide con el curso objetivo y la nota aprueba, ese estado manda.
  const targetApprovalCodeSet = new Set(targetApprovalCodes);
  cumplimientoResolved.forEach(r => {
    const reglaCodeNorm = normalizeCode_(r.reglaCode);
    const actualCodeNorm = normalizeCode_(r.actualCode);
    const targetMatchRegla = targetApprovalCodeSet.has(reglaCodeNorm);
    const targetMatchActual = targetApprovalCodeSet.has(actualCodeNorm);

    if (targetMatchRegla) {
      const rec = ensureRutRecord_(r.rut);
      const standardized = Object.assign({}, r, {
        descripcionRegla: targetTitle,
        titleResolved: targetTitle,
        // Si el codigo realmente cursado pertenece al curso objetivo, ese estado manda en la hoja del curso.
        estadoCurso: targetMatchActual && toNumber_(r.nota) >= 4 ? 'APROBADO' : String(r.estadoCurso || '').trim()
      });
      rec.target = chooseBetterManualCourseState_(rec.target, standardized);
      rec.carrera = rec.carrera || r.studentCareer || '';
      rec.catalogo = rec.catalogo || r.studentCatalog || '';
      rec.vecesReprobadaTarget = Math.max(rec.vecesReprobadaTarget || 0, r.vecesReprobada || 0);
      rec.peVigente = rec.peVigente || r.peVigente || '';
      rec.cambioPe = rec.cambioPe || r.cambioPe || '';
    }

    allTrackedCanonicals.forEach(prCanonical => {
      const meta = prereqMetaByCanonical[prCanonical];
      if (!meta) return;
      const prereqCodeSet = new Set((meta.approvalCodeList || []).map(normalizeCode_).filter(Boolean));
      const prereqMatchRegla = prereqCodeSet.has(reglaCodeNorm);
      const prereqMatchActual = prereqCodeSet.has(actualCodeNorm);
      if (!prereqMatchRegla) return;

      const rec = ensureRutRecord_(r.rut);
      const standardized = Object.assign({}, r, {
        descripcionRegla: meta.title || meta.code,
        titleResolved: meta.title || meta.code,
        estadoCurso: prereqMatchActual && toNumber_(r.nota) >= 4 ? 'APROBADO' : String(r.estadoCurso || '').trim()
      });
      rec.prereqs[prCanonical] = chooseBetterManualCourseState_(rec.prereqs[prCanonical], standardized);
      rec.carrera = rec.carrera || r.studentCareer || '';
      rec.catalogo = rec.catalogo || r.studentCatalog || '';
      rec.peVigente = rec.peVigente || r.peVigente || '';
      rec.cambioPe = rec.cambioPe || r.cambioPe || '';
    });
  });

  // 2) RAMOS INSCRITOS POR PERIODO aporta CURSANDO del periodo espejo solo para códigos permitidos
  mergeEnrollmentRecordsIntoManualOutputByCodes_(byRut, currentEnrollments, targetEnrollmentCodes, targetCanonical, true, targetTitle);
  allTrackedCanonicals.forEach(canonicalCode => {
    const meta = prereqMetaByCanonical[canonicalCode];
    mergeEnrollmentRecordsIntoManualOutputByCodes_(byRut, currentEnrollments, meta.enrollmentCodeList || meta.approvalCodeList || [meta.code], canonicalCode, false, meta.title || meta.code);
  });

  const sortedRuts = Object.keys(byRut)
    .filter(rut => {
      const rec = byRut[rut] || {};
      return !!rec.target;
    })
    .sort((a, b) => String(a).localeCompare(String(b)));

  const summary = computeManualSummaryValues_({
    byRut,
    targetCanonical,
    targetRow,
    targetTitle,
    targetMajor,
    targetEnrollmentCodes,
    targetPeriod,
    prereqCanonicalsOrdered,
    prereqMetaByCanonical,
    prereqClauses: parsedReq.clauses || [],
    currentEnrollments,
    mirrorEnrollments,
    cumplimientoResolved,
    historico,
    eleccionEspecialidad,
    planOfRut: (rut, rec) => resolveStudentPlanSheet_(rut, rec, activeStudents, catalogRules, targetMajor)
  });

  // Rótulos cortos ÚNICOS dentro del conjunto de prerrequisitos de ESTE curso objetivo (ver
  // buildDistinctManualHeaderLabels_): evita que dos prerrequisitos cuyos títulos comparten
  // las primeras palabras (p. ej. "Introducción al Cálculo" e "Introducción al Álgebra y
  // Geometría") terminen mostrando el mismo rótulo "INTRODUCCION AL" y parezcan una sola
  // columna en la hoja. Se usa tanto para el encabezado como para la tabla de TASAS, para
  // que el rótulo de un mismo prerrequisito sea siempre el mismo en ambos lugares.
  const prereqShortLabelByCanonical = buildDistinctManualHeaderLabels_(
    prereqCanonicalsOrdered.reduce((acc, canonicalCode) => {
      const meta = prereqMetaByCanonical[canonicalCode];
      acc[canonicalCode] = meta.title || meta.code;
      return acc;
    }, {})
  );

  const header = ['RUT', 'CURSO OBJETIVO', 'ESTADO CURSO'];
  prereqCanonicalsOrdered.forEach(() => header.push('RUT', 'CURSO PRERREQ', 'ESTADO CURSO'));
  prereqCanonicalsOrdered.forEach(canonicalCode => {
    header.push('ESTADO ' + prereqShortLabelByCanonical[canonicalCode]);
  });
  header.push('CARRERA', 'CATALOGO');
  // Columnas de BBDD MAESTRA CENTRALIZADA, solo si la fuente es RA311_ENRIQUECIDO.
  const hasEnriched = (cumplimientoResolved || []).some(r => r.hasEnriched);
  if (hasEnriched) header.push('PE VIGENTE', 'CAMBIO A PE NUEVO', 'VECES REPROBADA');

  const rows = [];
  rows.push(['CURSO', (targetEnrollmentCodes && targetEnrollmentCodes.length ? targetEnrollmentCodes.join(' / ') : target.repCode) + ' - ' + targetTitle]);
  rows.push(['REQUISITOS', reqText]);
  rows.push(['HABILITADOS', summary.habilitados]);
  rows.push(['REPRUEBAN', summary.reprueban]);
  rows.push(['PASAN', summary.pasan]);
  rows.push(['PASAN PRIMER INGRESO', summary.pasanPrimerIngreso || 0]);
  buildPlanBreakdownRows_(summary.byPlan, catalogRules, targetMajor, names, allCatalogRows, targetApprovalCodes).forEach(r => rows.push(r));
  rows.push(['CUPOS', '']);
  rows.push(['']);
  rows.push(['INSCRITOS ESPEJO', 'N']);
  rows.push(['', summary.mirrorTargetTotal || 0]);
  rows.push(['']);
  rows.push(header);

  sortedRuts.forEach(rut => {
    const rec = byRut[rut];
    if (!rec || !rec.target) return;
    const row = [];
    const targetInfo = rec.target;

    row.push(rut);
    row.push(targetTitle);
    row.push(targetInfo.estadoCurso || '');

    prereqCanonicalsOrdered.forEach(canonicalCode => {
      const p = rec.prereqs[canonicalCode] || {
        rut,
        descripcionRegla: prereqMetaByCanonical[canonicalCode].title || '',
        titleResolved: prereqMetaByCanonical[canonicalCode].title || '',
        estadoCurso: 'DEBE'
      };
      row.push(rut);
      row.push(prereqMetaByCanonical[canonicalCode].title || p.descripcionRegla || p.titleResolved || '');
      row.push(p.estadoCurso || 'DEBE');
    });

    prereqCanonicalsOrdered.forEach(canonicalCode => {
      const p = rec.prereqs[canonicalCode];
      row.push((p && p.estadoCurso) ? p.estadoCurso : 'DEBE');
    });

    row.push(rec.carrera || '');
    row.push(rec.catalogo || '');
    if (hasEnriched) row.push(rec.peVigente || '', rec.cambioPe || '', rec.vecesReprobadaTarget || 0);
    rows.push(row);
  });

  const sheetName = buildSafeSheetName_(ss, targetTitle, target.repCode);
  const sh = ss.insertSheet(sheetName);
  const width = Math.max.apply(null, rows.map(r => r.length));
  const padded = rows.map(r => {
    const copy = r.slice();
    while (copy.length < width) copy.push('');
    return copy;
  });

  sh.getRange(1, 1, padded.length, width).setValues(padded);
  const headerRowIndex = rows.findIndex(r => r.length && r[0] === 'RUT') + 1;
  sh.getRange(headerRowIndex, 1, 1, width).setFontWeight('bold');

  const rateStartCol = width + 2;
  const rateRows = [['TASAS', 'CURSO', 'TASA APROBACION', 'TASA REPROBACION']];
  const targetOffered10 = hasTicket_(getFieldByAliases_(targetRow, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_10));
  const targetOffered20 = hasTicket_(getFieldByAliases_(targetRow, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_20));
  const targetAppr = getHistoricalRateForCourse_(targetCanonical, historico, targetPeriod, 'APPROVAL', targetOffered10, targetOffered20);
  const targetFail = getHistoricalRateForCourse_(targetCanonical, historico, targetPeriod, 'FAIL', targetOffered10, targetOffered20);
  rateRows.push(['', buildShortManualHeaderLabel_(targetTitle), targetAppr.rate, targetFail.rate]);

  prereqCanonicalsOrdered.forEach(canonicalCode => {
    const meta = prereqMetaByCanonical[canonicalCode];
    const prereqRow = meta.row;
    const offered10 = prereqRow ? hasTicket_(getFieldByAliases_(prereqRow, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_10)) : false;
    const offered20 = prereqRow ? hasTicket_(getFieldByAliases_(prereqRow, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_20)) : false;
    const appr = getHistoricalRateForCourse_(canonicalCode, historico, targetPeriod, 'APPROVAL', offered10, offered20);
    const fail = getHistoricalRateForCourse_(canonicalCode, historico, targetPeriod, 'FAIL', offered10, offered20);
    rateRows.push(['', prereqShortLabelByCanonical[canonicalCode], appr.rate, fail.rate]);
  });

  sh.getRange(2, rateStartCol, rateRows.length, 4).setValues(rateRows);
  sh.getRange(2, rateStartCol + 2, rateRows.length, 2).setNumberFormat('0.00');

  sh.setFrozenRows(headerRowIndex);
  if (rows.length > headerRowIndex && width > 0) {
    sh.getRange(headerRowIndex, 1, rows.length - headerRowIndex + 1, width).createFilter();
  }
  autoResizeAllColumns_(sh);
}


// CUMPLIMIENTO MALLA es la fuente de la verdad sobre a quién le corresponde (target) o le
// falta (prereq) un curso. RAMOS INSCRITOS POR PERIODO solo complementa esa información
// con "está cursando esto ahora" — NUNCA agrega alumnos nuevos a la población por su
// cuenta. Por eso esta función solo actualiza un registro que CUMPLIMIENTO MALLA ya haya
// creado para ese alumno (via ensureRutRecord_ más arriba); si el alumno no tiene ya un
// registro (isTarget: un target ya vinculado; prereq: una entrada previa para ese
// prerrequisito), se lo ignora aquí, sin crear uno nuevo ni asignarle target/prereq desde
// cero solo por aparecer inscrito.
function mergeEnrollmentRecordsIntoManualOutputByCodes_(byRut, currentEnrollments, allowedCodes, canonicalForOutput, isTarget, fallbackTitle) {
  const uniqCodes = Array.from(new Set((allowedCodes || []).map(normalizeCode_).filter(Boolean)));
  if (!uniqCodes.length) return;

  uniqCodes.forEach(code => {
    const bucket = currentEnrollments.byCode && currentEnrollments.byCode[code];
    if (!bucket || !bucket.records) return;

    bucket.records.forEach(enr => {
      const rut = enr.rut;
      const rec = byRut[rut];
      if (!rec) return;
      if (isTarget && !rec.target) return;
      if (!isTarget && !rec.prereqs[canonicalForOutput]) return;

      const normalized = {
        rut,
        canonical: canonicalForOutput,
        code: enr.code || code,
        descripcionRegla: enr.descripcionRegla || fallbackTitle || code,
        titleResolved: enr.titleResolved || fallbackTitle || code,
        estadoCurso: enr.estadoCurso || '',
        nota: '',
        regla: '',
        studentPlan: enr.studentPlan || '',
        studentCareer: enr.studentCareer || '',
        studentCatalog: enr.studentCatalog || ''
      };

      if (isTarget) {
        rec.target = chooseBetterManualCourseState_(rec.target, normalized);
      } else {
        rec.prereqs[canonicalForOutput] = chooseBetterManualCourseState_(rec.prereqs[canonicalForOutput], normalized);
      }

      rec.carrera = rec.carrera || normalized.studentCareer || '';
      rec.catalogo = rec.catalogo || normalized.studentCatalog || '';
    });
  });
}

// Los códigos "observados" (los que algún alumno cursó para cumplir la regla del curso) sirven
// para contar inscritos en variantes del curso que no están en el catálogo, pero en Banner una
// regla también se cumple con homologaciones entre asignaturas DISTINTAS o con reemplazos
// puntuales (p. ej. Estadística Aplicada cumplida con Probabilidades y Estadística, u
// Optimización con Programación Matemática vía una Concentración Tecnológica). Contar esos
// códigos sumaría a REPRUEBAN y a PASAN a todos los inscritos de otro curso. Por eso se
// descartan los códigos observados que: (a) son no equivalentes a algún código del curso según
// HOMOLOGACIONES NO EQUIVALENTES, o (b) pertenecen en el catálogo a OTRO curso (otro canónico).
// Los códigos propios del curso (approvalCodes) siempre se conservan.
function filterObservedEnrollmentCodes_(observedCodes, approvalCodes, allCatalogRows, exclusions) {
  const approval = Array.from(new Set((approvalCodes || []).map(normalizeCode_).filter(Boolean)));
  const approvalSet = new Set(approval);
  const canonicalByCode = {};
  (allCatalogRows || []).forEach(r => {
    const c = normalizeCode_(r.__CODE);
    if (c && !canonicalByCode[c]) canonicalByCode[c] = normalizeCode_(r.__CANONICAL) || c;
  });
  const ownCanonicals = new Set(approval.map(c => canonicalByCode[c] || c));
  return (observedCodes || []).filter(code => {
    const c = normalizeCode_(code);
    if (!c) return false;
    if (approvalSet.has(c)) return true;
    if (approval.some(a => isExcludedEquivalencePair_(a, c, exclusions))) return false;
    if (canonicalByCode[c] && !ownCanonicals.has(canonicalByCode[c])) return false;
    return true;
  });
}

function getObservedActualCodesForReglaCodes_(cumplimientoResolved, reglaCodes, fallbackCodes) {
  const reglaSet = new Set((reglaCodes || []).map(normalizeCode_).filter(Boolean));
  const out = new Set((fallbackCodes || []).map(normalizeCode_).filter(Boolean));

  (cumplimientoResolved || []).forEach(r => {
    if (!reglaSet.has(normalizeCode_(r.reglaCode))) return;
    const actual = normalizeCode_(r.actualCode);
    if (actual) out.add(actual);
  });

  return Array.from(out).sort();
}

// "(p)" (concurrente): un alumno queda HABILITADO para inscribir un curso cuyo
// prerrequisito viene marcado "(p)" si, en vez de tener ese prerrequisito APROBADO,
// simplemente cumple los requisitos propios de ESE prerrequisito (está HABILITADO para
// inscribirlo). Esta función evalúa esa cadena recursivamente: si el prerrequisito propio
// del prerrequisito también viene marcado "(p)", basta con estar habilitado para inscribir
// ese, y así sucesivamente. `visited` evita ciclos infinitos si el catálogo los tuviera.
// Si no se alcanzó a registrar la cadena de requisitos propios de `canonicalCode` (por
// ejemplo, por no encontrarse su fila en el catálogo), se retorna false de forma
// conservadora — no se asume habilitación sin poder verificarla.
function isStudentEligibleForCourse_(rec, canonicalCode, prereqMetaByCanonical, visited) {
  visited = visited || new Set();
  if (visited.has(canonicalCode)) return false;
  visited.add(canonicalCode);
  const meta = prereqMetaByCanonical[canonicalCode];
  const ownClauses = meta && meta.ownRequisiteClauses;
  if (ownClauses === null || ownClauses === undefined) return false;
  return ownClauses.every(ownClause => (ownClause.alternatives || []).some(ownAlt => {
    const ownCodes = ownAlt.codes || [];
    if (!ownCodes.length) return false;
    return ownCodes.every((ownCode, ownIdx) => {
      const op = rec.prereqs && rec.prereqs[ownCode] ? rec.prereqs[ownCode] : null;
      if (op && op.estadoCurso === 'APROBADO') return true;
      if (ownAlt.concurrent && ownAlt.concurrent[ownIdx]) {
        return isStudentEligibleForCourse_(rec, ownCode, prereqMetaByCanonical, visited);
      }
      return false;
    });
  }));
}

// PASAN necesita algo más fino que isStudentEligibleForCourse_ para una exigencia "(p)" que
// quedó excluida como "cuello de botella" (porque no requiere APROBAR nada, solo estar
// habilitado): un alumno puede no estar HOY habilitado para ese prerrequisito "(p)" pero
// estar cursando, ahora mismo, alguno de los requisitos propios de ESE prerrequisito — en
// cuyo caso podría quedar habilitado justo el próximo período, al mismo tiempo que aprueba el
// cuello de botella principal. En vez de un booleano, esta función devuelve un PESO en [0,1]:
// 1 si el alumno ya está habilitado hoy (aprobado, o cumple sus requisitos propios); si algún
// requisito propio no se cumple hoy pero lo está cursando, se pondera por su tasa histórica
// de aprobación (mismo mecanismo que el cuello de botella no-"(p)" de PASAN); si no lo cumple
// ni lo está cursando, esa vía aporta 0. Se asume independencia entre exigencias y entre
// alternativas (misma simplificación que ya usa el resto de PASAN). `visited` evita ciclos.
function computeConcurrentEligibilityWeight_(rec, canonicalCode, prereqMetaByCanonical, historico, targetPeriod, visited) {
  visited = visited || new Set();
  if (visited.has(canonicalCode)) return 0;
  visited.add(canonicalCode);

  const meta = prereqMetaByCanonical[canonicalCode];
  const ownClauses = meta && meta.ownRequisiteClauses;
  if (ownClauses === null || ownClauses === undefined) return 0;
  if (!ownClauses.length) return 1; // sin requisitos propios: siempre habilitado

  let totalWeight = 1; // todas las exigencias propias deben cumplirse (independencia asumida)
  ownClauses.forEach(ownClause => {
    let noneSatisfied = 1; // probabilidad de que NINGUNA alternativa de esta exigencia se cumpla
    (ownClause.alternatives || []).forEach(ownAlt => {
      const ownCodes = ownAlt.codes || [];
      if (!ownCodes.length) return;
      let altWeight = 1; // producto sobre los códigos de esta alternativa (si trae "Y" interno)
      ownCodes.forEach((ownCode, ownIdx) => {
        const op = rec.prereqs && rec.prereqs[ownCode] ? rec.prereqs[ownCode] : null;
        const estado = op ? op.estadoCurso : '';
        let codeWeight;
        if (getManualEstadoRank_(estado) === 3) {
          codeWeight = 1; // ya aprobado
        } else if (ownAlt.concurrent && ownAlt.concurrent[ownIdx]) {
          codeWeight = computeConcurrentEligibilityWeight_(rec, ownCode, prereqMetaByCanonical, historico, targetPeriod, visited);
        } else if (getManualEstadoRank_(estado) === 2) {
          // Mismo criterio que el cuello de botella principal de PASAN: cursar algo AHORA
          // solo cuenta como "transición de este período" si ese algo está exactamente un
          // semestre antes del curso que lo exige (aquí, el propio curso "(p)", no el curso
          // objetivo final) — si está a 2+ semestres de distancia, no se asume que vaya a
          // quedar resuelto a tiempo, igual que se ignora un prerrequisito lejano en el
          // cuello de botella no-"(p)".
          const parentRow = meta ? meta.row : null;
          const ownMeta = prereqMetaByCanonical[ownCode];
          const ownRow = ownMeta ? ownMeta.row : null;
          const gapOk = parentRow && ownRow && isDirectNextSemesterGapAllowed_(
            getSemesterNumberForMajor_(parentRow, extractCodePrefix_(parentRow.__CODE)),
            getSemesterNumberForMajor_(ownRow, extractCodePrefix_(ownRow.__CODE))
          );
          if (gapOk) {
            const appr = getHistoricalRateForCourses_([ownCode], historico, targetPeriod, 'APPROVAL', prereqMetaByCanonical);
            codeWeight = appr.rate;
          } else {
            codeWeight = 0;
          }
        } else {
          codeWeight = 0; // ni aprobado, ni cursando, ni "(p)": no va en camino a cumplirse
        }
        altWeight *= codeWeight;
      });
      noneSatisfied *= (1 - altWeight);
    });
    totalWeight *= (1 - noneSatisfied);
  });
  return totalWeight;
}

function computeManualSummaryValues_(ctx) {
  const {
    byRut,
    targetCanonical,
    targetRow,
    targetTitle,
    targetMajor,
    targetEnrollmentCodes,
    targetPeriod,
    prereqCanonicalsOrdered,
    prereqMetaByCanonical,
    prereqClauses,
    currentEnrollments,
    mirrorEnrollments,
    cumplimientoResolved,
    historico,
    eleccionEspecialidad,
    planOfRut
  } = ctx;

  // Desglose por PE actual del alumno (ver buildPlanBreakdownRows_): para cada valor se
  // acumula, además del total, el aporte (sin redondear) de los alumnos de cada PE.
  const planOf = (rut, rec) => (typeof planOfRut === 'function' ? planOfRut(rut, rec) : '') || '';
  const rawByPlan = {};
  const addRaw = (plan, field, value) => {
    if (!value) return;
    if (!rawByPlan[plan]) rawByPlan[plan] = { habilitados: 0, reprueban: 0, pasan: 0, pasanPrimerIngreso: 0 };
    rawByPlan[plan][field] += value;
  };

  const clauses = prereqClauses || [];
  const targetSem = getSemesterNumberForMajor_(targetRow, extractCodePrefix_(targetRow.__CODE));

  // HABILITADOS: el curso objetivo exige TODAS las "exigencias" (clauses, separadas por
  // ";" o "," en Requisitos). Cada exigencia se cumple si el alumno aprobó AL MENOS UNA
  // de sus alternativas (separadas por " o "); y una alternativa se cumple solo si el
  // alumno aprobó TODOS los cursos que la componen (cuando viene como "(A, B)").
  let habilitados = 0;
  Object.keys(byRut || {}).forEach(rut => {
    const rec = byRut[rut] || {};
    const targetState = rec.target && rec.target.estadoCurso ? rec.target.estadoCurso : '';
    if (targetState !== 'DEBE') return;
    const ok = clauses.every(clause => {
      return (clause.alternatives || []).some(alt => {
        const codes = alt.codes || [];
        if (!codes.length) return false;
        return codes.every((code, idx) => {
          const p = rec.prereqs && rec.prereqs[code] ? rec.prereqs[code] : null;
          if (p && p.estadoCurso === 'APROBADO') return true;
          // "(p)": el alumno no necesita tener APROBADO este prerrequisito; basta con que
          // esté HABILITADO para inscribirlo (cumpla los requisitos propios de ESE curso).
          if (alt.concurrent && alt.concurrent[idx]) {
            return isStudentEligibleForCourse_(rec, code, prereqMetaByCanonical);
          }
          return false;
        });
      });
    });
    if (ok) { habilitados++; addRaw(planOf(rut, rec), 'habilitados', 1); }
  });

  const targetEnrolledCount = countCurrentEnrolledByCodes_(currentEnrollments, targetEnrollmentCodes || []);
  const targetOffered10 = hasTicket_(getFieldByAliases_(targetRow, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_10));
  const targetOffered20 = hasTicket_(getFieldByAliases_(targetRow, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_20));
  const targetFail = getHistoricalRateForCourse_(targetCanonical, historico, targetPeriod, 'FAIL', targetOffered10, targetOffered20);
  const reprueban = Math.round(targetEnrolledCount * targetFail.rate);
  if (targetFail.rate) {
    const enrolledRuts = new Set();
    Array.from(new Set((targetEnrollmentCodes || []).map(normalizeCode_).filter(Boolean))).forEach(code => {
      const bucket = currentEnrollments.byCode && currentEnrollments.byCode[code];
      if (bucket && bucket.students) bucket.students.forEach(rut => enrolledRuts.add(rut));
    });
    enrolledRuts.forEach(rut => addRaw(planOf(rut, byRut[rut]), 'reprueban', targetFail.rate));
  }

  // PASAN: para cada exigencia (clause) del curso objetivo, se consideran las
  // alternativas de un solo curso (sin "Y" interno) que estén exactamente un semestre
  // antes del curso objetivo — esas son las que representan un flujo directo de alumnos
  // que, al aprobar, quedan habilitados el próximo período ("exigencias directas").
  // Cuando una exigencia directa tiene más de una alternativa (p. ej. el curso antiguo y
  // su reemplazo tras un cambio de malla, como "Probabilidades y Estadística o
  // Estadística Aplicada"), se combinan como una sola población: unión de inscritos de
  // todas ellas y tasa de aprobación combinada, porque basta con aprobar cualquiera de
  // las alternativas. Si una exigencia no tiene ninguna alternativa directa, esa
  // exigencia no aporta al cálculo de PASAN (igual que antes cuando el prerrequisito no
  // cumplía la brecha de semestre).
  //
  // Con UNA O MÁS exigencias directas se usa siempre el mismo cálculo por alumno, nunca un
  // conteo agregado de inscritos en el prerrequisito (ni siquiera cuando hay una sola
  // exigencia directa): contar agregadamente cuántos alumnos están inscritos en el
  // prerrequisito y multiplicar por su tasa de aprobación sobreestima PASAN en cuanto el
  // prerrequisito se dicte también para OTRAS carreras que no tienen el curso objetivo en
  // su malla vía CUMPLIMIENTO MALLA (p. ej. un alumno de otra carrera que toma el
  // prerrequisito como electivo, sin que el curso objetivo sea parte de su plan) — ese
  // alumno jamás va a "pasar" a este curso objetivo, así que no debe contarse aquí. Tampoco
  // se toma el mínimo entre las exigencias tratando cada una como una población
  // independiente: quedarse con el "cuello de botella" subestima el resultado, porque en
  // realidad es la MISMA población de alumnos que
  // DEBEN el curso objetivo, repartida en distintos estados frente a cada exigencia (uno
  // puede tener una exigencia ya aprobada de antes y estar cursando solo la otra). En vez
  // de eso, se agrupan los alumnos que DEBEN el curso objetivo según qué exigencias
  // directas tienen ya APROBADAS y cuáles están CURSANDO, y se pondera cada grupo por el
  // producto de las tasas de aprobación de las exigencias que le faltan por aprobar
  // (asumiendo independencia entre ellas, a falta de tasas de aprobación conjuntas
  // históricas). Los alumnos que para alguna exigencia directa no están ni aprobados ni
  // cursando (no van en camino a cumplirla el próximo período) no se cuentan; los que ya
  // tienen todas las exigencias directas aprobadas tampoco (ya completaron esa vía).
  //
  // PLAN COMÚN -> ESPECIALIDAD: los alumnos cursan primero un tronco de Plan Común
  // (carrera "ING" en CUMPLIMIENTO MALLA) y solo al final eligen especialidad (ICI, IOC,
  // ICE, ICC, ICA, ICQ). Mientras siguen en Plan Común, su malla todavía no exige un
  // curso propio de una especialidad puntual, así que NUNCA aparecen como "DEBE" ese
  // curso — aunque puedan estar rindiendo, ahora mismo, el prerrequisito de Plan Común
  // que los habilitaría si eligieran justo esa especialidad. Por eso, para cada exigencia
  // directa cuyo prerrequisito es de Plan Común, además de los alumnos ya declarados en
  // la especialidad del curso objetivo (que cuentan al 100%, igual que siempre) se suma
  // una fracción estimada de los alumnos aún en Plan Común: la proporción que, según la
  // hoja ELECCION ESPECIALIDAD, se estima que elegirá justo esa especialidad (N de la
  // especialidad / total estimado entre todas). Los alumnos ya declarados en OTRA
  // especialidad no se cuentan (nunca cursarán este curso). Si ELECCION ESPECIALIDAD no
  // tiene ningún N ESTIMADO cargado todavía, este ajuste no se aplica y el cálculo queda
  // igual que antes.
  //
  // PASAN PRIMER INGRESO: los alumnos de Plan Común no pueden incluirse en el listado de
  // alumnos por RUT de la hoja (su CUMPLIMIENTO MALLA no proyecta este curso porque aún no
  // eligen especialidad, así que no sabemos con certeza quiénes son), pero sí se puede
  // estimar cuántos serán. En vez de sumarlos dentro de PASAN, se reportan aparte en
  // "PASAN PRIMER INGRESO": el aporte de esos alumnos de Plan Común, ponderado por
  // shareTargetMajor, se resta de PASAN y se muestra en esta casilla separada. PASAN queda
  // así limitado a los alumnos ya declarados en la especialidad (los que sí aparecen en el
  // listado por RUT).
  let pasan = 0;
  let pasanPrimerIngreso = 0;
  if (clauses.length) {
    const pasanClauses = [];
    // Exigencias "(p)" que quedaron sin ninguna alternativa no-"(p)" que califique como
    // cuello de botella directo: en vez de ignorarlas por completo, se guardan aquí para
    // exigirlas como condición ADICIONAL (ver computeConcurrentEligibilityWeight_) — un
    // alumno que va camino a aprobar el cuello de botella igual necesita, para poder
    // inscribir el curso objetivo, estar habilitado (o en camino a estarlo) para el
    // prerrequisito "(p)". Ej.: "Mecánica y Ondas" exige "Introducción a la Mecánica,
    // Cálculo I (p)" — el cuello de botella es "Introducción a la Mecánica", pero un alumno
    // que la aprueba igual no puede inscribir "Mecánica y Ondas" si no está también
    // habilitado (o en camino a estarlo) para "Cálculo I".
    const concurrentGatingClauses = [];
    clauses.forEach(clause => {
      const qualifyingCodes = [];
      const concurrentCandidateCodes = [];
      (clause.alternatives || []).forEach(alt => {
        const codes = alt.codes || [];
        if (codes.length !== 1) return;
        // "(p)": no representa el verdadero cuello de botella para PASAN — el alumno no
        // necesita aprobar este curso para quedar habilitado, así que esta alternativa no
        // cuenta como "exigencia directa" (solo cuenta la exigencia no "(p)", si existe). Se
        // guarda como candidata para el chequeo adicional de más abajo.
        if (alt.concurrent && alt.concurrent[0]) { concurrentCandidateCodes.push(codes[0]); return; }
        const code = codes[0];
        const meta = prereqMetaByCanonical[code];
        const prereqRow = meta ? meta.row : null;
        if (!prereqRow) return;
        const prereqSem = getSemesterNumberForMajor_(prereqRow, extractCodePrefix_(prereqRow.__CODE));
        if (!isDirectNextSemesterGapAllowed_(targetSem, prereqSem)) return;
        qualifyingCodes.push(code);
      });
      if (!qualifyingCodes.length) {
        if (concurrentCandidateCodes.length) concurrentGatingClauses.push({ codes: concurrentCandidateCodes });
        return;
      }

      const enrollmentCodes = [];
      let isPlanComun = false;
      qualifyingCodes.forEach(code => {
        const meta = prereqMetaByCanonical[code];
        if (meta && meta.row && isPlanComunRow_(meta.row)) isPlanComun = true;
        (meta && (meta.enrollmentCodeList && meta.enrollmentCodeList.length ? meta.enrollmentCodeList : meta.approvalCodeList) || [code]).forEach(c => enrollmentCodes.push(c));
      });
      const appr = getHistoricalRateForCourses_(qualifyingCodes, historico, targetPeriod, 'APPROVAL', prereqMetaByCanonical);
      pasanClauses.push({ qualifyingCodes, enrollmentCodes, rate: appr.rate, isPlanComun });
    });

    // Fracción estimada de alumnos de Plan Común que elegirá justo la especialidad del
    // curso objetivo. 0 (y por lo tanto sin ajuste) si ELECCION ESPECIALIDAD no tiene
    // datos cargados, o si el curso objetivo no tiene una carrera asociada.
    const shareTargetMajor = (eleccionEspecialidad && eleccionEspecialidad.total > 0 && targetMajor)
      ? (eleccionEspecialidad.byCarrera[String(targetMajor).trim().toUpperCase()] || 0) / eleccionEspecialidad.total
      : 0;
    const applyPlanComunAdjustment = shareTargetMajor > 0;

    // Peso [0,1] de que UN alumno concreto vaya a cumplir, además del cuello de botella, TODAS
    // las exigencias "(p)" que quedaron en concurrentGatingClauses (independencia asumida
    // entre ellas). 1 si no hay ninguna (comportamiento idéntico a antes de este ajuste).
    function computeConcurrentGatingWeightForRecord_(rec) {
      if (!concurrentGatingClauses.length) return 1;
      let weight = 1;
      concurrentGatingClauses.forEach(gc => {
        let noneSatisfied = 1;
        gc.codes.forEach(code => {
          const w = computeConcurrentEligibilityWeight_(rec, code, prereqMetaByCanonical, historico, targetPeriod);
          noneSatisfied *= (1 - w);
        });
        weight *= (1 - noneSatisfied);
      });
      return weight;
    }

    if (pasanClauses.length) {
      // Alumnos ya declarados en la especialidad del curso objetivo (aparecen con target
      // DEBE): cuentan al 100%, exactamente igual que antes de este ajuste — salvo que ahora
      // no se suma 1 por alumno, sino su peso de "concurrent gating" (ver arriba), para no
      // sobreestimar a quienes aprobarían el cuello de botella pero seguirían bloqueados por
      // una exigencia "(p)" que no cumplen ni están en camino a cumplir.
      const countByPendingKey = {};
      Object.keys(byRut || {}).forEach(rut => {
        const rec = byRut[rut] || {};
        if (!rec.target || rec.target.estadoCurso !== 'DEBE') return;

        const pending = [];
        let anyOtro = false;
        for (let i = 0; i < pasanClauses.length; i++) {
          let bestRank = -1;
          pasanClauses[i].qualifyingCodes.forEach(code => {
            const p = rec.prereqs && rec.prereqs[code];
            const r = getManualEstadoRank_(p ? p.estadoCurso : '');
            if (r > bestRank) bestRank = r;
          });
          if (bestRank === 3) continue; // ya aprobada: no queda pendiente
          if (bestRank === 2) { pending.push(i); continue; } // cursando: queda pendiente
          anyOtro = true; // ni aprobada ni cursando: no va en camino a cumplirla
          break;
        }
        if (anyOtro || !pending.length) return;

        const gatingWeight = computeConcurrentGatingWeightForRecord_(rec);
        if (!gatingWeight) return;

        const key = pending.join(',');
        countByPendingKey[key] = (countByPendingKey[key] || 0) + gatingWeight;
        let w = gatingWeight;
        pending.forEach(i => { w *= pasanClauses[i].rate; });
        addRaw(planOf(rut, rec), 'pasan', w);
      });

      // Alumnos todavía en Plan Común (nunca tienen target DEBE, así que no están en el
      // grupo de arriba): se clasifican igual, por patrón de exigencias directas
      // pendientes, pero ponderados además por shareTargetMajor. Un alumno de Plan Común
      // nunca puede estar "cursando" una exigencia que sea de una especialidad (no la ha
      // elegido todavía), así que esos casos quedan descartados solos por el chequeo de
      // "anyOtro" — no hace falta distinguir aquí cuáles exigencias son de Plan Común.
      const countByPendingKeyPlanComun = {};
      if (applyPlanComunAdjustment) {
        Object.keys(byRut || {}).forEach(rut => {
          const rec = byRut[rut] || {};
          if (rec.target) return; // ya contado arriba, o tiene otro estado de target
          if (String(rec.carrera || '').trim().toUpperCase() !== ESPECIALIDAD_CONFIG.CARRERA_PLAN_COMUN) return;

          const pending = [];
          let anyOtro = false;
          for (let i = 0; i < pasanClauses.length; i++) {
            let bestRank = -1;
            pasanClauses[i].qualifyingCodes.forEach(code => {
              const p = rec.prereqs && rec.prereqs[code];
              const r = getManualEstadoRank_(p ? p.estadoCurso : '');
              if (r > bestRank) bestRank = r;
            });
            if (bestRank === 3) continue;
            if (bestRank === 2) { pending.push(i); continue; }
            anyOtro = true;
            break;
          }
          if (anyOtro || !pending.length) return;

          const gatingWeight = computeConcurrentGatingWeightForRecord_(rec);
          if (!gatingWeight) return;

          const key = pending.join(',');
          countByPendingKeyPlanComun[key] = (countByPendingKeyPlanComun[key] || 0) + gatingWeight;
          let w = gatingWeight * shareTargetMajor;
          pending.forEach(i => { w *= pasanClauses[i].rate; });
          addRaw(planOf(rut, rec), 'pasanPrimerIngreso', w);
        });
      }

      let total = 0;
      Object.keys(countByPendingKey).forEach(key => {
        let weight = 1;
        key.split(',').forEach(idxStr => { weight *= pasanClauses[Number(idxStr)].rate; });
        total += countByPendingKey[key] * weight;
      });
      pasan = Math.round(total);

      let totalPrimerIngreso = 0;
      Object.keys(countByPendingKeyPlanComun).forEach(key => {
        let weight = shareTargetMajor;
        key.split(',').forEach(idxStr => { weight *= pasanClauses[Number(idxStr)].rate; });
        totalPrimerIngreso += countByPendingKeyPlanComun[key] * weight;
      });
      pasanPrimerIngreso = Math.round(totalPrimerIngreso);
    }
  }

  const mirrorTargetTotal = countCurrentEnrolledByCodes_(mirrorEnrollments, targetEnrollmentCodes || []);

  // Desglose entero por PE que suma exactamente cada total de arriba (resto mayor).
  const plans = Object.keys(rawByPlan);
  const byPlan = {};
  plans.forEach(pl => { byPlan[pl] = {}; });
  [['habilitados', habilitados], ['reprueban', reprueban], ['pasan', pasan], ['pasanPrimerIngreso', pasanPrimerIngreso]].forEach(([field, total]) => {
    const parts = apportionToTotal_(plans.map(pl => rawByPlan[pl][field]), total);
    plans.forEach((pl, i) => { byPlan[pl][field] = parts[i]; });
  });

  return { habilitados, reprueban, pasan, pasanPrimerIngreso, mirrorTargetTotal, byPlan };
}

// PE actual de un alumno para el desglose por PE: la hoja de catálogo que CONFIGURACION
// CATALOGOS / PE VIGENTES asigna a su carrera y período de catálogo. Para alumnos aún en Plan
// Común (o sin carrera conocida) se usa la carrera del archivo, porque el desglose responde a
// "con qué plan llegarán a este curso". '' si no hay período de catálogo.
function resolveStudentPlanSheet_(rut, rec, activeStudents, catalogRules, targetMajor) {
  const st = (activeStudents && activeStudents[rut]) || {};
  const catalogPeriod = toNumber_((rec && rec.catalogo) || st.catalogPeriod);
  if (!catalogPeriod) return '';
  let major = st.major || inferMajor_((rec && rec.carrera) || '', '');
  if (!major || major === ESPECIALIDAD_CONFIG.CARRERA_PLAN_COMUN) major = targetMajor;
  return resolveCatalogSheetNameWithFallback_(catalogRules || [], major, catalogPeriod);
}

// Rótulo de una hoja de catálogo para el desglose: "CATALOGO PE2027" -> "PE 2027",
// "CATALOGO OLD" -> "PE OLD".
function planLabelForSheet_(sheetName) {
  let s = String(sheetName || '').trim().toUpperCase().replace(/^CATALOGO\s*/, '');
  s = s.replace(/^PE\s*(\d)/, 'PE $1');
  if (!s) return 'SIN PE';
  return s.indexOf('PE') === 0 ? s : 'PE ' + s;
}

// Orden del desglose: planes antiguos ("OLD") primero y luego por año.
function planSortKey_(sheetName) {
  const s = String(sheetName || '').toUpperCase();
  if (s.indexOf('OLD') >= 0) return 0;
  const m = s.match(/(\d{4})/);
  return m ? Number(m[1]) : 9999;
}

// Filas "DEMANDA POR PE" de la hoja de curso: una por cada catálogo que la configuración asigna
// a la carrera del archivo (PE 2027 solo donde aplica), más cualquier otro PE en que haya
// alumnos. Cada fila trae TOTAL (= HABILITADOS + REPRUEBAN + PASAN + PASAN PRIMER INGRESO de
// los alumnos de ese PE), el desglose, y los códigos del curso en ese PE —el que identifica su
// NRC dentro de la lista cruzada—.
function buildPlanBreakdownRows_(byPlan, catalogRules, targetMajor, sheetNames, allCatalogRows, targetApprovalCodes) {
  const major = String(targetMajor || '').trim().toUpperCase();
  const sheets = new Set();
  (catalogRules || []).forEach(rule => {
    const c = String(rule.carrera || '').trim().toUpperCase();
    if (!c || c === CATALOG_CONFIG.WILDCARD_CARRERA || c === major) sheets.add(rule.hoja);
  });
  // Una regla "TODAS" puede quedar completamente tapada por reglas de la carrera (mismo rango);
  // igual se muestra: es preferible una fila en 0 que ocultar un PE donde podría haber alumnos.
  Object.keys(byPlan || {}).forEach(pl => { if (pl) sheets.add(pl); });
  const ordered = Array.from(sheets).filter(Boolean).sort((a, b) => planSortKey_(a) - planSortKey_(b));

  // Código del curso en cada PE. Se prefieren las filas con semestre en la carrera (o en Plan
  // Común), para no listar variantes como "Métodos Estadísticos (HI)" que reutilizan otro código.
  const approval = new Set((targetApprovalCodes || []).map(normalizeCode_));
  const codesForSheet = sheet => {
    const rows = (allCatalogRows || []).filter(r => r.__PLAN_TYPE === sheet && approval.has(normalizeCode_(r.__CODE)));
    const withSemester = rows.filter(r => getSemesterNumberForMajor_(r, major) > 0);
    return Array.from(new Set((withSemester.length ? withSemester : rows).map(r => normalizeCode_(r.__CODE)))).sort().join(' / ');
  };

  const out = [['DEMANDA POR PE', 'TOTAL', 'HABILITADOS', 'REPRUEBAN', 'PASAN', 'PASAN PRIMER INGRESO', 'CODIGO']];
  ordered.forEach(sheet => {
    const v = (byPlan && byPlan[sheet]) || {};
    const h = v.habilitados || 0, r = v.reprueban || 0, p = v.pasan || 0, pi = v.pasanPrimerIngreso || 0;
    out.push([planLabelForSheet_(sheet), h + r + p + pi, h, r, p, pi, codesForSheet(sheet)]);
  });
  const sinPe = byPlan && byPlan[''];
  if (sinPe) {
    const h = sinPe.habilitados || 0, r = sinPe.reprueban || 0, p = sinPe.pasan || 0, pi = sinPe.pasanPrimerIngreso || 0;
    if (h + r + p + pi) out.push(['SIN PE', h + r + p + pi, h, r, p, pi, '']);
  }
  return out;
}

// Reparte un total entero en partes enteras proporcionales a `raws`, que suman exactamente
// `total` (método del resto mayor). Si todos los raws son 0, devuelve ceros.
function apportionToTotal_(raws, total) {
  const sum = raws.reduce((a, b) => a + b, 0);
  if (!sum || !total) return raws.map(() => 0);
  const scaled = raws.map(r => r * total / sum);
  const out = scaled.map(Math.floor);
  let rest = total - out.reduce((a, b) => a + b, 0);
  scaled
    .map((v, i) => ({ i, frac: v - Math.floor(v) }))
    .sort((a, b) => b.frac - a.frac)
    .forEach(({ i }) => { if (rest > 0) { out[i]++; rest--; } });
  return out;
}

// Igual que getHistoricalRateForCourse_ pero combinando varios códigos canónicos en una
// sola tasa (numerador y denominador sumados entre todos), para exigencias con
// alternativas equivalentes (p. ej. el curso antiguo y el nuevo tras un cambio de malla).
function getHistoricalRateForCourses_(canonicalCodes, historico, targetPeriod, mode, prereqMetaByCanonical) {
  let numerator = 0;
  let denominator = 0;
  (canonicalCodes || []).forEach(canonicalCode => {
    const meta = prereqMetaByCanonical ? prereqMetaByCanonical[canonicalCode] : null;
    const row = meta ? meta.row : null;
    const offered10 = row ? hasTicket_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_10)) : false;
    const offered20 = row ? hasTicket_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_20)) : false;
    const rows = historico.byCanonical[canonicalCode] || [];
    const selectedPeriods = selectHistoricalPeriods_(rows, targetPeriod, offered10, offered20);
    selectedPeriods.forEach(period => {
      const approved = sumHistoricalValueForPeriod_(rows, 'APROB', period);
      const failed = sumHistoricalValueForPeriod_(rows, 'REPROB', period);
      numerator += (mode === 'FAIL') ? failed : approved;
      denominator += approved + failed;
    });
  });
  return { rate: denominator > 0 ? numerator / denominator : 0 };
}

function buildBestStateByRutAndReglaCode_(cumplimientoResolved) {
  const out = {};
  cumplimientoResolved.forEach(r => {
    if (!out[r.rut]) out[r.rut] = {};
    const key = normalizeCode_(r.reglaCode || r.code);
    const current = out[r.rut][key] || null;
    out[r.rut][key] = chooseBetterManualCourseState_(current, r);
  });
  return out;
}

function getBestEstadoCursoForRutCodeSet_(stateByRutAndCode, rut, codeSet) {
  const row = stateByRutAndCode[rut] || {};
  let best = '';
  let bestRank = -1;
  Array.from(codeSet || []).forEach(code => {
    const rec = row[code];
    if (!rec) return;
    const rank = getManualEstadoRank_(rec.estadoCurso);
    if (rank > bestRank) {
      bestRank = rank;
      best = String(rec.estadoCurso || '').trim();
    }
  });
  return best;
}

function countCurrentEnrolledByCodes_(currentEnrollments, codeList) {
  const out = new Set();
  Array.from(new Set((codeList || []).map(normalizeCode_).filter(Boolean))).forEach(code => {
    const bucket = currentEnrollments.byCode && currentEnrollments.byCode[code];
    if (!bucket || !bucket.students) return;
    bucket.students.forEach(rut => out.add(rut));
  });
  return out.size;
}

// Igual que countCurrentEnrolledByCodes_ pero contando solo a los alumnos cuya carrera
// declarada (studentCareer, ver buildCurrentEnrollmentIndex_) coincide exactamente con
// `career` (por ejemplo, "ICI" para ya-declarados, o "ING" para Plan Común/sin declarar).
function countCurrentEnrolledByCodesForCareer_(currentEnrollments, codeList, career) {
  const targetCareer = String(career || '').trim().toUpperCase();
  if (!targetCareer) return 0;
  const out = new Set();
  Array.from(new Set((codeList || []).map(normalizeCode_).filter(Boolean))).forEach(code => {
    const bucket = currentEnrollments.byCode && currentEnrollments.byCode[code];
    if (!bucket || !bucket.records) return;
    bucket.records.forEach(rec => {
      if (String(rec.studentCareer || '').trim().toUpperCase() === targetCareer) out.add(rec.rut);
    });
  });
  return out.size;
}

function chooseBetterManualCourseState_(existing, candidate) {
  if (!existing) return candidate;
  const a = getManualEstadoRank_(existing.estadoCurso);
  const b = getManualEstadoRank_(candidate.estadoCurso);
  if (b > a) return candidate;
  if (b < a) return existing;
  return toNumber_(candidate.nota) > toNumber_(existing.nota) ? candidate : existing;
}


function getManualEstadoRank_(estado) {
  const s = normalizeText_(estado || '');
  if (s.indexOf('APROBADO') >= 0) return 3;
  if (s.indexOf('CURSANDO') >= 0) return 2;
  return 1;
}


function isRowOfferedInTargetPeriod_(row, targetPeriod) {
  const suffix = String(targetPeriod).slice(-2);
  return (suffix === '10' && hasTicket_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_10))) ||
         (suffix === '20' && hasTicket_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_20)));
}

function normalizeManualTitleKey_(text) {
  return removeAccents_(String(text || '').toUpperCase()).replace(/\s+/g, ' ').trim();
}

function getManualAllowedEnrollmentCodes_(canonicalCode, title, seedCodes, allCatalogRows) {
  const titleKey = normalizeManualTitleKey_(title);
  const out = new Set((seedCodes || []).map(normalizeCode_).filter(Boolean));

  (allCatalogRows || []).forEach(r => {
    if (r.__CANONICAL !== canonicalCode) return;
    const rowTitle = String(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || '').trim();
    if (titleKey && normalizeManualTitleKey_(rowTitle) !== titleKey) return;
    const code = normalizeCode_(r.__CODE);
    if (code) out.add(code);
  });

  return Array.from(out).sort();
}

// Cada fila de las hojas EQUIV_SHEETS se parte primero en componentes según HOMOLOGACIONES NO
// EQUIVALENTES (ver splitCodesByExclusions_), para que una homologación entre asignaturas
// distintas no las vincule como "el mismo curso".
function buildDirectEquivalenceLookup_(ss, exclusions) {
  if (exclusions === undefined) exclusions = buildEquivalenceExclusionSet_(ss);
  const lookup = {};
  readEquivSheetRowCodeLists_(ss).forEach(rowCodes => {
    splitCodesByExclusions_(rowCodes, exclusions).forEach(component => {
      component.forEach(code => {
        if (!lookup[code]) lookup[code] = [];
        lookup[code].push(component.slice());
      });
    });
  });
  return lookup;
}

function getDirectEquivalenceSetForCode_(code, directEquivLookup) {
  const normCode = normalizeCode_(code);
  if (!normCode) return [];
  const groups = (directEquivLookup && directEquivLookup[normCode]) ? directEquivLookup[normCode].slice() : [];
  if (!groups.length) return [normCode];
  groups.sort((a, b) => a.length - b.length || a.slice().sort().join('|').localeCompare(b.slice().sort().join('|')));
  const best = groups[0] || [normCode];
  const out = Array.from(new Set(best.map(normalizeCode_).filter(Boolean)));
  return out.length ? out : [normCode];
}

function arraysEqualAsSets_(a, b) {
  const aa = Array.from(new Set((a || []).map(normalizeCode_).filter(Boolean))).sort();
  const bb = Array.from(new Set((b || []).map(normalizeCode_).filter(Boolean))).sort();
  return aa.length === bb.length && aa.every((x, i) => x === bb[i]);
}

function getStandardCatalogTitleForCodes_(codes, allCatalogRows, preferredSheetName) {
  const normCodes = new Set((codes || []).map(normalizeCode_).filter(Boolean));
  const rows = (allCatalogRows || []).filter(r => normCodes.has(normalizeCode_(r.__CODE || '')));
  if (!rows.length) return '';
  // preferredSheetName puede ser un nombre o una lista en orden de prioridad.
  const prefs = (Array.isArray(preferredSheetName) ? preferredSheetName : [preferredSheetName]).filter(Boolean);
  let preferred = null;
  for (let i = 0; i < prefs.length && !preferred; i++) preferred = rows.find(r => r.__PLAN_TYPE === prefs[i]) || null;
  const row = preferred || rows[0];
  return String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || '').trim();
}

function extractCodePrefix_(code) {
  const m = String(code || '').trim().toUpperCase().match(/^([A-Z]{3})/);
  return m ? m[1] : '';
}

const MANUAL_HEADER_LABEL_REPLACEMENTS_ = {
  'ALGEBRA LINEAL': 'LINEAL',
  'CALCULO I': 'CALCULO I',
  'CALCULO II': 'CALCULO II',
  'ECUACIONES DIFERENCIALES': 'EDO',
  'METODOS ESTADISTICOS PARA LA GESTION': 'METODOS EST.',
  'MECANICA Y ONDAS': 'MECANICA',
  'ELECTRICIDAD Y MAGNETISMO': 'ELECTRICIDAD'
};

function buildShortManualHeaderLabel_(text) {
  return buildShortManualHeaderLabelWithWordCount_(text, 2);
}

// Igual que buildShortManualHeaderLabel_, pero permitiendo elegir cuántas palabras iniciales
// del título se conservan (en vez de siempre 2). La usa buildDistinctManualHeaderLabels_
// para poder "estirar" el rótulo de un curso puntual sin afectar a los demás.
function buildShortManualHeaderLabelWithWordCount_(text, wordCount) {
  const s = String(text || '').trim();
  if (!s) return '';
  const norm = removeAccents_(s).toUpperCase();
  if (MANUAL_HEADER_LABEL_REPLACEMENTS_[norm]) return MANUAL_HEADER_LABEL_REPLACEMENTS_[norm];
  const words = norm.split(/\s+/).filter(Boolean);
  if (words.length === 1) return words[0].slice(0, 12);
  return words.slice(0, wordCount).join(' ').slice(0, 40);
}

// Varios prerrequisitos de un mismo curso objetivo pueden compartir las primeras palabras
// del título (p. ej. "Introducción al Cálculo" e "Introducción al Álgebra y Geometría" en
// "Introducción a la Mecánica"): el rótulo corto de 2 palabras de buildShortManualHeaderLabel_
// sería idéntico para ambos ("INTRODUCCION AL"), haciendo que en la hoja parezca que solo
// hay UNA columna de estado en vez de dos. Esta función calcula, para el conjunto de
// prerrequisitos de UN curso objetivo, un rótulo corto por título que sea único dentro de
// ese conjunto: si dos o más colisionan, se les agregan progresivamente más palabras (3, 4,
// ...) SOLO a los títulos en conflicto, hasta distinguirse; si aun agotando todas las
// palabras del título siguen siendo iguales (dos códigos con el mismo título exacto), se usa
// el código como desempate final para garantizar que el rótulo nunca se repita.
// `titlesByCode` es un objeto { canonicalCode: titulo }.
function buildDistinctManualHeaderLabels_(titlesByCode) {
  const codes = Object.keys(titlesByCode || {});
  const wordCountByCode = {};
  codes.forEach(code => { wordCountByCode[code] = 2; });

  function currentLabel(code) {
    return buildShortManualHeaderLabelWithWordCount_(titlesByCode[code], wordCountByCode[code]);
  }

  const MAX_ITER = 12;
  for (let iter = 0; iter < MAX_ITER; iter++) {
    const groups = {};
    codes.forEach(code => {
      const label = currentLabel(code);
      (groups[label] || (groups[label] = [])).push(code);
    });
    let anyCollision = false;
    Object.keys(groups).forEach(label => {
      const group = groups[label];
      if (group.length <= 1) return;
      anyCollision = true;
      group.forEach(code => { wordCountByCode[code] += 1; });
    });
    if (!anyCollision) break;
  }

  const labels = {};
  codes.forEach(code => { labels[code] = currentLabel(code); });

  // Desempate final por código, por si dos títulos son literalmente idénticos.
  const seen = {};
  codes.forEach(code => {
    let label = labels[code];
    if (seen[label]) label = (label + ' ' + code).trim().slice(0, 48);
    seen[label] = true;
    labels[code] = label;
  });

  return labels;
}

function buildManualInputSheetName_(ss, title, code) {
  let clean = String(title || '').replace(/[\\/?*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!clean) clean = String(code || '').trim() || 'SIN NOMBRE';
  if (clean.length > 95) clean = clean.slice(0, 95).trim();
  if (!ss.getSheetByName(clean)) return clean;
  const fallback = (clean + ' ' + String(code || '').trim()).trim();
  if (!ss.getSheetByName(fallback)) return fallback.slice(0, 99);
  let i = 2;
  while (ss.getSheetByName((clean + ' (' + i + ')').slice(0, 99))) i++;
  return (clean + ' (' + i + ')').slice(0, 99);
}

/******************************************************
 * CATÁLOGOS / TARGETS / HISTÓRICO / INSCRITOS
 ******************************************************/
function buildCatalogIndex_(rows, planType, equivMap) {
  const byCode = {};
  const byCanonical = {};
  const rowsOut = [];
  rows.forEach(row => {
    const code = normalizeCode_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CODIGO));
    if (!code) return;
    const canonical = equivMap[code] || code;
    const enriched = Object.assign({}, row, { __PLAN_TYPE: planType, __CODE: code, __CANONICAL: canonical });
    byCode[code] = enriched;
    if (!byCanonical[canonical] || code === canonical) byCanonical[canonical] = enriched;
    rowsOut.push(enriched);
  });
  return { byCode, byCanonical, rows: rowsOut, planType };
}

function getTargetCoursesToEstimate_(catalog, targetPeriod) {
  const suffix = String(targetPeriod).slice(-2);
  const out = [];
  Object.keys(catalog.byCanonical).forEach(canonicalCode => {
    const row = catalog.byCanonical[canonicalCode];
    if (!row) return;
    const isOffered =
      (suffix === '10' && hasTicket_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_10))) ||
      (suffix === '20' && hasTicket_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.SECCIONES_20)));
    if (isOffered) out.push(canonicalCode);
  });
  return out.sort();
}

// `exclusions` (ver HOMOLOGACIONES NO EQUIVALENTES): si la fila histórica trae un código
// homologado que NO es equivalente al código realmente dictado (CODIGO), sus resultados no
// se atribuyen a ese código homologado — p. ej. una fila de "Teoría de Probabilidades" con
// homologación a "Biología de los Microorganismos" no debe sumar aprobados/reprobados a
// Biología.
function buildHistoricalIndex_(rows, equivMap, exclusions) {
  const byCanonical = {};
  rows.forEach(row => {
    let candidates = [row['CODIGO'], row['CODIGO PE OLD'], row['Código Homologado PE2022'], row['Curso Homologado 2016']]
      .map(v => normalizeCode_(v))
      .filter(Boolean);
    if (!candidates.length) return;
    const primary = normalizeCode_(row['CODIGO']);
    if (primary) candidates = candidates.filter(c => c === primary || !isExcludedEquivalencePair_(primary, c, exclusions));
    const canonicals = new Set(candidates.map(code => equivMap[code] || code));
    canonicals.forEach(canonical => {
      if (!byCanonical[canonical]) byCanonical[canonical] = [];
      byCanonical[canonical].push(row);
    });
  });
  return { byCanonical };
}


function buildCurrentEnrollmentIndex_(rows, activeStudents, equivMap, targetPeriod, catalogRules) {
  const byCanonical = {};
  const byCode = {};
  const cursandoLabel = 'CURSANDO ' + getPreviousPeriod_(targetPeriod);

  rows.forEach(row => {
    const rut = normalizeRut_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.RUT));
    if (!rut) return;
    const student = activeStudents[rut] || { planType: '', career: '', program: '', major: '', catalogPeriod: '' };

    const materia = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.MATERIA) || '').trim();
    const curso = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CURSO) || '').trim();
    let code = normalizeCode_((materia + curso).replace(/\s+/g, ''));
    if (!code) code = normalizeCode_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.ASIGNATURA));
    if (!code) return;

    const canonical = equivMap[code] || code;
    if (!byCanonical[canonical]) byCanonical[canonical] = { students: new Set(), records: [] };
    if (!byCode[code]) byCode[code] = { students: new Set(), records: [] };

    const title = String(row['ASIGNATURA'] || row['TITULO'] || row['TÍTULO'] || '').trim();
    const rec = {
      rut,
      canonical,
      code,
      descripcionRegla: title || code,
      titleResolved: title || code,
      estadoCurso: cursandoLabel,
      studentPlan: resolveCatalogSheetNameWithFallback_(catalogRules, student.major || '', toNumber_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CATALOGO))),
      // RAMOS INSCRITOS POR PERIODO no trae columna CARRERA propia: la carrera/especialidad
      // declarada del alumno se obtiene de activeStudents (CUMPLIMIENTO MALLA), que sí la
      // tiene y ya viene clasificada por inferMajor_ (ICI/IOC/ICE/ICC/ICA/ICQ, o "ING" para
      // Plan Común). Se deja el campo de la fila como respaldo por si alguna variante de la
      // hoja sí la trajera.
      studentCareer: student.major || student.career || String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CARRERA) || '').trim(),
      studentCatalog: getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CATALOGO) || ''
    };

    byCanonical[canonical].students.add(rut);
    byCanonical[canonical].records.push(rec);
    byCode[code].students.add(rut);
    byCode[code].records.push(rec);
  });

  return { byCanonical, byCode };
}

function getHistoricalRateForCourse_(canonicalCode, historico, targetPeriod, mode, isOffered10, isOffered20) {
  const rows = historico.byCanonical[canonicalCode] || [];
  const selectedPeriods = selectHistoricalPeriods_(rows, targetPeriod, isOffered10, isOffered20);
  let numerator = 0;
  let denominator = 0;
  selectedPeriods.forEach(period => {
    const approved = sumHistoricalValueForPeriod_(rows, 'APROB', period);
    const failed = sumHistoricalValueForPeriod_(rows, 'REPROB', period);
    const total = approved + failed;
    numerator += (mode === 'FAIL') ? failed : approved;
    denominator += total;
  });
  return { rate: denominator > 0 ? numerator / denominator : 0, periods: selectedPeriods };
}

function selectHistoricalPeriods_(rows, targetPeriod, isOffered10, isOffered20) {
  const allPeriods = extractHistoricalPeriods_(rows)
    .filter(p => Number(p) < Number(targetPeriod))
    .sort((a, b) => Number(b) - Number(a));
  if (!allPeriods.length) return [];
  const targetSuffix = String(targetPeriod).slice(-2);
  const mirrorSuffix = targetSuffix === '20' ? '10' : '20';
  if (isOffered10 && isOffered20) return allPeriods.filter(p => p.endsWith(mirrorSuffix)).slice(0, 2);
  return allPeriods.filter(period => {
    const approved = sumHistoricalValueForPeriod_(rows, 'APROB', period);
    const failed = sumHistoricalValueForPeriod_(rows, 'REPROB', period);
    return (approved + failed) > 0;
  }).slice(0, 2);
}

function extractHistoricalPeriods_(rows) {
  const periods = new Set();
  rows.forEach(row => {
    Object.keys(row).forEach(h => {
      const m = String(h).match(/20\d{4}/);
      if (m) periods.add(m[0]);
    });
  });
  return Array.from(periods);
}

function sumHistoricalValueForPeriod_(rows, type, period) {
  return (rows || []).reduce((acc, row) => acc + getNumericFromHistoricalRow_(row, type, period), 0);
}

function getNumericFromHistoricalRow_(row, type, period) {
  const normalizedType = normalizeText_(type).indexOf('APROB') >= 0 ? 'APROB' : 'REPROB';
  for (const k of Object.keys(row)) {
    const kk = normalizeText_(k);
    if (!kk.includes(period) || kk.includes('%')) continue;
    if (normalizedType === 'APROB' && (kk.includes('APROBADOS ' + period) || kk.includes('APROBADO ' + period))) return toNumber_(row[k]);
    if (normalizedType === 'REPROB' && (kk.includes('REPROBADOS ' + period) || kk.includes('REPROBADO ' + period))) return toNumber_(row[k]);
  }
  return 0;
}

/******************************************************
 * REQUISITOS / SEMESTRES
 ******************************************************/
// Gramática de la columna "Requisitos" del catálogo:
//   - ";" y "," (fuera de paréntesis) separan EXIGENCIAS independientes que deben
//     cumplirse todas (AND). Ej: "Optimización, Fundamentos de Economía" exige ambas.
//   - " o " (fuera de paréntesis) separa, dentro de una exigencia, ALTERNATIVAS de las
//     que basta con cumplir una (OR). Ej: "Probabilidades y Estadística o Estadística
//     Aplicada" se cumple con cualquiera de los dos (típicamente el nombre del curso
//     antes y después de un cambio de malla).
//   - Una alternativa puede venir entre paréntesis con varios cursos separados por ","
//     que en ese caso SÍ son todos obligatorios dentro de esa alternativa (AND dentro de
//     OR). Ej: "(Estadística Aplicada, Programación de Bajo Nivel) o (Estadística
//     Aplicada, Señales y Sistemas)".
// Fusiona, posición por posición, las exigencias (clauses) de dos versiones de Requisitos
// del MISMO curso objetivo (una por catálogo). En cada posición se unen las alternativas
// de ambos lados, sin duplicar — así una alternativa que solo el catálogo antiguo lista
// (p. ej. "Probabilidades y Estadística") no se pierde solo porque el catálogo PE2026 la
// redactó distinto o no la incluyó.
//
// La deduplicación es por TÍTULO normalizado de la alternativa, NO por código resuelto:
// un mismo curso "sin cambios" (p. ej. "Cálculo I") aparece con títulos IDÉNTICOS en
// ambos catálogos pero con CÓDIGOS distintos (uno por catálogo, ING1206 vs ING1202), y
// esa equivalencia ya la resuelve por separado el pooling por título de approvalCodeList
// (ver más abajo, donde se arma prereqCodeList). Si aquí se deduplicara por código, ese
// caso se trataría como dos alternativas distintas y se duplicaría indebidamente la
// población / tasa histórica para CUALQUIER prerrequisito compartido entre catálogos, no
// solo para el caso de un curso realmente reemplazado (título distinto). Deduplicar por
// título evita eso: solo se agrega una alternativa del otro catálogo cuando su título no
// coincide con ninguna ya presente en esa posición.
//
// Se asume que ambas listas tienen el mismo largo (verificado por el llamador antes de
// invocar esta función).
function mergeRequisiteClausesAcrossCatalogs_(clausesA, clausesB) {
  const a = clausesA || [];
  const b = clausesB || [];
  const len = Math.max(a.length, b.length);
  const out = [];
  for (let i = 0; i < len; i++) {
    const ca = a[i];
    const cb = b[i];
    if (ca && cb) {
      const seen = new Set();
      const alternatives = [];
      (ca.alternatives || []).concat(cb.alternatives || []).forEach(alt => {
        const key = (alt.titles || []).map(normalizeManualTitleKey_).sort().join('+');
        if (!key || seen.has(key)) return;
        seen.add(key);
        alternatives.push(alt);
      });
      out.push({ raw: [ca.raw, cb.raw].filter(Boolean).join(' / '), alternatives });
    } else if (ca) {
      out.push(ca);
    } else if (cb) {
      out.push(cb);
    }
  }
  return out;
}

// Devuelve { clauses: [ { alternatives: [ { titles, codes }, ... ] }, ... ] }.
function parseRequisites_(reqText, catalogsOrdered) {
  const text = String(reqText || '').trim();
  if (!text) return { clauses: [] };

  const slotTexts = splitTopLevelChars_(text, ';,').map(s => s.trim()).filter(Boolean);
  const clauses = slotTexts
    .map(slotText => parseRequisiteClause_(slotText, catalogsOrdered))
    .filter(clause => clause.alternatives.length);

  return { clauses };
}

function parseRequisiteClause_(slotText, catalogsOrdered) {
  const altTexts = splitTopLevelWord_(slotText, 'o').map(s => s.trim()).filter(Boolean);
  const alternatives = altTexts.map(altText => {
    const inner = stripWrappingParens_(altText);
    const courseTexts = splitTopLevelChars_(inner, ',').map(s => s.trim()).filter(Boolean);
    const titles = [];
    const codes = [];
    // "(p)" marca un prerrequisito de tipo "concurrente": el alumno puede inscribir el
    // curso objetivo si aprobó ese prerrequisito O si simplemente está HABILITADO para
    // inscribirlo (cumple los requisitos propios de ESE curso, sin necesidad de haberlo
    // ya cursado/aprobado). Se conserva el flag (en vez de solo limpiar el texto) para que
    // HABILITADOS y PASAN lo puedan tratar distinto de un prerrequisito secuencial normal.
    const concurrent = [];
    courseTexts.forEach(part => {
      const isConcurrent = /\(p\)/i.test(part);
      const cleaned = part.replace(/\(p\)/gi, '').trim();
      if (!cleaned) return;
      const resolved = resolveCourseTitleToCanonical_(cleaned, catalogsOrdered);
      if (!resolved) return;
      titles.push(cleaned);
      codes.push(resolved.canonical);
      concurrent.push(isConcurrent);
    });
    return { raw: altText, titles, codes, concurrent };
  }).filter(alt => alt.codes.length);

  return { raw: slotText, alternatives };
}

// Divide `text` en los caracteres de `chars` (cada uno tratado individualmente, no como
// grupo) que estén a profundidad 0 de paréntesis, es decir, ignora separadores que
// caigan dentro de "(...)".
function splitTopLevelChars_(text, chars) {
  const out = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '(') { depth++; continue; }
    if (ch === ')') { depth = Math.max(0, depth - 1); continue; }
    if (depth === 0 && chars.indexOf(ch) !== -1) {
      out.push(text.slice(start, i));
      start = i + 1;
    }
  }
  out.push(text.slice(start));
  return out;
}

// Divide `text` en las ocurrencias de la palabra completa `word` (sin distinguir
// mayúsculas) que estén a profundidad 0 de paréntesis.
function splitTopLevelWord_(text, word) {
  const depths = new Array(text.length);
  let depth = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '(') { depths[i] = depth; depth++; }
    else if (text[i] === ')') { depth = Math.max(0, depth - 1); depths[i] = depth; }
    else depths[i] = depth;
  }

  // \b se basa en \w (solo ASCII), así que una tilde o "ñ" pegada a la palabra (p. ej.
  // "Diseño") crea un límite de palabra falso justo antes/después de la "o" y la separa
  // como si fuera la conjunción "o". Se usa una clase de "letra" que incluye vocales
  // acentuadas y "ñ"/"ü" para no cortar en medio de una palabra en español.
  const WORD_CHAR = 'A-Za-zÀ-ÖØ-öø-ÿ0-9_';
  const re = new RegExp('(?<![' + WORD_CHAR + '])' + word + '(?![' + WORD_CHAR + '])', 'ig');
  const cuts = [];
  let m;
  while ((m = re.exec(text))) {
    if (depths[m.index] === 0) cuts.push([m.index, m.index + m[0].length]);
    if (m.index === re.lastIndex) re.lastIndex++;
  }
  if (!cuts.length) return [text];

  const out = [];
  let start = 0;
  cuts.forEach(([s, e]) => { out.push(text.slice(start, s)); start = e; });
  out.push(text.slice(start));
  return out;
}

// Si `text` está completamente envuelto por un único par de paréntesis balanceado,
// lo retira (repitiendo por si hay varias capas). "(A, B)" -> "A, B".
function stripWrappingParens_(text) {
  let s = String(text || '').trim();
  for (;;) {
    if (!(s.startsWith('(') && s.endsWith(')'))) break;
    let depth = 0;
    let wrapsWhole = true;
    for (let i = 0; i < s.length; i++) {
      if (s[i] === '(') depth++;
      else if (s[i] === ')') {
        depth--;
        if (depth === 0 && i !== s.length - 1) { wrapsWhole = false; break; }
      }
    }
    if (!wrapsWhole) break;
    s = s.slice(1, -1).trim();
  }
  return s;
}

function resolveCourseTitleToCanonical_(title, catalogsOrdered) {
  const norm = normalizeText_(title);
  if (!norm) return null;
  const catalogs = Array.isArray(catalogsOrdered) ? catalogsOrdered : [catalogsOrdered];
  for (let i = 0; i < catalogs.length; i++) {
    const catalog = catalogs[i];
    if (!catalog || !catalog.rows) continue;
    const candidates = catalog.rows.filter(r => normalizeText_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO)) === norm);
    if (!candidates.length) continue;
    const row = candidates[0];
    return { code: row.__CODE, canonical: row.__CANONICAL, row };
  }
  return null;
}

function getSemesterNumberForMajor_(row, major) {
  if (!row || !major) return 0;
  const candidates = [major, 'Plan Común', 'Plan Comun'];
  for (const header of candidates) {
    if (!Object.prototype.hasOwnProperty.call(row, header)) continue;
    const info = parseSemesterCell_(row[header]);
    if (info.semester) return info.semester;
  }
  return 0;
}

// Un curso es de Plan Común cuando su columna "Plan Común" en el catálogo tiene un
// semestre asignado — se dicta igual para todas las especialidades, antes de que el
// alumno elija una. Se usa para saber cuándo aplicar el ajuste de ELECCION ESPECIALIDAD
// a un prerrequisito directo de PASAN.
function isPlanComunRow_(row) {
  if (!row) return false;
  const candidates = ['Plan Común', 'Plan Comun'];
  for (const header of candidates) {
    if (!Object.prototype.hasOwnProperty.call(row, header)) continue;
    if (parseSemesterCell_(row[header]).semester) return true;
  }
  return false;
}

function parseSemesterCell_(value) {
  const s = String(value || '').trim().toLowerCase();
  if (!s) return { semester: 0 };
  const m = s.match(/(\d+)/);
  return { semester: m ? Number(m[1]) : 0 };
}

function isDirectNextSemesterGapAllowed_(targetSem, prereqSem) {
  return !!(targetSem && prereqSem && (targetSem - prereqSem === 1));
}

/******************************************************
 * ALUMNOS
 ******************************************************/
function buildStudentIndexFromCumplimiento_(rows, catalogRules) {
  const students = {};
  rows.forEach(row => {
    const rut = normalizeRut_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.RUT));
    if (!rut) return;
    const catalogPeriod = toNumber_(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CATALOGO));
    const career = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.CARRERA) || '').trim();
    const program = String(getFieldByAliases_(row, MANUAL_CONFIG.HEADER_ALIASES.PROGRAMA) || '').trim();
    const major = inferMajor_(career, program);
    if (!students[rut]) {
      students[rut] = {
        rut,
        catalogPeriod,
        planType: resolveCatalogSheetNameWithFallback_(catalogRules, major, catalogPeriod),
        career,
        program,
        major
      };
    } else {
      if (!students[rut].catalogPeriod && catalogPeriod) students[rut].catalogPeriod = catalogPeriod;
      if (!students[rut].career && career) students[rut].career = career;
      if (!students[rut].program && program) students[rut].program = program;
      if (!students[rut].major && major) students[rut].major = major;
      if (!students[rut].planType && catalogPeriod) students[rut].planType = resolveCatalogSheetNameWithFallback_(catalogRules, students[rut].major || major, catalogPeriod);
    }
  });
  return students;
}

// Convención observada en CUMPLIMIENTO MALLA: la columna CARRERA no trae directamente
// "ICI"/"IOC"/etc., sino "ING" + una letra que identifica la especialidad ya elegida
// (INGI=ICI, INGC=ICC, INGE=ICE, INGO=IOC, INGQ=ICQ, INGA=ICA), o "ING" a secas mientras
// el alumno sigue en Plan Común sin especialidad declarada todavía. Sin este mapeo, un
// alumno ya declarado ICI (CARRERA="INGI") se confundiría con uno de Plan Común, ya que
// "INGI" no contiene la subcadena "ICI".
const ING_CARRERA_SUFFIX_TO_MAJOR_ = { I: 'ICI', C: 'ICC', E: 'ICE', O: 'IOC', Q: 'ICQ', A: 'ICA' };

function inferMajor_(career, program) {
  const careerToken = normalizeText_(career || '').split(/\s+/)[0] || '';
  const m = careerToken.match(/^ING([ICEOQA])$/);
  if (m) return ING_CARRERA_SUFFIX_TO_MAJOR_[m[1]];
  if (careerToken === 'ING') return 'ING';

  const text = normalizeText_((career || '') + ' ' + (program || ''));
  const majors = ['ICC', 'ICI', 'ICE', 'IOC', 'ICA', 'ICQ'];
  for (const mj of majors) if (text.indexOf(normalizeText_(mj)) >= 0) return mj;
  if (text.indexOf('ING') >= 0) return 'ING';
  return '';
}

/******************************************************
 * HOMOLOGACIONES NO EQUIVALENTES (hoja "HOMOLOGACIONES NO EQUIVALENTES")
 *
 * Las hojas de homologación por carrera (ICI, IOC, ...) vinculan, fila a fila, el código de
 * una asignatura en cada plan de estudios. El sistema de equivalencias trata cada fila como
 * "el mismo curso" y además une filas de forma transitiva. Eso es correcto para un curso
 * que solo cambió de código, pero NO para una homologación entre asignaturas distintas: por
 * ejemplo, "Teoría de Probabilidades" homologa a "Biología de los Microorganismos", y
 * "Álgebra e Introducción al Cálculo" homologa a "Introducción al Cálculo" y a "Introducción al
 * Álgebra y Geometría" a la vez — que, por transitividad, terminarían además siendo el mismo
 * curso entre sí. Tratarlas como equivalentes mezcla tasas históricas, inscritos espejo y
 * hojas de curso de asignaturas distintas.
 *
 * Esta hoja lista esos pares: cada fila dice que ningún código de "CODIGOS A" es equivalente
 * a ningún código de "CODIGOS B" (cada celda admite varios códigos separados por "/"). El
 * vínculo directo entre ellos se elimina al construir equivalencias; la homologación en sí
 * (que un alumno del plan antiguo cumpla la exigencia nueva) la sigue resolviendo CUMPLIMIENTO
 * MALLA vía REGLA, así que no se pierde. Ojo: si dos códigos excluidos quedan unidos de todas
 * formas a través de un TERCER código, el reporte "Revisar equivalencias" lo marca como
 * conflicto para que se agregue la exclusión que falta.
 ******************************************************/
const EQUIV_EXCLUSION_CONFIG = {
  SHEET: 'HOMOLOGACIONES NO EQUIVALENTES',
  HEADER_A: 'CODIGOS A',
  HEADER_B: 'CODIGOS B',
  HEADER_DESC: 'DESCRIPCION',
  SEED: [
    ['ING1100/ING1101', 'ING1107/ING1108', 'Álgebra e Introducción al Cálculo ≠ Introducción al Cálculo / Introducción al Álgebra y Geometría'],
    ['ING2201', 'ING2206', 'Probabilidades y Estadística ≠ Estadística Aplicada'],
    ['ING1204', 'ING2106', 'Biología de los Microorganismos ≠ Teoría de Probabilidades']
  ],
  SHEET_REVISION: 'REVISION EQUIVALENCIAS'
};

// Crea la hoja (con los tres casos conocidos como semilla) si todavía no existe.
function ensureEquivalenceExclusionSheet_(ss) {
  let sh = ss.getSheetByName(EQUIV_EXCLUSION_CONFIG.SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(EQUIV_EXCLUSION_CONFIG.SHEET);
  const headers = [EQUIV_EXCLUSION_CONFIG.HEADER_A, EQUIV_EXCLUSION_CONFIG.HEADER_B, EQUIV_EXCLUSION_CONFIG.HEADER_DESC];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.getRange(2, 1, EQUIV_EXCLUSION_CONFIG.SEED.length, 3).setValues(EQUIV_EXCLUSION_CONFIG.SEED);
  sh.setFrozenRows(1);
  autoResizeAllColumns_(sh);
  return sh;
}

function configurarHomologacionesNoEquivalentesStandalone() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ensureEquivalenceExclusionSheet_(ss);
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(
    'En la hoja "' + EQUIV_EXCLUSION_CONFIG.SHEET + '" cada fila indica asignaturas que tienen homologación entre sí pero ' +
    'NO son el mismo curso: ningún código de "' + EQUIV_EXCLUSION_CONFIG.HEADER_A + '" se tratará como equivalente a ' +
    'ningún código de "' + EQUIV_EXCLUSION_CONFIG.HEADER_B + '" (varios códigos por celda separados por "/").\n\n' +
    'Después de editarla, corre "Revisar equivalencias" para confirmar que los grupos quedaron bien separados.'
  );
}

// Set de pares excluidos, cada uno como "COD1|COD2" con los códigos ordenados.
function buildEquivalenceExclusionSet_(ss) {
  ensureEquivalenceExclusionSheet_(ss);
  const rows = readSheetObjects_(ss, EQUIV_EXCLUSION_CONFIG.SHEET);
  const out = new Set();
  const extract = v => Array.from(new Set((String(v || '').toUpperCase().replace(/\s+/g, '').match(/[A-Z]{3}\d{4}/g) || [])));
  rows.forEach(row => {
    const a = extract(row[EQUIV_EXCLUSION_CONFIG.HEADER_A]);
    const b = extract(row[EQUIV_EXCLUSION_CONFIG.HEADER_B]);
    a.forEach(x => b.forEach(y => { if (x !== y) out.add([x, y].sort().join('|')); }));
  });
  return out;
}

function isExcludedEquivalencePair_(codeA, codeB, exclusions) {
  if (!exclusions || !exclusions.size) return false;
  const a = normalizeCode_(codeA);
  const b = normalizeCode_(codeB);
  if (!a || !b || a === b) return false;
  return exclusions.has([a, b].sort().join('|'));
}

// Parte la lista de códigos de UNA fila de homologación en componentes conexos, uniendo cada
// par de códigos salvo los pares excluidos. Sin exclusiones devuelve la fila completa como un
// solo componente (comportamiento de siempre). Ej.: [ING2106, ING1204] con el par excluido ->
// [[ING2106], [ING1204]]; [ING1108, ING1100, ING1101] -> [[ING1108], [ING1100, ING1101]].
function splitCodesByExclusions_(codes, exclusions) {
  const uniq = Array.from(new Set((codes || []).map(normalizeCode_).filter(Boolean)));
  if (!uniq.length) return [];
  if (!exclusions || !exclusions.size) return [uniq];
  const parent = {};
  uniq.forEach(c => { parent[c] = c; });
  const find = c => (parent[c] === c ? c : (parent[c] = find(parent[c])));
  for (let i = 0; i < uniq.length; i++) {
    for (let j = i + 1; j < uniq.length; j++) {
      if (isExcludedEquivalencePair_(uniq[i], uniq[j], exclusions)) continue;
      const ra = find(uniq[i]);
      const rb = find(uniq[j]);
      if (ra !== rb) parent[ra] = rb;
    }
  }
  const byRoot = {};
  uniq.forEach(c => {
    const r = find(c);
    (byRoot[r] || (byRoot[r] = [])).push(c);
  });
  return Object.keys(byRoot).map(k => byRoot[k]);
}

// Construcción compartida de equivalencias para todos los flujos (insumos manuales,
// planificación de secciones, reporte de revisión), aplicando HOMOLOGACIONES NO EQUIVALENTES.
function buildEquivalenceContext_(ss, sheetNames, rawRowsBySheet, historicoRows) {
  const exclusions = buildEquivalenceExclusionSet_(ss);
  const preferredSheetName = (sheetNames || [])[0];
  const preferredCodes = new Set(
    ((rawRowsBySheet || {})[preferredSheetName] || [])
      .map(r => normalizeCode_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.CODIGO)))
      .filter(Boolean)
  );
  const directEquivLookup = buildDirectEquivalenceLookup_(ss, exclusions);
  const groupsSheets = buildEquivalenceGroups_(ss, exclusions);
  const groupsHomolog = buildHomologationGroupsFromRows_((sheetNames || []).map(n => rawRowsBySheet[n]), historicoRows, exclusions);
  const groups = mergeEquivalenceGroupLists_(groupsSheets, groupsHomolog);
  const equivMap = buildEquivalenceMap_(groups, preferredCodes);
  return { exclusions, directEquivLookup, groups, equivMap };
}

// Menú "Revisar equivalencias": escribe la hoja REVISION EQUIVALENCIAS con los grupos de
// códigos que el sistema tratará como un mismo curso y que conviene revisar a mano:
//   - CONFLICTO: el grupo contiene un par declarado como no equivalente (quedaron unidos a
//     través de un tercer código; falta agregar otra exclusión).
//   - NOMBRES DISTINTOS: los códigos del grupo tienen nombres de asignatura distintos.
//   - CODIGO CON VARIOS NOMBRES: un mismo código aparece con más de un nombre en las hojas
//     de homologación (posible error de datos que encadena cursos distintos).
//   - GRUPO GRANDE: 4 o más códigos.
function revisarEquivalenciasStandalone() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const catalogRules = buildCatalogConfigRules_(ss);
  const sheetNames = getDistinctCatalogSheetNamesFromRules_(catalogRules);
  const rawRowsBySheet = readRawRowsForCatalogSheets_(ss, sheetNames);
  const historicoRows = readSheetObjects_(ss, MANUAL_CONFIG.SHEET_HISTORICO);
  const ctx = buildEquivalenceContext_(ss, sheetNames, rawRowsBySheet, historicoRows);

  const titlesByCode = readEquivSheetTitlesByCode_(ss);
  sheetNames.forEach(name => {
    (rawRowsBySheet[name] || []).forEach(r => {
      const code = normalizeCode_(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.CODIGO));
      const title = String(getFieldByAliases_(r, MANUAL_CONFIG.HEADER_ALIASES.TITULO) || '').trim();
      if (!code || !title) return;
      if (!titlesByCode[code]) titlesByCode[code] = new Set();
      titlesByCode[code].add(title);
    });
  });
  const titleKeysForCode = code => Array.from(new Set(Array.from(titlesByCode[code] || []).map(normalizeManualTitleKey_)));

  const out = [['ALERTAS', 'CANONICO', 'N CODIGOS', 'CODIGOS', 'NOMBRES']];
  ctx.groups.forEach(group => {
    const codes = group.slice().sort();
    const alerts = [];
    for (let i = 0; i < codes.length; i++) {
      for (let j = i + 1; j < codes.length; j++) {
        if (isExcludedEquivalencePair_(codes[i], codes[j], ctx.exclusions)) alerts.push('CONFLICTO ' + codes[i] + '/' + codes[j]);
      }
    }
    const allTitleKeys = new Set();
    codes.forEach(c => titleKeysForCode(c).forEach(t => allTitleKeys.add(t)));
    if (allTitleKeys.size > 1) alerts.push('NOMBRES DISTINTOS');
    const multi = codes.filter(c => titleKeysForCode(c).length > 1);
    if (multi.length) alerts.push('CODIGO CON VARIOS NOMBRES: ' + multi.join(', '));
    if (codes.length >= 4) alerts.push('GRUPO GRANDE');
    if (!alerts.length) return;
    out.push([
      alerts.join(' | '),
      ctx.equivMap[codes[0]] || codes[0],
      codes.length,
      codes.join(', '),
      codes.map(c => c + ': ' + Array.from(titlesByCode[c] || []).join(' / ')).join('\n')
    ]);
  });

  const header = out.shift();
  out.sort((a, b) => (b[0].indexOf('CONFLICTO') === 0) - (a[0].indexOf('CONFLICTO') === 0) || b[2] - a[2]);
  out.unshift(header);

  const existing = ss.getSheetByName(EQUIV_EXCLUSION_CONFIG.SHEET_REVISION);
  if (existing) ss.deleteSheet(existing);
  const sh = ss.insertSheet(EQUIV_EXCLUSION_CONFIG.SHEET_REVISION);
  sh.getRange(1, 1, out.length, header.length).setValues(out);
  sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
  sh.setFrozenRows(1);
  autoResizeAllColumns_(sh);
  ss.setActiveSheet(sh);

  const conflictos = out.filter(r => String(r[0]).indexOf('CONFLICTO') >= 0).length;
  SpreadsheetApp.getUi().alert(
    'Grupos de equivalencia: ' + ctx.groups.length + '. Para revisar: ' + (out.length - 1) +
    (conflictos ? ' (' + conflictos + ' con CONFLICTO de exclusión).' : '.') +
    '\n\nSi un grupo une asignaturas distintas, agrega el par en "' + EQUIV_EXCLUSION_CONFIG.SHEET + '" y vuelve a revisar.'
  );
}

/******************************************************
 * EQUIVALENCIAS
 ******************************************************/
// Lee las hojas de homologación por carrera (EQUIV_SHEETS: ICC, ICI, IOC, ...). Formato: fila 1
// con el plan de cada bloque ("PE 2027", "PE 2026", ...), fila 2 con encabezados, datos desde la
// fila 3; los códigos van en las columnas A, C, E, ... (la columna de al lado trae el nombre de
// la asignatura) y una celda puede traer varios códigos separados por "/". Devuelve, por cada
// fila con al menos un código, la lista de códigos distintos de esa fila.
function readEquivSheetRowCodeLists_(ss) {
  const out = [];
  for (const sheetName of MANUAL_CONFIG.EQUIV_SHEETS) {
    const sh = getSourceSheet_(ss, sheetName);
    if (!sh) continue;
    const values = sh.getDataRange().getValues();
    if (values.length < 2) continue;
    for (let r = 2; r < values.length; r++) {
      const row = values[r];
      const codes = [];
      for (let c = 0; c < row.length; c += 2) {
        const cell = String(row[c] || '').trim();
        if (!cell) continue;
        cell.split('/').map(x => normalizeCode_(x)).filter(Boolean).forEach(cd => codes.push(cd));
      }
      const uniq = Array.from(new Set(codes));
      if (uniq.length) out.push(uniq);
    }
  }
  return out;
}

// Mapa código -> Set de nombres de asignatura, según las hojas EQUIV_SHEETS (la columna a la
// derecha de cada código). Solo se usa para el reporte REVISION EQUIVALENCIAS.
function readEquivSheetTitlesByCode_(ss) {
  const out = {};
  for (const sheetName of MANUAL_CONFIG.EQUIV_SHEETS) {
    const sh = getSourceSheet_(ss, sheetName);
    if (!sh) continue;
    const values = sh.getDataRange().getValues();
    for (let r = 2; r < values.length; r++) {
      const row = values[r];
      for (let c = 0; c < row.length; c += 2) {
        const title = String(row[c + 1] || '').trim();
        if (!title) continue;
        String(row[c] || '').split('/').map(x => normalizeCode_(x)).filter(Boolean).forEach(code => {
          if (!out[code]) out[code] = new Set();
          out[code].add(title);
        });
      }
    }
  }
  return out;
}

function buildEquivalenceGroups_(ss, exclusions) {
  if (exclusions === undefined) exclusions = buildEquivalenceExclusionSet_(ss);
  const allGroups = [];
  const seenKeys = new Set();
  readEquivSheetRowCodeLists_(ss).forEach(rowCodes => {
    splitCodesByExclusions_(rowCodes, exclusions).forEach(component => {
      if (component.length < 2) return;
      const key = component.slice().sort().join('|');
      if (seenKeys.has(key)) return;
      seenKeys.add(key);
      allGroups.push(component);
    });
  });
  return mergeOverlappingGroups_(allGroups);
}

function buildHomologationGroupsFromRows_(catalogRowArrays, historicoRows, exclusions) {
  const groups = [];
  (catalogRowArrays || []).concat([historicoRows]).forEach(arr => {
    (arr || []).forEach(row => {
      const codes = extractHomologationCodesFromRow_(row);
      if (codes.length < 2) return;
      splitCodesByExclusions_(codes, exclusions).forEach(component => {
        if (component.length >= 2) groups.push(component);
      });
    });
  });
  return mergeOverlappingGroups_(groups);
}

function extractHomologationCodesFromRow_(row) {
  const codes = new Set();
  Object.keys(row).forEach(header => {
    const headerNorm = normalizeText_(header);
    const shouldUse = MANUAL_CONFIG.HOMOLOGATION_HEADER_KEYWORDS.some(k => headerNorm.includes(normalizeText_(k)));
    if (!shouldUse) return;
    const text = String(row[header] || '').trim();
    if (!text) return;
    const matches = text.toUpperCase().match(/[A-Z]{3}\d{4}/g);
    if (matches) matches.forEach(m => codes.add(m));
    else {
      const direct = normalizeCode_(text);
      if (direct) codes.add(direct);
    }
  });
  return Array.from(codes);
}

function mergeEquivalenceGroupLists_(groupsA, groupsB) {
  return mergeOverlappingGroups_([...(groupsA || []), ...(groupsB || [])]);
}

function mergeOverlappingGroups_(groups) {
  let changed = true;
  let current = groups.map(g => new Set(g));
  while (changed) {
    changed = false;
    const next = [];
    while (current.length) {
      let a = current.pop();
      let merged = false;
      for (let i = 0; i < current.length; i++) {
        const b = current[i];
        if (hasSetIntersection_(a, b)) {
          current.splice(i, 1);
          a = new Set([...a, ...b]);
          current.push(a);
          changed = true;
          merged = true;
          break;
        }
      }
      if (!merged) next.push(a);
    }
    current = next;
  }
  return current.map(s => Array.from(s));
}

function hasSetIntersection_(a, b) {
  for (const x of a) if (b.has(x)) return true;
  return false;
}

function buildEquivalenceMap_(groups, preferred2026Codes) {
  const map = {};
  groups.forEach(group => {
    const canonical = chooseCanonicalCode_(group, preferred2026Codes);
    group.forEach(code => map[code] = canonical);
  });
  return map;
}

function chooseCanonicalCode_(codes, preferred2026Codes) {
  const sorted = codes.slice().sort();
  const preferred2026 = sorted.filter(c => preferred2026Codes && preferred2026Codes.has(c));
  if (preferred2026.length) return preferred2026[0];
  return sorted[0];
}

/******************************************************
 * HELPERS GENERALES
 ******************************************************/
function readSheetObjects_(ss, sheetName) {
  const sh = getSourceSheet_(ss, sheetName);
  if (!sh) {
    const src = getSourceSpec_(ss, sheetName);
    throw new Error('No se encontró la hoja "' + sheetName + '"' +
      (src ? ' (configurada como "' + src.sheetName + '"' + (src.fileId ? ' en el archivo ' + src.fileId : ' en este archivo') + ')' : ''));
  }
  const values = sh.getDataRange().getValues();
  if (!values.length) return [];
  const headers = values[0].map(v => String(v || '').trim());
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, j) => obj[h] = row[j]);
    return obj;
  });
}

function getFieldByAliases_(row, aliases) {
  for (const alias of aliases || []) {
    if (Object.prototype.hasOwnProperty.call(row, alias)) return row[alias];
  }
  return '';
}

function normalizeCode_(value) {
  const s = String(value || '').toUpperCase().replace(/\s+/g, '');
  const m = s.match(/[A-Z]{3}\d{4}/);
  return m ? m[0] : '';
}

function normalizeRut_(rut) {
  return String(rut || '').toUpperCase().replace(/[^0-9K]/g, '');
}

function toNumber_(value) {
  if (typeof value === 'number') return value;
  const s = String(value || '').replace(/\./g, '').replace(',', '.').trim();
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}

function normalizeText_(value) {
  return removeAccents_(String(value || '').trim().toUpperCase()).replace(/\s+/g, ' ');
}

function removeAccents_(s) {
  return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '');
}

function extractCodeFromRule_(regla) {
  const raw = String(regla || '').trim().toUpperCase();
  if (!raw) return '';

  const right7 = raw.slice(-7);
  if (/^[A-Z]{3}\d{4}$/.test(right7)) return right7;

  const compact = raw.replace(/\s+/g, '');
  const compactRight7 = compact.slice(-7);
  if (/^[A-Z]{3}\d{4}$/.test(compactRight7)) return compactRight7;

  const m = compact.match(/[A-Z]{3}\d{4}$/);
  if (m) return m[0];

  const anyMatch = compact.match(/[A-Z]{3}\d{4}/g);
  return anyMatch && anyMatch.length ? anyMatch[anyMatch.length - 1] : '';
}

function hasTicket_(value) {
  const s = String(value || '').trim().toUpperCase();
  return s === '✔' || s === 'X' || s === 'SI' || s === 'SÍ' || s === '1';
}

function autoResizeAllColumns_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol > 0) sheet.autoResizeColumns(1, lastCol);
}


function buildSafeSheetName_(ss, baseName, fallbackCode) {
  const maxLen = 99;
  let name = String(baseName || '').trim() || String(fallbackCode || '').trim() || 'SIN_NOMBRE';
  name = name.replace(/[\\/?*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!name) name = 'SIN_NOMBRE';
  if (name.length > maxLen) name = name.slice(0, maxLen).trim();

  let candidate = name;
  let i = 2;
  while (ss.getSheetByName(candidate)) {
    const suffix = ' (' + i + ')';
    const cut = Math.max(1, maxLen - suffix.length);
    candidate = name.slice(0, cut).trim() + suffix;
    i++;
  }
  return candidate;
}
