/**
 * Food Tracker — Backend (Google Apps Script)
 * ------------------------------------------------------------
 * El Google Sheet es la fuente de verdad. La app web solo lee y
 * agrega datos a través de este script.
 *
 * Pestañas:
 *   Resumen   → fórmulas: totales por día, promedios, más consumidos
 *               y tu meta diaria (la app la lee de aquí)
 *   Registros → cada alimento que guardas desde la app
 *   Alimentos → tu catálogo: cada fila es un botón en la app
 *
 * Acciones (campo "action" del JSON que envía la app):
 *   today  → meta, catálogo y registros de hoy (sin código si PUBLIC_READ es true)
 *   verify → comprueba el código de acceso
 *   add    → agrega un registro (y opcionalmente el alimento al catálogo)  (pide código)
 *   delete → borra un registro por ID                                         (pide código)
 *
 * El código de acceso vive en Configuración del proyecto →
 * Propiedades del script, con el nombre ACCESS_CODE.
 */

const CONFIG = {
  SHEETS: { SUMMARY: 'Resumen', LOG: 'Registros', FOODS: 'Alimentos' },
  GOAL_RANGE_NAME: 'META_KCAL',  // celda con nombre en Resumen donde vive tu meta
  DEFAULT_GOAL: 1600,
  PUBLIC_READ: true,             // true: cualquiera con el link ve el día. false: también se pide código para verlo.
  MAX_NAME_LENGTH: 60,
  MAX_PORTION_LENGTH: 30,
  MAX_VALUE: 5000,               // tope por registro, evita errores de dedo
  MAX_QTY: 50,
  MAX_BODY_LENGTH: 4000,
  MAX_FAILED_ATTEMPTS: 10,       // intentos fallidos permitidos…
  LOCKOUT_SECONDS: 900,          // …dentro de 15 min antes de bloquear
};

const LOG_HEADERS = ['Fecha', 'Hora', 'Alimento', 'Porciones', 'Calorías', 'Proteína (g)', 'Carbohidratos (g)', 'Grasas (g)', 'ID'];
const LOG = { DATE: 0, TIME: 1, NAME: 2, QTY: 3, KCAL: 4, PROTEIN: 5, CARBS: 6, FAT: 7, ID: 8 };

const FOOD_HEADERS = ['Emoji', 'Alimento', 'Porción', 'Calorías', 'Proteína (g)', 'Carbohidratos (g)', 'Grasas (g)'];
const FOOD = { EMOJI: 0, NAME: 1, PORTION: 2, KCAL: 3, PROTEIN: 4, CARBS: 5, FAT: 6 };

// Catálogo inicial (valores aproximados por porción). Solo se usa al crear la pestaña Alimentos.
const DEFAULT_FOODS = [
  ['🥚', 'Huevo',            '1 pieza',    72,  6.3,  0.4, 4.8],
  ['🥕', 'Zanahoria',        '1 mediana',  25,  0.6,  6,   0.1],
  ['🍞', 'Pan de caja',      '1 rebanada', 70,  2.5,  13,  0.9],
  ['🥣', 'Yogurt natural',   '150 g',      92,  5.2,  7,   4.9],
  ['🍎', 'Manzana',          '1 mediana',  95,  0.5,  25,  0.3],
  ['🍌', 'Plátano',          '1 mediano',  105, 1.3,  27,  0.4],
  ['🍚', 'Arroz cocido',     '1 taza',     205, 4.3,  45,  0.4],
  ['🥢', 'Tofu firme',       '100 g',      144, 17.3, 2.8, 8.7],
  ['🫘', 'Proteína de soya', '30 g seca',  100, 15,   9,   0.5],
  ['🥛', 'Leche de soya',    '1 taza',     80,  7,    4,   4],
];


/* ============================================================
 * 1) Ejecuta setup desde el editor: elígela en el menú
 *    desplegable junto a "Depurar" y presiona ▶ Ejecutar.
 *    Crea las pestañas y te pide los permisos. Puedes volver
 *    a ejecutarla: no borra nada.
 * ============================================================ */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const archived = archiveOutdatedLog_(ss);
  getLogSheet_();
  getFoodsSheet_();
  const summaryCreated = createSummarySheet_(ss);

  if (archived) Logger.log('Tu pestaña anterior se renombró a "' + archived + '". Puedes borrarla cuando quieras.');
  Logger.log(summaryCreated
    ? 'Pestañas listas: Resumen, Registros y Alimentos.'
    : 'Pestañas listas. "Resumen" ya existía y no se modificó (bórrala y ejecuta setup si quieres recrearla).');

  const code = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
  Logger.log(code ? 'Listo: ACCESS_CODE configurado.' : 'Falta agregar ACCESS_CODE en Configuración del proyecto → Propiedades del script.');
}


/* ============================================================
 * Puntos de entrada del Web App
 * ============================================================ */

function doPost(e) {
  if (!e) {
    Logger.log('doPost solo funciona desde la app. Para preparar la hoja, elige "setup" en el menú y ejecútala.');
    return json_({ ok: false, code: 'BAD_REQUEST', error: 'Sin datos.' });
  }
  try {
    const body = parseBody_(e);
    const tz = resolveTimeZone_(body.tz);

    // Leer el día puede ser público; todo lo que escribe exige el código.
    const isPublic = body.action === 'today' && CONFIG.PUBLIC_READ;
    if (!isPublic) {
      const denied = checkAccess_(body.code);
      if (denied) return json_(denied);
    }

    switch (body.action) {
      case 'verify':
        return json_({ ok: true });

      case 'today':
        return json_(dayPayload_(tz));

      case 'add':
        addEntry_(body.entry, body.saveFood === true, tz);
        return json_(dayPayload_(tz));

      case 'delete':
        deleteEntry_(body.id);
        return json_(dayPayload_(tz));

      default:
        return json_({ ok: false, code: 'BAD_REQUEST', error: 'Acción no reconocida.' });
    }
  } catch (err) {
    return json_({ ok: false, code: 'ERROR', error: err.message || String(err) });
  }
}

/** Permite comprobar en el navegador que el Web App está activo. */
function doGet() {
  return json_({ ok: true, app: 'Food Tracker', message: 'API activa. La app envía los datos por POST.' });
}

/** Todo lo que la app necesita para pintar el día. */
function dayPayload_(tz) {
  return { ok: true, goal: getGoal_(), foods: getFoods_(), entries: getTodayEntries_(tz) };
}


/* ============================================================
 * Registros
 * ============================================================ */

/**
 * entry: { name, qty, kcal, protein, carbs, fat } con valores POR PORCIÓN.
 * En la hoja se guardan los totales (valor por porción × porciones).
 */
function addEntry_(entry, saveFood, tz) {
  if (!entry || typeof entry !== 'object') throw new Error('Faltan los datos del alimento.');

  const name = cleanText_(entry.name, CONFIG.MAX_NAME_LENGTH);
  if (!name) throw new Error('Escribe el nombre del alimento.');

  const qty = toNumber_(entry.qty, 'Porciones', CONFIG.MAX_QTY);
  if (qty <= 0) throw new Error('Porciones: usa un número mayor a 0.');

  const perPortion = {
    kcal: toNumber_(entry.kcal, 'Calorías'),
    protein: toNumber_(entry.protein, 'Proteína'),
    carbs: toNumber_(entry.carbs, 'Carbohidratos'),
    fat: toNumber_(entry.fat, 'Grasas'),
  };
  const total = {};
  Object.keys(perPortion).forEach(function (k) {
    total[k] = round1_(perPortion[k] * qty);
    if (total[k] > CONFIG.MAX_VALUE) throw new Error('Revisa las cantidades: el máximo por registro es ' + CONFIG.MAX_VALUE + '.');
  });

  const now = new Date();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // La fecha es la de tu día local, guardada como fecha (sin hora) en la zona del Sheet.
  const day = Utilities.parseDate(Utilities.formatDate(now, tz, 'yyyy-MM-dd'), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');

  const row = [
    day,
    "'" + Utilities.formatDate(now, tz, 'HH:mm'),   // el apóstrofo la guarda como texto
    asCellText_(name),
    qty,
    total.kcal, total.protein, total.carbs, total.fat,
    Utilities.getUuid(),
  ];

  withLock_(function () {
    getLogSheet_().appendRow(row);
    if (saveFood) addFoodIfNew_(name, entry.portion, perPortion);
  });
}

function deleteEntry_(id) {
  if (typeof id !== 'string' || !/^[0-9a-f-]{36}$/i.test(id)) throw new Error('ID de registro no válido.');

  withLock_(function () {
    const sheet = getLogSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const ids = sheet.getRange(2, LOG.ID + 1, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === id) {
          sheet.deleteRow(i + 2);
          return;
        }
      }
    }
    throw new Error('No se encontró el registro.');
  });
}

function getTodayEntries_(tz) {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const sheetTz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const values = sheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues();

  return values
    .filter(function (r) {
      return isDate_(r[LOG.DATE]) && Utilities.formatDate(r[LOG.DATE], sheetTz, 'yyyy-MM-dd') === today;
    })
    .map(function (r) {
      return {
        id: String(r[LOG.ID] || ''),
        time: isDate_(r[LOG.TIME]) ? Utilities.formatDate(r[LOG.TIME], sheetTz, 'HH:mm') : String(r[LOG.TIME] || ''),
        name: String(r[LOG.NAME]),
        qty: Number(r[LOG.QTY]) || 1,
        kcal: amount_(r[LOG.KCAL]),
        protein: amount_(r[LOG.PROTEIN]),
        carbs: amount_(r[LOG.CARBS]),
        fat: amount_(r[LOG.FAT]),
      };
    })
    .sort(function (a, b) { return a.time.localeCompare(b.time); });
}


/* ============================================================
 * Catálogo de alimentos y meta
 * ============================================================ */

/** Cada fila con nombre en la pestaña Alimentos es un botón en la app, en el mismo orden. */
function getFoods_() {
  const sheet = getFoodsSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, FOOD_HEADERS.length).getValues()
    .filter(function (r) { return String(r[FOOD.NAME]).trim(); })
    .map(function (r) {
      return {
        emoji: String(r[FOOD.EMOJI]).trim() || '🍽️',
        name: String(r[FOOD.NAME]).trim().slice(0, CONFIG.MAX_NAME_LENGTH),
        portion: String(r[FOOD.PORTION]).trim().slice(0, CONFIG.MAX_PORTION_LENGTH) || '1 porción',
        kcal: amount_(r[FOOD.KCAL]),
        protein: amount_(r[FOOD.PROTEIN]),
        carbs: amount_(r[FOOD.CARBS]),
        fat: amount_(r[FOOD.FAT]),
      };
    });
}

function addFoodIfNew_(name, portion, perPortion) {
  const key = name.toLowerCase();
  const exists = getFoods_().some(function (f) { return f.name.toLowerCase() === key; });
  if (exists) return;

  const portionText = cleanText_(portion, CONFIG.MAX_PORTION_LENGTH) || '1 porción';
  getFoodsSheet_().appendRow([
    '🌸', asCellText_(name), asCellText_(portionText),
    perPortion.kcal, perPortion.protein, perPortion.carbs, perPortion.fat,
  ]);
}

/** Meta diaria: se lee de la celda META_KCAL de la pestaña Resumen. */
function getGoal_() {
  try {
    const range = SpreadsheetApp.getActiveSpreadsheet().getRangeByName(CONFIG.GOAL_RANGE_NAME);
    const value = range ? Number(range.getValue()) : NaN;
    if (value > 0 && value < 20000) return value;
  } catch (err) {
    // Celda con nombre borrada o rota: se usa el valor por defecto.
  }
  return CONFIG.DEFAULT_GOAL;
}


/* ============================================================
 * Pestañas
 * ============================================================ */

function getLogSheet_() {
  const sheet = getOrCreateSheet_(CONFIG.SHEETS.LOG, LOG_HEADERS, formatLogSheet_);
  if (!isLogCurrent_(sheet)) {
    throw new Error('La pestaña "Registros" tiene un formato anterior. Ejecuta setup en Apps Script.');
  }
  return sheet;
}

function getFoodsSheet_() {
  return getOrCreateSheet_(CONFIG.SHEETS.FOODS, FOOD_HEADERS, seedFoodsSheet_);
}

function getOrCreateSheet_(name, headers, onCreate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f5f0fe');
    if (onCreate) onCreate(sheet);
  }
  return sheet;
}

function formatLogSheet_(sheet) {
  sheet.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  sheet.getRange('D2:D').setNumberFormat('0.##');
  sheet.getRange('E2:E').setNumberFormat('#,##0');
  sheet.getRange('F2:H').setNumberFormat('0.0');
  sheet.getRange('I1').setNote('La app usa este ID para borrar registros. No lo edites.');
}

function seedFoodsSheet_(sheet) {
  sheet.getRange(2, 1, DEFAULT_FOODS.length, FOOD_HEADERS.length).setValues(DEFAULT_FOODS);
  sheet.getRange('B1').setNote(
    'Cada fila es un botón en la app, en este mismo orden. Valores POR PORCIÓN.\n' +
    'Puedes editar, reordenar o borrar filas. La columna Emoji es opcional.');
}

function isLogCurrent_(sheet) {
  return sheet.getRange(1, LOG.TIME + 1).getValue() === 'Hora' &&
         sheet.getRange(1, LOG.ID + 1).getValue() === 'ID';
}

/** Si "Registros" tiene el formato de una versión anterior, la renombra para conservar esos datos. */
function archiveOutdatedLog_(ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEETS.LOG);
  if (!sheet || sheet.getLastRow() === 0 || isLogCurrent_(sheet)) return null;

  let newName = CONFIG.SHEETS.LOG + ' (anterior)';
  for (let i = 2; ss.getSheetByName(newName); i++) newName = CONFIG.SHEETS.LOG + ' (anterior ' + i + ')';
  sheet.setName(newName);
  return newName;
}

/** Crea la pestaña Resumen con fórmulas. Si ya existe, no la toca (para respetar tus cambios). */
function createSummarySheet_(ss) {
  if (ss.getSheetByName(CONFIG.SHEETS.SUMMARY)) return false;

  const s = ss.insertSheet(CONFIG.SHEETS.SUMMARY, 0);
  const log = "'" + CONFIG.SHEETS.LOG + "'!A:H";  // Fecha, Hora, Alimento, Porciones, Calorías, Proteína, Carbs, Grasas

  s.getRange('A1').setValue('Resumen').setFontSize(16).setFontWeight('bold');

  // Indicadores
  s.getRange('A3:A8').setValues([
    ['Meta diaria (kcal)'],
    ['Días con registros'],
    ['Promedio kcal (últimos 7 días)'],
    ['Promedio proteína g (últimos 7 días)'],
    ['Promedio carbohidratos g (últimos 7 días)'],
    ['Días sobre la meta'],
  ]);
  s.getRange('B3').setValue(CONFIG.DEFAULT_GOAL).setBackground('#f5f0fe').setFontWeight('bold')
    .setNote('Cambia este número y la app usará la nueva meta.');
  s.getRange('B4:B8').setFormulas([
    ['=COUNT(A12:A)'],
    ['=IFERROR(AVERAGE(ARRAY_CONSTRAIN(B12:B, 7, 1)), "—")'],
    ['=IFERROR(AVERAGE(ARRAY_CONSTRAIN(C12:C, 7, 1)), "—")'],
    ['=IFERROR(AVERAGE(ARRAY_CONSTRAIN(D12:D, 7, 1)), "—")'],
    ['=COUNTIF(G12:G, ">0")'],
  ]);
  s.getRange('A5').setNote('Promedio de los 7 días más recientes que tienen registros.');
  s.getRange('B5').setNumberFormat('#,##0');
  s.getRange('B6:B7').setNumberFormat('0.0');

  const goal = s.getRange('B3');
  const existing = ss.getNamedRanges().filter(function (n) { return n.getName() === CONFIG.GOAL_RANGE_NAME; });
  existing.forEach(function (n) { n.remove(); });
  ss.setNamedRange(CONFIG.GOAL_RANGE_NAME, goal);

  // Tabla por día (A11:F) + diferencia contra la meta (G)
  s.getRange('A10').setValue('Calorías y macros por día').setFontWeight('bold').setFontSize(12);
  s.getRange('A11').setFormula(
    '=IFERROR(QUERY(' + log + ', "select A, sum(E), sum(F), sum(G), sum(H), count(C) ' +
    'where A is not null group by A order by A desc ' +
    "label A 'Día', sum(E) 'Calorías', sum(F) 'Proteína (g)', sum(G) 'Carbohidratos (g)', " +
    "sum(H) 'Grasas (g)', count(C) 'Registros'\", 1), \"Aún no hay registros\")");
  s.getRange('G11').setValue('vs. meta (kcal)');
  s.getRange('G12').setFormula('=ARRAYFORMULA(IF(A12:A = "", "", B12:B - ' + CONFIG.GOAL_RANGE_NAME + '))');

  // Alimentos más consumidos (I11:L)
  s.getRange('I10').setValue('Alimentos más consumidos').setFontWeight('bold').setFontSize(12);
  s.getRange('I11').setFormula(
    '=IFERROR(QUERY(' + log + ', "select C, count(C), sum(D), sum(E) ' +
    "where C <> '' group by C order by count(C) desc limit 15 " +
    "label C 'Alimento', count(C) 'Veces', sum(D) 'Porciones', sum(E) 'Calorías'\", 1), \"Aún no hay registros\")");

  // Formato
  s.getRange('A11:G11').setFontWeight('bold').setBackground('#f5f0fe');
  s.getRange('I11:L11').setFontWeight('bold').setBackground('#f5f0fe');
  s.getRange('A12:A').setNumberFormat('ddd dd/mm/yyyy');
  s.getRange('B12:B').setNumberFormat('#,##0');
  s.getRange('C12:E').setNumberFormat('0.0');
  s.getRange('F12:F').setNumberFormat('0');
  s.getRange('G12:G').setNumberFormat('+#,##0;-#,##0;0');
  s.getRange('K12:K').setNumberFormat('0.##');
  s.getRange('L12:L').setNumberFormat('#,##0');

  const overGoal = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(0)
    .setBackground('#fde6f0')
    .setFontColor('#a93d72')
    .setRanges([s.getRange('G12:G')])
    .build();
  s.setConditionalFormatRules([overGoal]);

  s.setColumnWidth(1, 260);
  s.setColumnWidths(2, 6, 110);
  s.setColumnWidth(8, 30);
  s.setColumnWidth(9, 180);
  s.setColumnWidths(10, 3, 90);
  return true;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}


/* ============================================================
 * Seguridad y validación
 * ============================================================ */

function parseBody_(e) {
  const raw = e && e.postData && e.postData.contents;
  if (!raw) throw new Error('La petición llegó vacía.');
  if (raw.length > CONFIG.MAX_BODY_LENGTH) throw new Error('La petición es demasiado grande.');
  try {
    return JSON.parse(raw);
  } catch (err) {
    throw new Error('La petición no es JSON válido.');
  }
}

/** Devuelve null si el código es válido, o la respuesta de error a enviar. */
function checkAccess_(code) {
  if (isLockedOut_()) {
    return { ok: false, code: 'LOCKED', error: 'Demasiados intentos fallidos. Espera 15 minutos.' };
  }
  if (isValidCode_(code)) return null;

  const hasCode = typeof code === 'string' && code.length > 0;
  if (hasCode) registerFailedAttempt_(); // un código vacío no cuenta como intento
  return {
    ok: false,
    code: 'UNAUTHORIZED',
    error: hasCode ? 'Código de acceso incorrecto.' : 'Escribe tu código de acceso.',
  };
}

function isValidCode_(code) {
  const expected = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
  if (!expected) throw new Error('Falta configurar ACCESS_CODE en las propiedades del script.');
  return typeof code === 'string' && code.length > 0 && code === expected;
}

/* Límite global de intentos fallidos: frena a quien intente adivinar el código. */
function isLockedOut_() {
  const fails = Number(CacheService.getScriptCache().get('failed_attempts')) || 0;
  return fails >= CONFIG.MAX_FAILED_ATTEMPTS;
}

function registerFailedAttempt_() {
  const cache = CacheService.getScriptCache();
  const fails = (Number(cache.get('failed_attempts')) || 0) + 1;
  cache.put('failed_attempts', String(fails), CONFIG.LOCKOUT_SECONDS);
}

/** Texto limpio: sin caracteres de control ni espacios de más, recortado a maxLength. */
function cleanText_(value, maxLength) {
  return String(value == null ? '' : value)
    .replace(/[\u0000-\u001F\u007F]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, maxLength);
}

/** Evita que un texto como "=IMPORTXML(...)" se ejecute como fórmula en Sheets. */
function asCellText_(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function toNumber_(value, label, max) {
  const limit = max || CONFIG.MAX_VALUE;
  const n = Number(value);
  if (value === '' || value === null || value === undefined || !isFinite(n)) {
    throw new Error(label + ': escribe un número.');
  }
  if (n < 0 || n > limit) throw new Error(label + ': usa un valor entre 0 y ' + limit + '.');
  return round1_(n);
}

/** Lee un número de una celda editada a mano: si no es válido, cuenta como 0. */
function amount_(value) {
  const n = Number(value);
  return isFinite(n) && n > 0 ? round1_(n) : 0;
}

function round1_(n) {
  return Math.round(n * 10) / 10;
}

function resolveTimeZone_(tz) {
  if (typeof tz === 'string' && /^[A-Za-z]+(?:\/[A-Za-z0-9_+\-]+){0,2}$/.test(tz)) return tz;
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
}

function isDate_(v) {
  return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime());
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
