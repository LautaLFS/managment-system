/**
 * Avícola Baccaro - Backend principal (Google Apps Script)
 * --------------------------------------------------------
 * - Base de datos en Google Sheets (1 hoja = 1 tabla)
 * - UI interna (PC/web) mediante modales HtmlService
 * - CRUD de Productos/Clientes/Vehículos
 * - Registro de Ventas y Egresos
 * - Subida de imágenes a Drive
 * - Reportes internos con fórmulas (hoja oculta "Reportes")
 *
 * IMPORTANTE:
 * - Todas las lecturas/escrituras de datos se hacen desde Named Ranges con getRangeByName().
 * - Todas las funciones llamadas desde el frontend devuelven JSON: { success:boolean, message?:string, data?:any }.
 * - Manejo de errores estándar: try/catch y retornar success:false con el mensaje.
 */

/** =========================
 *  Constantes del sistema
 *  ========================= */

const FP_SHEETS = Object.freeze({
  PRODUCTOS: 'Productos',
  CLIENTES: 'Clientes',
  // Nomenclatura: ahora "Vendedores" pasa a llamarse "Repartidores"
  VENDEDORES: 'Repartidores',
  VEHICULOS: 'Vehículos',
  VENTAS: 'Ventas',
  PAGOS: 'Pagos',
  EGRESOS: 'Egresos',
  CONFIG: 'Configuración',
  REPORTES: 'Reportes',
  COMPROBANTES: 'Comprobantes',
});

const FP_NAMED_RANGES = Object.freeze({
  PRODUCTOS: 'PRODUCTOS',
  CLIENTES: 'CLIENTES',
  VENDEDORES: 'VENDEDORES',
  VEHICULOS: 'VEHICULOS',
  VENTAS: 'VENTAS',
  PAGOS: 'PAGOS',
  EGRESOS: 'EGRESOS',
  CONFIG: 'CONFIG',
  // Rangos auxiliares (no obligatorios por la especificación, pero ayudan a mantener consistencia)
  R_VENTAS_DIA_PAGO: 'R_VENTAS_DIA_PAGO',
  R_VENTAS_MES_PAGO: 'R_VENTAS_MES_PAGO',
  R_INGRESOS_PRODUCTO: 'R_INGRESOS_PRODUCTO',
  R_EGRESOS_MES: 'R_EGRESOS_MES',
  R_BALANCE: 'R_BALANCE',
});

const FP_HEADERS = Object.freeze({
  // Productos: lista de precios (3 niveles)
  PRODUCTOS: ['ID', 'Nombre', 'PrecioEspecial', 'PrecioMayorista', 'PrecioMinorista', 'Stock'],
  // Clientes: se elimina Tipo (Normal|Especial). Se mantiene descuento opcional global (0..100).
  CLIENTES: ['ID', 'Nombre', 'Descuento%'],
  // Repartidores (antes: Vendedores). Ya no se usa Email.
  VENDEDORES: ['ID', 'Nombre'],
  VEHICULOS: ['ID', 'Placa', 'Modelo', 'VendedorID'],
  // Nota: VentaID se agrega al final para mantener compatibilidad con índices existentes (FormaPago=Col8, Total=Col9).
  // Se eliminó la columna "DescuentoAplicado" (ya no se persiste).
  VENTAS: ['Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'VehículoID', 'ClienteID', 'ProductoID', 'Cantidad', 'PrecioUnitario', 'FormaPago', 'Total', 'VentaID', 'ListaPrecio'],
  // Pagos de una venta (permite pago mixto).
  // FormaPago y Monto son los campos clave para agregaciones.
  PAGOS: ['Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'VentaID', 'ClienteID', 'VehículoID', 'FormaPago', 'Monto', 'ComprobanteURL'],
  EGRESOS: ['Fecha', 'Categoría', 'Descripción', 'Monto'],
  CONFIG: ['Clave', 'Valor'],
  COMPROBANTES: ['FechaHora', 'Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'VehículoID', 'ClienteID', 'ProductoID', 'FormaPago', 'Total', 'ComprobanteURL', 'Email'],
});

// Tamaños predefinidos para los named ranges (evita ranges "A:A" gigantes).
const FP_TABLE_SIZES = Object.freeze({
  PRODUCTOS_ROWS: 3000,
  CLIENTES_ROWS: 3000,
  VENDEDORES_ROWS: 2000,
  VEHICULOS_ROWS: 2000,
  VENTAS_ROWS: 20000,
  PAGOS_ROWS: 20000,
  EGRESOS_ROWS: 10000,
  CONFIG_ROWS: 200,
});

const FP_DEFAULT_CONFIG = Object.freeze({
  ADMIN_EMAIL: '',
  WEBAPP_URL: '',
  PAYMENT_METHODS: JSON.stringify(['Efectivo', 'Mercado Pago', 'Cheque']),
  MOBILE_ALLOWED_EMAILS: '',
});

// Lista de precios soportada (valor canónico para frontend/backend)
const FP_PRICE_TIERS = Object.freeze(['minorista', 'mayorista', 'especial']);

function fpNormalizePriceTier_(raw) {
  const s = String(raw ?? '').trim().toLowerCase();
  if (!s) return 'minorista';
  if (s === 'minorista') return 'minorista';
  if (s === 'mayorista') return 'mayorista';
  if (s === 'especial') return 'especial';
  // tolerancias
  if (s === 'normal') return 'minorista';
  return 'minorista';
}

function fpHeaderIndex_(headers, headerName) {
  const target = fpTrim_(headerName);
  for (let i = 0; i < headers.length; i++) {
    if (fpTrim_(headers[i]) === target) return i;
  }
  return -1;
}

function fpGetByHeader_(table, row, headerName, fallbackIdx) {
  const idx = fpHeaderIndex_(table.headers || [], headerName);
  if (idx >= 0) return row[idx];
  if (typeof fallbackIdx === 'number' && fallbackIdx >= 0) return row[fallbackIdx];
  return '';
}

/** =========================
 *  Utilidades base
 *  ========================= */

function fpSs_() {
  // En modales dentro de Sheets, getActiveSpreadsheet() funciona perfecto.
  // En Web‑Apps (doGet), a veces devuelve null aunque el proyecto sea bound.
  // Por eso guardamos el SpreadsheetId en Script Properties al ejecutar fpInit()
  // y hacemos fallback a openById para que móvil/dashboard siempre lean la misma base.
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('FP_SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('No se pudo obtener el Spreadsheet activo. Ejecutá fpInit() desde la hoja para registrar el SpreadsheetId.');
}

function fpTz_() {
  return Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
}

/**
 * include() permite incrustar HTML parcial desde otros archivos.
 * Uso en HTML: <?!= include('Styles'); ?>
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function fpOk_(message, data) {
  return { success: true, message: message || 'OK', data: data };
}

function fpFail_(message, data) {
  return { success: false, message: message || 'Error', data: data };
}

function fpToNumber_(v, fallback) {
  const n = Number(v);
  return Number.isFinite(n) ? n : (fallback ?? 0);
}

function fpTrim_(v) {
  return String(v ?? '').trim();
}

function fpNowDay_() {
  return Utilities.formatDate(new Date(), fpTz_(), 'dd/MM/yyyy');
}

function fpNowTime_() {
  return Utilities.formatDate(new Date(), fpTz_(), 'HH:mm:ss');
}

function fpMonthKey_(dateObj) {
  return Utilities.formatDate(dateObj, fpTz_(), 'MM/yyyy');
}

function fpGenId_(prefix) {
  const p = prefix ? (prefix + '_') : '';
  return p + Utilities.getUuid();
}

/** =========================
 *  Configuración persistente
 *  ========================= */

/**
 * Lee un valor desde la hoja Configuración (named range CONFIG).
 * - Si el valor luce como JSON (empieza con [ o {) intenta parsearlo.
 */
function getConfig(key) {
  try {
    const ss = fpSs_();
    const range = ss.getRangeByName(FP_NAMED_RANGES.CONFIG);
    if (!range) throw new Error('No existe el named range CONFIG. Ejecutá fpInit().');

    const values = range.getValues();
    const k = fpTrim_(key);
    for (let i = 1; i < values.length; i++) {
      const rowKey = fpTrim_(values[i][0]);
      if (!rowKey) continue;
      if (rowKey === k) {
        const raw = fpTrim_(values[i][1]);
        if (!raw) return '';
        if (raw.startsWith('[') || raw.startsWith('{')) {
          try { return JSON.parse(raw); } catch (e) { return raw; }
        }
        return raw;
      }
    }
    return '';
  } catch (e) {
    // getConfig debe ser segura incluso si config aún no existe.
    return '';
  }
}

/**
 * Escribe/actualiza un valor en Configuración (named range CONFIG).
 * - Si value es un objeto/array, se guarda como JSON.
 */
function setConfig(key, value) {
  try {
    const ss = fpSs_();
    const range = ss.getRangeByName(FP_NAMED_RANGES.CONFIG);
    if (!range) throw new Error('No existe el named range CONFIG. Ejecutá fpInit().');

    const values = range.getValues();
    const k = fpTrim_(key);
    const v = (value !== null && typeof value === 'object') ? JSON.stringify(value) : String(value ?? '');

    // Buscar fila existente
    for (let i = 1; i < values.length; i++) {
      const rowKey = fpTrim_(values[i][0]);
      if (!rowKey) continue;
      if (rowKey === k) {
        range.getCell(i + 1, 2).setValue(v);
        return fpOk_('Configuración actualizada');
      }
    }

    // Insertar en la primera fila vacía
    for (let i = 1; i < values.length; i++) {
      const rowKey = fpTrim_(values[i][0]);
      if (!rowKey) {
        range.getCell(i + 1, 1).setValue(k);
        range.getCell(i + 1, 2).setValue(v);
        return fpOk_('Configuración creada');
      }
    }

    return fpFail_('CONFIG sin espacio. Aumentá FP_TABLE_SIZES.CONFIG_ROWS y re-ejecutá fpInit().');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function fpGetUserEmail_() {
  try {
    const a = Session.getActiveUser && Session.getActiveUser();
    const e1 = a && a.getEmail ? fpTrim_(a.getEmail()) : '';
    if (e1) return fpNormalizeEmail_(e1);
  } catch (e) {}
  try {
    const e = Session.getEffectiveUser && Session.getEffectiveUser();
    const e2 = e && e.getEmail ? fpTrim_(e.getEmail()) : '';
    if (e2) return fpNormalizeEmail_(e2);
  } catch (e) {}
  return '';
}

function fpNormalizeEmail_(value) {
  // Limpia comillas, <> y caracteres invisibles; extrae email si está embebido.
  const s0 = String(value ?? '')
    .replace(/[\u200B-\u200D\uFEFF]/g, '') // zero-width
    .replace(/\u00A0/g, ' ');             // NBSP
  const s = fpTrim_(s0).toLowerCase().replace(/^["'<\[]+|[">'\]]+$/g, '');
  const m = /[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/i.exec(s);
  return m ? m[0].toLowerCase() : s;
}

function fpGetPaymentMethods_() {
  const pm = getConfig('PAYMENT_METHODS');
  if (Array.isArray(pm)) return pm;
  if (typeof pm === 'string' && pm) {
    // Permite "Efectivo,Mercado Pago"
    return pm.split(',').map(s => fpTrim_(s)).filter(Boolean);
  }
  return ['Efectivo', 'Mercado Pago', 'Cheque'];
}

/**
 * Migra PAYMENT_METHODS sin pisar la lista del cliente:
 * - Si es JSON (array), agrega el método faltante y guarda JSON.
 * - Si es string separado por coma, agrega y preserva el formato string.
 * - Si no existe, setea defaults (JSON) y luego asegura el método.
 */
function fpEnsurePaymentMethod_(methodName) {
  const name = fpTrim_(methodName);
  if (!name) return;

  const cur = getConfig('PAYMENT_METHODS');
  let methods = [];
  let preserveCommaString = false;

  if (Array.isArray(cur)) {
    methods = cur.slice();
  } else if (typeof cur === 'string' && cur) {
    preserveCommaString = true;
    methods = cur.split(',').map(s => fpTrim_(s)).filter(Boolean);
  } else {
    // Sin config: usamos defaults (ya incluyen Cheque) y guardamos como JSON
    methods = fpGetPaymentMethods_();
  }

  const exists = methods.some(m => fpTrim_(m).toLowerCase() === name.toLowerCase());
  if (exists) return;

  methods.push(name);
  if (preserveCommaString) {
    setConfig('PAYMENT_METHODS', methods.join(','));
  } else {
    setConfig('PAYMENT_METHODS', methods);
  }
}

/** =========================
 *  Inicialización y menú
 *  ========================= */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Avícola Baccaro')
    .addItem('Inicializar / Reparar (fpInit)', 'fpInit')
    .addSeparator()
    .addItem('Registrar Venta', 'openVentaForm')
    .addItem('Registrar Egreso', 'openEgresoForm')
    .addItem('Ver ventas', 'openVentasModal')
    .addItem('Ver egresos', 'openEgresosModal')
    .addItem('Link de ventas', 'openMobileLinkModal')
    .addSeparator()
    .addItem('Productos', 'openProductosModal')
    .addItem('Clientes', 'openClientesModal')
    .addItem('Repartidores', 'openVendedoresModal')
    .addItem('Vehículos', 'openVehiculosModal')
    .addSeparator()
    .addItem('Reportes', 'openReportesModal')
    .addToUi();
}

/**
 * fpInit():
 * - Crea/actualiza hojas con encabezados
 * - Define named ranges obligatorios
 * - Inserta valores por defecto en Configuración
 * - Migra Ventas antiguas si existe columna "Fecha" (única) a "Día" + "Hora"
 * - Refresca reportes internos
 */
function fpInit() {
  try {
    const ss = fpSs_();
    // Persistimos el SpreadsheetId para que la Web‑App pueda abrirlo incluso si no hay "active spreadsheet".
    PropertiesService.getScriptProperties().setProperty('FP_SPREADSHEET_ID', ss.getId());

    // 1) Crear/asegurar hojas
    // Nota: Productos/Clientes pueden requerir migraciones (schema). Por eso:
    // - Aseguramos existencia
    // - Migramos si corresponde
    // - Luego aseguramos encabezados canónicos
    const shProductos = fpEnsureSheetExists_(ss, FP_SHEETS.PRODUCTOS);
    fpEnsureProductosSchema_(ss, shProductos);
    fpEnsureSheet_(ss, FP_SHEETS.PRODUCTOS, FP_HEADERS.PRODUCTOS);

    const shClientes = fpEnsureSheetExists_(ss, FP_SHEETS.CLIENTES);
    fpEnsureClientesSchema_(ss, shClientes);
    fpEnsureSheet_(ss, FP_SHEETS.CLIENTES, FP_HEADERS.CLIENTES);
    // Repartidores (antes: Vendedores) - migración schema + rename de hoja
    fpEnsureRepartidoresSchema_(ss);
    const shVendedores = ss.getSheetByName(FP_SHEETS.VENDEDORES);
    const shVehiculos = fpEnsureSheet_(ss, FP_SHEETS.VEHICULOS, FP_HEADERS.VEHICULOS);
    fpMigrateVehiculosToV2_(shVehiculos);
    const shVentas = fpEnsureSheet_(ss, FP_SHEETS.VENTAS, FP_HEADERS.VENTAS);
    const shPagos = fpEnsureSheet_(ss, FP_SHEETS.PAGOS, FP_HEADERS.PAGOS);
    const shEgresos = fpEnsureSheet_(ss, FP_SHEETS.EGRESOS, FP_HEADERS.EGRESOS);
    const shConfig = fpEnsureSheet_(ss, FP_SHEETS.CONFIG, FP_HEADERS.CONFIG);
    // Hoja auxiliar para comprobantes (no requiere named range)
    fpEnsureSheet_(ss, FP_SHEETS.COMPROBANTES, FP_HEADERS.COMPROBANTES);

    // 1.1) Colores pastel de pestañas (UX)
    try { fpColorTabs_(); } catch (e) {}

    // 2) Definir named ranges (tablas)
    fpSetNamedRange_(ss, FP_NAMED_RANGES.PRODUCTOS, ss.getSheetByName(FP_SHEETS.PRODUCTOS), FP_TABLE_SIZES.PRODUCTOS_ROWS, FP_HEADERS.PRODUCTOS.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.CLIENTES, ss.getSheetByName(FP_SHEETS.CLIENTES), FP_TABLE_SIZES.CLIENTES_ROWS, FP_HEADERS.CLIENTES.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.VENDEDORES, shVendedores, FP_TABLE_SIZES.VENDEDORES_ROWS, FP_HEADERS.VENDEDORES.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.VEHICULOS, shVehiculos, FP_TABLE_SIZES.VEHICULOS_ROWS, FP_HEADERS.VEHICULOS.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.VENTAS, shVentas, FP_TABLE_SIZES.VENTAS_ROWS, FP_HEADERS.VENTAS.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.PAGOS, shPagos, FP_TABLE_SIZES.PAGOS_ROWS, FP_HEADERS.PAGOS.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.EGRESOS, shEgresos, FP_TABLE_SIZES.EGRESOS_ROWS, FP_HEADERS.EGRESOS.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.CONFIG, shConfig, FP_TABLE_SIZES.CONFIG_ROWS, FP_HEADERS.CONFIG.length);

    // 3) Defaults de Config
    fpEnsureDefaultConfig_();

    // 4) Migración de Ventas antiguas (Fecha -> Día+Hora)
    fpMigrateVentasFechaToDiaHora_();
    // 4.1) Migración: eliminar columna legacy "DescuentoAplicado" en Ventas
    fpMigrateVentasRemoveDescuentoAplicado_();

    // 5) Validaciones mínimas (FormaPago)
    fpValidatePaymentMethods_();

    // 5.1) Normalización: si existen filas creadas manualmente sin ID, generamos IDs automáticamente
    fpEnsureMasterIds_();

    // 5.2) Auto-expansión de named ranges si hay datos por debajo del tamaño actual
    // (evita que la Web‑App vea "listas vacías" cuando el usuario pegó datos más abajo)
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.PRODUCTOS, FP_HEADERS.PRODUCTOS.length, FP_TABLE_SIZES.PRODUCTOS_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.CLIENTES, FP_HEADERS.CLIENTES.length, FP_TABLE_SIZES.CLIENTES_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.VENDEDORES, FP_HEADERS.VENDEDORES.length, FP_TABLE_SIZES.VENDEDORES_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.VEHICULOS, FP_HEADERS.VEHICULOS.length, FP_TABLE_SIZES.VEHICULOS_ROWS);

    // 6) Reportes internos
    refreshReportes();

    // Intentar refrescar menú en caliente (solo funciona si se ejecuta desde una Spreadsheet)
    try { SpreadsheetApp.flush(); } catch (e) {}
    try { onOpen(); } catch (e) {}

    return fpOk_('Inicialización completa. Menú listo y reportes actualizados.');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Pinta las pestañas (tabs) de las hojas con una paleta pastel.
 * Nota: Google Sheets permite setear color de pestaña, no el color del texto del nombre.
 */
function fpColorTabs_() {
  const ss = fpSs_();
  const setIfExists_ = (sheetName, hex) => {
    try {
      const sh = ss.getSheetByName(sheetName);
      if (sh) sh.setTabColor(hex);
    } catch (e) {}
  };

  // Paleta pastel (hex)
  setIfExists_(FP_SHEETS.PRODUCTOS, '#DBEAFE');     // azul
  setIfExists_(FP_SHEETS.CLIENTES, '#DCFCE7');      // verde
  setIfExists_(FP_SHEETS.VENDEDORES, '#EDE9FE');    // violeta
  setIfExists_(FP_SHEETS.VEHICULOS, '#CCFBF1');     // teal
  setIfExists_(FP_SHEETS.VENTAS, '#D1FAE5');        // mint
  setIfExists_(FP_SHEETS.PAGOS, '#FEF9C3');         // amarillo
  setIfExists_(FP_SHEETS.COMPROBANTES, '#FCE7F3');  // rosa
  setIfExists_(FP_SHEETS.EGRESOS, '#FFE4E6');       // rojo suave
  setIfExists_(FP_SHEETS.CONFIG, '#F1F5F9');        // gris
  setIfExists_(FP_SHEETS.REPORTES, '#E0E7FF');      // índigo
}

/**
 * (Opcional) Ejecutable manual para re-pintar pestañas.
 */
function fpColorTabs() {
  try {
    fpColorTabs_();
    return fpOk_('Pestañas coloreadas');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Crea una hoja de prueba y la pinta para verificar que setTabColor() funciona.
 * (La hoja queda creada para que puedas ver el color; es idempotente.)
 */
function fpTestTabColor() {
  try {
    const ss = fpSs_();
    const name = 'FP_TEST_COLOR';
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);

    // Pastel visible (no demasiado claro)
    sh.setTabColor('#FCA5A5'); // rojo pastel
    sh.getRange(1, 1).setValue('Si ves la pestaña en rojo pastel, setTabColor() funciona.');
    SpreadsheetApp.flush();
    return fpOk_('Hoja de prueba creada/pintada: FP_TEST_COLOR');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Asegura que el named range cubra todas las filas con datos de la hoja.
 * Sólo usa el named range para obtener la hoja (cumple el requisito de acceso por named ranges).
 */
function fpEnsureNamedRangeCapacity_(rangeName, cols, minRows) {
  const ss = fpSs_();
  const r = ss.getRangeByName(rangeName);
  if (!r) return;
  const sh = r.getSheet();
  const lastRow = Math.max(sh.getLastRow(), 1);
  const currentRows = r.getNumRows();
  const desiredRows = Math.max(currentRows, minRows || 0, lastRow + 50); // buffer
  if (desiredRows <= currentRows) return;
  try { ss.removeNamedRange(rangeName); } catch (e) {}
  ss.setNamedRange(rangeName, sh.getRange(1, 1, desiredRows, cols));
}

/**
 * Genera IDs para filas existentes creadas manualmente (sin ID).
 * - Productos: si hay Nombre y falta ID -> crea PROD_...
 * - Clientes: si hay Nombre y falta ID -> crea CLI_...
 * - Vehículos: si hay Placa y falta ID -> crea VEH_...
 *
 * Esto evita que la app móvil quede con combos vacíos cuando el usuario cargó datos “a mano”.
 */
function fpEnsureMasterIds_() {
  const ss = fpSs_();
  const fixes = [];

  const ensure = (rangeName, prefix, requiredColIdx) => {
    const t = fpGetTable_(rangeName);
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      const required = fpTrim_(t.values[i][requiredColIdx]);
      if (!id && required) {
        const newId = fpGenId_(prefix);
        t.range.getCell(i + 1, 1).setValue(newId);
        fixes.push({ table: rangeName, row: i + 1, id: newId });
      }
    }
  };

  // Productos: requiredColIdx=1 (Nombre)
  ensure(FP_NAMED_RANGES.PRODUCTOS, 'PROD', 1);
  // Clientes: requiredColIdx=1 (Nombre)
  ensure(FP_NAMED_RANGES.CLIENTES, 'CLI', 1);
  // Vendedores: requiredColIdx=1 (Nombre)
  ensure(FP_NAMED_RANGES.VENDEDORES, 'VEN', 1);
  // Vehículos: requiredColIdx=1 (Placa)
  ensure(FP_NAMED_RANGES.VEHICULOS, 'VEH', 1);

  if (fixes.length) SpreadsheetApp.flush();
  return fixes;
}

function fpEnsureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);

  // Encabezados en fila 1 (si no coinciden, se re-escriben)
  const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  let needs = false;
  for (let i = 0; i < headers.length; i++) {
    if (fpTrim_(current[i]) !== headers[i]) { needs = true; break; }
  }
  if (needs) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }

  return sh;
}

function fpEnsureSheetExists_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function fpRenameSheetIfNeeded_(ss, oldName, newName) {
  try {
    if (!ss) return;
    const oldSh = ss.getSheetByName(oldName);
    const newSh = ss.getSheetByName(newName);
    if (oldSh && !newSh) oldSh.setName(newName);
  } catch (e) {}
}

function fpMigrateRepartidoresToNoEmail_(sh) {
  try {
    if (!sh) return;
    // Si existía la columna Email, la eliminamos
    fpRemoveColumnByHeader_(sh, 'Email', 20);
    // Asegurar encabezados canónicos (ID, Nombre)
    sh.getRange(1, 1, 1, FP_HEADERS.VENDEDORES.length).setValues([FP_HEADERS.VENDEDORES]);
    sh.setFrozenRows(1);
  } catch (e) {}
}

function fpEnsureRepartidoresSchema_(ss) {
  try {
    // Rename legacy sheet
    fpRenameSheetIfNeeded_(ss, 'Vendedores', FP_SHEETS.VENDEDORES);
    const sh = fpEnsureSheetExists_(ss, FP_SHEETS.VENDEDORES);
    fpMigrateRepartidoresToNoEmail_(sh);
    // Asegurar named range con ancho nuevo
    try { fpSetNamedRange_(ss, FP_NAMED_RANGES.VENDEDORES, sh, FP_TABLE_SIZES.VENDEDORES_ROWS, FP_HEADERS.VENDEDORES.length); } catch (e) {}
  } catch (e) {}
}

function fpRemoveColumnByHeader_(sh, headerName, scanCols) {
  try {
    if (!sh) return false;
    const n = Math.max(1, fpToNumber_(scanCols, 20));
    const hdr = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), n)).getValues()[0].map(fpTrim_);
    const idx = hdr.findIndex(h => h === fpTrim_(headerName));
    if (idx >= 0) {
      sh.deleteColumn(idx + 1);
      return true;
    }
  } catch (e) {}
  return false;
}

// Migración suave: PRODUCTOS antes incluía la columna "ImagenURL". Si existe, la eliminamos.
function fpRemoveProductosImagenCol_(shProductos) {
  void fpRemoveColumnByHeader_(shProductos, 'ImagenURL', 20);
}

function fpMigrateProductosToPriceList_(shProductos) {
  try {
    if (!shProductos) return;
    const hdr = shProductos.getRange(1, 1, 1, Math.max(1, shProductos.getLastColumn())).getValues()[0].map(fpTrim_);
    const hasNew = hdr.includes('PrecioMinorista') || hdr.includes('PrecioMayorista') || hdr.includes('PrecioEspecial');
    const isOld = hdr.includes('PrecioUnitario') && !hasNew;
    if (!isOld) return;

    const lastRow = shProductos.getLastRow();
    // Reescribir encabezados A:F (nuevo schema)
    shProductos.getRange(1, 1, 1, FP_HEADERS.PRODUCTOS.length).setValues([FP_HEADERS.PRODUCTOS]);
    shProductos.setFrozenRows(1);
    if (lastRow < 2) return;

    // Leer A:D (viejo schema: [ID, Nombre, PrecioUnitario, Stock])
    const oldData = shProductos.getRange(2, 1, lastRow - 1, 4).getValues();
    const newData = oldData.map(r => {
      const id = fpTrim_(r[0]);
      const nombre = r[1];
      const precio = fpToNumber_(r[2], 0);
      const stock = fpToNumber_(r[3], 0);
      // Para no romper comportamiento existente: copiamos el precio viejo a las 3 listas.
      return [id, nombre, precio, precio, precio, stock];
    });
    shProductos.getRange(2, 1, newData.length, FP_HEADERS.PRODUCTOS.length).setValues(newData);
  } catch (e) {
    // No bloquea fpInit
  }
}

function fpMigrateClientesToNoTipo_(shClientes) {
  try {
    if (!shClientes) return;
    const hdr = shClientes.getRange(1, 1, 1, Math.max(1, shClientes.getLastColumn())).getValues()[0].map(fpTrim_);
    const isOld = hdr.includes('Tipo (Normal|Especial)') || hdr.includes('Tipo');
    const hasNew = hdr.includes('Descuento%') && hdr.length === FP_HEADERS.CLIENTES.length;
    if (!isOld || hasNew) return;

    const lastRow = shClientes.getLastRow();
    // Reescribir encabezados A:C (nuevo schema)
    shClientes.getRange(1, 1, 1, FP_HEADERS.CLIENTES.length).setValues([FP_HEADERS.CLIENTES]);
    shClientes.setFrozenRows(1);
    if (lastRow < 2) return;

    // Leer A:D (viejo schema: [ID, Nombre, Tipo, Descuento%])
    const oldData = shClientes.getRange(2, 1, lastRow - 1, 4).getValues();
    const newData = oldData.map(r => {
      const id = fpTrim_(r[0]);
      const nombre = r[1];
      const tipo = String(r[2] ?? '').trim().toLowerCase();
      const descRaw = fpToNumber_(r[3], 0);
      const desc = (tipo === 'especial') ? descRaw : 0;
      return [id, nombre, desc];
    });
    shClientes.getRange(2, 1, newData.length, FP_HEADERS.CLIENTES.length).setValues(newData);
  } catch (e) {
    // No bloquea fpInit
  }
}

function fpEnsureProductosSchema_(ss, shProductos) {
  try {
    fpRemoveProductosImagenCol_(shProductos);
    fpMigrateProductosToPriceList_(shProductos);
    // Asegurar named range con el ancho nuevo
    try { fpSetNamedRange_(ss, FP_NAMED_RANGES.PRODUCTOS, shProductos, FP_TABLE_SIZES.PRODUCTOS_ROWS, FP_HEADERS.PRODUCTOS.length); } catch (e) {}
  } catch (e) {}
}

function fpEnsureClientesSchema_(ss, shClientes) {
  try {
    fpMigrateClientesToNoTipo_(shClientes);
    try { fpSetNamedRange_(ss, FP_NAMED_RANGES.CLIENTES, shClientes, FP_TABLE_SIZES.CLIENTES_ROWS, FP_HEADERS.CLIENTES.length); } catch (e) {}
  } catch (e) {}
}

// Migración idempotente: Vehículos schema canónico
// A:D = [ID, Placa, Modelo, VendedorID]
// - Si existía Conductor (legacy), lo preserva fuera del named range.
function fpMigrateVehiculosToV2_(shVehiculos) {
  try {
    if (!shVehiculos) return;
    const lastRow = Math.max(shVehiculos.getLastRow(), 1);
    const lastCol = Math.max(shVehiculos.getLastColumn(), 4);
    if (lastCol < 4) shVehiculos.insertColumnsAfter(lastCol, 4 - lastCol);

    // Leer headers actuales (hasta 12 cols para detectar legacy)
    const hdr = shVehiculos.getRange(1, 1, 1, Math.max(lastCol, 12)).getValues()[0].map(fpTrim_);
    const findCol = (name) => {
      const idx = hdr.findIndex(h => h === name);
      return idx >= 0 ? (idx + 1) : -1; // 1-based
    };

    const cId = findCol('ID') > 0 ? findCol('ID') : 1;
    const cPlaca = findCol('Placa') > 0 ? findCol('Placa') : 2;
    const cModelo = findCol('Modelo');
    const cVendedor = findCol('VendedorID');
    const cConductor = findCol('Conductor');
    const cConductorLegacy = findCol('Conductor (legacy)');

    // Capturar datos existentes para reconstruir A:D
    const data = (lastRow > 1)
      ? shVehiculos.getRange(2, 1, lastRow - 1, Math.max(lastCol, 12)).getValues()
      : [];

    // Elegir fuente de VendedorID si no existe: si hay col con valores VEN...
    const inferVendedorFromCol = (row, colIdx) => {
      if (colIdx <= 0) return '';
      const v = fpTrim_(row[colIdx - 1]);
      return /^VEN/i.test(v) ? v : '';
    };

    const rowsOut = data.map(r => {
      const id = fpTrim_(r[cId - 1]);
      const placa = fpTrim_(r[cPlaca - 1]);
      const modelo = (cModelo > 0) ? fpTrim_(r[cModelo - 1]) : '';
      let vendedorId = (cVendedor > 0) ? fpTrim_(r[cVendedor - 1]) : '';
      if (!vendedorId) vendedorId = inferVendedorFromCol(r, cConductor);
      if (!vendedorId) vendedorId = inferVendedorFromCol(r, cConductorLegacy);
      return [id, placa, modelo, vendedorId];
    });

    // Escribir headers canónicos A:D
    shVehiculos.getRange(1, 1, 1, 4).setValues([FP_HEADERS.VEHICULOS]);
    if (lastRow > 1) shVehiculos.getRange(2, 1, rowsOut.length, 4).setValues(rowsOut);

    // Preservar Conductor legacy si existía y tenía datos: mover a la primera columna libre después de D
    const legacyCol = (cConductorLegacy > 0) ? cConductorLegacy : cConductor;
    if (legacyCol > 0 && lastRow > 1) {
      const legacyVals = data.map(r => [fpTrim_(r[legacyCol - 1])]).filter(v => !!fpTrim_(v[0]));
      const hadLegacyData = legacyVals.length > 0;
      if (hadLegacyData) {
        const targetCol = Math.max(5, shVehiculos.getLastColumn() + 1);
        if (targetCol > shVehiculos.getLastColumn()) shVehiculos.insertColumnAfter(shVehiculos.getLastColumn());
        shVehiculos.getRange(1, targetCol).setValue('Conductor (legacy)');
        // Volver a leer data fuente para escribir todos los valores (incluye vacíos, mantiene filas alineadas)
        const legacyAll = data.map(r => [fpTrim_(r[legacyCol - 1])]);
        shVehiculos.getRange(2, targetCol, legacyAll.length, 1).setValues(legacyAll);
      }
    }
  } catch (e) {
    // No bloquea fpInit
  }
}

function fpSetNamedRange_(ss, rangeName, sheet, rows, cols) {
  // Borramos si existe para evitar conflictos con cambios de tamaño
  try {
    const existing = ss.getRangeByName(rangeName);
    if (existing) ss.removeNamedRange(rangeName);
  } catch (e) { /* ignore */ }

  const range = sheet.getRange(1, 1, rows, cols);
  ss.setNamedRange(rangeName, range);
}

function fpEnsureDefaultConfig_() {
  // Inserta claves faltantes (no pisa valores existentes)
  Object.keys(FP_DEFAULT_CONFIG).forEach(k => {
    const cur = getConfig(k);
    if (cur === '' || cur === null || typeof cur === 'undefined') {
      setConfig(k, FP_DEFAULT_CONFIG[k]);
    }
  });

  // Migración suave: sumar nuevos métodos por defecto sin borrar los existentes
  fpEnsurePaymentMethod_('Cheque');
}

function fpValidatePaymentMethods_() {
  const methods = fpGetPaymentMethods_();
  if (!Array.isArray(methods) || methods.length === 0) {
    throw new Error('PAYMENT_METHODS inválido. Debe ser un array JSON o un string con métodos separados por coma.');
  }
}

/**
 * Migración: si en Ventas existe encabezado "Fecha" (col A) y no existe "Día (dd/MM/yyyy)".
 * Se convierte:
 * - Col A pasa a ser "Día (dd/MM/yyyy)"
 * - Se inserta Col B "Hora (HH:mm:ss)"
 * - Si Fecha era Date, se separa day/time. Si era texto, se intenta separar por espacio.
 */
function fpMigrateVentasFechaToDiaHora_() {
  const ss = fpSs_();
  const ventasRange = ss.getRangeByName(FP_NAMED_RANGES.VENTAS);
  if (!ventasRange) return;

  const sh = ventasRange.getSheet();
  const headerRow = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(fpTrim_);
  const hasDia = headerRow.some(h => h.startsWith('Día'));
  const hasHora = headerRow.some(h => h.startsWith('Hora'));
  const isOld = (headerRow[0] === 'Fecha') && (!hasDia);
  if (!isOld) return;

  // Insertar columna Hora en B
  sh.insertColumnAfter(1);

  // Reescribir encabezados a la nueva estructura completa
  sh.getRange(1, 1, 1, FP_HEADERS.VENTAS.length).setValues([FP_HEADERS.VENTAS]);
  sh.setFrozenRows(1);

  // Leer filas existentes desde A2 en adelante, con la estructura vieja aproximada:
  // Antes: [Fecha, VehículoID, ClienteID, ProductoID, Cantidad, PrecioUnitario, DescuentoAplicado, FormaPago, Total] (posible)
  // Después: [Día, Hora, VehículoID, ClienteID, ProductoID, Cantidad, PrecioUnitario, FormaPago, Total, VentaID, ListaPrecio]
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  // Leemos 9 columnas viejas (A:I) y las reubicamos. VentaID queda vacío, ListaPrecio default a "minorista".
  const oldData = sh.getRange(2, 1, lastRow - 1, 9).getValues();
  const newData = oldData.map(r => {
    const fecha = r[0];
    let dia = '';
    let hora = '';
    if (fecha instanceof Date) {
      dia = Utilities.formatDate(fecha, fpTz_(), 'dd/MM/yyyy');
      hora = Utilities.formatDate(fecha, fpTz_(), 'HH:mm:ss');
    } else {
      const s = fpTrim_(fecha);
      if (s.includes(' ')) {
        const parts = s.split(' ');
        dia = parts[0] || '';
        hora = parts[1] || '';
      } else {
        dia = s;
        hora = '';
      }
    }
    // r = [Fecha, VehiculoID, ClienteID, ProductoID, Cantidad, PrecioUnitario, DescuentoAplicado, FormaPago, Total]
    return [dia, hora, r[1], r[2], r[3], r[4], r[5], r[7], r[8], '', 'minorista'];
  });

  sh.getRange(2, 1, newData.length, FP_HEADERS.VENTAS.length).setValues(newData);

  // Asegurar que el named range VENTAS tenga el tamaño correcto
  fpSetNamedRange_(ss, FP_NAMED_RANGES.VENTAS, sh, FP_TABLE_SIZES.VENTAS_ROWS, FP_HEADERS.VENTAS.length);
}

/**
 * Migración idempotente: elimina la columna "DescuentoAplicado" del schema VENTAS si existe.
 * Mantiene datos, reordena columnas según FP_HEADERS.VENTAS.
 */
function fpMigrateVentasRemoveDescuentoAplicado_() {
  try {
    const ss = fpSs_();
    const ventasRange = ss.getRangeByName(FP_NAMED_RANGES.VENTAS);
    if (!ventasRange) return;
    const sh = ventasRange.getSheet();

    const hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(fpTrim_);
    if (!hdr.includes('DescuentoAplicado')) return; // ya migrado

    const lastRow = sh.getLastRow();
    const lastCol = Math.max(sh.getLastColumn(), hdr.length);
    const all = (lastRow >= 2) ? sh.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];

    const idxOf_ = (name) => {
      const i = hdr.findIndex(h => fpTrim_(h) === fpTrim_(name));
      return i >= 0 ? i : -1;
    };
    const read_ = (row, name, fallback) => {
      const i = idxOf_(name);
      if (i >= 0) return row[i];
      return fallback;
    };

    // Reescribir encabezados al schema nuevo
    sh.getRange(1, 1, 1, FP_HEADERS.VENTAS.length).setValues([FP_HEADERS.VENTAS]);
    sh.setFrozenRows(1);

    // Reescribir data sin DescuentoAplicado y con ListaPrecio default
    if (all.length) {
      const newData = all.map(r => ([
        read_(r, 'Día (dd/MM/yyyy)', ''),                 // 0
        read_(r, 'Hora (HH:mm:ss)', ''),                  // 1
        read_(r, 'VehículoID', ''),                       // 2
        read_(r, 'ClienteID', ''),                        // 3
        read_(r, 'ProductoID', ''),                       // 4
        read_(r, 'Cantidad', ''),                         // 5
        read_(r, 'PrecioUnitario', ''),                   // 6
        read_(r, 'FormaPago', ''),                        // 7
        read_(r, 'Total', ''),                            // 8
        read_(r, 'VentaID', ''),                          // 9
        read_(r, 'ListaPrecio', 'minorista') || 'minorista', // 10
      ]));
      sh.getRange(2, 1, newData.length, FP_HEADERS.VENTAS.length).setValues(newData);
    }

    fpSetNamedRange_(ss, FP_NAMED_RANGES.VENTAS, sh, FP_TABLE_SIZES.VENTAS_ROWS, FP_HEADERS.VENTAS.length);
  } catch (e) {
    // no bloquea fpInit
  }
}

/** =========================
 *  UI (modales internos)
 *  ========================= */

function fpShowModalFromFile_(fileName, title, width, height) {
  const html = HtmlService.createTemplateFromFile(fileName).evaluate()
    .setWidth(width)
    .setHeight(height);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

function openVentaForm() {
  // +5% ancho, +10% alto (mejor legibilidad)
  // Altura: +10% adicional
  fpShowModalFromFile_('VentaForm', 'Avícola Baccaro', 546, 750);
}

function openEgresoForm() {
  fpShowModalFromFile_('EgresoForm', 'Avícola Baccaro', 520, 560);
}

function openVentasModal() {
  fpShowModalFromFile_('VentasModal', 'Avícola Baccaro', 980, 720);
}

function openEgresosModal() {
  fpShowModalFromFile_('EgresosModal', 'Avícola Baccaro', 980, 720);
}

function openProductosModal() {
  fpShowModalFromFile_('ProductosModal', 'Avícola Baccaro', 900, 620);
}

function openClientesModal() {
  fpShowModalFromFile_('ClientesModal', 'Avícola Baccaro', 820, 620);
}

function openVendedoresModal() {
  fpShowModalFromFile_('VendedoresModal', 'Avícola Baccaro', 820, 620);
}

function openVehiculosModal() {
  fpShowModalFromFile_('VehiculosModal', 'Avícola Baccaro', 820, 580);
}

function openReportesModal() {
  // Asegura que existan la hoja oculta y los named ranges auxiliares antes de abrir.
  try {
    const r = refreshReportes();
    if (r && r.success === false) Logger.log('refreshReportes() falló: ' + (r.message || 'Error'));
  } catch (e) {
    Logger.log('refreshReportes() exception: ' + e.message);
  }
  // Más alto para aprovechar casi toda la pantalla
  fpShowModalFromFile_('ReportesModal', 'Avícola Baccaro', 1080, 900);
}

function openMobileLinkModal() {
  fpShowModalFromFile_('MobileLink', 'Avícola Baccaro', 760, 210);
}

/** =========================
 *  Helpers de acceso a tablas (Named Ranges)
 *  ========================= */

function fpGetTable_(rangeName) {
  const ss = fpSs_();
  const range = ss.getRangeByName(rangeName);
  if (!range) throw new Error(`No existe el named range ${rangeName}. Ejecutá fpInit().`);
  const values = range.getValues();
  const headers = values[0].map(fpTrim_);
  return { range, values, headers };
}

function fpFindRowIndexById_(tableValues, id, idColIndex) {
  const target = fpTrim_(id);
  for (let i = 1; i < tableValues.length; i++) {
    const v = fpTrim_(tableValues[i][idColIndex]);
    if (!v) continue;
    if (v === target) return i; // índice dentro del array values (0=header)
  }
  return -1;
}

function fpFirstEmptyRowIndex_(tableValues, idColIndex) {
  for (let i = 1; i < tableValues.length; i++) {
    if (!fpTrim_(tableValues[i][idColIndex])) return i;
  }
  return -1;
}

function fpWriteRowAt_(range, rowIndexInValues, rowArray) {
  // rowIndexInValues: 0 = header, 1 = primera fila de data
  range.getCell(rowIndexInValues + 1, 1).offset(0, 0, 1, rowArray.length).setValues([rowArray]);
}

/** =========================
 *  CRUD - Productos
 *  ========================= */

function listProductos() {
  try {
    // Asegurar schema nuevo (idempotente)
    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      const row = t.values[i];
      const pe = fpToNumber_(fpGetByHeader_(t, row, 'PrecioEspecial', 2));
      const pma = fpToNumber_(fpGetByHeader_(t, row, 'PrecioMayorista', 3));
      const pmi = fpToNumber_(fpGetByHeader_(t, row, 'PrecioMinorista', 4));
      rows.push({
        ID: id,
        Nombre: row[1],
        PrecioEspecial: pe,
        PrecioMayorista: pma,
        PrecioMinorista: pmi,
        // Compat: mantener PrecioUnitario como alias del minorista (por si algún frontend viejo lo usa)
        PrecioUnitario: pmi,
        Stock: fpToNumber_(fpGetByHeader_(t, row, 'Stock', 5)),
      });
    }
    return fpOk_('OK', rows);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function addProducto(data) {
  try {
    const d = data || {};
    const nombre = fpTrim_(d.Nombre);
    if (!nombre) return fpFail_('Nombre es obligatorio.');

    const precioUnit = fpToNumber_(d.PrecioUnitario, null);
    const pe = fpToNumber_(d.PrecioEspecial ?? precioUnit ?? 0);
    const pma = fpToNumber_(d.PrecioMayorista ?? precioUnit ?? pe ?? 0);
    const pmi = fpToNumber_(d.PrecioMinorista ?? precioUnit ?? pma ?? 0);
    const stock = fpToNumber_(d.Stock);

    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('PRODUCTOS sin espacio. Aumentá FP_TABLE_SIZES.PRODUCTOS_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('PROD');
    fpWriteRowAt_(t.range, emptyIdx, [id, nombre, pe, pma, pmi, stock]);
    refreshReportes();
    return fpOk_('Producto creado', { ID: id });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function updateProducto(id, data) {
  try {
    const d = data || {};
    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Producto no encontrado.');

    const current = t.values[rowIdx];
    const nombre = fpTrim_(d.Nombre ?? current[1]);
    const precioUnit = (typeof d.PrecioUnitario !== 'undefined') ? fpToNumber_(d.PrecioUnitario) : null;

    const curPe = fpToNumber_(fpGetByHeader_(t, current, 'PrecioEspecial', 2));
    const curPma = fpToNumber_(fpGetByHeader_(t, current, 'PrecioMayorista', 3));
    const curPmi = fpToNumber_(fpGetByHeader_(t, current, 'PrecioMinorista', 4));
    const curStock = fpToNumber_(fpGetByHeader_(t, current, 'Stock', 5));

    const pe = fpToNumber_(d.PrecioEspecial ?? (precioUnit !== null ? precioUnit : curPe));
    const pma = fpToNumber_(d.PrecioMayorista ?? (precioUnit !== null ? precioUnit : curPma));
    const pmi = fpToNumber_(d.PrecioMinorista ?? (precioUnit !== null ? precioUnit : curPmi));
    const stock = fpToNumber_(d.Stock ?? curStock);

    if (!nombre) return fpFail_('Nombre es obligatorio.');
    fpWriteRowAt_(t.range, rowIdx, [fpTrim_(id), nombre, pe, pma, pmi, stock]);
    refreshReportes();
    return fpOk_('Producto actualizado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function deleteProducto(id) {
  try {
    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Producto no encontrado.');

    // Limpiamos fila (no borramos la fila física para no romper rangos)
    fpWriteRowAt_(t.range, rowIdx, ['', '', '', '', '', '']);
    refreshReportes();
    return fpOk_('Producto eliminado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  CRUD - Clientes
 *  ========================= */

function listClientes() {
  try {
    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      const row = t.values[i];
      rows.push({
        ID: id,
        Nombre: row[1],
        'Descuento%': fpToNumber_(fpGetByHeader_(t, row, 'Descuento%', 2)),
      });
    }
    return fpOk_('OK', rows);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function addCliente(data) {
  try {
    const d = data || {};
    const nombre = fpTrim_(d.Nombre);
    if (!nombre) return fpFail_('Nombre es obligatorio.');

    const desc = fpToNumber_(d['Descuento%'] ?? d.Descuento ?? d.DescuentoPorcentaje ?? d.DescuentoPct, 0);
    if (desc < 0 || desc > 100) return fpFail_('Descuento% debe estar entre 0 y 100.');

    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('CLIENTES sin espacio. Aumentá FP_TABLE_SIZES.CLIENTES_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('CLI');
    fpWriteRowAt_(t.range, emptyIdx, [id, nombre, desc]);
    refreshReportes();
    return fpOk_('Cliente creado', { ID: id });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function updateCliente(id, data) {
  try {
    const d = data || {};
    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Cliente no encontrado.');

    const current = t.values[rowIdx];
    const nombre = fpTrim_(d.Nombre ?? current[1]);
    const curDesc = fpToNumber_(fpGetByHeader_(t, current, 'Descuento%', 2), 0);
    const desc = fpToNumber_(d['Descuento%'] ?? d.Descuento ?? curDesc, 0);

    if (!nombre) return fpFail_('Nombre es obligatorio.');
    if (desc < 0 || desc > 100) return fpFail_('Descuento% debe estar entre 0 y 100.');

    fpWriteRowAt_(t.range, rowIdx, [fpTrim_(id), nombre, desc]);
    refreshReportes();
    return fpOk_('Cliente actualizado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function deleteCliente(id) {
  try {
    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Cliente no encontrado.');

    fpWriteRowAt_(t.range, rowIdx, ['', '', '']);
    refreshReportes();
    return fpOk_('Cliente eliminado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  CRUD - Repartidores (antes: Vendedores)
 *  ========================= */

function fpNormalizeKey_(s) {
  // lower + sin espacios (para validaciones de duplicados)
  return fpTrim_(s).toLowerCase().replace(/\s+/g, '');
}

function fpNormalizeEmail_(email) {
  // Normalización robusta para toda la app (admin + vendedores):
  // - quita comillas, <> y caracteres invisibles
  // - extrae el email si viene embebido en texto
  const s0 = String(email ?? '')
    .replace(/[\u200B-\u200D\uFEFF]/g, '') // zero-width
    .replace(/\u00A0/g, ' ');             // NBSP
  const s = fpTrim_(s0).toLowerCase().replace(/^["'<\[]+|[">'\]]+$/g, '');
  const m = /[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/i.exec(s);
  return m ? m[0].toLowerCase() : s;
}

function fpIsValidEmail_(email) {
  const e = fpNormalizeEmail_(email);
  // validación simple (suficiente para evitar typos graves)
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/i.test(e);
}

function fpNormalizePlaca_(placaRaw) {
  return fpTrim_(placaRaw).toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function fpIsValidArPlate_(placa) {
  const p = fpNormalizePlaca_(placa);
  // Argentina: AAA123 (vieja) o AA123BB (nueva)
  return /^[A-Z]{3}\d{3}$/.test(p) || /^[A-Z]{2}\d{3}[A-Z]{2}$/.test(p);
}

function listVendedores() {
  try {
    // Asegurar schema (idempotente)
    try { fpEnsureRepartidoresSchema_(fpSs_()); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      rows.push({
        ID: id,
        Nombre: t.values[i][1],
      });
    }
    return fpOk_('OK', rows);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function addVendedor(data) {
  try {
    const d = data || {};
    const nombre = fpTrim_(d.Nombre);
    if (!nombre) return fpFail_('Nombre es obligatorio.');
    // Email ya no se usa
    try { fpEnsureRepartidoresSchema_(fpSs_()); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);

    // Duplicados (nombre) - case/space insensitive
    const nombreKey = fpNormalizeKey_(nombre);
    for (let i = 1; i < t.values.length; i++) {
      const rid = fpTrim_(t.values[i][0]);
      if (!rid) continue;
      const nKey = fpNormalizeKey_(t.values[i][1]);
      if (nKey && nKey === nombreKey) return fpFail_('Ya existe un repartidor con ese nombre.');
    }

    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('REPARTIDORES sin espacio. Aumentá FP_TABLE_SIZES.VENDEDORES_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('VEN');
    fpWriteRowAt_(t.range, emptyIdx, [id, nombre]);
    refreshReportes();
    return fpOk_('Repartidor creado', { ID: id });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function updateVendedor(id, data) {
  try {
    const d = data || {};
    try { fpEnsureRepartidoresSchema_(fpSs_()); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Repartidor no encontrado.');

    const current = t.values[rowIdx];
    const nombre = fpTrim_(d.Nombre ?? current[1]);
    if (!nombre) return fpFail_('Nombre es obligatorio.');

    // Duplicados (excluyendo el mismo ID)
    const nombreKey = fpNormalizeKey_(nombre);
    for (let i = 1; i < t.values.length; i++) {
      if (i === rowIdx) continue;
      const rid = fpTrim_(t.values[i][0]);
      if (!rid) continue;
      const nKey = fpNormalizeKey_(t.values[i][1]);
      if (nKey && nKey === nombreKey) return fpFail_('Ya existe un repartidor con ese nombre.');
    }

    fpWriteRowAt_(t.range, rowIdx, [fpTrim_(id), nombre]);
    refreshReportes();
    return fpOk_('Repartidor actualizado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function deleteVendedor(id) {
  try {
    try { fpEnsureRepartidoresSchema_(fpSs_()); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Repartidor no encontrado.');

    fpWriteRowAt_(t.range, rowIdx, ['', '']);
    refreshReportes();
    return fpOk_('Repartidor eliminado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  CRUD - Vehículos
 *  ========================= */

function listVehiculos() {
  try {
    const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      rows.push({
        ID: id,
        Placa: t.values[i][1],
        Modelo: t.values[i][2],
        VendedorID: t.values[i][3],
      });
    }
    return fpOk_('OK', rows);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function addVehiculo(data) {
  try {
    const d = data || {};
    const placa = fpNormalizePlaca_(d.Placa);
    const modelo = fpTrim_(d.Modelo);
    const vendedorId = fpTrim_(d.VendedorID ?? d.VendedorId ?? d.Vendedor ?? '');
    if (!placa) return fpFail_('Placa es obligatoria.');
    if (!fpIsValidArPlate_(placa)) return fpFail_('Placa inválida. Usá AAA123 o AA123BB (Argentina).');
    if (!modelo) return fpFail_('Modelo es obligatorio.');
    if (!vendedorId) return fpFail_('Repartidor es obligatorio.');

    // Asegurar schema actualizado (Vehículos ahora tiene VendedorID)
    try {
      const t0 = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
      if (t0.range.getNumColumns() !== FP_HEADERS.VEHICULOS.length) {
        const init = fpInit();
        if (init && init.success === false) return fpFail_('Vehículos: ' + (init.message || 'Error'));
      }
    } catch (e) {
      const init = fpInit();
      if (init && init.success === false) return fpFail_('Vehículos: ' + (init.message || 'Error'));
    }

    // Validar que el vendedor exista
    const vendT = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const vendIdx = fpFindRowIndexById_(vendT.values, vendedorId, 0);
    if (vendIdx < 0) return fpFail_('Repartidor no existe.');

    const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('VEHICULOS sin espacio. Aumentá FP_TABLE_SIZES.VEHICULOS_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('VEH');
    fpWriteRowAt_(t.range, emptyIdx, [id, placa, modelo, vendedorId]);
    refreshReportes();
    return fpOk_('Vehículo creado', { ID: id });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function updateVehiculo(id, data) {
  try {
    const d = data || {};

    // Asegurar schema actualizado
    try {
      const t0 = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
      if (t0.range.getNumColumns() !== FP_HEADERS.VEHICULOS.length) {
        const init = fpInit();
        if (init && init.success === false) return fpFail_('Vehículos: ' + (init.message || 'Error'));
      }
    } catch (e) {
      const init = fpInit();
      if (init && init.success === false) return fpFail_('Vehículos: ' + (init.message || 'Error'));
    }

    const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Vehículo no encontrado.');

    const current = t.values[rowIdx];
    const placa = fpNormalizePlaca_(d.Placa ?? current[1]);
    const modelo = fpTrim_(d.Modelo ?? current[2]);
    const vendedorId = fpTrim_(d.VendedorID ?? d.VendedorId ?? d.Vendedor ?? current[3] ?? '');
    if (!placa) return fpFail_('Placa es obligatoria.');
    if (!fpIsValidArPlate_(placa)) return fpFail_('Placa inválida. Usá AAA123 o AA123BB (Argentina).');
    if (!modelo) return fpFail_('Modelo es obligatorio.');
    if (!vendedorId) return fpFail_('Repartidor es obligatorio.');

    const vendT = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const vendIdx = fpFindRowIndexById_(vendT.values, vendedorId, 0);
    if (vendIdx < 0) return fpFail_('Repartidor no existe.');

    fpWriteRowAt_(t.range, rowIdx, [fpTrim_(id), placa, modelo, vendedorId]);
    refreshReportes();
    return fpOk_('Vehículo actualizado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function deleteVehiculo(id) {
  try {
    // Asegurar schema actualizado
    try {
      const t0 = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
      if (t0.range.getNumColumns() !== FP_HEADERS.VEHICULOS.length) {
        const init = fpInit();
        if (init && init.success === false) return fpFail_('Vehículos: ' + (init.message || 'Error'));
      }
    } catch (e) {
      const init = fpInit();
      if (init && init.success === false) return fpFail_('Vehículos: ' + (init.message || 'Error'));
    }

    const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Vehículo no encontrado.');

    fpWriteRowAt_(t.range, rowIdx, ['', '', '', '']);
    refreshReportes();
    return fpOk_('Vehículo eliminado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  Ventas
 *  ========================= */

function getVentaFormBootstrap() {
  try {
    // Asegurar schemas (idempotente) antes de leer combos (para que móvil/modal reciban campos nuevos)
    try {
      const ss = fpSs_();
      fpEnsureProductosSchema_(ss, ss.getSheetByName(FP_SHEETS.PRODUCTOS));
      fpEnsureClientesSchema_(ss, ss.getSheetByName(FP_SHEETS.CLIENTES));
    } catch (e) {}

    // Si el usuario pegó datos por debajo del tamaño del named range, expandimos antes de leer.
    try {
      fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.PRODUCTOS, FP_HEADERS.PRODUCTOS.length, FP_TABLE_SIZES.PRODUCTOS_ROWS);
      fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.CLIENTES, FP_HEADERS.CLIENTES.length, FP_TABLE_SIZES.CLIENTES_ROWS);
      fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.VEHICULOS, FP_HEADERS.VEHICULOS.length, FP_TABLE_SIZES.VEHICULOS_ROWS);
    } catch (e) {}

    // Importante: antes retornábamos arrays vacíos si faltaban named ranges,
    // porque listProductos/listClientes/listVehiculos devolvían success:false pero no lanzaban excepción.
    // Eso hacía que en móvil los combos se vean vacíos “sin error”.
    const p = listProductos();
    const c = listClientes();
    const v = listVehiculos();

    // Si faltan rangos/tablas, intentamos auto-inicializar para que el vendedor pueda usar la app.
    if (p.success === false || c.success === false || v.success === false) {
      const init = fpInit();
      if (init && init.success === false) {
        return fpFail_('No se pudo inicializar la base (fpInit): ' + (init.message || 'Error'));
      }
    }

    // Si el usuario cargó datos manualmente sin IDs, los generamos para que el móvil pueda listar.
    try { fpEnsureMasterIds_(); } catch (e) {}

    // Migración suave: asegura nuevos métodos (ej: Cheque) aunque el usuario no haya re-ejecutado fpInit.
    try { fpEnsurePaymentMethod_('Cheque'); } catch (e) {}

    const p2 = listProductos();
    const c2 = listClientes();
    const v2 = listVehiculos();
    if (p2.success === false) return fpFail_('Productos: ' + (p2.message || 'Error'));
    if (c2.success === false) return fpFail_('Clientes: ' + (c2.message || 'Error'));
    if (v2.success === false) return fpFail_('Vehículos: ' + (v2.message || 'Error'));

    return fpOk_('OK', {
      paymentMethods: fpGetPaymentMethods_(),
      productos: p2.data || [],
      clientes: c2.data || [],
      vehiculos: v2.data || [],
    });
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * registrarVenta(data):
 * Soporta:
 * - Legacy: {ProductoID, Cantidad, FormaPago, ComprobanteURL?}
 * - V2 (recomendado): {Items:[{ProductoID,Cantidad}], Pagos:[{FormaPago,Monto,ComprobanteURL?}], ComprobanteURL?}
 *
 * Reglas V2:
 * - Total venta = suma de totales de ítems
 * - Suma de pagos debe igualar el total (tolerancia mínima por redondeo)
 * - Si hay Mercado Pago en pagos, exige comprobante
 *
 * Escribe:
 * - 1 fila por ítem en VENTAS (Total = total ítem, VentaID común)
 * - 1 fila por pago en PAGOS (Monto por forma de pago, VentaID común)
 */
function registrarVenta(data) {
  try {
    const d = data || {};
    const vehiculoId = fpTrim_(d.VehiculoID);
    const clienteId = fpTrim_(d.ClienteID);
    const priceTier = fpNormalizePriceTier_(d.ListaPrecio ?? d.listaPrecio ?? d.priceTier ?? d.TipoPrecio);
    const legacyProductoId = fpTrim_(d.ProductoID);
    const legacyCantidad = fpToNumber_(d.Cantidad);
    const legacyFormaPago = fpTrim_(d.FormaPago);
    const legacyComprobanteUrl = fpTrim_(d.ComprobanteURL);

    if (!clienteId) return fpFail_('ClienteID es obligatorio.');
    if (!vehiculoId) return fpFail_('VehículoID es obligatorio.');

    const rawItems = Array.isArray(d.Items) ? d.Items : (Array.isArray(d.items) ? d.items : null);
    const rawPagos = Array.isArray(d.Pagos) ? d.Pagos : (Array.isArray(d.pagos) ? d.pagos : null);

    const isV2 = !!(rawItems && rawItems.length) || !!(rawPagos && rawPagos.length);

    // Migración suave: asegura nuevos métodos (ej: Cheque) aunque el usuario no haya re-ejecutado fpInit.
    try { fpEnsurePaymentMethod_('Cheque'); } catch (e) {}

    const methods = fpGetPaymentMethods_();

    const isMercadoPago_ = (v) => {
      const s = String(v || '').toLowerCase().replace(/\s+/g, '');
      return s === 'mercadopago' || s === 'mercado_pago' || s === 'mp';
    };

    const money_ = (n) => {
      const x = Number(n || 0);
      return Number.isFinite(x) ? Math.round(x * 100) / 100 : 0;
    };

    const collectEmptyRows_ = (values, idColIdx, count) => {
      const out = [];
      for (let i = 1; i < values.length; i++) {
        if (!fpTrim_(values[i][idColIdx])) out.push(i);
        if (out.length >= count) break;
      }
      return out;
    };

    // Normaliza payload -> items + pagos
    let items = [];
    let pagos = [];
    let topComprobante = fpTrim_(d.ComprobanteURL);

    if (!isV2) {
      // Legacy: 1 item + 1 pago
      if (!legacyProductoId) return fpFail_('ProductoID es obligatorio.');
      if (!legacyCantidad || legacyCantidad <= 0) return fpFail_('Cantidad debe ser mayor a 0.');
      if (!legacyFormaPago) return fpFail_('FormaPago es obligatorio.');
      if (!methods.includes(legacyFormaPago)) return fpFail_(`FormaPago inválida. Debe estar en PAYMENT_METHODS: ${methods.join(', ')}`);

      items = [{ ProductoID: legacyProductoId, Cantidad: legacyCantidad }];
      // El monto lo calculamos luego, pero dejamos el pago “plantilla” acá
      pagos = [{ FormaPago: legacyFormaPago, Monto: null, ComprobanteURL: legacyComprobanteUrl || topComprobante }];
      topComprobante = legacyComprobanteUrl || topComprobante;
    } else {
      items = (rawItems || []).map(x => ({
        ProductoID: fpTrim_(x && (x.ProductoID ?? x.productoId)),
        Cantidad: fpToNumber_(x && (x.Cantidad ?? x.cantidad)),
      })).filter(x => x.ProductoID);

      pagos = (rawPagos || []).map(x => ({
        FormaPago: fpTrim_(x && (x.FormaPago ?? x.formaPago)),
        Monto: money_(x && (x.Monto ?? x.monto)),
        ComprobanteURL: fpTrim_(x && (x.ComprobanteURL ?? x.comprobanteUrl)),
      })).filter(x => x.FormaPago);

      if (!items.length) return fpFail_('Items es obligatorio (al menos 1 producto).');
      if (!pagos.length) return fpFail_('Pagos es obligatorio (al menos 1 pago).');
    }

    // Validación items
    for (const it of items) {
      if (!it.ProductoID) return fpFail_('Items: ProductoID es obligatorio.');
      if (!it.Cantidad || it.Cantidad <= 0) return fpFail_('Items: Cantidad debe ser mayor a 0.');
    }

    // Validación pagos
    let sumaPagos = 0;
    let hasMp = false;
    let comprobanteMp = '';
    for (const p of pagos) {
      if (!p.FormaPago) return fpFail_('Pagos: FormaPago es obligatorio.');
      if (!methods.includes(p.FormaPago)) return fpFail_(`Pagos: FormaPago inválida (${p.FormaPago}). Debe estar en PAYMENT_METHODS: ${methods.join(', ')}`);

      // En legacy, el monto viene null y lo seteamos luego
      if (p.Monto !== null) {
        if (!p.Monto || p.Monto <= 0) return fpFail_('Pagos: Monto debe ser mayor a 0.');
        sumaPagos += p.Monto;
      }

      if (isMercadoPago_(p.FormaPago)) {
        hasMp = true;
        comprobanteMp = comprobanteMp || p.ComprobanteURL || topComprobante;
      }
    }
    if (hasMp && !comprobanteMp) return fpFail_('Cargá el comprobante de Mercado Pago.');

    // Tablas (asegura columnas nuevas / rangos nuevos aunque no hayan re-ejecutado fpInit)
    let prodTable, cliTable, ventasTable, pagosTable;
    const ensureTables_ = () => {
      prodTable = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
      cliTable = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
      ventasTable = fpGetTable_(FP_NAMED_RANGES.VENTAS);
      pagosTable = fpGetTable_(FP_NAMED_RANGES.PAGOS);
      if (ventasTable.range.getNumColumns() !== FP_HEADERS.VENTAS.length) throw new Error('VENTAS schema desactualizado');
      if (pagosTable.range.getNumColumns() !== FP_HEADERS.PAGOS.length) throw new Error('PAGOS schema desactualizado');
    };
    try {
      // Asegurar schema de productos/clientes incluso si VENTAS/PAGOS están OK
      try {
        const ss = fpSs_();
        fpEnsureProductosSchema_(ss, ss.getSheetByName(FP_SHEETS.PRODUCTOS));
        fpEnsureClientesSchema_(ss, ss.getSheetByName(FP_SHEETS.CLIENTES));
      } catch (e) {}
      ensureTables_();
    } catch (e) {
      const init = fpInit();
      if (init && init.success === false) return fpFail_('No se pudo inicializar la base (fpInit): ' + (init.message || 'Error'));
      ensureTables_();
    }

    // Buscar cliente y descuento (ya sin Tipo Normal/Especial)
    const cliRowIdx = fpFindRowIndexById_(cliTable.values, clienteId, 0);
    if (cliRowIdx < 0) return fpFail_('Cliente no existe.');
    const cliRow = cliTable.values[cliRowIdx];
    const descPct = fpToNumber_(fpGetByHeader_(cliTable, cliRow, 'Descuento%', 2), 0);
    if (descPct < 0 || descPct > 100) return fpFail_('Descuento% inválido en el cliente.');

    // Preparar ítems: validar stock/price, calcular totales
    const updatesStock = []; // { prodRowIdx, newRow }
    const itemRows = [];     // filas para VENTAS
    let totalVenta = 0;

    const dia = fpNowDay_();
    const hora = fpNowTime_();
    const ventaId = fpGenId_('VTA');

    // Cache: productoId -> { rowIdx, row, stock, precioUnit }
    const prodCache = new Map();

    const getPrecioUnit_ = (row) => {
      const tier = fpNormalizePriceTier_(priceTier);
      const headerByTier = (tier === 'especial')
        ? 'PrecioEspecial'
        : (tier === 'mayorista' ? 'PrecioMayorista' : 'PrecioMinorista');
      let pu = fpToNumber_(fpGetByHeader_(prodTable, row, headerByTier, null), NaN);
      // Fallbacks: minorista -> precio unitario legacy
      if (!Number.isFinite(pu) || pu <= 0) pu = fpToNumber_(fpGetByHeader_(prodTable, row, 'PrecioMinorista', 4), NaN);
      if (!Number.isFinite(pu) || pu <= 0) pu = fpToNumber_(fpGetByHeader_(prodTable, row, 'PrecioUnitario', 2), 0);
      return fpToNumber_(pu, 0);
    };

    const getStock_ = (row) => fpToNumber_(fpGetByHeader_(prodTable, row, 'Stock', 5), 0);
    const stockIdx_ = (() => {
      const idx = fpHeaderIndex_(prodTable.headers || [], 'Stock');
      return idx >= 0 ? idx : 5;
    })();

    for (const it of items) {
      const pid = it.ProductoID;
      const qty = fpToNumber_(it.Cantidad);
      if (!prodCache.has(pid)) {
        const idx = fpFindRowIndexById_(prodTable.values, pid, 0);
        if (idx < 0) return fpFail_(`Producto no existe: ${pid}`);
        const row = prodTable.values[idx];
        prodCache.set(pid, {
          rowIdx: idx,
          row,
          stock: getStock_(row),
          precioUnit: getPrecioUnit_(row),
        });
      }
      const p = prodCache.get(pid);
      if (qty > p.stock) return fpFail_(`Stock insuficiente para ${pid}. Stock actual: ${p.stock}`);

      // Reservar stock en memoria (por si el mismo producto aparece dos veces)
      p.stock -= qty;

      const descuentoAplicado = money_(p.precioUnit * (descPct / 100) * qty);
      const totalItem = money_((p.precioUnit * qty) - descuentoAplicado);
      totalVenta = money_(totalVenta + totalItem);

      itemRows.push({
        dia,
        hora,
        vehiculoId,
        clienteId,
        productoId: pid,
        cantidad: qty,
        precioUnit: p.precioUnit,
        descuentoAplicado,
        totalItem,
      });
    }

    // Si viene legacy, seteamos el monto único con el total calculado
    if (!isV2) {
      pagos = pagos.map(p => ({
        FormaPago: p.FormaPago,
        Monto: totalVenta,
        ComprobanteURL: p.ComprobanteURL || topComprobante || '',
      }));
      sumaPagos = totalVenta;
    }

    // Validación suma de pagos = total (tolerancia 0.01)
    const EPS = 0.01;
    if (Math.abs(money_(sumaPagos) - money_(totalVenta)) > EPS) {
      return fpFail_(`La suma de pagos (${money_(sumaPagos).toFixed(2)}) debe ser igual al total (${money_(totalVenta).toFixed(2)}).`);
    }

    const formaPagoVenta = (pagos.length === 1) ? fpTrim_(pagos[0].FormaPago) : 'Mixto';

    // Reservar filas libres (VENTAS: N items, PAGOS: M pagos)
    const ventaIdxs = collectEmptyRows_(ventasTable.values, 0, itemRows.length);
    if (ventaIdxs.length < itemRows.length) return fpFail_('VENTAS sin espacio. Aumentá FP_TABLE_SIZES.VENTAS_ROWS y re-ejecutá fpInit().');
    const pagoIdxs = collectEmptyRows_(pagosTable.values, 0, pagos.length);
    if (pagoIdxs.length < pagos.length) return fpFail_('PAGOS sin espacio. Aumentá FP_TABLE_SIZES.PAGOS_ROWS y re-ejecutá fpInit().');

    // Escribir items en VENTAS
    for (let i = 0; i < itemRows.length; i++) {
      const it = itemRows[i];
      const row = [
        it.dia,
        it.hora,
        it.vehiculoId,
        it.clienteId,
        it.productoId,
        it.cantidad,
        it.precioUnit,
        formaPagoVenta,
        it.totalItem,
        ventaId,
        priceTier,
      ];
      fpWriteRowAt_(ventasTable.range, ventaIdxs[i], row);
    }

    // Escribir pagos en PAGOS
    for (let i = 0; i < pagos.length; i++) {
      const p = pagos[i];
      const isMp = isMercadoPago_(p.FormaPago);
      const cmp = isMp ? (p.ComprobanteURL || topComprobante || comprobanteMp || '') : '';
      const row = [dia, hora, ventaId, clienteId, vehiculoId, p.FormaPago, money_(p.Monto), cmp];
      fpWriteRowAt_(pagosTable.range, pagoIdxs[i], row);
    }

    // Actualizar stocks (con el stock ya “reservado” en cache)
    for (const [pid, p] of prodCache.entries()) {
      const row = p.row;
      const idx = p.rowIdx;
      const newRow = row.slice(0);
      // Setear stock en la columna correcta del named range (preserva precios/otros campos)
      if (stockIdx_ >= 0 && stockIdx_ < newRow.length) newRow[stockIdx_] = p.stock;
      updatesStock.push({ idx, newRow });
      void pid;
    }
    updatesStock.forEach(u => fpWriteRowAt_(prodTable.range, u.idx, u.newRow));

    // Log comprobante (si hay MP)
    if (hasMp && comprobanteMp) {
      fpUpsertComprobanteByUrl_(comprobanteMp, {
        dia,
        hora,
        vehiculoId,
        clienteId,
        productoId: (itemRows.length === 1 ? itemRows[0].productoId : 'Múltiples'),
        formaPago: 'Mercado Pago',
        total: totalVenta,
      });
    }

    refreshReportes();
    return fpOk_('Venta registrada', { total: totalVenta, ventaId: ventaId, comprobanteUrl: comprobanteMp || '' });
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * listVentas(filters):
 * - Agrupa VENTAS por VentaID (1 fila por ítem) y retorna una lista de ventas.
 * - filters opcional: { desde:'dd/MM/yyyy', hasta:'dd/MM/yyyy', limit:number }
 */
function listVentas(filters) {
  try {
    const f = filters || {};
    const limit = Math.max(1, Math.min(2000, fpToNumber_(f.limit, 250)));

    const diaKey_ = (diaStr) => {
      const s = fpTrim_(diaStr);
      const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
      if (!m) return 0;
      return Number(m[3] + m[2] + m[1]); // yyyymmdd
    };
    const desdeKey = f.desde ? diaKey_(f.desde) : 0;
    const hastaKey = f.hasta ? diaKey_(f.hasta) : 0;

    const cliT = fpGetTable_(FP_NAMED_RANGES.CLIENTES).values;
    const vehT = fpGetTable_(FP_NAMED_RANGES.VEHICULOS).values;
    const venT = fpGetTable_(FP_NAMED_RANGES.VENDEDORES).values;

    const clienteNameById = new Map();
    for (let i = 1; i < cliT.length; i++) {
      const id = fpTrim_(cliT[i][0]);
      if (!id) continue;
      clienteNameById.set(id, fpTrim_(cliT[i][1]) || id);
    }

    const vendedorNameById = new Map();
    for (let i = 1; i < venT.length; i++) {
      const id = fpTrim_(venT[i][0]);
      if (!id) continue;
      vendedorNameById.set(id, fpTrim_(venT[i][1]) || id);
    }

    const vehToVendedorId = new Map();
    for (let i = 1; i < vehT.length; i++) {
      const id = fpTrim_(vehT[i][0]);
      if (!id) continue;
      vehToVendedorId.set(id, fpTrim_(vehT[i][3]));
    }

    const vt = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
    const groups = new Map(); // VentaID -> agg

    for (let i = 1; i < vt.length; i++) {
      const ventaId = fpTrim_(vt[i][9]);
      if (!ventaId) continue;

      const dia = fpDiaStrFromCell_(vt[i][0]);
      const diaKey = diaKey_(dia);
      if (!diaKey) continue;
      if (desdeKey && diaKey < desdeKey) continue;
      if (hastaKey && diaKey > hastaKey) continue;

      const hora = fpTrim_(vt[i][1]) || '';
      const vehiculoId = fpTrim_(vt[i][2]) || '';
      const clienteId = fpTrim_(vt[i][3]) || '';
      const total = fpToNumber_(vt[i][8], 0);

      let g = groups.get(ventaId);
      if (!g) {
        g = {
          VentaID: ventaId,
          Dia: dia,
          DiaKey: diaKey,
          Hora: hora,
          VehiculoID: vehiculoId,
          ClienteID: clienteId,
          Total: 0,
        };
        groups.set(ventaId, g);
      }

      // Hora: quedarnos con la mayor (por si hay ítems con distinto timestamp)
      if (hora && (!g.Hora || String(hora) > String(g.Hora))) g.Hora = hora;
      g.Total = Math.round((g.Total + total) * 100) / 100;
    }

    const out = [];
    for (const g of groups.values()) {
      const cliente = clienteNameById.get(g.ClienteID) || g.ClienteID || '';
      const venId = vehToVendedorId.get(g.VehiculoID) || '';
      const vendedor = vendedorNameById.get(venId) || venId || '';
      out.push({
        VentaID: g.VentaID,
        Fecha: g.Dia,
        Hora: g.Hora,
        Monto: g.Total,
        Cliente: cliente,
        // Compat: mantenemos Vendedor, pero la UI ya muestra "Repartidor"
        Vendedor: vendedor,
        Repartidor: vendedor,
      });
    }

    out.sort((a, b) => {
      const ak = diaKey_(a.Fecha);
      const bk = diaKey_(b.Fecha);
      if (bk !== ak) return bk - ak;
      const ah = String(a.Hora || '');
      const bh = String(b.Hora || '');
      if (bh !== ah) return bh.localeCompare(ah);
      return String(b.VentaID).localeCompare(String(a.VentaID));
    });

    return fpOk_('OK', out.slice(0, limit));
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getVentaItems(ventaId):
 * Retorna los productos asociados a una venta (agrupados por producto) para mostrar en el modal.
 */
function getVentaItems(ventaId) {
  try {
    const id = fpTrim_(ventaId);
    if (!id) return fpFail_('VentaID es obligatorio.');

    const prodT = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS).values;
    const prodNameById = new Map();
    for (let i = 1; i < prodT.length; i++) {
      const pid = fpTrim_(prodT[i][0]);
      if (!pid) continue;
      prodNameById.set(pid, fpTrim_(prodT[i][1]) || pid);
    }

    const vt = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
    const agg = new Map(); // prodId -> {Producto, Cantidad, Total}
    for (let i = 1; i < vt.length; i++) {
      const vid = fpTrim_(vt[i][9]);
      if (vid !== id) continue;
      const pid = fpTrim_(vt[i][4]) || '';
      const nombre = prodNameById.get(pid) || pid || 'Sin producto';
      const cant = fpToNumber_(vt[i][5], 0);
      const tot = fpToNumber_(vt[i][8], 0);
      const cur = agg.get(pid) || { Producto: nombre, Cantidad: 0, Total: 0 };
      cur.Cantidad += cant;
      cur.Total = Math.round((cur.Total + tot) * 100) / 100;
      agg.set(pid, cur);
    }

    const items = Array.from(agg.values());
    items.sort((a, b) => (b.Cantidad - a.Cantidad) || String(a.Producto).localeCompare(String(b.Producto)));
    return fpOk_('OK', items);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function fpEnsureComprobantesSheet_() {
  const ss = fpSs_();
  return fpEnsureSheet_(ss, FP_SHEETS.COMPROBANTES, FP_HEADERS.COMPROBANTES);
}

function fpFindComprobanteRowByUrl_(sh, url) {
  const target = fpTrim_(url);
  if (!target) return -1;
  const last = sh.getLastRow();
  if (last < 2) return -1;
  // Col I = ComprobanteURL (9)
  const values = sh.getRange(2, 9, last - 1, 1).getValues(); // [[url],...]
  for (let i = values.length - 1; i >= 0; i--) {
    if (fpTrim_(values[i][0]) === target) return i + 2; // sheet row index
  }
  return -1;
}

function fpUpsertComprobanteByUrl_(comprobanteUrl, x) {
  try {
    const sh = fpEnsureComprobantesSheet_();
    const email = (Session.getActiveUser && Session.getActiveUser().getEmail) ? (Session.getActiveUser().getEmail() || '') : '';
    const foundRow = fpFindComprobanteRowByUrl_(sh, comprobanteUrl);
    const fullRow = [
      new Date(),
      fpTrim_(x && x.dia),
      fpTrim_(x && x.hora),
      fpTrim_(x && x.vehiculoId),
      fpTrim_(x && x.clienteId),
      fpTrim_(x && x.productoId),
      fpTrim_(x && x.formaPago),
      fpToNumber_(x && x.total),
      fpTrim_(comprobanteUrl),
      email,
    ];

    if (foundRow > 0) {
      // Actualiza toda la fila (mantiene orden consistente)
      sh.getRange(foundRow, 1, 1, fullRow.length).setValues([fullRow]);
    } else {
      const nextRow = Math.max(2, sh.getLastRow() + 1);
      sh.getRange(nextRow, 1, 1, fullRow.length).setValues([fullRow]);
    }
  } catch (e) {
    // No bloquea la venta por fallas de log
  }
}

/** =========================
 *  Egresos
 *  ========================= */

function registrarEgreso(data) {
  try {
    const d = data || {};
    // Igual que en Ventas: la fecha/hora se registra al momento de guardar (no viene del formulario).
    const fecha = new Date();
    const categoria = fpTitleCase_(fpTrim_(d.Categoría ?? d.Categoria));
    const descripcion = fpTrim_(d.Descripción ?? d.Descripcion);
    const monto = fpToNumber_(d.Monto);

    if (!categoria) return fpFail_('Categoría es obligatoria.');
    if (!descripcion) return fpFail_('Descripción es obligatoria.');
    if (!monto || monto <= 0) return fpFail_('Monto debe ser mayor a 0.');

    const egTable = fpGetTable_(FP_NAMED_RANGES.EGRESOS);
    const emptyIdx = fpFirstEmptyRowIndex_(egTable.values, 0);
    if (emptyIdx < 0) return fpFail_('EGRESOS sin espacio. Aumentá FP_TABLE_SIZES.EGRESOS_ROWS y re-ejecutá fpInit().');

    fpWriteRowAt_(egTable.range, emptyIdx, [fecha, categoria, descripcion, monto]);
    refreshReportes();
    return fpOk_('Egreso registrado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * listEgresos(filters):
 * - Retorna egresos desde la tabla EGRESOS (1 fila = 1 egreso).
 * - filters opcional: { desde:'dd/MM/yyyy', hasta:'dd/MM/yyyy', limit:number }
 * - Incluye Row (número de fila real en la hoja) para permitir eliminar.
 */
function listEgresos(filters) {
  try {
    const f = filters || {};
    const limit = Math.max(1, Math.min(2000, fpToNumber_(f.limit, 250)));

    const diaKey_ = (diaStr) => {
      const s = fpTrim_(diaStr);
      const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
      if (!m) return 0;
      return Number(m[3] + m[2] + m[1]); // yyyymmdd
    };
    const desdeKey = f.desde ? diaKey_(f.desde) : 0;
    const hastaKey = f.hasta ? diaKey_(f.hasta) : 0;

    const eg = fpGetTable_(FP_NAMED_RANGES.EGRESOS);
    const values = eg.values || [];
    const baseRow = eg.range.getRow(); // header row
    const baseCol = eg.range.getColumn();
    const maxRow = baseRow + eg.range.getNumRows() - 1;

    const out = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i] || [];
      const fechaCell = row[0];
      const categoria = fpTrim_(row[1]);
      const descripcion = fpTrim_(row[2]);
      const monto = fpToNumber_(row[3], 0);

      // fila vacía
      if (!fechaCell && !categoria && !descripcion && !monto) continue;

      const dia = fpDiaStrFromCell_(fechaCell);
      const dk = diaKey_(dia);
      if (!dk) continue;
      if (desdeKey && dk < desdeKey) continue;
      if (hastaKey && dk > hastaKey) continue;

      const sheetRow = baseRow + i;
      // sanity: mantener dentro del rango EGRESOS
      if (sheetRow < baseRow + 1 || sheetRow > maxRow) continue;

      out.push({
        Row: sheetRow,
        Col: baseCol,
        Fecha: dia,
        Categoria: categoria,
        Descripcion: descripcion,
        Monto: Math.round(monto * 100) / 100,
      });
    }

    out.sort((a, b) => {
      const ak = diaKey_(a.Fecha);
      const bk = diaKey_(b.Fecha);
      if (bk !== ak) return bk - ak;
      // fallback: filas más nuevas primero
      return (b.Row || 0) - (a.Row || 0);
    });

    return fpOk_('OK', out.slice(0, limit));
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * deleteEgreso(sheetRow):
 * - Limpia el contenido de una fila dentro del rango EGRESOS (no borra la fila física).
 */
function deleteEgreso(sheetRow) {
  try {
    const r = Math.floor(fpToNumber_(sheetRow, 0));
    if (!r) return fpFail_('Fila inválida.');

    const eg = fpGetTable_(FP_NAMED_RANGES.EGRESOS);
    const startRow = eg.range.getRow() + 1; // primera fila de datos
    const endRow = eg.range.getRow() + eg.range.getNumRows() - 1;
    if (r < startRow || r > endRow) return fpFail_('La fila no pertenece a EGRESOS.');

    const sh = eg.range.getSheet();
    sh.getRange(r, eg.range.getColumn(), 1, eg.range.getNumColumns()).clearContent();
    refreshReportes();
    return fpOk_('Egreso eliminado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function fpTitleCase_(s) {
  const cleaned = fpTrim_(s).replace(/\s{2,}/g, ' ');
  if (!cleaned) return '';
  return cleaned.split(' ').map(w => {
    const ww = fpTrim_(w);
    if (!ww) return '';
    // maneja guiones/apóstrofes
    const parts = ww.split(/([-’'])/);
    return parts.map(p => {
      if (p === '-' || p === '\'' || p === '’') return p;
      const low = String(p).toLowerCase();
      return low.charAt(0).toUpperCase() + low.slice(1);
    }).join('');
  }).join(' ');
}

function getEgresoBootstrap() {
  try {
    const out = { categorias: [] };

    // 1) Config opcional
    const cfg = getConfig('EGRESO_CATEGORIAS');
    let cfgCats = [];
    if (Array.isArray(cfg)) cfgCats = cfg;
    else if (typeof cfg === 'string' && cfg) cfgCats = cfg.split(',').map(fpTrim_).filter(Boolean);
    cfgCats = cfgCats.map(c => fpTitleCase_(fpTrim_(c))).filter(Boolean);

    // 2) Historial (tabla EGRESOS)
    const histSet = new Set();
    try {
      const e = fpGetTable_(FP_NAMED_RANGES.EGRESOS).values;
      for (let i = 1; i < e.length; i++) {
        const c = fpTitleCase_(fpTrim_(e[i][1]));
        if (c) histSet.add(c);
      }
    } catch (e) {}

    // Merge + sort
    const merged = Array.from(new Set([].concat(cfgCats, Array.from(histSet))));
    merged.sort((a, b) => a.localeCompare(b));
    out.categorias = merged.slice(0, 200);

    return fpOk_('OK', out);
  } catch (e) {
    return fpOk_('OK', { categorias: [] });
  }
}

/** =========================
 *  Imágenes (Drive)
 *  ========================= */

/**
 * uploadImagen(blob, nombre):
 * - crea carpeta FinanzasPollos/Productos si no existe
 * - sube el archivo
 * - retorna URL del archivo (Drive)
 *
 * Nota importante sobre HTML Service:
 * - Para subir archivos desde un modal, lo más confiable es enviar un <form> completo
 *   y en el servidor leer form.myFile como blob.
 * - Por eso se incluye uploadImagenForm(form, nombre) como wrapper.
 */
function uploadImagen(blob, nombre) {
  try {
    if (!blob) return fpFail_('No se recibió archivo.');
    const fileName = fpTrim_(nombre) || ('producto_' + new Date().getTime());

    const root = fpEnsureDriveFolder_('FinanzasPollos');
    const prodFolder = fpEnsureDriveFolder_('Productos', root);

    const file = prodFolder.createFile(blob).setName(fileName);
    // Hacemos accesible por link (recomendado para mostrar imágenes en Sheets/HTML)
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {
      // Si el dominio restringe sharing, igual devolvemos la URL de Drive.
    }
    const url = DriveApp.getFileById(file.getId()).getUrl();
    return fpOk_('Imagen subida', { url: url, fileId: file.getId() });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function uploadImagenForm(formObject, nombre) {
  try {
    if (!formObject || !formObject.myFile) return fpFail_('Formulario inválido o sin archivo.');
    return uploadImagen(formObject.myFile, nombre);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function uploadComprobante(blob, nombre) {
  try {
    if (!blob) return fpFail_('No se recibió archivo.');
    const fileName = fpTrim_(nombre) || ('comprobante_' + new Date().getTime());

    const root = fpEnsureDriveFolder_('FinanzasPollos');
    const folder = fpEnsureDriveFolder_('Comprobantes', root);

    const file = folder.createFile(blob).setName(fileName);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {
      // Si el dominio restringe sharing, igual devolvemos la URL de Drive.
    }
    const url = DriveApp.getFileById(file.getId()).getUrl();
    return fpOk_('Comprobante subido', { url: url, fileId: file.getId() });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function uploadComprobanteForm(formObject) {
  try {
    if (!formObject || !formObject.myFile) return fpFail_('Formulario inválido o sin archivo.');
    // IMPORTANTE (HtmlService): forms con file input deben ser el ÚNICO parámetro.
    // Si necesitamos un nombre, lo pasamos como <input type="hidden" name="fileName"> dentro del form.
    const nombre = fpTrim_(formObject.fileName) || '';
    // Subimos a Drive y devolvemos la URL. La persistencia en la hoja "Comprobantes"
    // se realiza al guardar la venta (registrarVenta), no al subir el archivo.
    return uploadComprobante(formObject.myFile, nombre);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function fpEnsureDriveFolder_(folderName, parentFolder) {
  const name = fpTrim_(folderName);
  const it = parentFolder ? parentFolder.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parentFolder ? parentFolder.createFolder(name) : DriveApp.createFolder(name);
}

/** =========================
 *  Reportes internos (hoja oculta con fórmulas)
 *  ========================= */

/**
 * refreshReportes():
 * - Crea/asegura hoja "Reportes" y la oculta
 * - Escribe fórmulas tipo "DataStudio-like" para:
 *   - ventas del día por forma de pago
 *   - ventas del mes por forma de pago
 *   - ingresos por producto
 *   - egresos mensuales
 *   - balance (ingresos - egresos)
 *
 * Los dashboards y modales pueden leer estos rangos (rápido) o recalcular.
 */
function refreshReportes() {
  try {
    const ss = fpSs_();
    let sh = ss.getSheetByName(FP_SHEETS.REPORTES);
    if (!sh) sh = ss.insertSheet(FP_SHEETS.REPORTES);
    sh.hideSheet();

    // Layout básico
    sh.getRange(1, 1, 1, 6).setValues([['Avícola Baccaro - Reportes internos', '', '', '', '', '']]);
    sh.getRange(2, 1, 1, 6).setValues([['Última actualización', new Date(), '', '', '', '']]);

    // Bloques y rangos auxiliares
    // Ventas del día por pago (A4:B??)
    sh.getRange(4, 1, 1, 2).setValues([['Ventas del día por Forma de pago', 'Total']]);
    sh.getRange(5, 1).setFormula(
      '=IFERROR(' +
        'QUERY(PAGOS,"select Col6, sum(Col7) where Col1 = \'"&TEXT(TODAY(),"dd/MM/yyyy")&"\' group by Col6 label sum(Col7) \'\'",1),' +
        'IFERROR(QUERY(VENTAS,"select Col8, sum(Col9) where Col1 = \'"&TEXT(TODAY(),"dd/MM/yyyy")&"\' group by Col8 label sum(Col9) \'\'",1),{"Sin datos",0})' +
      ')'
    );

    // Ventas del mes por pago (D4:E??)
    sh.getRange(4, 4, 1, 2).setValues([['Ventas del mes por Forma de pago', 'Total']]);
    // Filtra por mes/año usando MID sobre "dd/MM/yyyy" -> desde 4, largo 7 => "MM/yyyy"
    sh.getRange(5, 4).setFormula(
      '=IFERROR(' +
        'QUERY({MID(INDEX(PAGOS,0,1),4,7),INDEX(PAGOS,0,6),INDEX(PAGOS,0,7)},"select Col2, sum(Col3) where Col1 = \'"&TEXT(TODAY(),"MM/yyyy")&"\' group by Col2 label sum(Col3) \'\'",1),' +
        'IFERROR(QUERY({MID(INDEX(VENTAS,0,1),4,7),INDEX(VENTAS,0,8),INDEX(VENTAS,0,9)},"select Col2, sum(Col3) where Col1 = \'"&TEXT(TODAY(),"MM/yyyy")&"\' group by Col2 label sum(Col3) \'\'",1),{"Sin datos",0})' +
      ')'
    );

    // Ingresos por producto (A16:B??)
    sh.getRange(15, 1, 1, 2).setValues([['Ingresos por ProductoID', 'Ingreso']]);
    sh.getRange(16, 1).setFormula(
      '=IFERROR(QUERY(VENTAS,"select Col5, sum(Col9) where Col5 is not null group by Col5 label sum(Col9) \'\'",1),{"Sin datos",0})'
    );

    // Egresos mensuales (D16:E??)
    sh.getRange(15, 4, 1, 2).setValues([['Egresos por Mes (MM/yyyy)', 'Egreso']]);
    // Genera clave mes con TEXT(Fecha,"MM/yyyy") y agrupa.
    // Nota: EGRESOS!Fecha debe ser Date o texto parseable; si es texto, la fórmula puede no interpretar.
    sh.getRange(16, 4).setFormula(
      '=IFERROR(QUERY({IF(ROW(INDEX(EGRESOS,0,1))=1,"Mes",TEXT(INDEX(EGRESOS,0,1),"MM/yyyy")),IF(ROW(INDEX(EGRESOS,0,4))=1,"Monto",INDEX(EGRESOS,0,4))},"select Col1, sum(Col2) where Col1 is not null and Col1 <> \'Mes\' group by Col1 label sum(Col2) \'\'",1),{"Sin datos",0})'
    );

    // Balance (A28:C28)
    sh.getRange(27, 1, 1, 3).setValues([['Ingresos del mes', 'Egresos del mes', 'Balance']]);
    // SUMIF sobre los resultados anteriores (ventas mes por pago y egresos por mes)
    sh.getRange(28, 1).setFormula('=IFERROR(SUM(OFFSET($D$5,0,1,50,1)),0)'); // suma columna Total del bloque ventas mes
    sh.getRange(28, 2).setFormula('=IFERROR(SUMIF($D$16:$D$200,TEXT(TODAY(),"MM/yyyy"),$E$16:$E$200),0)');
    sh.getRange(28, 3).setFormula('=A28-B28');

    // Definir named ranges auxiliares para lectura rápida
    // Para rangos auxiliares, definimos named ranges apuntando a bloques específicos.
    // Ventas día (A4:B64) incluye header del bloque en fila 4 y resultados desde fila 5.
    try { ss.removeNamedRange(FP_NAMED_RANGES.R_VENTAS_DIA_PAGO); } catch (e) {}
    ss.setNamedRange(FP_NAMED_RANGES.R_VENTAS_DIA_PAGO, sh.getRange(4, 1, 61, 2));

    // Ventas mes (D4:E64)
    try { ss.removeNamedRange(FP_NAMED_RANGES.R_VENTAS_MES_PAGO); } catch (e) {}
    ss.setNamedRange(FP_NAMED_RANGES.R_VENTAS_MES_PAGO, sh.getRange(4, 4, 61, 2));

    // Ingresos por producto (A15:B135) incluye header en 15 y resultados desde 16.
    try { ss.removeNamedRange(FP_NAMED_RANGES.R_INGRESOS_PRODUCTO); } catch (e) {}
    ss.setNamedRange(FP_NAMED_RANGES.R_INGRESOS_PRODUCTO, sh.getRange(15, 1, 121, 2));

    // Egresos por mes (D15:E135)
    try { ss.removeNamedRange(FP_NAMED_RANGES.R_EGRESOS_MES); } catch (e) {}
    ss.setNamedRange(FP_NAMED_RANGES.R_EGRESOS_MES, sh.getRange(15, 4, 121, 2));

    // Balance (A27:C28) incluye header y fila de valores
    try { ss.removeNamedRange(FP_NAMED_RANGES.R_BALANCE); } catch (e) {}
    ss.setNamedRange(FP_NAMED_RANGES.R_BALANCE, sh.getRange(27, 1, 2, 3));

    SpreadsheetApp.flush();
    return fpOk_('Reportes refrescados');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Snapshot de reportes para el modal Reportes (tablas simples).
 * Lee rangos auxiliares (named ranges) y devuelve arrays listos para Google Charts Table.
 */
function getReportesSnapshot() {
  try {
    // Para UX estable y para evitar problemas de rangos/fórmulas/locale,
    // este snapshot se calcula DIRECTO desde las tablas (named ranges) y devuelve 0 si no hay datos.
    return fpOk_('OK', fpComputeReportesSnapshot_());
  } catch (e) {
    // Nunca fallamos: degradamos a snapshot por defecto.
    return fpOk_('OK', fpDefaultReportesSnapshot_());
  }
}

/**
 * Snapshot por defecto (sin datos).
 * Formato 2D para google.visualization.arrayToDataTable().
 */
function fpDefaultReportesSnapshot_() {
  return {
    ventasDia: [
      ['Forma de pago', 'Total'],
      ['Sin datos', 0],
    ],
    ventasMes: [
      ['Forma de pago', 'Total'],
      ['Sin datos', 0],
    ],
    ventasTipoDia: [
      ['Tipo de venta', 'Total'],
      ['Sin datos', 0],
    ],
    ventasTipoMes: [
      ['Tipo de venta', 'Total'],
      ['Sin datos', 0],
    ],
    ingresosProducto: [
      ['Producto', 'Ingreso'],
      ['Sin datos', 0],
    ],
    egresosMes: [
      ['Mes', 'Egreso'],
      ['Sin datos', 0],
    ],
    egresosCategoriaMes: [
      ['Categoría', 'Egreso (mes)'],
      ['Sin datos', 0],
    ],
    stockSin: [
      ['Producto', 'Kg'],
      ['Sin datos', 0],
    ],
    stockBajo: [
      ['Producto', 'Kg'],
      ['Sin datos', 0],
    ],
    stockLowThreshold: 5,
    balance: [
      ['Ingresos del mes', 'Egresos del mes', 'Balance'],
      [0, 0, 0],
    ],
  };
}

/**
 * Cálculo directo de reportes (sin depender de fórmulas).
 * Devuelve tablas 2D para Google Charts Table.
 */
function fpComputeReportesSnapshot_() {
  const today = fpNowDay_();               // dd/MM/yyyy (texto)
  const monthKey = today.substring(3, 10); // MM/yyyy

  // Umbral configurable para "stock bajo"
  let stockLowThreshold = 5;
  try {
    const cfg = getConfig('STOCK_LOW_THRESHOLD');
    const n = Number(cfg);
    if (Number.isFinite(n) && n >= 0) stockLowThreshold = n; // puede ser decimal (Kg)
  } catch (e) {}

  // Cache de productos: id -> nombre (para mostrar reportes más legibles)
  const prodNameById = new Map();
  const prodNameByIdLower = new Map();
  const prodNameByUuid = new Map(); // uuid (sin prefijo) -> nombre
  try {
    const p = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS).values;
    for (let i = 1; i < p.length; i++) {
      const id = fpTrim_(p[i][0]);
      if (!id) continue;
      const nombre = fpTrim_(p[i][1]);
      if (nombre) {
        prodNameById.set(id, nombre);
        prodNameByIdLower.set(id.toLowerCase(), nombre);
        const idx = id.indexOf('_');
        if (idx >= 0 && idx < id.length - 1) {
          const uuid = id.substring(idx + 1);
          if (uuid) prodNameByUuid.set(uuid.toLowerCase(), nombre);
        }
      }
    }
  } catch (e) {}

  // Mapas
  const ventasDiaPago = new Map();  // formaPago -> total
  const ventasMesPago = new Map();  // formaPago -> total
  const ventasDiaTipo = new Map(); // minorista/mayorista/especial -> total
  const ventasMesTipo = new Map(); // minorista/mayorista/especial -> total
  const ingresosProd = new Map();   // productoId -> total
  const egresosPorMes = new Map();  // MM/yyyy -> total
  const egresosPorCategoriaMes = new Map(); // categoria -> total (mes actual)

  let ingresosMesTotal = 0;

  // Ventas por forma de pago:
  // - Preferimos PAGOS (pago mixto)
  // - Fallback: VENTAS legacy (FormaPago única por venta)
  let ingresosFromVentasForMonth = 0;
  try {
    const p = fpGetTable_(FP_NAMED_RANGES.PAGOS).values;
    for (let i = 1; i < p.length; i++) {
      const dia = fpDiaStrFromCell_(p[i][0]);
      if (!dia) continue;
      const formaPago = fpTrim_(p[i][5]) || 'Sin especificar';
      const monto = fpToNumber_(p[i][6], 0);

      if (dia === today) {
        ventasDiaPago.set(formaPago, (ventasDiaPago.get(formaPago) || 0) + monto);
      }
      const mk = dia.substring(3, 10);
      if (mk === monthKey) {
        ventasMesPago.set(formaPago, (ventasMesPago.get(formaPago) || 0) + monto);
        ingresosMesTotal += monto;
      }
    }
  } catch (e) {
    // Fallback a legacy
    try {
      const v = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
      for (let i = 1; i < v.length; i++) {
        const dia = fpDiaStrFromCell_(v[i][0]);
        if (!dia) continue;
        const formaPago = fpTrim_(v[i][7]) || 'Sin especificar';
        const total = fpToNumber_(v[i][8], 0);

        if (dia === today) {
          ventasDiaPago.set(formaPago, (ventasDiaPago.get(formaPago) || 0) + total);
        }
        const mk = dia.substring(3, 10);
        if (mk === monthKey) {
          ventasMesPago.set(formaPago, (ventasMesPago.get(formaPago) || 0) + total);
          ingresosMesTotal += total;
        }
      }
    } catch (e2) {}
  }

  // Ingresos por producto + ingresos del mes (siempre desde VENTAS - ítems)
  try {
    const v = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
    for (let i = 1; i < v.length; i++) {
      const dia = fpDiaStrFromCell_(v[i][0]);
      if (!dia) continue;
      const total = fpToNumber_(v[i][8], 0);
      const prodId = fpTrim_(v[i][4]) || 'Sin producto';

      ingresosProd.set(prodId, (ingresosProd.get(prodId) || 0) + total);

      const tier = fpNormalizePriceTier_(v[i][10] ?? '');
      const tierLabel = (tier === 'especial') ? 'Especial' : (tier === 'mayorista' ? 'Mayorista' : 'Minorista');
      if (dia === today) ventasDiaTipo.set(tierLabel, (ventasDiaTipo.get(tierLabel) || 0) + total);

      const mk = dia.substring(3, 10);
      if (mk === monthKey) {
        ingresosFromVentasForMonth += total;
        ventasMesTipo.set(tierLabel, (ventasMesTipo.get(tierLabel) || 0) + total);
      }
    }
  } catch (e) {}

  // Si hay pago mixto, ingresosMesTotal (por pagos) debería coincidir con ingresosFromVentasForMonth.
  // Para evitar inconsistencias si el usuario aún no tiene PAGOS, usamos el mayor de ambos.
  if (ingresosFromVentasForMonth > ingresosMesTotal) ingresosMesTotal = ingresosFromVentasForMonth;

  // Egresos
  let egresosMesTotal = 0;
  try {
    const e = fpGetTable_(FP_NAMED_RANGES.EGRESOS).values;
    for (let i = 1; i < e.length; i++) {
      const fecha = e[i][0];
      if (!fecha) continue;
      let mk = '';
      if (fecha instanceof Date) {
        mk = fpMonthKey_(fecha);
      } else {
        const s = fpTrim_(fecha);
        if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) mk = s.substring(3, 10);
        else if (/^\d{2}\/\d{4}$/.test(s)) mk = s; // ya viene MM/yyyy
      }
      if (!mk) continue;

      const monto = fpToNumber_(e[i][3], 0);
      egresosPorMes.set(mk, (egresosPorMes.get(mk) || 0) + monto);
      if (mk === monthKey) {
        egresosMesTotal += monto;
        const cat = fpTitleCase_(fpTrim_(e[i][1])) || 'Sin categoría';
        egresosPorCategoriaMes.set(cat, (egresosPorCategoriaMes.get(cat) || 0) + monto);
      }
    }
  } catch (e) {
    // Si no existe EGRESOS aún, se mantiene en 0
  }

  // Control de stock (global)
  const sinStock = [];
  const stockBajo = [];
  try {
    const pt = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const p = pt.values;
    for (let i = 1; i < p.length; i++) {
      const row = p[i];
      const id = fpTrim_(row[0]);
      if (!id) continue;
      const nombre = fpTrim_(row[1]) || id;
      const stock = fpToNumber_(fpGetByHeader_(pt, row, 'Stock', 5), 0);
      if (stock <= 0) sinStock.push([nombre, 0]);
      else if (stockLowThreshold > 0 && stock <= stockLowThreshold) stockBajo.push([nombre, stock]);
    }
  } catch (e) {}

  sinStock.sort((a, b) => a[1] - b[1] || String(a[0]).localeCompare(String(b[0])));
  stockBajo.sort((a, b) => a[1] - b[1] || String(a[0]).localeCompare(String(b[0])));

  // Tablas 2D
  const ventasDia = [['Forma de pago', 'Total']];
  if (ventasDiaPago.size) {
    Array.from(ventasDiaPago.entries())
      .sort((a, b) => b[1] - a[1])
      .forEach(([fp, tot]) => ventasDia.push([fp, tot]));
  } else {
    ventasDia.push(['Sin datos', 0]);
  }

  const ventasMes = [['Forma de pago', 'Total']];
  if (ventasMesPago.size) {
    Array.from(ventasMesPago.entries())
      .sort((a, b) => b[1] - a[1])
      .forEach(([fp, tot]) => ventasMes.push([fp, tot]));
  } else {
    ventasMes.push(['Sin datos', 0]);
  }

  const ventasTipoDia = [['Tipo de venta', 'Total']];
  if (ventasDiaTipo.size) {
    // Orden fijo: Minorista, Mayorista, Especial
    const order = ['Minorista', 'Mayorista', 'Especial'];
    order.forEach(k => {
      if (ventasDiaTipo.has(k)) ventasTipoDia.push([k, ventasDiaTipo.get(k)]);
    });
    Array.from(ventasDiaTipo.entries()).forEach(([k, v]) => {
      if (!order.includes(k)) ventasTipoDia.push([k, v]);
    });
  } else {
    ventasTipoDia.push(['Sin datos', 0]);
  }

  const ventasTipoMes = [['Tipo de venta', 'Total']];
  if (ventasMesTipo.size) {
    const order = ['Minorista', 'Mayorista', 'Especial'];
    order.forEach(k => {
      if (ventasMesTipo.has(k)) ventasTipoMes.push([k, ventasMesTipo.get(k)]);
    });
    Array.from(ventasMesTipo.entries()).forEach(([k, v]) => {
      if (!order.includes(k)) ventasTipoMes.push([k, v]);
    });
  } else {
    ventasTipoMes.push(['Sin datos', 0]);
  }

  const ingresosProducto = [['Producto', 'Ingreso']];
  if (ingresosProd.size) {
    Array.from(ingresosProd.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, 100)
      .forEach(([pid, tot]) => {
        let display = pid;
        if (pid === 'Sin producto') {
          display = 'Sin producto';
        } else {
          const key = fpTrim_(pid);
          const low = key.toLowerCase();
          const idx = low.indexOf('_');
          const uuid = (idx >= 0 && idx < low.length - 1) ? low.substring(idx + 1) : '';
          display =
            prodNameById.get(key) ||
            prodNameByIdLower.get(low) ||
            (uuid ? prodNameByUuid.get(uuid) : '') ||
            key;
        }
        ingresosProducto.push([display, tot]);
      });
  } else {
    ingresosProducto.push(['Sin datos', 0]);
  }

  const egresosMes = [['Mes', 'Egreso']];
  if (egresosPorMes.size) {
    Array.from(egresosPorMes.entries())
      .sort((a, b) => {
        const pa = a[0].split('/');
        const pb = b[0].split('/');
        const da = new Date(Number(pa[1]), Number(pa[0]) - 1, 1).getTime();
        const db = new Date(Number(pb[1]), Number(pb[0]) - 1, 1).getTime();
        return da - db;
      })
      .forEach(([mk, tot]) => egresosMes.push([mk, tot]));
  } else {
    egresosMes.push(['Sin datos', 0]);
  }

  const egresosCategoriaMes = [['Categoría', 'Egreso (mes)']];
  if (egresosPorCategoriaMes.size) {
    Array.from(egresosPorCategoriaMes.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, 50)
      .forEach(([cat, tot]) => egresosCategoriaMes.push([cat, tot]));
  } else {
    egresosCategoriaMes.push(['Sin datos', 0]);
  }

  const stockSin = [['Producto', 'Kg']];
  if (sinStock.length) stockSin.push(...sinStock.slice(0, 200));
  else stockSin.push(['Sin datos', 0]);

  const stockBajoTbl = [['Producto', 'Kg']];
  if (stockBajo.length) stockBajoTbl.push(...stockBajo.slice(0, 200));
  else stockBajoTbl.push(['Sin datos', 0]);

  const balance = [
    ['Ingresos del mes', 'Egresos del mes', 'Balance'],
    [ingresosMesTotal, egresosMesTotal, ingresosMesTotal - egresosMesTotal],
  ];

  return {
    ventasDia,
    ventasMes,
    ventasTipoDia,
    ventasTipoMes,
    ingresosProducto,
    egresosMes,
    egresosCategoriaMes,
    stockSin,
    stockBajo: stockBajoTbl,
    stockLowThreshold,
    balance
  };
}

/**
 * Normaliza un valor de celda (Date o string) a "dd/MM/yyyy".
 * Retorna '' si no puede interpretarlo.
 */
function fpDiaStrFromCell_(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, fpTz_(), 'dd/MM/yyyy');
  }
  const s = fpTrim_(value);
  if (!s) return '';
  // Caso común: ya está en dd/MM/yyyy
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;
  // ISO (yyyy-mm-dd...) -> dd/MM/yyyy
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return `${m[3]}/${m[2]}/${m[1]}`;
  return '';
}
