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
  COMPRAS: 'Compras',
  CUENTA_CORRIENTE: 'Cuenta corriente',
  CONFIG: 'Configuración',
  REPORTES: 'Reportes',
  COMPROBANTES: 'Comprobantes',
  AUDIT_LOG: 'AuditLog',
});

const FP_NAMED_RANGES = Object.freeze({
  PRODUCTOS: 'PRODUCTOS',
  CLIENTES: 'CLIENTES',
  VENDEDORES: 'VENDEDORES',
  VEHICULOS: 'VEHICULOS',
  VENTAS: 'VENTAS',
  PAGOS: 'PAGOS',
  EGRESOS: 'EGRESOS',
  COMPRAS: 'COMPRAS',
  CUENTA_CORRIENTE: 'CUENTA_CORRIENTE',
  CONFIG: 'CONFIG',
  AUDIT_LOG: 'AUDIT_LOG',
  // Rangos auxiliares (no obligatorios por la especificación, pero ayudan a mantener consistencia)
  R_VENTAS_DIA_PAGO: 'R_VENTAS_DIA_PAGO',
  R_VENTAS_MES_PAGO: 'R_VENTAS_MES_PAGO',
  R_INGRESOS_PRODUCTO: 'R_INGRESOS_PRODUCTO',
  R_EGRESOS_MES: 'R_EGRESOS_MES',
  R_BALANCE: 'R_BALANCE',
});

const FP_HEADERS = Object.freeze({
  // Productos: lista de precios (5 niveles)
  PRODUCTOS: ['ID', 'Nombre', 'PrecioEspecial', 'PrecioMayorista', 'PrecioMinorista', 'PrecioLista', 'PrecioNuevaLista', 'Stock', 'deleted_at'],
  // Clientes: solo ID + Nombre (sin tipo ni descuentos).
  CLIENTES: ['ID', 'Nombre', 'deleted_at'],
  // Repartidores (antes: Vendedores). Ya no se usa Email.
  VENDEDORES: ['ID', 'Nombre', 'deleted_at'],
  VEHICULOS: ['ID', 'Placa', 'Modelo', 'VendedorID', 'deleted_at'],
  // Nota: VentaID se agrega al final para mantener compatibilidad con índices existentes (FormaPago=Col8, Total=Col9).
  // Se eliminó la columna "DescuentoAplicado" (ya no se persiste).
  VENTAS: ['Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'VehículoID', 'ClienteID', 'ProductoID', 'Cantidad', 'PrecioUnitario', 'FormaPago', 'Total', 'VentaID', 'ListaPrecio'],
  // Pagos de una venta (permite pago mixto).
  // FormaPago y Monto son los campos clave para agregaciones.
  PAGOS: ['Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'VentaID', 'ClienteID', 'VehículoID', 'FormaPago', 'Monto', 'ComprobanteURL'],
  EGRESOS: ['Fecha', 'Categoría', 'Descripción', 'Monto'],
  // Compras de mercadería (1 fila = 1 ingreso de stock de un producto)
  // - Impacta stock en PRODUCTOS
  // - Genera egreso automático con categoría "Compra mercadería"
  COMPRAS: ['CompraID', 'FechaHora', 'Día (dd/MM/yyyy)', 'ProductoID', 'Producto', 'Kg', 'CostoKg', 'Total', 'Proveedor', 'Descripción', 'EgresoRow'],
  // Movimientos de cuenta corriente:
  // - Monto > 0 => deuda (VENTA)
  // - Monto < 0 => pago (COBRO)
  CUENTA_CORRIENTE: ['Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'ClienteID', 'Tipo', 'RefID', 'Descripción', 'Monto', 'MovimientoID'],
  CONFIG: ['Clave', 'Valor'],
  COMPROBANTES: ['FechaHora', 'Día (dd/MM/yyyy)', 'Hora (HH:mm:ss)', 'VehículoID', 'ClienteID', 'ProductoID', 'FormaPago', 'Total', 'ComprobanteURL', 'Email'],
  AUDIT_LOG: ['FechaHora', 'Entidad', 'EntityId', 'Accion', 'Usuario', 'Detalle'],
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
  COMPRAS_ROWS: 20000,
  CUENTA_CORRIENTE_ROWS: 20000,
  CONFIG_ROWS: 200,
  AUDIT_LOG_ROWS: 20000,
});

const FP_DEFAULT_CONFIG = Object.freeze({
  ADMIN_EMAIL: '',
  WEBAPP_URL: '',
  PAYMENT_METHODS: JSON.stringify(['Efectivo', 'Mercado Pago', 'Cheque', 'Cuenta corriente']),
  MOBILE_ALLOWED_EMAILS: '',
  // Permite vender aunque el stock quede negativo. Útil cuando se carga la mercadería al final del día.
  ALLOW_NEGATIVE_STOCK: '1',
});

// Lista de precios soportada (valor canónico para frontend/backend)
const FP_PRICE_TIERS = Object.freeze(['minorista', 'mayorista', 'especial', 'lista', 'nueva_lista']);

function fpNormalizePriceTier_(raw) {
  const s = String(raw ?? '').trim().toLowerCase();
  if (!s) return 'minorista';
  if (s === 'minorista') return 'minorista';
  if (s === 'mayorista') return 'mayorista';
  if (s === 'especial') return 'especial';
  if (s === 'lista') return 'lista';
  if (s === 'nueva_lista') return 'nueva_lista';
  // tolerancias
  if (s === 'normal') return 'minorista';
  const s2 = s.replace(/\s+/g, '');
  if (s2 === 'preciodelista' || s2 === 'precio_lista' || s2 === 'preciolista') return 'lista';
  if (s2 === 'nuevalista' || s2 === 'precio_nueva_lista' || s2 === 'precionuevalista') return 'nueva_lista';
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

function fpRound2_(n) {
  const x = Number(n);
  return Number.isFinite(x) ? (Math.round(x * 100) / 100) : 0;
}

 /**
 * Stock en kg desde fila de tabla Productos: lectura canónica a 2 decimales (evita residuos float desde Sheets/JSON).
 * @param {{headers?:string[]}} table resultado de fpGetTable_(PRODUCTOS)
 * @param {*[]} row fila de valores
 * @param {number} [stockColIdx] índice 0-based de columna Stock (si ya se calculó fuera)
 */
function fpReadStockKg_(table, row, stockColIdx) {
  const fb = (typeof stockColIdx === 'number' && stockColIdx >= 0)
    ? stockColIdx
    : ((table.headers || []).length ? (table.headers.length - 1) : 6);
  return fpRound2_(fpToNumber_(fpGetByHeader_(table, row, 'Stock', fb), 0));
}

/** Stock en kg antes de persistir o exponer en API (siempre 2 decimales). */
function fpNormStockKg_(n) {
  return fpRound2_(fpToNumber_(n, 0));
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

function fpGetBoolConfig_(key, defaultValue) {
  const raw = getConfig(key);
  if (raw === '' || raw === null || typeof raw === 'undefined') return !!defaultValue;
  if (typeof raw === 'boolean') return raw;
  if (typeof raw === 'number') return raw !== 0;
  const s = String(raw).trim().toLowerCase();
  if (!s) return !!defaultValue;
  if (['1', 'true', 't', 'yes', 'y', 'si', 'sí', 'on'].includes(s)) return true;
  if (['0', 'false', 'f', 'no', 'n', 'off'].includes(s)) return false;
  return !!defaultValue;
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
    .addItem('Registrar Compra (mercadería)', 'openCompraForm')
    .addItem('Ver ventas', 'openVentasModal')
    .addItem('Ver egresos', 'openEgresosModal')
    .addItem('Ver compras', 'openComprasModal')
    .addItem('Link de ventas', 'openMobileLinkModal')
    .addSeparator()
    .addItem('Comprobantes MP', 'openComprobantesMpModal')
    .addSeparator()
    .addItem('Cuenta corriente', 'openCuentaCorrienteModal')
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
    fpMigrateAddDeletedAtColumn_(shVehiculos);
    const shVentas = fpEnsureSheet_(ss, FP_SHEETS.VENTAS, FP_HEADERS.VENTAS);
    const shPagos = fpEnsureSheet_(ss, FP_SHEETS.PAGOS, FP_HEADERS.PAGOS);
    const shEgresos = fpEnsureSheet_(ss, FP_SHEETS.EGRESOS, FP_HEADERS.EGRESOS);
    const shCompras = fpEnsureSheet_(ss, FP_SHEETS.COMPRAS, FP_HEADERS.COMPRAS);
    const shCc = fpEnsureSheet_(ss, FP_SHEETS.CUENTA_CORRIENTE, FP_HEADERS.CUENTA_CORRIENTE);
    const shConfig = fpEnsureSheet_(ss, FP_SHEETS.CONFIG, FP_HEADERS.CONFIG);
    // Hoja auxiliar para comprobantes (no requiere named range)
    fpEnsureSheet_(ss, FP_SHEETS.COMPROBANTES, FP_HEADERS.COMPROBANTES);
    fpEnsureSheet_(ss, FP_SHEETS.AUDIT_LOG, FP_HEADERS.AUDIT_LOG);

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
    fpSetNamedRange_(ss, FP_NAMED_RANGES.COMPRAS, shCompras, FP_TABLE_SIZES.COMPRAS_ROWS, FP_HEADERS.COMPRAS.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.CUENTA_CORRIENTE, shCc, FP_TABLE_SIZES.CUENTA_CORRIENTE_ROWS, FP_HEADERS.CUENTA_CORRIENTE.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.CONFIG, shConfig, FP_TABLE_SIZES.CONFIG_ROWS, FP_HEADERS.CONFIG.length);
    fpSetNamedRange_(ss, FP_NAMED_RANGES.AUDIT_LOG, ss.getSheetByName(FP_SHEETS.AUDIT_LOG), FP_TABLE_SIZES.AUDIT_LOG_ROWS, FP_HEADERS.AUDIT_LOG.length);

    // 3) Defaults de Config
    fpEnsureDefaultConfig_();

    // 4) Migración de Ventas antiguas (Fecha -> Día+Hora)
    fpMigrateVentasFechaToDiaHora_();
    // 4.1) Migración: eliminar columna legacy "DescuentoAplicado" en Ventas
    fpMigrateVentasRemoveDescuentoAplicado_();

    // 5) Validaciones mínimas (FormaPago)
    fpValidatePaymentMethods_();
    // Asegura que exista el método "Cuenta corriente" (sin pisar config del usuario)
    try { fpEnsurePaymentMethod_('Cuenta corriente'); } catch (e) {}

    // 5.1) Normalización: si existen filas creadas manualmente sin ID, generamos IDs automáticamente
    fpEnsureMasterIds_();

    // 5.2) Auto-expansión de named ranges si hay datos por debajo del tamaño actual
    // (evita que la Web‑App vea "listas vacías" cuando el usuario pegó datos más abajo)
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.PRODUCTOS, FP_HEADERS.PRODUCTOS.length, FP_TABLE_SIZES.PRODUCTOS_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.CLIENTES, FP_HEADERS.CLIENTES.length, FP_TABLE_SIZES.CLIENTES_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.VENDEDORES, FP_HEADERS.VENDEDORES.length, FP_TABLE_SIZES.VENDEDORES_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.VEHICULOS, FP_HEADERS.VEHICULOS.length, FP_TABLE_SIZES.VEHICULOS_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.COMPRAS, FP_HEADERS.COMPRAS.length, FP_TABLE_SIZES.COMPRAS_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.CUENTA_CORRIENTE, FP_HEADERS.CUENTA_CORRIENTE.length, FP_TABLE_SIZES.CUENTA_CORRIENTE_ROWS);
    fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.AUDIT_LOG, FP_HEADERS.AUDIT_LOG.length, FP_TABLE_SIZES.AUDIT_LOG_ROWS);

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

function openCuentaCorrienteModal() {
  fpShowModalFromFile_('CuentaCorrienteModal', 'Cuenta corriente', 920, 640);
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
  setIfExists_(FP_SHEETS.COMPRAS, '#FFE8CC');       // naranja suave
  setIfExists_(FP_SHEETS.CONFIG, '#F1F5F9');        // gris
  setIfExists_(FP_SHEETS.REPORTES, '#E0E7FF');      // índigo
  setIfExists_(FP_SHEETS.AUDIT_LOG, '#F1F5F9');        // gris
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
  // Compras: requiredColIdx=3 (ProductoID)
  try { ensure(FP_NAMED_RANGES.COMPRAS, 'COM', 3); } catch (e) {}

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
    fpMigrateAddDeletedAtColumn_(sh);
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
    // Reescribir encabezados A:G (nuevo schema)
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
      // Para no romper comportamiento existente: copiamos el precio viejo a las 5 listas.
      const row = [id, nombre, precio, precio, precio, precio, precio, stock];
      while (row.length < FP_HEADERS.PRODUCTOS.length) row.push('');
      return row.slice(0, FP_HEADERS.PRODUCTOS.length);
    });
    shProductos.getRange(2, 1, newData.length, FP_HEADERS.PRODUCTOS.length).setValues(newData);
  } catch (e) {
    // No bloquea fpInit
  }
}

// Migración suave: si PRODUCTOS tiene 3 listas pero no "PrecioLista", la agregamos antes de Stock.
function fpMigrateProductosAddPrecioLista_(shProductos) {
  try {
    if (!shProductos) return;
    const hdr = shProductos.getRange(1, 1, 1, Math.max(1, shProductos.getLastColumn())).getValues()[0].map(fpTrim_);
    if (hdr.includes('PrecioLista')) return;
    const has3 = hdr.includes('PrecioMinorista') && hdr.includes('PrecioMayorista') && hdr.includes('PrecioEspecial');
    if (!has3) return;
    const idxStock0 = hdr.findIndex(h => h === 'Stock'); // 0-based
    if (idxStock0 < 0) return;

    // Insertar columna antes de Stock
    shProductos.insertColumnBefore(idxStock0 + 1); // insertColumnBefore: 1-based
    shProductos.getRange(1, idxStock0 + 1).setValue('PrecioLista');

    const lastRow = shProductos.getLastRow();
    if (lastRow < 2) return;

    // Copiar valores desde PrecioMinorista
    const hdr2 = shProductos.getRange(1, 1, 1, Math.max(1, shProductos.getLastColumn())).getValues()[0].map(fpTrim_);
    const cPmi = hdr2.findIndex(h => h === 'PrecioMinorista') + 1;
    const cPl = hdr2.findIndex(h => h === 'PrecioLista') + 1;
    if (cPmi <= 0 || cPl <= 0) return;
    const vals = shProductos.getRange(2, cPmi, lastRow - 1, 1).getValues();
    shProductos.getRange(2, cPl, lastRow - 1, 1).setValues(vals);
  } catch (e) {
    // No bloquea fpInit
  }
}

// Migración suave: si PRODUCTOS tiene 4 listas pero no "PrecioNuevaLista", la agregamos antes de Stock.
function fpMigrateProductosAddPrecioNuevaLista_(shProductos) {
  try {
    if (!shProductos) return;
    const hdr = shProductos.getRange(1, 1, 1, Math.max(1, shProductos.getLastColumn())).getValues()[0].map(fpTrim_);
    if (hdr.includes('PrecioNuevaLista')) return;
    const has4 = hdr.includes('PrecioMinorista') && hdr.includes('PrecioMayorista')
      && hdr.includes('PrecioEspecial') && hdr.includes('PrecioLista');
    if (!has4) return;
    const idxStock0 = hdr.findIndex(h => h === 'Stock'); // 0-based
    if (idxStock0 < 0) return;

    // Insertar columna antes de Stock
    shProductos.insertColumnBefore(idxStock0 + 1); // insertColumnBefore: 1-based
    shProductos.getRange(1, idxStock0 + 1).setValue('PrecioNuevaLista');

    const lastRow = shProductos.getLastRow();
    if (lastRow < 2) return;

    // Copiar valores desde PrecioMinorista
    const hdr2 = shProductos.getRange(1, 1, 1, Math.max(1, shProductos.getLastColumn())).getValues()[0].map(fpTrim_);
    const cPmi = hdr2.findIndex(h => h === 'PrecioMinorista') + 1;
    const cPnl = hdr2.findIndex(h => h === 'PrecioNuevaLista') + 1;
    if (cPmi <= 0 || cPnl <= 0) return;
    const vals = shProductos.getRange(2, cPmi, lastRow - 1, 1).getValues();
    shProductos.getRange(2, cPnl, lastRow - 1, 1).setValues(vals);
  } catch (e) {
    // No bloquea fpInit
  }
}

function fpMigrateClientesToNoTipo_(shClientes) {
  // Legacy name kept to avoid breaking references; now migrates CLIENTES to [ID, Nombre] only.
  try {
    if (!shClientes) return;

    // Eliminar columnas legacy si existen
    try { fpRemoveColumnByHeader_(shClientes, 'Descuento%', 20); } catch (e) {}
    try { fpRemoveColumnByHeader_(shClientes, 'Tipo (Normal|Especial)', 20); } catch (e) {}
    try { fpRemoveColumnByHeader_(shClientes, 'Tipo', 20); } catch (e) {}

    const hdr = shClientes.getRange(1, 1, 1, Math.max(1, shClientes.getLastColumn())).getValues()[0].map(fpTrim_);
    const isAlready = (hdr[0] === 'ID' && hdr[1] === 'Nombre');
    if (!isAlready) {
      const lastRow = shClientes.getLastRow();
      const lastCol = Math.max(2, shClientes.getLastColumn());
      const oldData = (lastRow >= 2) ? shClientes.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];

      // Reescribir encabezados (schema nuevo, incl. deleted_at)
      shClientes.getRange(1, 1, 1, FP_HEADERS.CLIENTES.length).setValues([FP_HEADERS.CLIENTES]);
      shClientes.setFrozenRows(1);

      if (oldData.length) {
        const newData = oldData.map((r) => {
          const row = [fpTrim_(r[0]), r[1]];
          while (row.length < FP_HEADERS.CLIENTES.length) row.push('');
          return row.slice(0, FP_HEADERS.CLIENTES.length);
        });
        shClientes.getRange(2, 1, newData.length, FP_HEADERS.CLIENTES.length).setValues(newData);
      }
    } else {
      const lastRow = shClientes.getLastRow();
      const lastCol = Math.max(2, shClientes.getLastColumn());
      if (lastRow >= 2 && lastCol < FP_HEADERS.CLIENTES.length) {
        const oldRows = shClientes.getRange(2, 1, lastRow - 1, lastCol).getValues();
        const newRows = oldRows.map((r) => {
          const row = [];
          for (let c = 0; c < lastCol; c++) row.push(r[c]);
          while (row.length < FP_HEADERS.CLIENTES.length) row.push('');
          return row.slice(0, FP_HEADERS.CLIENTES.length);
        });
        shClientes.getRange(2, 1, newRows.length, FP_HEADERS.CLIENTES.length).setValues(newRows);
      }
      shClientes.getRange(1, 1, 1, FP_HEADERS.CLIENTES.length).setValues([FP_HEADERS.CLIENTES]);
      shClientes.setFrozenRows(1);
    }
  } catch (e) {
    // No bloquea fpInit
  }
}

function fpEnsureProductosSchema_(ss, shProductos) {
  try {
    fpRemoveProductosImagenCol_(shProductos);
    fpMigrateProductosToPriceList_(shProductos);
    fpMigrateProductosAddPrecioLista_(shProductos);
    fpMigrateProductosAddPrecioNuevaLista_(shProductos);
    fpMigrateAddDeletedAtColumn_(shProductos);
    // Asegurar named range con el ancho nuevo
    try { fpSetNamedRange_(ss, FP_NAMED_RANGES.PRODUCTOS, shProductos, FP_TABLE_SIZES.PRODUCTOS_ROWS, FP_HEADERS.PRODUCTOS.length); } catch (e) {}
  } catch (e) {}
}

function fpEnsureClientesSchema_(ss, shClientes) {
  try {
    fpMigrateClientesToNoTipo_(shClientes);
    fpMigrateAddDeletedAtColumn_(shClientes);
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
      const row = [id, placa, modelo, vendedorId, ''];
      while (row.length < FP_HEADERS.VEHICULOS.length) row.push('');
      return row.slice(0, FP_HEADERS.VEHICULOS.length);
    });

    // Escribir headers canónicos (incl. deleted_at)
    shVehiculos.getRange(1, 1, 1, FP_HEADERS.VEHICULOS.length).setValues([FP_HEADERS.VEHICULOS]);
    if (lastRow > 1) shVehiculos.getRange(2, 1, rowsOut.length, FP_HEADERS.VEHICULOS.length).setValues(rowsOut);

    // Preservar Conductor legacy si existía y tenía datos: mover a la primera columna libre después de D
    const legacyCol = (cConductorLegacy > 0) ? cConductorLegacy : cConductor;
    if (legacyCol > 0 && lastRow > 1) {
      const legacyVals = data.map(r => [fpTrim_(r[legacyCol - 1])]).filter(v => !!fpTrim_(v[0]));
      const hadLegacyData = legacyVals.length > 0;
      if (hadLegacyData) {
        const targetCol = Math.max(FP_HEADERS.VEHICULOS.length + 1, shVehiculos.getLastColumn() + 1);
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
  fpEnsurePaymentMethod_('Cuenta corriente');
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

function openCompraForm() {
  fpShowModalFromFile_('CompraForm', 'Avícola Baccaro', 560, 640);
}

function openVentasModal() {
  fpShowModalFromFile_('VentasModal', 'Avícola Baccaro', 980, 720);
}

function openEgresosModal() {
  fpShowModalFromFile_('EgresosModal', 'Avícola Baccaro', 980, 720);
}

function openComprasModal() {
  fpShowModalFromFile_('ComprasModal', 'Avícola Baccaro', 1020, 720);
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

function openComprobantesMpModal() {
  fpShowModalFromFile_('ComprobantesMpModal', 'Avícola Baccaro', 980, 720);
}

function openMobileLinkModal() {
  fpShowModalFromFile_('MobileLink', 'Avícola Baccaro', 760, 320);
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

/** Soft-delete: índice de columna deleted_at o -1 */
function fpGetDeletedAtIndex_(headers) {
  if (!headers || !headers.length) return -1;
  const i = headers.findIndex(h => fpTrim_(h) === 'deleted_at');
  return i;
}

/** Fila activa = sin marca de borrado */
function fpRowIsActive_(row, deletedIdx) {
  if (!row) return false;
  if (deletedIdx < 0) return true;
  return !fpTrim_(row[deletedIdx]);
}

/**
 * Busca fila por ID entre registros activos (deleted_at vacío).
 */
function fpFindRowIndexByIdActive_(t, id, idColIndex) {
  const target = fpTrim_(id);
  const dIdx = fpGetDeletedAtIndex_(t.headers || []);
  for (let i = 1; i < t.values.length; i++) {
    const v = fpTrim_(t.values[i][idColIndex]);
    if (v !== target) continue;
    if (fpRowIsActive_(t.values[i], dIdx)) return i;
  }
  return -1;
}

function fpOptIncludeDeleted_(opt) {
  if (opt === true || opt === '1') return true;
  if (opt && typeof opt === 'object' && opt.includeDeleted === true) return true;
  return false;
}

/** Marca temporal ISO local (script TZ) para deleted_at */
function fpNowIsoForDeleted_() {
  try {
    return Utilities.formatDate(new Date(), fpTz_(), "yyyy-MM-dd'T'HH:mm:ss");
  } catch (e) {
    return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'GMT', "yyyy-MM-dd'T'HH:mm:ss");
  }
}

/**
 * Inserta columna deleted_at al final si falta (migración idempotente).
 */
function fpMigrateAddDeletedAtColumn_(sh) {
  try {
    if (!sh) return;
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(fpTrim_);
    if (hdr.includes('deleted_at')) return;
    sh.insertColumnAfter(lastCol);
    sh.getRange(1, lastCol + 1).setValue('deleted_at');
  } catch (e) {}
}

/**
 * Registro append-only en AuditLog (no bloquea si falla).
 */
function fpAuditLog_(entity, entityId, action, detailOpt) {
  try {
    const ss = fpSs_();
    const r = ss.getRangeByName(FP_NAMED_RANGES.AUDIT_LOG);
    if (!r) return;
    const sh = r.getSheet();
    const lastRow = Math.max(sh.getLastRow(), 1);
    const nextRow = lastRow < 2 ? 2 : lastRow + 1;
    if (nextRow > r.getNumRows()) {
      fpEnsureNamedRangeCapacity_(FP_NAMED_RANGES.AUDIT_LOG, FP_HEADERS.AUDIT_LOG.length, FP_TABLE_SIZES.AUDIT_LOG_ROWS);
    }
    let email = '';
    try {
      email = Session.getActiveUser().getEmail() || '';
    } catch (e) {}
    const line = [new Date(), fpTrim_(entity), fpTrim_(entityId), fpTrim_(action), email, fpTrim_(detailOpt || '')];
    fpWriteRowAt_(r, nextRow - 1, line);
  } catch (e) {}
}

/** =========================
 *  CRUD - Productos
 *  ========================= */

function listProductos(includeDeletedOpt) {
  try {
    const inc = fpOptIncludeDeleted_(includeDeletedOpt);
    // Asegurar schema nuevo (idempotente)
    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      if (!inc && !fpRowIsActive_(t.values[i], dIdx)) continue;
      const row = t.values[i];
      const pe = fpToNumber_(fpGetByHeader_(t, row, 'PrecioEspecial', 2));
      const pma = fpToNumber_(fpGetByHeader_(t, row, 'PrecioMayorista', 3));
      const pmi = fpToNumber_(fpGetByHeader_(t, row, 'PrecioMinorista', 4));
      const pl = fpToNumber_(fpGetByHeader_(t, row, 'PrecioLista', 5), pmi);
      const pnl = fpToNumber_(fpGetByHeader_(t, row, 'PrecioNuevaLista', 6), pmi);
      rows.push({
        ID: id,
        Nombre: row[1],
        PrecioEspecial: pe,
        PrecioMayorista: pma,
        PrecioMinorista: pmi,
        PrecioLista: pl,
        PrecioNuevaLista: pnl,
        // Compat: mantener PrecioUnitario como alias del minorista (por si algún frontend viejo lo usa)
        PrecioUnitario: pmi,
        Stock: fpReadStockKg_(t, row),
        deletedAt: dIdx >= 0 ? fpTrim_(row[dIdx]) : '',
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
    const pl = fpToNumber_(d.PrecioLista ?? precioUnit ?? pmi ?? 0);
    const pnl = fpToNumber_(d.PrecioNuevaLista ?? precioUnit ?? pmi ?? 0);
    const stock = fpNormStockKg_(d.Stock);

    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('PRODUCTOS sin espacio. Aumentá FP_TABLE_SIZES.PRODUCTOS_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('PROD');
    const rowOut = [id, nombre, pe, pma, pmi, pl, pnl, stock, ''];
    while (rowOut.length < FP_HEADERS.PRODUCTOS.length) rowOut.push('');
    fpWriteRowAt_(t.range, emptyIdx, rowOut.slice(0, FP_HEADERS.PRODUCTOS.length));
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
    const rowIdx = fpFindRowIndexByIdActive_(t, id, 0);
    if (rowIdx < 0) return fpFail_('Producto no encontrado o está desactivado.');

    const current = t.values[rowIdx];
    const nombre = fpTrim_(d.Nombre ?? current[1]);
    const precioUnit = (typeof d.PrecioUnitario !== 'undefined') ? fpToNumber_(d.PrecioUnitario) : null;

    const curPe = fpToNumber_(fpGetByHeader_(t, current, 'PrecioEspecial', 2));
    const curPma = fpToNumber_(fpGetByHeader_(t, current, 'PrecioMayorista', 3));
    const curPmi = fpToNumber_(fpGetByHeader_(t, current, 'PrecioMinorista', 4));
    const curPl = fpToNumber_(fpGetByHeader_(t, current, 'PrecioLista', 5), curPmi);
    const curPnl = fpToNumber_(fpGetByHeader_(t, current, 'PrecioNuevaLista', 6), curPmi);
    const curStock = fpReadStockKg_(t, current);

    const pe = fpToNumber_(d.PrecioEspecial ?? (precioUnit !== null ? precioUnit : curPe));
    const pma = fpToNumber_(d.PrecioMayorista ?? (precioUnit !== null ? precioUnit : curPma));
    const pmi = fpToNumber_(d.PrecioMinorista ?? (precioUnit !== null ? precioUnit : curPmi));
    const pl = fpToNumber_(d.PrecioLista ?? (precioUnit !== null ? precioUnit : curPl));
    const pnl = fpToNumber_(d.PrecioNuevaLista ?? (precioUnit !== null ? precioUnit : curPnl));
    const stock = fpNormStockKg_(d.Stock !== undefined && d.Stock !== null ? d.Stock : curStock);

    if (!nombre) return fpFail_('Nombre es obligatorio.');
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const delVal = dIdx >= 0 ? fpTrim_(current[dIdx]) : '';
    const rowOut = [fpTrim_(id), nombre, pe, pma, pmi, pl, pnl, stock];
    while (rowOut.length < FP_HEADERS.PRODUCTOS.length) rowOut.push('');
    if (dIdx >= 0 && rowOut.length > dIdx) rowOut[dIdx] = delVal;
    fpWriteRowAt_(t.range, rowIdx, rowOut.slice(0, FP_HEADERS.PRODUCTOS.length));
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
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (!fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El producto ya está desactivado.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.PRODUCTOS.length) row.push('');
    if (dIdx >= 0) row[dIdx] = fpNowIsoForDeleted_();
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.PRODUCTOS.length));
    fpAuditLog_('PRODUCTO', id, 'soft_delete', '');
    refreshReportes();
    return fpOk_('Producto desactivado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function restoreProducto(id) {
  try {
    try { fpEnsureProductosSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.PRODUCTOS)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Producto no encontrado.');
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El producto ya está activo.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.PRODUCTOS.length) row.push('');
    if (dIdx >= 0) row[dIdx] = '';
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.PRODUCTOS.length));
    fpAuditLog_('PRODUCTO', id, 'restore', '');
    refreshReportes();
    return fpOk_('Producto restaurado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  CRUD - Clientes
 *  ========================= */

function listClientes(includeDeletedOpt) {
  try {
    const inc = fpOptIncludeDeleted_(includeDeletedOpt);
    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      if (!inc && !fpRowIsActive_(t.values[i], dIdx)) continue;
      const row = t.values[i];
      rows.push({
        ID: id,
        Nombre: row[1],
        deletedAt: dIdx >= 0 ? fpTrim_(row[dIdx]) : '',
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

    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('CLIENTES sin espacio. Aumentá FP_TABLE_SIZES.CLIENTES_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('CLI');
    const rowOut = [id, nombre, ''];
    while (rowOut.length < FP_HEADERS.CLIENTES.length) rowOut.push('');
    fpWriteRowAt_(t.range, emptyIdx, rowOut.slice(0, FP_HEADERS.CLIENTES.length));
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
    const rowIdx = fpFindRowIndexByIdActive_(t, id, 0);
    if (rowIdx < 0) return fpFail_('Cliente no encontrado o está desactivado.');

    const current = t.values[rowIdx];
    const nombre = fpTrim_(d.Nombre ?? current[1]);

    if (!nombre) return fpFail_('Nombre es obligatorio.');

    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const delVal = dIdx >= 0 ? fpTrim_(current[dIdx]) : '';
    const rowOut = [fpTrim_(id), nombre];
    while (rowOut.length < FP_HEADERS.CLIENTES.length) rowOut.push('');
    if (dIdx >= 0 && rowOut.length > dIdx) rowOut[dIdx] = delVal;
    fpWriteRowAt_(t.range, rowIdx, rowOut.slice(0, FP_HEADERS.CLIENTES.length));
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
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (!fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El cliente ya está desactivado.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.CLIENTES.length) row.push('');
    if (dIdx >= 0) row[dIdx] = fpNowIsoForDeleted_();
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.CLIENTES.length));
    fpAuditLog_('CLIENTE', id, 'soft_delete', '');
    refreshReportes();
    return fpOk_('Cliente desactivado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function restoreCliente(id) {
  try {
    try { fpEnsureClientesSchema_(fpSs_(), fpSs_().getSheetByName(FP_SHEETS.CLIENTES)); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Cliente no encontrado.');
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El cliente ya está activo.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.CLIENTES.length) row.push('');
    if (dIdx >= 0) row[dIdx] = '';
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.CLIENTES.length));
    fpAuditLog_('CLIENTE', id, 'restore', '');
    refreshReportes();
    return fpOk_('Cliente restaurado');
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

function listVendedores(includeDeletedOpt) {
  try {
    const inc = fpOptIncludeDeleted_(includeDeletedOpt);
    // Asegurar schema (idempotente)
    try { fpEnsureRepartidoresSchema_(fpSs_()); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      if (!inc && !fpRowIsActive_(t.values[i], dIdx)) continue;
      rows.push({
        ID: id,
        Nombre: t.values[i][1],
        deletedAt: dIdx >= 0 ? fpTrim_(t.values[i][dIdx]) : '',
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
    const dIdxV = fpGetDeletedAtIndex_(t.headers || []);
    for (let i = 1; i < t.values.length; i++) {
      const rid = fpTrim_(t.values[i][0]);
      if (!rid) continue;
      if (!fpRowIsActive_(t.values[i], dIdxV)) continue;
      const nKey = fpNormalizeKey_(t.values[i][1]);
      if (nKey && nKey === nombreKey) return fpFail_('Ya existe un repartidor con ese nombre.');
    }

    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('REPARTIDORES sin espacio. Aumentá FP_TABLE_SIZES.VENDEDORES_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('VEN');
    const rowOut = [id, nombre, ''];
    while (rowOut.length < FP_HEADERS.VENDEDORES.length) rowOut.push('');
    fpWriteRowAt_(t.range, emptyIdx, rowOut.slice(0, FP_HEADERS.VENDEDORES.length));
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
    const rowIdx = fpFindRowIndexByIdActive_(t, id, 0);
    if (rowIdx < 0) return fpFail_('Repartidor no encontrado o está desactivado.');

    const current = t.values[rowIdx];
    const nombre = fpTrim_(d.Nombre ?? current[1]);
    if (!nombre) return fpFail_('Nombre es obligatorio.');

    // Duplicados (excluyendo el mismo ID)
    const nombreKey = fpNormalizeKey_(nombre);
    const dIdxV = fpGetDeletedAtIndex_(t.headers || []);
    for (let i = 1; i < t.values.length; i++) {
      if (i === rowIdx) continue;
      const rid = fpTrim_(t.values[i][0]);
      if (!rid) continue;
      if (!fpRowIsActive_(t.values[i], dIdxV)) continue;
      const nKey = fpNormalizeKey_(t.values[i][1]);
      if (nKey && nKey === nombreKey) return fpFail_('Ya existe un repartidor con ese nombre.');
    }

    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const delVal = dIdx >= 0 ? fpTrim_(current[dIdx]) : '';
    const rowOut = [fpTrim_(id), nombre];
    while (rowOut.length < FP_HEADERS.VENDEDORES.length) rowOut.push('');
    if (dIdx >= 0 && rowOut.length > dIdx) rowOut[dIdx] = delVal;
    fpWriteRowAt_(t.range, rowIdx, rowOut.slice(0, FP_HEADERS.VENDEDORES.length));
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
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (!fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El repartidor ya está desactivado.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.VENDEDORES.length) row.push('');
    if (dIdx >= 0) row[dIdx] = fpNowIsoForDeleted_();
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.VENDEDORES.length));
    fpAuditLog_('REPARTIDOR', id, 'soft_delete', '');
    refreshReportes();
    return fpOk_('Repartidor desactivado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function restoreVendedor(id) {
  try {
    try { fpEnsureRepartidoresSchema_(fpSs_()); } catch (e) {}
    const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const rowIdx = fpFindRowIndexById_(t.values, id, 0);
    if (rowIdx < 0) return fpFail_('Repartidor no encontrado.');
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El repartidor ya está activo.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.VENDEDORES.length) row.push('');
    if (dIdx >= 0) row[dIdx] = '';
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.VENDEDORES.length));
    fpAuditLog_('REPARTIDOR', id, 'restore', '');
    refreshReportes();
    return fpOk_('Repartidor restaurado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  CRUD - Vehículos
 *  ========================= */

function listVehiculos(includeDeletedOpt) {
  try {
    const inc = fpOptIncludeDeleted_(includeDeletedOpt);
    const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const rows = [];
    for (let i = 1; i < t.values.length; i++) {
      const id = fpTrim_(t.values[i][0]);
      if (!id) continue;
      if (!inc && !fpRowIsActive_(t.values[i], dIdx)) continue;
      rows.push({
        ID: id,
        Placa: t.values[i][1],
        Modelo: t.values[i][2],
        VendedorID: t.values[i][3],
        deletedAt: dIdx >= 0 ? fpTrim_(t.values[i][dIdx]) : '',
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
    const vendIdx = fpFindRowIndexByIdActive_(vendT, vendedorId, 0);
    if (vendIdx < 0) return fpFail_('Repartidor no existe o está desactivado.');

    const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
    const emptyIdx = fpFirstEmptyRowIndex_(t.values, 0);
    if (emptyIdx < 0) return fpFail_('VEHICULOS sin espacio. Aumentá FP_TABLE_SIZES.VEHICULOS_ROWS y re-ejecutá fpInit().');

    const id = fpGenId_('VEH');
    const rowOut = [id, placa, modelo, vendedorId, ''];
    while (rowOut.length < FP_HEADERS.VEHICULOS.length) rowOut.push('');
    fpWriteRowAt_(t.range, emptyIdx, rowOut.slice(0, FP_HEADERS.VEHICULOS.length));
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
    const rowIdx = fpFindRowIndexByIdActive_(t, id, 0);
    if (rowIdx < 0) return fpFail_('Vehículo no encontrado o está desactivado.');

    const current = t.values[rowIdx];
    const placa = fpNormalizePlaca_(d.Placa ?? current[1]);
    const modelo = fpTrim_(d.Modelo ?? current[2]);
    const vendedorId = fpTrim_(d.VendedorID ?? d.VendedorId ?? d.Vendedor ?? current[3] ?? '');
    if (!placa) return fpFail_('Placa es obligatoria.');
    if (!fpIsValidArPlate_(placa)) return fpFail_('Placa inválida. Usá AAA123 o AA123BB (Argentina).');
    if (!modelo) return fpFail_('Modelo es obligatorio.');
    if (!vendedorId) return fpFail_('Repartidor es obligatorio.');

    const vendT = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
    const vendIdx = fpFindRowIndexByIdActive_(vendT, vendedorId, 0);
    if (vendIdx < 0) return fpFail_('Repartidor no existe o está desactivado.');

    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    const delVal = dIdx >= 0 ? fpTrim_(current[dIdx]) : '';
    const rowOut = [fpTrim_(id), placa, modelo, vendedorId];
    while (rowOut.length < FP_HEADERS.VEHICULOS.length) rowOut.push('');
    if (dIdx >= 0 && rowOut.length > dIdx) rowOut[dIdx] = delVal;
    fpWriteRowAt_(t.range, rowIdx, rowOut.slice(0, FP_HEADERS.VEHICULOS.length));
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
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (!fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El vehículo ya está desactivado.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.VEHICULOS.length) row.push('');
    if (dIdx >= 0) row[dIdx] = fpNowIsoForDeleted_();
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.VEHICULOS.length));
    fpAuditLog_('VEHICULO', id, 'soft_delete', '');
    refreshReportes();
    return fpOk_('Vehículo desactivado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

function restoreVehiculo(id) {
  try {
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
    const dIdx = fpGetDeletedAtIndex_(t.headers || []);
    if (fpRowIsActive_(t.values[rowIdx], dIdx)) return fpFail_('El vehículo ya está activo.');

    const row = t.values[rowIdx].slice();
    while (row.length < FP_HEADERS.VEHICULOS.length) row.push('');
    if (dIdx >= 0) row[dIdx] = '';
    fpWriteRowAt_(t.range, rowIdx, row.slice(0, FP_HEADERS.VEHICULOS.length));
    fpAuditLog_('VEHICULO', id, 'restore', '');
    refreshReportes();
    return fpOk_('Vehículo restaurado');
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  Ventas
 *  ========================= */

function getVentaFormBootstrap(opts) {
  try {
    const force = !!(opts && (opts.force === true || String(opts.force) === '1'));
    const cache = CacheService.getScriptCache();
    const cacheKey = 'fp_bootstrap_venta_v2_' + (PropertiesService.getScriptProperties().getProperty('FP_SPREADSHEET_ID') || 'active');
    if (!force) {
  try {
        const cached = cache.get(cacheKey);
        if (cached) {
          const data = JSON.parse(cached);
          return fpOk_('OK', data);
        }
      } catch (e) {}
    }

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
    if (v2.success === false) return fpFail_ ('Vehículos: ' + (v2.message || 'Error'));

    // Saldos cuenta corriente (para mostrar en UI de venta al elegir cliente)
    let saldosCc = [];
    try {
      const s = listSaldosCuentaCorriente();
      if (s && s.success && Array.isArray(s.data)) saldosCc = s.data;
    } catch (e) {}

    // Repartidores (para logs / UI móvil)
    let vendedores = [];
    try {
      const lv = listVendedores();
      if (lv && lv.success && Array.isArray(lv.data)) vendedores = lv.data;
    } catch (e) {}

    const dataOut = {
      paymentMethods: fpGetPaymentMethods_(),
      productos: p2.data || [],
      clientes: c2.data || [],
      vehiculos: v2.data || [],
      vendedores: vendedores,
      allowNegativeStock: fpGetBoolConfig_('ALLOW_NEGATIVE_STOCK', true),
      saldosCc: saldosCc,
    };

    // Cache corto para mejorar tiempos (bypass con force:true desde UI "Actualizar")
    try { cache.put(cacheKey, JSON.stringify(dataOut), 60); } catch (e) {}

    return fpOk_('OK', dataOut);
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

    // Migración suave: asegura métodos aunque el usuario no haya re-ejecutado fpInit.
    try { fpEnsurePaymentMethod_('Cheque'); } catch (e) {}
    try { fpEnsurePaymentMethod_('Cuenta corriente'); } catch (e) {}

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
    let hasCuentaCorriente = false;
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

      if (String(p.FormaPago).trim().toLowerCase() === 'cuenta corriente') {
        hasCuentaCorriente = true;
      }
    }
    // Mercado Pago: permitimos guardar sin comprobante, pero queda marcado como pendiente.
    // (El comprobante se puede subir luego.)
    // Cuenta corriente: ahora permitimos mezclar (pago parcial + resto a cuenta).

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

    // Buscar cliente (sin descuentos) — solo activos para nuevas ventas
    const cliRowIdx = fpFindRowIndexByIdActive_(cliTable, clienteId, 0);
    if (cliRowIdx < 0) return fpFail_('Cliente no existe o está desactivado.');
    void cliRowIdx;

    // Preparar ítems: validar stock/price, calcular totales
    const updatesStock = []; // { prodRowIdx, newRow }
    const itemRows = [];     // filas para VENTAS
    let totalVenta = 0;
    const allowNegativeStock = fpGetBoolConfig_('ALLOW_NEGATIVE_STOCK', true);

    const dia = fpNowDay_();
    const hora = fpNowTime_();
    const ventaId = fpGenId_('VTA');

    // Cache: productoId -> { rowIdx, row, stock, precioUnit }
    const prodCache = new Map();

    const getPrecioUnit_ = (row) => {
      const tier = fpNormalizePriceTier_(priceTier);
      const headerByTier =
        (tier === 'especial') ? 'PrecioEspecial'
        : (tier === 'mayorista') ? 'PrecioMayorista'
        : (tier === 'lista') ? 'PrecioLista'
        : (tier === 'nueva_lista') ? 'PrecioNuevaLista'
        : 'PrecioMinorista';
      let pu = fpToNumber_(fpGetByHeader_(prodTable, row, headerByTier, null), NaN);
      // Fallbacks: si no hay precio lista/nueva lista, caemos a minorista; y finalmente legacy
      if ((tier === 'lista' || tier === 'nueva_lista') && (!Number.isFinite(pu) || pu <= 0)) {
        pu = fpToNumber_(fpGetByHeader_(prodTable, row, 'PrecioMinorista', 4), NaN);
      }
      if (!Number.isFinite(pu) || pu <= 0) pu = fpToNumber_(fpGetByHeader_(prodTable, row, 'PrecioMinorista', 4), NaN);
      if (!Number.isFinite(pu) || pu <= 0) pu = fpToNumber_(fpGetByHeader_(prodTable, row, 'PrecioUnitario', 2), 0);
      return fpToNumber_(pu, 0);
    };

    const getStock_ = (row) => fpReadStockKg_(prodTable, row);
    const stockIdx_ = (() => {
      const idx = fpHeaderIndex_(prodTable.headers || [], 'Stock');
      return idx >= 0 ? idx : ((prodTable.headers || []).length ? (prodTable.headers.length - 1) : 6);
    })();

    for (const it of items) {
      const pid = it.ProductoID;
      const qty = fpRound2_(fpToNumber_(it.Cantidad));
      if (!prodCache.has(pid)) {
        const idx = fpFindRowIndexByIdActive_(prodTable, pid, 0);
        if (idx < 0) return fpFail_(`Producto no existe o está desactivado: ${pid}`);
        const row = prodTable.values[idx];
        prodCache.set(pid, {
          rowIdx: idx,
          row,
          stock: fpRound2_(getStock_(row)),
          precioUnit: getPrecioUnit_(row),
        });
      }
      const p = prodCache.get(pid);
      if (!allowNegativeStock && qty > p.stock) return fpFail_(`Stock insuficiente para ${pid}. Stock actual: ${fpRound2_(p.stock)}`);

      // Reservar stock en memoria (por si el mismo producto aparece dos veces)
      p.stock = fpRound2_(p.stock - qty);

      const totalItem = money_(p.precioUnit * qty);
      totalVenta = money_(totalVenta + totalItem);

      itemRows.push({
        dia,
        hora,
        vehiculoId,
        clienteId,
        productoId: pid,
        cantidad: fpRound2_(qty),
        precioUnit: p.precioUnit,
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
    const isCuentaCorriente_ = (fp) => String(fp || '').trim().toLowerCase() === 'cuenta corriente';
    const montoCuentaCorriente = money_(pagos.reduce((acc, p) => acc + (isCuentaCorriente_(p.FormaPago) ? money_(p.Monto) : 0), 0));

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
    const mpPending = !!(hasMp && !comprobanteMp);
    for (let i = 0; i < pagos.length; i++) {
      const p = pagos[i];
      const isMp = isMercadoPago_(p.FormaPago);
      const realCmp = (p.ComprobanteURL || topComprobante || comprobanteMp || '');
      const cmp = isMp ? (realCmp || 'PENDIENTE') : '';
      const row = [dia, hora, ventaId, clienteId, vehiculoId, p.FormaPago, money_(p.Monto), cmp];
      fpWriteRowAt_(pagosTable.range, pagoIdxs[i], row);
    }

    // Cuenta corriente: si corresponde, registrar movimiento (deuda) SOLO por el monto a cuenta
    if (montoCuentaCorriente > 0) {
      const ccTable = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE);
      if (ccTable.range.getNumColumns() !== FP_HEADERS.CUENTA_CORRIENTE.length) throw new Error('CUENTA_CORRIENTE schema desactualizado');
      // Buscamos fila libre por MovimientoID (última columna) para no pisar filas parciales
      const ccIdxs = collectEmptyRows_(ccTable.values, FP_HEADERS.CUENTA_CORRIENTE.length - 1, 1);
      if (ccIdxs.length < 1) return fpFail_('CUENTA_CORRIENTE sin espacio. Aumentá FP_TABLE_SIZES.CUENTA_CORRIENTE_ROWS y re-ejecutá fpInit().');
      const movId = fpGenId_('CC');
      const desc = 'Venta a cuenta corriente';
      const ccRow = [dia, hora, clienteId, 'VENTA', ventaId, desc, money_(montoCuentaCorriente), movId];
      fpWriteRowAt_(ccTable.range, ccIdxs[0], ccRow);
    }

    // Actualizar stocks (con el stock ya “reservado” en cache)
    for (const [pid, p] of prodCache.entries()) {
      const row = p.row;
      const idx = p.rowIdx;
      const newRow = row.slice(0);
      // Setear stock en la columna correcta del named range (preserva precios/otros campos)
      if (stockIdx_ >= 0 && stockIdx_ < newRow.length) newRow[stockIdx_] = fpNormStockKg_(p.stock);
      updatesStock.push({ idx, newRow });
      void pid;
    }
    updatesStock.forEach(u => fpWriteRowAt_(prodTable.range, u.idx, u.newRow));

    // Log comprobante (si hay MP y hay URL real)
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
    return fpOk_('Venta registrada', { total: totalVenta, ventaId: ventaId, comprobanteUrl: comprobanteMp || '', comprobantePendiente: mpPending });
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
    const qCliente = fpTrim_(f.cliente ?? f.Cliente ?? '').toLowerCase();
    const qRepartidor = fpTrim_(f.repartidor ?? f.Repartidor ?? f.vendedor ?? f.Vendedor ?? '').toLowerCase();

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

      // Filtros opcionales (contains, case-insensitive)
      if (qCliente) {
        const cName = String(cliente || '').toLowerCase();
        const cId = String(g.ClienteID || '').toLowerCase();
        if (!cName.includes(qCliente) && !cId.includes(qCliente)) continue;
      }
      if (qRepartidor) {
        const rName = String(vendedor || '').toLowerCase();
        const rId = String(venId || '').toLowerCase();
        if (!rName.includes(qRepartidor) && !rId.includes(qRepartidor)) continue;
      }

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

/** =========================
 *  Cuenta corriente (Clientes)
 *  ========================= */

function fpNormCcTipo_(s) {
  return String(s || '').trim().toUpperCase();
}

function fpToCcMoney_(n) {
  const x = Number(n || 0);
  return Number.isFinite(x) ? Math.round(x * 100) / 100 : 0;
}

function listSaldosCuentaCorriente() {
  try {
    const cliT = fpGetTable_(FP_NAMED_RANGES.CLIENTES).values;
    const ccT = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE).values;

    const clienteNameById = new Map();
    for (let i = 1; i < cliT.length; i++) {
      const id = fpTrim_(cliT[i][0]);
      if (!id) continue;
      clienteNameById.set(id, fpTrim_(cliT[i][1]) || id);
    }

    const saldoByCliente = new Map();
    const movsByCliente = new Map();
    const lastByCliente = new Map(); // ClienteID -> { diaKey:number, dia:string, hora:string }

    const keyDia_ = (s) => {
      const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s || '').trim());
      if (!m) return 0;
      return Number(m[3] + m[2] + m[1]); // yyyymmdd
    };

    for (let i = 1; i < ccT.length; i++) {
      const movId = fpTrim_(ccT[i][7]);
      if (!movId) continue;
      const clienteId = fpTrim_(ccT[i][2]);
      if (!clienteId) continue;
      const dia = fpDiaStrFromCell_(ccT[i][0]); // puede venir vacío si quedó corrupto; igual contamos
      const hora = fpTrim_(ccT[i][1]);
      const monto = fpToCcMoney_(ccT[i][6]);
      saldoByCliente.set(clienteId, fpToCcMoney_((saldoByCliente.get(clienteId) || 0) + monto));
      movsByCliente.set(clienteId, (movsByCliente.get(clienteId) || 0) + 1);

      // Último movimiento (best effort)
      const dk = keyDia_(dia);
      const prev = lastByCliente.get(clienteId);
      const should = !prev || (dk > prev.diaKey) || (dk === prev.diaKey && String(hora || '') > String(prev.hora || ''));
      if (should) lastByCliente.set(clienteId, { diaKey: dk, dia: dia || '', hora: hora || '' });
    }

    const out = [];
    saldoByCliente.forEach((saldo, clienteId) => {
      const last = lastByCliente.get(clienteId) || { diaKey: 0, dia: '', hora: '' };
      out.push({
        ClienteID: clienteId,
        Cliente: clienteNameById.get(clienteId) || clienteId,
        Saldo: fpToCcMoney_(saldo),
        Movimientos: Number(movsByCliente.get(clienteId) || 0),
        UltimoDia: last.dia,
        UltimaHora: last.hora,
      });
    });
    out.sort((a, b) =>
      (b.Saldo - a.Saldo) ||
      (keyDia_(b.UltimoDia) - keyDia_(a.UltimoDia)) ||
      String(b.UltimaHora || '').localeCompare(String(a.UltimaHora || '')) ||
      String(a.Cliente).localeCompare(String(b.Cliente))
    );
    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function getMovimientosCuentaCorriente(clienteId) {
  try {
    const cid = fpTrim_(clienteId);
    if (!cid) return fpFail_('ClienteID es obligatorio.');
    const ccT = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE).values;
    const out = [];
    for (let i = 1; i < ccT.length; i++) {
      const movId = fpTrim_(ccT[i][7]);
      if (!movId) continue;
      const c = fpTrim_(ccT[i][2]);
      if (c !== cid) continue;
      const dia = fpDiaStrFromCell_(ccT[i][0]); // dd/MM/yyyy (puede venir vacío si la fila está corrupta)
      const tipo = fpNormCcTipo_(ccT[i][3]);
      // No mostramos IDs al usuario final, incluso si quedaron en datos históricos.
      const descripcionRaw = fpTrim_(ccT[i][5]);
      const descripcion = (tipo === 'VENTA')
        ? 'Venta a cuenta corriente'
        : (descripcionRaw || 'Cobro');
      out.push({
        Dia: dia,
        Hora: fpTrim_(ccT[i][1]),
        Tipo: tipo,
        RefID: fpTrim_(ccT[i][4]),
        Descripcion: descripcion,
        Monto: fpToCcMoney_(ccT[i][6]),
        MovimientoID: fpTrim_(ccT[i][7]),
      });
    }
    // Orden por fecha (dd/MM/yyyy) + hora (HH:mm:ss)
    const keyDia_ = (s) => {
      const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(s || '').trim());
      if (!m) return 0;
      return Number(m[3] + m[2] + m[1]);
    };
    out.sort((a, b) => {
      const da = keyDia_(a.Dia), db = keyDia_(b.Dia);
      if (da !== db) return da - db;
      return String(a.Hora || '').localeCompare(String(b.Hora || ''));
    });

    // Saldo acumulado
    let saldo = 0;
    out.forEach(m => {
      saldo = fpToCcMoney_(saldo + fpToCcMoney_(m.Monto));
      m.Saldo = saldo;
    });

    // UX: mostrar lo más nuevo primero (sin perder el saldo correcto de cada movimiento)
    out.reverse();
    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function registrarCobroCuentaCorriente(data) {
  try {
    const d = data || {};
    const clienteId = fpTrim_(d.ClienteID ?? d.clienteId);
    const monto = fpToCcMoney_(d.Monto ?? d.monto);
    const formaPago = fpTrim_(d.FormaPago ?? d.formaPago ?? 'Efectivo');
    const comprobanteUrlIn = fpTrim_(d.ComprobanteURL ?? d.comprobanteUrl ?? '');
    const rawPagos = Array.isArray(d.Pagos) ? d.Pagos : (Array.isArray(d.pagos) ? d.pagos : null);
    if (!clienteId) return fpFail_('ClienteID es obligatorio.');
    if (!monto || monto <= 0) return fpFail_('Monto debe ser mayor a 0.');
    if (!formaPago) return fpFail_('FormaPago es obligatorio.');
    if (String(formaPago).trim().toLowerCase() === 'cuenta corriente') return fpFail_('El cobro debe ser con un método real (no "Cuenta corriente").');

    // Validar cliente activo
    const cliFull = fpGetTable_(FP_NAMED_RANGES.CLIENTES);
    const cliRowIdx = fpFindRowIndexByIdActive_(cliFull, clienteId, 0);
    if (cliRowIdx < 0) return fpFail_('Cliente no existe o está desactivado.');

    const vehiculoId = fpTrim_(d.VehículoID ?? d.VehiculoID ?? d.vehiculoId ?? '');
    if (vehiculoId) {
      const vehFull = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
      const vehIdx = fpFindRowIndexByIdActive_(vehFull, vehiculoId, 0);
      if (vehIdx < 0) return fpFail_('Vehículo no existe o está desactivado.');
    }

    const ccTable = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE);
    if (ccTable.range.getNumColumns() !== FP_HEADERS.CUENTA_CORRIENTE.length) throw new Error('CUENTA_CORRIENTE schema desactualizado');

    // Validar forma de pago contra config (y asegurar métodos comunes)
    try { fpEnsurePaymentMethod_('Efectivo'); } catch (e) {}
    try { fpEnsurePaymentMethod_('Mercado Pago'); } catch (e) {}
    try { fpEnsurePaymentMethod_('Cheque'); } catch (e) {}
    const methods = fpGetPaymentMethods_();
    // "Mixto" es un modo de UI: los métodos reales vienen en Pagos[]
    if (String(formaPago).trim().toLowerCase() !== 'mixto' && !methods.includes(formaPago)) {
      return fpFail_(`FormaPago inválida. Debe estar en PAYMENT_METHODS: ${methods.join(', ')}`);
    }
    const isMixto = String(formaPago).trim().toLowerCase() === 'mixto';
    if (isMixto && (!rawPagos || !rawPagos.length)) {
      return fpFail_('Para pagos Mixto, se requiere Pagos[].');
    }
    if (!isMixto && rawPagos && rawPagos.length > 1) {
      return fpFail_('Si enviás Pagos[] con más de un método, FormaPago debe ser "Mixto".');
    }

    const collectEmptyRows_ = (values, idColIdx, count) => {
      const out = [];
      for (let i = 1; i < values.length; i++) {
        if (!fpTrim_(values[i][idColIdx])) out.push(i);
        if (out.length >= count) break;
      }
      return out;
    };
    // Buscamos fila libre por MovimientoID (última columna), para no pisar filas con "Fecha" vacía
    const idxs = collectEmptyRows_(ccTable.values, FP_HEADERS.CUENTA_CORRIENTE.length - 1, 1);
    if (idxs.length < 1) return fpFail_('CUENTA_CORRIENTE sin espacio. Aumentá FP_TABLE_SIZES.CUENTA_CORRIENTE_ROWS y re-ejecutá fpInit().');

    const dia = fpNowDay_();
    const hora = fpNowTime_();
    const refId = fpGenId_('COB');
    const movId = fpGenId_('CC');
    const row = [dia, hora, clienteId, 'COBRO', refId, 'Cobro', fpToCcMoney_(-Math.abs(monto)), movId];
    fpWriteRowAt_(ccTable.range, idxs[0], row);

    // Además, registramos el ingreso cobrado en PAGOS para que impacte en reportes/balance.
    // Nota: no está asociado a una venta puntual; VentaID = RefID del cobro.
    const pagosTable = fpGetTable_(FP_NAMED_RANGES.PAGOS);
    if (pagosTable.range.getNumColumns() !== FP_HEADERS.PAGOS.length) throw new Error('PAGOS schema desactualizado');
    const isMp_ = (v) => {
      const s = String(v || '').toLowerCase().replace(/\s+/g, '');
      return s === 'mercadopago' || s === 'mercado_pago' || s === 'mp';
    };
    const money_ = (n) => {
      const x = Number(n || 0);
      return Number.isFinite(x) ? Math.round(x * 100) / 100 : 0;
    };

    // Normaliza pagos: si viene Pagos[], lo usamos; si no, armamos uno solo desde FormaPago/ComprobanteURL
    let pagos = [];
    if (rawPagos && rawPagos.length) {
      pagos = rawPagos.map(p => ({
        FormaPago: fpTrim_(p.FormaPago ?? p.formaPago),
        Monto: fpToCcMoney_(p.Monto ?? p.monto),
        ComprobanteURL: fpTrim_(p.ComprobanteURL ?? p.comprobanteUrl ?? ''),
      })).filter(p => p.FormaPago);
    } else {
      pagos = [{
        FormaPago: formaPago,
        Monto: fpToCcMoney_(Math.abs(monto)),
        ComprobanteURL: comprobanteUrlIn || '',
      }];
    }

    // Validaciones pagos
    if (!pagos.length) return fpFail_('Pagos: se requiere al menos un método.');
    if (isMixto && pagos.length < 2) return fpFail_('Pagos: en Mixto se requieren al menos 2 métodos.');
    let suma = 0;
    const seen = new Set();
    for (const p of pagos) {
      if (!p.FormaPago) return fpFail_('Pagos: FormaPago es obligatorio.');
      if (String(p.FormaPago).trim().toLowerCase() === 'cuenta corriente') return fpFail_('Pagos: "Cuenta corriente" no es válido para cobros.');
      if (!methods.includes(p.FormaPago)) return fpFail_(`Pagos: FormaPago inválida (${p.FormaPago}). Debe estar en PAYMENT_METHODS: ${methods.join(', ')}`);
      if (!p.Monto || p.Monto <= 0) return fpFail_('Pagos: Monto debe ser mayor a 0.');
      const key = String(p.FormaPago).trim().toLowerCase();
      if (seen.has(key)) return fpFail_('Pagos: no se puede repetir el mismo método de pago.');
      seen.add(key);
      suma = money_(suma + p.Monto);
    }
    const EPS = 0.01;
    if (Math.abs(money_(suma) - money_(Math.abs(monto))) > EPS) {
      return fpFail_('La suma de pagos debe ser igual al monto del cobro.');
    }

    const pagoIdxs = collectEmptyRows_(pagosTable.values, 0, pagos.length);
    if (pagoIdxs.length < pagos.length) return fpFail_('PAGOS sin espacio. Aumentá FP_TABLE_SIZES.PAGOS_ROWS y re-ejecutá fpInit().');

    for (let i = 0; i < pagos.length; i++) {
      const p = pagos[i];
      const cmp = isMp_(p.FormaPago) ? (p.ComprobanteURL || 'PENDIENTE') : '';
      const pagoRow = [dia, hora, refId, clienteId, vehiculoId, p.FormaPago, fpToCcMoney_(p.Monto), cmp];
      fpWriteRowAt_(pagosTable.range, pagoIdxs[i], pagoRow);

      // Log comprobante si hay URL real (Mercado Pago)
      if (isMp_(p.FormaPago) && p.ComprobanteURL) {
        try {
          fpUpsertComprobanteByUrl_(p.ComprobanteURL, {
        dia,
        hora,
            vehiculoId: vehiculoId || '',
        clienteId,
            productoId: 'Cobro',
            formaPago: 'Mercado Pago',
            total: fpToCcMoney_(p.Monto),
          });
        } catch (e) {}
      }
    }

    refreshReportes();
    return fpOk_('Cobro registrado', { RefID: refId, MovimientoID: movId });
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
 *  Compras de mercadería
 *  ========================= */

function getCompraBootstrap() {
  try {
    // Productos para combo
    const productos = [];
    try {
      const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
      const dIdxP = fpGetDeletedAtIndex_(t.headers || []);
      for (let i = 1; i < t.values.length; i++) {
        const id = fpTrim_(t.values[i][0]);
        if (!id) continue;
        if (!fpRowIsActive_(t.values[i], dIdxP)) continue;
        const row = t.values[i];
        const precioLista = fpToNumber_(fpGetByHeader_(t, row, 'PrecioLista', 5), 0);
        const precioMinorista = fpToNumber_(fpGetByHeader_(t, row, 'PrecioMinorista', 4), 0);
        const precioUnitarioLegacy = fpToNumber_(fpGetByHeader_(t, row, 'PrecioUnitario', 2), 0);
        productos.push({
          ID: id,
          Nombre: fpTrim_(row[1]),
          Stock: fpReadStockKg_(t, row),
          // Para compras: usamos el precio de lista como costo/kg (fuente backend).
          // Fallback suave si la planilla aún no tiene PrecioLista cargado.
          PrecioLista: (precioLista > 0) ? precioLista : ((precioMinorista > 0) ? precioMinorista : precioUnitarioLegacy),
        });
      }
    } catch (e) {}
    productos.sort((a, b) => String(a.Nombre || a.ID).localeCompare(String(b.Nombre || b.ID)));
    return fpOk_('OK', { productos });
  } catch (e) {
    return fpOk_('OK', { productos: [] });
  }
}

function registrarCompra(data) {
  try {
    const d = data || {};
    const fecha = new Date();
    const dia = Utilities.formatDate(fecha, fpTz_(), 'dd/MM/yyyy');

    const proveedor = fpTitleCase_(fpTrim_(d.Proveedor ?? d.proveedor));
    const descripcion = fpTrim_(d.Descripción ?? d.Descripcion ?? d.descripcion);

    // Normaliza payload -> items[]
    const rawItems = Array.isArray(d.Items) ? d.Items : (Array.isArray(d.items) ? d.items : null);
    let items = [];
    if (rawItems && rawItems.length) {
      items = rawItems.map(x => ({
        ProductoID: fpTrim_(x && (x.ProductoID ?? x.ProductoId ?? x.productoId)),
        Kg: fpRound2_(fpToNumber_(x && (x.Kg ?? x.kg ?? x.Cantidad ?? x.cantidad))),
      })).filter(it => !!it.ProductoID);
    } else {
      // Legacy (1 solo ítem)
      const productoId = fpTrim_(d.ProductoID ?? d.ProductoId ?? d.productoId);
      const kg = fpRound2_(fpToNumber_(d.Kg ?? d.kg ?? d.Cantidad));
      if (productoId) items = [{ ProductoID: productoId, Kg: kg }];
    }

    if (!items.length) return fpFail_('Items es obligatorio (al menos 1 producto).');
    for (const it of items) {
      if (!it.ProductoID) return fpFail_('Producto es obligatorio.');
      if (!it.Kg || it.Kg <= 0) return fpFail_('Kg debe ser mayor a 0.');
    }

    // Lookup productos + stock actual (una sola lectura)
    const pt = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const stockIdx = fpHeaderIndex_(pt.headers || [], 'Stock');
    const stockColIdx = (stockIdx >= 0) ? stockIdx : ((pt.headers || []).length ? (pt.headers.length - 1) : 6);

    const dIdxP = fpGetDeletedAtIndex_(pt.headers || []);
    const prodIndexById = new Map(); // ProductoID -> rowIdx (en pt.values), solo activos
    for (let i = 1; i < (pt.values || []).length; i++) {
      const id = fpTrim_((pt.values[i] || [])[0]);
      if (!id) continue;
      if (!fpRowIsActive_(pt.values[i], dIdxP)) continue;
      prodIndexById.set(id, i);
    }

    // Agrupar incrementos de stock por producto
    const kgAddByProd = new Map(); // ProductoID -> kgAdd
    for (const it of items) {
      const pid = fpTrim_(it.ProductoID);
      kgAddByProd.set(pid, fpRound2_((kgAddByProd.get(pid) || 0) + fpRound2_(it.Kg)));
    }

    // Tablas destino
    const compras = fpGetTable_(FP_NAMED_RANGES.COMPRAS);
    const eg = fpGetTable_(FP_NAMED_RANGES.EGRESOS);

    // Buscar un bloque contiguo de filas libres en COMPRAS (tamaño = items.length)
    const findEmptyBlock_ = (values, colIdx, need) => {
      const v = values || [];
      if (need <= 0) return -1;
      for (let i = 1; i + need - 1 < v.length; i++) {
        let ok = true;
        for (let k = 0; k < need; k++) {
          if (fpTrim_((v[i + k] || [])[colIdx])) { ok = false; break; }
        }
        if (ok) return i;
      }
      return -1;
    };

    const compraStartIdx = findEmptyBlock_(compras.values, 0, items.length); // CompraID
    if (compraStartIdx < 0) return fpFail_('COMPRAS sin espacio. Aumentá FP_TABLE_SIZES.COMPRAS_ROWS y re-ejecutá fpInit().');
    const egEmptyIdx = fpFirstEmptyRowIndex_(eg.values, 0); // Fecha
    if (egEmptyIdx < 0) return fpFail_('EGRESOS sin espacio. Aumentá FP_TABLE_SIZES.EGRESOS_ROWS y re-ejecutá fpInit().');

    const compraId = fpGenId_('COM');

    // 1) Validar que existan todos los productos antes de tocar stock (atomicidad)
    for (const pid of kgAddByProd.keys()) {
      const rowIdx = prodIndexById.get(pid);
      if (rowIdx == null || rowIdx < 1) return fpFail_('Producto no encontrado o desactivado: ' + pid);
    }

    const costoKgFromProdRow_ = (row) => {
      // Regla: costo/kg = PrecioLista del producto (si falta, fallback suave).
      const lista = fpToNumber_(fpGetByHeader_(pt, row, 'PrecioLista', 5), 0);
      if (lista > 0) return fpRound2_(lista);
      const minor = fpToNumber_(fpGetByHeader_(pt, row, 'PrecioMinorista', 4), 0);
      if (minor > 0) return fpRound2_(minor);
      const legacy = fpToNumber_(fpGetByHeader_(pt, row, 'PrecioUnitario', 2), 0);
      return fpRound2_(legacy);
    };

    // Calculamos filas de compra (ya con CostoKg derivado del backend)
    const itemRows = items.map(it => {
      const pid = fpTrim_(it.ProductoID);
      const rowIdx = prodIndexById.get(pid);
      const row = pt.values[rowIdx] || [];
      const costoKg = costoKgFromProdRow_(row);
      if (!costoKg || costoKg <= 0) {
        throw new Error('El producto no tiene Precio de lista (PrecioLista) cargado: ' + pid);
      }
      const kg = fpRound2_(it.Kg);
      const total = fpRound2_(kg * fpRound2_(costoKg));
      return { ProductoID: pid, Kg: kg, CostoKg: fpRound2_(costoKg), Total: total };
    });
    const totalCompra = fpRound2_(itemRows.reduce((a, x) => a + fpRound2_(x.Total), 0));

    // 2) Actualizar stock (por producto; rollback si algo falla después)
    const prevProdRows = new Map(); // ProductoID -> prevRow (array)
    for (const [pid, kgAdd] of kgAddByProd.entries()) {
      const rowIdx = prodIndexById.get(pid);
      const row = pt.values[rowIdx];
      const prev = row.slice();
      while (prev.length < FP_HEADERS.PRODUCTOS.length) prev.push('');
      prevProdRows.set(pid, prev);
      const curStock = fpReadStockKg_(pt, row, stockColIdx);
      const newStock = fpNormStockKg_(curStock + fpRound2_(kgAdd));
      const next = row.slice();
      while (next.length < FP_HEADERS.PRODUCTOS.length) next.push('');
      next[stockColIdx] = newStock;
      fpWriteRowAt_(pt.range, rowIdx, next.slice(0, FP_HEADERS.PRODUCTOS.length));
    }

    let egSheetRow = 0;
    let wroteEgreso = false;
    const wroteCompraIdxs = [];
    try {
      // 3) Crear egreso automático
      const cat = fpTitleCase_('Compra mercadería');
      const nameOf_ = (pid) => {
        const idx = prodIndexById.get(pid);
        if (idx == null || idx < 1) return pid;
        const r = pt.values[idx] || [];
        return fpTrim_(r[1]) || pid;
      };
      const preview = itemRows.slice(0, 6).map(it => `${nameOf_(it.ProductoID)} — ${fpRound2_(it.Kg)} Kg x ${fpRound2_(it.CostoKg)}`).join(' | ');
      let egDesc = `Compra mercadería (CompraID: ${compraId}): ${preview}`;
      if (itemRows.length > 6) egDesc += ` | +${itemRows.length - 6} más`;
      if (proveedor) egDesc += ` | Proveedor: ${proveedor}`;
      if (descripcion) egDesc += ` | ${descripcion}`;
      fpWriteRowAt_(eg.range, egEmptyIdx, [fecha, cat, egDesc, totalCompra]);
      wroteEgreso = true;
      egSheetRow = eg.range.getRow() + egEmptyIdx; // headerRow + rowIndexInValues

      // 4) Registrar compra (1 fila por ítem, CompraID común)
      for (let i = 0; i < itemRows.length; i++) {
        const it = itemRows[i];
        const productoNombre = nameOf_(it.ProductoID);
        fpWriteRowAt_(compras.range, compraStartIdx + i, [
          compraId,
          fecha,
          dia,
          it.ProductoID,
          productoNombre,
          fpRound2_(it.Kg),
          fpRound2_(it.CostoKg),
          fpRound2_(it.Total),
          proveedor,
          descripcion,
          egSheetRow || '',
        ]);
        wroteCompraIdxs.push(compraStartIdx + i);
      }
    } catch (e2) {
      // rollback stock (por producto)
      for (const [pid, prev] of prevProdRows.entries()) {
        try {
          const rowIdx = prodIndexById.get(pid);
          if (rowIdx != null && rowIdx >= 1) fpWriteRowAt_(pt.range, rowIdx, prev.slice(0, FP_HEADERS.PRODUCTOS.length));
        } catch (e3) {}
      }
      // best effort rollback de egreso/compra (limpiar filas)
      try {
        if (wroteEgreso) {
          const r = eg.range.getRow() + egEmptyIdx;
          eg.range.getSheet().getRange(r, eg.range.getColumn(), 1, eg.range.getNumColumns()).clearContent();
        }
      } catch (e4) {}
      try {
        if (wroteCompraIdxs.length) {
          for (const idx of wroteCompraIdxs) {
            const r = compras.range.getRow() + idx;
            compras.range.getSheet().getRange(r, compras.range.getColumn(), 1, compras.range.getNumColumns()).clearContent();
          }
        }
      } catch (e5) {}
      throw e2;
    }

    refreshReportes();
    return fpOk_('Compra registrada', { CompraID: compraId, EgresoRow: egSheetRow, Total: totalCompra });
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * listCompras(filters):
 * - filters opcional: { desde:'dd/MM/yyyy', hasta:'dd/MM/yyyy', producto:string, proveedor:string, limit:number }
 * - Agrupa por CompraID (1 fila por compra) para mostrar en el modal.
 */
function listCompras(filters) {
  try {
    const f = filters || {};
    const limit = Math.max(1, Math.min(5000, fpToNumber_(f.limit, 400)));
    const qProd = fpTrim_(f.producto).toLowerCase();
    const qProv = fpTrim_(f.proveedor).toLowerCase();

    const diaKey_ = (diaStr) => {
      const s = fpTrim_(diaStr);
      const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
      if (!m) return 0;
      return Number(m[3] + m[2] + m[1]); // yyyymmdd
    };
    const desdeKey = f.desde ? diaKey_(f.desde) : 0;
    const hastaKey = f.hasta ? diaKey_(f.hasta) : 0;

    const t = fpGetTable_(FP_NAMED_RANGES.COMPRAS);
    const values = t.values || [];
    const baseRow = t.range.getRow();
    const baseCol = t.range.getColumn();
    const maxRow = baseRow + t.range.getNumRows() - 1;

    const idx = (name, fallback) => {
      const i = fpHeaderIndex_(t.headers || [], name);
      return i >= 0 ? i : fallback;
    };
    const iCompraId = idx('CompraID', 0);
    const iFechaHora = idx('FechaHora', 1);
    const iDia = idx('Día (dd/MM/yyyy)', 2);
    const iProdId = idx('ProductoID', 3);
    const iProd = idx('Producto', 4);
    const iKg = idx('Kg', 5);
    const iCosto = idx('CostoKg', 6);
    const iTotal = idx('Total', 7);
    const iProv = idx('Proveedor', 8);
    const iDesc = idx('Descripción', 9);
    const iEgresoRow = idx('EgresoRow', 10);

    const groups = new Map(); // CompraID -> agg
    for (let i = 1; i < values.length; i++) {
      const row = values[i] || [];
      const compraId = fpTrim_(row[iCompraId]);
      if (!compraId) continue;

      // Importante: la columna "Día" puede ser string o Date (Sheets suele auto-convertir).
      // Usamos el normalizador robusto para ambos.
      const dia = fpDiaStrFromCell_(row[iDia]) || fpDiaStrFromCell_(row[iFechaHora]);
      const dk = diaKey_(dia);
      if (!dk) continue;
      if (desdeKey && dk < desdeKey) continue;
      if (hastaKey && dk > hastaKey) continue;

      const prodId = fpTrim_(row[iProdId]);
      const prod = fpTrim_(row[iProd]);
      const prov = fpTrim_(row[iProv]);
      const desc = fpTrim_(row[iDesc]);

      if (qProv) {
        if (!prov.toLowerCase().includes(qProv)) continue;
      }

      const rowTotal = Math.round(fpToNumber_(row[iTotal], 0) * 100) / 100;
      const hay = (prodId + ' ' + prod).toLowerCase();
      const matchProd = !qProd || hay.includes(qProd);

      let g = groups.get(compraId);
      if (!g) {
        g = {
          CompraID: compraId,
          Dia: dia,
          DiaKey: dk,
          Total: 0,
          Proveedor: prov,
          Descripcion: desc,
          MatchProd: false,
        };
        groups.set(compraId, g);
      }
      g.Total = Math.round((g.Total + rowTotal) * 100) / 100;
      if (!g.Proveedor && prov) g.Proveedor = prov;
      if (!g.Descripcion && desc) g.Descripcion = desc;
      g.MatchProd = g.MatchProd || !!matchProd;
    }

    const out = [];
    for (const g of groups.values()) {
      if (qProd && !g.MatchProd) continue;
      out.push({
        CompraID: g.CompraID,
        Dia: g.Dia,
        Total: Math.round(fpToNumber_(g.Total, 0) * 100) / 100,
        Proveedor: g.Proveedor || '',
        Descripcion: g.Descripcion || '',
      });
    }

    out.sort((a, b) => {
      const ak = diaKey_(a.Dia);
      const bk = diaKey_(b.Dia);
      if (bk !== ak) return bk - ak;
      return String(b.CompraID || '').localeCompare(String(a.CompraID || ''));
    });

    return fpOk_('OK', out.slice(0, limit));
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getCompraItems(compraId):
 * Retorna los productos asociados a una compra (agrupados por producto + costo) para mostrar en el modal.
 */
function getCompraItems(compraId) {
  try {
    const id = fpTrim_(compraId);
    if (!id) return fpFail_('CompraID es obligatorio.');

    const t = fpGetTable_(FP_NAMED_RANGES.COMPRAS);
    const values = t.values || [];
    const idx = (name, fallback) => {
      const i = fpHeaderIndex_(t.headers || [], name);
      return i >= 0 ? i : fallback;
    };
    const iCompraId = idx('CompraID', 0);
    const iProdId = idx('ProductoID', 3);
    const iProd = idx('Producto', 4);
    const iKg = idx('Kg', 5);
    const iCosto = idx('CostoKg', 6);
    const iTotal = idx('Total', 7);

    const agg = new Map(); // key -> {Producto, Kg, CostoKg, Total}
    for (let i = 1; i < values.length; i++) {
      const row = values[i] || [];
      const cid = fpTrim_(row[iCompraId]);
      if (cid !== id) continue;
      const pid = fpTrim_(row[iProdId]) || '';
      const nombre = fpTrim_(row[iProd]) || pid || 'Sin producto';
      const kg = fpRound2_(fpToNumber_(row[iKg], 0));
      const costo = fpRound2_(fpToNumber_(row[iCosto], 0));
      const tot = fpRound2_(fpToNumber_(row[iTotal], 0));
      const key = pid + '|' + costo;
      const cur = agg.get(key) || { ProductoID: pid, Producto: nombre, Kg: 0, CostoKg: costo, Total: 0 };
      cur.Kg = fpRound2_(cur.Kg + kg);
      cur.Total = fpRound2_(cur.Total + tot);
      agg.set(key, cur);
    }

    const items = Array.from(agg.values());
    items.sort((a, b) => (b.Total - a.Total) || String(a.Producto).localeCompare(String(b.Producto)));
    return fpOk_('OK', items);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function uploadComprobante(blob, nombre) {
  try {
    if (!blob) return fpFail_('No se recibió archivo.');
    const fileName = fpTrim_(nombre) || ('comprobante_' + new Date().getTime());

    const root = fpEnsureDriveFolder_('Avicola Baccaro');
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

function uploadComprobanteEncoded(payload) {
  try {
    const p = payload || {};
    const dataBase64 = fpTrim_(p.dataBase64 || '');
    if (!dataBase64) return fpFail_('Formulario inválido o sin archivo.');

    const mimeType = fpTrim_(p.mimeType || '') || 'application/octet-stream';
    const nombre = fpTrim_(p.fileName || '') || ('comprobante_' + new Date().getTime());
    const bytes = Utilities.base64Decode(dataBase64);
    if (!bytes || !bytes.length) return fpFail_('Formulario inválido o sin archivo.');

    const blob = Utilities.newBlob(bytes, mimeType, nombre);
    return uploadComprobante(blob, nombre);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Comprobantes Mercado Pago (gestión)
 * - Lista pagos MP (pendientes o todos) desde PAGOS.
 * - Permite adjuntar URL a una venta/pago ya registrado.
 */
function listComprobantesMercadoPago(filters) {
  try {
    const f = filters || {};
    const pendingOnly = (typeof f.pendingOnly === 'boolean') ? f.pendingOnly : (String(f.pendingOnly || '').toLowerCase() === 'true');
    const desde = fpTrim_(f.desde || '');
    const hasta = fpTrim_(f.hasta || '');
    const limit = Math.max(1, Math.min(1000, fpToNumber_(f.limit, 250)));

    // Lectura robusta: preferimos leer desde la hoja (getLastRow) para no depender del tamaño del named range.
    // (Muchos usuarios cargan filas manualmente y el named range queda corto.)
    const ss = fpSs_();
    const pagosSh = ss.getSheetByName(FP_SHEETS.PAGOS);
    const cliSh = ss.getSheetByName(FP_SHEETS.CLIENTES);

    const toKey_ = (diaStr) => {
      // dd/MM/yyyy -> yyyyMMdd
      const s = fpTrim_(diaStr);
      if (!/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return '';
      return s.substring(6, 10) + s.substring(3, 5) + s.substring(0, 2);
    };
    const kDesde = desde ? toKey_(desde) : '';
    const kHasta = hasta ? toKey_(hasta) : '';

    const isMp_ = (v) => {
      const s = String(v || '').toLowerCase().replace(/\s+/g, '');
      return s === 'mercadopago' || s === 'mercado_pago' || s === 'mp';
    };

    // Cliente nombre
    let cliT = [];
    try {
      if (cliSh) {
        const lr = Math.max(1, cliSh.getLastRow());
        cliT = cliSh.getRange(1, 1, lr, FP_HEADERS.CLIENTES.length).getValues();
      } else {
        cliT = fpGetTable_(FP_NAMED_RANGES.CLIENTES).values;
      }
    } catch (e) {
      cliT = [];
    }
    const cliNameById = new Map();
    for (let i = 1; i < cliT.length; i++) {
      const id = fpTrim_(cliT[i][0]);
      if (!id) continue;
      cliNameById.set(id, fpTrim_(cliT[i][1]) || id);
    }

    let pagosT = [];
    try {
      if (pagosSh) {
        const lr = Math.max(1, pagosSh.getLastRow());
        pagosT = pagosSh.getRange(1, 1, lr, FP_HEADERS.PAGOS.length).getValues();
      } else {
        pagosT = fpGetTable_(FP_NAMED_RANGES.PAGOS).values;
      }
    } catch (e) {
      pagosT = [];
    }
    const out = [];
    for (let i = 1; i < pagosT.length; i++) {
      const row = pagosT[i];
      const dia = fpDiaStrFromCell_(row[0]);
      const key = dia ? toKey_(dia) : '';
      // Si hay filtros por fecha, necesitamos una clave comparable; si no, no descartamos la fila.
      if ((kDesde || kHasta) && !key) continue;
      if (kDesde && key < kDesde) continue;
      if (kHasta && key > kHasta) continue;

      const formaPago = fpTrim_(row[5]);
      if (!isMp_(formaPago)) continue;

      const cmp = fpTrim_(row[7]);
      const isPending = (!cmp || cmp === 'PENDIENTE');
      if (pendingOnly && !isPending) continue;

      const clienteId = fpTrim_(row[3]);
      const cliente = cliNameById.get(clienteId) || clienteId || '';
      out.push({
        Dia: dia || fpTrim_(row[0]) || '',
        Hora: fpTrim_(row[1]) || '',
        Cliente: cliente,
        ClienteID: clienteId,
        VehiculoID: fpTrim_(row[4]) || '',
        VentaID: fpTrim_(row[2]) || '',
        Monto: fpToNumber_(row[6], 0),
        ComprobanteURL: cmp || '',
        Estado: isPending ? 'Pendiente' : 'Cargado',
      });
    }

    // Orden: más nuevo primero (dia+hora)
    const toSortKey_ = (x) => {
      const k = toKey_(x.Dia);
      const h = String(x.Hora || '').replace(/[^0-9]/g, '').padEnd(6, '0');
      return (k || '') + h;
    };
    out.sort((a, b) => toSortKey_(b).localeCompare(toSortKey_(a)));

    return fpOk_('OK', { items: out.slice(0, limit) });
  } catch (e) {
    return fpFail_(e.message);
  }
}

function setComprobanteMercadoPago(ventaId, comprobanteUrl) {
  try {
    const vId = fpTrim_(ventaId);
    const url = fpTrim_(comprobanteUrl);
    if (!vId) return fpFail_('VentaID es obligatorio.');
    if (!url) return fpFail_('ComprobanteURL es obligatorio.');

    const ss = fpSs_();
    const pagosSh = ss.getSheetByName(FP_SHEETS.PAGOS);
    let pagosRange = null;
    let pagosValues = null;
    if (pagosSh) {
      const lr = Math.max(1, pagosSh.getLastRow());
      pagosRange = pagosSh.getRange(1, 1, lr, FP_HEADERS.PAGOS.length);
      pagosValues = pagosRange.getValues();
    } else {
      const pagosTable = fpGetTable_(FP_NAMED_RANGES.PAGOS);
      pagosRange = pagosTable.range;
      pagosValues = pagosTable.values;
      if (pagosRange.getNumColumns() !== FP_HEADERS.PAGOS.length) throw new Error('PAGOS schema desactualizado');
    }

    const isMp_ = (v) => {
      const s = String(v || '').toLowerCase().replace(/\s+/g, '');
      return s === 'mercadopago' || s === 'mercado_pago' || s === 'mp';
    };

    let updated = 0;
    let totalMp = 0;
    let info = null; // {dia,hora,clienteId,vehiculoId}
    for (let i = 1; i < pagosValues.length; i++) {
      const row = pagosValues[i];
      const rid = fpTrim_(row[2]);
      if (!rid) continue;
      if (rid !== vId) continue;
      const formaPago = fpTrim_(row[5]);
      if (!isMp_(formaPago)) continue;

      const old = fpTrim_(row[7]);
      // Solo actualiza si estaba pendiente / vacío, para no pisar uno cargado
      if (old && old !== 'PENDIENTE') continue;

      // Actualiza solo columna ComprobanteURL (H) para no pisar formatos/valores.
      pagosRange.getCell(i + 1, 8).setValue(url);
      updated++;
      totalMp += fpToNumber_(row[6], 0);
      if (!info) {
        info = {
          dia: fpDiaStrFromCell_(row[0]),
          hora: fpTrim_(row[1]) || fpNowTime_(),
          clienteId: fpTrim_(row[3]),
          vehiculoId: fpTrim_(row[4]),
        };
      }
    }

    if (!updated) return fpFail_('No se encontraron pagos Mercado Pago pendientes para esa venta (o ya tiene comprobante).');

    // Log en COMPROBANTES
    try {
      fpUpsertComprobanteByUrl_(url, {
        dia: (info && info.dia) ? info.dia : fpNowDay_(),
        hora: (info && info.hora) ? info.hora : fpNowTime_(),
        vehiculoId: (info && info.vehiculoId) ? info.vehiculoId : '',
        clienteId: (info && info.clienteId) ? info.clienteId : '',
        productoId: 'Múltiples',
        formaPago: 'Mercado Pago',
        total: Math.round(totalMp * 100) / 100,
      });
    } catch (e) {}

    refreshReportes();
    return fpOk_('Comprobante actualizado', { updated: updated, ventaId: vId, comprobanteUrl: url });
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
    // Nota: Excluye pagos de Mercado Pago sin comprobante (PENDIENTE o vacío) del balance
    sh.getRange(4, 1, 1, 2).setValues([['Ventas del día por Forma de pago', 'Total']]);
    // Excluye filas de cobro c/c en PAGOS (VentaID tipo COB_<uuid>) — no son ventas de mercadería
    sh.getRange(5, 1).setFormula(
      '=IFERROR(' +
        'QUERY(PAGOS,"select Col6, sum(Col7) where Col1 = \'"&TEXT(TODAY(),"dd/MM/yyyy")&"\' and Col6 <> \'Cuenta corriente\' and not Col3 matches \'^COB_\' and (Col6 <> \'Mercado Pago\' or (Col8 <> \'PENDIENTE\' and Col8 <> \'\')) group by Col6 label sum(Col7) \'\'",1),' +
        'IFERROR(QUERY(VENTAS,"select Col8, sum(Col9) where Col1 = \'"&TEXT(TODAY(),"dd/MM/yyyy")&"\' and Col8 <> \'Cuenta corriente\' group by Col8 label sum(Col9) \'\'",1),{"Sin datos",0})' +
      ')'
    );

    // Ventas del mes por pago (D4:E??)
    sh.getRange(4, 4, 1, 2).setValues([['Ventas del mes por Forma de pago', 'Total']]);
    // Filtra por mes/año usando MID sobre "dd/MM/yyyy" -> desde 4, largo 7 => "MM/yyyy"
    // Nota: Excluye pagos de Mercado Pago sin comprobante (PENDIENTE o vacío) del balance
    // Incluye VentaID (Col2) para excluir cobros c/c (COB_*)
    sh.getRange(5, 4).setFormula(
      '=IFERROR(' +
        'QUERY({MID(INDEX(PAGOS,0,1),4,7),INDEX(PAGOS,0,3),INDEX(PAGOS,0,6),INDEX(PAGOS,0,7),INDEX(PAGOS,0,8)},"select Col3, sum(Col4) where Col1 = \'"&TEXT(TODAY(),"MM/yyyy")&"\' and Col3 <> \'Cuenta corriente\' and not Col2 matches \'^COB_\' and (Col3 <> \'Mercado Pago\' or (Col5 <> \'PENDIENTE\' and Col5 <> \'\')) group by Col3 label sum(Col4) \'\'",1),' +
        'IFERROR(QUERY({MID(INDEX(VENTAS,0,1),4,7),INDEX(VENTAS,0,8),INDEX(VENTAS,0,9)},"select Col2, sum(Col3) where Col1 = \'"&TEXT(TODAY(),"MM/yyyy")&"\' and Col2 <> \'Cuenta corriente\' group by Col2 label sum(Col3) \'\'",1),{"Sin datos",0})' +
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
 * Heurística: Repartidor si hay vehículo con vendedor asignado; si no, Admin (compras siempre Admin).
 */
function fpOrigenMovimiento_(tipo, vehId, infoVeh) {
  if (fpTrim_(tipo) === 'COMPRA') return 'Admin';
  const v = fpTrim_(vehId);
  if (!v) return 'Admin';
  const iv = infoVeh || { vendedorId: '' };
  return fpTrim_(iv.vendedorId) ? 'Repartidor' : 'Admin';
}

/**
 * Movimientos recientes unificados (ventas, cobros c/c, compras, egresos) para el modal Reportes — "Ver detalles".
 * Orden descendente por fecha/hora. `limit` hasta 5000 (por defecto 2000) para paginar en cliente.
 */
function getMovimientosRecientesReporte(limitOpt) {
  try {
    const limit = Math.max(1, Math.min(5000, fpToNumber_(limitOpt, 2000)));

    // Una sola lectura por maestro + Map O(1): evita miles de fpFindRowIndexById_ / fpGetTable_ repetidos.
    const cliMap = new Map();
    try {
      const t = fpGetTable_(FP_NAMED_RANGES.CLIENTES).values;
      for (let i = 1; i < t.length; i++) {
        const id = fpTrim_(t[i][0]);
        if (!id) continue;
        cliMap.set(id, fpTrim_(t[i][1]) || id);
      }
    } catch (eC) {}
    const vendMap = new Map();
    try {
      const t = fpGetTable_(FP_NAMED_RANGES.VENDEDORES).values;
      for (let i = 1; i < t.length; i++) {
        const id = fpTrim_(t[i][0]);
        if (!id) continue;
        vendMap.set(id, fpTrim_(t[i][1]) || id);
      }
    } catch (eV) {}
    const vehInfoMap = new Map(); // vehId -> { label, vendedorId }
    try {
      const t = fpGetTable_(FP_NAMED_RANGES.VEHICULOS).values;
      for (let i = 1; i < t.length; i++) {
        const id = fpTrim_(t[i][0]);
        if (!id) continue;
        const placa = fpTrim_(t[i][1]);
        const modelo = fpTrim_(t[i][2]);
        const vendId = fpTrim_(t[i][3]);
        const label = (placa + (modelo ? ' / ' + modelo : '')) || id;
        vehInfoMap.set(id, { label: label || '—', vendedorId: vendId });
      }
    } catch (eVe) {}
    const prodMap = new Map();
    try {
      const t = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS).values;
      for (let i = 1; i < t.length; i++) {
        const id = fpTrim_(t[i][0]);
        if (!id) continue;
        prodMap.set(id, fpTrim_(t[i][1]) || id);
      }
    } catch (eP) {}

    const nombreCliente_ = (id) => cliMap.get(fpTrim_(id)) || fpTrim_(id) || '—';
    const nombreVendedor_ = (id) => vendMap.get(fpTrim_(id)) || fpTrim_(id) || '—';
    const infoVehiculo_ = (vehId) => {
      const v = fpTrim_(vehId);
      if (!v) return { label: '—', vendedorId: '' };
      return vehInfoMap.get(v) || { label: v || '—', vendedorId: '' };
    };
    const nombreProducto_ = (id) => prodMap.get(fpTrim_(id)) || fpTrim_(id) || '—';

    const sortKey_ = (diaStr, horaStr) => {
      const d = fpDiaStrFromCell_(diaStr);
      const h = fpTrim_(horaStr || '');
      if (!d) return 0;
      const p = d.split('/');
      if (p.length !== 3) return 0;
      const day = parseInt(p[0], 10);
      const month = parseInt(p[1], 10) - 1;
      const year = parseInt(p[2], 10);
      let hh = 0; let mm = 0; let ss = 0;
      const m = /^(\d{1,2}):(\d{1,2}):(\d{1,2})$/.exec(h);
      if (m) {
        hh = parseInt(m[1], 10);
        mm = parseInt(m[2], 10);
        ss = parseInt(m[3], 10);
      }
      return new Date(year, month, day, hh, mm, ss).getTime();
    };

    const out = [];
    let pagosT = null;
    try {
      pagosT = fpGetTable_(FP_NAMED_RANGES.PAGOS).values;
    } catch (ePt) {}

    // VentaID (col 2) -> VehículoID (col 5): un barrido; evita O(#cobros × #pagos) en vehPorRef.
    const vehIdByVentaRef = new Map();
    if (pagosT && pagosT.length > 1) {
      for (let j = 1; j < pagosT.length; j++) {
        const ref = fpTrim_(pagosT[j][2]);
        if (!ref || vehIdByVentaRef.has(ref)) continue;
        vehIdByVentaRef.set(ref, fpTrim_(pagosT[j][4]));
      }
    }

    // 1) Ventas agrupadas por VentaID
    try {
      const vt = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
      const groups = new Map();
      for (let i = 1; i < vt.length; i++) {
        const r = vt[i];
        const ventaId = fpTrim_(r[9]);
        if (!ventaId) continue;
        if (!groups.has(ventaId)) groups.set(ventaId, []);
        groups.get(ventaId).push(r);
      }
      groups.forEach((rows, ventaId) => {
        if (!rows.length) return;
        let total = 0;
        const lines = [];
        let dia = '';
        let hora = '';
        let vehId = '';
        let cliId = '';
        rows.forEach((r) => {
          total += fpToCcMoney_(r[8]);
          if (!dia) dia = fpDiaStrFromCell_(r[0]);
          if (!hora) hora = fpHoraStrFromCell_(r[1]);
          if (!vehId) vehId = fpTrim_(r[2]);
          if (!cliId) cliId = fpTrim_(r[3]);
          const pid = fpTrim_(r[4]);
          const kg = fpToNumber_(r[5], 0);
          const sub = fpToCcMoney_(r[8]);
          lines.push(`${nombreProducto_(pid)} × ${kg} Kg — ${fpToCcMoney_(sub).toFixed(2).replace('.', ',')}`);
        });
        const iv = infoVehiculo_(vehId);
        out.push({
          tipo: 'VENTA',
          tipoLabel: 'Venta',
          sortKey: sortKey_(dia, hora),
          fechaHora: `${dia || ''} ${hora || ''}`.trim(),
          cliente: nombreCliente_(cliId),
          vehiculo: iv.label,
          repartidor: iv.vendedorId ? nombreVendedor_(iv.vendedorId) : '—',
          origen: fpOrigenMovimiento_('VENTA', vehId, iv),
          total: fpToCcMoney_(total),
          refId: ventaId,
          movimientoId: '',
          detalle: lines.join('\n'),
        });
      });
    } catch (e) {}

    // 2) Cobros cuenta corriente (hoja Cuenta corriente, Tipo COBRO)
    const cobroRefIdsEmitidos = new Set();
    try {
      const ccT = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE).values;
      for (let i = 1; i < ccT.length; i++) {
        const row = ccT[i];
        if (fpTrim_(row[3]) !== 'COBRO') continue;
        const dia = fpDiaStrFromCell_(row[0]);
        const hora = fpHoraStrFromCell_(row[1]);
        const cliId = fpTrim_(row[2]);
        const refId = fpTrim_(row[4]);
        const monto = fpToCcMoney_(row[6]);
        const cobrado = Math.abs(monto);
        const vehId = vehIdByVentaRef.get(refId) || '';
        const iv = vehId ? infoVehiculo_(vehId) : { label: '—', vendedorId: '' };
        cobroRefIdsEmitidos.add(refId);
        const movIdCc = fpTrim_(row[7]);
        out.push({
          tipo: 'COBRO_CC',
          tipoLabel: 'Cobro cuenta corriente',
          sortKey: sortKey_(dia, hora || '00:00:00'),
          fechaHora: `${dia || ''} ${hora || ''}`.trim(),
          cliente: nombreCliente_(cliId),
          vehiculo: iv.label,
          repartidor: iv.vendedorId ? nombreVendedor_(iv.vendedorId) : '—',
          origen: fpOrigenMovimiento_('COBRO_CC', vehId, iv),
          total: cobrado,
          refId: refId,
          movimientoId: movIdCc,
          detalle: fpTrim_(row[5]) || 'Cobro',
        });
      }
    } catch (e) {}

    // 2b) Cobros solo en PAGOS (COB_*), p. ej. si la fila en CUENTA_CORRIENTE no se listó bien
    try {
      if (pagosT && pagosT.length > 1) {
        const grupos = new Map(); // ventaId COB_ -> { dia, hora, clienteId, vehId, partes: [], total }
        for (let j = 1; j < pagosT.length; j++) {
          const r = pagosT[j];
          const vid = fpTrim_(r[2]);
          if (!/^COB_/i.test(vid)) continue;
          if (cobroRefIdsEmitidos.has(vid)) continue;
          const dia = fpDiaStrFromCell_(r[0]);
          const hora = fpHoraStrFromCell_(r[1]);
          const cliId = fpTrim_(r[3]);
          const vehId = fpTrim_(r[4]);
          const fp = fpTrim_(r[5]) || '—';
          const m = fpToCcMoney_(r[6]);
          if (!grupos.has(vid)) {
            grupos.set(vid, { dia, hora, clienteId: cliId, vehId, partes: [], total: 0 });
          }
          const g = grupos.get(vid);
          if (dia) g.dia = dia;
          if (hora) g.hora = hora;
          if (cliId) g.clienteId = cliId;
          if (vehId) g.vehId = vehId;
          g.partes.push(`${fp}: ${fpToCcMoney_(m).toFixed(2).replace('.', ',')}`);
          g.total = fpToCcMoney_(g.total + m);
        }
        grupos.forEach((g, vid) => {
          const iv = g.vehId ? infoVehiculo_(g.vehId) : { label: '—', vendedorId: '' };
          const total = g.total || 0;
          out.push({
            tipo: 'COBRO_CC',
            tipoLabel: 'Cobro cuenta corriente',
            sortKey: sortKey_(g.dia, g.hora || '00:00:00'),
            fechaHora: `${g.dia || ''} ${g.hora || ''}`.trim(),
            cliente: nombreCliente_(g.clienteId),
            vehiculo: iv.label,
            repartidor: iv.vendedorId ? nombreVendedor_(iv.vendedorId) : '—',
            origen: fpOrigenMovimiento_('COBRO_CC', g.vehId, iv),
            total: Math.abs(total),
            refId: vid,
            movimientoId: '',
            detalle: (g.partes && g.partes.length) ? g.partes.join(' · ') : 'Cobro',
          });
        });
      }
    } catch (e2b) {}

    // 3) Compras de mercadería (1 fila por CompraID)
    try {
      const cT = fpGetTable_(FP_NAMED_RANGES.COMPRAS).values;
      const compraGroups = new Map();
      for (let i = 1; i < cT.length; i++) {
        const row = cT[i];
        const cid = fpTrim_(row[0]);
        if (!cid) continue;
        if (!compraGroups.has(cid)) compraGroups.set(cid, []);
        compraGroups.get(cid).push(row);
      }
      compraGroups.forEach((rows, cid) => {
        if (!rows.length) return;
        const first = rows[0];
        const dia = fpDiaStrFromCell_(first[2]);
        let hora = '';
        if (first[1] instanceof Date) {
          hora = Utilities.formatDate(first[1], fpTz_(), 'HH:mm:ss');
        } else {
          hora = fpHoraStrFromCell_(first[1]);
        }
        let total = 0;
        const lines = [];
        const prov = fpTrim_(first[8] || '');
        rows.forEach((r) => {
          total = fpToCcMoney_(total + fpToCcMoney_(r[7]));
          const prod = fpTrim_(r[4] || r[3]);
          const kg = fpToNumber_(r[5], 0);
          lines.push(`${prod} × ${kg} Kg`);
        });
        const det = lines.join(' · ') + (prov ? ' · Prov: ' + prov : '');
        out.push({
          tipo: 'COMPRA',
          tipoLabel: 'Compra mercadería',
          sortKey: sortKey_(dia, hora || '00:00:00'),
          fechaHora: `${dia || ''} ${hora || ''}`.trim(),
          cliente: '—',
          vehiculo: '—',
          repartidor: '—',
          origen: 'Admin',
          total: fpToCcMoney_(total),
          refId: cid,
          movimientoId: '',
          detalle: det,
        });
      });
    } catch (e) {}

    // 4) Egresos (1 fila = 1 movimiento; refId EGR@<índice fila en values> para detalle)
    try {
      const eT = fpGetTable_(FP_NAMED_RANGES.EGRESOS).values;
      for (let i = 1; i < eT.length; i++) {
        const row = eT[i];
        if (!row || row.length < 4) continue;
        const fechaRaw = row[0];
        const cat = fpTrim_(row[1]);
        const desc = fpTrim_(row[2]);
        const monto = fpToCcMoney_(row[3]);
        if (!fechaRaw && fechaRaw !== 0 && !cat && !desc && !monto) continue;
        if (!monto && monto !== 0) continue;
        let dia = '';
        let hora = '00:00:00';
        if (fechaRaw instanceof Date) {
          dia = Utilities.formatDate(fechaRaw, fpTz_(), 'dd/MM/yyyy');
          hora = Utilities.formatDate(fechaRaw, fpTz_(), 'HH:mm:ss');
        } else {
          dia = fpDiaStrFromCell_(fechaRaw);
          if (!dia) {
            const s = fpTrim_(String(fechaRaw || ''));
            const dTry = s ? new Date(s) : null;
            if (dTry && !isNaN(dTry.getTime())) {
              dia = Utilities.formatDate(dTry, fpTz_(), 'dd/MM/yyyy');
              hora = Utilities.formatDate(dTry, fpTz_(), 'HH:mm:ss');
            }
          } else {
            const hPart = fpHoraStrFromCell_(fechaRaw);
            if (hPart) hora = hPart;
          }
        }
        if (!dia) continue;
        const refEgr = 'EGR@' + i;
        out.push({
          tipo: 'EGRESO',
          tipoLabel: 'Egreso',
          sortKey: sortKey_(dia, hora),
          fechaHora: `${dia} ${hora}`.trim(),
          cliente: cat || '—',
          categoria: cat,
          vehiculo: '—',
          repartidor: '—',
          origen: 'Admin',
          total: Math.abs(monto),
          refId: refEgr,
          movimientoId: '',
          detalle: desc || (cat ? 'Egreso: ' + cat : 'Egreso'),
        });
      }
    } catch (eEgr) {}

    out.sort((a, b) => (b.sortKey || 0) - (a.sortKey || 0));
    const data = out.slice(0, limit).map((x) => {
      const { sortKey, ...rest } = x;
      return rest;
    });
    return fpOk_('OK', data);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Detalle para modal secundario (ítems, stock estimado en venta/compra, pagos en ventas, saldos c/c).
 * VENTA incluye desglose desde PAGOS (efectivo, MP, cuenta corriente, etc.).
 * @param {string} tipo VENTA | COMPRA | COBRO_CC | EGRESO
 * @param {string} refId VentaID, CompraID, RefID del cobro o EGR@<fila>
 */
function getMovimientoDetalleReporte(tipo, refId) {
  try {
    const t = fpTrim_(tipo);
    const id = fpTrim_(refId);
    if (!t || !id) return fpFail_('tipo y refId son obligatorios.');

    const sortKeyDet_ = (diaStr, horaStr) => {
      const d = fpDiaStrFromCell_(diaStr);
      const h = fpTrim_(horaStr || '');
      if (!d) return 0;
      const p = d.split('/');
      if (p.length !== 3) return 0;
      const day = parseInt(p[0], 10);
      const month = parseInt(p[1], 10) - 1;
      const year = parseInt(p[2], 10);
      let hh = 0; let mm = 0; let ss = 0;
      const m = /^(\d{1,2}):(\d{1,2}):(\d{1,2})$/.exec(h);
      if (m) {
        hh = parseInt(m[1], 10);
        mm = parseInt(m[2], 10);
        ss = parseInt(m[3], 10);
      }
      return new Date(year, month, day, hh, mm, ss).getTime();
    };

    if (t === 'VENTA') {
      const vt = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
      const pt = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
      const stockIdx = fpHeaderIndex_(pt.headers || [], 'Stock');
      const stockColIdx = (stockIdx >= 0) ? stockIdx : ((pt.headers || []).length ? (pt.headers.length - 1) : 6);

      const ventaRows = [];
      for (let i = 1; i < vt.length; i++) {
        if (fpTrim_(vt[i][9]) !== id) continue;
        ventaRows.push({ idx: i, r: vt[i] });
      }
      if (!ventaRows.length) return fpFail_('Venta no encontrada.');
      ventaRows.sort((a, b) => a.idx - b.idx);

      const qtyByPid = new Map();
      ventaRows.forEach(({ r }) => {
        const pid = fpTrim_(r[4]);
        const cant = fpRound2_(fpToNumber_(r[5], 0));
        qtyByPid.set(pid, fpRound2_((qtyByPid.get(pid) || 0) + cant));
      });

      const stockCurByPid = new Map();
      const prIdxByPid = new Map();
      qtyByPid.forEach((_tq, pid) => {
        const prIdx = fpFindRowIndexById_(pt.values, pid, 0);
        prIdxByPid.set(pid, prIdx);
        let s = 0;
        if (prIdx >= 0) {
          s = fpReadStockKg_(pt, pt.values[prIdx], stockColIdx);
        }
        stockCurByPid.set(pid, s);
      });

      const runningByPid = new Map();
      qtyByPid.forEach((totalQ, pid) => {
        const s = stockCurByPid.get(pid) || 0;
        runningByPid.set(pid, fpRound2_(s + totalQ));
      });

      const items = [];
      ventaRows.forEach(({ r }) => {
        const pid = fpTrim_(r[4]);
        const prIdx = prIdxByPid.get(pid);
        const nombreProd = prIdx >= 0 ? fpTrim_(pt.values[prIdx][1]) : pid;
        const cant = fpRound2_(fpToNumber_(r[5], 0));
        const pu = fpToNumber_(r[6], 0);
        const sub = fpToCcMoney_(r[8]);
        const stockAntes = fpRound2_(runningByPid.get(pid));
        const stockDespues = fpRound2_(stockAntes - cant);
        runningByPid.set(pid, stockDespues);
        items.push({
          productoId: pid,
          producto: nombreProd || pid,
          cantidad: cant,
          precioUnit: pu,
          total: sub,
          stockAntes: stockAntes,
          stockDespues: stockDespues,
        });
      });

      const firstR = ventaRows[0].r;
      const diaV = fpDiaStrFromCell_(firstR[0]);
      const horaV = fpHoraStrFromCell_(firstR[1]);
      const vehiculoIdV = fpTrim_(firstR[2]);
      const clienteIdV = fpTrim_(firstR[3]);
      const tierRaw = fpNormalizePriceTier_(firstR[10] ?? '');
      const listaPrecioLabel =
        (tierRaw === 'especial') ? 'Especial'
          : (tierRaw === 'mayorista') ? 'Mayorista'
            : (tierRaw === 'lista') ? 'Precio de lista'
              : (tierRaw === 'nueva_lista') ? 'Nueva Lista'
                : 'Minorista';
      const formaPagoResumen = fpTrim_(firstR[7]);

      let clienteNombre = clienteIdV;
      try {
        const cliT = fpGetTable_(FP_NAMED_RANGES.CLIENTES).values;
        const cix = fpFindRowIndexById_(cliT, clienteIdV, 0);
        if (cix >= 0) clienteNombre = fpTrim_(cliT[cix][1]) || clienteIdV;
      } catch (eCn) {}

      let vehiculoLabel = vehiculoIdV || '—';
      let repartidorNombre = '—';
      try {
        const vehTbl = fpGetTable_(FP_NAMED_RANGES.VEHICULOS);
        const vix = fpFindRowIndexById_(vehTbl.values, vehiculoIdV, 0);
        if (vix >= 0) {
          const vr = vehTbl.values[vix];
          const placa = fpTrim_(vr[1]);
          const modelo = fpTrim_(vr[2]);
          vehiculoLabel = (placa + (modelo ? ' / ' + modelo : '')) || vehiculoIdV;
          const vendId = fpTrim_(vr[3]);
          if (vendId) {
            try {
              const venTbl = fpGetTable_(FP_NAMED_RANGES.VENDEDORES);
              let mix = fpFindRowIndexByIdActive_(venTbl, vendId, 0);
              if (mix < 0) mix = fpFindRowIndexById_(venTbl.values, vendId, 0);
              if (mix >= 0) repartidorNombre = fpTrim_(venTbl.values[mix][1]) || vendId;
            } catch (eR) {}
          }
        }
      } catch (eVh) {}

      const pagosDet = [];
      try {
        const payT = fpGetTable_(FP_NAMED_RANGES.PAGOS).values;
        for (let pj = 1; pj < payT.length; pj++) {
          if (fpTrim_(payT[pj][2]) !== id) continue;
          pagosDet.push({
            formaPago: fpTrim_(payT[pj][5]),
            monto: fpToCcMoney_(payT[pj][6]),
            comprobante: fpTrim_(payT[pj][7] || ''),
          });
        }
      } catch (ePg) {}

      let totalVenta = 0;
      items.forEach((it) => { totalVenta = fpToCcMoney_(totalVenta + fpToCcMoney_(it.total)); });

      return fpOk_('OK', {
        tipo: 'VENTA',
        refId: id,
        fechaHora: `${diaV || ''} ${horaV || ''}`.trim(),
        clienteId: clienteIdV,
        clienteNombre,
        vehiculoId: vehiculoIdV,
        vehiculoLabel,
        repartidorNombre,
        listaPrecio: tierRaw,
        listaPrecioLabel,
        formaPagoResumen,
        total: totalVenta,
        pagos: pagosDet,
        items: items,
      });
    }

    if (t === 'COMPRA') {
      const ct = fpGetTable_(FP_NAMED_RANGES.COMPRAS).values;
      const pt = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
      const stockIdx = fpHeaderIndex_(pt.headers || [], 'Stock');
      const stockColIdx = (stockIdx >= 0) ? stockIdx : ((pt.headers || []).length ? (pt.headers.length - 1) : 6);

      const rows = [];
      for (let i = 1; i < ct.length; i++) {
        if (fpTrim_(ct[i][0]) !== id) continue;
        rows.push({ idx: i, row: ct[i] });
      }
      if (!rows.length) return fpFail_('Compra no encontrada.');
      rows.sort((a, b) => a.idx - b.idx);

      const proveedor = fpTrim_(rows[0].row[8] || '');
      const descripcion = fpTrim_(rows[0].row[9] || '');
      const dia = fpDiaStrFromCell_(rows[0].row[2]);
      let hora = '';
      if (rows[0].row[1] instanceof Date) {
        hora = Utilities.formatDate(rows[0].row[1], fpTz_(), 'HH:mm:ss');
      } else {
        hora = fpHoraStrFromCell_(rows[0].row[1]);
      }

      const kgByPid = new Map();
      rows.forEach((o) => {
        const pid = fpTrim_(o.row[3]);
        const kg = fpToNumber_(o.row[5], 0);
        kgByPid.set(pid, fpRound2_((kgByPid.get(pid) || 0) + kg));
      });

      const cumByPid = new Map();
      const items = [];
      rows.forEach((o) => {
        const r = o.row;
        const pid = fpTrim_(r[3]);
        const prod = fpTrim_(r[4] || pid);
        const kg = fpToNumber_(r[5], 0);
        const costoKg = fpToCcMoney_(r[6]);
        const sub = fpToCcMoney_(r[7]);
        const prIdx = fpFindRowIndexById_(pt.values, pid, 0);
        let stockCur = 0;
        if (prIdx >= 0) {
          stockCur = fpReadStockKg_(pt, pt.values[prIdx], stockColIdx);
        }
        const totalKgCompra = kgByPid.get(pid) || kg;
        const antesCum = cumByPid.get(pid) || 0;
        const stockAntes = fpRound2_(stockCur - totalKgCompra + antesCum);
        cumByPid.set(pid, fpRound2_(antesCum + kg));
        const stockDespues = fpRound2_(stockAntes + kg);
        items.push({
          productoId: pid,
          producto: prod,
          cantidad: kg,
          precioUnit: costoKg,
          total: sub,
          stockAntes: stockAntes,
          stockDespues: stockDespues,
        });
      });

      return fpOk_('OK', {
        tipo: 'COMPRA',
        refId: id,
        proveedor: proveedor,
        descripcion: descripcion,
        fechaHora: `${dia || ''} ${hora || ''}`.trim(),
        items: items,
      });
    }

    if (t === 'COBRO_CC') {
      const ccT = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE).values;
      let target = null;
      for (let i = 1; i < ccT.length; i++) {
        if (fpTrim_(ccT[i][3]) !== 'COBRO') continue;
        if (fpTrim_(ccT[i][4]) === id) {
          target = { row: ccT[i], idx: i };
          break;
        }
      }

      const pagos = [];
      const pagosT = fpGetTable_(FP_NAMED_RANGES.PAGOS).values;
      for (let j = 1; j < pagosT.length; j++) {
        if (fpTrim_(pagosT[j][2]) !== id) continue;
        pagos.push({
          formaPago: fpTrim_(pagosT[j][5]),
          monto: fpToCcMoney_(pagosT[j][6]),
          comprobante: fpTrim_(pagosT[j][7] || ''),
        });
      }

      if (!target) {
        return fpOk_('OK', {
          tipo: 'COBRO_CC',
          refId: id,
          movimientoId: '',
          saldoAntes: null,
          saldoDespues: null,
          observaciones: pagos.length ? 'Cobro registrado en PAGOS (sin fila CC vinculada).' : 'Sin datos de cuenta corriente.',
          pagos: pagos,
        });
      }

      const tr = target.row;
      const clienteId = fpTrim_(tr[2]);
      const movId = fpTrim_(tr[7]);
      const obs = fpTrim_(tr[5] || '');

      const chronological = [];
      for (let i = 1; i < ccT.length; i++) {
        const c = fpTrim_(ccT[i][2]);
        if (c !== clienteId) continue;
        const mid = fpTrim_(ccT[i][7]);
        if (!mid) continue;
        chronological.push({
          i: i,
          ref: fpTrim_(ccT[i][4]),
          mov: mid,
          monto: fpToCcMoney_(ccT[i][6]),
          dia: fpDiaStrFromCell_(ccT[i][0]),
          hora: fpHoraStrFromCell_(ccT[i][1]),
        });
      }
      chronological.sort((a, b) => {
        const ka = sortKeyDet_(a.dia, a.hora) || 0;
        const kb = sortKeyDet_(b.dia, b.hora) || 0;
        if (ka !== kb) return ka - kb;
        return a.i - b.i;
      });

      let saldo = 0;
      let saldoAntes = null;
      let saldoDespues = null;
      for (const m of chronological) {
        if (m.ref === id && (movId ? m.mov === movId : true)) {
          saldoAntes = fpToCcMoney_(saldo);
          saldoDespues = fpToCcMoney_(saldo + m.monto);
          break;
        }
        saldo = fpToCcMoney_(saldo + m.monto);
      }

      return fpOk_('OK', {
        tipo: 'COBRO_CC',
        refId: id,
        movimientoId: movId,
        operacion: id,
        saldoAntes: saldoAntes,
        saldoDespues: saldoDespues,
        observaciones: obs,
        pagos: pagos,
      });
    }

    if (t === 'EGRESO') {
      const m = /^EGR@(\d+)$/.exec(id);
      if (!m) return fpFail_('Referencia de egreso inválida.');
      const idx = parseInt(m[1], 10);
      const eT = fpGetTable_(FP_NAMED_RANGES.EGRESOS).values;
      if (idx < 1 || idx >= eT.length) return fpFail_('Egreso no encontrado.');
      const row = eT[idx];
      if (!row || row.length < 4) return fpFail_('Egreso no encontrado.');
      const fechaRaw = row[0];
      let dia = '';
      let hora = '';
      if (fechaRaw instanceof Date) {
        dia = Utilities.formatDate(fechaRaw, fpTz_(), 'dd/MM/yyyy');
        hora = Utilities.formatDate(fechaRaw, fpTz_(), 'HH:mm:ss');
      } else {
        dia = fpDiaStrFromCell_(fechaRaw);
        if (!dia) {
          const s = fpTrim_(String(fechaRaw || ''));
          const dTry = s ? new Date(s) : null;
          if (dTry && !isNaN(dTry.getTime())) {
            dia = Utilities.formatDate(dTry, fpTz_(), 'dd/MM/yyyy');
            hora = Utilities.formatDate(dTry, fpTz_(), 'HH:mm:ss');
          }
        } else {
          hora = fpHoraStrFromCell_(fechaRaw) || '';
        }
      }
      return fpOk_('OK', {
        tipo: 'EGRESO',
        refId: id,
        categoria: fpTrim_(row[1]),
        descripcion: fpTrim_(row[2]),
        monto: fpToCcMoney_(row[3]),
        fechaHora: `${dia || ''} ${hora || ''}`.trim(),
      });
    }

    return fpFail_('Tipo no soportado: ' + t);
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
    ingresosMes: [
      ['Mes', 'Ingreso'],
      ['Sin datos', 0],
    ],
    balanceMes: [
      ['Mes', 'Balance'],
      ['Sin datos', 0],
    ],
    ventasTipoPorMes: [
      ['Mes', 'Minorista', 'Mayorista', 'Especial', 'Precio de lista', 'Nueva Lista'],
      ['Sin datos', 0, 0, 0, 0, 0],
    ],
    egresosCategoriaMes: [
      ['Categoría', 'Egreso (mes)'],
      ['Sin datos', 0],
    ],
    stockNegativo: [
      ['Producto', 'Kg'],
      ['Sin datos', 0],
    ],
    balanceMercaderiaDia: [
      ['Producto', 'Vendido (Kg)', 'Comprado (Kg)', 'Diferencia (Kg)', 'Stock actual (Kg)'],
      ['Sin datos', 0, 0, 0, 0],
    ],
    balance: {
      dia: {
        ingresos: 0,
        egresos: 0,
        balance: 0,
        label: 'del día'
      },
      mensual: {
        ingresos: 0,
        egresos: 0,
        balance: 0,
        label: 'del mes'
      },
      anual: {
        ingresos: 0,
        egresos: 0,
        balance: 0,
        label: 'del año'
      }
    },
    ventasPorRepartidorPago: {
      dia: [['Repartidor', 'Efectivo', 'Mercado Pago', 'Cuenta corriente', 'Total'], ['Sin datos', 0, 0, 0, 0]],
      mes: [['Repartidor', 'Efectivo', 'Mercado Pago', 'Cuenta corriente', 'Total'], ['Sin datos', 0, 0, 0, 0]],
    },
    cobrosCcPorRepartidorPago: {
      dia: [['Repartidor', 'Efectivo', 'Mercado Pago', 'Cuenta corriente', 'Total'], ['Sin datos', 0, 0, 0, 0]],
      mes: [['Repartidor', 'Efectivo', 'Mercado Pago', 'Cuenta corriente', 'Total'], ['Sin datos', 0, 0, 0, 0]],
    },
  };
}

/**
 * Cálculo directo de reportes (sin depender de fórmulas).
 * Devuelve tablas 2D para Google Charts Table.
 */
function fpComputeReportesSnapshot_() {
  const today = fpNowDay_();               // dd/MM/yyyy (texto)
  const monthKey = today.substring(3, 10); // MM/yyyy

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

  // Mapa VehículoID -> nombre repartidor (para reporte por repartidor por forma de pago)
  const repartidorByVehiculoId = new Map();
  try {
    const vendedores = new Map(); // ID -> Nombre
    const tv = fpGetTable_(FP_NAMED_RANGES.VENDEDORES).values;
    for (let i = 1; i < tv.length; i++) {
      const id = fpTrim_(tv[i][0]);
      const nombre = fpTrim_(tv[i][1]);
      if (id && nombre) vendedores.set(id, nombre);
    }
    const tveh = fpGetTable_(FP_NAMED_RANGES.VEHICULOS).values;
    const colVendedorId = (tveh[0] || []).length >= 4 ? 3 : -1; // VendedorID col
    for (let i = 1; i < tveh.length; i++) {
      const vehId = fpTrim_(tveh[i][0]);
      if (!vehId) continue;
      const repNombre = colVendedorId >= 0 && tveh[i][colVendedorId]
        ? (vendedores.get(fpTrim_(tveh[i][colVendedorId])) || fpTrim_(tveh[i][colVendedorId]) || 'Sin repartidor')
        : (fpTrim_(tveh[i][1]) || vehId); // fallback: placa o ID
      repartidorByVehiculoId.set(vehId, repNombre);
    }
  } catch (e2) {}

  // Mapas
  const ventasDiaPago = new Map();  // formaPago -> total
  const ventasMesPago = new Map();  // formaPago -> total
  const ventasDiaPorRepartidorPago = new Map(); // repartidorNombre -> Map(formaPago -> monto)
  const ventasMesPorRepartidorPago = new Map();
  /** Cobros de cuenta corriente (PAGOS con VentaID COB_*): mismo desglose por repartidor / forma de pago */
  const cobrosCcDiaPorRepartidorPago = new Map();
  const cobrosCcMesPorRepartidorPago = new Map();
  const ventasDiaTipo = new Map(); // minorista/mayorista/especial/lista -> total
  const ventasMesTipo = new Map(); // minorista/mayorista/especial/lista -> total
  const ingresosProd = new Map();   // productoId -> total
  const ingresosPorMes = new Map(); // MM/yyyy -> total (histórico)
  const ventasTipoPorMes = new Map(); // MM/yyyy -> Map(tierLabel -> total)
  const egresosPorMes = new Map();  // MM/yyyy -> total
  const egresosPorCategoriaMes = new Map(); // categoria -> total (mes actual)

  let ingresosMesTotal = 0;

  const isCuentaCorriente_ = (fp) => String(fp || '').trim().toLowerCase() === 'cuenta corriente';
  const isMercadoPago_ = (fp) => {
    const s = String(fp || '').toLowerCase().replace(/\s+/g, '');
    return s === 'mercadopago' || s === 'mercado_pago' || s === 'mp';
  };
  /** Cobro de cuenta corriente (registrarCobroCuentaCorriente): PAGOS.VentaID = COB_<uuid>. No es venta de mercadería. */
  const isPagoCobroCuenta_ = (ventaId) => /^COB_/i.test(fpTrim_(ventaId || ''));
  /** RefID de movimientos COBRO en CUENTA_CORRIENTE (cualquier VentaID en PAGOS que coincida es cobro, no venta). */
  const cobroRefIdsFromCc = new Set();
  try {
    const ccT0 = fpGetTable_(FP_NAMED_RANGES.CUENTA_CORRIENTE).values;
    for (let ci = 1; ci < ccT0.length; ci++) {
      if (fpTrim_(ccT0[ci][3]) !== 'COBRO') continue;
      const rid = fpTrim_(ccT0[ci][4]);
      if (rid) cobroRefIdsFromCc.add(rid);
    }
  } catch (e0) {}

  // Ventas por forma de pago (ingresos cobrados):
  // - Preferimos PAGOS (pago mixto)
  // - Fallback: VENTAS legacy (FormaPago única por venta)
  // Nota: Excluye pagos de Mercado Pago sin comprobante (PENDIENTE o vacío) del balance
  let ingresosFromVentasForMonth = 0;
  let ingresosDiaTotal = 0;
  let ingresosAnioTotal = 0;
  const yearKey = today.substring(6, 10); // yyyy
  try {
    const p = fpGetTable_(FP_NAMED_RANGES.PAGOS).values;
    for (let i = 1; i < p.length; i++) {
      const dia = fpDiaStrFromCell_(p[i][0]);
      if (!dia) continue;
      const formaPago = fpTrim_(p[i][5]) || 'Sin especificar';
      const isCc = isCuentaCorriente_(formaPago);
      const isMp = isMercadoPago_(formaPago);
      const comprobante = fpTrim_(p[i][7] || '');
      const monto = fpToNumber_(p[i][6], 0);
      const ventaIdPago = fpTrim_(p[i][2] || '');
      const esCobroCc = isPagoCobroCuenta_(ventaIdPago) || cobroRefIdsFromCc.has(ventaIdPago);

      // Excluir Mercado Pago sin comprobante del balance
      const excluirDelBalance = isMp && (comprobante === '' || comprobante === 'PENDIENTE');

      if (dia === today) {
        // Cobros de c/c no son “ventas del día” ni ventas por repartidor (sí siguen sumando a ingresos cobrados abajo)
        if (!esCobroCc) {
          ventasDiaPago.set(formaPago, (ventasDiaPago.get(formaPago) || 0) + monto);
          const rep = repartidorByVehiculoId.get(fpTrim_(p[i][4] || '')) || 'Sin asignar';
          let mapDia = ventasDiaPorRepartidorPago.get(rep);
          if (!mapDia) { mapDia = new Map(); ventasDiaPorRepartidorPago.set(rep, mapDia); }
          mapDia.set(formaPago, (mapDia.get(formaPago) || 0) + monto);
        } else {
          const repCob = repartidorByVehiculoId.get(fpTrim_(p[i][4] || '')) || 'Sin asignar';
          let mapCobDia = cobrosCcDiaPorRepartidorPago.get(repCob);
          if (!mapCobDia) { mapCobDia = new Map(); cobrosCcDiaPorRepartidorPago.set(repCob, mapCobDia); }
          mapCobDia.set(formaPago, (mapCobDia.get(formaPago) || 0) + monto);
        }
        if (!isCc && !excluirDelBalance) ingresosDiaTotal += monto;
      }
      const mk = dia.substring(3, 10);
      const yearStr = dia.substring(6, 10);
      if (mk === monthKey) {
        if (!esCobroCc) {
          ventasMesPago.set(formaPago, (ventasMesPago.get(formaPago) || 0) + monto);
          const rep = repartidorByVehiculoId.get(fpTrim_(p[i][4] || '')) || 'Sin asignar';
          let mapMes = ventasMesPorRepartidorPago.get(rep);
          if (!mapMes) { mapMes = new Map(); ventasMesPorRepartidorPago.set(rep, mapMes); }
          mapMes.set(formaPago, (mapMes.get(formaPago) || 0) + monto);
        } else {
          const repCobM = repartidorByVehiculoId.get(fpTrim_(p[i][4] || '')) || 'Sin asignar';
          let mapCobMes = cobrosCcMesPorRepartidorPago.get(repCobM);
          if (!mapCobMes) { mapCobMes = new Map(); cobrosCcMesPorRepartidorPago.set(repCobM, mapCobMes); }
          mapCobMes.set(formaPago, (mapCobMes.get(formaPago) || 0) + monto);
        }
        // Cuenta corriente: es venta/deuda, no un ingreso cobrado
        // Mercado Pago sin comprobante: no se cuenta hasta que se cargue el comprobante
        if (!isCc && !excluirDelBalance) ingresosMesTotal += monto;
      }
      if (yearStr === yearKey && !isCc && !excluirDelBalance) {
        ingresosAnioTotal += monto;
      }
      // Histórico de ingresos por mes (desde PAGOS; excluye cuenta corriente y MP sin comprobante)
      if (!isCc && !excluirDelBalance) ingresosPorMes.set(mk, (ingresosPorMes.get(mk) || 0) + monto);
    }
  } catch (e) {
    // Fallback a legacy
  try {
    const v = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
    for (let i = 1; i < v.length; i++) {
      const dia = fpDiaStrFromCell_(v[i][0]);
      if (!dia) continue;
        const formaPago = fpTrim_(v[i][7]) || 'Sin especificar';
        const isCc = isCuentaCorriente_(formaPago);
        const total = fpToNumber_(v[i][8], 0);
        const yearStr = dia.substring(6, 10);
      const rep = repartidorByVehiculoId.get(fpTrim_(v[i][2] || '')) || 'Sin asignar';

      if (dia === today) {
        ventasDiaPago.set(formaPago, (ventasDiaPago.get(formaPago) || 0) + total);
        if (!isCc) ingresosDiaTotal += total;
        let mapDia = ventasDiaPorRepartidorPago.get(rep);
        if (!mapDia) { mapDia = new Map(); ventasDiaPorRepartidorPago.set(rep, mapDia); }
        mapDia.set(formaPago, (mapDia.get(formaPago) || 0) + total);
      }
        const mk = dia.substring(3, 10);
      if (mk === monthKey) {
        ventasMesPago.set(formaPago, (ventasMesPago.get(formaPago) || 0) + total);
        if (!isCc) ingresosMesTotal += total;
        let mapMes = ventasMesPorRepartidorPago.get(rep);
        if (!mapMes) { mapMes = new Map(); ventasMesPorRepartidorPago.set(rep, mapMes); }
        mapMes.set(formaPago, (mapMes.get(formaPago) || 0) + total);
        }
      if (yearStr === yearKey && !isCc) {
        ingresosAnioTotal += total;
      }
        if (!isCc) ingresosPorMes.set(mk, (ingresosPorMes.get(mk) || 0) + total);
      }
    } catch (e2) {}
  }

  // Ventas por producto + ventas del mes por tipo (siempre desde VENTAS - ítems)
  try {
    const v = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
    for (let i = 1; i < v.length; i++) {
      const dia = fpDiaStrFromCell_(v[i][0]);
      if (!dia) continue;
      const total = fpToNumber_(v[i][8], 0);
      const prodId = fpTrim_(v[i][4]) || 'Sin producto';

      ingresosProd.set(prodId, (ingresosProd.get(prodId) || 0) + total);

      const tier = fpNormalizePriceTier_(v[i][10] ?? '');
      const tierLabel =
        (tier === 'especial') ? 'Especial'
        : (tier === 'mayorista') ? 'Mayorista'
        : (tier === 'lista') ? 'Precio de lista'
        : (tier === 'nueva_lista') ? 'Nueva Lista'
        : 'Minorista';
      if (dia === today) ventasDiaTipo.set(tierLabel, (ventasDiaTipo.get(tierLabel) || 0) + total);

      const mk = dia.substring(3, 10);
      {
        let tm = ventasTipoPorMes.get(mk);
        if (!tm) { tm = new Map(); ventasTipoPorMes.set(mk, tm); }
        tm.set(tierLabel, (tm.get(tierLabel) || 0) + total);
      }
      if (mk === monthKey) {
        ingresosFromVentasForMonth += total;
        ventasMesTipo.set(tierLabel, (ventasMesTipo.get(tierLabel) || 0) + total);
      }
    }
  } catch (e) {}

  // Si el usuario aún no tiene PAGOS (legacy), usamos ventas como fallback para el ingreso del mes.
  // Nota: cuenta corriente se excluye en el bloque de fallback.
  if (!ventasMesPago.size && ingresosFromVentasForMonth > ingresosMesTotal) ingresosMesTotal = ingresosFromVentasForMonth;

  // Egresos
  let egresosMesTotal = 0;
  let egresosDiaTotal = 0;
  let egresosAnioTotal = 0;
  try {
    const e = fpGetTable_(FP_NAMED_RANGES.EGRESOS).values;
    for (let i = 1; i < e.length; i++) {
      const fecha = e[i][0];
      if (!fecha) continue;
      let mk = '';
      let diaStr = '';
      let yearStr = '';
      if (fecha instanceof Date) {
        mk = fpMonthKey_(fecha);
        diaStr = fpDiaStrFromCell_(fecha);
        yearStr = String(fecha.getFullYear());
      } else {
        const s = fpTrim_(fecha);
        if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) {
          mk = s.substring(3, 10);
          diaStr = s;
          yearStr = s.substring(6, 10);
        } else if (/^\d{2}\/\d{4}$/.test(s)) {
          mk = s; // ya viene MM/yyyy
          yearStr = s.substring(3, 7);
        }
      }
      if (!mk) continue;

      const monto = fpToNumber_(e[i][3], 0);
      egresosPorMes.set(mk, (egresosPorMes.get(mk) || 0) + monto);
      if (mk === monthKey) {
        egresosMesTotal += monto;
        const cat = fpTitleCase_(fpTrim_(e[i][1])) || 'Sin categoría';
        egresosPorCategoriaMes.set(cat, (egresosPorCategoriaMes.get(cat) || 0) + monto);
      }
      if (diaStr === today) {
        egresosDiaTotal += monto;
      }
      if (yearStr === yearKey) {
        egresosAnioTotal += monto;
      }
    }
  } catch (e) {
    // Si no existe EGRESOS aún, se mantiene en 0
  }

  // Balance de mercadería del día (por producto): vendido vs comprado
  const ventasKgDia = new Map();   // productoId -> Kg vendidos (hoy)
  const comprasKgDia = new Map();  // productoId -> Kg comprados (hoy)
  try {
    const v = fpGetTable_(FP_NAMED_RANGES.VENTAS).values;
    for (let i = 1; i < v.length; i++) {
      const dia = fpDiaStrFromCell_(v[i][0]);
      if (dia !== today) continue;
      const pid = fpTrim_(v[i][4]);
      if (!pid) continue;
      const kg = fpRound2_(fpToNumber_(v[i][5], 0));
      if (!kg) continue;
      ventasKgDia.set(pid, fpRound2_((ventasKgDia.get(pid) || 0) + kg));
    }
  } catch (e) {}
  try {
    const c = fpGetTable_(FP_NAMED_RANGES.COMPRAS).values;
    for (let i = 1; i < c.length; i++) {
      const dia = fpDiaStrFromCell_(c[i][2]);
      if (dia !== today) continue;
      const pid = fpTrim_(c[i][3]);
      if (!pid) continue;
      const kg = fpRound2_(fpToNumber_(c[i][5], 0));
      if (!kg) continue;
      comprasKgDia.set(pid, fpRound2_((comprasKgDia.get(pid) || 0) + kg));
    }
  } catch (e) {}

  // Stock actual (para balance mercadería) + stock negativo (actual)
  const stockNeg = [];
  const stockByProdId = new Map();
  try {
    const pt = fpGetTable_(FP_NAMED_RANGES.PRODUCTOS);
    const p = pt.values;
    for (let i = 1; i < p.length; i++) {
      const row = p[i];
      const id = fpTrim_(row[0]);
      if (!id) continue;
      const nombre = fpTrim_(row[1]) || id;
      const stock = fpReadStockKg_(pt, row);
      stockByProdId.set(id, stock);
      if (stock < 0) stockNeg.push([nombre, stock]);
    }
  } catch (e) {}

  stockNeg.sort((a, b) => a[1] - b[1] || String(a[0]).localeCompare(String(b[0])));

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

  // Tablas: ventas por repartidor desglosadas por forma de pago (día y mes)
  const paymentMethodsOrder = fpGetPaymentMethods_();
  const buildRepartidorPagoTable_ = (mapRepPago) => {
    const header = ['Repartidor'].concat(paymentMethodsOrder).concat(['Total']);
    const rows = [];
    mapRepPago.forEach((fpMap, rep) => {
      let total = 0;
      const cells = [rep];
      paymentMethodsOrder.forEach((fp) => {
        const val = fpMap.get(fp) || 0;
        total += val;
        cells.push(val);
      });
      cells.push(total);
      rows.push({ rep, cells, total });
    });
    rows.sort((a, b) => b.total - a.total);
    if (rows.length === 0) return [header, ['Sin datos'].concat(paymentMethodsOrder.map(() => 0)).concat([0])];
    return [header].concat(rows.map((r) => r.cells));
  };
  const ventasPorRepartidorPagoDia = buildRepartidorPagoTable_(ventasDiaPorRepartidorPago);
  const ventasPorRepartidorPagoMes = buildRepartidorPagoTable_(ventasMesPorRepartidorPago);
  const cobrosCcPorRepartidorPagoDia = buildRepartidorPagoTable_(cobrosCcDiaPorRepartidorPago);
  const cobrosCcPorRepartidorPagoMes = buildRepartidorPagoTable_(cobrosCcMesPorRepartidorPago);

  const ventasTipoDia = [['Tipo de venta', 'Total']];
  if (ventasDiaTipo.size) {
    // Orden fijo: Minorista, Mayorista, Especial, Precio de lista, Nueva Lista
    const order = ['Minorista', 'Mayorista', 'Especial', 'Precio de lista', 'Nueva Lista'];
    // Siempre mostramos los 5 (si hubo ventas en el día), aunque alguno sea 0
    order.forEach(k => ventasTipoDia.push([k, ventasDiaTipo.get(k) || 0]));
    Array.from(ventasDiaTipo.entries()).forEach(([k, v]) => {
      if (!order.includes(k)) ventasTipoDia.push([k, v]);
    });
  } else {
    ventasTipoDia.push(['Sin datos', 0]);
  }

  const ventasTipoMes = [['Tipo de venta', 'Total']];
  if (ventasMesTipo.size) {
    const order = ['Minorista', 'Mayorista', 'Especial', 'Precio de lista', 'Nueva Lista'];
    // Siempre mostramos los 5 (si hubo ventas en el mes), aunque alguno sea 0
    order.forEach(k => ventasTipoMes.push([k, ventasMesTipo.get(k) || 0]));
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

  // Ingresos por mes (histórico)
  const ingresosMes = [['Mes', 'Ingreso']];
  if (ingresosPorMes.size) {
    Array.from(ingresosPorMes.entries())
      .sort((a, b) => {
        const pa = a[0].split('/');
        const pb = b[0].split('/');
        const da = new Date(Number(pa[1]), Number(pa[0]) - 1, 1).getTime();
        const db = new Date(Number(pb[1]), Number(pb[0]) - 1, 1).getTime();
        return da - db;
      })
      .forEach(([mk, tot]) => ingresosMes.push([mk, tot]));
  } else {
    ingresosMes.push(['Sin datos', 0]);
  }

  // Balance por mes (histórico): ingresos - egresos
  const balanceMesHistorico = [['Mes', 'Balance']];
  const allMonths = new Set();
  Array.from(ingresosPorMes.keys()).forEach(k => allMonths.add(k));
  Array.from(egresosPorMes.keys()).forEach(k => allMonths.add(k));
  if (allMonths.size) {
    Array.from(allMonths.values())
      .sort((a, b) => {
        const pa = a.split('/');
        const pb = b.split('/');
        const da = new Date(Number(pa[1]), Number(pa[0]) - 1, 1).getTime();
        const db = new Date(Number(pb[1]), Number(pb[0]) - 1, 1).getTime();
        return da - db;
      })
      .forEach(mk => {
        const ing = ingresosPorMes.get(mk) || 0;
        const egr = egresosPorMes.get(mk) || 0;
        balanceMesHistorico.push([mk, ing - egr]);
      });
  } else {
    balanceMesHistorico.push(['Sin datos', 0]);
  }

  // Ventas por mes por tipo (histórico)
  const ventasTipoPorMesTbl = [['Mes', 'Minorista', 'Mayorista', 'Especial', 'Precio de lista', 'Nueva Lista']];
  if (allMonths.size) {
    Array.from(allMonths.values())
      .sort((a, b) => {
        const pa = a.split('/');
        const pb = b.split('/');
        const da = new Date(Number(pa[1]), Number(pa[0]) - 1, 1).getTime();
        const db = new Date(Number(pb[1]), Number(pb[0]) - 1, 1).getTime();
        return da - db;
      })
      .forEach(mk => {
        const tm = ventasTipoPorMes.get(mk) || new Map();
        ventasTipoPorMesTbl.push([
          mk,
          tm.get('Minorista') || 0,
          tm.get('Mayorista') || 0,
          tm.get('Especial') || 0,
          tm.get('Precio de lista') || 0,
          tm.get('Nueva Lista') || 0,
        ]);
      });
  } else {
    ventasTipoPorMesTbl.push(['Sin datos', 0, 0, 0, 0, 0]);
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

  const stockNegativo = [['Producto', 'Kg']];
  if (stockNeg.length) stockNegativo.push(...stockNeg.slice(0, 200));
  else stockNegativo.push(['Sin datos', 0]);

  // Balance mercadería del día (ventas vs compras) - incluye productos con actividad hoy o stock negativo
  const balanceMercaderiaDia = [['Producto', 'Vendido (Kg)', 'Comprado (Kg)', 'Diferencia (Kg)', 'Stock actual (Kg)']];
  try {
    const ids = new Set();
    Array.from(ventasKgDia.keys()).forEach(x => ids.add(x));
    Array.from(comprasKgDia.keys()).forEach(x => ids.add(x));
    // incluir productos con stock negativo aunque no hayan tenido movimientos hoy
    stockByProdId.forEach((st, pid) => { if (st < 0) ids.add(pid); });

    const rows = [];
    ids.forEach(pid => {
      const vendido = fpRound2_(ventasKgDia.get(pid) || 0);
      const comprado = fpRound2_(comprasKgDia.get(pid) || 0);
      const diff = fpRound2_(comprado - vendido);
      const stock = fpRound2_(stockByProdId.get(pid) || 0);
      // display name consistente con otros reportes
      let display = pid;
      const key = fpTrim_(pid);
      const low = key.toLowerCase();
      const idx = low.indexOf('_');
      const uuid = (idx >= 0 && idx < low.length - 1) ? low.substring(idx + 1) : '';
      display =
        prodNameById.get(key) ||
        prodNameByIdLower.get(low) ||
        (uuid ? (prodNameByUuid.get(uuid) || '') : '') ||
        key;
      rows.push([display, vendido, comprado, diff, stock]);
    });

    // Orden: stock negativo primero, luego mayor faltante (vendido - comprado), luego nombre
    rows.sort((a, b) => {
      const sa = Number(a[4] || 0), sb = Number(b[4] || 0);
      const na = (sa < 0), nb = (sb < 0);
      if (na !== nb) return na ? -1 : 1;
      const faltA = Number(a[1] || 0) - Number(a[2] || 0);
      const faltB = Number(b[1] || 0) - Number(b[2] || 0);
      if (faltA !== faltB) return faltB - faltA;
      return String(a[0] || '').localeCompare(String(b[0] || ''));
    });

    if (rows.length) balanceMercaderiaDia.push(...rows.slice(0, 250));
    else balanceMercaderiaDia.push(['Sin datos', 0, 0, 0, 0]);
  } catch (e) {
    balanceMercaderiaDia.push(['Sin datos', 0, 0, 0, 0]);
  }

  // Calcular balances por período
  const balanceDia = ingresosDiaTotal - egresosDiaTotal;
  const balanceMes = ingresosMesTotal - egresosMesTotal;
  const balanceAnio = ingresosAnioTotal - egresosAnioTotal;

  // Balance con todos los períodos para que el frontend seleccione según el modo
  const balance = {
    dia: {
      ingresos: ingresosDiaTotal,
      egresos: egresosDiaTotal,
      balance: balanceDia,
      label: 'del día'
    },
    mensual: {
      ingresos: ingresosMesTotal,
      egresos: egresosMesTotal,
      balance: balanceMes,
      label: 'del mes'
    },
    anual: {
      ingresos: ingresosAnioTotal,
      egresos: egresosAnioTotal,
      balance: balanceAnio,
      label: 'del año'
    }
  };

  return {
    ventasDia,
    ventasMes,
    ventasTipoDia,
    ventasTipoMes,
    ventasPorRepartidorPago: { dia: ventasPorRepartidorPagoDia, mes: ventasPorRepartidorPagoMes },
    cobrosCcPorRepartidorPago: { dia: cobrosCcPorRepartidorPagoDia, mes: cobrosCcPorRepartidorPagoMes },
    ingresosProducto,
    egresosMes,
    ingresosMes,
    balanceMes: balanceMesHistorico,
    ventasTipoPorMes: ventasTipoPorMesTbl,
    egresosCategoriaMes,
    stockNegativo,
    balanceMercaderiaDia,
    balance
  };
}

/**
 * Normaliza un valor de celda (Date o string) a "dd/MM/yyyy".
 * Retorna '' si no puede interpretarlo.
 */
function fpDiaStrFromCell_(value) {
  if (!value && value !== 0) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, fpTz_(), 'dd/MM/yyyy');
  }
  // Serial numérico de hoja (poco frecuente en getValues, pero evita sortKey=0)
  if (typeof value === 'number' && value > 20000 && value < 80000) {
    const epoch = new Date(1899, 11, 30);
    const d = new Date(epoch.getTime() + value * 86400000);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, fpTz_(), 'dd/MM/yyyy');
  }
  const s = fpTrim_(value);
  if (!s) return '';
  // Caso común: ya está en dd/MM/yyyy
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;
  // Tolerancia: si viene con hora u otros textos, extraemos el primer dd/MM/yyyy
  const dmy = /(\d{2})\/(\d{2})\/(\d{4})/.exec(s);
  if (dmy) return `${dmy[1]}/${dmy[2]}/${dmy[3]}`;
  // Tolerancia: dd-MM-yyyy
  const dmy2 = /(\d{2})-(\d{2})-(\d{4})/.exec(s);
  if (dmy2) return `${dmy2[1]}/${dmy2[2]}/${dmy2[3]}`;
  // ISO (yyyy-mm-dd...) -> dd/MM/yyyy
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return `${m[3]}/${m[2]}/${m[1]}`;
  return '';
}

/** Hora desde celda (string HH:mm:ss o Date con hora). */
function fpHoraStrFromCell_(value) {
  if (!value && value !== 0) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, fpTz_(), 'HH:mm:ss');
  }
  const s = fpTrim_(value);
  if (/^\d{1,2}:\d{1,2}:\d{1,2}$/.test(s)) return s;
  // Si vino como string de Date en inglés, intentar parsear hora
  const d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, fpTz_(), 'HH:mm:ss');
  return '';
}
