/**
 * Avícola Baccaro - Web App / Dashboard
 * ------------------------------------
 * - doGet(e): rutea entre dashboard (admin) y mobile app (admin + allowlist)
 * - Control de acceso desde Configuración: ADMIN_EMAIL, MOBILE_ALLOWED_EMAILS
 * - Agregaciones JSON para gráficos (Google Charts)
 * - Render de plantillas HtmlService (Dashboard.html / MobileApp.html)
 */

/** =========================
 *  Compatibilidad Web‑App (autosuficiente)
 *  =========================
 * En Apps Script, todas las funciones .gs deberían convivir en el mismo proyecto.
 * En la práctica, al desplegar o copiar archivos, puede pasar que falten helpers de `Code.gs`.
 * Para evitar pantallas en blanco (ej: "getConfig is not defined"), el Web‑App implementa
 * sus propios helpers mínimos:
 * - include()
 * - apertura de Spreadsheet por Script Property `FP_SPREADSHEET_ID`
 * - lectura de Config (named range CONFIG)
 * - lectura de tablas por named ranges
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

function fpTz_() {
  return Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
}

function fpMonthKey_(dateObj) {
  return Utilities.formatDate(dateObj, fpTz_(), 'MM/yyyy');
}

function fpSsWeb_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('FP_SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('FP_SPREADSHEET_ID no está seteado. Ejecutá fpInit() desde la planilla para registrar la base.');
}

function fpGetRangeByNameWeb_(name) {
  const ss = fpSsWeb_();
  const r = ss.getRangeByName(name);
  return r || null;
}

function fpGetConfigWeb_(key) {
  const r = fpGetRangeByNameWeb_('CONFIG');
  if (!r) return '';
  const values = r.getValues();
  const k = String(key || '').trim();
  for (let i = 1; i < values.length; i++) {
    const rowKey = String(values[i][0] || '').trim();
    if (!rowKey) continue;
    if (rowKey === k) {
      const raw = String(values[i][1] ?? '').trim();
      if (!raw) return '';
      if (raw.startsWith('[') || raw.startsWith('{')) {
        try { return JSON.parse(raw); } catch (e) { return raw; }
      }
      return raw;
    }
  }
  return '';
}

function fpGetPaymentMethodsWeb_() {
  const pm = fpGetConfigWeb_('PAYMENT_METHODS');
  if (Array.isArray(pm)) return pm;
  if (typeof pm === 'string' && pm) return pm.split(',').map(s => s.trim()).filter(Boolean);
  return ['Efectivo', 'Mercado Pago', 'Cheque'];
}

function fpGetTableWeb_(rangeName) {
  const r = fpGetRangeByNameWeb_(rangeName);
  if (!r) throw new Error('No existe el named range ' + rangeName + '. Ejecutá fpInit().');
  return { range: r, values: r.getValues() };
}

function fpTryGetTableWeb_(rangeName) {
  const r = fpGetRangeByNameWeb_(rangeName);
  if (!r) return null;
  return { range: r, values: r.getValues() };
}

/**
 * doGet(e)
 * - ?app=mobile -> Mobile (venta rápida)
 * - default -> Dashboard
 */
function doGet(e) {
  try {
    const app = (e && e.parameter && e.parameter.app) ? String(e.parameter.app) : '';
    if (app === 'mobile') {
      const debug = (e && e.parameter && String(e.parameter.debug || '') === '1');
      if (debug) return renderMobileDebug_();
      return renderMobileApp();
    }
    return renderDashboard();
  } catch (err) {
    // En caso extremo, devolvemos algo legible
    return HtmlService.createHtmlOutput('Error: ' + (err && err.message ? err.message : err));
  }
}

/** =========================
 *  Control de acceso
 *  ========================= */

function fpActiveEmail_() {
  // En Web Apps de Apps Script, getEmail() puede devolver vacío (especialmente fuera de Workspace).
  // Intentamos ActiveUser y EffectiveUser + normalización.
  const norm_ = (v) => String(v || '').trim().toLowerCase();
  try {
    const e1 = norm_(Session.getActiveUser().getEmail());
    if (e1) return e1;
  } catch (e) {}
  try {
    const e2 = norm_(Session.getEffectiveUser().getEmail());
    if (e2) return e2;
  } catch (e) {}
  return '';
}

function fpIsAdmin_(email) {
  const admin = String(fpGetConfigWeb_('ADMIN_EMAIL') || '').trim().toLowerCase();
  const e = String(email || '').trim().toLowerCase();
  return admin && e && (e === admin);
}

function fpIsMobileAllowed_(email) {
  const e = String(email || '').trim().toLowerCase();
  if (!e) return false;
  if (fpIsAdmin_(e)) return true;
  const allowedRaw = String(fpGetConfigWeb_('MOBILE_ALLOWED_EMAILS') || '').trim();
  if (!allowedRaw) return false;
  // Permite separadores: coma, punto y coma, saltos de línea
  const allowed = allowedRaw
    .split(/[,;\n]+/g)
    .map(s => String(s || '').trim().toLowerCase())
    .filter(Boolean);
  return allowed.includes(e);
}

/** =========================
 *  Render HTML
 *  ========================= */

function renderDashboard() {
  const email = fpActiveEmail_();
  if (!fpIsAdmin_(email)) {
    return HtmlService.createTemplateFromFile('AccessDenied').evaluate()
      .setTitle('Avícola Baccaro - Acceso denegado');
  }

  // Dashboard web: usa el mismo layout que el modal de Reportes, pero servido como Web‑App.
  // No inyectamos JSON acá: el HTML se alimenta via google.script.run(getReportesSnapshot).
  const tpl = HtmlService.createTemplateFromFile('Dashboard');

  return tpl.evaluate()
    .setTitle('Avícola Baccaro -- Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardDebugInfo() {
  try {
    const email = fpActiveEmail_();
    const diag = {
      email,
      isAdmin: fpIsAdmin_(email),
      propsSpreadsheetId: PropertiesService.getScriptProperties().getProperty('FP_SPREADSHEET_ID') || '',
      spreadsheetOpened: false,
      spreadsheetName: '',
      namedRanges: {},
      counts: { productos: 0, clientes: 0, vehiculos: 0, ventas: 0, egresos: 0 },
      aggregates: {
        ventasPorDia: 0,
        ventasPorMes: 0,
        stockPorProducto: 0,
        ingresosPorProducto: 0,
        egresosMensuales: 0,
        balance: null,
      },
      error: null,
    };

    let ss = null;
    try {
      // En Web‑App usamos el helper local (fallback a Script Property FP_SPREADSHEET_ID)
      ss = fpSsWeb_();
      diag.spreadsheetOpened = true;
      diag.spreadsheetName = ss.getName();
    } catch (e) {
      diag.error = 'fpSs_(): ' + e.message;
    }

    if (ss) {
      const names = ['PRODUCTOS','CLIENTES','VEHICULOS','VENTAS','EGRESOS','CONFIG'];
      names.forEach(n => diag.namedRanges[n] = !!ss.getRangeByName(n));

      const countIds = (rangeName) => {
        const r = ss.getRangeByName(rangeName);
        if (!r) return 0;
        const vals = r.getValues();
        let c = 0;
        for (let i = 1; i < vals.length; i++) if (String(vals[i][0] || '').trim()) c++;
        return c;
      };
      diag.counts.productos = countIds('PRODUCTOS');
      diag.counts.clientes = countIds('CLIENTES');
      diag.counts.vehiculos = countIds('VEHICULOS');
      diag.counts.ventas = countIds('VENTAS');
      diag.counts.egresos = countIds('EGRESOS');
    }

    const vdia = getVentasPorDia();
    const vmes = getVentasPorMes();
    const stock = getStockPorProducto();
    const ingp = getIngresosPorProducto();
    const egrm = getEgresosMensuales();
    const bal = getBalance();
    diag.aggregates.ventasPorDia = (vdia.data || []).length;
    diag.aggregates.ventasPorMes = (vmes.data || []).length;
    diag.aggregates.stockPorProducto = (stock.data || []).length;
    diag.aggregates.ingresosPorProducto = (ingp.data || []).length;
    diag.aggregates.egresosMensuales = (egrm.data || []).length;
    diag.aggregates.balance = bal.data || null;

    return fpOk_('OK', diag);
  } catch (e) {
    return fpFail_(e.message);
  }
}

function renderMobileApp() {
  const email = fpActiveEmail_();
  if (!fpIsMobileAllowed_(email)) {
    return HtmlService.createTemplateFromFile('MobileAccessDenied').evaluate()
      .setTitle('Avícola Baccaro - Acceso denegado');
  }

  const tpl = HtmlService.createTemplateFromFile('MobileApp');
  tpl.email = email;
  tpl.paymentMethods = JSON.stringify(fpGetPaymentMethodsWeb_());
  tpl.webappUrl = String(fpGetConfigWeb_('WEBAPP_URL') || '').trim();
  // Stamp para verificar que estás viendo la última versión desplegada
  tpl.buildStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return tpl.evaluate()
    .setTitle('Portal de ventas')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Devuelve diagnóstico para mostrar dentro de MobileApp cuando ?debug=1
 * (No depende de que doGet rutee a MobileDebug).
 */
function getMobileDebugInfo() {
  try {
    const email = fpActiveEmail_();
    const admin = String(fpGetConfigWeb_('ADMIN_EMAIL') || '').trim();
    const allowed = String(fpGetConfigWeb_('MOBILE_ALLOWED_EMAILS') || '').trim();
    const propsId = PropertiesService.getScriptProperties().getProperty('FP_SPREADSHEET_ID') || '';

    const diag = {
      email,
      isAdmin: fpIsAdmin_(email),
      isMobileAllowed: fpIsMobileAllowed_(email),
      adminEmailConfigured: !!admin,
      allowedList: allowed || '',
      propsSpreadsheetId: propsId || '',
      spreadsheetOpened: false,
      spreadsheetName: '',
      namedRanges: {},
      counts: { productos: 0, clientes: 0, vehiculos: 0 },
      bootstrap: null,
      error: null,
    };

    let ss = null;
    try {
      ss = fpSsWeb_();
      diag.spreadsheetOpened = true;
      diag.spreadsheetName = ss.getName();
    } catch (e) {
      diag.error = 'fpSs_(): ' + e.message;
    }

    if (ss) {
      const names = ['PRODUCTOS','CLIENTES','VEHICULOS','VENTAS','EGRESOS','CONFIG'];
      names.forEach(n => diag.namedRanges[n] = !!ss.getRangeByName(n));

      const countIds = (rangeName) => {
        const r = ss.getRangeByName(rangeName);
        if (!r) return 0;
        const vals = r.getValues();
        let c = 0;
        for (let i = 1; i < vals.length; i++) if (String(vals[i][0] || '').trim()) c++;
        return c;
      };
      diag.counts.productos = countIds('PRODUCTOS');
      diag.counts.clientes = countIds('CLIENTES');
      diag.counts.vehiculos = countIds('VEHICULOS');

      // Si existe getVentaFormBootstrap (Code.gs), lo usamos; si no, armamos un bootstrap mínimo.
      if (typeof getVentaFormBootstrap === 'function') {
        diag.bootstrap = getVentaFormBootstrap();
      } else {
        diag.bootstrap = fpOk_('OK', {
          paymentMethods: fpGetPaymentMethodsWeb_(),
          productos: [],
          clientes: [],
          vehiculos: [],
        });
      }
    }

    return fpOk_('OK', diag);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * Debug de mobile: render 100% server-side para diagnosticar por qué los combos salen vacíos.
 * URL: WEBAPP_URL?app=mobile&debug=1
 */
function renderMobileDebug_() {
  const tpl = HtmlService.createTemplateFromFile('MobileDebug');
  const email = fpActiveEmail_();
  tpl.email = email;
  tpl.isAdmin = fpIsAdmin_(email);
  tpl.isMobileAllowed = fpIsMobileAllowed_(email);

  const admin = String(fpGetConfigWeb_('ADMIN_EMAIL') || '').trim();
  tpl.adminEmail = admin ? (admin.replace(/(^.).*(@.*$)/, '$1***$2')) : '(vacío)';

  const allowed = String(fpGetConfigWeb_('MOBILE_ALLOWED_EMAILS') || '').trim();
  tpl.allowedList = allowed || '(vacío)';

  // Spreadsheet / named ranges
  const propsId = PropertiesService.getScriptProperties().getProperty('FP_SPREADSHEET_ID') || '';
  tpl.propsSpreadsheetId = propsId || '(no seteado)';

  const diag = {
    spreadsheetOpenedById: false,
    spreadsheetName: '',
    namedRanges: {},
    counts: { productos: 0, clientes: 0, vehiculos: 0 },
    bootstrap: null,
    error: null
  };

  try {
    let ss = null;
    try {
      ss = fpSsWeb_();
      diag.spreadsheetName = ss.getName();
      diag.spreadsheetOpenedById = true;
    } catch (e) {
      diag.error = 'fpSs_(): ' + e.message;
    }

    if (ss) {
      const names = ['PRODUCTOS','CLIENTES','VEHICULOS','VENTAS','EGRESOS','CONFIG'];
      names.forEach(n => {
        const r = ss.getRangeByName(n);
        diag.namedRanges[n] = !!r;
      });

      // Conteos simples: cuenta IDs no vacíos
      const countIds = (rangeName) => {
        const r = ss.getRangeByName(rangeName);
        if (!r) return 0;
        const vals = r.getValues();
        let c = 0;
        for (let i = 1; i < vals.length; i++) {
          if (String(vals[i][0] || '').trim()) c++;
        }
        return c;
      };
      diag.counts.productos = countIds('PRODUCTOS');
      diag.counts.clientes = countIds('CLIENTES');
      diag.counts.vehiculos = countIds('VEHICULOS');

      // Resultado de bootstrap real (para ver si está fallando y por qué)
      const b = (typeof getVentaFormBootstrap === 'function') ? getVentaFormBootstrap() : fpOk_('OK', { paymentMethods: fpGetPaymentMethodsWeb_(), productos: [], clientes: [], vehiculos: [] });
      diag.bootstrap = b;
    }
  } catch (e) {
    diag.error = (diag.error ? diag.error + ' | ' : '') + e.message;
  }

  tpl.diagJson = JSON.stringify(diag, null, 2);
  return tpl.evaluate()
    .setTitle('Avícola Baccaro - Mobile Debug')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** =========================
 *  Agregaciones (JSON)
 *  ========================= */

function fpParseDia_(diaStr) {
  // "dd/MM/yyyy" -> Date
  const s = String(diaStr || '').trim();
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
  if (!m) return null;
  return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
}

function fpParseMonthKey_(mesKey) {
  // "MM/yyyy" -> Date (primer día del mes)
  const s = String(mesKey || '').trim();
  const m = /^(\d{2})\/(\d{4})$/.exec(s);
  if (!m) return null;
  return new Date(Number(m[2]), Number(m[1]) - 1, 1);
}

function fpPayKey_(formaPago) {
  const fp = String(formaPago || '').trim().toLowerCase();
  if (fp === 'efectivo') return 'efectivo';
  // normaliza variantes
  if (fp === 'mercado pago' || fp === 'mercadopago' || fp === 'mp') return 'mercadoPago';
  if (fp === 'cheque') return 'cheque';
  return 'otros';
}

function fpDiaStrFromCellWeb_(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, fpTz_(), 'dd/MM/yyyy');
  }
  const s = String(value).trim();
  if (!s) return '';
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return `${m[3]}/${m[2]}/${m[1]}`;
  return s; // fallback (no bloquea)
}

/**
 * getVentasPorDia() -> [{fecha, efectivo, mercadoPago, total}]
 */
function getVentasPorDia() {
  try {
    const pagos = fpTryGetTableWeb_('PAGOS');
    const t = pagos || fpGetTableWeb_('VENTAS');
    const map = new Map(); // diaStr -> {fecha, efectivo, mercadoPago, cheque, otros, total}

    for (let i = 1; i < t.values.length; i++) {
      const dia = fpDiaStrFromCellWeb_(t.values[i][0]);
      if (!dia) continue;
      const formaPago = pagos ? t.values[i][5] : t.values[i][8];
      if (String(formaPago || '').trim().toLowerCase() === 'cuenta corriente') continue; // no es dinero cobrado
      const total = fpToNumber_(pagos ? t.values[i][6] : t.values[i][9], 0);

      const k = dia;
      if (!map.has(k)) map.set(k, { fecha: k, efectivo: 0, mercadoPago: 0, cheque: 0, otros: 0, total: 0 });
      const obj = map.get(k);
      const pk = fpPayKey_(formaPago);
      obj[pk] = (obj[pk] || 0) + total;
      obj.total += total;
    }

    const arr = Array.from(map.values());
    arr.sort((a, b) => {
      const da = fpParseDia_(a.fecha);
      const db = fpParseDia_(b.fecha);
      return (da ? da.getTime() : 0) - (db ? db.getTime() : 0);
    });

    // Solo dejamos campos esperados (más "otros" por compatibilidad futura)
    const out = arr.map(x => ({
      fecha: x.fecha,
      efectivo: x.efectivo || 0,
      mercadoPago: x.mercadoPago || 0,
      cheque: x.cheque || 0,
      total: x.total || 0,
      otros: x.otros || 0,
    }));
    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getVentasPorMes() -> [{mes, efectivo, mercadoPago, total}]
 */
function getVentasPorMes() {
  try {
    const pagos = fpTryGetTableWeb_('PAGOS');
    const t = pagos || fpGetTableWeb_('VENTAS');
    const map = new Map(); // "MM/yyyy" -> acumulados

    for (let i = 1; i < t.values.length; i++) {
      const diaCell = t.values[i][0];
      const diaStr = fpDiaStrFromCellWeb_(diaCell);
      if (!diaStr) continue;
      const mesKey = (diaCell instanceof Date) ? fpMonthKey_(diaCell) : diaStr.substring(3, 10); // MM/yyyy
      const formaPago = pagos ? t.values[i][5] : t.values[i][8];
      if (String(formaPago || '').trim().toLowerCase() === 'cuenta corriente') continue; // no es dinero cobrado
      const total = fpToNumber_(pagos ? t.values[i][6] : t.values[i][9], 0);

      if (!map.has(mesKey)) map.set(mesKey, { mes: mesKey, efectivo: 0, mercadoPago: 0, cheque: 0, otros: 0, total: 0 });
      const obj = map.get(mesKey);
      const pk = fpPayKey_(formaPago);
      obj[pk] = (obj[pk] || 0) + total;
      obj.total += total;
    }

    const arr = Array.from(map.values());
    arr.sort((a, b) => {
      const da = fpParseMonthKey_(a.mes);
      const db = fpParseMonthKey_(b.mes);
      return (da ? da.getTime() : 0) - (db ? db.getTime() : 0);
    });

    const out = arr.map(x => ({
      mes: x.mes,
      efectivo: x.efectivo || 0,
      mercadoPago: x.mercadoPago || 0,
      cheque: x.cheque || 0,
      total: x.total || 0,
      otros: x.otros || 0,
    }));
    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getStockPorProducto() -> [{producto, stock}]
 */
function getStockPorProducto() {
  try {
    const p = fpGetTableWeb_('PRODUCTOS');
    const out = [];
    for (let i = 1; i < p.values.length; i++) {
      const id = String(p.values[i][0] || '').trim();
      if (!id) continue;
      const nombre = p.values[i][1];
      const stock = fpToNumber_(p.values[i][3], 0);
      out.push({ producto: nombre || id, stock: stock });
    }
    out.sort((a, b) => (a.producto > b.producto ? 1 : -1));
    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getIngresosPorProducto() -> [{producto, ingreso}]
 */
function getIngresosPorProducto() {
  try {
    const ventas = fpGetTableWeb_('VENTAS');
    const productos = fpGetTableWeb_('PRODUCTOS');

    const prodNameById = new Map();
    for (let i = 1; i < productos.values.length; i++) {
      const id = String(productos.values[i][0] || '').trim();
      if (!id) continue;
      prodNameById.set(id, productos.values[i][1] || id);
    }

    const sumByProd = new Map();
    for (let i = 1; i < ventas.values.length; i++) {
      const prodId = String(ventas.values[i][4] || '').trim();
      if (!prodId) continue;
      const total = fpToNumber_(ventas.values[i][9], 0);
      sumByProd.set(prodId, (sumByProd.get(prodId) || 0) + total);
    }

    const out = Array.from(sumByProd.entries()).map(([prodId, ingreso]) => ({
      producto: prodNameById.get(prodId) || prodId,
      ingreso: ingreso,
    }));
    out.sort((a, b) => b.ingreso - a.ingreso);
    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getEgresosMensuales() -> [{mes, egreso}]
 */
function getEgresosMensuales() {
  try {
    const eg = fpGetTableWeb_('EGRESOS');
    const map = new Map(); // "MM/yyyy" -> sum

    for (let i = 1; i < eg.values.length; i++) {
      const fecha = eg.values[i][0];
      if (!fecha) continue;

      let mesKey = '';
      if (fecha instanceof Date) {
        mesKey = fpMonthKey_(fecha);
      } else {
        // Intento: si viene dd/MM/yyyy, extrae MM/yyyy
        const s = String(fecha).trim();
        if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) mesKey = s.substring(3, 10);
      }

      if (!mesKey) continue;
      const monto = fpToNumber_(eg.values[i][3], 0);
      map.set(mesKey, (map.get(mesKey) || 0) + monto);
    }

    const out = Array.from(map.entries()).map(([mes, egreso]) => ({ mes, egreso }));
    out.sort((a, b) => {
      const da = fpParseMonthKey_(a.mes);
      const db = fpParseMonthKey_(b.mes);
      return (da ? da.getTime() : 0) - (db ? db.getTime() : 0);
    });

    return fpOk_('OK', out);
  } catch (e) {
    return fpFail_(e.message);
  }
}

/**
 * getBalance() -> {ingresos, egresos, balance}
 * (del mes actual)
 */
function getBalance() {
  try {
    const now = new Date();
    const mesActual = fpMonthKey_(now); // "MM/yyyy"

    const ventasMes = getVentasPorMes();
    const egresosMes = getEgresosMensuales();
    const ingresos = (ventasMes.data || []).reduce((acc, r) => (r.mes === mesActual ? acc + fpToNumber_(r.total, 0) : acc), 0);
    const egresos = (egresosMes.data || []).reduce((acc, r) => (r.mes === mesActual ? acc + fpToNumber_(r.egreso, 0) : acc), 0);
    return fpOk_('OK', { ingresos, egresos, balance: ingresos - egresos, mes: mesActual });
  } catch (e) {
    return fpFail_(e.message);
  }
}

/** =========================
 *  Export PDF (server-side, sin depender de print del navegador)
 *  ========================= */

function exportDashboardPdf() {
  try {
    const email = fpActiveEmail_();
    if (!fpIsAdmin_(email)) return fpFail_('Acceso denegado');

    const ss = fpSsWeb_();

    // 1) Preparar hoja de export
    const shName = 'DashboardPDF';
    let sh = ss.getSheetByName(shName);
    if (!sh) sh = ss.insertSheet(shName);
    sh.clear();
    // Evita errores por merges persistentes de ejecuciones previas (clear no siempre rompe merges)
    try { sh.getRange('A1:K60').breakApart(); } catch (e) {}
    sh.setHiddenGridlines(true);
    sh.setFrozenRows(0);
    sh.setFrozenColumns(0);
    sh.getRange('A:K').setFontFamily('Arial').setFontSize(10).setFontColor('#0f172a');

    // Layout base (A4 apaisado)
    // Columnas: A..K
    sh.setColumnWidths(1, 1, 170); // A
    sh.setColumnWidths(2, 1, 120); // B
    sh.setColumnWidths(3, 1, 120); // C
    sh.setColumnWidths(4, 1, 120); // D
    sh.setColumnWidths(5, 1, 120); // E
    sh.setColumnWidths(6, 1, 120); // F
    sh.setColumnWidths(7, 1, 20);  // G (separador)
    sh.setColumnWidths(8, 1, 170); // H
    sh.setColumnWidths(9, 1, 120); // I
    sh.setColumnWidths(10, 1, 120); // J
    sh.setColumnWidths(11, 1, 120); // K

    // Helpers de estilo
    const setSectionTitle = (row, col, title, width) => {
      const r = sh.getRange(row, col, 1, width);
      r.merge();
      r.setValue(title);
      r.setFontWeight('bold').setFontSize(12);
      r.setBackground('#eef2ff');
      r.setBorder(true, true, true, true, true, true, 'rgba(15,23,42,.15)', SpreadsheetApp.BorderStyle.SOLID);
    };

    const applyTableStyle = (range, moneyCols) => {
      // range incluye header en 1ra fila
      const rows = range.getNumRows();
      const cols = range.getNumColumns();
      // Header
      range.getCell(1, 1).offset(0, 0, 1, cols)
        .setFontWeight('bold')
        .setBackground('#eef2ff')
        .setBorder(true, true, true, true, true, true, 'rgba(15,23,42,.12)', SpreadsheetApp.BorderStyle.SOLID);
      // Body zebra + bordes suaves
      if (rows > 1) {
        for (let r = 2; r <= rows; r++) {
          const bg = (r % 2 === 0) ? '#ffffff' : '#f8fafc';
          range.getCell(r, 1).offset(0, 0, 1, cols).setBackground(bg);
        }
        range.setBorder(true, true, true, true, true, true, 'rgba(15,23,42,.10)', SpreadsheetApp.BorderStyle.SOLID);
      }
      // Formato moneda
      (moneyCols || []).forEach(c => {
        if (rows > 1) range.getCell(2, c).offset(0, 0, rows - 1, 1).setNumberFormat('$#,##0.00');
      });
      return range;
    };

    const kpiBlock = (row, col, label, value, accent) => {
      const box = sh.getRange(row, col, 2, 2);
      box.setBackground('#ffffff')
        .setBorder(true, true, true, true, true, true, 'rgba(15,23,42,.12)', SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(row, col).setValue(label).setFontColor('#475569').setFontWeight('bold');
      sh.getRange(row + 1, col).setValue(Number(value || 0)).setNumberFormat('$#,##0.00').setFontSize(16).setFontWeight('bold');
      // Barra de acento
      sh.getRange(row, col + 1, 2, 1).setBackground(accent || '#e0e7ff');
      sh.getRange(row, col + 1).setValue('');
      sh.getRange(row + 1, col + 1).setValue('');
    };

    // Encabezado (más claro)
    const nowStr = Utilities.formatDate(new Date(), fpTz_(), 'dd/MM/yyyy HH:mm:ss');
    sh.getRange('A1:K1').merge().setValue('Avícola Baccaro — Dashboard').setFontSize(18).setFontWeight('bold');
    sh.getRange('A2:K2').merge().setValue('Generado: ' + nowStr + ' · Admin: ' + email).setFontSize(10).setFontColor('#475569');

    // 2) KPI (mes actual)
    const bal = getBalance().data || { ingresos: 0, egresos: 0, balance: 0, mes: fpMonthKey_(new Date()) };
    sh.getRange('A4').setValue('Mes').setFontColor('#475569').setFontWeight('bold');
    sh.getRange('B4').setValue(bal.mes || '').setFontWeight('bold');
    kpiBlock(5, 1, 'Ingresos (mes)', bal.ingresos || 0, '#dcfce7'); // verde claro
    kpiBlock(5, 3, 'Egresos (mes)', bal.egresos || 0, '#fee2e2'); // rojo claro
    kpiBlock(5, 5, 'Balance (mes)', bal.balance || 0, '#e0e7ff'); // azul claro

    // 3) Tablas de datos (suficiente para un PDF “limpio” sin depender de charts)
    const startRow = 9;
    setSectionTitle(startRow, 1, 'Ventas por día (forma de pago)', 6);
    const vDia = getVentasPorDia().data || [];
    const vDiaTable = [['Fecha', 'Efectivo', 'Mercado Pago', 'Cheque', 'Otros', 'Total']];
    vDia.forEach(r => vDiaTable.push([r.fecha, r.efectivo || 0, r.mercadoPago || 0, r.cheque || 0, r.otros || 0, r.total || 0]));
    const rDia = sh.getRange(startRow + 1, 1, vDiaTable.length, vDiaTable[0].length).setValues(vDiaTable);
    applyTableStyle(rDia, [2, 3, 4, 5, 6]);

    const startRow2 = startRow + vDiaTable.length + 3;
    setSectionTitle(startRow2, 1, 'Ventas por mes (forma de pago)', 6);
    const vMes = getVentasPorMes().data || [];
    const vMesTable = [['Mes', 'Efectivo', 'Mercado Pago', 'Cheque', 'Otros', 'Total']];
    vMes.forEach(r => vMesTable.push([r.mes, r.efectivo || 0, r.mercadoPago || 0, r.cheque || 0, r.otros || 0, r.total || 0]));
    const rMes = sh.getRange(startRow2 + 1, 1, vMesTable.length, vMesTable[0].length).setValues(vMesTable);
    applyTableStyle(rMes, [2, 3, 4, 5, 6]);

    // Columna derecha: Ingresos por producto + Stock + Egresos por mes
    const rightRow = startRow;
    setSectionTitle(rightRow, 8, 'Ingresos por producto', 4);
    const ing = getIngresosPorProducto().data || [];
    const ingTable = [['Producto', 'Ingreso']];
    ing.slice(0, 30).forEach(r => ingTable.push([r.producto, r.ingreso || 0]));
    const rIng = sh.getRange(rightRow + 1, 8, ingTable.length, 2).setValues(ingTable);
    applyTableStyle(rIng, [2]);

    // Stock por producto (debajo)
    const stockRow = rightRow + ingTable.length + 3;
    setSectionTitle(stockRow, 8, 'Stock por producto', 4);
    const stock = getStockPorProducto().data || [];
    const stockTable = [['Producto', 'Stock']];
    stock.slice(0, 30).forEach(r => stockTable.push([r.producto, Number(r.stock || 0)]));
    const rStock = sh.getRange(stockRow + 1, 8, stockTable.length, 2).setValues(stockTable);
    applyTableStyle(rStock, []);

    // Egresos por mes (debajo)
    const egrRow = stockRow + stockTable.length + 3;
    setSectionTitle(egrRow, 8, 'Egresos por mes', 4);
    const egr = getEgresosMensuales().data || [];
    const egrTable = [['Mes', 'Egreso']];
    egr.slice(0, 24).forEach(r => egrTable.push([r.mes, Number(r.egreso || 0)]));
    const rEgr = sh.getRange(egrRow + 1, 8, egrTable.length, 2).setValues(egrTable);
    applyTableStyle(rEgr, [2]);

    // Separador visual
    sh.getRange('G1:G60').setBackground('#ffffff');

    SpreadsheetApp.flush();

    // 4) Exportar esa hoja como PDF
    const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export' +
      '?format=pdf' +
      '&gid=' + sh.getSheetId() +
      '&size=A4' +
      '&portrait=false' +
      // A4 + encuadre consistente
      // scale: 1=100%, 2=fit width (según export de Sheets; si no aplica, fitw toma prioridad)
      '&scale=2' +
      '&fitw=true' +
      // márgenes en pulgadas (valores bajos para aprovechar A4 sin cortar)
      '&top_margin=0.25' +
      '&bottom_margin=0.25' +
      '&left_margin=0.25' +
      '&right_margin=0.25' +
      '&sheetnames=false' +
      '&printtitle=false' +
      '&pagenumbers=false' +
      '&gridlines=false' +
      '&fzr=false';

    const token = ScriptApp.getOAuthToken();
    const resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    const code = resp.getResponseCode();
    if (code < 200 || code >= 300) {
      throw new Error('Export PDF falló (HTTP ' + code + '). Asegurate de haber autorizado el script como propietario.');
    }
    const blob = resp.getBlob().setName('AvicolaBaccaro_Dashboard_' + Utilities.formatDate(new Date(), fpTz_(), 'yyyyMMdd_HHmmss') + '.pdf');

    const root = (function(){
      const it = DriveApp.getFoldersByName('Avicola Baccaro');
      return it.hasNext() ? it.next() : DriveApp.createFolder('Avicola Baccaro');
    })();
    const exp = (function(){
      const it = root.getFoldersByName('Exports');
      return it.hasNext() ? it.next() : root.createFolder('Exports');
    })();

    const file = exp.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    return fpOk_('PDF generado', { url: file.getUrl(), fileId: file.getId() });
  } catch (e) {
    return fpFail_(e.message);
  }
}
