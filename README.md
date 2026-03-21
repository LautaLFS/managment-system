## Avícola Baccaro (Google Apps Script + Google Sheets)

Sistema financiero/contable basado en Google Sheets con:
- **Modales internos** (PC/web) desde el menú **“Avícola Baccaro”**
- **Web‑App** para **móvil** (`?app=mobile`) y **dashboard** (solo admin)
- **CRUD** de Productos/Clientes/Repartidores/Vehículos (baja lógica: columna `deleted_at`, sin borrar filas)
- **AuditLog**: registro de desactivaciones/restauraciones (hoja `AuditLog`)
- **Ventas** (con control de stock)
- **Egresos**
- **Imágenes** de productos en Drive (`Avicola Baccaro/Productos`)
- **Reportes internos** (hoja oculta `Reportes` con fórmulas)

### Archivos del proyecto
- `Code.gs`: inicialización, menú, CRUD, ventas/egresos, Drive, reportes.
- `Dashboard.gs`: `doGet(e)`, control de acceso, agregaciones JSON, render HTML.
- HTML:
  - `Styles.html`, `ClientUtils.html`
  - Modales: `VentaForm.html`, `EgresoForm.html`, `ProductosModal.html`, `ClientesModal.html`, `VehiculosModal.html`, `ReportesModal.html`
  - Web‑App: `Dashboard.html`, `MobileApp.html`
  - Denegación: `AccessDenied.html`, `MobileAccessDenied.html`

### 1) Crear hojas y named ranges
1. Abrí tu Google Sheet.
2. Extensiones → Apps Script.
3. Pegá todos los archivos del repo (o copiá/creá cada archivo con el mismo nombre).
4. Volvé a la hoja y recargá (para que ejecute `onOpen`).
5. Menú **Avícola Baccaro** → **Inicializar / Reparar (fpInit)**.

Esto crea/actualiza las hojas:
`Productos`, `Clientes`, `Repartidores`, `Vehículos`, `Ventas`, `Egresos`, `Configuración`, `Reportes` (oculta), `AuditLog`, etc.
y define los named ranges (incl. `AUDIT_LOG`).
Las tablas maestras incluyen **`deleted_at`**: ejecutá **fpInit** una vez para migrar columnas.

### 2) Configuración obligatoria
En la hoja **Configuración** (tabla `CONFIG`) completá:
- **ADMIN_EMAIL**: tu correo (admin).
- **PAYMENT_METHODS**: por defecto `["Efectivo","Mercado Pago"]` (JSON).
- **MOBILE_ALLOWED_EMAILS**: correos separados por coma (opcional).

### 3) Publicar la Web‑App
1. En Apps Script → **Deploy** → **New deployment**
2. Tipo: **Web app**
3. **Execute as**: *Me (owner)*
4. **Who has access**: *Anyone* (incluso anónimo)
5. Deploy → Copiá la URL.
6. Pegala en Configuración → `WEBAPP_URL`.

URLs:
- Dashboard: `WEBAPP_URL`
- Móvil: `WEBAPP_URL?app=mobile`

### 4) Probar
- En Sheets: Menú **Avícola Baccaro** → **Productos/Clientes/Vehículos** (cargar datos).
- Menú → **Registrar Venta** (valida stock + descuento + forma de pago).
- Menú → **Registrar Egreso**.
- Menú → **Reportes**.
- Web‑App:
  - Dashboard: solo `ADMIN_EMAIL`.
  - Mobile: `ADMIN_EMAIL` o incluido en `MOBILE_ALLOWED_EMAILS`.

