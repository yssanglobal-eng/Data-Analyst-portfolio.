/**
 * Pipeline Retail GCP - Gobernanza y Validación de Catálogos Comerciales
 * Valida integridad, reglas de negocio, catálogo de responsables y umbrales financieros
 * antes de su ingesta en Google BigQuery.
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Pipeline Retail')
    .addItem('Validar y Estandarizar Catálogos', 'validarYLimpiarCatalogos')
    .addToUi();
}

function validarYLimpiarCatalogos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojasObjetivo = ['departments', 'aisles'];
  const responsablesAutorizados = [
    'Ana Morales',
    'Carlos Ruiz',
    'Sofía Vega',
    'Luis Mendoza',
    'Elena Castro',
    'Jorge Navarro'
  ];
  const resumenErrores = [];

  hojasObjetivo.forEach(nombreHoja => {
    const hoja = ss.getSheetByName(nombreHoja);
    if (!hoja) {
      resumenErrores.push(`No se encontró la pestaña: ${nombreHoja}`);
      return;
    }

    const rango = hoja.getDataRange();
    const datos = rango.getValues();
    if (datos.length <= 1) return;

    const idsVistos = new Set();
    const nombresVistos = new Set();
    let filasCorregidas = 0;

    for (let i = 1; i < datos.length; i++) {
      const id = datos[i][0];
      const nombre = datos[i][1];

      // 1. Validar valores nulos o vacíos
      if (id === '' || id === null || nombre === '' || nombre === null) {
        resumenErrores.push(`[${nombreHoja}] Fila ${i + 1}: ID o nombre vacío.`);
        continue;
      }

      // 2. Validar ID entero positivo y sin duplicados
      if (!Number.isInteger(Number(id)) || Number(id) <= 0) {
        resumenErrores.push(`[${nombreHoja}] Fila ${i + 1}: ID inválido (${id}).`);
      } else if (idsVistos.has(String(id))) {
        resumenErrores.push(`[${nombreHoja}] Fila ${i + 1}: ID duplicado (${id}).`);
      } else {
        idsVistos.add(String(id));
      }

      // 3. Estandarizar texto y validar solo letras/espacios y nombres únicos
      const nombreLimpio = String(nombre).trim().toLowerCase();
      if (nombre !== nombreLimpio) {
        hoja.getRange(i + 1, 2).setValue(nombreLimpio);
        filasCorregidas++;
      }

      if (!/^[a-z\s]+$/.test(nombreLimpio)) {
        resumenErrores.push(`[${nombreHoja}] Fila ${i + 1}: Nombre con caracteres no permitidos ('${nombreLimpio}').`);
      } else if (nombresVistos.has(nombreLimpio)) {
        resumenErrores.push(`[${nombreHoja}] Fila ${i + 1}: Nombre duplicado ('${nombreLimpio}').`);
      } else {
        nombresVistos.add(nombreLimpio);
      }

      // 4. Reglas de negocio específicas para 'departments'
      if (nombreHoja === 'departments') {
        const responsable = String(datos[i][2] || '').trim();
        const metaMensual = Number(datos[i][3]);

        // Validar contra catálogo cerrado de responsables autorizados
        if (!responsablesAutorizados.includes(responsable)) {
          resumenErrores.push(`[departments] Fila ${i + 1}: Responsable no autorizado ('${responsable}').`);
        }

        // Validar umbral mínimo de meta mensual ($50,000 MXN)
        if (isNaN(metaMensual) || metaMensual < 50000) {
          resumenErrores.push(`[departments] Fila ${i + 1}: Meta mensual fuera de umbral mínimo ($${metaMensual}).`);
        }
      }
    }

    Logger.log(`Pestaña '${nombreHoja}' validada. Registros únicos: ${idsVistos.size}. Corregidos: ${filasCorregidas}`);
  });

  registrarLogEjecucion(ss, resumenErrores);
}

function registrarLogEjecucion(ss, errores) {
  let hojaLog = ss.getSheetByName('audit_log');
  if (!hojaLog) {
    hojaLog = ss.insertSheet('audit_log');
    hojaLog.appendRow(['timestamp', 'usuario', 'estatus', 'detalle']);
  }

  const fecha = new Date();
  const usuario = Session.getActiveUser().getEmail() || 'proceso_automatico';
  const estatus = errores.length === 0 ? 'OK - Listo para BigQuery' : 'ALERTA - Revisar datos';
  const detalle = errores.length === 0 ? 'Sin errores de integridad ni duplicados.' : errores.join(' | ');

  hojaLog.appendRow([fecha, usuario, estatus, detalle]);
}