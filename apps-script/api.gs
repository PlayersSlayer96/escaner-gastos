/**
 * ESCÁNER DE GASTOS — Servicio para la app instalable (GitHub Pages)
 *
 * La app instalable no puede usar google.script.run: le habla a este script por HTTPS (doPost)
 * con una clave secreta guardada en la propiedad API_CLAVE. Sin la clave correcta, no responde nada.
 *
 * Se publica como una segunda implementación: Aplicación web · Ejecutar como: Yo · Acceso: Cualquier usuario.
 */

// Lo único que la app puede pedir: las mismas funciones que usa la pantalla de Apps Script.
const ACCIONES_API = {
  modeloActual: modeloActual,
  estadoModelos: estadoModelos,
  guardarModeloPreferido: guardarModeloPreferido,
  procesarDocumento: procesarDocumento,
  guardarGastos: guardarGastos,
  descartarDocumento: descartarDocumento,
  registrarGastoManual: registrarGastoManual,
  listarConceptos: listarConceptos,
  guardarConcepto: guardarConcepto,
  eliminarConcepto: eliminarConcepto,
  resumenPresupuesto: resumenPresupuesto,
  detalleGasto: detalleGasto,
  ajustarGasto: ajustarGasto,
  estadoViajes: estadoViajes,
  iniciarViaje: iniciarViaje,
  terminarViaje: terminarViaje,
  resumenViaje: resumenViaje,
  cambiarGastoDeViaje: cambiarGastoDeViaje,
  guardarSaldos: guardarSaldos,
  guardarCorte: guardarCorte,
  pagarTarjeta: pagarTarjeta,
};

/**
 * Pedido de la app: cuerpo JSON {clave, accion, args}. Responde {ok: true, resultado} o {ok: false, error}.
 * La app lo envía como texto plano para que el navegador no exija permisos adicionales (CORS).
 */
function doPost(e) {
  let pedido;
  try {
    pedido = JSON.parse(e && e.postData ? e.postData.contents : '');
  } catch (error) {
    return respuestaApi_({ ok: false, error: 'Pedido no válido.' });
  }
  if (!claveApiValida_(pedido && pedido.clave)) {
    Utilities.sleep(1000); // frena a quien intente adivinar la clave
    return respuestaApi_({ ok: false, error: 'Clave incorrecta: revisa la conexión en la app.' });
  }
  const accion = ACCIONES_API[pedido.accion];
  if (!accion || !Object.prototype.hasOwnProperty.call(ACCIONES_API, pedido.accion)) {
    return respuestaApi_({ ok: false, error: 'Acción desconocida: ' + pedido.accion });
  }
  try {
    const resultado = accion.apply(null, Array.isArray(pedido.args) ? pedido.args : []);
    return respuestaApi_({ ok: true, resultado: resultado === undefined ? null : resultado });
  } catch (error) {
    return respuestaApi_({ ok: false, error: error && error.message ? error.message : String(error) });
  }
}

function respuestaApi_(cuerpo) {
  return ContentService.createTextOutput(JSON.stringify(cuerpo)).setMimeType(ContentService.MimeType.JSON);
}

function claveApiValida_(clave) {
  const guardada = PropertiesService.getScriptProperties().getProperty('API_CLAVE') || '';
  if (guardada.length < 32 || typeof clave !== 'string' || clave.length !== guardada.length) return false;
  // Comparación sin atajos: tarda lo mismo acierte o falle.
  let diferencia = 0;
  for (let i = 0; i < guardada.length; i++) diferencia |= guardada.charCodeAt(i) ^ clave.charCodeAt(i);
  return diferencia === 0;
}

/**
 * Ejecútala una vez desde el editor: crea la clave (si no existe) y la muestra en el registro
 * de ejecución para copiarla en la app. La clave nunca se escribe en el código.
 */
function crearClaveApi() {
  const propiedades = PropertiesService.getScriptProperties();
  let clave = propiedades.getProperty('API_CLAVE');
  if (!clave) {
    clave = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    propiedades.setProperty('API_CLAVE', clave);
    Logger.log('✅ Clave creada.');
  } else {
    Logger.log('Ya tenías una clave (no se cambió).');
  }
  Logger.log('Clave para la app: ' + clave);
}

/** Si crees que alguien vio la clave: crea una nueva. La anterior deja de funcionar de inmediato. */
function cambiarClaveApi() {
  PropertiesService.getScriptProperties().deleteProperty('API_CLAVE');
  crearClaveApi();
}
