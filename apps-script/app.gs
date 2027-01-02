 /**
 * ESCÁNER DE GASTOS — App web
 *
 * Recibe una foto de factura o un PDF de extracto, lo lee con IA (Gemini o Claude),
 * propone conceptos, detecta duplicados y calcula el cashback de Dale en Ísimo.
 * Después de tu revisión, guarda los gastos en la pestaña "Gastos".
 *
 * Usa las constantes de Configuracion.gs (HOJA_GASTOS, COLUMNAS_GASTOS, etc.).
 *
 * Propiedades del script (Configuración del proyecto → Propiedades del script):
 *   GEMINI_API_KEY     clave de Gemini
 *   ANTHROPIC_API_KEY  clave de Claude (opcional: respaldo cuando Gemini falla)
 *   PROVEEDOR_IA       "gemini" (por defecto) o "claude": cuál se intenta primero
 *   GEMINI_MODELO      opcional, para cambiar el modelo de Gemini
 *   CLAUDE_MODELO      opcional, para cambiar el modelo de Claude (p. ej. claude-haiku-5-5)
 */

const CARPETA_DOCUMENTOS = 'Escáner de gastos - Documentos';
const MODELO_GEMINI_POR_DEFECTO = 'gemini-3.8-flash';
const MODELO_CLAUDE_POR_DEFECTO = 'claude-opus-5-5';
const UN_DIA_MS = 24 * 60 * 60 * 1000;

// ───────────────────────── Entrada de la app web ─────────────────────────

/**
 * La pantalla de Apps Script. Como la implementación de la app instalable acepta a "Cualquier
 * usuario", la pantalla solo se entrega a ti (la cuenta dueña) o a quien traiga la clave (?k=...).
 */
function doGet(e) {
  const clave = PropertiesService.getScriptProperties().getProperty('API_CLAVE');
  const activo = Session.getActiveUser().getEmail();
  const autorizado = !clave || (activo && activo === Session.getEffectiveUser().getEmail()) ||
    (e && e.parameter && claveApiValida_(e.parameter.k));
  if (!autorizado) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">No autorizado.</p>')
      .setTitle('Escáner de gastos');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Escáner de gastos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Paso 1: lee el documento y devuelve una propuesta para revisar (no guarda gastos todavía).
 * @param {{base64: string, mimeType: string, nombre: string}} archivo
 */
function procesarDocumento(archivo) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const catalogo = leerCatalogo_(libro);

  // El archivo original queda archivado en Drive como soporte del gasto.
  const nombre = Utilities.formatDate(new Date(), zona_(), 'yyyy-MM-dd HHmm') + ' - ' + archivo.nombre;
  const guardado = carpetaDocumentos_().createFile(
    Utilities.newBlob(Utilities.base64Decode(archivo.base64), archivo.mimeType, nombre)
  );

  try {
    const lectura = leerDocumento_(archivo, catalogo);
    const propuesta = armarPropuesta_(lectura, catalogo, leerGastos_(libro));
    propuesta.archivoId = guardado.getId();
    propuesta.archivoUrl = guardado.getUrl();
    propuesta.modeloUsado = lectura._modelo || '';
    return propuesta;
  } catch (e) {
    guardado.setTrashed(true);
    throw e;
  }
}

/**
 * Paso 2: guarda en "Gastos" las filas que revisaste y aprobaste.
 */
function guardarGastos(datos) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const catalogo = leerCatalogo_(libro);
  const hoja = libro.getSheetByName(HOJA_GASTOS);
  const existentes = leerGastos_(libro);
  const esFactura = datos.fuente === 'Factura';

  const filas = datos.filas.map(function (f) { return completarFila_(f, catalogo); });
  filas.forEach(function (f) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(f.fecha)) {
      throw new Error('Falta la fecha de "' + (f.descripcion || f.comercio) + '".');
    }
  });

  const cashback = esFactura
    ? aplicarCashback_(filas, datos.entidad, datos.medioPago, catalogo, existentes, datos.archivoId)
    : 0;

  // La regla de RappiPay vive en la hoja (columna R "Fecha presupuesto" de Gastos (todos)):
  // aquí se guarda la fecha real de compra y el medio de pago escrito como la hoja lo reconoce.
  const medioPago = medioPagoParaHoja_(datos.medioPago);

  const ahora = new Date();
  const valores = filas.map(function (f) {
    return [
      aFecha_(f.fecha), f.fecha.slice(0, 7), datos.fuente, f.comercio, f.descripcion,
      f.cantidad, f.valorUnitario, f.valorTotal, f.cashback, f.valorTotal - f.cashback,
      medioPago, f.categoria, f.concepto, f.estado, datos.archivoUrl,
      datos.archivoId, ahora, f.nota,
    ];
  });
  const primeraFila = hoja.getLastRow() + 1;
  const faltantes = primeraFila + valores.length - 1 - hoja.getMaxRows();
  if (faltantes > 0) hoja.insertRowsAfter(hoja.getMaxRows(), faltantes);
  hoja.getRange(primeraFila, 1, valores.length, COLUMNAS_GASTOS.length).setValues(valores);

  return {
    guardadas: filas.length,
    total: suma_(filas, 'valorTotal'),
    cashback: cashback,
    reglasNuevas: esFactura ? 0 : aprenderReglas_(libro, catalogo, datos.filas),
    duplicadosMarcados: esFactura ? marcarExtractosDuplicados_(existentes, filas, catalogo) : 0,
    facturasDiferidas: esFactura ? 0 : reemplazarFacturasDiferidas_(existentes, datos.filas),
    periodoRappi: esRappiPay_(medioPago) ? periodoDeFecha_(fechaPresupuestoRappi_(filas[0].fecha)) : '',
  };
}

// La tarjeta de crédito RappiPay: la hoja corre sus compras al periodo en que se paga la tarjeta
// (columna R de Gastos (todos), solo si el medio dice exactamente "RappiPay").
// RappiCuenta (la cuenta y su tarjeta débito) es dinero que sale de una vez: no es RappiPay.
function esRappiPay_(medioPago) {
  const texto = normalizar_(medioPago);
  return /RAPPI/.test(texto) && !/CUENTA|DEBITO/.test(texto);
}

/**
 * Lleva lo que diga la factura, el extracto o la app a una de las opciones de MEDIOS_PAGO
 * ("efectivo " → Efectivo, "Bre-b bancolombia" → Bancolombia, "RappiCard" → RappiPay…).
 * Lo que no reconoce (p. ej. otra tarjeta de crédito) se guarda tal cual, sin espacios de más.
 */
function medioPagoParaHoja_(medioPago) {
  const original = String(medioPago || '').trim().replace(/\s+/g, ' ');
  const texto = normalizar_(original);
  if (!texto) return '';
  if (/RAPPI/.test(texto)) return esRappiPay_(original) ? 'RappiPay' : 'RappiCuenta';
  if (/CREDITO/.test(texto)) return original;
  if (/EFECTIVO|CASH/.test(texto)) return 'Efectivo';
  if (/DALE/.test(texto)) return 'Dale';
  if (/NEQUI/.test(texto)) return 'Nequi';
  if (/BANCOLOMBIA/.test(texto)) return 'Bancolombia';
  return original;
}

/**
 * Copia de la fórmula de la columna R, solo para avisar en la app (la hoja es la que cuenta):
 * ciclo del 21 al 20; la compra cuenta el día 20 del mes en que cierra su ciclo.
 * "2026-11-15" → "2026-11-20"; "2026-11-25" → "2026-12-20".
 */
function fechaPresupuestoRappi_(fechaCompra) {
  const compra = aFecha_(fechaCompra);
  // Con la tabla "Cortes RappiCard": la fecha de pago del extracto de esa compra.
  const segunCorte = fechaDePagoRappi_(compra);
  if (segunCorte) return segunCorte;
  const cierre = new Date(compra.getFullYear(), compra.getMonth() + (compra.getDate() >= 21 ? 1 : 0), 20);
  return Utilities.formatDate(cierre, zona_(), 'yyyy-MM-dd');
}

/** "2026-12-05" → "2026-11" (el periodo de nómina va del 20 al 19). */
function periodoDeFecha_(fechaTexto) {
  const f = aFecha_(fechaTexto);
  const inicio = new Date(f.getFullYear(), f.getMonth() - (f.getDate() >= DIA_NOMINA ? 0 : 1), DIA_NOMINA);
  return Utilities.formatDate(inicio, zona_(), 'yyyy-MM');
}

/**
 * Gasto sin factura escaneada (efectivo, una transferencia, algo que no trae recibo).
 * Se guarda igual que los demás, con fuente "Manual". Si ya hay un gasto del mismo valor
 * en fechas cercanas, se guarda igual pero se avisa por si es el mismo.
 */
function registrarGastoManual(datos) {
  const fecha = String(datos.fecha || '');
  const valor = Math.round(Number(datos.valor) || 0);
  const comercio = String(datos.comercio || '').trim();
  const descripcion = String(datos.descripcion || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Escribe la fecha del gasto.');
  if (valor <= 0) throw new Error('Escribe el valor del gasto.');
  if (!comercio && !descripcion) throw new Error('Escribe dónde o en qué gastaste.');
  if (!String(datos.concepto || '').trim()) throw new Error('Elige un concepto.');

  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const tolerancia = Number(ajuste_(leerCatalogo_(libro), 'Días de tolerancia para duplicados', 3));
  const parecido = leerGastos_(libro).filter(function (g) {
    return g.estado !== 'Descartado' && g.valorTotal === valor && dias_(g.fecha, aFecha_(fecha)) <= tolerancia;
  })[0];

  const resultado = guardarGastos({
    fuente: 'Manual',
    entidad: comercio,
    medioPago: datos.medioPago,
    archivoId: 'manual-' + new Date().getTime(),
    archivoUrl: '',
    filas: [{
      fecha: fecha, comercio: comercio, descripcion: descripcion || comercio, cantidad: 1, valorTotal: valor,
      concepto: datos.concepto, conceptoOriginal: datos.concepto, nota: datos.nota,
    }],
  });
  if (parecido) {
    resultado.aviso = 'Ojo: ya había un gasto de ' + pesos_(valor) + ' del ' + formatoFecha_(parecido.fecha) +
      (parecido.comercio ? ' (' + parecido.comercio + ')' : '') + '. Si es el mismo, marca uno como Descartado.';
  }
  return resultado;
}

/** Si descartas un documento en la revisión, su archivo va a la papelera de Drive. */
function descartarDocumento(archivoId) {
  if (archivoId) DriveApp.getFileById(archivoId).setTrashed(true);
}

// ───────────────────────── Lectura con IA (Gemini o Claude) ─────────────────────────

/**
 * Lee el documento con el proveedor principal (propiedad PROVEEDOR_IA: "gemini" o "claude";
 * por defecto Gemini). Si falla y está configurada la clave del otro proveedor, lo intenta con ese.
 */
function leerDocumento_(archivo, catalogo) {
  const propiedades = PropertiesService.getScriptProperties();
  const principal = String(propiedades.getProperty('PROVEEDOR_IA') || 'gemini').trim().toLowerCase();
  const orden = principal === 'claude' ? ['claude', 'gemini'] : ['gemini', 'claude'];
  const proveedores = {
    gemini: { clave: 'GEMINI_API_KEY', leer: leerConGemini_ },
    claude: { clave: 'ANTHROPIC_API_KEY', leer: leerConClaude_ },
  };

  const errores = [];
  for (let i = 0; i < orden.length; i++) {
    const proveedor = proveedores[orden[i]];
    if (!propiedades.getProperty(proveedor.clave)) continue;
    try {
      return proveedor.leer(archivo, catalogo);
    } catch (e) {
      errores.push(e.message);
    }
  }
  if (!errores.length) {
    throw new Error('No hay ninguna clave de IA configurada. Agrega GEMINI_API_KEY o ANTHROPIC_API_KEY en las propiedades del script.');
  }
  throw new Error(errores.join(' — '));
}

/** Reintenta cuando el servicio está saturado o falla temporalmente (429 y 5xx). */
function llamarConReintentos_(llamada, esperas) {
  const esperasMs = esperas || [2000, 5000];
  let respuesta = llamada();
  for (let i = 0; i < esperasMs.length && esErrorTemporal_(respuesta.getResponseCode()); i++) {
    Utilities.sleep(esperasMs[i]);
    respuesta = llamada();
  }
  return respuesta;
}

function esErrorTemporal_(codigo) {
  return codigo === 429 || codigo >= 500;
}

/** Extrae el JSON de la respuesta aunque venga con texto o bloques ``` alrededor. */
function interpretarJson_(texto, proveedor) {
  const inicio = texto.indexOf('{');
  const fin = texto.lastIndexOf('}');
  try {
    return JSON.parse(texto.slice(inicio, fin + 1));
  } catch (e) {
    throw new Error('No pude interpretar la respuesta de ' + proveedor + '. Intenta de nuevo o con una foto más clara.');
  }
}

function claveDe_(propiedad) {
  // Quita espacios, saltos de línea o comillas que se cuelan al pegar la clave.
  const clave = String(PropertiesService.getScriptProperties().getProperty(propiedad) || '')
    .replace(/[\s"'“”]/g, '');
  if (!clave) throw new Error('Falta la clave ' + propiedad + ' en las propiedades del script.');
  return clave;
}

// ── Gemini ──

// En automático se usa el último modelo que respondió bien y, si está ocupado, el siguiente.
const MODELO_AUTOMATICO = 'auto';
const SEGUNDOS_CACHE_MODELOS = 6 * 60 * 60;
const MAX_MODELOS_A_INTENTAR = 3;

function leerConGemini_(archivo, catalogo) {
  const clave = claveDe_('GEMINI_API_KEY');
  const propiedades = PropertiesService.getScriptProperties();
  const elegido = propiedades.getProperty('GEMINI_MODELO') || MODELO_AUTOMATICO;
  const cuerpo = {
    contents: [{
      role: 'user',
      parts: [
        { text: instrucciones_(catalogo) },
        { inlineData: { mimeType: archivo.mimeType, data: archivo.base64 } },
      ],
    }],
    generationConfig: { responseMimeType: 'application/json', temperature: 0 },
  };

  // Primero el modelo elegido (o el último que funcionó); la lista completa solo se pide si ese falla.
  let modelo = elegido === MODELO_AUTOMATICO
    ? propiedades.getProperty('GEMINI_ULTIMO_OK') || MODELO_GEMINI_POR_DEFECTO
    : elegido;
  const intentados = [];
  let respuesta = null;
  let primerCodigo = 0;
  let lista = null;
  while (modelo && intentados.length < MAX_MODELOS_A_INTENTAR) {
    intentados.push(modelo);
    const actual = modelo;
    // Un solo reintento corto con el primero; con los demás se cambia de modelo de una vez.
    respuesta = llamarConReintentos_(function () { return llamarGemini_(clave, actual, cuerpo); },
      intentados.length === 1 ? [1500] : []);
    const codigo = respuesta.getResponseCode();
    if (!primerCodigo) primerCodigo = codigo;
    if (codigo === 200 || !(codigo === 404 || esErrorTemporal_(codigo))) break;
    lista = lista || modelosGemini_(clave);
    modelo = lista.filter(function (m) { return intentados.indexOf(m) < 0; })[0];
  }
  const usado = intentados[intentados.length - 1];

  const texto = respuesta.getContentText();
  if (respuesta.getResponseCode() !== 200) {
    throw new Error(explicarErrorGemini_(respuesta.getResponseCode(), texto));
  }
  propiedades.setProperty('GEMINI_ULTIMO_OK', usado);
  // Si el modelo que elegiste ya no existe, la app vuelve a automático.
  if (elegido !== MODELO_AUTOMATICO && primerCodigo === 404) propiedades.setProperty('GEMINI_MODELO', MODELO_AUTOMATICO);

  const candidato = (JSON.parse(texto).candidates || [])[0];
  const partes = candidato && candidato.content && candidato.content.parts;
  if (!partes) {
    throw new Error('Gemini no pudo leer el documento. Intenta con una foto más clara y bien iluminada.');
  }
  const lectura = interpretarJson_(partes.map(function (p) { return p.text || ''; }).join(''), 'Gemini');
  lectura._modelo = usado;
  return lectura;
}

function llamarGemini_(clave, modelo, cuerpo) {
  return UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': clave },
    payload: JSON.stringify(cuerpo),
    muteHttpExceptions: true,
  });
}

/**
 * Modelos "gemini-X-flash" y "gemini-X-flash-lite" disponibles para tu clave,
 * del más reciente al más antiguo (a igual versión, "flash" antes que "flash-lite").
 * La lista se guarda 6 horas para no preguntarle a Google cada vez.
 */
function modelosGemini_(clave) {
  const cache = CacheService.getScriptCache();
  const guardada = cache.get('modelosGemini');
  if (guardada) return JSON.parse(guardada);

  const respuesta = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000', {
    headers: { 'x-goog-api-key': clave },
    muteHttpExceptions: true,
  });
  if (respuesta.getResponseCode() !== 200) return [];

  const version = function (nombre) { return parseFloat(nombre.split('-')[1]) || 0; };
  const esLite = function (nombre) { return /-lite$/.test(nombre) ? 1 : 0; };
  const modelos = (JSON.parse(respuesta.getContentText()).models || [])
    .filter(function (m) { return (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0; })
    .map(function (m) { return String(m.name).replace('models/', ''); })
    .filter(function (n) { return /^gemini-\d+(\.\d+)?-flash(-lite)?$/.test(n); })
    .sort(function (a, b) { return version(b) - version(a) || esLite(a) - esLite(b); });
  if (modelos.length) cache.put('modelosGemini', JSON.stringify(modelos), SEGUNDOS_CACHE_MODELOS);
  return modelos;
}

/** Para abrir la app sin esperar: modelo elegido y lista guardada, sin consultar a Google. */
function modeloActual() {
  const propiedades = PropertiesService.getScriptProperties();
  const guardada = CacheService.getScriptCache().get('modelosGemini');
  return {
    actual: propiedades.getProperty('GEMINI_MODELO') || MODELO_AUTOMATICO,
    ultimoOk: propiedades.getProperty('GEMINI_ULTIMO_OK') || '',
    modelos: guardada ? JSON.parse(guardada).slice(0, 4) : [],
  };
}

/**
 * Para el botón ↻ de la app: revisa en paralelo si responden los 4 modelos más recientes.
 * Hace una consulta mínima por modelo (unos pocos tokens).
 */
function estadoModelos() {
  const clave = claveDe_('GEMINI_API_KEY');
  const base = modeloActual();
  const modelos = modelosGemini_(clave).slice(0, 4);
  if (base.actual !== MODELO_AUTOMATICO && modelos.indexOf(base.actual) < 0) modelos.unshift(base.actual);

  const prueba = JSON.stringify({
    contents: [{ role: 'user', parts: [{ text: 'Responde solo: OK' }] }],
    generationConfig: { maxOutputTokens: 5 },
  });
  const respuestas = UrlFetchApp.fetchAll(modelos.map(function (m) {
    return {
      url: 'https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent',
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': clave },
      payload: prueba,
      muteHttpExceptions: true,
    };
  }));

  const estados = modelos.map(function (m, i) {
    const codigo = respuestas[i].getResponseCode();
    return { nombre: m, estado: codigo === 200 ? 'disponible' : esErrorTemporal_(codigo) ? 'ocupado' : 'no disponible' };
  });
  // En automático, la próxima lectura empieza por el primero que respondió.
  const disponible = estados.filter(function (e) { return e.estado === 'disponible'; })[0];
  if (disponible && base.actual === MODELO_AUTOMATICO) {
    PropertiesService.getScriptProperties().setProperty('GEMINI_ULTIMO_OK', disponible.nombre);
    base.ultimoOk = disponible.nombre;
  }
  return { actual: base.actual, ultimoOk: base.ultimoOk, modelos: estados };
}

/** Guarda el modelo elegido en el selector ("auto" o un modelo de Gemini). */
function guardarModeloPreferido(modelo) {
  if (modelo !== MODELO_AUTOMATICO && !/^gemini-[\w.-]+$/.test(String(modelo))) throw new Error('Modelo no válido: ' + modelo);
  PropertiesService.getScriptProperties().setProperty('GEMINI_MODELO', modelo);
  return modelo;
}

function explicarErrorGemini_(codigo, texto) {
  if (/API_KEY_INVALID|API key not valid/i.test(texto)) {
    return 'La clave de Gemini no es válida. Revisa GEMINI_API_KEY (ejecuta "probarClaveGemini" en el editor).';
  }
  if (codigo === 403) return 'La clave de Gemini no tiene permiso (error 403). Revisa que la API esté habilitada en tu proyecto.';
  if (codigo === 404) return 'El modelo de Gemini no existe o cambió de nombre (error 404).';
  if (codigo === 429) return 'Se alcanzó el límite de uso de Gemini (error 429). Espera un minuto o revisa la facturación.';
  if (codigo >= 500) return 'Gemini está saturado o con fallas en este momento (error ' + codigo + ').';
  return 'Gemini respondió con error ' + codigo + ': ' + texto.slice(0, 300);
}

// ── Claude ──

function leerConClaude_(archivo, catalogo) {
  const clave = claveDe_('ANTHROPIC_API_KEY');
  const modelo = PropertiesService.getScriptProperties().getProperty('CLAUDE_MODELO') || MODELO_CLAUDE_POR_DEFECTO;
  const adjunto = archivo.mimeType === 'application/pdf'
    ? { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: archivo.base64 } }
    : { type: 'image', source: { type: 'base64', media_type: archivo.mimeType, data: archivo.base64 } };

  const cuerpo = {
    model: modelo,
    max_tokens: 16000,
    // Leer una factura es una extracción sencilla: esfuerzo bajo = más rápido y más barato.
    output_config: { effort: 'low' },
    messages: [{ role: 'user', content: [adjunto, { type: 'text', text: instrucciones_(catalogo) }] }],
  };
  const encabezados = { 'x-api-key': clave, 'anthropic-version': '2026-10-21' };
  // Si un filtro de seguridad declina el documento, el servidor lo reintenta con otro modelo
  // dentro de la misma llamada. Haiku no tiene esta opción.
  if (modelo.indexOf('haiku') < 0) {
    cuerpo.fallbacks = 'default';
    encabezados['anthropic-beta'] = 'server-side-fallback-2026-07-01';
  }

  const respuesta = llamarConReintentos_(function () {
    return UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post',
      contentType: 'application/json',
      headers: encabezados,
      payload: JSON.stringify(cuerpo),
      muteHttpExceptions: true,
    });
  });
  const texto = respuesta.getContentText();
  if (respuesta.getResponseCode() !== 200) {
    throw new Error(explicarErrorClaude_(respuesta.getResponseCode(), texto));
  }

  const datos = JSON.parse(texto);
  if (datos.stop_reason === 'refusal') throw new Error('Claude no procesó este documento.');
  if (datos.stop_reason === 'max_tokens') throw new Error('El documento es demasiado largo para leerlo de una vez.');
  const respuestaTexto = (datos.content || [])
    .filter(function (b) { return b.type === 'text'; })
    .map(function (b) { return b.text; })
    .join('');
  const lectura = interpretarJson_(respuestaTexto, 'Claude');
  lectura._modelo = datos.model || modelo;
  return lectura;
}

function explicarErrorClaude_(codigo, texto) {
  if (codigo === 401) return 'La clave de Claude no es válida. Revisa ANTHROPIC_API_KEY (ejecuta "probarClaveClaude" en el editor).';
  if (codigo === 403) return 'La clave de Claude no tiene permiso (error 403).';
  if (codigo === 404) return 'El modelo de Claude no existe (error 404). Revisa la propiedad CLAUDE_MODELO.';
  if (codigo === 429) return 'Se alcanzó el límite de uso de Claude (error 429). Espera un minuto o revisa tu saldo.';
  if (codigo >= 500) return 'Claude está saturado o con fallas en este momento (error ' + codigo + ').';
  return 'Claude respondió con error ' + codigo + ': ' + texto.slice(0, 300);
}

// ── Diagnóstico (ejecútalas desde el editor; el resultado sale en el "Registro de ejecución") ──

function probarClaveGemini() {
  const original = String(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '');
  if (!original) {
    Logger.log('❌ No existe la propiedad GEMINI_API_KEY. Revisa el nombre exacto en Configuración del proyecto.');
    return;
  }
  const clave = claveDe_('GEMINI_API_KEY');
  Logger.log('Longitud de la clave: ' + clave.length + ' caracteres (normalmente son 39).');
  Logger.log('Empieza por "AIza": ' + (clave.indexOf('AIza') === 0 ? 'sí' : 'NO — probablemente copiaste otro dato'));
  if (original !== clave) Logger.log('⚠️ La clave guardada tenía espacios, saltos de línea o comillas de más.');

  const respuesta = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models', {
    headers: { 'x-goog-api-key': clave },
    muteHttpExceptions: true,
  });
  if (respuesta.getResponseCode() !== 200) {
    Logger.log('❌ ' + explicarErrorGemini_(respuesta.getResponseCode(), respuesta.getContentText()));
    return;
  }
  Logger.log('✅ La clave de Gemini funciona.');
  const configurado = PropertiesService.getScriptProperties().getProperty('GEMINI_MODELO');
  Logger.log('Modelo en uso: ' + (configurado || MODELO_GEMINI_POR_DEFECTO) +
    (configurado ? ' (propiedad GEMINI_MODELO)' : ' (valor por defecto del código)'));
  Logger.log('Modelos disponibles: ' + (modelosGemini_(clave).join(', ') || 'no se encontró ninguno'));
}

function probarClaveClaude() {
  if (!PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY')) {
    Logger.log('❌ No existe la propiedad ANTHROPIC_API_KEY. Revisa el nombre exacto en Configuración del proyecto.');
    return;
  }
  const clave = claveDe_('ANTHROPIC_API_KEY');
  Logger.log('Empieza por "sk-ant-": ' + (clave.indexOf('sk-ant-') === 0 ? 'sí' : 'NO — probablemente copiaste otro dato'));

  const respuesta = UrlFetchApp.fetch('https://api.anthropic.com/v1/models', {
    headers: { 'x-api-key': clave, 'anthropic-version': '2026-10-21' },
    muteHttpExceptions: true,
  });
  if (respuesta.getResponseCode() !== 200) {
    Logger.log('❌ ' + explicarErrorClaude_(respuesta.getResponseCode(), respuesta.getContentText()));
    return;
  }
  Logger.log('✅ La clave de Claude funciona.');
  Logger.log('Modelo en uso: ' +
    (PropertiesService.getScriptProperties().getProperty('CLAUDE_MODELO') || MODELO_CLAUDE_POR_DEFECTO));
  Logger.log('Proveedor principal: ' +
    (PropertiesService.getScriptProperties().getProperty('PROVEEDOR_IA') || 'gemini'));
}

function instrucciones_(catalogo) {
  const conceptos = catalogo.conceptos.map(function (c) {
    return '- ' + c.nombre + ': ' + c.incluye;
  }).join('\n');
  const cuentas = ajuste_(catalogo, 'Cuentas propias (separadas por coma)', 'Bancolombia, Nequi, RappiPay, Dale');

  return [
    'Eres un asistente que registra gastos personales en Colombia (pesos colombianos, COP).',
    'Hoy es ' + Utilities.formatDate(new Date(), zona_(), 'yyyy-MM-dd') + '.',
    'Analiza el documento adjunto. Puede ser:',
    '  a) una FACTURA o tirilla de compra (D1, Éxito, Ara, Ísimo, tiendas, droguerías, estaciones de gasolina...), o',
    '  b) un EXTRACTO de cuenta (Bancolombia, Nequi o RappiPay), o',
    '  c) un EXTRACTO DE TARJETA DE CRÉDITO (por ejemplo RappiCard o Bancolombia), o',
    '  d) una COMPRA EN LÍNEA: captura de un pedido en Temu, Mercado Libre, Amazon, Falabella u otra tienda virtual.',
    '',
    'Conceptos permitidos (usa exactamente uno de estos nombres):',
    conceptos,
    '',
    'Reglas:',
    '- Valores como números enteros en pesos, sin puntos ni símbolos. En Colombia el punto separa miles: "12.500" es 12500.',
    '- Fechas en formato AAAA-MM-DD. En Colombia se escribe día/mes/año: "8/09/26" es 2026-09-08.',
    '  Copia el año que aparece en el documento. Si no tiene año, usa el de la fecha más reciente que no sea futura.',
    '  No confundas la fecha de compra con la de resolución o vigencia de la DIAN.',
    '- NUNCA inventes datos. Si la imagen está en blanco, borrosa o no es una factura o extracto, devuelve "items": [].',
    '- FACTURA: una fila por producto. Si un producto tiene descuento, réstalo de su valor_total.',
    '  Asigna a cada producto su propio concepto (por ejemplo: detergente → Hogar, leche → Mercado).',
    '- COMPRA EN LÍNEA: "tipo_documento": "compra_en_linea", "entidad" = la tienda (TEMU, Mercado Libre…), "fecha" = fecha del pedido.',
    '  Una fila por artículo con "valor_total" = el precio que muestra el artículo × cantidad (si el artículo trae su',
    '  propio precio rebajado, usa ese). NO restes ahí los descuentos del pedido completo.',
    '  En "ajustes" lista lo que cambia el total del pedido: créditos, cupones, descuentos, envío, impuestos',
    '  (negativo si resta, positivo si suma). "total" = lo que realmente se pagó o se cobró a la tarjeta.',
    '  "cuotas" = número de cuotas si el pedido dice que se pagó a cuotas; si no, 1.',
    '- EXTRACTO: una fila por movimiento, con su propia fecha. En "tipo" usa:',
    '  "ingreso" para entradas de dinero, también las que llegan desde otra cuenta del titular;',
    '  "transferencia_propia" SOLO para salidas que el titular envía a otra de sus propias cuentas (' + cuentas + ').',
    '    Un envío a otra persona o comercio es "gasto" aunque llegue a una cuenta Bancolombia, Nequi, RappiPay o Dale.',
    '    Si dudas, usa "gasto".',
    '  "pago_tarjeta" para pagos hacia una tarjeta de crédito (ej. "PAGO TARJETA", "PAGO TC");',
    '  "gasto" para todas las demás salidas (compras, pagos, Bre-B a otras personas o comercios).',
    '- TARJETA DE CRÉDITO: registra SOLO lo que se paga con este extracto, nunca el valor completo de una compra diferida.',
    '  Una fila por compra, con "valor_total" = lo que se cobra de esa compra en este extracto (la cuota del mes más sus intereses, si tiene).',
    '  En compras diferidas (ej. "2/6" o "cuota 2 de 6"): "cuota_actual": 2, "cuotas_total": 6 y "valor_compra" = valor original de la compra.',
    '  Compras a una cuota: "cuota_actual": 1, "cuotas_total": 1, "valor_compra" = su valor.',
    '  "fecha" = fecha de la compra. Intereses, cuota de manejo y seguros cobrados aparte son filas "gasto".',
    '  Pagos o abonos que le hiciste a la tarjeta son "pago_tarjeta". El saldo de cuotas futuras NO es una fila.',
    '  "pago_del_mes" = el valor a pagar con este extracto (cuotas del mes, intereses y cargos), NO el pago total de la deuda.',
    '- En pagos Bre-B o transferencias, pon el nombre del destinatario en "comercio" y en "destino" copia, tal como',
    '  aparece, el celular, la llave Bre-B (ej. "@usuario") o el número de cuenta de destino, con sus asteriscos si',
    '  viene enmascarado (ej. "*9168"). Si el movimiento no muestra ninguno, deja "destino" vacío.',
    '- Si el gasto no encaja en ningún concepto, usa "Otros" y escribe en "nota" qué es, en 2 a 4 palabras (ej. "regalo cumpleaños", "papelería").',
    '',
    'Responde SOLO con JSON con esta forma:',
    '{"tipo_documento": "factura", "extracto", "tarjeta_credito" o "compra_en_linea",',
    ' "entidad": "nombre del comercio (factura) o del banco (extracto o tarjeta)",',
    ' "fecha": "AAAA-MM-DD de la factura, vacío en extractos",',
    ' "medio_de_pago": "efectivo, tarjeta débito, tarjeta crédito, Dale, Nequi... o vacío",',
    ' "tarjeta": "últimos 4 dígitos de la tarjeta con que se pagó si aparecen (ej. ************1234 → 1234), o vacío",',
    ' "total": número total pagado de la factura o del pedido (0 en extractos),',
    ' "ajustes": [{"descripcion": "texto", "valor": número}] solo en compra en línea,',
    ' "cuotas": número, solo en compra en línea,',
    ' "fecha_limite_pago": "AAAA-MM-DD, solo en tarjeta de crédito",',
    ' "pago_del_mes": número, solo en tarjeta de crédito,',
    ' "items": [{"fecha": "AAAA-MM-DD", "comercio": "texto", "descripcion": "texto", "cantidad": número,',
    '            "valor_total": número, "concepto": "texto", "nota": "solo si el concepto es Otros, si no vacío",',
    '            "destino": "celular, llave o cuenta de destino, solo en transferencias; si no, vacío",',
    '            "cuota_actual": número, "cuotas_total": número, "valor_compra": número (estos tres solo en tarjeta),',
    '            "tipo": "gasto", "ingreso", "transferencia_propia" o "pago_tarjeta"}]}',
  ].join('\n');
}

// ───────────────────────── Propuesta para revisar ─────────────────────────

function armarPropuesta_(lectura, catalogo, existentes) {
  const esTarjeta = lectura.tipo_documento === 'tarjeta_credito';
  const esFactura = lectura.tipo_documento !== 'extracto' && !esTarjeta;
  const entidad = String(lectura.entidad || '').trim();
  const fuente = esFactura ? 'Factura' : fuenteExtracto_(entidad);
  const tolerancia = Number(ajuste_(catalogo, 'Días de tolerancia para duplicados', 3));
  // RappiPay: se guarda la fecha de compra y la hoja aplica su regla (columna R de Gastos (todos)).
  // Otras tarjetas: lo del extracto se paga con la nómina del periodo de la fecha límite de pago.
  const tarjetaRappi = esTarjeta && esRappiPay_(entidad);
  const fechaPago = esTarjeta && !tarjetaRappi ? String(lectura.fecha_limite_pago || '') : '';
  const avisos = [];
  const filas = [];
  const excluidos = [];

  (lectura.items || []).forEach(function (item) {
    const cuotas = Number(item.cuotas_total) || 1;
    const fila = {
      fecha: esFactura ? String(lectura.fecha || '') : String(fechaPago || item.fecha || ''),
      fechaCompra: esTarjeta ? String(item.fecha || '') : '',
      valorCompra: esTarjeta ? Math.round(Math.abs(Number(item.valor_compra) || 0)) : 0,
      cuotas: esTarjeta ? cuotas : 0,
      comercio: esFactura ? entidad : String(item.comercio || ''),
      descripcion: String(item.descripcion || '') + (esTarjeta && cuotas > 1
        ? ' (cuota ' + (Number(item.cuota_actual) || '?') + ' de ' + cuotas + ')'
        : ''),
      cantidad: Number(item.cantidad) || 1,
      // Algunos extractos muestran las salidas en negativo.
      valorTotal: Math.round(esFactura ? Number(item.valor_total) || 0 : Math.abs(Number(item.valor_total) || 0)),
      concepto: buscarConcepto_(catalogo, item.concepto).nombre,
      tipo: item.tipo || 'gasto',
      cashback: 0,
      estado: 'OK',
      motivo: '',
      nota: String(item.nota || ''),
    };

    // En extractos las reglas mandan. En facturas solo ayudan si Gemini no supo el concepto,
    // para no perder la clasificación por producto (D1 vende comida y aseo en la misma factura).
    const regla = buscarRegla_(catalogo.reglas, fila.comercio + ' ' + fila.descripcion);
    // La IA a veces toma un envío a otra persona por una transferencia propia (p. ej. desde RappiPay a la
    // cuenta Bancolombia de un tercero). Un movimiento excluido no se puede rescatar en la revisión, así
    // que sin una regla que lo confirme solo se acepta si el destino es uno de tus celulares, llaves o cuentas.
    if (fila.tipo === 'transferencia_propia' && !(regla && regla.tipo === 'Transferencia propia') &&
        !destinoEsPropio_([item.destino, item.comercio, item.descripcion].join(' '), catalogo)) {
      fila.tipo = 'gasto';
    }
    if (regla && (!esFactura || fila.concepto === 'Otros')) {
      if (regla.tipo === 'Transferencia propia') fila.tipo = 'transferencia_propia';
      else if (regla.tipo === 'Ignorar') fila.tipo = 'ignorar';
      else if (regla.concepto) fila.concepto = buscarConcepto_(catalogo, regla.concepto).nombre;
    }

    if (fila.tipo !== 'gasto' || fila.valorTotal <= 0) {
      fila.motivo = {
        transferencia_propia: 'Transferencia entre tus cuentas',
        ingreso: 'Ingreso',
        ignorar: 'Ignorado por una regla',
        pago_tarjeta: 'Pago a la tarjeta de crédito: sus compras se registran con el extracto de la tarjeta',
      }[fila.tipo] || 'Valor en cero';
      excluidos.push(fila);
      return;
    }
    if (fila.concepto !== 'Otros') fila.nota = '';
    else if (!fila.nota) fila.estado = 'Por clasificar';
    filas.push(fila);
  });

  // Compra en línea: créditos, cupones y envío se reparten entre los artículos para que sumen lo pagado.
  const esPedido = lectura.tipo_documento === 'compra_en_linea';
  if (esPedido) {
    const totalPagado = Math.round(Number(lectura.total) || 0);
    const diferencia = ajustarAlTotalPagado_(filas, totalPagado);
    if (diferencia) {
      const ajustes = (lectura.ajustes || []).filter(function (a) { return Number(a.valor); })
        .map(function (a) { return a.descripcion + ' ' + pesos_(Number(a.valor)); });
      avisos.push('Repartí ' + pesos_(diferencia) + (ajustes.length ? ' (' + ajustes.join(', ') + ')' : '') +
        ' entre los artículos según su precio, para que sumen lo que pagaste: ' + pesos_(totalPagado) + '.');
    }
  }

  marcarDuplicadosPropuesta_(filas, esFactura, existentes, tolerancia);

  // Compra en línea a cuotas: tú la cuentas cuota por cuota con el extracto de la tarjeta.
  const cuotasPedido = esPedido ? Number(lectura.cuotas) || 1 : 1;
  if (cuotasPedido > 1) {
    filas.forEach(function (f) {
      f.estado = 'Posible duplicado';
      f.motivo = 'compra a ' + cuotasPedido + ' cuotas: se cuenta cuota por cuota con el extracto de la tarjeta';
    });
  }

  let medioPago = esFactura ? String(lectura.medio_de_pago || '') : fuente.replace('Extracto ', '');
  // Pagada con una de tus tarjetas (ajuste "Tarjetas"): sus últimos 4 dígitos dicen cuál es.
  const porTarjeta = esFactura ? medioPorTarjeta_(String(lectura.tarjeta || '') + ' ' + medioPago, catalogo) : null;
  if (porTarjeta) {
    medioPago = porTarjeta.medio;
    avisos.push('Pagada con la tarjeta terminada en ' + porTarjeta.digitos + ': la registro como ' +
      etiquetaMedio_(porTarjeta.medio) + '.');
  }
  if (esTarjeta) {
    medioPago = tarjetaRappi ? 'RappiPay' : 'Tarjeta de crédito ' + medioPago;
    if (!tarjetaRappi && !fechaPago) avisos.push('No encontré la fecha límite de pago: usé la fecha de cada compra. Revisa las fechas.');
    const pagoDelMes = Math.round(Number(lectura.pago_del_mes) || 0);
    const sumaMes = suma_(filas, 'valorTotal');
    if (pagoDelMes && Math.abs(pagoDelMes - sumaMes) > 1) {
      avisos.push('Lo que leí suma ' + pesos_(sumaMes) + ', pero el extracto dice que este mes pagas ' + pesos_(pagoDelMes) +
        '. Revisa que cada compra diferida tenga solo la cuota del mes.');
    }
  }
  if (esFactura) {
    const sumaProductos = suma_(filas, 'valorTotal');
    const total = Math.round(Number(lectura.total) || 0);
    if (!esPedido && total && Math.abs(total - sumaProductos) > 1) {
      avisos.push('La suma de los productos (' + pesos_(sumaProductos) + ') no coincide con el total de la factura (' +
        pesos_(total) + '). Revisa los valores.');
    }
    // Si pagaste con Dale y la factura no lo dice, escribe "Dale" en Medio de pago: al guardar se calcula.
    aplicarCashback_(filas, entidad, medioPago, catalogo, existentes, null);
    if (esRappiPay_(medioPago) && /^\d{4}-\d{2}-\d{2}$/.test(String(lectura.fecha))) {
      medioPago = 'RappiPay';
      avisos.push('Pagada con RappiPay: tu hoja la contará en el periodo ' +
        periodoDeFecha_(fechaPresupuestoRappi_(String(lectura.fecha))) + ', el del pago de la tarjeta.');
    }
  } else if (!/BANCOLOMBIA|NEQUI|RAPPI/.test(normalizar_(entidad))) {
    avisos.push('No reconocí el banco "' + entidad + '". Lo registraré como ' + fuente + '.');
  }

  const avisoFechas = avisoFechasRaras_(filas, new Date());
  if (avisoFechas) avisos.push(avisoFechas);

  filas.forEach(function (f) {
    f.incluir = f.estado !== 'Posible duplicado';
    f.conceptoOriginal = f.concepto;
  });

  return {
    fuente: fuente,
    entidad: entidad,
    fecha: esFactura ? String(lectura.fecha || '') : '',
    medioPago: medioPagoParaHoja_(medioPago), // la app lo muestra en su lista de medios de pago
    filas: filas,
    excluidos: excluidos,
    avisos: avisos,
    conceptos: catalogo.conceptos.map(function (c) { return c.nombre; }),
    categorias: categoriasDisponibles_(catalogo.conceptos), // para crear un concepto desde la revisión
  };
}

/**
 * Reparte la diferencia entre el precio de los artículos y lo pagado (créditos, cupones, envío)
 * en proporción al precio de cada uno. El redondeo se lo queda el artículo más caro, así la suma
 * es exacta. Cada artículo ajustado guarda su precio en la descripción. Devuelve la diferencia.
 */
function ajustarAlTotalPagado_(filas, totalPagado) {
  const suma = suma_(filas, 'valorTotal');
  const diferencia = totalPagado - suma;
  if (!totalPagado || !suma || Math.abs(diferencia) <= 1) return 0;
  const mayor = filas.reduce(function (m, f, i) { return f.valorTotal > filas[m].valorTotal ? i : m; }, 0);
  let repartido = 0;
  filas.forEach(function (f, i) {
    f.precioLista = f.valorTotal;
    if (i === mayor) return;
    const ajuste = Math.round(diferencia * f.valorTotal / suma);
    f.valorTotal += ajuste;
    repartido += ajuste;
  });
  filas[mayor].valorTotal += diferencia - repartido;
  filas.forEach(function (f) {
    if (f.valorTotal !== f.precioLista) f.descripcion += ' (precio ' + pesos_(f.precioLista) + ')';
    delete f.precioLista;
  });
  return diferencia;
}

/** Una fecha mal leída manda el gasto a otro periodo del presupuesto: se avisa antes de guardar. */
function avisoFechasRaras_(filas, hoy) {
  const raras = [];
  filas.forEach(function (f) {
    // En la tarjeta la fecha límite de pago suele ser futura: se revisa la fecha de compra.
    const fecha = f.fechaCompra || f.fecha;
    if (!fecha || raras.indexOf(fecha) >= 0) return;
    const diasAtras = (hoy.getTime() - aFecha_(fecha).getTime()) / UN_DIA_MS;
    if (diasAtras < 0 || diasAtras > 180) raras.push(fecha);
  });
  return raras.length
    ? 'Revisa la fecha (' + raras.join(', ') + '): es futura o de hace más de 6 meses. De ella depende el periodo del presupuesto.'
    : '';
}

function marcarDuplicadosPropuesta_(filas, esFactura, existentes, tolerancia) {
  const facturas = facturasRegistradas_(existentes);

  if (esFactura) {
    if (!filas.length || !filas[0].fecha) return;
    const total = suma_(filas, 'valorTotal');
    const fecha = aFecha_(filas[0].fecha);
    const repetida = facturas.some(function (d) {
      return d.total === total && dias_(d.fecha, fecha) === 0;
    });
    if (repetida) {
      filas.forEach(function (f) {
        f.estado = 'Posible duplicado';
        f.motivo = 'ya hay una factura del mismo día por el mismo valor';
      });
    }
    return;
  }

  filas.forEach(function (f) {
    if (!f.fecha) return;
    const fecha = aFecha_(f.fecha);
    // En la tarjeta se compara la compra original (valor y fecha de compra), no la cuota del mes.
    const valorCompra = f.valorCompra || f.valorTotal;
    const fechaCompra = f.fechaCompra ? aFecha_(f.fechaCompra) : fecha;
    const factura = facturas.filter(function (d) {
      return d.total === valorCompra && dias_(d.fecha, fechaCompra) <= tolerancia;
    })[0];
    if (factura && f.cuotas > 1) {
      // Compra diferida con factura ya registrada: cuenta la cuota del mes y la factura deja de sumar
      // completa. La cuota toma el concepto principal de la factura.
      f.reemplaza = factura.id;
      f.concepto = factura.conceptoPrincipal;
      f.motivo = 'reemplaza la factura de ' + factura.comercio + ' del ' + formatoFecha_(factura.fecha) +
        ' por ' + pesos_(factura.total) + ': se cuenta por cuotas';
      return;
    }
    if (factura) {
      f.estado = 'Posible duplicado';
      f.motivo = 'coincide con la factura de ' + factura.comercio + ' del ' + formatoFecha_(factura.fecha);
      return;
    }
    const repetido = existentes.some(function (g) {
      return g.fuente.indexOf('Extracto') === 0 && g.valorTotal === f.valorTotal &&
        dias_(g.fecha, fecha) === 0 && normalizar_(g.comercio) === normalizar_(f.comercio) &&
        normalizar_(g.descripcion) === normalizar_(f.descripcion);
    });
    if (repetido) {
      f.estado = 'Posible duplicado';
      f.motivo = 'este movimiento ya está registrado';
    }
  });
}

// ───────────────────────── Cashback Dale en Ísimo ─────────────────────────

/**
 * Reparte entre los productos el cashback que corresponde a esta factura.
 * Regla: 20% de las compras de fin de semana acumuladas en el mes, solo si el
 * acumulado llega al mínimo, con tope mensual. Devuelve el cashback de esta factura.
 */
function aplicarCashback_(filas, comercio, medioPago, catalogo, existentes, idDocumento) {
  filas.forEach(function (f) { f.cashback = 0; });
  if (!esIsimo_(comercio) || !esDale_(medioPago) || !filas.length || !filas[0].fecha) return 0;

  const fecha = aFecha_(filas[0].fecha);
  const dias = diasValidos_(ajuste_(catalogo, 'Cashback: días válidos', 'Sábado, Domingo'));
  const desde = ajuste_(catalogo, 'Cashback: vigente desde', null);
  const hasta = ajuste_(catalogo, 'Cashback: vigente hasta', null);
  if (dias.indexOf(fecha.getDay()) < 0) return 0;
  if (desde instanceof Date && fecha < desde) return 0;
  if (hasta instanceof Date && fecha > hasta) return 0;

  const porcentaje = Number(ajuste_(catalogo, 'Cashback Dale en Issimo (%)', 0.2));
  const tope = Number(ajuste_(catalogo, 'Cashback: tope mensual', 10000));
  const minimo = Number(ajuste_(catalogo, 'Cashback: compra mínima', 40000));
  const mes = filas[0].fecha.slice(0, 7);

  const previas = existentes.filter(function (g) {
    return g.fuente === 'Factura' && g.mes === mes && esIsimo_(g.comercio) && esDale_(g.medioPago) && g.estado !== 'Descartado' &&
      g.idDocumento !== idDocumento && g.fecha instanceof Date && dias.indexOf(g.fecha.getDay()) >= 0;
  });
  const totalFactura = suma_(filas, 'valorTotal');
  const acumulado = suma_(previas, 'valorTotal') + totalFactura;
  const ganadoEnElMes = acumulado >= minimo ? Math.min(Math.round(acumulado * porcentaje), tope) : 0;
  const cashback = Math.max(0, ganadoEnElMes - suma_(previas, 'cashback'));
  if (!cashback || totalFactura <= 0) return 0;

  let repartido = 0;
  filas.forEach(function (f, i) {
    f.cashback = i === filas.length - 1 ? cashback - repartido : Math.round(cashback * f.valorTotal / totalFactura);
    repartido += f.cashback;
  });
  return cashback;
}

// Las facturas de Ísimo salen a nombre de su razón social, Plan B Investments S.A.S.
function esIsimo_(texto) {
  return /\bIS{1,2}IMO\b|PLAN\s*B\s*INVEST/.test(normalizar_(texto));
}

// El cashback solo aplica pagando con la tarjeta Dale.
function esDale_(medioPago) {
  return /\bDALE\b/.test(normalizar_(medioPago));
}

function diasValidos_(texto) {
  const numeros = { DOMINGO: 0, LUNES: 1, MARTES: 2, MIERCOLES: 3, JUEVES: 4, VIERNES: 5, SABADO: 6 };
  return normalizar_(texto).split(',').map(function (d) { return numeros[d.trim()]; })
    .filter(function (n) { return n !== undefined; });
}

// ───────────────────────── Después de guardar ─────────────────────────

/** En extractos: si cambiaste el concepto de un destinatario, la próxima vez se clasifica solo. */
function aprenderReglas_(libro, catalogo, filas) {
  const hoja = libro.getSheetByName(HOJA_CONCEPTOS);
  const conocidas = catalogo.reglas.map(function (r) { return r.texto; });
  const nuevas = [];
  const hoy = Utilities.formatDate(new Date(), zona_(), 'dd/MM/yyyy');

  filas.forEach(function (f) {
    const texto = normalizar_(f.comercio);
    if (!texto || !f.conceptoOriginal || f.concepto === f.conceptoOriginal || f.concepto === 'Otros') return;
    if (conocidas.indexOf(texto) >= 0) return;
    conocidas.push(texto);
    nuevas.push([texto, 'Gasto', f.concepto, 'Aprendida el ' + hoy]);
  });
  if (!nuevas.length) return 0;

  const columnaE = hoja.getRange('E2:E1000').getValues();
  let fila = 2;
  while (fila - 2 < columnaE.length && columnaE[fila - 2][0] !== '') fila++;
  hoja.getRange(fila, 5, nuevas.length, 4).setValues(nuevas);
  return nuevas.length;
}

/** Al guardar una factura, marca el movimiento del extracto que ya la incluía. */
function marcarExtractosDuplicados_(existentes, filas, catalogo) {
  const tolerancia = Number(ajuste_(catalogo, 'Días de tolerancia para duplicados', 3));
  const total = suma_(filas, 'valorTotal');
  const fecha = aFecha_(filas[0].fecha);
  const columnaEstado = COLUMNAS_GASTOS.indexOf('Estado') + 1;
  let marcados = 0;

  existentes.forEach(function (g) {
    if (g.fuente.indexOf('Extracto') !== 0 || g.estado === 'Descartado' || g.estado === 'Posible duplicado') return;
    if (g.valorTotal !== total || dias_(g.fecha, fecha) > tolerancia) return;
    hojaDe_(g).getRange(g.fila, columnaEstado).setValue('Posible duplicado');
    marcados++;
  });
  return marcados;
}

// ───────────────────────── Lectura de la hoja ─────────────────────────

function leerCatalogo_(libro) {
  const hoja = libro.getSheetByName(HOJA_CONCEPTOS);
  if (!hoja) throw new Error('No existe la pestaña "' + HOJA_CONCEPTOS + '".');
  const ultima = Math.max(hoja.getLastRow(), 2);
  const catalogo = { conceptos: [], reglas: [], ajustes: {} };

  hoja.getRange(2, 1, ultima - 1, 11).getValues().forEach(function (f) {
    if (f[0] !== '') catalogo.conceptos.push({ nombre: String(f[0]).trim(), categoria: String(f[1]).trim(), incluye: String(f[2]) });
    if (f[4] !== '') catalogo.reglas.push({ texto: normalizar_(f[4]), tipo: String(f[5]).trim(), concepto: String(f[6]).trim() });
    if (f[9] !== '') catalogo.ajustes[String(f[9]).trim()] = f[10];
  });
  return catalogo;
}

/**
 * Gastos del periodo actual y los ya archivados (la hoja archiva el 21), para que duplicados,
 * cashback y cambios de concepto vean todo. Cada gasto recuerda su pestaña y su fila.
 */
function leerGastos_(libro) {
  if (!libro.getSheetByName(HOJA_GASTOS)) throw new Error('No existe la pestaña "' + HOJA_GASTOS + '".');
  return [HOJA_GASTOS, HOJA_GASTOS_ARCHIVADOS].reduce(function (todos, nombre) {
    return todos.concat(leerPestanaGastos_(libro.getSheetByName(nombre)));
  }, []);
}

function leerPestanaGastos_(hoja) {
  if (!hoja) return [];
  const cantidad = hoja.getLastRow() - 1;
  if (cantidad < 1) return [];
  const c = function (nombre) { return COLUMNAS_GASTOS.indexOf(nombre); };

  return hoja.getRange(2, 1, cantidad, COLUMNAS_GASTOS.length).getValues().map(function (v, i) {
    return {
      hoja: hoja.getName(),
      fila: i + 2,
      fecha: v[c('Fecha')],
      mes: String(v[c('Mes')]),
      fuente: String(v[c('Fuente')]),
      comercio: String(v[c('Comercio / destinatario')]),
      valorTotal: Number(v[c('Valor total')]) || 0,
      cashback: Number(v[c('Cashback')]) || 0,
      estado: String(v[c('Estado')]),
      idDocumento: String(v[c('ID documento')]),
      medioPago: String(v[c('Medio de pago')]),
      descripcion: String(v[c('Descripción')]),
      concepto: String(v[c('Concepto')]),
      categoria: String(v[c('Categoría')]),
      nota: String(v[c('Nota')]),
    };
  });
}

function hojaDe_(gasto) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(gasto.hoja);
}

/**
 * Agrupa las filas de facturas ya guardadas en un total por documento,
 * con el concepto que más pesa en cada una.
 */
function facturasRegistradas_(existentes) {
  const porDocumento = {};
  existentes.forEach(function (g) {
    if (g.fuente !== 'Factura' || g.estado === 'Descartado') return;
    const d = porDocumento[g.idDocumento] || (porDocumento[g.idDocumento] =
      { id: g.idDocumento, total: 0, fecha: g.fecha, comercio: g.comercio, porConcepto: {} });
    d.total += g.valorTotal;
    d.porConcepto[g.concepto] = (d.porConcepto[g.concepto] || 0) + g.valorTotal;
  });
  return Object.keys(porDocumento).map(function (k) {
    const d = porDocumento[k];
    d.conceptoPrincipal = Object.keys(d.porConcepto).sort(function (a, b) {
      return d.porConcepto[b] - d.porConcepto[a];
    })[0];
    return d;
  });
}

/**
 * Una compra diferida ya registrada con su factura completa pasa a contarse por cuotas:
 * las filas de esa factura se marcan Descartado (con nota) para no sumarla dos veces.
 */
function reemplazarFacturasDiferidas_(existentes, filas) {
  const ids = [];
  filas.forEach(function (f) { if (f.reemplaza && ids.indexOf(f.reemplaza) < 0) ids.push(f.reemplaza); });
  if (!ids.length) return 0;
  const columnaEstado = COLUMNAS_GASTOS.indexOf('Estado') + 1;
  const columnaNota = COLUMNAS_GASTOS.indexOf('Nota') + 1;
  existentes.forEach(function (g) {
    if (g.fuente !== 'Factura' || ids.indexOf(g.idDocumento) < 0 || g.estado === 'Descartado') return;
    hojaDe_(g).getRange(g.fila, columnaEstado).setValue('Descartado');
    hojaDe_(g).getRange(g.fila, columnaNota).setValue(
      (g.nota ? g.nota + ' · ' : '') + 'Compra diferida: se cuenta por cuotas con el extracto de la tarjeta');
  });
  return ids.length;
}

// ───────────────────────── Utilidades ─────────────────────────

function completarFila_(f, catalogo) {
  const concepto = buscarConcepto_(catalogo, f.concepto);
  const cantidad = Number(f.cantidad) || 1;
  const valorTotal = Math.round(Number(f.valorTotal) || 0);
  // La nota solo aplica a "Otros"; un gasto en "Otros" sin nota queda por clasificar.
  const nota = concepto.nombre === 'Otros' ? String(f.nota || '').trim() : '';
  return {
    fecha: String(f.fecha || ''),
    comercio: String(f.comercio || ''),
    descripcion: String(f.descripcion || ''),
    cantidad: cantidad,
    valorTotal: valorTotal,
    valorUnitario: Math.round(valorTotal / cantidad),
    concepto: concepto.nombre,
    categoria: concepto.categoria,
    cashback: 0,
    estado: concepto.nombre === 'Otros' && !nota ? 'Por clasificar' : 'OK',
    nota: nota,
  };
}

function buscarConcepto_(catalogo, nombre) {
  const buscado = normalizar_(nombre);
  const encontrado = catalogo.conceptos.filter(function (c) { return normalizar_(c.nombre) === buscado; })[0];
  if (encontrado) return encontrado;
  return catalogo.conceptos.filter(function (c) { return c.nombre === 'Otros'; })[0] ||
    { nombre: 'Otros', categoria: 'Sin clasificar' };
}

function buscarRegla_(reglas, texto) {
  const normal = normalizar_(texto);
  return reglas.filter(function (r) {
    const patron = r.texto.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp('(^|[^A-Z0-9])' + patron + '([^A-Z0-9]|$)').test(normal);
  })[0] || null;
}

/**
 * true si el texto del movimiento muestra uno de tus destinos propios (ajuste "Destinos propios"):
 * una llave Bre-B como "@usuario", o un celular o número de cuenta. Un número enmascarado ("*9168",
 * "****1949168") cuenta si coincide con los últimos 4 dígitos. Sin destino propio a la vista, es gasto.
 * Mientras el ajuste esté vacío no se cambia nada: se respeta lo que diga la IA.
 */
function destinoEsPropio_(texto, catalogo) {
  const propios = String(ajuste_(catalogo, 'Destinos propios (separados por coma)', ''))
    .split(',').map(function (d) { return d.trim(); }).filter(String);
  if (!propios.length) return true;
  const visto = String(texto || '').toLowerCase();
  // Números enmascarados ("*9168", "****1949168", "xxxx9168") y números cortos sin máscara ("Cta 9168").
  const enmascarados = (visto.match(/[*x•·]+[\s-]*\d{4,}/g) || []).map(function (t) { return t.replace(/\D/g, ''); });
  const sueltos = (visto.match(/\d+/g) || []);
  return propios.some(function (propio) {
    if (propio.indexOf('@') >= 0) {
      const llave = propio.toLowerCase().replace(/^@/, '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      return new RegExp('(^|[^a-z0-9._])@' + llave + '(?![a-z0-9_@])').test(visto);
    }
    const digitos = propio.replace(/\D/g, '');
    if (digitos.length < 4) return false;
    // Completo, aunque venga con espacios o guiones ("314 482 4543") o con el indicativo +57 delante.
    if (new RegExp('(^|\\D)(57[\\s-]?)?' + digitos.split('').join('[\\s-]?') + '(?!\\d)').test(visto)) return true;
    const ultimos4 = digitos.slice(-4);
    // Enmascarado, o un número corto de 4 a 6 dígitos ("Cta 9168"): basta con los últimos 4 dígitos.
    // Los números largos que no son el tuyo (referencias, aprobaciones) no cuentan.
    return enmascarados.some(function (n) { return n.slice(-4) === ultimos4; }) ||
      sueltos.some(function (n) { return n.length >= 4 && n.length <= 6 && n.slice(-4) === ultimos4; });
  });
}

/**
 * Tus tarjetas, del ajuste "Tarjetas (últimos 4 dígitos = medio de pago)": "1234=RappiPay, 5678=Dale".
 * Busca en el texto un número de tarjeta (enmascarado o no) cuyos últimos 4 dígitos sean los de una tarjeta tuya.
 * @return {{medio: string, digitos: string}|null}
 */
function medioPorTarjeta_(texto, catalogo) {
  const tarjetas = {};
  String(ajuste_(catalogo, 'Tarjetas (últimos 4 dígitos = medio de pago)', '')).split(/[,;\n]/).forEach(function (par) {
    const m = par.match(/(\d{4})\s*[=:→-]+\s*(.+)/);
    if (m && m[2].trim()) tarjetas[m[1]] = medioPagoParaHoja_(m[2]);
  });
  const numeros = String(texto || '').match(/\d{4,}/g) || [];
  for (let i = 0; i < numeros.length; i++) {
    const ultimos = numeros[i].slice(-4);
    if (tarjetas[ultimos]) return { medio: tarjetas[ultimos], digitos: ultimos };
  }
  return null;
}

/** El nombre con que la app muestra cada medio de pago. */
function etiquetaMedio_(medio) {
  return { Dale: 'Dale!', RappiPay: 'RappiPay (tarjeta de crédito)', RappiCuenta: 'RappiCuenta (tarjeta débito)' }[medio] || medio;
}

function fuenteExtracto_(entidad) {
  const banco = normalizar_(entidad);
  if (banco.indexOf('NEQUI') >= 0) return 'Extracto Nequi';
  if (banco.indexOf('RAPPI') >= 0) return 'Extracto RappiPay';
  return 'Extracto Bancolombia';
}

function ajuste_(catalogo, nombre, porDefecto) {
  const valor = catalogo.ajustes[nombre];
  return valor === undefined || valor === '' ? porDefecto : valor;
}

function carpetaDocumentos_() {
  const carpetas = DriveApp.getFoldersByName(CARPETA_DOCUMENTOS);
  return carpetas.hasNext() ? carpetas.next() : DriveApp.createFolder(CARPETA_DOCUMENTOS);
}

function normalizar_(texto) {
  return String(texto || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().trim();
}

/** "2026-11-15" → fecha local (sin desfase de zona horaria). */
function aFecha_(texto) {
  const p = String(texto).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

function dias_(a, b) {
  if (!(a instanceof Date) || !(b instanceof Date)) return Infinity;
  return Math.round(Math.abs(a.getTime() - b.getTime()) / UN_DIA_MS);
}

function suma_(lista, campo) {
  return lista.reduce(function (s, x) { return s + (Number(x[campo]) || 0); }, 0);
}

function zona_() {
  return Session.getScriptTimeZone();
}

function formatoFecha_(fecha) {
  return fecha instanceof Date ? Utilities.formatDate(fecha, zona_(), 'dd/MM/yyyy') : '';
}

function pesos_(n) {
  return (n < 0 ? '-$' : '$') + Math.abs(Math.round(n)).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}
