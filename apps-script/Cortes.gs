/**
 * ESCÁNER DE GASTOS — Cortes de la RappiCard
 *
 * Cada extracto de la RappiCard junta las compras de un ciclo (desde el día siguiente al corte anterior hasta
 * el corte) y se paga en su fecha de pago. La pestaña "Cortes RappiCard" guarda esos ciclos y tu hoja cuenta
 * cada compra con RappiPay en el periodo de nómina de la fecha de pago de su extracto.
 * Lo que queda por fuera de la tabla sigue la regla de antes (del 21 en adelante, al periodo siguiente).
 */

const HOJA_CORTES = 'Cortes RappiCard';
const COLUMNAS_CORTES = ['Desde', 'Corte', 'Fecha de pago', 'Pago estimado', 'Valor a pagar (opcional)',
  'Pagado el', 'Pagado desde', 'Valor pagado'];
const DIAS_CORTE_A_PAGO = 15; // si no sabes la fecha de pago y no hay un extracto anterior para calcularla

// La columna R de "Gastos (todos)": la fecha de pago del extracto de cada compra con RappiPay.
const FORMULA_FECHA_PRESUPUESTO = '=ARRAYFORMULA(IF(A2:A="","",IF(LOWER(TRIM(K2:K))="rappipay",' +
  'IFERROR(IF((INT(A2:A)>=MIN(\'' + HOJA_CORTES + '\'!A2:A))*(INT(A2:A)<=MAX(\'' + HOJA_CORTES + '\'!B2:B)),' +
  'VLOOKUP(INT(A2:A),\'' + HOJA_CORTES + '\'!A2:C,3,TRUE),1/0),' +
  'IFERROR(DATE(YEAR(A2:A),MONTH(A2:A)+(DAY(A2:A)>=21),20),A2:A)),A2:A)))';

/**
 * Cambia un corte o agrega el siguiente.
 * @param {{fila: number|undefined, corte: string, pago: string, valor: string|number}} datos fechas yyyy-MM-dd;
 *   pago vacío = se estima; valor vacío = la suma de tus compras registradas.
 */
function guardarCorte(datos) {
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(20000);
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = hojaCortes_(libro);
    const cortes = leerCortes_(libro);
    const corte = fechaDeTexto_(datos.corte, 'la fecha de corte');
    const pagoTexto = String(datos.pago || '');
    let pago = pagoTexto ? fechaDeTexto_(pagoTexto, 'la fecha de pago') : null;
    const valorTexto = String(datos.valor === undefined || datos.valor === null ? '' : datos.valor).replace(/[$\s.]/g, '');
    const valor = valorTexto === '' ? '' : Math.round(Number(valorTexto));
    if (valor !== '' && !(valor >= 0)) throw new Error('El valor a pagar no es un número.');

    const i = datos.fila ? cortes.findIndex(function (c) { return c.fila === Number(datos.fila); }) : -1;
    if (datos.fila && i < 0) throw new Error('No encontré ese corte: actualiza e intenta de nuevo.');
    const anterior = i >= 0 ? cortes[i - 1] : cortes[cortes.length - 1];
    const siguiente = i >= 0 ? cortes[i + 1] : null;
    const desde = i >= 0 ? cortes[i].desde : (anterior ? masDias_(anterior.corte, 1) : masMeses_(corte, -1, 1));
    if (corte < desde) throw new Error('El corte no puede ser antes del ' + textoFecha_(desde) + ' (el día siguiente al corte anterior).');
    if (siguiente && corte >= siguiente.corte) throw new Error('El corte tiene que ser antes del siguiente (' + textoFecha_(siguiente.corte) + ').');
    if (pago && pago <= corte) throw new Error('La fecha de pago tiene que ser después del corte.');
    const estimado = !pago;
    if (!pago) pago = masDias_(corte, diasCorteAPago_(cortes));

    const fila = [desde, corte, pago, estimado ? 'Sí' : 'No', valor];
    if (i >= 0) hoja.getRange(cortes[i].fila, 1, 1, 5).setValues([fila]);
    else hoja.getRange(hoja.getLastRow() + 1, 1, 1, 5).setValues([fila]);
    // El ciclo siguiente empieza el día después de este corte.
    if (siguiente) hoja.getRange(siguiente.fila, 1).setValue(masDias_(corte, 1));
    SpreadsheetApp.flush();
    return saldosParaResumen_(libro, gastosParaResumen_(libro));
  } finally {
    bloqueo.releaseLock();
  }
}

/**
 * Marca un extracto como pagado y, si esa cuenta tiene saldo, se lo descuenta.
 * @param {{fila: number, cuenta: string, valor: string|number}} datos
 */
function pagarTarjeta(datos) {
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(20000);
  let aviso = '';
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const ciclo = leerCortes_(libro).filter(function (c) { return c.fila === Number(datos.fila); })[0];
    if (!ciclo) throw new Error('No encontré ese extracto: actualiza e intenta de nuevo.');
    const cuenta = String(datos.cuenta || '');
    const dinero = CUENTAS_SALDO.filter(function (c) { return c[1] === 'Dinero'; }).map(function (c) { return c[0]; });
    if (dinero.indexOf(cuenta) < 0) throw new Error('Elige de qué cuenta salió el pago.');
    const valor = Math.round(Number(String(datos.valor || '').replace(/[$\s.]/g, '')));
    if (!(valor > 0)) throw new Error('Escribe cuánto pagaste.');
    const ahora = new Date();
    hojaCortes_(libro).getRange(ciclo.fila, 6, 1, 3).setValues([[ahora, cuenta, valor]]);

    const estado = saldosParaResumen_(libro, gastosParaResumen_(libro));
    const saldo = estado.cuentas.filter(function (c) { return c.cuenta === cuenta; })[0];
    if (saldo && saldo.configurada) {
      const hoja = hojaSaldos_(libro);
      const filas = hoja.getRange(2, 1, CUENTAS_SALDO.length, 1).getValues().map(function (f) { return String(f[0]).trim(); });
      hoja.getRange(filas.indexOf(cuenta) + 2, 2, 1, 2).setValues([[saldo.actual - valor, ahora]]);
    } else {
      aviso = 'Marqué el extracto como pagado. ' + etiquetaMedio_(cuenta) + ' no tiene saldo escrito, así que no le resté nada.';
    }
    SpreadsheetApp.flush();
  } finally {
    bloqueo.releaseLock();
  }
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const r = saldosParaResumen_(libro, gastosParaResumen_(libro));
  r.aviso = aviso;
  return r;
}

/**
 * Lo que muestra el Resumen de la RappiCard: los extractos sin pagar (el que ya cerró y el que va corriendo),
 * el último pagado y el total que debes. null si todavía no hay cortes.
 */
function tarjetaParaResumen_(libro, todos, hoy) {
  const cortes = leerCortes_(libro);
  if (!cortes.length) return null;
  const dia = dia_(hoy || new Date());
  const compras = todos.filter(function (g) {
    return g.estado !== 'Descartado' && g.estado !== 'Posible duplicado' && medioPagoParaHoja_(g.medioPago) === 'RappiPay';
  });
  const ciclos = cortes.map(function (c) {
    const suyas = compras.filter(function (g) { const f = dia_(g.fecha); return f >= c.desde && f <= c.corte; });
    const suma = suyas.reduce(function (t, g) { return t + g.valor; }, 0);
    const valor = c.valorManual !== '' ? c.valorManual : suma;
    return {
      fila: c.fila, desde: textoFecha_(c.desde), corte: textoFecha_(c.corte), pago: textoFecha_(c.pago),
      desdeISO: isoFecha_(c.desde), corteISO: isoFecha_(c.corte), pagoISO: isoFecha_(c.pago),
      estimado: c.estimado, valor: valor, suma: suma, compras: suyas.length, manual: c.valorManual !== '',
      estado: c.pagadoEl ? 'pagado' : (c.corte < dia ? 'por pagar' : (c.desde <= dia ? 'abierto' : 'futuro')),
      pagadoEl: c.pagadoEl ? textoFecha_(c.pagadoEl) : '', pagadoDesde: c.pagadoDesde, valorPagado: c.valorPagado,
      diasParaPagar: Math.round((c.pago - dia) / UN_DIA_MS),
    };
  });
  const ultimo = cortes[cortes.length - 1];
  const despues = compras.filter(function (g) { return dia_(g.fecha) > ultimo.corte; });
  const sinCorte = { valor: despues.reduce(function (t, g) { return t + g.valor; }, 0), compras: despues.length };
  const pendientes = ciclos.filter(function (c) { return c.estado === 'por pagar' || c.estado === 'abierto'; });
  const pagados = ciclos.filter(function (c) { return c.estado === 'pagado'; });
  return {
    pendientes: pendientes,
    ultimoPagado: pagados.length ? pagados[pagados.length - 1] : null,
    porPagar: pendientes.reduce(function (t, c) { return t + c.valor; }, 0) + sinCorte.valor,
    sinCorte: sinCorte,
    // Ya pasó el último corte: toca agregar el siguiente (se propone un mes después, el mismo día).
    necesitaCorte: ultimo.corte < dia,
    propuesta: ultimo.corte < dia ? isoFecha_(masMeses_(ultimo.corte, 1, 0)) : '',
  };
}

/** La fecha con que tu hoja cuenta una compra con RappiPay, según la tabla de cortes. '' si la compra no cae en ella. */
function fechaDePagoRappi_(fechaCompra) {
  let cortes = [];
  try {
    cortes = leerCortes_(SpreadsheetApp.getActiveSpreadsheet());
  } catch (e) {
    return '';
  }
  const f = dia_(fechaCompra);
  const ciclo = cortes.filter(function (c) { return f >= c.desde && f <= c.corte; })[0];
  return ciclo ? isoFecha_(ciclo.pago) : '';
}

// ───────────────────────── Ayudantes ─────────────────────────

function leerCortes_(libro) {
  const hoja = libro.getSheetByName(HOJA_CORTES);
  if (!hoja || hoja.getLastRow() < 2) return [];
  return hoja.getRange(2, 1, hoja.getLastRow() - 1, 8).getValues().map(function (f, i) {
    return {
      fila: i + 2, desde: f[0] instanceof Date ? dia_(f[0]) : null, corte: f[1] instanceof Date ? dia_(f[1]) : null,
      pago: f[2] instanceof Date ? dia_(f[2]) : null, estimado: normalizar_(f[3]) === 'SI',
      valorManual: f[4] === '' || f[4] === null ? '' : Number(f[4]) || 0,
      pagadoEl: f[5] instanceof Date ? f[5] : null, pagadoDesde: String(f[6] || ''), valorPagado: Number(f[7]) || 0,
    };
  }).filter(function (c) { return c.desde && c.corte && c.pago; })
    .sort(function (a, b) { return a.corte - b.corte; });
}

/**
 * La pestaña "Cortes RappiCard". La primera vez se crea y la columna R de "Gastos (todos)" pasa a usarla
 * (con la regla del 21 para lo que quede por fuera de la tabla).
 */
function hojaCortes_(libro) {
  let hoja = libro.getSheetByName(HOJA_CORTES);
  if (hoja) return hoja;
  hoja = libro.insertSheet(HOJA_CORTES);
  hoja.getRange(1, 1, 1, COLUMNAS_CORTES.length).setValues([COLUMNAS_CORTES]).setFontWeight('bold');
  hoja.getRange('A:C').setNumberFormat('dd/mm/yyyy');
  hoja.getRange('F:F').setNumberFormat('dd/mm/yyyy hh:mm');
  hoja.getRange('E:E').setNumberFormat('"$"#,##0');
  hoja.getRange('H:H').setNumberFormat('"$"#,##0');
  hoja.setFrozenRows(1);
  hoja.getRange('J1').setValue('Cada fila es un extracto: compras de "Desde" a "Corte", que pagas en "Fecha de pago". ' +
    'Tu hoja cuenta esas compras en el periodo de nómina de la fecha de pago. Cámbialas desde la app.');
  const todos = libro.getSheetByName(HOJA_GASTOS_TODOS);
  if (todos) todos.getRange('R2').setFormula(FORMULA_FECHA_PRESUPUESTO);
  return hoja;
}

/** Días entre corte y pago del último extracto con fecha de pago real. */
function diasCorteAPago_(cortes) {
  const reales = cortes.filter(function (c) { return !c.estimado; });
  const c = reales[reales.length - 1];
  return c ? Math.round((c.pago - c.corte) / UN_DIA_MS) : DIAS_CORTE_A_PAGO;
}

function fechaDeTexto_(texto, nombre) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(texto || ''))) throw new Error('Elige ' + nombre + '.');
  return dia_(aFecha_(String(texto)));
}

function dia_(f) { return new Date(f.getFullYear(), f.getMonth(), f.getDate()); }
function masDias_(f, n) { return new Date(f.getFullYear(), f.getMonth(), f.getDate() + n); }
/** El mismo día n meses después (o antes), más "dias". Si el mes es más corto, el último día del mes. */
function masMeses_(f, n, dias) {
  const ultimo = new Date(f.getFullYear(), f.getMonth() + n + 1, 0).getDate();
  return new Date(f.getFullYear(), f.getMonth() + n, Math.min(f.getDate(), ultimo) + dias);
}
function textoFecha_(f) { return Utilities.formatDate(f, zona_(), 'dd/MM/yyyy'); }
function isoFecha_(f) { return Utilities.formatDate(f, zona_(), 'yyyy-MM-dd'); }
