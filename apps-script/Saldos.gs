/**
 * ESCÁNER DE GASTOS — Saldos por cuenta
 *
 * La pestaña "Saldos" guarda cuánto había en cada cuenta la última vez que lo escribiste. La app le resta
 * los gastos registrados después con ese medio de pago, así el saldo se mantiene al día solo.
 * Lo que la app no ve (la nómina que entra, lo que pasas entre tus cuentas, el pago de la tarjeta) se
 * arregla escribiendo el saldo de nuevo.
 * RappiPay es tarjeta de crédito: no es dinero, es deuda. Sus compras la aumentan.
 */

const HOJA_SALDOS = 'Saldos';
const COLUMNAS_SALDOS = ['Cuenta', 'Saldo', 'Actualizado', 'Tipo'];
// [medio de pago (como en MEDIOS_PAGO), tipo]
const CUENTAS_SALDO = [
  ['Bancolombia', 'Dinero'], ['Nequi', 'Dinero'], ['Dale', 'Dinero'], ['RappiCuenta', 'Dinero'], ['Efectivo', 'Dinero'],
  ['RappiPay', 'Deuda'],
];

/**
 * Escribe los saldos que cambiaste. Solo las cuentas que vienen en datos; las demás siguen igual.
 * @param {Object<string, number|string>} datos p. ej. { Nequi: 250000, RappiPay: 0 }
 */
function guardarSaldos(datos) {
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(20000);
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = hojaSaldos_(libro);
    const ahora = new Date();
    const filas = hoja.getRange(2, 1, CUENTAS_SALDO.length, 1).getValues().map(function (f) { return String(f[0]).trim(); });
    Object.keys(datos || {}).forEach(function (cuenta) {
      const i = filas.indexOf(cuenta);
      if (i < 0) throw new Error('No conozco la cuenta "' + cuenta + '".');
      const texto = String(datos[cuenta]).replace(/[$\s.]/g, '').replace(',', '.');
      const valor = Math.round(Number(texto));
      if (texto === '' || !isFinite(valor)) throw new Error('El saldo de ' + etiquetaMedio_(cuenta) + ' no es un número.');
      hoja.getRange(i + 2, 2, 1, 2).setValues([[valor, ahora]]);
    });
    SpreadsheetApp.flush();
    return saldosParaResumen_(libro, gastosParaResumen_(libro));
  } finally {
    bloqueo.releaseLock();
  }
}

/** Lo que muestra el Resumen: cada cuenta con su saldo de hoy, el total y lo que se debe en RappiPay. */
function saldosParaResumen_(libro, todos) {
  const hoja = libro.getSheetByName(HOJA_SALDOS);
  const escritos = {};
  if (hoja && hoja.getLastRow() >= 2) {
    hoja.getRange(2, 1, hoja.getLastRow() - 1, 3).getValues().forEach(function (f) {
      if (f[0] !== '' && f[1] !== '' && f[2] instanceof Date) escritos[String(f[0]).trim()] = { saldo: Number(f[1]) || 0, fecha: f[2] };
    });
  }
  const hoy = new Date();
  const cuentas = CUENTAS_SALDO.map(function (c) {
    const medio = c[0];
    const escrito = escritos[medio];
    const cuenta = { cuenta: medio, etiqueta: medio === 'RappiPay' ? 'RappiPay' : etiquetaMedio_(medio).replace(/ \(.*/, ''),
      tipo: c[1], configurada: !!escrito };
    if (!escrito) return cuenta;
    const gastos = todos.filter(function (g) { return gastoDespuesDelSaldo_(g, medio, escrito.fecha); });
    const gastado = gastos.reduce(function (t, g) { return t + g.valor; }, 0);
    cuenta.escrito = escrito.saldo;
    cuenta.gastado = gastado;
    cuenta.gastos = gastos.length;
    cuenta.actual = c[1] === 'Deuda' ? escrito.saldo + gastado : escrito.saldo - gastado;
    cuenta.actualizado = Utilities.formatDate(escrito.fecha, zona_(), 'dd/MM/yyyy');
    cuenta.dias = Math.max(0, Math.floor((hoy - escrito.fecha) / UN_DIA_MS));
    return cuenta;
  });
  const dinero = cuentas.filter(function (c) { return c.tipo === 'Dinero' && c.configurada; });
  const deuda = cuentas.filter(function (c) { return c.tipo === 'Deuda' && c.configurada; })[0];
  return {
    configurado: cuentas.some(function (c) { return c.configurada; }),
    cuentas: cuentas,
    total: dinero.reduce(function (t, c) { return t + c.actual; }, 0),
    deuda: deuda ? deuda.actual : null,
    tarjeta: tarjetaSegura_(libro, todos),
  };
}

/**
 * Un gasto cuenta contra el saldo si se pagó con ese medio, lo registraste después de escribir el saldo y la
 * compra no es de antes de ese día (una compra vieja que llega en un extracto ya estaba en el saldo).
 */
function gastoDespuesDelSaldo_(g, medio, fechaSaldo) {
  if (g.estado === 'Descartado' || g.estado === 'Posible duplicado') return false;
  if (medioPagoParaHoja_(g.medioPago) !== medio) return false;
  const diaSaldo = new Date(fechaSaldo.getFullYear(), fechaSaldo.getMonth(), fechaSaldo.getDate());
  if (g.fecha < diaSaldo) return false;
  return g.registrado ? g.registrado > fechaSaldo : g.fecha >= new Date(diaSaldo.getTime() + UN_DIA_MS);
}

/** La pestaña "Saldos"; la arma con tus cuentas si no existe. */
function hojaSaldos_(libro) {
  let hoja = libro.getSheetByName(HOJA_SALDOS);
  if (!hoja) {
    hoja = libro.insertSheet(HOJA_SALDOS);
    hoja.getRange(1, 1, 1, COLUMNAS_SALDOS.length).setValues([COLUMNAS_SALDOS]).setFontWeight('bold');
    hoja.getRange(2, 1, CUENTAS_SALDO.length, 4).setValues(CUENTAS_SALDO.map(function (c) { return [c[0], '', '', c[1]]; }));
    hoja.getRange('B:B').setNumberFormat('"$"#,##0');
    hoja.getRange('C:C').setNumberFormat('dd/mm/yyyy hh:mm');
    hoja.setFrozenRows(1);
    hoja.getRange('F1').setValue('La app resta de cada saldo los gastos que registres después con ese medio de pago. ' +
      'RappiPay es deuda: sus compras la suben. Cuando entre la nómina o muevas plata entre cuentas, actualiza el saldo en la app.');
  }
  return hoja;
}

/** Los extractos de la RappiCard; si algo falla, los saldos se muestran sin ellos. */
function tarjetaSegura_(libro, todos) {
  try {
    return tarjetaParaResumen_(libro, todos);
  } catch (e) {
    return null;
  }
}

/** El Resumen sigue aunque los saldos fallen. */
function saldosSeguros_(libro, todos) {
  try {
    return saldosParaResumen_(libro, todos);
  } catch (e) {
    return null;
  }
}
