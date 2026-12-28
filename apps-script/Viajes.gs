/**
 * ESCÁNER DE GASTOS — Modo viaje
 *
 * La pestaña "Viajes" guarda cada viaje: nombre, desde, hasta (vacía mientras está activo) y los gastos
 * que quitaste a mano. Un viaje cuenta todo gasto con FECHA DE COMPRA entre desde y hasta, aunque se
 * registre después (p. ej. el extracto de RappiPay del mes siguiente). Los gastos siguen contando en su
 * concepto y categoría de siempre: el viaje es solo una forma de verlos juntos.
 * Los pagos fijos de la casa (tabla "Pago fijo" de Conceptos) no cuentan en el viaje.
 */

const HOJA_VIAJES = 'Viajes';
const COLUMNAS_VIAJES = ['Viaje', 'Desde', 'Hasta', 'Gastos quitados (no los borres)'];

/** El viaje activo y la lista de viajes terminados, del más reciente al más antiguo. */
function estadoViajes() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const viajes = leerViajes_(libro);
  const activo = viajes.filter(function (v) { return !v.hasta; }).pop();
  const contexto = contextoViajes_(libro);
  return {
    activo: activo ? resumenDeViaje_(activo, contexto) : null,
    viajes: viajes.slice().reverse().map(function (v) {
      const r = resumenDeViaje_(v, contexto);
      return { fila: v.fila, nombre: v.nombre, desde: r.desde, hasta: r.hasta, activo: r.activo, total: r.total };
    }),
  };
}

/** @param {{nombre: string, desde: string}} datos desde en formato yyyy-MM-dd. */
function iniciarViaje(datos) {
  return conBloqueoViajes_(function (libro) {
    const nombre = String((datos && datos.nombre) || '').trim().replace(/\s+/g, ' ');
    const desde = String((datos && datos.desde) || '');
    if (!nombre) throw new Error('Escribe el nombre del viaje (p. ej. Cali).');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(desde)) throw new Error('Elige la fecha en que empezó el viaje.');
    if (aFecha_(desde) > hoyDia_()) throw new Error('El viaje no puede empezar después de hoy.');
    const activo = leerViajes_(libro).filter(function (v) { return !v.hasta; })[0];
    if (activo) throw new Error('Ya está activo el viaje "' + activo.nombre + '": termínalo antes de empezar otro.');
    const hoja = hojaViajes_(libro, true);
    hoja.getRange(hoja.getLastRow() + 1, 1, 1, 4).setValues([[nombre, aFecha_(desde), '', '']]);
    return 'Modo viaje activo: "' + nombre + '". Cuento todo lo que compres desde el ' +
      Utilities.formatDate(aFecha_(desde), zona_(), 'dd/MM/yyyy') + '.';
  });
}

/** @param {{hasta: string}} datos fecha del último día del viaje (yyyy-MM-dd). */
function terminarViaje(datos) {
  return conBloqueoViajes_(function (libro) {
    const activo = leerViajes_(libro).filter(function (v) { return !v.hasta; }).pop();
    if (!activo) throw new Error('No hay un viaje activo.');
    const hasta = String((datos && datos.hasta) || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(hasta)) throw new Error('Elige el último día del viaje.');
    if (aFecha_(hasta) < activo.desde) throw new Error('El viaje no puede terminar antes de empezar.');
    hojaViajes_(libro, false).getRange(activo.fila, 3).setValue(aFecha_(hasta));
    return activo.fila;
  });
}

/** Repaso completo de un viaje (por su fila en la pestaña Viajes). */
function resumenViaje(fila) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const viaje = leerViajes_(libro).filter(function (v) { return v.fila === Number(fila); })[0];
  if (!viaje) throw new Error('No encontré ese viaje: actualiza e intenta de nuevo.');
  return resumenDeViaje_(viaje, contextoViajes_(libro));
}

/**
 * Quita un gasto del viaje o lo vuelve a incluir. Devuelve el repaso actualizado.
 * @param {{fila: number, id: string, quitar: boolean}} datos
 */
function cambiarGastoDeViaje(datos) {
  conBloqueoViajes_(function (libro) {
    const viaje = leerViajes_(libro).filter(function (v) { return v.fila === Number(datos.fila); })[0];
    if (!viaje) throw new Error('No encontré ese viaje.');
    const id = String(datos.id || '');
    if (!id) throw new Error('Ese gasto no se puede quitar: actualiza e intenta de nuevo.');
    const quitados = viaje.quitados.filter(function (x) { return x !== id; });
    if (datos.quitar) quitados.push(id);
    hojaViajes_(libro, false).getRange(viaje.fila, 4).setValue(quitados.join('\n'));
  });
  return resumenViaje(datos.fila);
}

/** Lo que muestra el Resumen: el viaje activo (si hay) y cuántos viajes terminados existen. */
function viajeParaResumen_(libro, todos) {
  const viajes = leerViajes_(libro);
  const activo = viajes.filter(function (v) { return !v.hasta; }).pop();
  const resultado = { activo: null, terminados: viajes.filter(function (v) { return v.hasta; }).length };
  if (activo) {
    const r = resumenDeViaje_(activo, contextoViajes_(libro, todos));
    resultado.activo = { fila: r.fila, nombre: r.nombre, desde: r.desde, dias: r.dias, total: r.total,
      porDia: r.porDia, cuantos: r.cuantos };
  }
  return resultado;
}

// ───────────────────────── Ayudantes ─────────────────────────

function conBloqueoViajes_(trabajo) {
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(20000);
  try {
    const resultado = trabajo(SpreadsheetApp.getActiveSpreadsheet());
    SpreadsheetApp.flush();
    return resultado;
  } finally {
    bloqueo.releaseLock();
  }
}

function hoyDia_() {
  const hoy = new Date();
  return new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
}

/** La pestaña "Viajes"; con crear = true la arma si no existe. */
function hojaViajes_(libro, crear) {
  let hoja = libro.getSheetByName(HOJA_VIAJES);
  if (!hoja && crear) {
    hoja = libro.insertSheet(HOJA_VIAJES);
    hoja.getRange(1, 1, 1, COLUMNAS_VIAJES.length).setValues([COLUMNAS_VIAJES]).setFontWeight('bold');
    hoja.getRange('B:C').setNumberFormat('dd/mm/yyyy');
    hoja.setFrozenRows(1);
    hoja.setColumnWidth(1, 180);
    hoja.setColumnWidth(4, 260);
  }
  return hoja;
}

function leerViajes_(libro) {
  const hoja = hojaViajes_(libro, false);
  if (!hoja || hoja.getLastRow() < 2) return [];
  return hoja.getRange(2, 1, hoja.getLastRow() - 1, 4).getValues().map(function (f, i) {
    return {
      fila: i + 2,
      nombre: String(f[0]).trim(),
      desde: f[1] instanceof Date ? f[1] : null,
      hasta: f[2] instanceof Date ? f[2] : null,
      quitados: String(f[3] || '').split('\n').map(function (x) { return x.trim(); }).filter(String),
    };
  }).filter(function (v) { return v.nombre && v.desde; });
}

/** Lo que necesitan todos los repasos: los gastos y los conceptos de los pagos fijos. */
function contextoViajes_(libro, todos) {
  let catalogo = [];
  try {
    catalogo = leerFilasCatalogo_(libro);
  } catch (e) {
    // Sin Conceptos no hay pagos fijos que apartar.
  }
  return {
    todos: todos || gastosParaResumen_(libro),
    fijos: conceptosDePagosFijos_(libro, catalogo),
    hoy: hoyDia_(),
  };
}

/** Conceptos de la tabla "Pago fijo (concepto)" de Conceptos, ya normalizados. */
function conceptosDePagosFijos_(libro, catalogo) {
  const hoja = libro.getSheetByName(HOJA_CONCEPTOS);
  if (!hoja || hoja.getLastRow() < 2) return [];
  const datos = hoja.getRange(1, 1, Math.min(hoja.getLastRow(), 200), hoja.getLastColumn()).getValues();
  const k = datos[0].findIndex(function (t) { return normalizar_(t).indexOf('PAGO FIJO') === 0; });
  if (k < 0) return [];
  const nombres = catalogo.map(function (c) { return c.nombre; });
  return datos.slice(1).map(function (f) {
    return normalizar_(conceptoDePagoFijo_(String(f[k]).trim(), nombres) || String(f[k]).trim());
  }).filter(String);
}

function resumenDeViaje_(viaje, contexto) {
  const fin = viaje.hasta || contexto.hoy;
  const finDia = new Date(fin.getFullYear(), fin.getMonth(), fin.getDate(), 23, 59, 59);
  const enFechas = contexto.todos.filter(function (g) {
    return g.fecha >= viaje.desde && (viaje.hasta ? g.fecha <= finDia : true) &&
      g.estado !== 'Descartado' && g.estado !== 'Posible duplicado';
  }).sort(function (a, b) { return a.fecha - b.fecha || a.orden - b.orden; });

  const incluidos = [];
  const quitados = [];
  enFechas.forEach(function (g) {
    const item = itemGasto_(g);
    if (contexto.fijos.indexOf(normalizar_(g.concepto)) >= 0) {
      item.motivo = 'Pago fijo de la casa';
      quitados.push(item);
    } else if (g.id && viaje.quitados.indexOf(g.id) >= 0) {
      item.motivo = 'Lo quitaste del viaje';
      item.puedeIncluir = true;
      quitados.push(item);
    } else {
      incluidos.push(item);
    }
  });

  const total = incluidos.reduce(function (t, g) { return t + g.valor; }, 0);
  const ultimoDia = viaje.hasta || contexto.hoy;
  const dias = Math.max(1, Math.round((new Date(ultimoDia.getFullYear(), ultimoDia.getMonth(), ultimoDia.getDate()) -
    new Date(viaje.desde.getFullYear(), viaje.desde.getMonth(), viaje.desde.getDate())) / UN_DIA_MS) + 1);
  const agrupar = function (clave) {
    const grupos = {};
    incluidos.forEach(function (g) {
      const nombre = clave(g) || 'Sin especificar';
      grupos[nombre] = grupos[nombre] || { nombre: nombre, valor: 0, gastos: [] };
      grupos[nombre].valor += g.valor;
      grupos[nombre].gastos.push(g);
    });
    return Object.keys(grupos).map(function (k) { return grupos[k]; })
      .sort(function (a, b) { return b.valor - a.valor; });
  };

  return {
    fila: viaje.fila,
    nombre: viaje.nombre,
    activo: !viaje.hasta,
    desde: Utilities.formatDate(viaje.desde, zona_(), 'dd/MM/yyyy'),
    hasta: viaje.hasta ? Utilities.formatDate(viaje.hasta, zona_(), 'dd/MM/yyyy') : '',
    dias: dias,
    total: total,
    porDia: Math.round(total / dias),
    cuantos: incluidos.length,
    conceptos: agrupar(function (g) { return g.concepto; }),
    medios: agrupar(function (g) { return g.medioPago; }).map(function (m) { return { nombre: m.nombre, valor: m.valor }; }),
    quitados: quitados,
  };
}
