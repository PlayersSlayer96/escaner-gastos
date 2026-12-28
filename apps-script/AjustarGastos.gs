/**
 * ESCÁNER DE GASTOS — Ajustar un gasto ya guardado (desde el Resumen de la app)
 *
 * Cambia el concepto (también a uno nuevo creado en la app), la nota, la fecha o el valor de
 * un gasto, o lo marca como Descartado. Si quieres, aplica el concepto a los demás gastos del
 * mismo comercio que estaban en el concepto anterior y lo recuerda como regla para que los
 * próximos extractos se clasifiquen solos.
 *
 * El Resumen lee "Gastos (todos)", que la hoja arma con Gastos + Gastos archivados. Cada gasto
 * lleva un id hecho con sus datos (fecha, documento, comercio, descripción y valor); aquí se
 * busca la fila con ese id en la pestaña donde vive y se cambia ahí.
 */

/** Id de un gasto: el mismo se arma en el Resumen y aquí, para encontrar su fila. */
function idGasto_(fecha, idDocumento, comercio, descripcion, valorTotal) {
  const dia = fecha instanceof Date ? Utilities.formatDate(fecha, zona_(), 'yyyy-MM-dd') : String(fecha || '');
  return [
    dia, String(idDocumento || '').trim(), normalizar_(comercio), normalizar_(descripcion),
    Math.round(Number(valorTotal) || 0),
  ].join('|');
}

/** Datos de un gasto para el formulario de ajuste, con la lista de conceptos. */
function detalleGasto(id) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const gastos = leerGastos_(libro);
  const g = buscarGastoPorId_(gastos, id);
  const catalogo = leerFilasCatalogo_(libro);
  return {
    gasto: {
      id: String(id),
      fecha: Utilities.formatDate(g.fecha, zona_(), 'yyyy-MM-dd'),
      comercio: g.comercio,
      descripcion: g.descripcion,
      valor: g.valorTotal,
      cashback: g.cashback,
      concepto: g.concepto.trim(),
      nota: g.nota,
      estado: g.estado,
      fuente: g.fuente,
      medioPago: g.medioPago,
    },
    conceptos: catalogo.map(function (c) { return c.nombre; }),
    categorias: categoriasDisponibles_(catalogo),
    mismoComercio: mismosDelComercio_(gastos, g).length,
  };
}

/**
 * Guarda el ajuste y devuelve el resumen del periodo ya actualizado.
 * @param {{id: string, periodo: string, descartar: boolean, concepto: string, nota: string,
 *          fecha: string, valor: number, medioPago: string, aplicarATodos: boolean}} datos
 */
function ajustarGasto(datos) {
  datos = datos || {};
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(20000);
  let mensaje;
  try {
    mensaje = datos.descartar ? descartarGasto_(datos) : cambiarGasto_(datos);
    SpreadsheetApp.flush(); // "Gastos (todos)" y el presupuesto recalculan antes de leer el resumen
  } finally {
    bloqueo.releaseLock();
  }
  return { mensaje: mensaje, resumen: resumenPresupuesto(datos.periodo || '') };
}

// ───────────────────────── Ayudantes ─────────────────────────

function columnaGasto_(nombre) {
  return COLUMNAS_GASTOS.indexOf(nombre) + 1;
}

/** Si hay dos filas idénticas, se prefiere una que no esté descartada. */
function buscarGastoPorId_(gastos, id) {
  const candidatos = gastos.filter(function (g) {
    return g.fecha instanceof Date && idGasto_(g.fecha, g.idDocumento, g.comercio, g.descripcion, g.valorTotal) === String(id);
  });
  if (!candidatos.length) {
    throw new Error('No encontré ese gasto: puede que haya cambiado. Actualiza el resumen (↻) e intenta de nuevo.');
  }
  return candidatos.filter(function (g) { return g.estado !== 'Descartado'; })[0] || candidatos[0];
}

/** Los demás gastos del mismo comercio que están en el mismo concepto (sin los descartados). */
function mismosDelComercio_(gastos, g) {
  const comercio = normalizar_(g.comercio);
  if (!comercio) return [];
  return gastos.filter(function (x) {
    return !(x.hoja === g.hoja && x.fila === g.fila) && normalizar_(x.comercio) === comercio &&
      x.concepto.trim() === g.concepto.trim() && x.estado !== 'Descartado';
  });
}

/** Igual que al guardar: "Otros" sin nota queda por clasificar. Un posible duplicado sigue marcado. */
function estadoTrasAjuste_(estado, esOtros, nota) {
  if (estado === 'Posible duplicado' || estado === 'Descartado') return estado;
  return esOtros && !nota ? 'Por clasificar' : 'OK';
}

function descartarGasto_(datos) {
  const g = buscarGastoPorId_(leerGastos_(SpreadsheetApp.getActiveSpreadsheet()), datos.id);
  hojaDe_(g).getRange(g.fila, columnaGasto_('Estado')).setValue('Descartado');
  return 'Descarté "' + (g.comercio || g.descripcion) + '" de ' + pesos_(g.valorTotal - g.cashback) +
    '. Ya no cuenta en el presupuesto; en la hoja queda como Descartado.';
}

function cambiarGasto_(datos) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const gastos = leerGastos_(libro);
  const g = buscarGastoPorId_(gastos, datos.id);
  const catalogo = leerFilasCatalogo_(libro);
  const concepto = catalogo.filter(function (c) { return c.nombre === String(datos.concepto || '').trim(); })[0];
  if (!concepto) throw new Error('Elige un concepto de la lista.');
  const fecha = String(datos.fecha || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Escribe la fecha del gasto.');
  const valor = Math.round(Number(datos.valor) || 0);
  if (valor <= 0) throw new Error('Escribe el valor del gasto.');
  if (valor < g.cashback) throw new Error('El valor no puede ser menor que su cashback (' + pesos_(g.cashback) + ').');

  const esOtros = concepto.nombre === CONCEPTO_OTROS;
  const nota = esOtros ? String(datos.nota || '').trim() : '';
  const anterior = g.concepto.trim();
  const otros = datos.aplicarATodos && !esOtros && concepto.nombre !== anterior ? mismosDelComercio_(gastos, g) : [];

  // Se escriben solo las columnas que cambian: Fecha y Mes; Valor unitario, total, cashback y neto;
  // Categoría, Concepto y Estado; Nota.
  const hoja = hojaDe_(g);
  const cantidad = Number(hoja.getRange(g.fila, columnaGasto_('Cantidad')).getValue()) || 1;
  hoja.getRange(g.fila, columnaGasto_('Fecha'), 1, 2).setValues([[aFecha_(fecha), fecha.slice(0, 7)]]);
  hoja.getRange(g.fila, columnaGasto_('Valor unitario'), 1, 4)
    .setValues([[Math.round(valor / cantidad), valor, g.cashback, valor - g.cashback]]);
  hoja.getRange(g.fila, columnaGasto_('Categoría'), 1, 3)
    .setValues([[concepto.categoria, concepto.nombre, estadoTrasAjuste_(g.estado, esOtros, nota)]]);
  hoja.getRange(g.fila, columnaGasto_('Nota')).setValue(nota);
  // Medio de pago: solo si la app lo manda y cambió (con RappiPay cambia el periodo en que cuenta).
  const medio = datos.medioPago === undefined ? null : medioPagoParaHoja_(datos.medioPago);
  const cambioMedio = medio !== null && medio !== String(g.medioPago || '').trim();
  if (cambioMedio) hoja.getRange(g.fila, columnaGasto_('Medio de pago')).setValue(medio);

  otros.forEach(function (x) {
    hojaDe_(x).getRange(x.fila, columnaGasto_('Categoría'), 1, 3)
      .setValues([[concepto.categoria, concepto.nombre, estadoTrasAjuste_(x.estado, false, '')]]);
  });
  const recordada = datos.aplicarATodos && !esOtros && concepto.nombre !== anterior && recordarRegla_(libro, g.comercio, concepto.nombre);

  let texto = 'Listo: "' + (g.comercio || g.descripcion) + '" quedó en ' + concepto.nombre + '.';
  if (otros.length) texto += ' También pasé ' + otros.length + ' gasto(s) más de ese comercio que estaban en ' + anterior + '.';
  if (recordada) texto += ' Los próximos extractos con "' + g.comercio + '" se clasificarán solos.';
  if (cambioMedio && esRappiPay_(medio)) {
    texto += ' Pagado con RappiPay: cuenta en el periodo ' + periodoDeFecha_(fechaPresupuestoRappi_(fecha)) + '.';
  }
  return texto;
}

/** Crea o actualiza la regla del comercio en Conceptos (columnas E a H). */
function recordarRegla_(libro, comercio, concepto) {
  const texto = normalizar_(comercio);
  if (!texto) return false;
  const hoja = libro.getSheetByName(HOJA_CONCEPTOS);
  const reglas = hoja.getRange('E2:E1000').getValues().map(function (f) { return String(f[0]).trim(); });
  let i = reglas.findIndex(function (r) { return r && normalizar_(r) === texto; });
  if (i < 0) i = reglas.indexOf('');
  if (i < 0) return false;
  const hoy = Utilities.formatDate(new Date(), zona_(), 'dd/MM/yyyy');
  hoja.getRange(i + 2, 5, 1, 4).setValues([[texto, 'Gasto', concepto, 'Desde el Resumen el ' + hoy]]);
  return true;
}
