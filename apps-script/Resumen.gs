/**
 * ESCÁNER DE GASTOS — Resumen del periodo para la app
 *
 * Solo lee. Las cifras salen de "Presupuesto Mensual" tal como las muestra la hoja, y el detalle
 * de gastos de "Gastos (todos)" con su columna "Fecha presupuesto" (la regla de RappiPay vive ahí).
 * Cada gasto se pone en la fila del presupuesto cuya fórmula lo suma, así el detalle cuadra.
 * Elegir otro periodo en la app cambia la celda C4 de la hoja (y con ella el Dashboard).
 */

// Cuántos de los últimos gastos registrados se muestran (de todos los periodos).
const ULTIMOS_GASTOS = 15;

/** @param {string=} periodo "Actual" o "2026-11"; vacío = el que tenga la hoja en C4. */
function resumenPresupuesto(periodo) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = libro.getSheetByName(HOJA_PRESUPUESTO);
  if (!hoja || !presupuestoConectado_(hoja)) {
    throw new Error('El presupuesto todavía no está conectado: ejecuta conectarPresupuesto en Apps Script.');
  }

  const hoy = new Date();
  const actual = rangoPeriodo_('Actual', hoy).clave;
  const periodos = listaPeriodos_().filter(function (p) { return p <= actual; });
  const selector = hoja.getRange('C4');
  if (periodo && periodo !== String(selector.getValue())) {
    if (periodo !== 'Actual' && periodos.indexOf(periodo) < 0) throw new Error('Periodo no válido: ' + periodo);
    selector.setValue(periodo);
    SpreadsheetApp.flush(); // la hoja recalcula antes de leer las cifras
  }
  const elegido = String(selector.getValue() || 'Actual');
  const rango = rangoPeriodo_(elegido, hoy);
  const celdas = hoja.getRange(1, 1, Math.min(hoja.getMaxRows(), 300), 8).getValues();

  let lineas = {};
  try {
    lineas = lineasPorCategoria_(hoja, celdas);
  } catch (e) {
    // Sin las tablas de conceptos el resumen sigue sirviendo con los totales.
  }

  // Los mismos gastos que suma la hoja: por fecha presupuesto dentro del periodo, sin descartados
  // ni duplicados. Del más reciente al más antiguo (por fecha de compra).
  const todos = gastosParaResumen_(libro);
  const gastos = todos.filter(function (g) {
    return g.fechaPresupuesto >= rango.desde && g.fechaPresupuesto <= rango.hasta &&
      g.estado !== 'Descartado' && g.estado !== 'Posible duplicado';
  }).sort(function (a, b) { return b.fecha - a.fecha || b.orden - a.orden; });

  const categorias = distribucion_(celdas).map(function (c) {
    c.conceptos = lineas[c.nombre] || [];
    return c;
  });
  const sinClasificarGastos = repartirGastos_(categorias, gastos);
  // Se muestran las filas con valor o con gastos.
  categorias.forEach(function (c) {
    c.conceptos = c.conceptos.filter(function (x) { return x.valor || x.gastos.length; }).map(function (x) {
      return { nombre: x.nombre, valor: x.valor, gastos: x.gastos };
    });
  });

  const enCurso = elegido === 'Actual' || rango.clave === actual;
  const ingreso = valorPorEtiqueta_(celdas, 'INGRESO A REPARTIR');
  return {
    periodo: elegido,
    periodos: ['Actual'].concat(periodos.slice().reverse()),
    desde: Utilities.formatDate(rango.desde, zona_(), 'dd/MM/yyyy'),
    hasta: Utilities.formatDate(rango.hasta, zona_(), 'dd/MM/yyyy'),
    diasRestantes: enCurso ? Math.max(0, Math.ceil((rango.hasta.getTime() + UN_DIA_MS - hoy.getTime()) / UN_DIA_MS)) : null,
    ingreso: ingreso !== null ? ingreso : valorPorEtiqueta_(celdas, 'Ingreso total'),
    disponible: valorPorEtiqueta_(celdas, 'Neto menos salidas'),
    // La suma de la lista: la celda "Sin clasificar" de la hoja puede no incluir estos gastos.
    sinClasificar: sinClasificarGastos.length
      ? sinClasificarGastos.reduce(function (t, g) { return t + g.valor; }, 0)
      : valorPorEtiqueta_(celdas, 'Sin clasificar') || 0,
    porClasificar: gastos.filter(function (g) { return g.estado === 'Por clasificar'; }).length,
    categorias: categorias,
    sinClasificarGastos: sinClasificarGastos,
    ultimos: ultimosRegistrados_(todos, gastos, rango.clave, hoy),
    url: libro.getUrl() + '#gid=' + hoja.getSheetId(),
  };
}

/**
 * Lee "Gastos (todos)" por el nombre de cada columna, incluida "Fecha presupuesto".
 * Si la hoja no la tiene, usa Gastos y Gastos archivados con "Fecha" como fecha presupuesto.
 */
function gastosParaResumen_(libro) {
  const todos = libro.getSheetByName(HOJA_GASTOS_TODOS);
  if (!todos || todos.getLastRow() < 2) {
    return leerGastos_(libro).filter(function (g) { return g.fecha instanceof Date; }).map(function (g, i) {
      return {
        orden: i, fecha: g.fecha, fechaPresupuesto: g.fecha, comercio: g.comercio, descripcion: g.descripcion,
        valor: g.valorTotal - g.cashback, medioPago: g.medioPago, categoria: g.categoria, concepto: g.concepto,
        estado: g.estado, nota: g.nota, id: idGasto_(g.fecha, g.idDocumento, g.comercio, g.descripcion, g.valorTotal),
      };
    });
  }
  const datos = todos.getRange(1, 1, todos.getLastRow(), todos.getLastColumn()).getValues();
  const encabezado = datos[0].map(function (t) { return String(t).trim(); });
  const c = function (nombre) {
    const i = encabezado.indexOf(nombre);
    if (i < 0) throw new Error('"' + HOJA_GASTOS_TODOS + '" no tiene la columna "' + nombre + '".');
    return i;
  };
  const col = {
    fecha: c('Fecha'), presupuesto: c('Fecha presupuesto'), comercio: c('Comercio / destinatario'),
    descripcion: c('Descripción'), valor: c('Valor neto'), medio: c('Medio de pago'),
    categoria: c('Categoría'), concepto: c('Concepto'), estado: c('Estado'),
    // Para poder ajustar cada gasto desde la app (si faltan, el resumen funciona igual, sin editar).
    total: encabezado.indexOf('Valor total'), documento: encabezado.indexOf('ID documento'),
    registrado: encabezado.indexOf('Registrado'),
  };
  return datos.slice(1)
    .filter(function (v) { return v[col.fecha] instanceof Date && v[col.presupuesto] instanceof Date; })
    .map(function (v, i) {
      return {
        orden: i, fecha: v[col.fecha], fechaPresupuesto: v[col.presupuesto], comercio: String(v[col.comercio]),
        descripcion: String(v[col.descripcion]), valor: Number(v[col.valor]) || 0, medioPago: String(v[col.medio]),
        categoria: String(v[col.categoria]), concepto: String(v[col.concepto]), estado: String(v[col.estado]), nota: '',
        registrado: col.registrado >= 0 && v[col.registrado] instanceof Date ? v[col.registrado] : null,
        id: col.total >= 0 && col.documento >= 0
          ? idGasto_(v[col.fecha], v[col.documento], v[col.comercio], v[col.descripcion], v[col.total])
          : '',
      };
    });
}

function itemGasto_(g) {
  return {
    id: g.id || '',
    fecha: Utilities.formatDate(g.fecha, zona_(), 'dd/MM'),
    comercio: g.comercio,
    descripcion: g.descripcion,
    concepto: g.concepto,
    nota: g.nota,
    rappi: g.medioPago === 'RappiPay',
    valor: g.valor,
  };
}

/**
 * Pone cada gasto en la fila del presupuesto que lo suma: la fila cuyo criterio de concepto lo
 * cumple o, si ninguna, "Otros de esta categoría". Devuelve los que no están en las cuatro categorías.
 */
function repartirGastos_(categorias, gastos) {
  const sinCategoria = [];
  gastos.forEach(function (g) {
    const categoria = categorias.filter(function (c) { return c.nombre === g.categoria; })[0];
    if (!categoria) {
      sinCategoria.push(itemGasto_(g));
      return;
    }
    let linea = categoria.conceptos.filter(function (x) {
      return x.tipo === 'concepto' && coincideCriterio_(x.criterio, g.concepto);
    })[0] || categoria.conceptos.filter(function (x) { return x.tipo === 'resto'; })[0];
    if (!linea) {
      // Sin las tablas de la hoja: se arma una fila por concepto con lo que hay en los gastos.
      linea = categoria.conceptos.filter(function (x) { return x.tipo === 'calculada' && x.nombre === g.concepto; })[0];
      if (!linea) {
        linea = { nombre: g.concepto || 'Sin concepto', valor: 0, gastos: [], tipo: 'calculada' };
        categoria.conceptos.push(linea);
      }
    }
    if (linea.tipo === 'calculada') linea.valor += g.valor;
    linea.gastos.push(itemGasto_(g));
  });
  return sinCategoria;
}

/**
 * Filas de cada tabla de categoría con su valor y qué suman, leído de su fórmula:
 * "concepto" (tiene criterio sobre la columna Concepto, p. ej. $M:$M,$B$52 o $M:$M,"Aseo personal*"),
 * "resto" ("Otros de esta categoría": suma la categoría sin criterio de concepto) o
 * "fija" (no lee gastos: nómina o filas tuyas).
 */
function lineasPorCategoria_(hoja, celdas) {
  const lineas = {};
  ubicarTablas_(hoja).forEach(function (t) {
    const rango = hoja.getRange(t.desde, t.columna, t.hasta - t.desde + 1, 2);
    const valores = rango.getValues();
    const formulas = rango.getFormulas();
    lineas[t.categoria] = [];
    valores.forEach(function (f, i) {
      if (String(f[0]).trim() === '') return;
      const formula = formulas[i][1];
      const leeGastos = /SUMIFS\(/i.test(formula) && /Gastos/.test(formula);
      const criterio = leeGastos ? criterioConcepto_(formula, celdas) : null;
      lineas[t.categoria].push({
        nombre: String(f[0]),
        valor: Number(f[1]) || 0,
        tipo: !leeGastos ? 'fija' : criterio !== null ? 'concepto' : 'resto',
        criterio: criterio,
        gastos: [],
      });
    });
  });
  return lineas;
}

/** De "…!$M:$M,$B$52)" o "…!$M:$M,"Ahorro")" saca el texto que se compara con el concepto. */
function criterioConcepto_(formula, celdas) {
  const m = formula.match(/!\$?M:\$?M,\s*(?:"((?:[^"]|"")*)"|\$?([A-Z]{1,2})\$?(\d+))/);
  if (!m) return null;
  if (m[1] !== undefined) return m[1].replace(/""/g, '"');
  const fila = Number(m[3]) - 1;
  const columna = m[2].charCodeAt(0) - 65;
  return celdas[fila] ? String(celdas[fila][columna]) : '';
}

/** Como SUMIFS de Sheets: sin distinguir mayúsculas y con comodines * y ?. */
function coincideCriterio_(criterio, valor) {
  const patron = String(criterio).replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
  return new RegExp('^' + patron + '$', 'i').test(String(valor));
}

/**
 * Los últimos gastos que registraste, de cualquier periodo (sin los descartados), y en cuál cuenta
 * cada uno: con RappiPay una compra de hoy puede contar en el periodo siguiente, y una vieja en este.
 * Si la hoja no tiene la columna "Registrado", se muestran los últimos del periodo, como antes.
 */
function ultimosRegistrados_(todos, delPeriodo, claveElegida, hoy) {
  const conFecha = todos.filter(function (g) { return g.registrado && g.estado !== 'Descartado'; });
  const lista = conFecha.length
    ? conFecha.sort(function (a, b) { return b.registrado - a.registrado || b.orden - a.orden; })
    : delPeriodo;
  return lista.slice(0, ULTIMOS_GASTOS).map(function (g) {
    const item = itemGasto_(g);
    const clave = periodoDe_(g.fechaPresupuesto);
    const rango = rangoPeriodo_(clave, hoy);
    item.registrado = g.registrado ? Utilities.formatDate(g.registrado, zona_(), 'dd/MM HH:mm') : '';
    item.estado = g.estado;
    item.periodo = clave;
    item.enEstePeriodo = clave === claveElegida;
    item.periodoTexto = 'del ' + Utilities.formatDate(rango.desde, zona_(), 'dd/MM') +
      ' al ' + Utilities.formatDate(rango.hasta, zona_(), 'dd/MM/yyyy');
    return item;
  });
}

/** Periodo de nómina (clave "2026-12" = del 20/12 al 19/01) en el que cuenta una fecha. */
function periodoDe_(fecha) {
  const desde = new Date(fecha.getFullYear(), fecha.getMonth() - (fecha.getDate() >= DIA_NOMINA ? 0 : 1), DIA_NOMINA);
  return Utilities.formatDate(desde, zona_(), 'yyyy-MM');
}

/** Periodo de nómina: del 20 al 19. "Actual" depende de la fecha de hoy. */
function rangoPeriodo_(clave, hoy) {
  let desde;
  if (clave === 'Actual') {
    desde = new Date(hoy.getFullYear(), hoy.getMonth() - (hoy.getDate() >= DIA_NOMINA ? 0 : 1), DIA_NOMINA);
  } else {
    desde = new Date(Number(clave.slice(0, 4)), Number(clave.slice(5, 7)) - 1, DIA_NOMINA);
  }
  return {
    clave: Utilities.formatDate(desde, zona_(), 'yyyy-MM'),
    desde: desde,
    hasta: new Date(desde.getFullYear(), desde.getMonth() + 1, DIA_NOMINA - 1),
  };
}

/** Tabla "DISTRIBUCIÓN AUTOMÁTICA": fila de cada categoría con %, asignado y gastado real. */
function distribucion_(celdas) {
  return CATEGORIAS.filter(function (c) { return c !== 'Sin clasificar'; }).map(function (nombre) {
    const fila = celdas.filter(function (f) {
      return String(f[1]).trim() === nombre && typeof f[2] === 'number' && f[2] <= 1 && typeof f[3] === 'number';
    })[0];
    return {
      nombre: nombre,
      porcentaje: fila ? fila[2] : 0,
      asignado: fila ? fila[3] : 0,
      gastado: fila ? Number(fila[4]) || 0 : 0,
    };
  });
}

/** Valor de la columna C en la fila cuya etiqueta (columna B) empieza con ese texto. */
function valorPorEtiqueta_(celdas, etiqueta) {
  const buscada = normalizar_(etiqueta);
  const fila = celdas.filter(function (f) {
    return normalizar_(f[1]).indexOf(buscada) === 0 && typeof f[2] === 'number';
  })[0];
  return fila ? fila[2] : null;
}
