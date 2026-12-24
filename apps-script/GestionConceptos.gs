/**
 * ESCÁNER DE GASTOS — Conceptos desde la app
 *
 * Crear, editar y eliminar conceptos. Cada cambio se aplica a los gastos (los del periodo y los
 * archivados) y a las reglas aprendidas. Las tablas de Presupuesto Mensual las mantiene tu hoja:
 * al renombrar solo se cambia ese nombre en ellas; un concepto nuevo suma en "Otros de esta
 * categoría" hasta que le agregues su fila.
 *
 * Las categorías se eligen, pero no se editan: el presupuesto depende de esos nombres.
 */

// La app pone aquí lo que no tiene concepto: no se puede renombrar ni eliminar.
const CONCEPTO_OTROS = 'Otros';
const FILAS_CATALOGO = 'A2:C200';

/** Lista de conceptos con cuántos gastos usan cada uno. */
function listarConceptos() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const usos = contarUsos_(libro);
  const catalogo = leerFilasCatalogo_(libro);
  return {
    conceptos: catalogo.map(function (c) {
      return { nombre: c.nombre, categoria: c.categoria, incluye: c.incluye, usos: usos[c.nombre] || 0 };
    }),
    categorias: categoriasDisponibles_(catalogo),
  };
}

/**
 * Crea (sin datos.original) o edita un concepto.
 * @param {{original: string, nombre: string, categoria: string, incluye: string}} datos
 */
function guardarConcepto(datos) {
  return conBloqueo_(function (libro) {
    const hoja = libro.getSheetByName(HOJA_CONCEPTOS);
    const catalogo = leerFilasCatalogo_(libro);
    const original = String(datos.original || '');
    const nombre = String(datos.nombre || '').trim().replace(/\s+/g, ' ');
    const categoria = String(datos.categoria || '');
    const incluye = String(datos.incluye || '').trim();

    if (!nombre) throw new Error('Escribe el nombre del concepto.');
    if (categoriasDisponibles_(catalogo).indexOf(categoria) < 0) throw new Error('Elige una categoría.');
    const repetido = catalogo.filter(function (c) {
      return c.nombre !== original && normalizar_(c.nombre) === normalizar_(nombre);
    })[0];
    if (repetido) throw new Error('Ya existe el concepto "' + repetido.nombre + '".');

    if (!original) {
      const libre = hoja.getRange(FILAS_CATALOGO).getValues().map(function (f) { return f[0]; }).indexOf('');
      if (libre < 0) throw new Error('La lista de conceptos está llena.');
      hoja.getRange(libre + 2, 1, 1, 3).setValues([[nombre, categoria, incluye]]);
      return 'Concepto "' + nombre + '" creado. En Presupuesto Mensual suma en "Otros de esta categoría" ' +
        'hasta que le agregues su fila.';
    }

    const actual = catalogo.filter(function (c) { return c.nombre === original; })[0];
    if (!actual) throw new Error('El concepto "' + original + '" ya no existe. Vuelve a abrir la lista.');
    if (original === CONCEPTO_OTROS && nombre !== CONCEPTO_OTROS) {
      throw new Error('"Otros" no se puede renombrar: la app lo usa para lo que no tiene concepto.');
    }

    hoja.getRange(actual.fila, 1, 1, 3).setValues([[nombre, categoria, incluye]]);
    SpreadsheetApp.flush(); // las listas desplegables deben ver el nombre nuevo antes de cambiar los gastos
    const gastos = moverGastos_(libro, original, nombre, actual.categoria, categoria);
    renombrarEnReglas_(hoja, original, nombre);
    renombrarEnPresupuesto_(libro, original, nombre);
    return 'Concepto "' + nombre + '" guardado.' + (gastos ? ' Gastos actualizados: ' + gastos + '.' : '');
  });
}

/**
 * Elimina un concepto y pasa sus gastos y reglas a otro.
 * @param {{nombre: string, reemplazo: string}} datos
 */
function eliminarConcepto(datos) {
  return conBloqueo_(function (libro) {
    const hoja = libro.getSheetByName(HOJA_CONCEPTOS);
    const catalogo = leerFilasCatalogo_(libro);
    const borrar = catalogo.filter(function (c) { return c.nombre === datos.nombre; })[0];
    const destino = catalogo.filter(function (c) { return c.nombre === datos.reemplazo; })[0];
    if (!borrar) throw new Error('El concepto "' + datos.nombre + '" ya no existe. Vuelve a abrir la lista.');
    if (borrar.nombre === CONCEPTO_OTROS) throw new Error('"Otros" no se puede eliminar.');
    if (!destino || destino.nombre === borrar.nombre) throw new Error('Elige a qué concepto pasan sus gastos.');

    const gastos = moverGastos_(libro, borrar.nombre, destino.nombre, borrar.categoria, destino.categoria);
    renombrarEnReglas_(hoja, borrar.nombre, destino.nombre);

    // Se reescribe la lista sin huecos.
    const resto = catalogo.filter(function (c) { return c.nombre !== borrar.nombre; })
      .map(function (c) { return [c.nombre, c.categoria, c.incluye]; });
    hoja.getRange(FILAS_CATALOGO).clearContent();
    hoja.getRange(2, 1, resto.length, 3).setValues(resto);

    return 'Concepto "' + borrar.nombre + '" eliminado.' +
      (gastos ? ' ' + gastos + ' gastos pasaron a "' + destino.nombre + '".' : '') +
      ' Si tenía fila en Presupuesto Mensual, quedará en $0: bórrala cuando quieras.';
  });
}

// ───────────────────────── Ayudantes ─────────────────────────

/** Un cambio a la vez; al final se devuelve la lista nueva. */
function conBloqueo_(cambio) {
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(20000);
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const mensaje = cambio(libro);
    SpreadsheetApp.flush();
    const lista = listarConceptos();
    lista.mensaje = mensaje;
    return lista;
  } finally {
    bloqueo.releaseLock();
  }
}

function leerFilasCatalogo_(libro) {
  const filas = [];
  libro.getSheetByName(HOJA_CONCEPTOS).getRange(FILAS_CATALOGO).getValues().forEach(function (f, i) {
    if (String(f[0]).trim() === '') return;
    filas.push({ fila: i + 2, nombre: String(f[0]).trim(), categoria: String(f[1]).trim(), incluye: String(f[2]) });
  });
  return filas;
}

/**
 * Las de "DISTRIBUCIÓN AUTOMÁTICA" en Presupuesto Mensual, cualquier otra que ya uses en Conceptos
 * (p. ej. "Apartamento Urbano 40") y "Sin clasificar". Si no hay presupuesto, las de un tablero nuevo.
 */
function categoriasDisponibles_(catalogo) {
  let lista = [];
  try {
    const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_PRESUPUESTO);
    if (hoja) {
      lista = categoriasDelPresupuesto_(hoja.getRange(1, 1, Math.min(hoja.getMaxRows(), 300), 8).getValues())
        .map(function (c) { return c.nombre; });
    }
  } catch (e) {
    // Sin presupuesto legible se usan las categorías de un tablero nuevo.
  }
  if (!lista.length) lista = CATEGORIAS.filter(function (c) { return c !== 'Sin clasificar'; });
  lista.push('Sin clasificar');
  catalogo.forEach(function (c) { if (c.categoria && lista.indexOf(c.categoria) < 0) lista.push(c.categoria); });
  return lista;
}

/** Pestañas donde viven los gastos: el periodo actual y lo archivado. */
function pestanasGastos_(libro) {
  return [HOJA_GASTOS, HOJA_GASTOS_ARCHIVADOS]
    .map(function (n) { return libro.getSheetByName(n); })
    .filter(function (h) { return h && h.getLastRow() > 1; });
}

function contarUsos_(libro) {
  const usos = {};
  pestanasGastos_(libro).forEach(function (hoja) {
    hoja.getRange(2, COLUMNAS_GASTOS.indexOf('Concepto') + 1, hoja.getLastRow() - 1, 1).getValues().forEach(function (f) {
      const nombre = String(f[0]).trim();
      usos[nombre] = (usos[nombre] || 0) + 1;
    });
  });
  return usos;
}

/**
 * Pasa los gastos de un concepto a otro nombre y, si cambió, a la categoría nueva, en Gastos y en
 * Gastos archivados. Los gastos a los que les pusiste otra categoría a mano conservan la suya.
 */
function moverGastos_(libro, de, a, categoriaAntes, categoriaNueva) {
  let cambiados = 0;
  pestanasGastos_(libro).forEach(function (hoja) {
    const cantidad = hoja.getLastRow() - 1;
    const rangoCategoria = hoja.getRange(2, COLUMNAS_GASTOS.indexOf('Categoría') + 1, cantidad, 1);
    const rangoConcepto = hoja.getRange(2, COLUMNAS_GASTOS.indexOf('Concepto') + 1, cantidad, 1);
    const categorias = rangoCategoria.getValues();
    const conceptos = rangoConcepto.getValues();
    let cambiosHoja = 0;

    conceptos.forEach(function (f, i) {
      // Se compara sin espacios sobrantes ("Aseo Personal " = "Aseo Personal").
      if (String(f[0]).trim() !== de) return;
      let cambio = false;
      if (f[0] !== a) {
        f[0] = a;
        cambio = true;
      }
      if (categoriaAntes !== categoriaNueva && String(categorias[i][0]).trim() === categoriaAntes) {
        categorias[i][0] = categoriaNueva;
        cambio = true;
      }
      if (cambio) cambiosHoja++;
    });

    if (cambiosHoja) {
      rangoConcepto.setValues(conceptos);
      rangoCategoria.setValues(categorias);
    }
    cambiados += cambiosHoja;
  });
  return cambiados;
}

function renombrarEnReglas_(hoja, de, a) {
  if (de === a) return;
  const rango = hoja.getRange('G2:G1000');
  const valores = rango.getValues();
  let cambio = false;
  valores.forEach(function (f) {
    if (String(f[0]).trim() === de) {
      f[0] = a;
      cambio = true;
    }
  });
  if (cambio) rango.setValues(valores);
}
