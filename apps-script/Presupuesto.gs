/**
 * ESCÁNER DE GASTOS — Presupuesto por periodo de nómina
 *
 * Un periodo va del 20 al 19 y se llama como el mes en que empieza:
 * "2026-11" = 20/11/2026 a 19/12/2026.
 *
 * El periodo siempre se calcula con la columna "Fecha" de Gastos, no con "Mes" (mes calendario).
 * No se ponen fórmulas en Gastos: la app agrega filas ahí y necesita que el final quede vacío.
 */

const HOJA_PRESUPUESTO = 'Presupuesto Mensual';
const HOJA_NOMINA = 'Historial de nómina';
const HOJA_HISTORIAL_GASTOS = 'Historial de gastos';
const DIA_NOMINA = 20;
const PRIMER_PERIODO = [2026, 8]; // año, mes
const CANTIDAD_PERIODOS = 53;     // hasta diciembre de 2030
const ETIQUETA_PERIODO = 'Periodo de nómina';
const FORMATO_PESOS = '"$"#,##0;"-$"#,##0;"-"';

/**
 * Conecta "Presupuesto Mensual" con Gastos y crea "Historial de gastos" (solo la primera vez:
 * guarda una copia oculta y escribe selector, ingreso, tablas y resumen).
 * Ya conectado, no toca nada: las tablas, el historial y la regla de RappiPay los mantienen tu hoja
 * y tu tarea mensual (todas leen 'Gastos (todos)' y su columna R "Fecha presupuesto").
 */
function conectarPresupuesto() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = libro.getSheetByName(HOJA_PRESUPUESTO);
  const conceptos = libro.getSheetByName(HOJA_CONCEPTOS);
  if (!hoja || !conceptos || !libro.getSheetByName(HOJA_GASTOS) || !libro.getSheetByName(HOJA_NOMINA)) {
    throw new Error('Falta una pestaña: Presupuesto Mensual, Conceptos, Gastos o Historial de nómina.');
  }
  if (presupuestoConectado_(hoja)) {
    avisar_('Presupuesto ya conectado', 'No modifiqué nada: las tablas y el historial los mantiene tu hoja.');
    return;
  }

  const catalogo = conceptos.getRange('A2:B200').getValues().filter(function (f) { return f[0] !== ''; });
  if (!catalogo.some(function (f) { return f[0] === 'Alimentación'; })) {
    throw new Error('Primero ejecuta actualizarConceptos.');
  }

  const periodos = listaPeriodos_();
  verificarEstructura_(hoja);
  const respaldo = 'Respaldo Presupuesto ' + Utilities.formatDate(new Date(), libro.getSpreadsheetTimeZone(), 'yyyy-MM-dd HHmmss');
  hoja.copyTo(libro).setName(respaldo).hideSheet();

  escribirSelector_(hoja, periodos);
  escribirIngreso_(hoja);
  escribirBloques_(hoja, catalogo);
  escribirResumen_(hoja);
  escribirHistorialGastos_(libro, periodos);

  avisar_('Presupuesto conectado',
    '• Periodo del ' + DIA_NOMINA + ' al ' + (DIA_NOMINA - 1) + ': elígelo en la celda C4.\n' +
    '• Pestaña "' + HOJA_HISTORIAL_GASTOS + '" lista.\n' +
    '• Copia oculta: "' + respaldo + '".');
}

function presupuestoConectado_(hoja) {
  return hoja.getRange('B4').getValue() === ETIQUETA_PERIODO;
}

// Las cuatro tablas de categoría, identificadas por el título que tienen encima.
const TABLAS_CATEGORIA = [
  { categoria: 'Ahorro', columna: 2, titulo: 'AHORRO' },
  { categoria: 'Ocio y diversión', columna: 7, titulo: 'OCIO Y DIVERSIÓN' },
  { categoria: 'Gastos alimentación y obligaciones', columna: 2, titulo: 'GASTOS ALIMENTACIÓN Y OBLIGACIONES' },
  { categoria: 'Inversión', columna: 7, titulo: 'INVERSIÓN' },
];

/**
 * Encuentra cada tabla por su título ("AHORRO — 20%"…), su fila "Concepto" y su
 * "SUBTOTAL GASTADO", aunque hayas movido o agregado filas. Solo lee.
 */
function ubicarTablas_(hoja) {
  const alto = Math.min(hoja.getMaxRows(), 300);
  const celdas = hoja.getRange(1, 1, alto, 8).getValues();
  const tablas = TABLAS_CATEGORIA.map(function (t) {
    const k = t.columna - 1;
    const patron = new RegExp('^' + normalizar_(t.titulo) + '\\s*[—-]');
    const titulo = celdas.findIndex(function (f) { return patron.test(normalizar_(f[k])); });
    if (titulo < 0 || titulo + 1 >= alto || String(celdas[titulo + 1][k]).trim() !== 'Concepto') {
      throw new Error('no encontré la tabla "' + t.titulo + '" con su fila "Concepto".');
    }
    let subtotal = titulo + 2;
    while (subtotal < alto && String(celdas[subtotal][k]).trim() !== 'SUBTOTAL GASTADO') subtotal++;
    if (subtotal >= alto) throw new Error('la tabla "' + t.titulo + '" no tiene "SUBTOTAL GASTADO".');
    // Índices desde 0 → filas desde 1: los datos van entre "Concepto" y "SUBTOTAL GASTADO".
    return { categoria: t.categoria, columna: t.columna, desde: titulo + 3, hasta: subtotal };
  });
  return tablas;
}

/**
 * Al renombrar un concepto desde la app, cambia solo ese nombre en las tablas del presupuesto:
 * el texto de la fila (si es exactamente el nombre viejo) y el criterio escrito en fórmulas
 * como $M:$M,"Ahorro". No agrega, borra ni mueve filas. Devuelve cuántas celdas cambió.
 */
function renombrarEnPresupuesto_(libro, de, a) {
  const hoja = libro.getSheetByName(HOJA_PRESUPUESTO);
  if (!hoja || !presupuestoConectado_(hoja) || de === a) return 0;
  let tablas;
  try {
    tablas = ubicarTablas_(hoja);
  } catch (e) {
    return 0;
  }
  const criterio = '$M:$M,"' + de + '"';
  let cambios = 0;
  tablas.forEach(function (t) {
    const rango = hoja.getRange(t.desde, t.columna, t.hasta - t.desde + 1, 2);
    const valores = rango.getValues();
    const formulas = rango.getFormulas();
    valores.forEach(function (f, i) {
      const fila = t.desde + i;
      if (!formulas[i][0] && String(f[0]) === de) {
        hoja.getRange(fila, t.columna).setValue(a);
        cambios++;
      }
      if (formulas[i][1].indexOf(criterio) >= 0) {
        hoja.getRange(fila, t.columna + 1).setFormula(formulas[i][1].split(criterio).join('$M:$M,"' + a + '"'));
        cambios++;
      }
    });
  });
  return cambios;
}

/** Evita escribir encima de otra cosa si moviste filas o columnas (solo para la primera conexión). */
function verificarEstructura_(hoja) {
  const esperado = {
    B10: 'Ahorro', B11: 'Ocio y diversión', B12: 'Gastos alimentación y obligaciones', B13: 'Inversión',
    B22: 'Concepto', G22: 'Concepto', B31: 'SUBTOTAL GASTADO', G31: 'SUBTOTAL GASTADO',
    B38: 'Concepto', G38: 'Concepto', B49: 'SUBTOTAL GASTADO', G49: 'SUBTOTAL GASTADO',
  };
  Object.keys(esperado).forEach(function (celda) {
    if (String(hoja.getRange(celda).getValue()).trim() !== esperado[celda]) {
      throw new Error('La estructura de "' + HOJA_PRESUPUESTO + '" cambió: en ' + celda + ' esperaba "' +
        esperado[celda] + '". No modifiqué nada.');
    }
  });
}

function listaPeriodos_() {
  const periodos = [];
  for (let i = 0; i < CANTIDAD_PERIODOS; i++) {
    const meses = PRIMER_PERIODO[0] * 12 + PRIMER_PERIODO[1] - 1 + i;
    periodos.push(Math.floor(meses / 12) + '-' + ('0' + (meses % 12 + 1)).slice(-2));
  }
  return periodos;
}

function escribirSelector_(hoja, periodos) {
  hoja.getRange('B4').setValue(ETIQUETA_PERIODO).setFontWeight('bold');

  const selector = hoja.getRange('C4');
  // Formato texto: si no, Sheets convierte "2026-11" en una fecha.
  selector.setNumberFormat('@').setBackground('#fff2cc').setFontWeight('bold');
  selector.setValue('Actual');
  validarLista_(selector, ['Actual'].concat(periodos));

  const d = DIA_NOMINA;
  hoja.getRange('D4').setFormula(
    '=IF($C$4="Actual",IF(DAY(TODAY())>=' + d + ',DATE(YEAR(TODAY()),MONTH(TODAY()),' + d + '),' +
    'DATE(YEAR(TODAY()),MONTH(TODAY())-1,' + d + ')),' +
    'DATE(VALUE(LEFT($C$4,4)),VALUE(RIGHT($C$4,2)),' + d + '))'
  ).setNumberFormat('"del "dd/mm/yyyy');
  hoja.getRange('E4').setFormula('=EDATE($D$4,1)-1').setNumberFormat('"al "dd/mm/yyyy');
}

function escribirIngreso_(hoja) {
  hoja.getRange('B3').setValue('Elige el periodo en C4. El ingreso sale de la nómina y el gastado real, de la pestaña Gastos.');
  hoja.getRange('B5').setValue('INGRESO DEL PERIODO');
  // Si la nómina del periodo actual aún no está en el historial, usa el último desprendible de Salario.
  hoja.getRange('C6').setFormula(
    '=IFNA(' + nominaDelPeriodo_('G') + ',IF($C$4="Actual",Salario!E26,0))'
  ).setNumberFormat(FORMATO_PESOS);
  hoja.getRange('D6').setFormula(
    '=IF(ISNUMBER(' + filaNomina_() + '),"<- nómina de este periodo","<- nómina sin registrar (provisional)")'
  );
}

/** Primera conexión: tablas en sus filas originales, con las filas de nómina escritas desde el código. */
function escribirBloques_(hoja, catalogo) {
  const ahorroNomina = '=IFNA(' + nominaDelPeriodo_('I') + '+' + nominaDelPeriodo_('J') +
    ',IF($C$4="Actual",Salario!D33,0))';
  const inversionNomina = '=IFNA(' + nominaDelPeriodo_('H') + ',IF($C$4="Actual",Salario!D34,0))';

  [
    [{ categoria: 'Ahorro', columna: 2, desde: 23, hasta: 30 }, [['Aportes FPV y Fedesco', ahorroNomina]]],
    [{ categoria: 'Ocio y diversión', columna: 7, desde: 23, hasta: 30 }, []],
    [{ categoria: 'Gastos alimentación y obligaciones', columna: 2, desde: 39, hasta: 48 }, []],
    [{ categoria: 'Inversión', columna: 7, desde: 39, hasta: 48 }, [['Stock Purchase Plan (SLB DSPP)', inversionNomina]]],
  ].forEach(function (b) { escribirTablaCategoria_(hoja, b[0], b[1], catalogo); });

  hoja.getRange('B36').setValue('Los valores se llenan solos desde Gastos. La tabla de gastos fijos (arriba a la derecha) es solo referencia.');
}

/**
 * Escribe una tabla de categoría: primero las filas fijas, luego una fila por concepto de esa
 * categoría y al final "Otros de esta categoría" con lo que no tenga fila propia.
 */
function escribirTablaCategoria_(hoja, t, fijas, catalogo) {
  const alto = t.hasta - t.desde + 1;
  const letraNombre = String.fromCharCode(64 + t.columna);
  const letraValor = String.fromCharCode(65 + t.columna);
  const filtroCategoria = [['Categoría', '"' + t.categoria + '"']];
  const totalCategoria = sumaGastos_('$D$4', '($E$4+1)', filtroCategoria);

  const filas = fijas.slice();
  const primeraVariable = t.desde + filas.length;
  catalogo.filter(function (c) { return c[1] === t.categoria; })
    .slice(0, alto - filas.length - 1)
    .forEach(function (c) {
      const celdaNombre = '$' + letraNombre + '$' + (t.desde + filas.length);
      filas.push([c[0], '=' + sumaGastos_('$D$4', '($E$4+1)', filtroCategoria.concat([['Concepto', celdaNombre]]))]);
    });
  const ultimaVariable = t.desde + filas.length - 1;
  const restar = ultimaVariable >= primeraVariable
    ? '-SUM(' + letraValor + primeraVariable + ':' + letraValor + ultimaVariable + ')'
    : '';
  filas.push(['Otros de esta categoría', '=' + totalCategoria + restar]);

  hoja.getRange(t.desde, t.columna, alto, 2).clearContent();
  hoja.getRange(t.desde, t.columna, filas.length, 2).setValues(filas);
  hoja.getRange(t.desde, t.columna + 1, alto, 1).setNumberFormat(FORMATO_PESOS);
}

/** Filas 18 y 19: lo que las cuatro categorías no muestran. */
function escribirResumen_(hoja) {
  const total = sumaGastos_('$D$4', '($E$4+1)', []);
  const clasificado = CATEGORIAS.filter(function (c) { return c !== 'Sin clasificar'; }).map(function (c) {
    return sumaGastos_('$D$4', '($E$4+1)', [['Categoría', '"' + c + '"']]);
  }).join('-');

  hoja.getRange('B18').setValue('Sin clasificar (por revisar)').setFontWeight('bold');
  hoja.getRange('C18').setFormula('=' + total + '-' + clasificado).setNumberFormat(FORMATO_PESOS);
  hoja.getRange('B19').setValue('Neto menos salidas registradas').setFontWeight('bold');
  hoja.getRange('C19').setFormula('=$C$6-' + total).setNumberFormat(FORMATO_PESOS);
}

function escribirHistorialGastos_(libro, periodos) {
  const hoja = libro.getSheetByName(HOJA_HISTORIAL_GASTOS) || libro.insertSheet(HOJA_HISTORIAL_GASTOS);
  const categorias = CATEGORIAS.filter(function (c) { return c !== 'Sin clasificar'; });
  const encabezados = ['Periodo', 'Desde', 'Hasta', 'Neto recibido'].concat(categorias,
    ['Sin clasificar', 'Total salidas', 'Neto menos salidas']);

  const filas = periodos.map(function (periodo, i) {
    const f = i + 2;
    const siEmpezo = function (formula) { return '=IF($B' + f + '>TODAY(),"",' + formula + ')'; };
    const suma = function (filtros) { return sumaGastos_('$B' + f, '($C' + f + '+1)', filtros); };
    return [
      periodo,
      '=DATE(' + periodo.slice(0, 4) + ',' + Number(periodo.slice(5)) + ',' + DIA_NOMINA + ')',
      '=EDATE($B' + f + ',1)-1',
      siEmpezo('IFNA(INDEX(\'' + HOJA_NOMINA + '\'!$G:$G,MATCH($A' + f + ',\'' + HOJA_NOMINA + '\'!$B:$B,0)),"")'),
    ].concat(
      categorias.map(function (c) { return siEmpezo(suma([['Categoría', '"' + c + '"']])); }),
      [
        siEmpezo('$J' + f + '-SUM($E' + f + ':$H' + f + ')'),
        siEmpezo(suma([])),
        '=IF($D' + f + '="","",$D' + f + '-$J' + f + ')',
      ]
    );
  });

  hoja.getRange(2, 1, filas.length, 1).setNumberFormat('@');
  escribirTabla_(hoja, 1, 1, encabezados, filas);
  hoja.getRange(2, 2, filas.length, 2).setNumberFormat('dd/mm/yyyy');
  hoja.getRange(2, 4, filas.length, encabezados.length - 3).setNumberFormat(FORMATO_PESOS);
  hoja.getRange(1, 1, 1, encabezados.length).setWrap(true);
  hoja.setColumnWidths(1, encabezados.length, 125);
  hoja.setFrozenRows(1);
}

// ───────────────────────── Fórmulas ─────────────────────────

/** SUMIFS del valor neto entre dos fechas, sin duplicados ni descartados. */
function sumaGastos_(desde, antesDe, filtros) {
  const col = function (nombre) {
    const letra = String.fromCharCode(65 + COLUMNAS_GASTOS.indexOf(nombre));
    return HOJA_GASTOS + '!$' + letra + ':$' + letra;
  };
  const partes = [
    col('Valor neto'),
    col('Fecha'), '">="&' + desde,
    col('Fecha'), '"<"&' + antesDe,
    col('Estado'), '"<>Descartado"',
    col('Estado'), '"<>Posible duplicado"',
  ];
  filtros.forEach(function (f) { partes.push(col(f[0]), f[1]); });
  return 'SUMIFS(' + partes.join(',') + ')';
}

function filaNomina_() {
  return 'MATCH(TEXT($D$4,"yyyy-mm"),\'' + HOJA_NOMINA + '\'!$B:$B,0)';
}

function nominaDelPeriodo_(columna) {
  return 'INDEX(\'' + HOJA_NOMINA + '\'!$' + columna + ':$' + columna + ',' + filaNomina_() + ')';
}

// ───────────────────────── Corrección única ─────────────────────────

// Fechas comprobadas contra la imagen original de cada factura el 21/11/2026: [ID documento, guardada, real].
const FECHAS_MAL_LEIDAS = [
  ['1FvPjs5EpoCRSEQYOQGKMpco7NteY0Pmf', '2023-10-23', '2026-10-23'], // Aquiles
  ['169XrTf1PLd-azBkl-Kk3jB-f0jkRxUJ0', '2024-09-08', '2026-09-08'], // Medicare Pet's
  ['1P2npyYifKEiWUgGuaIS6OGYAoeBQsGC2', '2024-09-08', '2026-09-08'], // Plan B Investments
  ['1IW5hGgdQ-j_to6J5MQSSVBbq1FQZpBHL', '2024-08-26', '2026-08-26'], // Plan B Investments
  ['1R36YfIf2LOra4OF37Xudes4vn2flWQFO', '2024-09-09', '2026-09-09'], // D1
];

/** Corrige solo esas fechas (si siguen mal) y deja "Mes" de acuerdo con "Fecha". */
function corregirFechasMalLeidas() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = libro.getSheetByName(HOJA_GASTOS);
  const zona = libro.getSpreadsheetTimeZone();
  const cantidad = hoja.getLastRow() - 1;
  if (cantidad < 1) return;
  const c = function (nombre) { return COLUMNAS_GASTOS.indexOf(nombre); };
  let fechas = 0;
  let meses = 0;

  hoja.getRange(2, 1, cantidad, COLUMNAS_GASTOS.length).getValues().forEach(function (v, i) {
    let fecha = v[c('Fecha')];
    if (!(fecha instanceof Date)) return;
    let texto = Utilities.formatDate(fecha, zona, 'yyyy-MM-dd');
    const error = FECHAS_MAL_LEIDAS.filter(function (e) { return e[0] === v[c('ID documento')] && e[1] === texto; })[0];
    if (error) {
      texto = error[2];
      fecha = Utilities.parseDate(texto, zona, 'yyyy-MM-dd');
      hoja.getRange(i + 2, c('Fecha') + 1).setValue(fecha);
      fechas++;
    }
    if (String(v[c('Mes')]) !== texto.slice(0, 7)) {
      hoja.getRange(i + 2, c('Mes') + 1).setNumberFormat('@').setValue(texto.slice(0, 7));
      meses++;
    }
  });

  avisar_('Fechas corregidas', '• Fechas corregidas: ' + fechas + ' filas.\n• "Mes" ajustado: ' + meses + ' filas.');
}

function avisar_(titulo, texto) {
  Logger.log(texto);
  try {
    SpreadsheetApp.getUi().alert(titulo, texto, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    // Sin la hoja abierta no hay dónde mostrar el aviso; el resultado queda en el registro.
  }
}
