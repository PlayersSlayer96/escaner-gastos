  /**
 * ESCÁNER DE GASTOS — Configuración inicial
 *
 * Crea en el tablero las pestañas "Gastos" y "Conceptos".
 * Si una pestaña ya existe, no la toca (se puede ejecutar varias veces sin riesgo).
 */

const HOJA_GASTOS = 'Gastos';
const HOJA_CONCEPTOS = 'Conceptos';
const FILAS_CON_FORMATO = 1000;

// Mismos nombres que usa la hoja "Presupuesto Mensual" (regla 20/20/30/30).
// Solo para crear un tablero nuevo desde cero. En uso, las categorías salen de la hoja:
// la tabla "DISTRIBUCIÓN AUTOMÁTICA" de Presupuesto Mensual y la columna Categoría de Conceptos.
const CATEGORIAS = [
  'Gastos alimentación y obligaciones',
  'Ocio y diversión',
  'Ahorro',
  'Inversión',
  'Sin clasificar',
];

// Medios de pago que ofrece la app (lo que se guarda en la columna "Medio de pago").
// "RappiPay" es la tarjeta de crédito: la hoja corre sus compras al periodo en que se paga.
const MEDIOS_PAGO = ['Efectivo', 'Dale', 'Bancolombia', 'RappiPay', 'RappiCuenta', 'Nequi'];

const FUENTES = ['Factura', 'Extracto Bancolombia', 'Extracto Nequi', 'Extracto RappiPay', 'Manual'];
const ESTADOS = ['OK', 'Posible duplicado', 'Por clasificar', 'Descartado'];
const TIPOS_REGLA = ['Gasto', 'Transferencia propia', 'Ignorar'];

const COLUMNAS_GASTOS = [
  'Fecha', 'Mes', 'Fuente', 'Comercio / destinatario', 'Descripción',
  'Cantidad', 'Valor unitario', 'Valor total', 'Cashback', 'Valor neto',
  'Medio de pago', 'Categoría', 'Concepto', 'Estado', 'Archivo',
  'ID documento', 'Registrado', 'Nota',
];

// Pestañas que mantiene la hoja: lo cerrado se archiva el 21 y "Gastos (todos)" (oculta) junta
// Gastos + Gastos archivados (columnas A a Q) y agrega en R la "Fecha presupuesto" (regla de RappiPay).
const HOJA_GASTOS_ARCHIVADOS = 'Gastos archivados';
const HOJA_GASTOS_TODOS = 'Gastos (todos)';

// [Concepto, Categoría, Qué incluye]
// "Qué incluye" también le explica a la IA qué va en cada concepto: entre más claro, mejor clasifica.
const CONCEPTOS_INICIALES = [
  ['Alimentación', 'Gastos alimentación y obligaciones',
    'Mercado y comida para la casa: D1, Éxito, Ara, Ísimo y tiendas de barrio (leche, huevos, pan), muchas pagadas por Bre-B'],
  ['Transporte y vehículo', 'Gastos alimentación y obligaciones',
    'Todo lo de la motocicleta: gasolina, mantenimiento, repuestos, SOAT, seguros, impuestos, parqueadero y peajes'],
  ['Salud', 'Gastos alimentación y obligaciones',
    'Suplementos, gimnasio, medicamentos y droguería, citas médicas y medicina prepagada'],
  ['Hogar', 'Gastos alimentación y obligaciones',
    'Arriendo, servicios (internet y servicios públicos), aseo y compras para mejorar el hogar'],
  ['Restaurantes y domicilios', 'Ocio y diversión', 'Comidas fuera de casa y domicilios'],
  ['Viajes', 'Ocio y diversión', 'Transporte, hospedaje y gastos de viaje'],
  ['Ropa', 'Ocio y diversión', 'Ropa, calzado y accesorios'],
  ['Entretenimiento', 'Ocio y diversión', 'Cine, eventos, suscripciones'],
  ['Otros', 'Sin clasificar', 'Lo que no encaja en ningún concepto: describe qué es en la columna Nota'],
];

// [Texto a buscar, Tratar como, Concepto, Nota]
// La app agregará más reglas cada vez que corrijas una clasificación.
const REGLAS_INICIALES = [
  ['DALE', 'Transferencia propia', '', 'Recargas a Dale: el gasto real es la factura de Issimo'],
  ['ISSIMO', 'Gasto', 'Alimentación', 'Pagado con Dale: aplica cashback'],
  ['D1', 'Gasto', 'Alimentación', ''],
  ['EXITO', 'Gasto', 'Alimentación', ''],
  ['TERPEL', 'Gasto', 'Transporte y vehículo', ''],
  ['PRIMAX', 'Gasto', 'Transporte y vehículo', ''],
];

// [Ajuste, Valor, Formato]
// Cashback Dale en Ísimo según términos y condiciones vigentes (oct 2026 – ene 2027).
const CONFIGURACION_INICIAL = [
  ['Cashback Dale en Issimo (%)', 0.2, '0%'],
  ['Cashback: tope mensual', 10000, '"$"#,##0'],
  ['Cashback: compra mínima', 40000, '"$"#,##0'],
  ['Cashback: días válidos', 'Sábado, Domingo', '@'],
  ['Cashback: vigente desde', new Date(2026, 9, 1), 'dd/mm/yyyy'],
  ['Cashback: vigente hasta', new Date(2027, 0, 31), 'dd/mm/yyyy'],
  ['Cuentas propias (separadas por coma)', 'Bancolombia, Nequi, RappiPay, Dale', '@'],
  // Tus celulares, llaves Bre-B y números de cuenta. Se llenan en la hoja, no aquí: el repositorio es público.
  ['Destinos propios (separados por coma)', '', '@'],
  // Últimos 4 dígitos de tus tarjetas y su medio de pago, p. ej. "1234=RappiPay, 5678=Dale". También en la hoja.
  ['Tarjetas (últimos 4 dígitos = medio de pago)', '', '@'],
  ['Días de tolerancia para duplicados', 3, '0'],
];

/** Agrega el menú "Gastos" a la hoja cada vez que se abre. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gastos')
    .addItem('Configurar pestañas', 'configurarPestanas')
    .addItem('Conectar presupuesto', 'conectarPresupuesto')
    .addToUi();
}

/** Punto de entrada: crea las dos pestañas. */
function configurarPestanas() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  // "Conceptos" va primero porque "Gastos" usa su lista de conceptos.
  const resultado = [
    crearHojaConceptos_(libro),
    crearHojaGastos_(libro),
  ].join('\n');

  Logger.log(resultado);
  try {
    SpreadsheetApp.getUi().alert('Configuración terminada', resultado, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    // Sin la hoja abierta no hay dónde mostrar el aviso; el resultado queda en el registro.
  }
}

function crearHojaConceptos_(libro) {
  if (libro.getSheetByName(HOJA_CONCEPTOS)) {
    return '• "' + HOJA_CONCEPTOS + '" ya existía: no se modificó.';
  }
  const hoja = libro.insertSheet(HOJA_CONCEPTOS);

  escribirTabla_(hoja, 1, 1, ['Concepto', 'Categoría', 'Qué incluye'], CONCEPTOS_INICIALES);              // A:C
  escribirTabla_(hoja, 1, 5, ['Texto a buscar', 'Tratar como', 'Concepto', 'Nota'], REGLAS_INICIALES);    // E:H
  escribirAjustes_(hoja);                                                                                 // J:K

  validarLista_(hoja.getRange('B2:B200'), CATEGORIAS);
  validarLista_(hoja.getRange('F2:F200'), TIPOS_REGLA);
  validarRango_(hoja.getRange('G2:G200'), hoja.getRange('A2:A200'));

  hoja.setFrozenRows(1);
  hoja.autoResizeColumns(1, 11);
  return '• "' + HOJA_CONCEPTOS + '" creada con ' + CONCEPTOS_INICIALES.length +
    ' conceptos y ' + REGLAS_INICIALES.length + ' reglas.';
}

function crearHojaGastos_(libro) {
  if (libro.getSheetByName(HOJA_GASTOS)) {
    return '• "' + HOJA_GASTOS + '" ya existía: no se modificó.';
  }
  const hoja = libro.insertSheet(HOJA_GASTOS);
  const conceptos = libro.getSheetByName(HOJA_CONCEPTOS);
  escribirTabla_(hoja, 1, 1, COLUMNAS_GASTOS, []);

  const columna = function (nombre) {
    return hoja.getRange(2, COLUMNAS_GASTOS.indexOf(nombre) + 1, FILAS_CON_FORMATO, 1);
  };

  columna('Fecha').setNumberFormat('dd/mm/yyyy');
  columna('Mes').setNumberFormat('@');
  ['Valor unitario', 'Valor total', 'Cashback', 'Valor neto'].forEach(function (nombre) {
    columna(nombre).setNumberFormat('"$"#,##0');
  });
  columna('Registrado').setNumberFormat('dd/mm/yyyy hh:mm');

  validarLista_(columna('Fuente'), FUENTES);
  validarLista_(columna('Categoría'), CATEGORIAS);
  validarRango_(columna('Concepto'), conceptos.getRange('A2:A200'));
  validarLista_(columna('Estado'), ESTADOS);

  hoja.setFrozenRows(1);
  hoja.autoResizeColumns(1, COLUMNAS_GASTOS.length);
  return '• "' + HOJA_GASTOS + '" creada con ' + COLUMNAS_GASTOS.length + ' columnas.';
}

/**
 * Reescribe la tabla de ajustes (J:K) de "Conceptos" con los valores de CONFIGURACION_INICIAL.
 * Úsala cuando cambien las condiciones (por ejemplo, el cashback). No toca conceptos ni reglas.
 */
function actualizarAjustes() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_CONCEPTOS);
  if (!hoja) {
    throw new Error('No existe la pestaña "' + HOJA_CONCEPTOS + '". Ejecuta primero configurarPestanas.');
  }
  hoja.getRange('J1:K50').clear();
  escribirAjustes_(hoja);
  hoja.autoResizeColumns(10, 2);
  Logger.log('Ajustes actualizados: ' + CONFIGURACION_INICIAL.length + ' filas.');
}

function escribirAjustes_(hoja) {
  const filas = CONFIGURACION_INICIAL.map(function (a) { return [a[0], a[1]]; });
  escribirTabla_(hoja, 1, 10, ['Ajuste', 'Valor'], filas);
  CONFIGURACION_INICIAL.forEach(function (a, i) {
    hoja.getRange(i + 2, 11).setNumberFormat(a[2]);
  });
}

function escribirTabla_(hoja, fila, columna, encabezados, filas) {
  hoja.getRange(fila, columna, 1, encabezados.length)
    .setValues([encabezados])
    .setFontWeight('bold')
    .setBackground('#1f4e78')
    .setFontColor('#ffffff');
  if (filas.length) {
    hoja.getRange(fila + 1, columna, filas.length, encabezados.length).setValues(filas);
  }
}

function validarLista_(rango, opciones) {
  rango.setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(opciones, true).setAllowInvalid(false).build()
  );
}

function validarRango_(rango, origen) {
  rango.setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(origen, true).setAllowInvalid(false).build()
  );
}
