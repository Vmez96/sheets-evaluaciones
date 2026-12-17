/**
 * @OnlyCurrentDoc
 * @ScriptPermission https://www.googleapis.com/auth/spreadsheets
 * @ScriptPermission https://www.googleapis.com/auth/drive
 * @ScriptPermission https://www.googleapis.com/auth/script.external_requests
 * 
 * SISTEMA INTEGRADO DE EVALUACIONES
 * - Procesamiento automático de formularios
 * - Dashboard web con API
 * - Generación automática de PDFs
 * Otros archivos: Regeneracion.js (menú: regenerar/por fila), Export.js (ExportPDF).
 */

// --- CONFIGURACIÓN GLOBAL UNIFICADA ---
const CARPETA_PDFS = 'Evaluaciones PDF Generadas';
const HOJA_PLANTILLA_NOMBRE = 'REPORTE';
const HOJA_CONSOLIDADO_NOMBRE = 'CONSOLIDADO';

// Configuración unificada para ambos sistemas
const CONFIG = {
  SPREADSHEET_ID: SpreadsheetApp.getActiveSpreadsheet().getId(),
  SHEET_NAME: HOJA_CONSOLIDADO_NOMBRE,
  CACHE_DURATION: 300,
  MAX_ROWS_LIMIT: 10000,

  COLUMNS: {
    DATE: 'FECHA',
    NOMINA: 'SELECCIONE NOMINA DEL EMPLEADO',
    EMPLOYEE: 'NOMBRE DEL EMPLEADO A EVALUAR',
    CARGO: 'CARGO DEL EMPLEADO A EVALUAR',
    EVALUATOR: 'Nombre Evaluador',
    CARGO_EVALUADOR: 'Cargo Evaluador',
    COMMENTS: 'Comentarios',
    EVALUATOR_EMAIL: 'Dirección de correo electrónico',
    URL_PDF: 'URL PDF'
  },

  PERFORMANCE_RANGES: {
    DEFICIENTE: { min: 0, max: 50, color: '#F4CCCC' },
    ACEPTABLE: { min: 51, max: 75, color: '#FFE599' },
    BUENO: { min: 76, max: 100, color: '#D9EAD3' },
    EXCELENTE: { min: 101, max: 999, color: '#B6D7A8' }
  }
};

// Columnas de resultado (1-based). Son solo el respaldo (AK, AL, AM): normalmente se
// ubican por encabezado con obtenerColumnasResultado(), así agregar preguntas al Form
// ya no las desplaza.
const COLUMNAS = {
  PUNTUACION_TOTAL: 37,
  URL_PDF: 38,
  CRITERIO: 39
};

const ENCABEZADOS_RESULTADOS = {
  PUNTUACION_TOTAL: ['PUNTAJE TOTAL', 'PUNTUACION TOTAL', 'PUNTUACION', 'PUNTAJE'],
  URL_PDF: ['URL PDF'],
  CRITERIO: ['CRITERIO']
};

/**
 * Devuelve las columnas (1-based) de puntaje, URL del PDF y criterio, buscándolas
 * por encabezado (sin tildes ni mayúsculas). Si un encabezado no existe, usa COLUMNAS.
 */
function obtenerColumnasResultado(headers) {
  const normalizados = headers.map(normalizarEncabezado);
  const resultado = {};
  Object.keys(COLUMNAS).forEach(clave => {
    const indice = ENCABEZADOS_RESULTADOS[clave]
      .map(alias => normalizados.indexOf(normalizarEncabezado(alias)))
      .find(i => i >= 0);
    resultado[clave] = indice !== undefined ? indice + 1 : COLUMNAS[clave];
  });
  return resultado;
}

// Encabezados aceptados (comparados sin tildes ni mayúsculas) para las preguntas
// nuevas del formulario. Si el título real difiere, agregarlo aquí.
const ENCABEZADOS_FECHAS_CONTRATO = {
  INGRESO: ['FECHA DE INGRESO', 'FECHA INGRESO'],
  VENCIMIENTO: [
    'FECHA DE VENCIMIENTO DEL CONTRATO',
    'FECHA VENCIMIENTO DEL CONTRATO',
    'FECHA DE VENCIMIENTO',
    'FECHA VENCIMIENTO'
  ]
};

// Configuración de criterios (codigo.gs)
const CRITERIOS = CONFIG.PERFORMANCE_RANGES;

// --- CONTROL DE ACCESO ---
/**
 * Correos autorizados, guardados en Propiedades del script (clave ALLOWED_USERS,
 * separados por coma). Si la propiedad no existe o está vacía, nadie tiene acceso.
 */
function obtenerUsuariosPermitidos_() {
  const valor = PropertiesService.getScriptProperties().getProperty('ALLOWED_USERS') || '';
  return valor.split(',').map(c => c.trim().toLowerCase()).filter(Boolean);
}

function usuarioAutorizado_() {
  const email = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  return email !== '' && obtenerUsuariosPermitidos_().includes(email);
}

/** Lanza error si el usuario no está autorizado. Se usa en las funciones llamadas por google.script.run. */
function exigirAcceso_() {
  if (!usuarioAutorizado_()) {
    throw new Error('Acceso no autorizado');
  }
}

// --- FUNCIÓN PRINCIPAL PARA DASHBOARD WEB ---
/**
 * Sirve el archivo HTML principal de la aplicación web.
 */
function doGet(e) {
  try {
    if (!usuarioAutorizado_()) {
      console.warn('Intento de acceso no autorizado al dashboard');
      return HtmlService.createHtmlOutput('<h1>Acceso no autorizado</h1>')
        .setTitle('Error de Acceso');
    }

    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Dashboard de Evaluaciones de Desempeño')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);

  } catch (error) {
    console.error('Error en doGet:', error);
    return HtmlService.createHtmlOutput('<h1>Error del servidor</h1>')
      .setTitle('Error');
  }
}

// --- CLASES PARA MANEJO DE DATOS Y CACHÉ ---
class CacheManager {
  static get(key) {
    try {
      const cache = CacheService.getScriptCache();
      const cached = cache.get(key);
      return cached ? JSON.parse(cached) : null;
    } catch (error) {
      console.warn(`Error al obtener caché para ${key}:`, error);
      return null;
    }
  }

  static set(key, data, duration = CONFIG.CACHE_DURATION) {
    try {
      const cache = CacheService.getScriptCache();
      cache.put(key, JSON.stringify(data), duration);
    } catch (error) {
      console.warn(`Error al guardar caché para ${key}:`, error);
    }
  }

  static invalidate() {
    try {
      const cache = CacheService.getScriptCache();
      cache.put('last_update', new Date().getTime().toString(), CONFIG.CACHE_DURATION);
    } catch (error) {
      console.warn('Error al invalidar caché:', error);
    }
  }
}

class DataValidator {
  static validateFilters(filters) {
    const errors = [];

    if (!filters || typeof filters !== 'object') {
      errors.push('Los filtros deben ser un objeto válido');
      return { valid: false, errors };
    }

    if (filters.year && filters.year !== 'Todos') {
      const year = parseInt(filters.year);
      if (isNaN(year) || year < 2020 || year > new Date().getFullYear() + 1) {
        errors.push('Año inválido');
      }
    }

    if (filters.month && filters.month !== 'Todos') {
      const month = parseInt(filters.month);
      if (isNaN(month) || month < 1 || month > 12) {
        errors.push('Mes inválido');
      }
    }

    if (filters.year === 'Todos' && filters.month !== 'Todos') {
      errors.push('Debe seleccionar un año específico para filtrar por mes');
    }

    if (filters.nomina && typeof filters.nomina !== 'string') {
      errors.push('Nómina debe ser un texto válido');
    }

    return { valid: errors.length === 0, errors };
  }

  static sanitizeString(str) {
    if (typeof str !== 'string') return str;
    return str.trim().replace(/[<>]/g, '');
  }

  static validatePdfUrl(url) {
    if (!url || typeof url !== 'string') return false;
    const urlString = url.toString().trim();
    return urlString.includes('drive.google.com') || 
           urlString.includes('docs.google.com') ||
           urlString.startsWith('https://');
  }
}

// --- FUNCIONES PARA EL DASHBOARD WEB ---

/**
 * Obtiene opciones de filtro para el dashboard.
 */
function getFilterOptions() {
  const startTime = new Date();

  try {
    exigirAcceso_();
    const cacheKey = 'filter_options';
    let cachedOptions = CacheManager.get(cacheKey);

    if (cachedOptions) {
      console.log(`Opciones de filtro obtenidas desde caché en ${new Date() - startTime}ms`);
      return cachedOptions;
    }

    const sheet = getSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { years: ['Todos'], months: [], nominas: ['Todos'], employees: ['Todos'] };
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

    const dateColIdx = headers.indexOf(CONFIG.COLUMNS.DATE);
    const nominaColIdx = headers.indexOf(CONFIG.COLUMNS.NOMINA);
    const employeeColIdx = headers.indexOf(CONFIG.COLUMNS.EMPLOYEE);

    const years = new Set();
    const nominas = new Set();
    const employees = new Set();

    data.forEach(row => {
      try {
        const dateValue = row[dateColIdx];
        if (dateValue) {
          const date = new Date(dateValue);
          if (!isNaN(date.getTime())) {
            years.add(date.getFullYear());
          }
        }

        const nomina = DataValidator.sanitizeString(row[nominaColIdx]);
        if (nomina) nominas.add(nomina);

        const employee = DataValidator.sanitizeString(row[employeeColIdx]);
        if (employee) employees.add(employee);

      } catch (rowError) {
        console.warn('Error procesando fila:', rowError);
      }
    });

    const options = {
      years: ['Todos', ...Array.from(years).sort((a, b) => b - a)],
      months: [
        { num: 'Todos', name: 'Todos' },
        { num: 1, name: 'Enero' }, { num: 2, name: 'Febrero' }, { num: 3, name: 'Marzo' },
        { num: 4, name: 'Abril' }, { num: 5, name: 'Mayo' }, { num: 6, name: 'Junio' },
        { num: 7, name: 'Julio' }, { num: 8, name: 'Agosto' }, { num: 9, name: 'Septiembre' },
        { num: 10, name: 'Octubre' }, { num: 11, name: 'Noviembre' }, { num: 12, name: 'Diciembre' }
      ],
      nominas: ['Todos', ...Array.from(nominas).sort()],
      employees: ['Todos', ...Array.from(employees).sort()]
    };

    CacheManager.set(cacheKey, options);

    console.log(`Opciones de filtro generadas en ${new Date() - startTime}ms`);
    return options;

  } catch (error) {
    console.error('Error en getFilterOptions:', error);
    return { error: `Error al obtener opciones de filtro: ${error.message}` };
  }
}

/**
 * Obtiene datos filtrados para el dashboard.
 */
function getFilteredEvaluationData(filters) {
  const startTime = new Date();

  try {
    exigirAcceso_();

    const validation = DataValidator.validateFilters(filters);
    if (!validation.valid) {
      return { error: `Filtros inválidos: ${validation.errors.join(', ')}` };
    }

    console.log('Consulta con filtros:', JSON.stringify(filters));

    const { year, month, nomina, employee } = filters;

    const cacheKey = `filtered_data_${JSON.stringify(filters)}`;
    let cachedResult = CacheManager.get(cacheKey);

    if (cachedResult) {
      console.log(`Datos filtrados obtenidos desde caché en ${new Date() - startTime}ms`);
      return cachedResult;
    }

    const sheet = getSheet();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();

    const dateColIdx = headers.indexOf(CONFIG.COLUMNS.DATE);
    const nominaColIdx = headers.indexOf(CONFIG.COLUMNS.NOMINA);
    const employeeColIdx = headers.indexOf(CONFIG.COLUMNS.EMPLOYEE);
    const pdfUrlColIdx = headers.indexOf(CONFIG.COLUMNS.URL_PDF);

    let filteredData = data.filter(row => {
      try {
        if (year && year !== 'Todos') {
          const dateValue = new Date(row[dateColIdx]);
          if (isNaN(dateValue.getTime()) || dateValue.getFullYear() != year) {
            return false;
          }
        }

        if (month && month !== 'Todos') {
          const dateValue = new Date(row[dateColIdx]);
          if (isNaN(dateValue.getTime()) || (dateValue.getMonth() + 1) != month) {
            return false;
          }
        }

        if (nomina && nomina !== 'Todos' && row[nominaColIdx] !== nomina) {
          return false;
        }

        if (employee && employee !== 'Todos' && row[employeeColIdx] !== employee) {
          return false;
        }

        return true;
      } catch (filterError) {
        console.warn('Error filtrando fila:', filterError);
        return false;
      }
    });

    if (filteredData.length === 0) {
      return [];
    }

    const questionHeaders = headers.filter(h => 
      h && h.toString().match(/^\s*\[\d+\.\s*/)
    ).sort((a, b) => {
      const aNum = parseInt(a.match(/\[(\d+)/)[1]);
      const bNum = parseInt(b.match(/\[(\d+)/)[1]);
      return aNum - bNum;
    });

    const jsonData = filteredData.map(row => {
      let evaluationObject = {};
      let totalScore = 0;
      let questionCount = 0;

      headers.forEach((header, index) => {
        let value = row[index];

        if (value instanceof Date && !isNaN(value.getTime())) {
          value = value.toISOString();
        }

        if (typeof value === 'string') {
          value = DataValidator.sanitizeString(value);
        }

        evaluationObject[header] = value;

        if (questionHeaders.includes(header)) {
          const score = parseFloat(value);
          if (!isNaN(score) && score >= 0) {
            totalScore += score;
            questionCount++;
          }
        }
      });

      evaluationObject['Puntaje Promedio'] = questionCount > 0 ? 
        parseFloat((totalScore / questionCount).toFixed(2)) : 0;
      evaluationObject['Puntuación Total'] = totalScore;
      evaluationObject['Clasificación'] = getPerformanceClassification(totalScore);

      // Validar URL PDF si existe
      if (pdfUrlColIdx >= 0 && evaluationObject[CONFIG.COLUMNS.URL_PDF]) {
        const isValidPdf = DataValidator.validatePdfUrl(evaluationObject[CONFIG.COLUMNS.URL_PDF]);
        evaluationObject['PDF_VALID'] = isValidPdf;
      } else {
        evaluationObject['PDF_VALID'] = false;
      }

      return evaluationObject;
    });

    CacheManager.set(cacheKey, jsonData, 180);

    console.log(`Consulta completada en ${new Date() - startTime}ms. Resultados: ${jsonData.length}`);
    return jsonData;

  } catch (error) {
    console.error('Error en getFilteredEvaluationData:', error);
    return { error: `Error en el servidor: ${error.message}` };
  }
}

function getPerformanceClassification(score) {
  for (const [classification, range] of Object.entries(CONFIG.PERFORMANCE_RANGES)) {
    if (score >= range.min && score <= range.max) {
      return classification;
    }
  }
  return 'NO_CLASIFICADO';
}

function getSheet() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);

    if (!sheet) {
      throw new Error(`No se encontró la hoja '${CONFIG.SHEET_NAME}'`);
    }

    return sheet;
  } catch (error) {
    console.error('Error al acceder a la hoja:', error);
    throw new Error(`Error de acceso a la hoja de datos: ${error.message}`);
  }
}

// --- PROCESAMIENTO AUTOMÁTICO DE FORMULARIOS (codigo.gs) ---

/**
 * Se ejecuta al abrir la hoja de cálculo para crear un menú personalizado.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ Reportes y Evaluaciones')
    .addItem('📊 Generar Reporte Personalizado', 'abrirDialogoDeReporte')
    .addSeparator()
    .addItem('📄 Generar PDF de Fila Seleccionada', 'generarPdfFilaSeleccionada')
    .addSeparator()
    .addItem('🔄 Regenerar PDFs (Últimos 3 Días)', 'iniciarRegeneracionPdfs')
    .addToUi();
}


/**
 * Se ejecuta con el envío de un formulario para procesar la respuesta,
 * calcular una puntuación y generar un PDF.
 */
function procesarRespuestaDeFormulario(e) {
  try {
    logInfo('Iniciando procesamiento de respuesta de formulario', { fila: e.range.getRow() });

    const hojaRespuestas = e.range.getSheet();
    const filaActual = e.range.getRow();
    const datosFormulario = e.values;

    // Ignora las ediciones en hojas específicas
    if (esHojaExcluida(hojaRespuestas.getName())) {
      logInfo('Hoja excluida del procesamiento', { hoja: hojaRespuestas.getName() });
      return;
    }

    const headers = obtenerHeaders(hojaRespuestas);
    const columnas = obtenerColumnasResultado(headers);
    const datosMapeados = mapearDatosFormulario(headers, datosFormulario);

    // Validar datos de entrada
    validarDatosFormulario(datosMapeados);

    const puntuacionTotal = calcularPuntuacionTotal(headers, datosFormulario);
    const criterio = obtenerCriterio(puntuacionTotal);

    // Actualizar hoja con resultados
    actualizarResultadosEnHoja(hojaRespuestas, filaActual, puntuacionTotal, criterio);

    // Generar PDF
    const urlPdf = generarPdf(datosMapeados, puntuacionTotal);
    hojaRespuestas.getRange(filaActual, columnas.URL_PDF).setValue(urlPdf);

    logInfo('Respuesta procesada exitosamente', { 
      fila: filaActual, 
      puntuacion: puntuacionTotal, 
      criterio: criterio 
    });

  } catch (error) {
    manejarError(error, 'procesarRespuestaDeFormulario', e.range.getRow());
  }
}

/**
 * Genera un PDF a partir de la hoja de plantilla con manejo robusto de errores.
 */
function generarPdf(datos, puntuacionTotal) {
  logInfo('Iniciando generación de PDF');

  const hojaPlantilla = validarHojaPlantilla();
  const nombreArchivoTemporal = `Temp_Reporte_${new Date().getTime()}`;

  let spreadsheetTemporal = null;
  let idTemporal = null;

  try {
    // Crear spreadsheet temporal
    spreadsheetTemporal = SpreadsheetApp.create(nombreArchivoTemporal);
    idTemporal = spreadsheetTemporal.getId();

    const hojaDefault = spreadsheetTemporal.getSheets()[0];
    const hojaCopia = hojaPlantilla.copyTo(spreadsheetTemporal);

    configurarHojaCopia(hojaCopia, spreadsheetTemporal, hojaDefault);

    // Aplicar reemplazos en la plantilla
    aplicarReemplazosEnPlantilla(hojaCopia, datos, puntuacionTotal);

    SpreadsheetApp.flush();

    // Crear y guardar PDF
    const pdfBlob = spreadsheetTemporal.getBlob().getAs('application/pdf');
    const nombreArchivo = generarNombreArchivoPdf(datos['NOMBRE DEL EMPLEADO A EVALUAR']);

    const carpetaDestino = obtenerOCrearCarpetaPdfs();
    const archivoPdf = carpetaDestino.createFile(pdfBlob).setName(nombreArchivo);

    logInfo('PDF generado exitosamente', { url: archivoPdf.getUrl() });
    return archivoPdf.getUrl();

  } finally {
    // Limpiar recursos temporales
    if (idTemporal) {
      try {
        DriveApp.getFileById(idTemporal).setTrashed(true);
        logInfo('Archivo temporal eliminado', { id: idTemporal });
      } catch (cleanupError) {
        logError('Error al eliminar archivo temporal', cleanupError, { id: idTemporal });
      }
    }
  }
}

/**
 * Mapea headers con datos del formulario para facilitar el acceso.
 */
function mapearDatosFormulario(headers, datosFormulario) {
  return headers.reduce((obj, header, i) => {
    obj[header] = datosFormulario[i];
    return obj;
  }, {});
}

/**
 * Calcula la puntuación total sumando las columnas de evaluación.
 */
function calcularPuntuacionTotal(headers, datosFormulario) {
  return headers.reduce((total, header, index) => {
    if (header.toString().match(/^\s*\[\d+\.\s*/)) {
      const puntaje = parseInt(datosFormulario[index], 10);
      return total + (isNaN(puntaje) ? 0 : puntaje);
    }
    return total;
  }, 0);
}

/**
 * Determina el criterio de evaluación basado en la puntuación.
 */
function obtenerCriterio(puntuacion) {
  for (const [criterio, config] of Object.entries(CRITERIOS)) {
    if (puntuacion >= config.min && puntuacion <= config.max) {
      return criterio;
    }
  }
  return 'DEFICIENTE'; // Fallback
}

/**
 * Obtiene los headers de una hoja de forma segura.
 */
function obtenerHeaders(hoja) {
  return hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
}

/**
 * Verifica si una hoja debe ser excluida del procesamiento.
 */
function esHojaExcluida(nombreHoja) {
  const hojasExcluidas = [HOJA_CONSOLIDADO_NOMBRE, HOJA_PLANTILLA_NOMBRE];
  return hojasExcluidas.includes(nombreHoja) || nombreHoja.startsWith('Reporte_');
}

/**
 * Actualiza los resultados calculados en la hoja de respuestas.
 */
function actualizarResultadosEnHoja(hoja, fila, puntuacion, criterio) {
  const columnas = obtenerColumnasResultado(obtenerHeaders(hoja));
  hoja.getRange(fila, columnas.PUNTUACION_TOTAL).setValue(puntuacion);
  hoja.getRange(fila, columnas.CRITERIO).setValue(criterio);
}

/**
 * Valida que la hoja de plantilla existe y es accesible.
 */
function validarHojaPlantilla() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const hojaPlantilla = spreadsheet.getSheetByName(HOJA_PLANTILLA_NOMBRE);

  if (!hojaPlantilla) {
    throw new Error(`❌ Hoja de plantilla "${HOJA_PLANTILLA_NOMBRE}" no encontrada. Verifique que existe y tiene el nombre correcto.`);
  }

  return hojaPlantilla;
}

/**
 * Valida que los datos del formulario contengan los campos requeridos.
 */
function validarDatosFormulario(datos) {
  const CAMPOS_REQUERIDOS = [
    'NOMBRE DEL EMPLEADO A EVALUAR',
    'CARGO DEL EMPLEADO A EVALUAR',
    'SELECCIONE NOMINA DEL EMPLEADO'
  ];

  const errores = [];

  CAMPOS_REQUERIDOS.forEach(campo => {
    if (!datos[campo] || datos[campo].toString().trim() === '') {
      errores.push(`Campo requerido faltante: ${campo}`);
    }
  });

  if (errores.length > 0) {
    throw new Error(`Errores de validación:\n${errores.join('\n')}`);
  }
}

/**
 * Configura la hoja copiada en el spreadsheet temporal.
 */
function configurarHojaCopia(hojaCopia, spreadsheetTemporal, hojaDefault) {
  hojaCopia.setName(HOJA_PLANTILLA_NOMBRE);
  hojaCopia.showSheet(); // Solución para hojas ocultas
  spreadsheetTemporal.deleteSheet(hojaDefault);
}

/**
 * Aplica todos los reemplazos de marcadores en la plantilla.
 */
function aplicarReemplazosEnPlantilla(hojaCopia, datos, puntuacionTotal) {
  const reemplazos = construirMapaReemplazos(datos, puntuacionTotal);
  const rangoDatos = hojaCopia.getDataRange();

  // Aplicar reemplazos principales
  for (const [marcador, valor] of Object.entries(reemplazos)) {
    rangoDatos.createTextFinder(marcador).replaceAllWith(valor || '');
  }

  // Aplicar reemplazos de competencias (C1-C24)
  aplicarReemplazosCompetencias(rangoDatos, datos);
}

/**
 * Construye el mapa de reemplazos para la plantilla.
 */
function construirMapaReemplazos(datos, puntuacionTotal) {
  return {
    '{{NOMBRE_EMPLEADO}}': datos['NOMBRE DEL EMPLEADO A EVALUAR'],
    '{{NOMINA}}': datos['SELECCIONE NOMINA DEL EMPLEADO'],
    '{{CARGO}}': datos['CARGO DEL EMPLEADO A EVALUAR'],
    '{{PERIODO}}': datos['Periodo Evaluado'],
    '{{FECHA_INGRESO}}': formatearFechaOpcional(
      obtenerValorPorEncabezado(datos, ENCABEZADOS_FECHAS_CONTRATO.INGRESO)),
    '{{FECHA_VENCIMIENTO}}': formatearFechaOpcional(
      obtenerValorPorEncabezado(datos, ENCABEZADOS_FECHAS_CONTRATO.VENCIMIENTO)),
    '{{COMENTARIOS}}': datos['Comentarios'],
    '{{NOMBRE_EVALUADOR}}': datos['Nombre Evaluador'],
    '{{CARGO_EVALUADOR}}': datos['Cargo Evaluador'] || 'No disponible',
    '{{CORREO_EVALUADOR}}': datos['Dirección de correo electrónico'] || 'No disponible',
    '{{PUNTUACION_TOTAL}}': puntuacionTotal,
    '{{CRITERIO}}': obtenerCriterio(puntuacionTotal),
    '{{FECHA}}': formatearFecha(datos['FECHA'])
  };
}

/**
 * Aplica reemplazos específicos para competencias numeradas.
 */
function aplicarReemplazosCompetencias(rangoDatos, datos) {
  for (let i = 1; i <= 24; i++) {
    const marcadorCompetencia = `{{C${i}}}`;
    const headerCompetencia = Object.keys(datos).find(h => h.includes(`[${i}.`));
    const valorCompetencia = headerCompetencia ? datos[headerCompetencia] : '';
    rangoDatos.createTextFinder(marcadorCompetencia).replaceAllWith(valorCompetencia);
  }
}

/**
 * Genera un nombre único para el archivo PDF.
 */
function generarNombreArchivoPdf(nombreEmpleado) {
  const timestamp = new Date().toISOString().slice(0, 16).replace(/[-:]/g, '');
  return `Evaluacion_${nombreEmpleado}_${timestamp}.pdf`;
}

/**
 * Obtiene o crea la carpeta de destino para PDFs.
 */
function obtenerOCrearCarpetaPdfs() {
  const carpetas = DriveApp.getFoldersByName(CARPETA_PDFS);
  return carpetas.hasNext() ? carpetas.next() : DriveApp.createFolder(CARPETA_PDFS);
}

/**
 * Formatea un valor de fecha a un texto legible en español.
 */
function formatearFecha(fechaInput) {
  let fecha;

  if (fechaInput instanceof Date) {
    fecha = fechaInput;
  } else if (typeof fechaInput === 'string' && fechaInput.includes('/')) {
    fecha = parsearFechaString(fechaInput);
  } else {
    fecha = new Date(fechaInput);
  }

  if (fecha && !isNaN(fecha.getTime())) {
    return formatearFechaEspanol(fecha);
  } else {
    return 'Fecha inválida';
  }
}

/**
 * Normaliza un encabezado para comparar: sin tildes, mayúsculas y espacios simples.
 */
function normalizarEncabezado(texto) {
  return String(texto === null || texto === undefined ? '' : texto)
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toUpperCase().replace(/\s+/g, ' ').trim();
}

/**
 * Busca en `datos` (objeto encabezado -> valor) el primer encabezado que coincida
 * con alguno de los alias. Devuelve '' si no existe.
 */
function obtenerValorPorEncabezado(datos, alias) {
  const buscados = alias.map(normalizarEncabezado);
  const clave = Object.keys(datos).find(h => buscados.includes(normalizarEncabezado(h)));
  if (clave === undefined) {
    console.warn('Encabezado no encontrado: ' + alias[0]);
    return '';
  }
  return datos[clave];
}

/**
 * Igual que formatearFecha, pero devuelve 'No disponible' si el valor está vacío.
 */
function formatearFechaOpcional(valor) {
  if (valor === null || valor === undefined || String(valor).trim() === '') {
    return 'No disponible';
  }
  return formatearFecha(valor);
}

/**
 * Parsea una fecha en formato string DD/MM/YYYY.
 */
function parsearFechaString(fechaString) {
  const partes = fechaString.split(' ')[0].split('/');
  if (partes.length === 3) {
    return new Date(partes[2], parseInt(partes[1], 10) - 1, parseInt(partes[0], 10));
  }
  return new Date(fechaString);
}

/**
 * Formatea una fecha al formato español.
 */
function formatearFechaEspanol(fecha) {
  const mesesEnEspanol = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
  ];

  const dia = fecha.getDate();
  const mesIndex = fecha.getMonth();
  const anio = fecha.getFullYear();

  return `${dia} de ${mesesEnEspanol[mesIndex]} de ${anio}`;
}

// --- SISTEMA DE LOGGING Y MANEJO DE ERRORES ---

/**
 * Registra información con timestamp estructurado.
 */
function logInfo(mensaje, datos = null) {
  const timestamp = new Date().toISOString();
  const logMessage = `[${timestamp}] INFO: ${mensaje}`;
  Logger.log(datos ? `${logMessage}\nDatos: ${JSON.stringify(datos)}` : logMessage);
}

/**
 * Registra errores con contexto adicional.
 */
function logError(mensaje, error = null, contexto = null) {
  const timestamp = new Date().toISOString();
  let logMessage = `[${timestamp}] ERROR: ${mensaje}`;

  if (error) {
    logMessage += `\nError: ${error.message}\nStack: ${error.stack}`;
  }

  if (contexto) {
    logMessage += `\nContexto: ${JSON.stringify(contexto)}`;
  }

  Logger.log(logMessage);
}

/**
 * Maneja errores de forma centralizada con logging y notificación al usuario.
 */
function manejarError(error, funcion, contexto = null) {
  const mensajeError = `Error en ${funcion}: ${error.message}`;
  logError(mensajeError, error, contexto);

  // Notificar al usuario con mensaje corto
  SpreadsheetApp.getActiveSpreadsheet().toast(
    `❌ ${mensajeError.substring(0, 150)}`, 
    'Error', 
    10
  );
}

// --- NUEVA SECCIÓN DE REPORTES ---

/**
 * Obtiene los valores únicos de la hoja CONSOLIDADO para poblar los filtros del reporte.
 */
function obtenerDatosParaFiltros() {
  const hojaConsolidado = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_CONSOLIDADO_NOMBRE);
  if (!hojaConsolidado) return { nominas: [], anios: [], meses: [] };

  const datos = hojaConsolidado.getDataRange().getValues();
  const headers = datos.shift();
  const colFechaIndex = headers.indexOf('FECHA');
  const colNominaIndex = headers.indexOf('SELECCIONE NOMINA DEL EMPLEADO');

  const nominasUnicas = new Set();
  const aniosUnicos = new Set();
  const mesesUnicos = new Set();
  const mesesEnEspanol = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

  datos.forEach(fila => {
    if (fila[colNominaIndex]) nominasUnicas.add(fila[colNominaIndex]);
    if (fila[colFechaIndex]) {
      const fecha = new Date(fila[colFechaIndex]);
      if (!isNaN(fecha.getTime())) {
        aniosUnicos.add(fecha.getFullYear());
        mesesUnicos.add(mesesEnEspanol[fecha.getMonth()]);
      }
    }
  });

  return {
    nominas: Array.from(nominasUnicas).sort(),
    anios: Array.from(aniosUnicos).sort((a,b) => b - a), // Años descendente
    meses: mesesEnEspanol.filter(mes => mesesUnicos.has(mes))
  };
}


/**
 * Muestra un diálogo HTML con filtros seleccionables para generar el reporte.
 */
function abrirDialogoDeReporte() {
  const { nominas, anios, meses } = obtenerDatosParaFiltros();
  
  let nominasOptions = nominas.map(n => `<option value="${n}">${n}</option>`).join('');
  let aniosOptions = anios.map(a => `<option value="${a}">${a}</option>`).join('');
  let mesesOptions = meses.map(m => `<option value="${m}">${m}</option>`).join('');

  const html = `
    <!DOCTYPE html>
    <html>
      <head>
        <base target="_top">
        <style>
          body { font-family: 'Roboto', Arial, sans-serif; margin: 0; background-color: #f8f9fa; }
          .container { padding: 20px; }
          .form-group { margin-bottom: 20px; }
          label { display: block; margin-bottom: 8px; font-weight: 500; color: #343a40; font-size: 14px; }
          select, input { width: 100%; padding: 10px; border-radius: 5px; border: 1px solid #ced4da; box-sizing: border-box; background-color: white; font-size: 14px;}
          .checkbox-container { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-top: 10px; }
          .checkbox-group { display: flex; align-items: center; }
          .checkbox-group input { width: auto; margin-right: 8px; }
          .checkbox-group label { font-weight: normal; margin: 0; }
          .btn-container { text-align: right; margin-top: 25px; }
          button { background-color: #007bff; color: white; padding: 10px 20px; border: none; border-radius: 5px; cursor: pointer; font-size: 16px; transition: background-color 0.2s; }
          button:hover { background-color: #0056b3; }
          #loader { display: none; text-align: center; margin-top: 15px; color: #007bff; }
        </style>
      </head>
      <body>
        <div class="container">
          <div class="form-group">
            <label for="anio">Año</label>
            <select id="anio">${aniosOptions}</select>
          </div>
          <div class="form-group">
            <label for="mes">Mes</label>
            <select id="mes">${mesesOptions}</select>
          </div>
          <div class="form-group">
            <label for="nomina">Nómina</label>
            <select id="nomina">
              <option value="TODAS">TODAS</option>
              ${nominasOptions}
            </select>
          </div>
          <div class="form-group">
            <label>Criterios de Evaluación</label>
            <div class="checkbox-container">
              <div class="checkbox-group"><input type="checkbox" id="todos" name="criterio" value="TODOS" checked onchange="toggleCriterios(this)"><label for="todos">TODOS</label></div>
              <div class="checkbox-group"><input type="checkbox" id="deficiente" name="criterio" value="DEFICIENTE"><label for="deficiente">DEFICIENTE</label></div>
              <div class="checkbox-group"><input type="checkbox" id="aceptable" name="criterio" value="ACEPTABLE"><label for="aceptable">ACEPTABLE</label></div>
              <div class="checkbox-group"><input type="checkbox" id="bueno" name="criterio" value="BUENO"><label for="bueno">BUENO</label></div>
              <div class="checkbox-group"><input type="checkbox" id="excelente" name="criterio" value="EXCELENTE"><label for="excelente">EXCELENTE</label></div>
            </div>
          </div>
          <div class="btn-container">
            <button onclick="enviarFiltros()">Generar Reporte</button>
          </div>
          <div id="loader"><p>Generando reporte...</p></div>
        </div>
        <script>
          function toggleCriterios(source) {
            let checkboxes = document.querySelectorAll('input[name="criterio"]');
            checkboxes.forEach((cb, index) => {
              if (index > 0) { // No afectar al checkbox "TODOS"
                cb.checked = false;
                cb.disabled = source.checked;
              }
            });
          }
          function enviarFiltros() {
            document.querySelector('button').disabled = true;
            document.getElementById('loader').style.display = 'block';
            
            const anio = document.getElementById('anio').value;
            const mes = document.getElementById('mes').value;
            const nomina = document.getElementById('nomina').value;
            let criteriosSeleccionados = [];

            if (document.getElementById('todos').checked) {
              criteriosSeleccionados.push('TODOS');
            } else {
              document.querySelectorAll('input[name="criterio"]:checked').forEach(c => {
                if (c.value !== 'TODOS') criteriosSeleccionados.push(c.value);
              });
            }

            if (criteriosSeleccionados.length === 0) {
              alert('Debes seleccionar al menos un criterio de evaluación.');
              document.querySelector('button').disabled = false;
              document.getElementById('loader').style.display = 'none';
              return;
            }
            const filtros = { anio, mes, nomina, criterios: criteriosSeleccionados.join(',') };
            google.script.run
              .withSuccessHandler(() => google.script.host.close())
              .withFailureHandler(err => {
                alert('Error: ' + err.message);
                google.script.host.close();
               })
              .generarReportePersonalizado(filtros);
          }
        </script>
      </body>
    </html>
  `;
  const output = HtmlService.createHtmlOutput(html).setWidth(400).setHeight(450);
  SpreadsheetApp.getUi().showModalDialog(output, 'Configurar Reporte Personalizado');
}


/**
 * Genera un reporte personalizado filtrando y coloreando datos de la hoja CONSOLIDADO.
 * @param {object} filtros Objeto con los filtros seleccionados por el usuario.
 */
function generarReportePersonalizado(filtros) {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  try {
    const anioSeleccionado = filtros.anio;
    const mesSeleccionado = filtros.mes.toLowerCase();
    const nominaTexto = filtros.nomina.toUpperCase();
    const criteriosTexto = filtros.criterios.toUpperCase();

    // LEER Y PROCESAR DATOS DE CONSOLIDADO
    const hojaConsolidado = spreadsheet.getSheetByName(HOJA_CONSOLIDADO_NOMBRE);
    if (!hojaConsolidado) throw new Error(`No se encontró la hoja "${HOJA_CONSOLIDADO_NOMBRE}".`);

    const datosCompletos = hojaConsolidado.getDataRange().getValues();
    const headersOriginales = datosCompletos.shift();

    // --- INICIO DE CAMBIOS PARA REPORTE PERSONALIZADO ---

    // 1. Definir las columnas deseadas y sus encabezados para el nuevo reporte.
    const headersReporte = [
      'FECHA', 'SELECCIONE NOMINA DEL EMPLEADO', 'NOMBRE DEL EMPLEADO A EVALUAR',
      'Periodo Evaluado','PUNTUACION TOTAL', 'CRITERIO', 'URL PDF', 'Comentarios'
    ];
    
    // 2. Mapear los índices de las columnas que necesitamos desde la hoja original.
    const columnasResultado = obtenerColumnasResultado(headersOriginales);
    const indicesNecesarios = {
      fecha: headersOriginales.indexOf('FECHA'),
      nomina: headersOriginales.indexOf('SELECCIONE NOMINA DEL EMPLEADO'),
      nombre: headersOriginales.indexOf('NOMBRE DEL EMPLEADO A EVALUAR'),
      periodo: headersOriginales.indexOf('Periodo Evaluado'),
      comentarios: headersOriginales.indexOf('Comentarios'),
      puntuacion: columnasResultado.PUNTUACION_TOTAL - 1,
      urlPdf: columnasResultado.URL_PDF - 1,
      criterio: columnasResultado.CRITERIO - 1
    };
    
    const mesesEnEspanol = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
    
    // 3. FILTRAR DATOS (lógica existente)
    const datosFiltrados = datosCompletos.filter(fila => {
      const fecha = new Date(fila[indicesNecesarios.fecha]);
      if (isNaN(fecha.getTime())) return false;

      const anioFila = fecha.getFullYear().toString();
      const mesFila = mesesEnEspanol[fecha.getMonth()];
      if (anioFila !== anioSeleccionado || mesFila !== mesSeleccionado) return false;

      if (nominaTexto !== 'TODAS' && (fila[indicesNecesarios.nomina] || '').toUpperCase() !== nominaTexto) return false;

      const criterioFila = (fila[indicesNecesarios.criterio] || obtenerCriterio(fila[indicesNecesarios.puntuacion])).toUpperCase();
      if (criteriosTexto !== 'TODOS' && !criteriosTexto.split(',').map(c => c.trim()).includes(criterioFila)) return false;

      return true;
    });

    if (datosFiltrados.length === 0) {
      ui.alert('No se encontraron registros que coincidan con los filtros seleccionados.');
      return;
    }

    // 4. ORDENAR DATOS (por nómina y luego por puntuación descendente)
    datosFiltrados.sort((a, b) => {
      if (a[indicesNecesarios.nomina] < b[indicesNecesarios.nomina]) return -1;
      if (a[indicesNecesarios.nomina] > b[indicesNecesarios.nomina]) return 1;
      return b[indicesNecesarios.puntuacion] - a[indicesNecesarios.puntuacion];
    });

    // 5. CONSTRUIR EL CONJUNTO DE DATOS FINAL con solo las columnas seleccionadas
    const datosParaReporte = datosFiltrados.map(fila => [
      fila[indicesNecesarios.fecha],
      fila[indicesNecesarios.nomina],
      fila[indicesNecesarios.nombre],
      fila[indicesNecesarios.periodo],
      fila[indicesNecesarios.puntuacion],
      fila[indicesNecesarios.criterio] || obtenerCriterio(fila[indicesNecesarios.puntuacion]),
      fila[indicesNecesarios.urlPdf],
      fila[indicesNecesarios.comentarios]
    ]);

    // 6. CREAR HOJA NUEVA Y ESCRIBIR DATOS
    const nombreReporte = `Reporte_${mesSeleccionado}-${anioSeleccionado}_${nominaTexto}`.slice(0, 100);
    let hojaReporte = spreadsheet.getSheetByName(nombreReporte);
    if (hojaReporte) spreadsheet.deleteSheet(hojaReporte);
    
    hojaReporte = spreadsheet.insertSheet(nombreReporte, 0);
    hojaReporte.appendRow(headersReporte);
    hojaReporte.getRange(2, 1, datosParaReporte.length, headersReporte.length).setValues(datosParaReporte);
    
    // 7. APLICAR FORMATO AVANZADO
    // Formato de encabezado
    hojaReporte.getRange(1, 1, 1, headersReporte.length)
      .setBackground('#4a86e8') // Azul
      .setFontColor('white')
      .setFontWeight('bold');

    // Colores para Criterio y Grupos de Nómina
    const coloresCriterio = {
      'DEFICIENTE': '#F4CCCC', 'ACEPTABLE': '#FFE599', 'BUENO': '#D9EAD3', 'EXCELENTE': '#B6D7A8'
    };
    const coloresGrupo = ['#FFFFFF', '#f3f3f3']; // Blanco y Gris claro
    let nominaActual = '';
    let colorIndex = 0;
    const colNominaReporte = headersReporte.indexOf('SELECCIONE NOMINA DEL EMPLEADO') + 1;
    const colCriterioReporte = headersReporte.indexOf('CRITERIO') + 1;

    datosParaReporte.forEach((fila, index) => {
      const rowIndex = index + 2; // Fila actual en la hoja (empezando en 2)
      const nominaFila = fila[colNominaReporte - 1];

      if (nominaFila !== nominaActual) {
        nominaActual = nominaFila;
        colorIndex = (colorIndex + 1) % 2;
      }

      // Aplicar color de fondo al grupo
      hojaReporte.getRange(rowIndex, 1, 1, headersReporte.length).setBackground(coloresGrupo[colorIndex]);

      // Aplicar color específico a la celda de Criterio (sobrescribe el color de grupo)
      const criterio = (fila[colCriterioReporte - 1] || '').toUpperCase();
      if (coloresCriterio[criterio]) {
        hojaReporte.getRange(rowIndex, colCriterioReporte).setBackground(coloresCriterio[criterio]);
      }
    });

    hojaReporte.autoResizeColumns(1, headersReporte.length);
    spreadsheet.toast(`Se ha generado el reporte en la hoja "${nombreReporte}".`);

  } catch (error) {
    Logger.log(`Error al generar reporte: ${error.message}\n${error.stack}`);
    throw new Error(`Ocurrió un error al generar el reporte: ${error.message}`);
  }
}

