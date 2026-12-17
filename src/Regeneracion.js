/**
 * Regeneración de PDFs y PDF por fila seleccionada (opciones del menú).
 * Usa generarPdf, obtenerCriterio y formatearFecha de Código.js (única definición).
 */

function iniciarRegeneracionPdfs() {
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'Confirmar Regeneración Automática',
    'Se buscarán y generarán PDFs faltantes (incluyendo los que tuvieron error) para las evaluaciones entre el 15 y 17 de septiembre de 2025.\n\nEste proceso puede tardar varios minutos. ¿Deseas continuar?',
    ui.ButtonSet.YES_NO
  );

  if (confirm === ui.Button.YES) {
    ui.alert('Iniciando proceso. Esto puede tardar bastante. Recibirás una notificación al finalizar.');
    regenerarPdfsPorFecha();
  }
}

/**
 * Recorre todas las hojas de respuestas y genera PDFs para las filas que no lo tengan
 * o que tengan un error previo, dentro de un rango de fechas específico.
 */
function regenerarPdfsPorFecha() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const todasLasHojas = spreadsheet.getSheets();
  const hojasExcluidas = [HOJA_PLANTILLA_NOMBRE, 'CONSOLIDADO'];
  
  const fechaInicio = new Date('2025-09-15T00:00:00-05:00');
  const fechaFin = new Date('2025-09-17T23:59:59-05:00');

  let pdfsGenerados = 0;
  let hojasProcesadas = 0;

  todasLasHojas.forEach(hoja => {
    const nombreHoja = hoja.getName();
    if (hojasExcluidas.includes(nombreHoja) || nombreHoja.startsWith('Reporte_')) {
      return;
    }

    hojasProcesadas++;
    Logger.log(`Procesando hoja: "${nombreHoja}"`);

    const datos = hoja.getDataRange().getValues();
    if (datos.length < 2) return;
    
    const headers = datos.shift();
    const columnas = obtenerColumnasResultado(headers);
    const colUrlPdfIndex = columnas.URL_PDF - 1;
    const colFechaIndex = headers.indexOf('FECHA');

    if (colFechaIndex === -1) {
      Logger.log(`La hoja "${nombreHoja}" no tiene columna 'FECHA'. Se omitirá.`);
      return;
    }

    datos.forEach((fila, index) => {
      const filaActual = index + 2;
      const urlExistente = fila[colUrlPdfIndex];
      const valorFecha = fila[colFechaIndex];

      // --- LÓGICA MEJORADA ---
      // Se procesará la fila si la celda de URL está vacía O si contiene un mensaje de error.
      const necesitaGenerar = !urlExistente || (urlExistente && urlExistente.toString().toUpperCase().startsWith('ERROR:'));

      if (necesitaGenerar && valorFecha) {
        const fechaFila = new Date(valorFecha);
        if (!isNaN(fechaFila.getTime()) && fechaFila >= fechaInicio && fechaFila <= fechaFin) {
          try {
            const datosMapeados = headers.reduce((obj, header, i) => {
              obj[header] = fila[i];
              return obj;
            }, {});

            const puntuacionTotal = headers.reduce((total, header, hIndex) => {
              if (header.toString().match(/^\s*\[\d+\.\s*/)) {
                const puntaje = parseInt(fila[hIndex], 10);
                return total + (isNaN(puntaje) ? 0 : puntaje);
              }
              return total;
            }, 0);

            const criterio = obtenerCriterio(puntuacionTotal);
            const urlPdf = generarPdf(datosMapeados, puntuacionTotal);

            hoja.getRange(filaActual, columnas.PUNTUACION_TOTAL).setValue(puntuacionTotal);
            hoja.getRange(filaActual, columnas.URL_PDF).setValue(urlPdf);
            hoja.getRange(filaActual, columnas.CRITERIO).setValue(criterio);

            pdfsGenerados++;
            Logger.log(`PDF regenerado para la fila ${filaActual} de la hoja "${nombreHoja}".`);
          
          } catch (error) {
            Logger.log(`Error al procesar la fila ${filaActual} de la hoja "${nombreHoja}": ${error.message}`);
            hoja.getRange(filaActual, columnas.URL_PDF).setValue(`ERROR: ${error.message.substring(0, 200)}`);
          }
        }
      }
    });
  });

  ui.alert('Proceso de Regeneración Finalizado', `Se revisaron ${hojasProcesadas} hojas y se generaron ${pdfsGenerados} PDFs nuevos. Revisa los registros para más detalles.`, ui.ButtonSet.OK);
}

/**
 * Genera un PDF para la fila actualmente seleccionada en la hoja.
 * Se ejecuta desde el menú personalizado.
 */
function generarPdfFilaSeleccionada() {
  try {
    const ui = SpreadsheetApp.getUi();
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const hojaActiva = spreadsheet.getActiveSheet();
    
    // Validar que no estamos en hojas excluidas
    if (esHojaExcluida(hojaActiva.getName())) {
      ui.alert('⚠️ Hoja no válida', 
        `No se pueden generar PDFs desde la hoja "${hojaActiva.getName()}". Por favor, selecciona una fila en la hoja de respuestas.`, 
        ui.ButtonSet.OK);
      return;
    }
    
    // Obtener la fila activa
    const rangoActivo = hojaActiva.getActiveRange();
    if (!rangoActivo) {
      ui.alert('⚠️ Sin selección', 'Por favor, selecciona una celda en la fila que deseas procesar.', ui.ButtonSet.OK);
      return;
    }
    
    const filaSeleccionada = rangoActivo.getRow();
    
    // Validar que no sea la fila de headers
    if (filaSeleccionada === 1) {
      ui.alert('⚠️ Fila inválida', 'No puedes generar un PDF de la fila de encabezados. Selecciona una fila con datos.', ui.ButtonSet.OK);
      return;
    }
    
    logInfo('Generando PDF para fila seleccionada', { fila: filaSeleccionada, hoja: hojaActiva.getName() });
    
    // Extraer datos de la fila
    const headers = obtenerHeaders(hojaActiva);
    const columnas = obtenerColumnasResultado(headers);
    const datosFilaArray = hojaActiva.getRange(filaSeleccionada, 1, 1, hojaActiva.getLastColumn()).getValues()[0];
    
    // Mapear datos al formato esperado
    const datosMapeados = mapearDatosFormulario(headers, datosFilaArray);
    
    // Validar datos críticos
    try {
      validarDatosFormulario(datosMapeados);
    } catch (validationError) {
      ui.alert('⚠️ Datos incompletos', 
        `La fila seleccionada no contiene todos los datos requeridos:\n\n${validationError.message}`, 
        ui.ButtonSet.OK);
      return;
    }
    
    // Calcular o usar puntuación existente
    let puntuacionTotal = datosFilaArray[columnas.PUNTUACION_TOTAL - 1];
    
    if (!puntuacionTotal || puntuacionTotal === '') {
      puntuacionTotal = calcularPuntuacionTotal(headers, datosFilaArray);
      hojaActiva.getRange(filaSeleccionada, columnas.PUNTUACION_TOTAL).setValue(puntuacionTotal);
    }
    
    // Calcular o usar criterio existente
    let criterio = datosFilaArray[columnas.CRITERIO - 1];
    
    if (!criterio || criterio === '') {
      criterio = obtenerCriterio(puntuacionTotal);
      hojaActiva.getRange(filaSeleccionada, columnas.CRITERIO).setValue(criterio);
    }
    
    // Mostrar diálogo de confirmación
    const nombreEmpleado = datosMapeados['NOMBRE DEL EMPLEADO A EVALUAR'];
    const respuesta = ui.alert('🔄 Confirmar generación', 
      `¿Deseas generar el PDF de evaluación para:\n\n👤 ${nombreEmpleado}\n📊 Puntuación: ${puntuacionTotal}\n⭐ Criterio: ${criterio}\n\n¿Continuar?`, 
      ui.ButtonSet.YES_NO);
    
    if (respuesta !== ui.Button.YES) {
      ui.alert('❌ Cancelado', 'Generación de PDF cancelada por el usuario.', ui.ButtonSet.OK);
      return;
    }
    
    // Generar PDF
    spreadsheet.toast('⏳ Generando PDF...', 'En proceso', 5);
    const urlPdf = generarPdf(datosMapeados, puntuacionTotal);
    
    // Actualizar URL en la hoja
    hojaActiva.getRange(filaSeleccionada, columnas.URL_PDF).setValue(urlPdf);
    
    // Notificar éxito
    spreadsheet.toast('✅ PDF generado exitosamente', 'Completado', 5);
    ui.alert('✅ Éxito', 
      `PDF generado correctamente para ${nombreEmpleado}.\n\nLa URL se ha actualizado en la columna correspondiente.`, 
      ui.ButtonSet.OK);
    
    logInfo('PDF generado exitosamente desde fila seleccionada', { 
      fila: filaSeleccionada, 
      empleado: nombreEmpleado,
      url: urlPdf 
    });
    
  } catch (error) {
    manejarError(error, 'generarPdfFilaSeleccionada');
    SpreadsheetApp.getUi().alert('❌ Error', 
      `Ocurrió un error al generar el PDF:\n\n${error.message}\n\nRevisa los logs para más detalles.`, 
      SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

