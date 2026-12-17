function ExportPDF() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName('REPORTE-ANT');
    if (!sheet) {
      throw new Error("No se encontró la hoja 'REPORTE-ANT'.");
    }

    var range = sheet.getRange('A1:J44');

    // Constantes
    // ID de la carpeta de destino en Propiedades del script (clave EXPORT_FOLDER_ID).
    var EXPORT_FOLDER_ID = PropertiesService.getScriptProperties().getProperty('EXPORT_FOLDER_ID');
    if (!EXPORT_FOLDER_ID) {
      throw new Error("Falta la propiedad del script EXPORT_FOLDER_ID.");
    }
    var PDF_OPTIONS = {
      size: 'A4',
      portrait: true,
      fitw: true,
      top_margin: 0.5,
      bottom_margin: 0.5,
      left_margin: 0.5,
      right_margin: 0.5,
    };

    // Construir la URL de exportación
    var exportUrl = buildExportUrl(spreadsheet, sheet, range, PDF_OPTIONS);

    // Realizar la petición para pedir el PDF
    var response = UrlFetchApp.fetch(exportUrl, {
      muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
    });

    if (response.getResponseCode() !== 200) {
      throw new Error("Error al exportar el PDF: " + response.getContentText());
    }

    // Crear el PDF con el binario que devuelve la petición
    var fileName = sheet.getRange("B6").getValue();
    var blob = response.getBlob().setName("EVALUACION DE-" + fileName);
    var folder = DriveApp.getFolderById(EXPORT_FOLDER_ID);
    var file = folder.createFile(blob);

    // Obtener la URL de descarga directa del archivo
    var downloadUrl = file.getDownloadUrl();

    // Crear una ventana modal con un enlace para iniciar la descarga
    var htmlOutput = HtmlService.createHtmlOutput('<p>Haga Click Para Descargar <a href="' + downloadUrl + '">' + fileName + '</a></p>')
      .setWidth(300)
      .setHeight(80);

    SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Exportado Correctamente');
  } catch (error) {
    // Mostrar mensajes de error con detalles
    SpreadsheetApp.getUi().alert("Ocurrió un error: " + error.message);
  }
}

function buildExportUrl(spreadsheet, sheet, range, options) {
  var exportUrl = 'https://docs.google.com/spreadsheets/d/' + spreadsheet.getId() +
    '/export?exportFormat=pdf&format=pdf';

  // Agregar opciones de PDF a la URL
  for (var key in options) {
    if (options.hasOwnProperty(key)) {
      exportUrl += '&' + key + '=' + options[key];
    }
  }

  // Agregar detalles del rango a la URL
  exportUrl += '&gid=' + sheet.getSheetId() +
    '&r1=' + (range.getRow() - 1) +
    '&r2=' + range.getLastRow() +
    '&c1=' + (range.getColumn() - 1) +
    '&c2=' + range.getLastColumn();

  return exportUrl;
}
