// ═══════════════════════════════════════════════════════════════════
//  INSTRUCCIONES DE INSTALACIÓN
// ═══════════════════════════════════════════════════════════════════
//
//  PASO 1 — Crear la hoja de Google Sheets
//  ----------------------------------------
//  1. Ve a https://sheets.google.com y crea una hoja nueva.
//  2. Nómbrala como quieras (ej. "Resultados Thomas-Kilmann").
//  3. En la fila 1 puedes dejar los encabezados en blanco —
//     el script los agrega automáticamente la primera vez.
//
//  PASO 2 — Abrir Apps Script
//  --------------------------
//  1. En la hoja, ve al menú: Extensiones → Apps Script
//  2. Borra TODO el código que aparece por defecto.
//  3. Pega TODO el contenido de este archivo.
//
//  PASO 3 — Publicar como aplicación web
//  --------------------------------------
//  1. Haz clic en "Implementar" → "Nueva implementación"
//  2. Tipo: "Aplicación web"
//  3. Descripción: "Test Thomas-Kilmann"
//  4. Ejecutar como: "Yo (tu correo)"
//  5. Quién tiene acceso: "Cualquier persona"  ← MUY IMPORTANTE
//  6. Haz clic en "Implementar"
//  7. Copia la URL que aparece (empieza con https://script.google.com/...)
//
//  PASO 4 — Conectar con el formulario HTML
//  -----------------------------------------
//  1. Abre el archivo thomas-kilmann.html en un editor de texto.
//  2. Busca la línea:  const SHEETS_URL = "PEGA_TU_URL_AQUI";
//  3. Reemplaza  PEGA_TU_URL_AQUI  con la URL que copiaste.
//  4. Guarda el archivo.
//
//  ¡Listo! Cada vez que alguien complete el test, sus datos
//  aparecerán automáticamente como una nueva fila en tu hoja.
//
// ═══════════════════════════════════════════════════════════════════

function doPost(e) {
  try {
    // Parsear datos recibidos
    var data = JSON.parse(e.postData.contents);

    // Abrir la hoja activa
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getActiveSheet();

    // Definir encabezados
    var headers = [
      "Fecha y Hora",
      "Colegio / Institución",
      "Nombre Completo",
      "Edad",
      "Fecha del Test",
      "Formador / Docente",
      "Municipio",
      "Grupo",
      "Competir",
      "Cooperar",
      "Acordar",
      "Evadir",
      "Ceder",
      "Modalidad Dominante"
    ];

    // Agregar encabezados si la hoja está vacía
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);

      // Estilo para encabezados
      var headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground("#1a1612");
      headerRange.setFontColor("#ffffff");
      headerRange.setFontWeight("bold");
      headerRange.setFontSize(10);

      // Congelar fila de encabezados
      sheet.setFrozenRows(1);

      // Ajustar ancho de columnas
      sheet.setColumnWidth(1, 160);  // Fecha y Hora
      sheet.setColumnWidth(2, 200);  // Colegio
      sheet.setColumnWidth(3, 200);  // Nombre
      sheet.setColumnWidth(4, 60);   // Edad
      sheet.setColumnWidth(5, 120);  // Fecha del Test
      sheet.setColumnWidth(6, 180);  // Formador
      sheet.setColumnWidth(7, 140);  // Municipio
      sheet.setColumnWidth(8, 80);   // Grupo
      sheet.setColumnWidth(9, 80);   // Competir
      sheet.setColumnWidth(10, 80);  // Cooperar
      sheet.setColumnWidth(11, 80);  // Acordar
      sheet.setColumnWidth(12, 80);  // Evadir
      sheet.setColumnWidth(13, 80);  // Ceder
      sheet.setColumnWidth(14, 160); // Modalidad Dominante
    }

    // Formatear fecha/hora
    var now = new Date(data.timestamp);
    var fechaHora = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");

    // Emoji por modalidad
    var emojiMap = {
      "COMPETIR": "⚔️ COMPETIR",
      "COOPERAR": "🤝 COOPERAR",
      "ACORDAR":  "⚖️ ACORDAR",
      "EVADIR":   "🕊️ EVADIR",
      "CEDER":    "🌿 CEDER"
    };

    // Colores por modalidad
    var colorMap = {
      "COMPETIR": "#f4cccc",
      "COOPERAR": "#d9ead3",
      "ACORDAR":  "#cfe2f3",
      "EVADIR":   "#ffe5cc",
      "CEDER":    "#e8d5f5"
    };

    // Nueva fila de datos
    var newRow = [
      fechaHora,
      data.colegio    || "",
      data.nombre     || "",
      data.edad       || "",
      data.fecha      || "",
      data.formador   || "",
      data.municipio  || "",
      data.grupo      || "",
      data.competir   || 0,
      data.cooperar   || 0,
      data.acordar    || 0,
      data.evadir     || 0,
      data.ceder      || 0,
      emojiMap[data.dominante] || data.dominante || ""
    ];

    sheet.appendRow(newRow);

    // Colorear la celda de modalidad dominante
    var lastRow = sheet.getLastRow();
    var dominanteCell = sheet.getRange(lastRow, 14);
    var color = colorMap[data.dominante] || "#ffffff";
    dominanteCell.setBackground(color);
    dominanteCell.setFontWeight("bold");

    // Alternar color de fila para legibilidad
    if (lastRow % 2 === 0) {
      sheet.getRange(lastRow, 1, 1, 13).setBackground("#f8f5f0");
    }

    // Respuesta exitosa (CORS)
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", row: lastRow }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Función GET para verificar que el script está activo
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: "activo",
      mensaje: "El script de Thomas-Kilmann está funcionando correctamente.",
      timestamp: new Date().toISOString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}
