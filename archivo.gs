/**
 * Función principal que recibe las peticiones del HTML
 * Parámetros esperados: hoja (nombre de la pestaña) y codigo (Código de acceso)
 * https://script.google.com/macros/s/AKfycbwI1K5cVk9-j8EwiDcd7akjTOHDUAjX4VBSvPBwJBdohFG4LnoJ_Zeub9_vZb_3McRw/exec
 */
function doGet(e) {
  try {
    var nombreHoja = e.parameter.hoja;
    var codigoUsuario = e.parameter.codigo;
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(nombreHoja);
    
    if (!sheet) return crearRespuestaJSON({ error: "La hoja '" + nombreHoja + "' no existe." });

    var data = sheet.getDataRange().getValues();
    
    // CAMBIO CLAVE: Los títulos de las actividades están en la FILA 2 (índice 1)
    var encabezados = data[1]; 
    var resultado = null;

    // Buscamos al estudiante a partir de la FILA 3 (índice 2)
    for (var i = 2; i < data.length; i++) {
      var filaActual = data[i];
      
      // El código de acceso sigue estando en la Columna C (índice 2)
      if (filaActual[2] && filaActual[2].toString().trim() == codigoUsuario.toString().trim()) {
        
        var listaNotas = [];
        
        // Recorremos desde la Columna D (índice 3) en adelante
        for (var j = 3; j < encabezados.length; j++) {
          var nombreActividad = encabezados[j] ? encabezados[j].toString().trim() : "";
          
          // Solo agregamos si la columna tiene un nombre (evita columnas vacías al final)
          if (nombreActividad !== "") {
            var valorNota = filaActual[j];
            
            if (valorNota === "" || valorNota === null || valorNota === undefined) {
              valorNota = "0.0";
            } else if (typeof valorNota === 'number') {
              valorNota = valorNota.toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
            }

            listaNotas.push({
              actividad: nombreActividad,
              nota: valorNota
            });
          }
        }

        resultado = {
          exito: true,
          estudiante: filaActual[0], // Columna A
          documento: filaActual[1],  // Columna B
          notas: listaNotas
        };
        break;
      }
    }

    return crearRespuestaJSON(resultado || { error: "Código de acceso no encontrado." });

  } catch (err) {
    return crearRespuestaJSON({ error: "Error: " + err.toString() });
  }
}

function crearRespuestaJSON(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}