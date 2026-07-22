/**
 * Backend de la Invitación de Cumpleaños de Laura
 * 
 * Este script se ejecuta en Google Apps Script y debe estar vinculado a una Hoja de Cálculo 
 * de Google (Google Sheet) con las siguientes columnas en la primera fila:
 * Columna A: Fecha
 * Columna B: Nombre y Apellido
 * Columna C: Asistencia
 */

/**
 * Maneja las peticiones GET. Útil para verificar que el servicio esté activo.
 */
function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({
    "status": "success",
    "message": "El backend de la invitación de Laura está activo."
  })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Maneja las peticiones POST. Registra la asistencia en la hoja de cálculo.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    // Espera hasta 10 segundos para adquirir el bloqueo y evitar problemas de concurrencia
    lock.waitLock(10000);
    
    // Obtiene la hoja de cálculo activa. 
    // Nota: Si el script no está vinculado a una hoja, usa SpreadsheetApp.openById("ID_DE_HOJA")
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) {
      throw new Error("No se pudo encontrar la hoja de cálculo activa. Vincula este script a una hoja o usa openById().");
    }
    var sheet = spreadsheet.getActiveSheet();
    
    var timestamp = new Date();
    var nombre = "";
    var asistencia = "";
    
    // Intenta parsear los datos de entrada
    if (e && e.postData && e.postData.contents) {
      try {
        var data = JSON.parse(e.postData.contents);
        nombre = data.nombre || "";
        asistencia = data.asistencia || "";
      } catch (jsonErr) {
        // Fallback si los datos vienen como urlencoded o texto plano
        nombre = e.parameter.nombre || "";
        asistencia = e.parameter.asistencia || "";
      }
    } else if (e) {
      nombre = e.parameter.nombre || "";
      asistencia = e.parameter.asistencia || "";
    }
    
    // Limpia y valida los datos
    nombre = nombre.toString().trim();
    asistencia = asistencia.toString().trim();
    
    if (!nombre) {
      throw new Error("El campo 'Nombre y Apellido' es requerido.");
    }
    if (!asistencia) {
      throw new Error("El campo 'Asistencia' es requerido.");
    }
    
    // Agrega la fila al final de la hoja: Fecha, Nombre y Apellido, Asistencia
    sheet.appendRow([timestamp, nombre, asistencia]);
    
    // Libera el bloqueo
    lock.releaseLock();
    
    // Retorna respuesta de éxito
    return ContentService.createTextOutput(JSON.stringify({
      "status": "success",
      "message": "¡Registro completado! Gracias por confirmar, " + nombre + "."
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    // Asegura liberar el bloqueo en caso de error
    try {
      lock.releaseLock();
    } catch(lockErr) {}
    
    return ContentService.createTextOutput(JSON.stringify({
      "status": "error",
      "message": "Error al registrar: " + error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
