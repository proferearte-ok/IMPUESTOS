// NOTAS.GS - VERSIÓN CORREGIDA Y COMPATIBLE
function obtenerNotas() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Notas");
    
    if (!sh) {
      Logger.log("Error: No se encontró la hoja 'Notas'");
      return [];
    }
    
    const lastRow = sh.getLastRow();
    
    if (lastRow < 2) {
      return [];
    }
    
    // Obtener datos (Fecha, Nota, Etiquetas, ID)
    const datos = sh.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
    
    // Filtrar filas vacías y ordenar por fecha (más reciente primero)
    const notasFiltradas = datos.filter(fila => fila[1] !== ""); // Columna B (Nota)
    
    // Ordenar por fecha descendente (más reciente primero)
    notasFiltradas.sort((a, b) => new Date(b[0]) - new Date(a[0]));
    
    Logger.log("Notas obtenidas: " + notasFiltradas.length);
    
    // CONVERTIR al formato que espera el HTML: [Título, Contenido, Fecha, ID]
    return notasFiltradas.map(fila => [fila[1], "", fila[0], fila[3]]);
    
  } catch (error) {
    Logger.log("Error en obtenerNotas: " + error.toString());
    return [];
  }
}

// FUNCIÓN COMPATIBLE con el HTML
function guardarNota(titulo, contenido) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Notas");
    
    if (!sh) {
      // Si no existe la hoja, crearla
      inicializarHojaNotas();
      return guardarNota(titulo, contenido); // Intentar nuevamente
    }
    
    if (!titulo || titulo.trim() === "") {
      throw new Error("El título no puede estar vacío");
    }
    
    // Generar ID único
    const id = Utilities.getUuid();
    
    // Obtener fecha actual
    const fecha = new Date();
    const fechaFormateada = Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    
    // Insertar nueva fila [Fecha, Nota, Etiquetas, ID]
    // Usamos el título como "Nota" y contenido vacío como "Etiquetas"
    sh.appendRow([fechaFormateada, titulo.trim(), contenido.trim(), id]);
    
    Logger.log("Nota guardada: " + titulo.substring(0, 50) + "...");
    return true;
    
  } catch (error) {
    Logger.log("Error en guardarNota: " + error.toString());
    throw error;
  }
}

function eliminarNota(titulo, contenido, fecha) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Notas");
    
    if (!sh) {
      throw new Error("No se encontró la hoja 'Notas'");
    }
    
    const lastRow = sh.getLastRow();
    
    if (lastRow < 2) {
      throw new Error("No hay notas para eliminar");
    }
    
    // Buscar la fila que coincida con título, contenido y fecha
    const datos = sh.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
    let filaEncontrada = -1;
    
    for (let i = 0; i < datos.length; i++) {
      const fila = datos[i];
      // Comparar título (columna B) y fecha (columna A)
      if (fila[1] === titulo && fila[0] === fecha) {
        filaEncontrada = i + 2; // +2 porque empezamos desde la fila 2
        break;
      }
    }
    
    if (filaEncontrada === -1) {
      throw new Error("No se encontró la nota para eliminar");
    }
    
    // Eliminar la fila
    sh.deleteRow(filaEncontrada);
    
    Logger.log("Nota eliminada: " + titulo);
    return true;
    
  } catch (error) {
    Logger.log("Error en eliminarNota: " + error.toString());
    throw error;
  }
}

// Función para inicializar la hoja si no existe
function inicializarHojaNotas() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName("Notas");
    
    if (!sh) {
      sh = ss.insertSheet("Notas");
      // Crear encabezados: [Fecha, Nota, Etiquetas, ID]
      sh.getRange(1, 1, 1, 4).setValues([["Fecha", "Nota", "Etiquetas", "ID"]]);
      
      // Formatear encabezados
      const headerRange = sh.getRange(1, 1, 1, 4);
      headerRange.setBackground('#0f1419')
                .setFontColor('#ffffff')
                .setFontWeight('bold');
      
      // Ajustar tamaño de columnas
      sh.setColumnWidth(1, 150); // Fecha
      sh.setColumnWidth(2, 400); // Nota
      sh.setColumnWidth(3, 150); // Etiquetas
      sh.setColumnWidth(4, 200); // ID
      
      Logger.log("Hoja 'Notas' creada exitosamente");
    }
    
    return sh;
  } catch (error) {
    Logger.log("Error al inicializar hoja: " + error.toString());
    throw error;
  }
}

// Mantener las funciones existentes por compatibilidad
function agregarNota(notaTexto, etiquetas = "") {
  return guardarNota(notaTexto, etiquetas);
}

function buscarNotas(terminoBusqueda) {
  try {
    const notas = obtenerNotas();
    const termino = terminoBusqueda.toLowerCase().trim();
    
    const notasFiltradas = notas.filter(nota => {
      const titulo = (nota[0] || "").toLowerCase();
      const contenido = (nota[1] || "").toLowerCase();
      
      return titulo.includes(termino) || contenido.includes(termino);
    });
    
    Logger.log("Búsqueda '" + terminoBusqueda + "': " + notasFiltradas.length + " resultados");
    return notasFiltradas;
    
  } catch (error) {
    Logger.log("Error en buscarNotas: " + error.toString());
    return [];
  }
}
