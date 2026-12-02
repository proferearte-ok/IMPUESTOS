// ============================================
// GESTIÓN DE SUELDOS - GOOGLE APPS SCRIPT
// VERSIÓN COMPLETA CON MIGRACIÓN DE DATOS HISTÓRICOS
// ============================================

// --- INICIALIZAR HOJA DE SUELDOS ---
function inicializarHoSueldos() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName("Sueldos");
    
    if (!sh) {
      sh = ss.insertSheet("Sueldos");
      
      // Encabezados (20 columnas)
      const headers = [
        ["Período", "Fecha", "Sueldo Básico", "Horas Semanales", "% Aumento", 
         "% Antigüedad", "Antigüedad $", "Horas Extras (cant)", "Valor Hora Extra", 
         "Total Horas Extras", "Aportes", "Adelantos", "Medio Aguinaldo", 
         "Bonos No Remunerativos", "Bonos Remunerativos", "Otros", "Descripción Otros",
         "Sueldo Bruto", "Sueldo Neto", "Notas"]
      ];
      
      sh.getRange(1, 1, 1, 20).setValues(headers);
      
      // Formato
      sh.getRange(1, 1, 1, 20).setBackground('#0f1419').setFontColor('#ffffff').setFontWeight('bold');
      sh.setColumnWidths(1, 20, 120);
      sh.getRange("A:A").setNumberFormat('dd/mm/yyyy');
      sh.getRange("C:R").setNumberFormat('#,##0.00');
      
      Logger.log("✅ Hoja 'Sueldos' creada exitosamente");
    }
    
    return sh;
  } catch (error) {
    Logger.log("❌ Error al inicializar: " + error.toString());
    throw error;
  }
}

// --- OBTENER TODOS LOS SUELDOS ---
function obtenerSueldos() {
  try {
    const sh = inicializarHoSueldos();
    const lastRow = sh.getLastRow();
    
    if (lastRow < 2) return [];
    
    // Obtener datos + fórmulas (valores mostrados)
    const data = sh.getRange(2, 1, lastRow - 1, 20).getDisplayValues();
    
    // Ordenar por fecha descendente (más reciente primero)
    data.sort((a, b) => {
      if (!a[1] || !b[1]) return 0;
      return new Date(b[1]) - new Date(a[1]);
    });
    
    return data;
  } catch (error) {
    Logger.log("❌ Error al obtener sueldos: " + error.toString());
    return [];
  }
}

// --- GUARDAR NUEVO SUELDO ---
function guardarSueldo(sueldo) {
  try {
    const {
      periodo, fecha, basico, horasSemanales, aumento,
      antiguedadPorc, horasExtrasCant, valorHoraExtra,
      aportes, adelantos, aguinaldo, bonoNoRem, bonoRem,
      otros, otrosDesc, notas
    } = sueldo;
    
    // Validaciones básicas
    if (!periodo || !fecha || !basico) {
      throw new Error("Período, fecha y sueldo básico son obligatorios");
    }
    
    const sh = inicializarHoSueldos();
    const nextRow = sh.getLastRow() + 1;
    
    // Preparar fila (con fórmulas donde corresponda)
    const fila = [
      periodo,                                   // A: Período
      new Date(fecha),                          // B: Fecha
      Number(basico) || 0,                      // C: Sueldo Básico
      Number(horasSemanales) || 0,               // D: Horas Semanales
      aumento || "",                             // E: % Aumento
      Number(antiguedadPorc) || 0,               // F: % Antigüedad
      `=C${nextRow}*F${nextRow}/100`,            // G: Antigüedad $ (fórmula)
      Number(horasExtrasCant) || 0,               // H: Horas Extras cant
      Number(valorHoraExtra) || 0,                // I: Valor Hora Extra
      `=H${nextRow}*I${nextRow}`,                 // J: Total HE (fórmula)
      Number(aportes) || 0,                       // K: Aportes
      Number(adelantos) || 0,                      // L: Adelantos
      Number(aguinaldo) || 0,                      // M: Medio Aguinaldo
      Number(bonoNoRem) || 0,                      // N: Bono No Rem
      Number(bonoRem) || 0,                        // O: Bono Rem
      Number(otros) || 0,                          // P: Otros
      otrosDesc || "",                             // Q: Descripción Otros
      `=C${nextRow}+G${nextRow}+J${nextRow}+M${nextRow}+N${nextRow}+O${nextRow}+P${nextRow}`, // R: Bruto
      `=R${nextRow}+K${nextRow}+L${nextRow}`,     // S: Neto (aportes y adelantos son negativos)
      notas || ""                                  // T: Notas
    ];
    
    sh.appendRow(fila);
    
    Logger.log("✅ Sueldo guardado: " + periodo);
    return true;
    
  } catch (error) {
    Logger.log("❌ Error al guardar sueldo: " + error.toString());
    throw error;
  }
}

// --- OBTENER ESTADÍSTICAS ---
function obtenerEstadisticasSueldos() {
  try {
    const sueldos = obtenerSueldos();
    if (sueldos.length === 0) return {};
    
    let totalNeto = 0;
    let maxNeto = 0;
    let maxPeriodo = "";
    let totalHorasExtras = 0;
    let mesesConHE = 0;
    const añoActual = new Date().getFullYear();
    let totalAnual = 0;
    
    sueldos.forEach(row => {
      const neto = parseFloat(row[18]) || 0; // Columna S (Neto)
      const periodo = row[0];
      const fecha = row[1] ? new Date(row[1].split('/').reverse().join('-')) : null;
      const he = parseFloat(row[9]) || 0; // Columna J (Total HE)
      
      totalNeto += neto;
      
      if (neto > maxNeto) {
        maxNeto = neto;
        maxPeriodo = periodo;
      }
      
      if (he > 0) {
        totalHorasExtras += he;
        mesesConHE++;
      }
      
      if (fecha && fecha.getFullYear() === añoActual) {
        totalAnual += neto;
      }
    });
    
    const promedioNeto = totalNeto / sueldos.length;
    const promedioHE = mesesConHE > 0 ? totalHorasExtras / mesesConHE : 0;
    
    // Último registro para antigüedad actual
    const ultimo = sueldos[0];
    const antiguedadActual = parseFloat(ultimo[5]) || 0;
    
    return {
      promedioNeto,
      totalAnual,
      maxNeto,
      maxPeriodo,
      promedioHE,
      antiguedadActual,
      totalRegistros: sueldos.length
    };
    
  } catch (error) {
    Logger.log("❌ Error en estadísticas: " + error.toString());
    return {};
  }
}

// --- ELIMINAR SUELDO ---
function eliminarSueldo(periodo, fecha) {
  try {
    const sh = inicializarHoSueldos();
    const data = sh.getDataRange().getValues();
    
    for (let i = data.length - 1; i >= 0; i--) {
      if (data[i][0] === periodo && data[i][1].toString() === fecha) {
        sh.deleteRow(i + 1);
        Logger.log("✅ Sueldo eliminado: " + periodo);
        return true;
      }
    }
    
    throw new Error("No se encontró el sueldo");
  } catch (error) {
    Logger.log("❌ Error al eliminar sueldo: " + error.toString());
    throw error;
  }
}

// ============================================
// MIGRACIÓN DE DATOS HISTÓRICOS (2017-2026)
// ============================================

function migrarTodosLosSueldos() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = inicializarHoSueldos();
    
    let contador = 0;
    
    // ============================================
    // REGISTROS 2017
    // ============================================
    const registros2017 = [
      {
        periodo: "Diciembre 2017",
        fecha: "01/12/2017",
        basico: 5524,
        horasSemanales: 30,
        antiguedadPorc: 0,
        horasExtrasCant: 37,
        valorHoraExtra: 71.5,
        aportes: -684,
        adelantos: -500,
        notas: "Primer registro"
      }
    ];
    
    // ============================================
    // REGISTROS 2018
    // ============================================
    const registros2018 = [
      {
        periodo: "Enero 2018",
        fecha: "01/01/2018",
        basico: 5524,
        horasSemanales: 30,
        antiguedadPorc: 0,
        horasExtrasCant: 20.5,
        valorHoraExtra: 71.5,
        aportes: -811.65,
        adelantos: -200
      },
      {
        periodo: "Febrero 2018",
        fecha: "01/02/2018",
        basico: 5524,
        horasSemanales: 30,
        antiguedadPorc: 0,
        horasExtrasCant: 5,
        valorHoraExtra: 71.5,
        aportes: -811.65,
        adelantos: 0
      },
      {
        periodo: "Marzo 2018",
        fecha: "01/03/2018",
        basico: 6443.64,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 26,
        valorHoraExtra: 71.5,
        aportes: -811.65,
        adelantos: -300
      },
      {
        periodo: "Abril 2018",
        fecha: "01/04/2018",
        basico: 6443.64,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 20,
        valorHoraExtra: 71.5,
        aportes: -811.15,
        adelantos: -500
      },
      {
        periodo: "Mayo 2018",
        fecha: "01/05/2018",
        basico: 6443.64,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 31.5,
        valorHoraExtra: 71.5,
        aportes: 0,
        adelantos: -1000
      },
      {
        periodo: "Junio 2018",
        fecha: "01/06/2018",
        basico: 6443.64,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 26,
        valorHoraExtra: 71.5,
        aportes: -811.15,
        adelantos: -300,
        aguinaldo: 4407
      },
      {
        periodo: "Julio 2018",
        fecha: "01/07/2018",
        basico: 7216.88,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 13,
        valorHoraExtra: 80.08,
        aportes: -811.15,
        adelantos: -500,
        notas: "PRIMER AUMENTO"
      },
      {
        periodo: "Agosto 2018",
        fecha: "01/08/2018",
        basico: 7216.88,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 13,
        valorHoraExtra: 80.08,
        aportes: -811.15,
        adelantos: -300
      },
      {
        periodo: "Septiembre 2018",
        fecha: "01/09/2018",
        basico: 7216.88,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 32,
        valorHoraExtra: 80.08,
        aportes: -811.15,
        adelantos: -400
      },
      {
        periodo: "Octubre 2018",
        fecha: "01/10/2018",
        basico: 7216.88,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 20.5,
        valorHoraExtra: 80.08,
        aportes: -811.15,
        adelantos: -800
      },
      {
        periodo: "Noviembre 2018",
        fecha: "01/11/2018",
        basico: 7216.88,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 37.5,
        valorHoraExtra: 80.08,
        aportes: -811.15,
        adelantos: -2600,
        aguinaldo: 6808.73
      },
      {
        periodo: "Diciembre 2018",
        fecha: "01/12/2018",
        basico: 7861.14,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 32,
        valorHoraExtra: 80.08,
        aportes: -811.15,
        adelantos: -1000,
        notas: "MEJOR SUELDO"
      }
    ];
    
    // ============================================
    // REGISTROS 2019
    // ============================================
    const registros2019 = [
      {
        periodo: "Enero 2019",
        fecha: "01/01/2019",
        basico: 7861.14,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 4,
        valorHoraExtra: 87.5,
        aportes: -976.55,
        adelantos: 0
      },
      {
        periodo: "Febrero 2019",
        fecha: "01/02/2019",
        basico: 7861.14,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 31,
        valorHoraExtra: 87.5,
        aportes: -976.55,
        adelantos: 0,
        otros: 2600,
        otrosDesc: "Adelantos"
      },
      {
        periodo: "Marzo 2019",
        fecha: "01/03/2019",
        basico: 7861.14,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 4.5,
        valorHoraExtra: 87.5,
        aportes: -976.55,
        adelantos: -500
      },
      {
        periodo: "Abril 2019",
        fecha: "01/04/2019",
        basico: 7861.14,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 7,
        valorHoraExtra: 87.5,
        aportes: -976.55,
        adelantos: 0
      },
      {
        periodo: "Mayo 2019",
        fecha: "01/05/2019",
        basico: 8054.75,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 33.5,
        valorHoraExtra: 87.5,
        aportes: -1118.76,
        adelantos: -1000
      },
      {
        periodo: "Junio 2019",
        fecha: "01/06/2019",
        basico: 8054.75,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 35,
        valorHoraExtra: 87.5,
        aportes: -1118.76,
        adelantos: -2500,
        aguinaldo: 4027.37
      },
      {
        periodo: "Julio 2019",
        fecha: "01/07/2019",
        basico: 8054.75,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 4.5,
        valorHoraExtra: 87.5,
        aportes: -1118.76,
        adelantos: -700
      },
      {
        periodo: "Agosto 2019",
        fecha: "01/08/2019",
        basico: 8054.75,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 12,
        valorHoraExtra: 87.5,
        aportes: -1193.55,
        adelantos: -500
      },
      {
        periodo: "Septiembre 2019",
        fecha: "01/09/2019",
        basico: 8054.75,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 22,
        valorHoraExtra: 87.5,
        aportes: -1193.55,
        adelantos: -500
      },
      {
        periodo: "Octubre 2019",
        fecha: "01/10/2019",
        basico: 8054.75,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 74.5,
        valorHoraExtra: 87.5,
        aportes: -1230.55,
        adelantos: -1500,
        bonoRem: 1500,
        notas: "1ER CUOTA BONO"
      },
      {
        periodo: "Noviembre 2019",
        fecha: "01/11/2019",
        basico: 12042,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 3,
        valorHoraExtra: 87.5,
        aportes: -1230.55,
        adelantos: -3800,
        aguinaldo: 6021,
        bonoRem: 1500,
        notas: "2da CUOTA BONO - final"
      },
      {
        periodo: "Diciembre 2019",
        fecha: "01/12/2019",
        basico: 12042,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 6,
        valorHoraExtra: 87.5,
        aportes: -1230.55,
        adelantos: 0,
        aguinaldo: 11336.45
      }
    ];
    
    // ============================================
    // REGISTROS 2020
    // ============================================
    const registros2020 = [
      {
        periodo: "Enero 2020",
        fecha: "01/01/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1612.19,
        adelantos: -150,
        aguinaldo: 12687.81
      },
      {
        periodo: "Febrero 2020",
        fecha: "01/02/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 8.5,
        valorHoraExtra: 134,
        aportes: -1612.19,
        adelantos: -1000,
        aguinaldo: 12976.81
      },
      {
        periodo: "Marzo 2020",
        fecha: "01/03/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1631.19,
        adelantos: -1200
      },
      {
        periodo: "Abril 2020",
        fecha: "01/04/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0
      },
      {
        periodo: "Mayo 2020",
        fecha: "01/05/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0,
        aguinaldo: 12800.81
      },
      {
        periodo: "Junio 2020",
        fecha: "01/06/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0,
        aguinaldo: 7225
      },
      {
        periodo: "Julio 2020",
        fecha: "01/07/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0
      },
      {
        periodo: "Agosto 2020",
        fecha: "01/08/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0
      },
      {
        periodo: "Septiembre 2020",
        fecha: "01/09/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0
      },
      {
        periodo: "Octubre 2020",
        fecha: "01/10/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0
      },
      {
        periodo: "Noviembre 2020",
        fecha: "01/11/2020",
        basico: 14450,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1649.19,
        adelantos: 0,
        aguinaldo: 7225
      },
      {
        periodo: "Diciembre 2020",
        fecha: "01/12/2020",
        basico: 15895,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -1701.43,
        adelantos: 0,
        aguinaldo: 14193.57
      }
    ];
    
    // ============================================
    // REGISTROS 2021
    // ============================================
    const registros2021 = [
      {
        periodo: "Mayo 2021",
        fecha: "01/05/2021",
        basico: 20770,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -2232.99,
        adelantos: 0,
        aguinaldo: 18537.01
      },
      {
        periodo: "Junio 2021",
        fecha: "01/06/2021",
        basico: 18882,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -2232.99,
        adelantos: 0,
        aguinaldo: 10385
      },
      {
        periodo: "Julio 2021",
        fecha: "01/07/2021",
        basico: 20770,
        horasSemanales: 35,
        antiguedadPorc: 0,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -2319.71,
        adelantos: 0,
        aguinaldo: 18450.29
      },
      {
        periodo: "Agosto 2021",
        fecha: "01/08/2021",
        basico: 23262,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -2325.38,
        adelantos: 0,
        notas: "+12% sep"
      },
      {
        periodo: "Septiembre 2021",
        fecha: "01/09/2021",
        basico: 23262,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 134,
        aportes: -2405.41,
        adelantos: 0
      },
      {
        periodo: "Octubre 2021",
        fecha: "01/10/2021",
        basico: 24657.72,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 29,
        valorHoraExtra: 243,
        aportes: -2449.74,
        adelantos: 0,
        aguinaldo: 29487.60,
        notas: "+6% NOV"
      },
      {
        periodo: "Noviembre 2021",
        fecha: "01/11/2021",
        basico: 26383.72,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -2496.43,
        adelantos: 0,
        notas: "FALTA AGUINALDO"
      },
      {
        periodo: "Diciembre 2021",
        fecha: "01/12/2021",
        basico: 26383.72,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -2496.43,
        adelantos: 0
      }
    ];
    
    // ============================================
    // REGISTROS 2022
    // ============================================
    const registros2022 = [
      {
        periodo: "Enero 2022",
        fecha: "01/01/2022",
        basico: 26383.72,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -2943.36,
        adelantos: 0,
        notas: "+7% DIC"
      },
      {
        periodo: "Febrero 2022",
        fecha: "01/02/2022",
        basico: 26383.72,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3023.41,
        adelantos: 0
      },
      {
        periodo: "Marzo 2022",
        fecha: "01/03/2022",
        basico: 29549.76,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3023.41,
        adelantos: 0,
        notas: "+12% MAR"
      },
      {
        periodo: "Abril 2022",
        fecha: "01/04/2022",
        basico: 31322.74,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3168.84,
        adelantos: 0,
        notas: "+6% ABR"
      },
      {
        periodo: "Mayo 2022",
        fecha: "01/05/2022",
        basico: 34141.78,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3338.97,
        adelantos: 0,
        notas: "+9% MAY"
      },
      {
        periodo: "Junio 2022",
        fecha: "01/06/2022",
        basico: 39263.04,
        horasSemanales: 35,
        antiguedadPorc: 1,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3354.87,
        adelantos: -1000,
        aguinaldo: 19631.52,
        notas: "+15% JUN"
      },
      {
        periodo: "Julio 2022",
        fecha: "01/07/2022",
        basico: 39263.04,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3360.22,
        adelantos: 0
      },
      {
        periodo: "Agosto 2022",
        fecha: "01/08/2022",
        basico: 42796.71,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3595.02,
        adelantos: 0,
        notas: "+9% AGO"
      },
      {
        periodo: "Septiembre 2022",
        fecha: "01/09/2022",
        basico: 46330.38,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3712.41,
        adelantos: 0,
        notas: "+9% SEP"
      },
      {
        periodo: "Octubre 2022",
        fecha: "01/10/2022",
        basico: 49863.38,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3851.80,
        adelantos: -4000
      },
      {
        periodo: "Noviembre 2022",
        fecha: "01/11/2022",
        basico: 53398,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -3851.80,
        adelantos: 0,
        bonoNoRem: 21000,
        notas: "BONO UNICO DECRETO 842/2022"
      },
      {
        periodo: "Diciembre 2022",
        fecha: "01/12/2022",
        basico: 56067.90,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -4417,
        adelantos: 0,
        aguinaldo: 78772.26
      }
    ];
    
    // ============================================
    // REGISTROS 2023
    // ============================================
    const registros2023 = [
      {
        periodo: "Enero 2023",
        fecha: "01/01/2023",
        basico: 59805.60,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -5628,
        adelantos: 0
      },
      {
        periodo: "Febrero 2023",
        fecha: "01/02/2023",
        basico: 62475.50,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -5699.60,
        adelantos: 0,
        notas: "+5% FEB"
      },
      {
        periodo: "Marzo 2023",
        fecha: "01/03/2023",
        basico: 64974.50,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -5699.60,
        adelantos: 0
      },
      {
        periodo: "Abril 2023",
        fecha: "01/04/2023",
        basico: 73420.50,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -6195.54,
        adelantos: -5000,
        notas: "+14% ABR"
      },
      {
        periodo: "Mayo 2023",
        fecha: "01/05/2023",
        basico: 78530.50,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -6327.52,
        adelantos: 0,
        notas: "+7% MAY"
      },
      {
        periodo: "Junio 2023",
        fecha: "01/06/2023",
        basico: 83241.60,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -6327.52,
        adelantos: -18470,
        aguinaldo: 41620
      },
      {
        periodo: "Julio 2023",
        fecha: "01/07/2023",
        basico: 99890.20,
        horasSemanales: 35,
        antiguedadPorc: 2,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -6327.52,
        adelantos: 0,
        notas: "+20% JUL"
      },
      {
        periodo: "Agosto 2023",
        fecha: "01/08/2023",
        basico: 106549.20,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -7394.23,
        adelantos: 0,
        notas: "+8% AGO"
      },
      {
        periodo: "Septiembre 2023",
        fecha: "01/09/2023",
        basico: 112365.20,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -7394.23,
        adelantos: -37000
      },
      {
        periodo: "Octubre 2023",
        fecha: "01/10/2023",
        basico: 112365.20,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -8370.08,
        adelantos: -37000
      },
      {
        periodo: "Noviembre 2023",
        fecha: "01/11/2023",
        basico: 125848.80,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -8750.01,
        adelantos: -47000,
        notas: "+12% NOV"
      },
      {
        periodo: "Diciembre 2023",
        fecha: "01/12/2023",
        basico: 138432.80,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -8750.01,
        adelantos: -20000,
        notas: "+10% ENE"
      }
    ];
    
    // ============================================
    // REGISTROS 2024
    // ============================================
    const registros2024 = [
      {
        periodo: "Enero 2024",
        fecha: "01/01/2024",
        basico: 139816.80,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -12531.15,
        adelantos: -28750,
        notas: "+10% FEB + 1-2 CELULAR"
      },
      {
        periodo: "Febrero 2024",
        fecha: "01/02/2024",
        basico: 167778.40,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -12531.15,
        adelantos: -20000,
        notas: "+20% MAR - última cuota celular"
      },
      {
        periodo: "Marzo 2024",
        fecha: "01/03/2024",
        basico: 184555.70,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -12531.15,
        adelantos: 0,
        aguinaldo: 177561.22,
        notas: "+15% ABR"
      },
      {
        periodo: "Abril 2024",
        fecha: "01/04/2024",
        basico: 196299.46,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -12702.15,
        adelantos: -10000,
        notas: "+7% MAY"
      },
      {
        periodo: "Mayo 2024",
        fecha: "01/05/2024",
        basico: 196299.46,
        horasSemanales: 35,
        antiguedadPorc: 3,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -15955.50,
        adelantos: -10000
      },
      {
        periodo: "Junio 2024",
        fecha: "01/06/2024",
        basico: 196299.46,
        horasSemanales: 35,
        antiguedadPorc: 4,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -15955.50,
        adelantos: 0,
        aguinaldo: 286345.67
      },
      {
        periodo: "Julio 2024",
        fecha: "01/07/2024",
        basico: 220836.43,
        horasSemanales: 35,
        antiguedadPorc: 4,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -16214.50,
        adelantos: -35000,
        notas: "+12,5% JUL-AGO"
      },
      {
        periodo: "Agosto 2024",
        fecha: "01/08/2024",
        basico: 234328.65,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -17285.92,
        adelantos: -60000
      },
      {
        periodo: "Septiembre 2024",
        fecha: "01/09/2024",
        basico: 234328.65,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -17285.92,
        adelantos: 0
      },
      {
        periodo: "Octubre 2024",
        fecha: "01/10/2024",
        basico: 248386.65,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -17437.92,
        adelantos: -21000,
        notas: "+3,2% SEP + 2,8% OCT"
      },
      {
        periodo: "Noviembre 2024",
        fecha: "01/11/2024",
        basico: 248386.65,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -17437.92,
        adelantos: -21000
      },
      {
        periodo: "Diciembre 2024",
        fecha: "01/12/2024",
        basico: 248386.65,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -17437.92,
        adelantos: -21000,
        aguinaldo: 219884.20
      }
    ];
    
    // ============================================
    // REGISTROS 2025
    // ============================================
    const registros2025 = [
      {
        periodo: "Enero 2025",
        fecha: "01/01/2025",
        basico: 248594.65,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -28688.55,
        adelantos: -50000,
        notas: "viaje a tucuman 1 de 2"
      },
      {
        periodo: "Febrero 2025",
        fecha: "01/02/2025",
        basico: 254809.50,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -29563.80,
        adelantos: -50000,
        notas: "+2,5% - viaje a tucuman 2 de 2"
      },
      {
        periodo: "Marzo 2025",
        fecha: "01/03/2025",
        basico: 254809.50,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -29563.80,
        adelantos: -20000,
        aguinaldo: 217986.18
      },
      {
        periodo: "Abril 2025",
        fecha: "01/04/2025",
        basico: 256107.40,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -29694.80,
        adelantos: -30000
      },
      {
        periodo: "Mayo 2025",
        fecha: "01/05/2025",
        basico: 256107.40,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -29694.80,
        adelantos: 0
      },
      {
        periodo: "Junio 2025",
        fecha: "01/06/2025",
        basico: 256107.40,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -29694.80,
        adelantos: 0,
        aguinaldo: 128053.60
      },
      {
        periodo: "Julio 2025",
        fecha: "01/07/2025",
        basico: 270399.08,
        horasSemanales: 35,
        antiguedadPorc: 5,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -33118.82,
        adelantos: 0,
        bonoRem: 10000
      },
      {
        periodo: "Agosto 2025",
        fecha: "01/08/2025",
        basico: 270399.08,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -33227.47,
        adelantos: -44960,
        bonoRem: 9500,
        notas: "entradas + rifa"
      },
      {
        periodo: "Septiembre 2025",
        fecha: "01/09/2025",
        basico: 273103.07,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -33227.47,
        adelantos: 0,
        bonoRem: 9500,
        notas: "entradas + rifa"
      },
      {
        periodo: "Octubre 2025",
        fecha: "01/10/2025",
        basico: 273103.07,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -33328.47,
        adelantos: 0
      },
      {
        periodo: "Noviembre 2025",
        fecha: "01/11/2025",
        basico: 276926.44,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -33328.47,
        adelantos: 0,
        aguinaldo: 138463.22,
        notas: "+1,4% NOV"
      },
      {
        periodo: "Diciembre 2025",
        fecha: "01/12/2025",
        basico: 280526.44,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -34036.97,
        adelantos: -30000,
        bonoNoRem: 14000,
        aguinaldo: 138463.22,
        notas: "+1,3% DIC - adelantado 24/12"
      }
    ];
    
    // ============================================
    // REGISTROS 2026
    // ============================================
    const registros2026 = [
      {
        periodo: "Enero 2026",
        fecha: "01/01/2026",
        basico: 294526.44,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -37095.95,
        adelantos: 0,
        aguinaldo: 275102.08
      },
      {
        periodo: "Febrero 2026",
        fecha: "01/02/2026",
        basico: 298944.33,
        horasSemanales: 35,
        antiguedadPorc: 6,
        horasExtrasCant: 0,
        valorHoraExtra: 243,
        aportes: -37095.95,
        adelantos: -30000,
        bonoNoRem: 20000,
        notas: "BONO - 1 DE 2 CHAYA"
      }
    ];
    
    // ============================================
    // FUNCIÓN PARA GUARDAR LOTE DE REGISTROS
    // ============================================
    function guardarLote(registros, año) {
      registros.forEach(reg => {
        try {
          const sueldo = {
            periodo: reg.periodo,
            fecha: reg.fecha,
            basico: reg.basico,
            horasSemanales: reg.horasSemanales || 35,
            aumento: reg.aumento || '',
            antiguedadPorc: reg.antiguedadPorc || 0,
            horasExtrasCant: reg.horasExtrasCant || 0,
            valorHoraExtra: reg.valorHoraExtra || 0,
            aportes: reg.aportes || 0,
            adelantos: reg.adelantos || 0,
            aguinaldo: reg.aguinaldo || 0,
            bonoNoRem: reg.bonoNoRem || 0,
            bonoRem: reg.bonoRem || 0,
            otros: reg.otros || 0,
            otrosDesc: reg.otrosDesc || '',
            notas: reg.notas || ''
          };
          
          guardarSueldo(sueldo);
          contador++;
          
        } catch (e) {
          console.error(`Error guardando ${reg.periodo}:`, e);
        }
      });
      
      Logger.log(`✅ ${año}: ${registros.length} registros procesados`);
    }
    
    // ============================================
    // EJECUTAR MIGRACIÓN
    // ============================================
    Logger.log("🚀 INICIANDO MIGRACIÓN DE SUELDOS...");
    
    guardarLote(registros2017, "2017");
    guardarLote(registros2018, "2018");
    guardarLote(registros2019, "2019");
    guardarLote(registros2020, "2020");
    guardarLote(registros2021, "2021");
    guardarLote(registros2022, "2022");
    guardarLote(registros2023, "2023");
    guardarLote(registros2024, "2024");
    guardarLote(registros2025, "2025");
    guardarLote(registros2026, "2026");
    
    Logger.log(`🎉 MIGRACIÓN COMPLETADA: ${contador} registros guardados`);
    
    return contador;
    
  } catch (error) {
    Logger.log("❌ Error en migración:", error);
    throw error;
  }
}

// --- FUNCIÓN PARA VERIFICAR LA MIGRACIÓN ---
function verificarMigracion() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Sueldos");
    
    if (!sh) {
      Logger.log("No existe la hoja Sueldos");
      return;
    }
    
    const lastRow = sh.getLastRow();
    Logger.log(`Total de registros en hoja: ${lastRow - 1}`);
    
    if (lastRow > 1) {
      const primeros = sh.getRange(2, 1, Math.min(5, lastRow - 1), 3).getValues();
      Logger.log("Primeros 5 registros:");
      primeros.forEach((r, i) => Logger.log(`${i+1}: ${r[0]} - ${r[1]} - ${r[2]}`));
      
      if (lastRow > 6) {
        const ultimos = sh.getRange(lastRow - 4, 1, 5, 3).getValues();
        Logger.log("Últimos 5 registros:");
        ultimos.forEach((r, i) => Logger.log(`${i+1}: ${r[0]} - ${r[1]} - ${r[2]}`));
      }
    }
  } catch (error) {
    Logger.log("Error al verificar:", error);
  }
}
