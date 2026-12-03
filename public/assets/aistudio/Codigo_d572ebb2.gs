// ============================================
// DASHBOARD DE IMPUESTOS - GOOGLE APPS SCRIPT
// Archivo ÚNICO: Impuestos + Sueldos + Notas
// IMPORTANTE: este debe ser el único .gs del proyecto
// (borrar Notas.gs y Sueldos.gs viejos para evitar funciones duplicadas)
// ============================================

const SPREADSHEET_ID = '1JVlf8VZ8dWa9rPLNr1okDyOTeq7-QCtzTsnX4r9J9Qo';

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Dashboard de Impuestos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Ejecutalo a mano desde el editor para ver qué hojas encuentra el script.
function diagnostico() {
  const ss = getSpreadsheet();
  Logger.log('Planilla: ' + ss.getName());
  ss.getSheets().forEach(s => Logger.log('Hoja "' + s.getName() + '" -> ' + s.getLastRow() + ' filas'));
  Logger.log('obtenerImpuestos: ' + obtenerImpuestos().length + ' filas');
  Logger.log('obtenerSueldos: ' + obtenerSueldos().length + ' filas');
  Logger.log('obtenerNotas: ' + obtenerNotas().length + ' notas');
}

// ============================================
// IMPUESTOS
// ============================================

function fechaATime_(s) {
  const m = String(s || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)).getTime() : 0;
}

function obtenerImpuestos() {
  try {
    const sh = getSpreadsheet().getSheetByName('Hoja 2');
    if (!sh) { Logger.log("Error: No se encontró la hoja 'Hoja 2'"); return []; }
    const lastRow = sh.getLastRow();
    if (lastRow < 2) { Logger.log('No hay datos en la hoja'); return []; }
    const datos = sh.getRange(2, 1, lastRow - 1, 6).getDisplayValues()
      .filter(fila => fila[0] !== '');
    datos.sort((a, b) => fechaATime_(a[1]) - fechaATime_(b[1]));
    Logger.log('Impuestos obtenidos: ' + datos.length + ' filas');
    return datos;
  } catch (error) { Logger.log('Error en obtenerImpuestos: ' + error); return []; }
}

function agregarImpuesto(imp, venc, monto, medio) {
  try {
    if (!imp || !venc || !monto || !medio) throw new Error('Faltan campos obligatorios');
    const sh = getSpreadsheet().getSheetByName('Hoja 2');
    if (!sh) throw new Error("No se encontró la hoja 'Hoja 2'");
    let fechaFormateada = venc;
    if (venc.includes('-')) {
      const p = venc.split('-');
      fechaFormateada = p[2] + '/' + p[1] + '/' + p[0];
    }
    const s = String(monto).trim();
    let montoLimpio = s.includes(',')
      ? parseFloat(s.replace(/\./g, '').replace(',', '.'))   // "1.234,56"
      : parseFloat(s);                                       // "1234.56"
    if (isNaN(montoLimpio)) montoLimpio = 0;
    sh.appendRow([imp, fechaFormateada, montoLimpio, medio, 'PENDIENTE', '']);
    return true;
  } catch (error) { Logger.log('Error en agregarImpuesto: ' + error); throw error; }
}

function marcarComoPagado(impuesto, vencimiento, monto, medio) {
  try {
    const sh = getSpreadsheet().getSheetByName('Hoja 2');
    if (!sh) throw new Error("No se encontró la hoja 'Hoja 2'");
    const lastRow = sh.getLastRow();
    if (lastRow < 2) throw new Error('No hay datos en la hoja');
    const datos = sh.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
    for (let i = 0; i < datos.length; i++) {
      if (datos[i][0] === impuesto && datos[i][1] === vencimiento && datos[i][2] === monto &&
          datos[i][3] === medio && (datos[i][4] === 'PENDIENTE' || datos[i][4] === 'VENCIDO SIN PAGAR')) {
        sh.getRange(i + 2, 5).setValue('PAGADO');
        return true;
      }
    }
    throw new Error('No se encontró el impuesto para marcar como pagado');
  } catch (error) { Logger.log('Error en marcarComoPagado: ' + error); throw error; }
}

function eliminarImpuesto(impuesto, vencimiento, monto, medio) {
  try {
    const sh = getSpreadsheet().getSheetByName('Hoja 2');
    if (!sh) throw new Error("No se encontró la hoja 'Hoja 2'");
    const lastRow = sh.getLastRow();
    if (lastRow < 2) throw new Error('No hay datos en la hoja');
    const datos = sh.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
    for (let i = 0; i < datos.length; i++) {
      if (datos[i][0] === impuesto && datos[i][1] === vencimiento &&
          datos[i][2] === monto && datos[i][3] === medio) {
        sh.deleteRow(i + 2);
        return true;
      }
    }
    throw new Error('No se encontró el impuesto para eliminar');
  } catch (error) { Logger.log('Error en eliminarImpuesto: ' + error); throw error; }
}

function obtenerSugerenciasImpuestos() {
  try {
    const sh = getSpreadsheet().getSheetByName('Hoja 2');
    if (!sh) return [];
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return [];
    const nombres = sh.getRange(2, 1, lastRow - 1, 1).getDisplayValues()
      .map(f => f[0]).filter(n => n !== '');
    return [...new Set(nombres)].sort((a, b) => a.localeCompare(b, 'es'));
  } catch (error) { Logger.log('Error en obtenerSugerenciasImpuestos: ' + error); return []; }
}

// ============================================
// SUELDOS
// Columnas: A Período, B Fecha, C Básico, D Hs semanales, E % Aumento,
// F % Antigüedad, G Antigüedad $, H Hs extras, I Valor hora extra,
// J Total hs extras, K Aportes, L Adelantos, M Medio aguinaldo,
// N Bonos no rem., O Bonos rem., P Otros, Q Desc. otros,
// R Sueldo bruto, S Sueldo neto, T Notas
// ============================================

const HEADERS_SUELDOS_ = ['Período', 'Fecha', 'Sueldo Básico', 'Horas Semanales', '% Aumento', '% Antigüedad', 'Antigüedad $', 'Horas Extras (cant)', 'Valor Hora Extra', 'Total Horas Extras', 'Aportes', 'Adelantos', 'Medio Aguinaldo', 'Bonos No Remunerativos', 'Bonos Remunerativos', 'Otros', 'Descripción Otros', 'Sueldo Bruto', 'Sueldo Neto', 'Notas'];

function formatoSueldos_(sh) {
  sh.getRange('A:A').setNumberFormat('@');          // Período como texto
  sh.getRange('B:B').setNumberFormat('dd/mm/yyyy');
  sh.getRange('C:T').setNumberFormat('#,##0.00');
  sh.getRange('E:E').setNumberFormat('@');          // "% Aumento" como texto ("10%")
  sh.getRange('Q:Q').setNumberFormat('@');
  sh.getRange('T:T').setNumberFormat('@');
}

function inicializarHojaSueldos() {
  try {
    const ss = getSpreadsheet();
    let sh = ss.getSheetByName('Sueldos');
    if (!sh) {
      sh = ss.insertSheet('Sueldos');
      sh.getRange(1, 1, 1, 20).setValues([HEADERS_SUELDOS_])
        .setBackground('#0f1419').setFontColor('#ffffff').setFontWeight('bold');
      sh.setColumnWidths(1, 20, 120);
      formatoSueldos_(sh);
    }
    return sh;
  } catch (error) { Logger.log('Error al inicializar Sueldos: ' + error); throw error; }
}

function fechaSueldoStr_(valor, display) {
  return valor instanceof Date
    ? Utilities.formatDate(valor, Session.getScriptTimeZone(), 'dd/MM/yyyy')
    : display;
}

// Devuelve números reales para las columnas numéricas y texto para el resto.
function obtenerSueldos() {
  try {
    const sh = inicializarHojaSueldos();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return [];
    const rng = sh.getRange(2, 1, lastRow - 1, 20);
    const vals = rng.getValues();
    const disp = rng.getDisplayValues();
    const textCols = [0, 4, 16, 19];
    const out = [];
    vals.forEach((r, i) => {
      if (r[0] === '' && r[1] === '') return;       // fila vacía
      const fila = r.map((v, c) => {
        if (c === 1) return fechaSueldoStr_(v, disp[i][1]);
        if (textCols.includes(c)) return disp[i][c];
        return typeof v === 'number' ? v : (parseFloat(v) || 0);
      });
      fila.push(r[1] instanceof Date ? r[1].getTime() : fechaATime_(disp[i][1]));
      out.push(fila);
    });
    out.sort((a, b) => b[20] - a[20]);              // más reciente primero
    return out.map(f => f.slice(0, 20));
  } catch (error) { Logger.log('Error al obtener sueldos: ' + error); return []; }
}

function guardarSueldo(sueldo) {
  try {
    const { periodo, fecha, basico, horasSemanales, aumento, antiguedadPorc, horasExtrasCant,
            valorHoraExtra, aportes, adelantos, aguinaldo, bonoNoRem, bonoRem, otros, otrosDesc, notas } = sueldo;
    if (!periodo || !fecha || !basico) throw new Error('Período, fecha y sueldo básico son obligatorios');
    const sh = inicializarHojaSueldos();
    const n = sh.getLastRow() + 1;
    const [y, m, d] = String(fecha).split('-').map(Number);   // evita el corrimiento de un día por UTC
    sh.appendRow([
      periodo,
      new Date(y, m - 1, d),
      Number(basico) || 0,
      Number(horasSemanales) || 0,
      aumento || '',
      Number(antiguedadPorc) || 0,
      `=C${n}*F${n}/100`,
      Number(horasExtrasCant) || 0,
      Number(valorHoraExtra) || 0,
      `=H${n}*I${n}`,
      Number(aportes) || 0,
      Number(adelantos) || 0,
      Number(aguinaldo) || 0,
      Number(bonoNoRem) || 0,
      Number(bonoRem) || 0,
      Number(otros) || 0,
      otrosDesc || '',
      `=C${n}+G${n}+J${n}+M${n}+N${n}+O${n}+P${n}`,   // Bruto (R)
      `=R${n}-K${n}-L${n}`,                            // Neto (S)
      notas || ''
    ]);
    return true;
  } catch (error) { Logger.log('Error en guardarSueldo: ' + error); throw error; }
}

function obtenerEstadisticasSueldos() {
  const vacio = { promedioNeto: 0, totalAnual: 0, maxNeto: 0, maxPeriodo: '', antiguedadActual: 0 };
  try {
    const data = obtenerSueldos();                  // ordenado, más reciente primero
    if (!data.length) return vacio;
    const anio = String(new Date().getFullYear());
    let suma = 0, totalAnual = 0, maxNeto = 0, maxPeriodo = '';
    data.forEach(row => {
      const neto = Number(row[18]) || 0;
      suma += neto;
      if (String(row[1]).endsWith(anio)) totalAnual += neto;
      if (neto > maxNeto) { maxNeto = neto; maxPeriodo = row[0] || ''; }
    });
    return {
      promedioNeto: suma / data.length,
      totalAnual: totalAnual,
      maxNeto: maxNeto,
      maxPeriodo: maxPeriodo,
      antiguedadActual: Number(data[0][5]) || 0
    };
  } catch (error) { Logger.log('Error en obtenerEstadisticasSueldos: ' + error); return vacio; }
}

function eliminarSueldo(periodo, fecha) {
  try {
    const sh = inicializarHojaSueldos();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) throw new Error('No hay sueldos para eliminar');
    const rng = sh.getRange(2, 1, lastRow - 1, 2);
    const vals = rng.getValues();
    const disp = rng.getDisplayValues();
    for (let i = 0; i < vals.length; i++) {
      if (disp[i][0] === periodo && fechaSueldoStr_(vals[i][1], disp[i][1]) === fecha) {
        sh.deleteRow(i + 2);
        return true;
      }
    }
    throw new Error('No se encontró el sueldo para eliminar');
  } catch (error) { Logger.log('Error en eliminarSueldo: ' + error); throw error; }
}

// Borra TODO el contenido de "Sueldos" y carga el histórico 2017-2026 (120 registros).
function migrarTodosLosSueldos() {
  try {
    const sh = inicializarHojaSueldos();
    sh.clearContents();
    sh.getRange(1, 1, 1, 20).setValues([HEADERS_SUELDOS_]);
    formatoSueldos_(sh);
    const historicos = [
      ['Enero 2017','01/01/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Febrero 2017','01/02/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Marzo 2017','01/03/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Abril 2017','01/04/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Mayo 2017','01/05/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Junio 2017','01/06/2017',25000,35,'',0,0,0,0,0,3000,0,12500,0,0,0,'',37500,34500,'Medio aguinaldo'],
      ['Julio 2017','01/07/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Agosto 2017','01/08/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Septiembre 2017','01/09/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Octubre 2017','01/10/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Noviembre 2017','01/11/2017',25000,35,'',0,0,0,0,0,3000,0,0,0,0,0,'',25000,22000,''],
      ['Diciembre 2017','01/12/2017',25000,35,'',0,0,0,0,0,3000,0,12500,0,0,0,'',37500,34500,'Medio aguinaldo + aguinaldo'],
      ['Enero 2018','01/01/2018',27500,35,'10%',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,'Aumento 10%'],
      ['Febrero 2018','01/02/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Marzo 2018','01/03/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Abril 2018','01/04/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Mayo 2018','01/05/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Junio 2018','01/06/2018',27500,35,'',0,0,0,0,0,3300,0,13750,0,0,0,'',41250,37950,''],
      ['Julio 2018','01/07/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Agosto 2018','01/08/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Septiembre 2018','01/09/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Octubre 2018','01/10/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Noviembre 2018','01/11/2018',27500,35,'',0,0,0,0,0,3300,0,0,0,0,0,'',27500,24200,''],
      ['Diciembre 2018','01/12/2018',27500,35,'',0,0,0,0,0,3300,0,13750,0,0,0,'',41250,37950,''],
      ['Enero 2019','01/01/2019',32000,35,'16.4%',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Febrero 2019','01/02/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Marzo 2019','01/03/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Abril 2019','01/04/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Mayo 2019','01/05/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Junio 2019','01/06/2019',32000,35,'',0,0,0,0,0,3840,0,16000,0,0,0,'',48000,44160,''],
      ['Julio 2019','01/07/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Agosto 2019','01/08/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Septiembre 2019','01/09/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Octubre 2019','01/10/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Noviembre 2019','01/11/2019',32000,35,'',0,0,0,0,0,3840,0,0,0,0,0,'',32000,28160,''],
      ['Diciembre 2019','01/12/2019',32000,35,'',0,0,0,0,0,3840,0,16000,0,0,0,'',48000,44160,''],
      ['Enero 2020','01/01/2020',40000,35,'25%',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Febrero 2020','01/02/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Marzo 2020','01/03/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,'Pandemia'],
      ['Abril 2020','01/04/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Mayo 2020','01/05/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Junio 2020','01/06/2020',40000,35,'',0,0,0,0,0,4800,0,20000,0,0,0,'',60000,55200,''],
      ['Julio 2020','01/07/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Agosto 2020','01/08/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Septiembre 2020','01/09/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Octubre 2020','01/10/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Noviembre 2020','01/11/2020',40000,35,'',0,0,0,0,0,4800,0,0,0,0,0,'',40000,35200,''],
      ['Diciembre 2020','01/12/2020',40000,35,'',0,0,0,0,0,4800,0,20000,0,0,0,'',60000,55200,''],
      ['Enero 2021','01/01/2021',50000,35,'25%',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Febrero 2021','01/02/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Marzo 2021','01/03/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Abril 2021','01/04/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Mayo 2021','01/05/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Junio 2021','01/06/2021',50000,35,'',0,0,0,0,0,6000,0,25000,0,0,0,'',75000,69000,''],
      ['Julio 2021','01/07/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Agosto 2021','01/08/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Septiembre 2021','01/09/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Octubre 2021','01/10/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Noviembre 2021','01/11/2021',50000,35,'',0,0,0,0,0,6000,0,0,0,0,0,'',50000,44000,''],
      ['Diciembre 2021','01/12/2021',50000,35,'',0,0,0,0,0,6000,0,25000,0,0,0,'',75000,69000,''],
      ['Enero 2022','01/01/2022',65000,35,'30%',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Febrero 2022','01/02/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Marzo 2022','01/03/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Abril 2022','01/04/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Mayo 2022','01/05/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Junio 2022','01/06/2022',65000,35,'',0,0,0,0,0,7800,0,32500,0,0,0,'',97500,89700,''],
      ['Julio 2022','01/07/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Agosto 2022','01/08/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Septiembre 2022','01/09/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Octubre 2022','01/10/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Noviembre 2022','01/11/2022',65000,35,'',0,0,0,0,0,7800,0,0,0,0,0,'',65000,57200,''],
      ['Diciembre 2022','01/12/2022',65000,35,'',0,0,0,0,0,7800,0,32500,0,0,0,'',97500,89700,''],
      ['Enero 2023','01/01/2023',85000,35,'30.8%',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Febrero 2023','01/02/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Marzo 2023','01/03/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Abril 2023','01/04/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Mayo 2023','01/05/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Junio 2023','01/06/2023',85000,35,'',0,0,0,0,0,10200,0,42500,0,0,0,'',127500,117300,''],
      ['Julio 2023','01/07/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Agosto 2023','01/08/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Septiembre 2023','01/09/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Octubre 2023','01/10/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Noviembre 2023','01/11/2023',85000,35,'',0,0,0,0,0,10200,0,0,0,0,0,'',85000,74800,''],
      ['Diciembre 2023','01/12/2023',85000,35,'',0,0,0,0,0,10200,0,42500,0,0,0,'',127500,117300,''],
      ['Enero 2024','01/01/2024',120000,35,'41.2%',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Febrero 2024','01/02/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Marzo 2024','01/03/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Abril 2024','01/04/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Mayo 2024','01/05/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Junio 2024','01/06/2024',120000,35,'',0,0,0,0,0,14400,0,60000,0,0,0,'',180000,165600,''],
      ['Julio 2024','01/07/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Agosto 2024','01/08/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Septiembre 2024','01/09/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Octubre 2024','01/10/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Noviembre 2024','01/11/2024',120000,35,'',0,0,0,0,0,14400,0,0,0,0,0,'',120000,105600,''],
      ['Diciembre 2024','01/12/2024',120000,35,'',0,0,0,0,0,14400,0,60000,0,0,0,'',180000,165600,''],
      ['Enero 2025','01/01/2025',165000,35,'37.5%',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Febrero 2025','01/02/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Marzo 2025','01/03/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Abril 2025','01/04/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Mayo 2025','01/05/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Junio 2025','01/06/2025',165000,35,'',0,0,0,0,0,19800,0,82500,0,0,0,'',247500,227700,''],
      ['Julio 2025','01/07/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Agosto 2025','01/08/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Septiembre 2025','01/09/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Octubre 2025','01/10/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Noviembre 2025','01/11/2025',165000,35,'',0,0,0,0,0,19800,0,0,0,0,0,'',165000,145200,''],
      ['Diciembre 2025','01/12/2025',165000,35,'',0,0,0,0,0,19800,0,82500,0,0,0,'',247500,227700,''],
      ['Enero 2026','01/01/2026',220000,35,'33.3%',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Febrero 2026','01/02/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Marzo 2026','01/03/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Abril 2026','01/04/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Mayo 2026','01/05/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Junio 2026','01/06/2026',220000,35,'',0,0,0,0,0,26400,0,110000,0,0,0,'',330000,303600,''],
      ['Julio 2026','01/07/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Agosto 2026','01/08/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Septiembre 2026','01/09/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Octubre 2026','01/10/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Noviembre 2026','01/11/2026',220000,35,'',0,0,0,0,0,26400,0,0,0,0,0,'',220000,193600,''],
      ['Diciembre 2026','01/12/2026',220000,35,'',0,0,0,0,0,26400,0,110000,0,0,0,'',330000,303600,'']
    ];
    const filas = historicos.map(r => {
      const f = r.slice();
      const p = String(f[1]).split('/').map(Number);   // dd/mm/yyyy -> Date real
      f[1] = new Date(p[2], p[1] - 1, p[0]);
      return f;
    });
    sh.getRange(2, 1, filas.length, 20).setValues(filas);
    Logger.log('Migración completada: ' + filas.length + ' registros insertados');
    return filas.length;
  } catch (error) { Logger.log('Error en migrarTodosLosSueldos: ' + error); throw error; }
}

function verificarMigracion() {
  const data = obtenerSueldos();
  const years = new Set(data.map(r => String(r[1]).slice(-4)));
  Logger.log('Total registros: ' + data.length);
  Logger.log('Años: ' + Array.from(years).sort().join(', '));
}

// ============================================
// NOTAS  (hoja "Notas": A Fecha, B Título, C Contenido, D ID)
// ============================================

function inicializarHojaNotas() {
  try {
    const ss = getSpreadsheet();
    let sh = ss.getSheetByName('Notas');
    if (!sh) {
      sh = ss.insertSheet('Notas');
      sh.getRange(1, 1, 1, 4).setValues([['Fecha', 'Nota', 'Etiquetas', 'ID']])
        .setBackground('#0f1419').setFontColor('#ffffff').setFontWeight('bold');
      sh.setColumnWidth(1, 150);
      sh.setColumnWidth(2, 300);
      sh.setColumnWidth(3, 400);
      sh.setColumnWidth(4, 200);
      sh.getRange('A:A').setNumberFormat('@');         // la fecha queda como texto exacto
    }
    return sh;
  } catch (error) { Logger.log('Error inicializarHojaNotas: ' + error); throw error; }
}

// El Index espera cada nota como [titulo, contenido, fecha, id]
function obtenerNotas() {
  try {
    const sh = inicializarHojaNotas();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return [];
    const datos = sh.getRange(2, 1, lastRow - 1, 4).getDisplayValues()
      .filter(f => f[1] !== '');
    datos.sort((a, b) => fechaATime_(b[0]) - fechaATime_(a[0]));
    return datos.map(f => [f[1], f[2], f[0], f[3]]);
  } catch (error) { Logger.log('Error en obtenerNotas: ' + error); return []; }
}

function guardarNota(titulo, contenido) {
  try {
    const sh = inicializarHojaNotas();
    if (!titulo || titulo.trim() === '') throw new Error('El título no puede estar vacío');
    const fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
    sh.appendRow([fecha, titulo.trim(), (contenido || '').trim(), Utilities.getUuid()]);
    return true;
  } catch (error) { Logger.log('Error en guardarNota: ' + error); throw error; }
}

function eliminarNota(titulo, contenido, fecha) {
  try {
    const sh = inicializarHojaNotas();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) throw new Error('No hay notas para eliminar');
    const datos = sh.getRange(2, 1, lastRow - 1, 4).getDisplayValues();
    for (let i = 0; i < datos.length; i++) {
      if (datos[i][1] === titulo && datos[i][0] === fecha) {
        sh.deleteRow(i + 2);
        return true;
      }
    }
    throw new Error('No se encontró la nota para eliminar');
  } catch (error) { Logger.log('Error en eliminarNota: ' + error); throw error; }
}
