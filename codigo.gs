const SPREADSHEET_ID = "1XliavkL8k8invUM3gDDEmjNIMYwSGTGFCqA5JmBVXlk";
const SHEET_INVENTARIO = "Inventario";
const SHEET_HISTORIAL = "Historial";
const SHEET_REPOSICION = "Reposicion";

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('IPN - Gestión de Insumos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function inicializarHojas() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  let invSheet = ss.getSheetByName(SHEET_INVENTARIO);
  if (!invSheet) {
    invSheet = ss.insertSheet(SHEET_INVENTARIO);
    invSheet.appendRow(["ID", "NOMBRE", "LABORATORIO", "STOCK", "CATEGORIA", "COSTO", "PRECIO VENTA", "DEPOSITO", "STOCK MAX"]);
    invSheet.getRange("A1:I1").setFontWeight("bold").setBackground("#005696").setFontColor("white");
  }
  
  let histSheet = ss.getSheetByName(SHEET_HISTORIAL);
  if (!histSheet) {
    histSheet = ss.insertSheet(SHEET_HISTORIAL);
    histSheet.appendRow(["FECHA", "TIPO", "INSUMO", "DETALLE", "CANTIDAD", "PRECIO VENTA", "RESPONSABLE"]);
    histSheet.getRange("A1:G1").setFontWeight("bold").setBackground("#005696").setFontColor("white");
  }
  
  let repoSheet = ss.getSheetByName(SHEET_REPOSICION);
  if (!repoSheet) {
    repoSheet = ss.insertSheet(SHEET_REPOSICION);
    repoSheet.appendRow(["ID INSUMO", "PACIENTE", "FECHA", "NOMBRE", "CANTIDAD", "PRECIO"]);
    repoSheet.getRange("A1:F1").setFontWeight("bold").setBackground("#005696").setFontColor("white");
  }
  
  return "Hojas inicializadas exitosamente.";
}

function obtenerDatos() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  const invSheet = ss.getSheetByName(SHEET_INVENTARIO);
  let stock = [];
  if (invSheet && invSheet.getLastRow() > 1) {
    const invData = invSheet.getRange(2, 1, invSheet.getLastRow()-1, 9).getDisplayValues();
    stock = invData.map(r => ({
      id: parseInt(r[0]) || 0, 
      nombre: r[1], 
      lab: r[2], 
      cant: parseInt(r[3]) || 0, 
      cat: r[4], 
      costo: parseInt(r[5]) || 0, 
      precio: parseInt(r[6]) || 0, 
      deposito: r[7] || 'IPN', 
      stockMax: parseInt(r[8]) || 0
    }));
  }

  const histSheet = ss.getSheetByName(SHEET_HISTORIAL);
  let movimientos = [];
  if (histSheet && histSheet.getLastRow() > 1) {
    const histData = histSheet.getRange(2, 1, histSheet.getLastRow()-1, 7).getDisplayValues();
    movimientos = histData.map(r => ({
      fecha: r[0], tipo: r[1], item: r[2], detalle: r[3], cant: parseInt(r[4]) || 0, precioVenta: parseInt(r[5]) || 0, user: r[6]
    }));
  }

  const repoSheet = ss.getSheetByName(SHEET_REPOSICION);
  let reposiciones = [];
  if (repoSheet && repoSheet.getLastRow() > 1) {
    const repoData = repoSheet.getRange(2, 1, repoSheet.getLastRow()-1, 6).getDisplayValues();
    reposiciones = repoData.map((r, index) => ({
      repoId: index + 2,
      id: parseInt(r[0]) || 0, paciente: r[1], fechaShort: r[2], nombre: r[3], cantidad: parseInt(r[4]) || 0, precio: parseInt(r[5]) || 0
    }));
  }

  return { stock: stock, movimientos: movimientos, reposiciones: reposiciones };
}

function registrarTransaccion(tipo, data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const invSheet = ss.getSheetByName(SHEET_INVENTARIO);
  const histSheet = ss.getSheetByName(SHEET_HISTORIAL);
  const repoSheet = ss.getSheetByName(SHEET_REPOSICION);
  
  const fechaCompleta = new Date().toLocaleString("es-PY");
  const fechaCorta = new Date().toLocaleDateString("es-PY");

  if (tipo === 'EGRESO') {
    data.items.forEach(item => {
      actualizarStock(invSheet, item.id, -item.cantidad);
      histSheet.appendRow([
        fechaCompleta, "EGRESO", item.nombre, 
        `Pte: ${data.paciente} | Cx: ${data.cirugia}`, 
        -item.cantidad, item.precio, data.personal
      ]);
      repoSheet.appendRow([item.id, data.paciente, fechaCorta, item.nombre, item.cantidad, item.precio]);
    });
  } 
  else if (tipo === 'INGRESO') {
    actualizarStockYPrecios(invSheet, data.id, data.cant, data.costo, data.precioVenta);
    histSheet.appendRow([
      fechaCompleta, "INGRESO", data.nombre, 
      `Carga: ${data.lote || 'N/A'}`, 
      data.cant, data.precioVenta, "Depósito"
    ]);
  }
  else if (tipo === 'ALTA') {
    invSheet.appendRow([data.id, data.nombre, data.lab, data.cant, data.cat, data.costo, data.precio, data.deposito || 'IPN', data.stockMax || 0]);
    histSheet.appendRow([
      fechaCompleta, "ALTA", data.nombre, "Nuevo registro en sistema", data.cant, data.precio, "Admin"
    ]);
  }
  else if (tipo === 'EDICION') {
    actualizarInsumoCompleto(invSheet, data);
    histSheet.appendRow([
      fechaCompleta, "MODIFICACION", data.nombre, 
      `Edición manual de datos`, 0, data.precio, "Admin"
    ]);
  }
  else if (tipo === 'ELIMINAR') { // <--- AQUÍ SE AGREGA LA LÓGICA DE BORRADO
    borrarInsumoBackend(invSheet, data.id);
    histSheet.appendRow([
      fechaCompleta, "ELIMINACION", data.nombre, 
      `Producto eliminado del sistema`, 0, 0, "Admin"
    ]);
  }
  else if (tipo === 'REPOSICION') {
    actualizarStock(invSheet, data.id, data.cantidad);
    histSheet.appendRow([
      fechaCompleta, "REPOSICION", data.nombre, 
      `Repuesto de carga paciente: ${data.paciente}`, data.cantidad, data.precio, "Reposición"
    ]);
    borrarReposicion(repoSheet, data.id, data.paciente, data.cantidad);
  }
  
  return obtenerDatos();
}

function actualizarStock(sheet, id, cantidadCambio) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      const currentStock = parseInt(data[i][3]) || 0;
      sheet.getRange(i + 1, 4).setValue(currentStock + cantidadCambio);
      break;
    }
  }
}

function actualizarStockYPrecios(sheet, id, cantidadCambio, costo, precio) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      const currentStock = parseInt(data[i][3]) || 0;
      sheet.getRange(i + 1, 4).setValue(currentStock + cantidadCambio);
      sheet.getRange(i + 1, 6).setValue(costo);
      sheet.getRange(i + 1, 7).setValue(precio);
      break;
    }
  }
}

function actualizarInsumoCompleto(sheet, data) {
  const rangeData = sheet.getDataRange().getValues();
  for (let i = 1; i < rangeData.length; i++) {
    if (rangeData[i][0] == data.id) {
      sheet.getRange(i + 1, 2).setValue(data.nombre);
      sheet.getRange(i + 1, 3).setValue(data.lab);
      sheet.getRange(i + 1, 4).setValue(data.cant);
      sheet.getRange(i + 1, 5).setValue(data.cat);
      sheet.getRange(i + 1, 6).setValue(data.costo);
      sheet.getRange(i + 1, 7).setValue(data.precio);
      sheet.getRange(i + 1, 8).setValue(data.deposito);
      sheet.getRange(i + 1, 9).setValue(data.stockMax);
      break;
    }
  }
}

// NUEVO: Función auxiliar que borra la fila real en tu hoja de cálculo
function borrarInsumoBackend(sheet, id) {
  const data = sheet.getDataRange().getValues();
  // Recorremos de abajo hacia arriba para evitar problemas con los números de fila
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] == id) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
}

function borrarReposicion(sheet, id, paciente, cantidad) {
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] == id && data[i][1] == paciente && data[i][4] == cantidad) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
}