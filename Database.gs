/**
 * GESTIÓ DEL MAGATZEM DE DADES I CONTROL DE DUPLICITATS A GOOGLE SHEETS
 */

function getSheetBD() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME_FACTURES);
  
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME_FACTURES);
    sheet.appendRow([
      'ID Factura', 'Data Ingesta', 'Data Emissió', 'NIF Proveïdor', 
      'Nom Proveïdor', 'Nº Factura', 'Base Imposable (€)', 'IVA (€)', 
      'Total (€)', 'Concepte Anonimitzat', 'Partida Assignada', 
      'Estat', 'Enllaç Drive PDF', 'Motiu Incidència'
    ]);
    sheet.getRange(1, 1, 1, 14).setFontWeight('bold').setBackground('#1F4E78').setFontColor('#FFFFFF');
  }
  return sheet;
}

function comprovarDuplicat(nif, numFactura) {
  const sheet = getSheetBD();
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    const rowNif = String(data[i][3] || '').trim().toUpperCase();
    const rowNum = String(data[i][5] || '').trim().toUpperCase();
    
    if (rowNif === nif.trim().toUpperCase() && rowNum === numFactura.trim().toUpperCase()) {
      return true;
    }
  }
  return false;
}

function registrarFacturaASheets(r) {
  const sheet = getSheetBD();
  const idFactura = 'FAC-' + Utilities.formatDate(new Date(), 'GMT+1', 'yyyyMMddHHmmss');
  
  sheet.appendRow([
    idFactura,
    r.dataIngesta,
    r.dataEmissio,
    r.nif,
    r.proveidor,
    r.numFactura,
    r.baseImposable,
    r.iva,
    r.total,
    r.concepte,
    r.partida,
    r.estat,
    r.driveUrl,
    ''
  ]);
}

function obtenirFacturesPerDashboard() {
  const sheet = getSheetBD();
  const data = sheet.getDataRange().getValues();
  const factures = [];
  
  for (let i = 1; i < data.length; i++) {
    // Formata obligatòriament les dates com a string per evitar errors de serialització JSON
    const dataIngestaRaw = data[i][1];
    let dataIngestaFormatted = '';
    if (dataIngestaRaw instanceof Date) {
      dataIngestaFormatted = Utilities.formatDate(dataIngestaRaw, 'GMT+1', 'dd/MM/yyyy HH:mm');
    } else {
      dataIngestaFormatted = String(dataIngestaRaw || '');
    }

    const dataEmissioRaw = data[i][2];
    let dataEmissioFormatted = '';
    if (dataEmissioRaw instanceof Date) {
      dataEmissioFormatted = Utilities.formatDate(dataEmissioRaw, 'GMT+1', 'dd/MM/yyyy');
    } else {
      dataEmissioFormatted = String(dataEmissioRaw || '');
    }

    factures.push({
      rowIndex: i + 1,
      id: String(data[i][0] || ''),
      dataIngesta: dataIngestaFormatted,
      dataEmissio: dataEmissioFormatted,
      nif: String(data[i][3] || ''),
      proveidor: String(data[i][4] || ''),
      numFactura: String(data[i][5] || ''),
      base: parseFloat(data[i][6]) || 0,
      iva: parseFloat(data[i][7]) || 0,
      total: parseFloat(data[i][8]) || 0,
      concepte: String(data[i][9] || ''),
      partida: String(data[i][10] || ''),
      estat: String(data[i][11] || 'Pendent de Validació'),
      driveUrl: String(data[i][12] || ''),
      motiuIncidencia: String(data[i][13] || '')
    });
  }
  return factures;
}
