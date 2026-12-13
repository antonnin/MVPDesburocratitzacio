/**
 * GENERADOR D'EXPORTACIÓ CSV PER A ESFERA/SÈPIA I SALDOS EN TEMPS REAL
 */

function generarCsvEsfera() {
  try {
    const sheet = getSheetBD();
    const data = sheet.getDataRange().getValues();
    
    let csvLines = [];
    csvLines.push(['NIF', 'NomProveidor', 'DataEmissio', 'BaseImposable', 'IVA', 'Total', 'Partida', 'NumFactura'].join(';'));
    
    let comptador = 0;
    
    for (let i = 1; i < data.length; i++) {
      const estat = String(data[i][11] || '');
      if (estat === 'Aprovada per Pagar') {
        const nif = String(data[i][3] || '');
        const nom = String(data[i][4] || '');
        
        let dataE = data[i][2];
        if (dataE instanceof Date) {
          dataE = Utilities.formatDate(dataE, 'GMT+1', 'dd/MM/yyyy');
        } else {
          dataE = String(dataE || '');
        }
        
        const base = String(data[i][6] || '0').replace('.', ',');
        const iva = String(data[i][7] || '0').replace('.', ',');
        const total = String(data[i][8] || '0').replace('.', ',');
        const partida = String(data[i][10] || '');
        const numFac = String(data[i][5] || '');
        
        csvLines.push([nif, nom, dataE, base, iva, total, partida, numFac].join(';'));
        
        sheet.getRange(i + 1, 12).setValue('Exportada Esfera');
        comptador++;
      }
    }
    
    if (comptador === 0) {
      return { success: false, message: 'No hi ha factures aprovades pendents d\'exportar a Esfera.' };
    }
    
    const csvContent = csvLines.join('\n');
    const fileName = `Exportacio_Esfera_${Utilities.formatDate(new Date(), 'GMT+1', 'yyyyMMdd_HHmm')}.csv`;
    const blob = Utilities.newBlob(csvContent, 'text/csv', fileName);
    
    const folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    const csvFile = folder.createFile(blob);
    
    return { 
      success: true, 
      message: `S'han exportat ${comptador} factures a Esfera correctament.`,
      fileUrl: csvFile.getUrl(),
      csvContent: csvContent
    };
  } catch (e) {
    return { success: false, message: 'Error en generar CSV Esfera: ' + e.toString() };
  }
}

function obtenirSaldosPressupostaris() {
  const sheet = getSheetBD();
  const data = sheet.getDataRange().getValues();
  
  let saldos = {
    PROA_MOTXILLA: 0.0,
    PROA_TALLERS: 0.0,
    ORDINARI_MATERIAL: 0.0,
    ORDINARI_MANTENIMENT: 0.0,
    TOTAL_EXECUTAT: 0.0,
    TOTAL_FACTURES: 0,
    PENDENTS_VALIDACIO: 0,
    AMB_INCIDENCIA: 0
  };
  
  for (let i = 1; i < data.length; i++) {
    const total = parseFloat(data[i][8]) || 0;
    const partida = String(data[i][10] || '');
    const estat = String(data[i][11] || '');
    
    saldos.TOTAL_FACTURES++;
    
    if (estat === 'Pendent de Validació' || estat === '') saldos.PENDENTS_VALIDACIO++;
    if (estat && estat.includes('Incidència')) saldos.AMB_INCIDENCIA++;
    
    if (estat === 'Aprovada per Pagar' || estat === 'Exportada Esfera' || estat === 'Pagat') {
      saldos.TOTAL_EXECUTAT += total;
      if (partida === CONFIG.PARTIDES.PROA_MOTXILLA) saldos.PROA_MOTXILLA += total;
      if (partida === CONFIG.PARTIDES.PROA_TALLERS) saldos.PROA_TALLERS += total;
      if (partida === CONFIG.PARTIDES.ORDINARI_MATERIAL) saldos.ORDINARI_MATERIAL += total;
      if (partida === CONFIG.PARTIDES.ORDINARI_MANTENIMENT) saldos.ORDINARI_MANTENIMENT += total;
    }
  }
  
  return saldos;
}
