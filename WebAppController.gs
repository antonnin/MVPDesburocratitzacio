/**
 * CONTROLADOR DE LA WEB APP (HtmlService), APROVACIONS I GESTIÓ D'INCIDÈNCIES
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Gestió Econòmica i Facturació — Centre Educatiu')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function aprovarFactura(idFactura, partidaFinal) {
  try {
    const sheet = getSheetBD();
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(idFactura)) {
        sheet.getRange(i + 1, 11).setValue(partidaFinal || data[i][10]);
        sheet.getRange(i + 1, 12).setValue('Aprovada per Pagar');
        sheet.getRange(i + 1, 14).setValue('');
        return { success: true, message: 'Factura aprovada correctament per a pagar.' };
      }
    }
    return { success: false, message: 'No s\'ha trobat la factura especificada.' };
  } catch (e) {
    return { success: false, message: 'Error en aprovar: ' + e.toString() };
  }
}

function registrarIncidenciaFactura(idFactura, motiuIncidencia, correuNotificacio) {
  try {
    const sheet = getSheetBD();
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(idFactura)) {
        sheet.getRange(i + 1, 12).setValue('Incidència / Pendent d\'Esmena');
        sheet.getRange(i + 1, 14).setValue(motiuIncidencia);
        
        const numFactura = String(data[i][5]);
        const proveidor = String(data[i][4]);
        
        if (correuNotificacio) {
          const assumpte = `[REQUERIMENT D'ESMENA] Incidència en factura ${numFactura} - Centre Educatiu`;
          const cos = `Benvolgut/da,\n\nUs informem que s'ha detectat una incidència en la factura ${numFactura} corresponent a ${proveidor}.\n\nMotiu de la incidència:\n"${motiuIncidencia}"\n\nSi us plau, reviseu el document o envieu la rectificació corresponent responent a aquest correu electrònic per poder procedir amb la re-validació i pagament.\n\nAtentament,\nSecretaria del Centre Educatiu`;
          
          GmailApp.sendEmail(correuNotificacio, assumpte, cos);
        }
        
        return { success: true, message: 'Incidència registrada i notificació enviada.' };
      }
    }
    return { success: false, message: 'Factura no trobada.' };
  } catch (e) {
    return { success: false, message: 'Error en registrar incidència: ' + e.toString() };
  }
}

function recomprovarIncidenciaEsmenada(idFactura) {
  try {
    const sheet = getSheetBD();
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(idFactura)) {
        sheet.getRange(i + 1, 12).setValue('Pendent de Validació');
        return { success: true, message: 'Factura re-introduïda al flux de validació.' };
      }
    }
    return { success: false, message: 'Factura no trobada.' };
  } catch (e) {
    return { success: false, message: 'Error en re-validar: ' + e.toString() };
  }
}
