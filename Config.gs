/**
 * CONFIGURACIÓ GLOBAL DEL SISTEMA - MVP DIGITALITZACIÓ FACTURES DAD156-26
 */

const CONFIG = {
  // ID de la carpeta de Drive on es desaran les factures PDF
  DRIVE_FOLDER_ID: '1bf2MiGs7wPgzkkeESglEtoDLEdTxBLKF', 
  
  // ID de la fulla de càlcul BD_Factures_Centre (es detecta automàticament)
  SPREADSHEET_ID: SpreadsheetApp.getActiveSpreadsheet().getId(),
  
  // Nom de la pestanya principal de la base de dades
  SHEET_NAME_FACTURES: 'BD_Factures',
  
  // Cerca automàtica a Gmail (correus no llegits amb arxiu PDF/XML adjunt)
  GMAIL_QUERY: 'has:attachment is:unread',
  
  // Catàleg oficial de partides pressupostàries del centre
  PARTIDES: {
    PROA_MOTXILLA: 'PROA_2026_MOTXILLA',
    PROA_TALLERS: 'PROA_2026_TALLERS',
    ORDINARI_MATERIAL: 'ORDINARI_MATERIAL_DOCENT',
    ORDINARI_MANTENIMENT: 'ORDINARI_MANTENIMENT_IT',
    PENDENT: 'PENDENT_ASSIGNACIO'
  }
};
