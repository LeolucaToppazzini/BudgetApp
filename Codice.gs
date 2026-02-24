// Valore di partenza fisso
const SALDO_INIZIALE = 4486.00;
const DATA_INIZIALE = "2026-02-01";

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('La Mia Finanza')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Funzione per includere file HTML (CSS o JS) dentro Index
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function aggiungiMovimento(dati) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let foglio = ss.getSheetByName("Movimenti") || ss.insertSheet("Movimenti");
  
  if (foglio.getLastRow() === 0) {
    foglio.appendRow(["Data", "Descrizione", "Macro-Tipo", "Tipologia", "Sottocategoria", "Importo"]);
  }

  const dataOggi = new Date();
  let cifra = parseFloat(dati.importo.replace(',', '.'));
  cifra = dati.macroTipo === "Uscita" ? -Math.abs(cifra) : Math.abs(cifra);
  
  foglio.appendRow([new Date(dataOggi.getFullYear(), dataOggi.getMonth(), dataOggi.getDate()), 
                    dati.descrizione, dati.macroTipo, dati.tipologia, dati.sottocategoria, cifra]);
  
  return "Registrato!";
}

function getHistoryData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const foglio = ss.getSheetByName("Movimenti") || ss.insertSheet("Movimenti");
  const dati = foglio.getDataRange().getValues();
  
  const riepilogo = {};
  
  // Saltiamo l'intestazione
  for (let i = 1; i < dati.length; i++) {
    const [data, desc, macro, tipo, sub, importo] = dati[i];
    if (!data) continue;

    const d = new Date(data);
    const anno = d.getFullYear();
    const mese = d.toLocaleString('it-IT', { month: 'long' });

    if (!riepilogo[anno]) riepilogo[anno] = {};
    if (!riepilogo[anno][mese]) riepilogo[anno][mese] = {};
    
    const chiaveSezione = `${macro} ${tipo}`.toLowerCase(); // es: "uscita fissa"
    
    if (!riepilogo[anno][mese][chiaveSezione]) riepilogo[anno][mese][chiaveSezione] = {};
    
    riepilogo[anno][mese][chiaveSezione][sub] = (riepilogo[anno][mese][chiaveSezione][sub] || 0) + parseFloat(importo);
  }
  
  return {
    dati: riepilogo,
    saldoPartenza: SALDO_INIZIALE
  };
}


function getRawData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const foglio = ss.getSheetByName("Movimenti");
  if (!foglio) return [];
  
  return foglio.getDataRange().getDisplayValues(); 
}