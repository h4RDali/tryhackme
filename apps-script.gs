// Google Apps Script : reçoit les résultats du hackathon dans une Google Sheet.
// 1) Change la clé admin ci-dessous (garde-la secrète).
var KEY = 'D123456+0';
var NOM_FEUILLE = 'Resultats';

function feuille() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(NOM_FEUILLE) || ss.insertSheet(NOM_FEUILLE);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Date','Equipe','Statut','Niveau atteint','Temps total (s)','Erreurs','Sorties de page',
      'N1 (s)','N2 (s)','N3 (s)','N4 (s)','N5 (s)','N6 (s)','N7 (s)','N8 (s)','N9 (s)']);
  }
  return sh;
}

// Chaque joueur envoie son résultat ici (une ligne par joueur).
function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  feuille().appendRow([d.date, d.team, d.status, d.level, d.total, d.errors, d.leaves].concat(d.times));
  return ContentService.createTextOutput('ok');
}

// La page admin lit les résultats avec la clé.
function doGet(e) {
  var out = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);
  if (!e.parameter || e.parameter.key !== KEY) return out.setContent(JSON.stringify({error: 'denied'}));
  return out.setContent(JSON.stringify({rows: feuille().getDataRange().getDisplayValues()}));
}
