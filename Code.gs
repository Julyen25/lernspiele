/**
 * Lernspiele Cycle 3.2 – réception des résultats dans Google Sheets
 * À coller dans : Extensions → Apps Script (remplacer tout le contenu).
 * Feuille « Résultats » : une ligne par partie.
 * Feuille « Élèves » : colonne A = numéro, colonne B = prénom (à remplir par l'enseignant ; les prénoms ne quittent jamais ce tableau).
 */
const RES = 'Résultats', ELEVES = 'Élèves';
const HEAD = ['Date', 'N°', 'Prénom', 'Jeu', 'Étape', 'Mode', 'Points', 'Sur', 'Boss', 'Complet', 'Tablette', 'ID'];

function setup_() {
  const ss = SpreadsheetApp.getActive();
  let r = ss.getSheetByName(RES);
  if (!r) { r = ss.insertSheet(RES); }
  if (r.getLastRow() === 0) { r.appendRow(HEAD); r.setFrozenRows(1); r.getRange(1, 1, 1, HEAD.length).setFontWeight('bold'); }
  let e = ss.getSheetByName(ELEVES);
  if (!e) {
    e = ss.insertSheet(ELEVES);
    e.appendRow(['N°', 'Prénom']);
    for (let i = 1; i <= 17; i++) e.appendRow([i, '']);
    e.setFrozenRows(1); e.getRange(1, 1, 1, 2).setFontWeight('bold');
  }
  return r;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const r = setup_();
    const data = JSON.parse(e.postData.contents || '{}');
    const rows = Array.isArray(data.rows) ? data.rows.slice(0, 500) : [];
    const last = r.getLastRow();
    const known = new Set(last > 1 ? r.getRange(2, 12, last - 1, 1).getValues().map(v => String(v[0])) : []);
    const out = [];
    rows.forEach(x => {
      if (!x || !x.id || known.has(String(x.id))) return;
      known.add(String(x.id));
      const n = Number(x.eleve) || '';
      const d = new Date(x.date);
      out.push([isNaN(d) ? '' : d, n, '', String(x.jeu || '').slice(0, 120), String(x.station || '').slice(0, 120),
        String(x.mode || ''), Number(x.points) || 0, Number(x.sur) || 0, String(x.boss || ''), String(x.complet || ''),
        String(x.tablette || '').slice(0, 12), String(x.id).slice(0, 40)]);
    });
    if (out.length) {
      const start = r.getLastRow() + 1;
      r.getRange(start, 1, out.length, HEAD.length).setValues(out);
      // prénom lu dans la feuille « Élèves »
      const f = out.map((_, i) => [`=IFERROR(VLOOKUP(B${start + i},'${ELEVES}'!A:B,2,FALSE),"")`]);
      r.getRange(start, 3, out.length, 1).setFormulas(f);
      r.getRange(start, 1, out.length, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    }
    return ContentService.createTextOutput('ok ' + out.length);
  } finally {
    lock.releaseLock();
  }
}

function doGet() { setup_(); return ContentService.createTextOutput('Lernspiele: OK'); }
