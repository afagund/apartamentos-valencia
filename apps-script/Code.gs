// Apartamentos em Valência: guarda as marcações da página na aba "Marcações".
// Colar em Extensões > Apps Script da planilha e implantar como App da Web
// (Executar como: eu; Quem pode acessar: qualquer pessoa).

const SHEET = 'Marcações';

function doGet() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  const last = sh.getLastRow();
  const state = {};
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 6).getValues().forEach(function (r) {
      const id = String(r[0]).trim();
      if (id) state[id] = { v: r[3] === true, fav: r[4] === true, nota: String(r[5] || '') };
    });
  }
  return json({ ok: true, state: state });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'json' }); }
  const id = String(body.id || '');
  if (!/^\d{5,12}$/.test(id)) return json({ ok: false, error: 'id' });

  var nota = String(body.nota || '').slice(0, 300);
  if (/^[=+\-@]/.test(nota)) nota = "'" + nota; // texto, nunca fórmula

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
    const last = sh.getLastRow();
    const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); }) : [];
    const i = ids.indexOf(id);
    if (i < 0) return json({ ok: false, error: 'unknown id' });
    sh.getRange(i + 2, 4, 1, 4).setValues([[body.v === true, body.fav === true, nota, new Date()]]);
  } finally {
    lock.releaseLock();
  }
  return json({ ok: true });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
