/**
 * Wite Brege - opslag van het paardenrooster in deze Google Sheet.
 * Tabblad "Rooster": Datum | Dag | Ochtend | Avond | Notitie
 * Uitrollen: Implementeren > Nieuwe implementatie > Web-app,
 *   uitvoeren als "Ik", toegang "Iedereen".
 */
var NAMEN = ['Yara', 'Prescilla', 'Melanie'];
var WD = ['zo', 'ma', 'di', 'wo', 'do', 'vr', 'za'];
var MND = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
var KOP = ['Datum', 'Dag', 'Ochtend', 'Avond', 'Notitie'];

function blad_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Rooster');
  if (!sh) {
    sh = ss.insertSheet('Rooster');
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(1, 1, 1, KOP.length).setValues([KOP]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function namen_(cel) {
  var set = String(cel || '').split(/[,+]/).map(function (s) { return s.trim(); });
  return NAMEN.filter(function (n) { return set.indexOf(n) > -1; });
}

function lees_(sh) {
  var v = sh.getDataRange().getValues(), tz = Session.getScriptTimeZone(), dagen = {};
  for (var i = 1; i < v.length; i++) {
    var d = v[i][0];
    if (d instanceof Date) d = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    d = String(d).trim();
    if (!/^\d{4}-\d\d-\d\d$/.test(d)) continue;
    var dag = { o: namen_(v[i][2]), a: namen_(v[i][3]), n: String(v[i][4] || '') };
    if (dag.o.length || dag.a.length || dag.n) dagen[d] = dag;
  }
  return dagen;
}

function schrijf_(sh, dagen) {
  var rijen = Object.keys(dagen).sort().filter(function (d) {
    var x = dagen[d]; return x.o.length || x.a.length || x.n;
  }).map(function (d) {
    var p = d.split('-'), dt = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])), x = dagen[d];
    return [d, WD[dt.getUTCDay()] + ' ' + (+p[2]) + ' ' + MND[+p[1] - 1], x.o.join(', '), x.a.join(', '), x.n];
  });
  var oud = sh.getLastRow() - 1;
  if (oud > 0) sh.getRange(2, 1, oud, KOP.length).clearContent();
  if (rijen.length) sh.getRange(2, 1, rijen.length, KOP.length).setValues(rijen);
}

function pasToe_(dagen, op) {
  if (!op || !/^\d{4}-\d\d-\d\d$/.test(op.d)) return;
  var dag = dagen[op.d] || (dagen[op.d] = { o: [], a: [], n: '' });
  if (op.t === 'note') {
    dag.n = String(op.text || '').slice(0, 200).replace(/^[=+\-@\s]+/, '');
    return;
  }
  if (op.t !== 'set' || (op.p !== 'o' && op.p !== 'a') || NAMEN.indexOf(op.n) < 0) return;
  var nu = dag[op.p].filter(function (n) { return n !== op.n; });
  if (op.on) nu.push(op.n);
  dag[op.p] = NAMEN.filter(function (n) { return nu.indexOf(n) > -1; });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, days: lees_(blad_()) });
}

function doPost(e) {
  var slot = LockService.getScriptLock();
  try {
    slot.waitLock(20000);
    var ops = JSON.parse(e.postData.contents).ops;
    if (!Array.isArray(ops) || ops.length > 2000) return json_({ ok: false, fout: 'ongeldig verzoek' });
    var sh = blad_(), dagen = lees_(sh);
    ops.forEach(function (op) { pasToe_(dagen, op); });
    schrijf_(sh, dagen);
    return json_({ ok: true, days: lees_(sh) });
  } catch (err) {
    return json_({ ok: false, fout: String(err) });
  } finally {
    try { slot.releaseLock(); } catch (x) {}
  }
}
