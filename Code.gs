var HEAD = ['Event','Category','Red','Blue','Green','Yellow'];

function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  t.admin = !!(e && e.parameter.page === 'admin');
  return t.evaluate()
    .setTitle('Inter House Competition 2027 – Saamasang Technical')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName('Results');
  if (!s) { s = ss.insertSheet('Results'); s.appendRow(HEAD); }
  return s;
}

function getResults() {
  return sheet_().getDataRange().getValues().slice(1).map(function (r, i) {
    return { row: i + 2, name: String(r[0]), cat: String(r[1]), p: r.slice(2, 6).map(Number) };
  }).filter(function (x) { return x.name && x.name !== 'TOTAL'; });
}

function check_(pw) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real || pw !== real) { Utilities.sleep(1500); throw new Error('Wrong password'); }
}

function clean_(t) {
  t = String(t).slice(0, 80);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function getState() {
  return { list: getResults(), done: PropertiesService.getScriptProperties().getProperty('FINISHED') === 'yes' };
}

// action: 'save' or 'delete'. ev.row is 0 for a new result.
function change(pw, action, ev) {
  check_(pw);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var props = PropertiesService.getScriptProperties();
    if (action === 'end' || action === 'reopen') {
      props.setProperty('FINISHED', action === 'end' ? 'yes' : 'no');
      return getState();
    }
    if (props.getProperty('FINISHED') === 'yes') throw new Error('Competition ended. Reopen scoring first.');
    var s = sheet_();
    if (ev.row && String(s.getRange(ev.row, 1).getValue()) !== ev.oldName)
      throw new Error('The list changed. Try again.');
    if (action === 'delete') s.deleteRow(ev.row);
    else {
      var row = [clean_(ev.name), clean_(ev.cat)].concat(ev.p.map(function (n) { return Number(n) || 0; }));
      if (ev.row) s.getRange(ev.row, 1, 1, 6).setValues([row]);
      else s.appendRow(row);
    }
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return getState();
}
