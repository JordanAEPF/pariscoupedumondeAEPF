const ADMIN_CODE = 'CHANGE_MOI_2026';
const PARTICIPANTS = ['Vivi95130','Marion H','IngridLo','Directricesupportrice','Lauuu','Nana13','Fanny M','LaParisienne','Solène R','Alba','Valy','Valou the Best','Nanon','Tina','Cleeem','AnneVPT'];

function doGet(e) {
  const p = e.parameter;
  const callback = p.callback || 'callback';
  let payload;
  try {
    if (p.action === 'draw') payload = draw_(p.participant, p.points);
    else if (p.action === 'status') payload = status_();
    else if (p.action === 'admin') payload = admin_(p.code);
    else if (p.action === 'reset') payload = reset_(p.code);
    else payload = { ok:false, message:'Action inconnue' };
  } catch (err) {
    payload = { ok:false, message:String(err && err.message ? err.message : err) };
  }
  return ContentService
    .createTextOutput(callback + '(' + JSON.stringify(payload) + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Résultats');
  if (!sh) sh = ss.insertSheet('Résultats');
  if (sh.getLastRow() === 0) sh.appendRow(['Participant', 'Points', 'Date']);
  return sh;
}

function rows_() {
  const sh = sheet_();
  const values = sh.getDataRange().getValues().slice(1);
  return values.filter(r => r[0]).map(r => ({ participant:String(r[0]), points:r[1], date:r[2] }));
}

function status_() {
  const done = rows_().map(r => r.participant);
  return { ok:true, done };
}

function draw_(participant, pointsRaw) {
  participant = String(participant || '').trim();
  if (!PARTICIPANTS.includes(participant)) return { ok:false, message:'Participant non reconnu.' };
  const sh = sheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const existing = rows_().find(r => r.participant === participant);
    if (existing) return { ok:false, message:'Ce pseudo a déjà participé.' };
    const points = String(pointsRaw || '1|5|10|15').split('|').map(Number).filter(n => !isNaN(n));
    const score = points[Math.floor(Math.random() * points.length)];
    const date = new Date();
    sh.appendRow([participant, score, date]);
    return { ok:true, participant, points:score, date:date.toISOString() };
  } finally {
    lock.releaseLock();
  }
}

function admin_(code) {
  if (String(code || '') !== ADMIN_CODE) return { ok:false, message:'Code admin incorrect.' };
  return { ok:true, results: rows_().map(r => ({ participant:r.participant, points:r.points, date:new Date(r.date).toISOString() })) };
}

function reset_(code) {
  if (String(code || '') !== ADMIN_CODE) return { ok:false, message:'Code admin incorrect.' };
  const sh = sheet_();
  sh.clear();
  sh.appendRow(['Participant', 'Points', 'Date']);
  return { ok:true };
}
