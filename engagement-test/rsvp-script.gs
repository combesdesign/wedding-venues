// Pete & Sarah engagement party: invite links, RSVPs and Shearers beds.
// Paste into Extensions > Apps Script in the "Engagement Party" Google Sheet.
// Guests tab: C Coming, D Can't come, E Notes, H ACCOM, M Invite link, N Bed claimed

const BEDS = 20;
const CLAIM_GROUP = 'Shearers Q';
const HOUSES = { 'Cottage': 'the Cottage', 'Tom & Susan House': 'Tom & Susan’s house',
  'School House': 'the School House', "Ted's": 'Ted’s', "Di's": 'Di’s' };

function doGet(e) {
  const g = sheet_(), rows = rows_(g);
  const hit = find_(rows, e && e.parameter && e.parameter.c);
  return json_(hit ? state_(rows, hit) : { ok: false });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const g = sheet_(), rows = rows_(g), hit = find_(rows, d.c);
    if (!hit) return json_({ ok: false });

    if (d.action === 'bed') {
      if (hit.v[7] !== CLAIM_GROUP) return json_({ ok: false });
      if (d.claim && hit.v[13] !== 'Yes' && claimed_(rows) >= BEDS) return json_(state_(rows, hit));
      set_(g, hit, 14, d.claim ? 'Yes' : '');
      if (d.claim) { set_(g, hit, 3, true); set_(g, hit, 4, false); }
    } else if (d.action === 'rsvp') {
      const coming = d.coming === 'yes';
      set_(g, hit, 3, coming);
      set_(g, hit, 4, !coming);
      if (!coming) set_(g, hit, 14, '');
      const extra = [];
      if (clean_(d.dietary)) extra.push('Dietary: ' + clean_(d.dietary));
      if (clean_(d.message)) extra.push('Message: ' + clean_(d.message));
      const note = String(hit.v[4] || '');
      const add = extra.filter(function (x) { return note.indexOf(x) === -1; });
      if (add.length) set_(g, hit, 5, (note ? [note] : []).concat(add).join(' | '));
    }
    SpreadsheetApp.flush();
    return json_(state_(rows, hit));
  } finally {
    lock.releaseLock();
  }
}

function sheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Guests'); }
function rows_(g) {
  return g.getRange(1, 1, g.getLastRow(), 14).getValues()
    .map(function (v, i) { return { row: i + 1, v: v }; });
}
function find_(rows, c) {
  if (!/^[a-z0-9]{8}$/.test(c || '')) return null;
  return rows.filter(function (r) { return String(r.v[12]).slice(-11) === '?c=' + c; })[0] || null;
}
function set_(g, hit, col, value) { g.getRange(hit.row, col).setValue(value); hit.v[col - 1] = value; }
function claimed_(rows) {
  return rows.filter(function (r) { return r.v[7] === CLAIM_GROUP && r.v[13] === 'Yes'; }).length;
}
function state_(rows, hit) {
  const a = String(hit.v[7] || ''), s = { ok: true, name: String(hit.v[0]) };
  if (a === CLAIM_GROUP) { s.stay = 'claim'; s.mine = hit.v[13] === 'Yes'; s.left = Math.max(0, BEDS - claimed_(rows)); }
  else if (HOUSES[a]) { s.stay = 'house'; s.place = HOUSES[a]; }
  else if (a === 'Camp') s.stay = 'camp';
  else if (a === 'Mudgee' || a === 'Rylstone') { s.stay = 'town'; s.place = a; }
  else s.stay = 'info';
  return s;
}
function clean_(s) { return String(s || '').replace(/^[=+\-@]+/, '').trim().slice(0, 300); }
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Run this once: gives every guest their own link in column M. Safe to run again.
const PAGE = 'https://combesdesign.github.io/wedding-venues/engagement-test/';
function makeLinks() {
  const g = sheet_(), rows = rows_(g);
  g.getRange('M4:N4').setValues([['Invite link', 'Bed claimed']]).setFontWeight('bold');
  for (let i = 4; i < rows.length; i++) {
    const v = rows[i].v;
    if (v[0] === 'Totals') break;
    if (!v[0] || (v[5] !== 'Guy' && v[5] !== 'Girl')) continue;
    const old = String(v[12]).match(/\?c=([a-z0-9]{8})$/);
    const code = old ? old[1] : Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    g.getRange(rows[i].row, 13).setValue(PAGE + '?c=' + code);
  }
}
