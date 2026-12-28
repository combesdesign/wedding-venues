// Pete & Sarah engagement party RSVPs
// Shearers beds: first 20 who ask get 'Yes' in column N of the Guests tab.
// Paste this whole file into Extensions > Apps Script in the "Engagement Party" Google Sheet.
// Every RSVP from the invite page:
//   1. adds a line to an "RSVPs" tab (created automatically)
//   2. ticks Coming or Can't come on the Guests tab when the name matches
//   3. fills in their email (if blank) and adds dietary needs to Notes

const GUESTS_TAB = 'Guests';
const RSVP_TAB = 'RSVPs';
const BEDS = 20;

function doGet() {
  const g = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(GUESTS_TAB);
  return json_({ ok: true, left: left_(g) });
}

function left_(g) {
  const taken = g.getRange(1, 14, g.getLastRow(), 1).getValues()
    .filter(function (r) { return r[0] === 'Yes'; }).length;
  return Math.max(0, BEDS - taken);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json_({ ok: true }); // spam trap

    const names = (d.names || [])
      .map(function (s) { return clean_(s, 80); })
      .filter(String)
      .slice(0, 8);
    if (!names.length) return json_({ ok: false, error: 'No name given' });

    const coming = d.coming === 'yes';
    const email = clean_(d.email, 120);
    const dietary = clean_(d.dietary, 300);
    const message = clean_(d.message, 1000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rs = rsvpSheet_(ss);
    const g = ss.getSheetByName(GUESTS_TAB);
    const last = g.getLastRow();
    const vals = g.getRange(1, 1, last, 5).getValues();

    g.getRange('N4').setValue('Bed claimed').setFontWeight('bold');
    let bed = '';

    const results = names.map(function (name, i) {
      const m = findRow_(vals, name), row = m.row;
      if (row) {
        g.getRange(row, 3).setValue(coming);
        g.getRange(row, 4).setValue(!coming);
        if (email && i === 0 && !vals[row - 1][1]) g.getRange(row, 2).setValue(email);
        if (dietary && coming) {
          const note = String(vals[row - 1][4] || '');
          const add = 'Dietary: ' + dietary;
          if (note.indexOf(add) === -1) g.getRange(row, 5).setValue(note ? note + ' | ' + add : add);
        }
      }
      // bed: only for people found on the list, and only while there are beds
      if (row) {
        const cell = g.getRange(row, 14), had = cell.getValue() === 'Yes';
        const want = coming && d.stay === 'bed';
        const got = want && (had || left_(g) > 0);
        cell.setValue(got ? 'Yes' : '');
        SpreadsheetApp.flush();
        if (want) bed = got ? 'yes' : 'full';
      } else if (coming && d.stay === 'bed') bed = 'unknown';
      rs.appendRow([
        new Date(), name, coming ? 'Yes' : 'No', i === 0 ? email : '',
        dietary, i === 0 ? message : '',
        row ? (m.how === 'exact' ? 'Yes, row ' + row : 'Probably, row ' + row + ' (' + m.how + ', check it)') : 'NO MATCH, tick them by hand'
      ]);
      return { name: name, matched: !!row };
    });

    return json_({ ok: true, results: results, bed: bed, left: left_(g) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function rsvpSheet_(ss) {
  let rs = ss.getSheetByName(RSVP_TAB);
  if (!rs) {
    rs = ss.insertSheet(RSVP_TAB);
    rs.appendRow(['When', 'Name', 'Coming', 'Email', 'Dietary', 'Message', 'Found on guest list']);
    rs.setFrozenRows(1);
    rs.getRange('A1:G1').setFontWeight('bold');
  }
  return rs;
}

// Find a guest row. Tries exact full name, then same surname with a similar
// first name (Maddy / Madeleine), then a unique first name only.
function findRow_(vals, input) {
  const want = norm_(input);
  const wantParts = want.split(' ');
  const wFirst = wantParts[0], wLast = wantParts.length > 1 ? wantParts[wantParts.length - 1] : '';
  const rows = [];
  for (let i = 4; i < vals.length; i++) {
    const name = String(vals[i][0] || '').trim();
    if (!name || typeof vals[i][2] !== 'boolean') continue; // only real guest rows
    rows.push({ row: i + 1, n: norm_(name) });
  }
  let hit = rows.filter(function (r) { return r.n === want; });
  if (hit.length === 1) return { row: hit[0].row, how: 'exact' };

  if (wLast) {
    hit = rows.filter(function (r) {
      const p = r.n.split(' '), f = p[0], l = p.length > 1 ? p[p.length - 1] : '';
      return l === wLast && (f.slice(0, 3) === wFirst.slice(0, 3));
    });
    if (hit.length === 1) return { row: hit[0].row, how: 'similar name' };
  }

  hit = rows.filter(function (r) { return r.n === wFirst || r.n.split(' ')[0] === wFirst && r.n.indexOf(' ') === -1; });
  if (hit.length === 1) return { row: hit[0].row, how: 'first name only' };
  return { row: 0, how: '' };
}

function norm_(s) {
  return String(s || '').toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z\s-]/g, '').replace(/\s+/g, ' ').trim();
}

function clean_(s, max) {
  return String(s || '').replace(/^[=+\-@]+/, '').trim().slice(0, max);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
