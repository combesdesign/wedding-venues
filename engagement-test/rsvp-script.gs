// Sarah & Peter engagement party RSVPs
// Paste this whole file into Extensions > Apps Script in the "Engagement Party" Google Sheet.
// Every RSVP from the invite page:
//   1. adds a line to an "RSVPs" tab (created automatically)
//   2. ticks Coming or Can't come on the Guests tab when the name matches
//   3. fills in their email (if blank) and adds dietary needs to Notes
//   4. emails the party details to guests who say they are coming

const GUESTS_TAB = 'Guests';
const RSVP_TAB = 'RSVPs';

function doGet() {
  return json_({ ok: true, message: 'RSVP endpoint is running' });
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

    // checked before the new line goes in, so nobody gets the details twice
    const already = email && rs.getDataRange().getValues().some(function (r) {
      return r[2] === 'Yes' && String(r[3]).toLowerCase() === email.toLowerCase();
    });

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
        const stay = clean_(d.stay, 40);
        if (stay && coming) {
          const cell = g.getRange(row, 5), now = String(cell.getValue() || '');
          if (now.indexOf('Accom: ' + stay) === -1) cell.setValue(now ? now + ' | Stay: ' + stay : 'Accom: ' + stay);
        }
      }
      rs.appendRow([
        new Date(), name, coming ? 'Yes' : 'No', i === 0 ? email : '',
        dietary, i === 0 ? message : '',
        row ? (m.how === 'exact' ? 'Yes, row ' + row : 'Probably, row ' + row + ' (' + m.how + ', check it)') : 'NO MATCH, tick them by hand'
      ]);
      return { name: name, matched: !!row };
    });

    // only people found on the guest list get the email
    let emailed = false;
    if (coming && results[0].matched && /^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$/.test(email)) {
      if (!already) {
        try { sendDetails_(email, names[0]); emailed = true; }
        catch (mailErr) { console.error(mailErr); } // RSVP is saved either way
      }
    }

    return json_({ ok: true, results: results, emailed: emailed });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function sendDetails_(to, name) {
  MailApp.sendEmail({
    to: to,
    name: 'Sarah & Peter',
    subject: 'You\'re on the list! Sarah & Peter, Saturday 3 April',
    body: [
      'Hi ' + name.split(' ')[0] + ',',
      '',
      'Hope you\'re well! So good you can make it. Here are the details.',
      '',
      'Saturday 3 April 2027, 2pm',
      'Lue Station, Lue Road, Lue NSW 2850',
      '',
      'Dress: casual cocktail. Men, a collared shirt. We\'re on the grass, so ladies go easy on the heels. It could get chilly at night, so bring a jumper.',
      '',
      'Accom: if you want to stay the night, we have some accommodation and camping available, mostly camping. Mudgee and Rylstone are also close by.',
      '',
      'Just a heads up, no plus ones or kids.',
      '',
      'Cheers,',
      'Sarah & Peter'
    ].join('\n')
  });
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
