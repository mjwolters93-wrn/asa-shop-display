// Package locator: the only door between the handhelds and this Sheet.
// First time: run "setup" once from the toolbar above, then deploy as a web app. Steps are on the Setup tab.
var APP = 'https://mjwolters93-wrn.github.io/asa-shop-display/locator/';
var TABS = {
  Results: ['Result', 'Job-Item', 'Copy', 'Found at', 'Should be at', 'Why', 'Last seen at', 'Last seen', 'Note', 'Sticker'],
  Released: ['Job-Item', 'Description', 'Assembly bay', 'Assembly', 'Beam Line', 'Angle Line', 'Plate Burner', 'Pulled'],
  Stickers: ['Sticker', 'Job-Item', 'Copy', 'Spot', 'Printed', 'Device'],
  Counts: ['Count', 'Location', 'Finished', 'Copies', 'Steel confirmed', 'Stickers', 'Device']
};

function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), TABS[name].length).setNumberFormat('@'); // plain text, or 1894-12 turns into a date
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  var s = ss.getSheetByName('Setup') || ss.insertSheet('Setup');
  if (!s.getRange('B2').getValue()) s.getRange('B2').setValue(newPass());
  s.getRange('A1:A3').setValues([['Web app URL (paste here)'], ['Passcode'], ['Open this link on the PC, then scan the code it shows with each handheld']]);
  s.getRange('B3').setFormula('=IF(B1="","Paste the web app URL in B1 first",HYPERLINK("' + APP + '#setup="&ENCODEURL(B1)&"|"&B2,"Set up a device"))');
  s.getRange('A5').setValue('To deploy: Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Then copy the URL that ends in /exec into B1.');
  s.getRange('A6').setValue('Lost handheld: delete B2 and run setup again. Every device then needs the new code.');
  s.setColumnWidth(1, 420); s.setColumnWidth(2, 420);
}
function newPass() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 32); }

function doGet() { return ContentService.createTextOutput('Package locator'); }

function doPost(e) {
  var out;
  try { out = handle(JSON.parse(e.postData.contents)); } catch (err) { out = { ok: false, error: 'Bad request' }; console.error(err); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(q) {
  var ss = SpreadsheetApp.getActive(), pass = String(ss.getSheetByName('Setup').getRange('B2').getValue());
  if (pass.length < 20 || q.pass !== pass) return { ok: false, error: 'Wrong passcode' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (q.op === 'released') return saveReleased(ss, q);
    if (q.op !== 'sync') return { ok: false, error: 'Unknown request' };
    var added = saveEvents(ss, q.events || [], q.device);
    var state = readState(ss);
    if (added) writeResults(ss, state);
    return { ok: true, released: state.released, pulled: state.pulled, stickers: state.stickers, counts: state.counts };
  } finally { lock.releaseLock(); }
}

function rowsOf(ss, name) { var sh = ss.getSheetByName(name), n = sh.getLastRow() - 1; return n > 0 ? sh.getRange(2, 1, n, TABS[name].length).getDisplayValues() : []; }
function text(v) { v = String(v == null ? '' : v).slice(0, 45000); return /^[=+\-@]/.test(v) ? "'" + v : v; } // never let a value run as a formula
function append(ss, name, rows) {
  if (!rows.length) return;
  var sh = ss.getSheetByName(name), at = sh.getLastRow() + 1, need = at + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
  sh.getRange(at, 1, rows.length, TABS[name].length).setNumberFormat('@').setValues(rows.map(function (r) { return r.map(text); }));
}
function replaceAll(ss, name, rows) {
  var sh = ss.getSheetByName(name), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, TABS[name].length).clearContent();
  append(ss, name, rows);
}

function saveEvents(ss, events, device) {
  var have = {}, stickers = [], counts = [], dev = String(device || '').slice(0, 40);
  rowsOf(ss, 'Stickers').forEach(function (r) { have[r[0]] = 1; });
  rowsOf(ss, 'Counts').forEach(function (r) { have[r[0]] = 1; });
  events.slice(0, 1000).forEach(function (v) {
    var id = v.type === 'count' ? v.cid : v.id;
    if (!/^[A-Z0-9]{8,12}$/.test(id) || have[id]) return;   // a resend is skipped here, so nothing counts twice
    have[id] = 1;
    if (v.type === 'sticker' && copyOf(v.copy)) stickers.push([id, v.ji, v.copy, v.spot || '', v.at, dev]);
    if (v.type === 'count' && LOCS.some(function (l) { return l.id === v.loc; })) counts.push([id, v.loc, v.done, v.ids.length, v.steel.join(' | '), v.ids.join(' '), dev]);
  });
  append(ss, 'Stickers', stickers); append(ss, 'Counts', counts);
  return stickers.length + counts.length;
}

function saveReleased(ss, q) {
  if (!Array.isArray(q.rows) || q.rows.length < 20) return { ok: false, error: 'That list is too short to be the released list. Nothing changed.' };
  replaceAll(ss, 'Released', q.rows.map(function (r) { return [r.ji, r.desc, r.bay, r.asm, r.beam, r.angle, r.plate, q.pulled]; }));
  writeResults(ss, readState(ss));
  return { ok: true, saved: q.rows.length };
}

function readState(ss) {
  var rel = rowsOf(ss, 'Released');
  return {
    pulled: rel.length ? rel[0][7] : '',
    released: rel.map(function (r) { return { ji: r[0], desc: r[1], bay: r[2], asm: r[3], beam: r[4], angle: r[5], plate: r[6] }; }),
    stickers: rowsOf(ss, 'Stickers').map(function (r) { return { id: r[0], ji: r[1], copy: r[2], spot: r[3], at: r[4] }; }),
    counts: rowsOf(ss, 'Counts').slice(-90).map(function (r) { return { cid: r[0], loc: r[1], done: r[2], steel: r[4] ? r[4].split(' | ') : [], ids: r[5] ? r[5].split(' ') : [] }; })
  };
}

function writeResults(ss, state) {
  var tz = ss.getSpreadsheetTimeZone();
  replaceAll(ss, 'Results', buildReport(state.released, state.stickers, state.counts).rows.map(function (r) {
    return [r.result, r.ji, r.copy, r.found, r.expected, r.why, r.seenLoc, r.seenAt ? Utilities.formatDate(new Date(r.seenAt), tz, 'M/d h:mm a') : '', r.note, r.id];
  }));
}

// LOGIC START. The app (logic.js) and the Sheet script (Code.gs) hold the same copy of this block.
var LOCS = [
  { id: 'MAIN', name: 'Shop 2 Main' },
  { id: 'NORTH', name: 'Shop 2 North' },
  { id: 'BEAMLINE', name: 'Beam Line' }                       // Shop 2 South Bay
];
var COPIES = [
  { id: 'PINK', big: 'PINK', sub: 'FAB' },
  { id: 'YELLOW', big: 'YELLOW', sub: 'ANGLE LINE', step: 'angle', home: 'Shop 3' },
  { id: 'BLUE', big: 'BLUE', sub: 'BEAM LINE', step: 'beam', home: 'Beam Line' },
  { id: 'GREEN', big: 'GREEN', sub: 'PLATE BURNER', step: 'plate', home: 'Shop 3' },
  { id: 'SPLIT', big: 'FAB SPLIT', sub: 'WHITE', pick: true },
  { id: 'ROBO', big: 'ROBORAIL', sub: 'WHITE', pick: true },
  { id: 'BRAKE', big: 'PRESS BRAKE', sub: 'WHITE', pick: true },
  { id: 'WHITE', big: 'WHITE', sub: 'SHIPPING' }
];
var SPOTS = ['Shop 1', 'Shop 2 Main', 'Shop 2 North', 'Beam Line', 'Shop 3', 'Shop 4'];
function copyOf(id) { return COPIES.filter(function (c) { return c.id === id; })[0]; }
function locName(id) { var l = LOCS.filter(function (x) { return x.id === id; })[0]; return l ? l.name : id; }
function isWalked(name) { return LOCS.some(function (l) { return l.name === name; }); }

// released: [{ji, desc, bay, asm, beam, angle, plate}]   (step fields hold Fab Planner's status, '' = no such step)
// stickers: [{id, ji, copy, spot, at}]                    (at = ISO time printed)
// counts:   [{cid, loc, done, ids: [], steel: []}]        (done = ISO time the count was finished)
// Returns one row per live sticker, plus scanned stickers nobody knows and stickers that were replaced.
function buildReport(released, stickers, counts) {
  var rel = {}, byId = {}, live = {}, latest = {}, where = {}, seen = {}, rows = [];
  released.forEach(function (r) { rel[r.ji] = r; });
  stickers.forEach(function (s) {
    byId[s.id] = s;
    var k = s.ji + '|' + s.copy + '|' + (s.spot || '');
    if (!live[k] || live[k].at < s.at) live[k] = s;           // a reprint replaces the older sticker
  });
  counts.slice().sort(function (a, b) { return a.done < b.done ? -1 : a.done > b.done ? 1 : 0; }).forEach(function (c) {
    latest[c.loc] = c;
    c.ids.forEach(function (id) { seen[id] = { loc: c.loc, at: c.done }; });
  });
  // A sticker is where the newest full count found it, unless that place was counted again without it.
  Object.keys(seen).forEach(function (id) { var c = latest[seen[id].loc]; if (c.ids.indexOf(id) >= 0) where[id] = seen[id].loc; });
  // A walk = one count of every bay within a day. Counting a bay again mid-walk replaces that bay's count.
  var walk = {}, start = 0, full = null;
  counts.slice().sort(function (a, b) { return a.done < b.done ? -1 : a.done > b.done ? 1 : 0; }).forEach(function (c) {
    var t = Date.parse(c.done);
    if (LOCS.every(function (l) { return walk[l.id]; }) || t - start > 24 * 3600 * 1000) { walk = {}; start = t; }
    walk[c.loc] = c;
    if (LOCS.every(function (l) { return walk[l.id]; })) full = { start: start, counts: walk };
  });
  function missedByWalk(s) {
    return !!full && Date.parse(s.at) < full.start && !(seen[s.id] && Date.parse(seen[s.id].at) >= full.start) &&
      LOCS.every(function (l) { return full.counts[l.id].ids.indexOf(s.id) < 0; });
  }

  function liveOf(ji) { return Object.keys(live).map(function (k) { return live[k]; }).filter(function (s) { return s.ji === ji; }); }
  function expected(s) {
    var r = rel[s.ji], c = copyOf(s.copy);
    if (!r || !c) return { place: '', why: '' };
    if (c.id === 'WHITE') return { place: '', why: 'Not checked' };
    if (c.pick) return { place: s.spot || '', why: 'Picked at printing' };
    if (r.asm === 'Complete') return { place: '', why: 'Assembly complete' };
    if (c.id === 'PINK') return { place: r.bay, why: r.bay ? 'Assembly bay' : 'No assembly bay in Fab Planner' };
    if (!r[c.step]) return { place: '', why: 'No ' + c.sub.toLowerCase() + ' step in Fab Planner' };
    if (r[c.step] !== 'Complete') return { place: c.home, why: 'Cutting ' + r[c.step].toLowerCase() };
    var pink = liveOf(s.ji).filter(function (x) { return x.copy === 'PINK' && where[x.id]; })[0];
    return pink ? { place: locName(where[pink.id]), why: 'Cut, goes with the pink' } : { place: r.bay, why: 'Cut, goes to the assembly bay' };
  }
  function row(s, result, e, note) {
    rows.push({ result: result, id: s.id, ji: s.ji, copy: s.copy, found: where[s.id] ? locName(where[s.id]) : '',
      expected: e.place, why: e.why, seenAt: seen[s.id] ? seen[s.id].at : '', seenLoc: seen[s.id] ? locName(seen[s.id].loc) : '', note: note || '' });
  }
  Object.keys(live).forEach(function (k) {
    var s = live[k], e = expected(s), at = where[s.id], result, note = '';
    if (!rel[s.ji]) { if (!at) return; result = 'Not released'; }
    else if (at) {
      result = e.place && e.place !== locName(at) ? 'Wrong spot' : 'OK';
      if (s.copy === 'PINK') { var p = paperComplete(s.ji, latest[at].ids, stickers); if (p && rel[s.ji].asm !== 'Complete') note = latest[at].steel.indexOf(s.ji) >= 0 ? 'READY TO FAB' : 'Paper complete, steel not confirmed'; }
    }
    else if (!e.place) return;                                  // nothing to compare it with
    else if (!isWalked(e.place)) result = 'Outside Shop 2';
    else result = missedByWalk(s) ? 'Missing' : 'Not seen yet';
    row(s, result, e, note);
  });
  Object.keys(where).forEach(function (id) {
    if (!byId[id]) row({ id: id, ji: '?', copy: '?' }, 'Unknown sticker', { place: '', why: 'Printed on a device that has not synced' });
    else { var s = byId[id]; if (live[s.ji + '|' + s.copy + '|' + (s.spot || '')] !== s) row(s, 'Old sticker', { place: '', why: 'A newer one was printed' }); }
  });
  var order = ['Missing', 'Wrong spot', 'Not released', 'Unknown sticker', 'Old sticker', 'Not seen yet', 'Outside Shop 2', 'OK'];
  rows.sort(function (a, b) { return order.indexOf(a.result) - order.indexOf(b.result) || (a.ji < b.ji ? -1 : a.ji > b.ji ? 1 : a.copy < b.copy ? -1 : a.copy > b.copy ? 1 : 0); });
  return { rows: rows, latest: latest, fullWalk: !!full };
}
// True when the pink and every cut copy stickered for this item are in the same count, and there is at least one cut copy.
function paperComplete(ji, ids, stickers) {
  var newest = {};
  stickers.forEach(function (s) { if (s.ji === ji && !(newest[s.copy] && newest[s.copy].at > s.at)) newest[s.copy] = s; });
  var cut = ['YELLOW', 'BLUE', 'GREEN'].filter(function (c) { return newest[c]; });
  return !!newest.PINK && cut.length > 0 && ['PINK'].concat(cut).every(function (c) { return ids.indexOf(newest[c].id) >= 0; });
}
// LOGIC END
