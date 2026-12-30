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
