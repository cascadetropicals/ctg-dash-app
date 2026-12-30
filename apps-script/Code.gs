// CTG Dash App – manager scoring app
// Reads tasks from the DASH tab (Spanish layout) and writes scores straight into DASH (week columns G:P).

var SPREADSHEET_ID = '1ZCSHtPryT8Y13g7PL3pa-k62X2OC5j13YkYMh0R5maA';
var SHEET_NAME = 'DASH';
var MANAGERS = ['Dago', 'Jessica', 'Andrej', 'Mika'];

var NEW_APP_URL = 'https://cascadetropicals.github.io/ctg-dash-app/';

// The app now lives on GitHub Pages. This old address only forwards there and keeps the reminder-mail link parameters (?manager=Name&lang=es).
function doGet(e) {
  var p = (e && e.parameter) || {};
  // Design preview (test only): ?preview=1 shows the app page straight from Index.html
  if (p.preview === '1') return HtmlService.createHtmlOutputFromFile('Index').setTitle('CTG App').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  var q = [];
  if (p.manager) q.push('manager=' + encodeURIComponent(p.manager));
  if (p.lang) q.push('lang=' + encodeURIComponent(p.lang));
  var url = NEW_APP_URL + (q.length ? '?' + q.join('&') : '');
  var html = '<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8"><title>CTG App</title>' +
    '<style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#f3f6f1;font-family:Arial,sans-serif;color:#17241b;text-align:center}' +
    '.c{background:#fff;border-radius:18px;padding:28px 24px;max-width:380px;box-shadow:0 8px 30px rgba(0,0,0,.12)}' +
    'a{display:inline-block;margin-top:16px;padding:12px 22px;border-radius:12px;background:#2f6b3a;color:#fff;font-weight:700;text-decoration:none}</style></head><body><div class="c">' +
    '<div style="font-size:22px;font-weight:800">CTG App</div>' +
    '<p>La app se mud\u00f3 a una nueva direcci\u00f3n.<br>The app has moved to a new address.</p>' +
    '<a href="' + url.replace(/&/g, '&amp;') + '" target="_top">Abrir / Open</a></div>' +
    '<script>try { window.top.location.replace(' + JSON.stringify(url) + '); } catch (err) {}<\/script></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('CTG App')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Managers, current week (DASH!B4) and week labels (from start date DASH!B2)
function getInit() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(SHEET_NAME);
  var tz = ss.getSpreadsheetTimeZone();

  // Find "Start date" and "Current week" by their labels in column A (rows can move)
  var top = sh.getRange(1, 1, 30, 2).getValues();
  var start = '';
  var currentWeek = 1;
  for (var i = 0; i < top.length; i++) {
    var label = String(top[i][0]).trim().toLowerCase();
    if (label === 'fecha de inicio' || label === 'start date') start = top[i][1];
    if (label === 'semana actual' || label === 'current week') currentWeek = Number(top[i][1]) || 1;
  }
  if (currentWeek < 1) currentWeek = 1;
  if (currentWeek > 10) currentWeek = 10;

  var weeks = [];
  for (var w = 1; w <= 10; w++) {
    var weekDate = '';
    if (start instanceof Date) {
      var sp = Utilities.formatDate(new Date(start.getTime() + 43200000), tz, 'yyyy-MM-dd').split('-'); // start date in the sheet's time zone (+12 h absorbs any midnight offset)
      var d = new Date(Number(sp[0]), Number(sp[1]) - 1, Number(sp[2]) + (w - 1) * 7);
      weekDate = (d.getMonth() + 1) + '/' + d.getDate();
    }
    weeks.push({ n: w, date: weekDate });
  }

  return { managers: MANAGERS, currentWeek: currentWeek, weeks: weeks };
}

// Tasks for one manager and one week, grouped by employee. lang = 'es' (default) or 'en'.
function getTasks(manager, week, lang) {
  week = Number(week);
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var values = sh.getRange(1, 1, sh.getLastRow(), 16).getValues();

  var groups = [];
  var current = null;

  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var a = String(row[0]).trim();
    var b = String(row[1]).trim();
    var f = String(row[5]).trim();

    // Block header row: col B says "Miles"
    if (a && /^(millas|miles)$/i.test(b)) {
      current = { name: a.replace(/^Tareas\s+/i, '').replace(/'s Tasks$/i, '').replace(/ Tasks$/i, '').trim(), tasks: [], otherSum: 0 };
      groups.push(current);
      continue;
    }
    if (!current) continue;

    // End of block
    if (/^Total/i.test(f)) {
      current = null;
      continue;
    }
    if (!a) continue;

    var reviewer = String(row[4]).trim();
    var isBonus = /^Bono|^Bonus/i.test(a);
    var mine = isBonus || reviewer.toLowerCase() === String(manager).toLowerCase();
    var existing = row[5 + week]; // G = index 6 = week 1

    // Tasks not shown to this manager (System, other reviewers) still count in the week total
    if (!mine) {
      current.otherSum += Number(existing) || 0;
      continue;
    }
    current.tasks.push({
      row: r + 1,
      task: a,
      miles: b,
      how: String(row[2]).trim(),
      when: f,
      isBonus: isBonus,
      value: existing === '' ? '' : existing
    });
  }

  // English view: task text comes from the English columns of the DD tab
  // (J = task, K = how we measure, L = when), matched by the Spanish task name in column A.
  if (String(lang).toLowerCase() === 'en') {
    var dd = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('DD').getDataRange().getValues();
    var en = {};
    var started = false;
    for (var d = 0; d < dd.length; d++) {
      var key = String(dd[d][0]).trim().toLowerCase();
      if (!started) { if (key === 'tareas') started = true; continue; }
      if (key && String(dd[d][9]).trim()) {
        en[key] = { task: String(dd[d][9]).trim(), how: String(dd[d][10]).trim(), when: String(dd[d][11]).trim() };
      }
    }
    groups.forEach(function (g) {
      g.tasks.forEach(function (t) {
        var e = en[String(t.task).trim().toLowerCase()];
        if (!e) return; // no English text yet: keep the Spanish
        t.task = e.task;
        t.how = e.how || t.how;
        t.when = e.when || t.when;
      });
    });
  }

  // Dago/Jessica: only employees they review (bonus alone is not enough). Andrej: also all bonus rows.
  var isAndrej = String(manager).toLowerCase() === 'andrej';
  return groups.filter(function (g) {
    var regular = g.tasks.some(function (t) { return !t.isBonus; });
    return regular || (isAndrej && g.tasks.length > 0);
  });
}

// Save scores: entries = [{row, value}] ; value '' clears the cell
function saveScores(manager, week, entries) {
  week = Number(week);
  if (!(week >= 1 && week <= 10)) throw new Error('Semana inválida / Invalid week');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    var values = sh.getRange(1, 1, sh.getLastRow(), 16).getValues();

    // Rows this manager is allowed to write
    var allowed = {};
    var inBlock = false;
    for (var r = 0; r < values.length; r++) {
      var a = String(values[r][0]).trim();
      var b = String(values[r][1]).trim();
      var f = String(values[r][5]).trim();
      if (a && /^(millas|miles)$/i.test(b)) { inBlock = true; continue; }
      if (!inBlock) continue;
      if (/^Total/i.test(f)) { inBlock = false; continue; }
      if (!a) continue;
      var reviewer = String(values[r][4]).trim();
      if (/^Bono|^Bonus/i.test(a) || reviewer.toLowerCase() === String(manager).toLowerCase()) {
        allowed[r + 1] = true;
      }
    }

    var col = 6 + week; // G = column 7 = week 1
    var saved = 0;
    (entries || []).forEach(function (e) {
      var rowNum = Number(e.row);
      if (!allowed[rowNum]) return;
      var v = e.value;
      if (v === '' || v === null || v === undefined) {
        sh.getRange(rowNum, col).clearContent();
      } else {
        var n = Number(v);
        if (isNaN(n) || n < 0) return;
        sh.getRange(rowNum, col).setValue(n);
      }
      saved++;
    });
    return { saved: saved };
  } finally {
    lock.releaseLock();
  }
}

// Home screen overview: program week, dates, and each person's millas (all from DASH)
function getOverview() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(SHEET_NAME);
  var tz = ss.getSpreadsheetTimeZone();
  var values = sh.getRange(1, 1, sh.getLastRow(), 16).getValues();

  // Start date + current week by label in column A
  var start = '';
  var currentWeek = 1;
  for (var i = 0; i < Math.min(30, values.length); i++) {
    var label = String(values[i][0]).trim().toLowerCase();
    if (label === 'fecha de inicio' || label === 'start date') start = values[i][1];
    if (label === 'semana actual' || label === 'current week') currentWeek = Number(values[i][1]) || 0;
  }
  var weekForData = Math.min(10, Math.max(1, currentWeek));

  // Goals from the summary table (header cell "Goal", names in the column to its left)
  var goals = {};
  for (var r = 0; r < Math.min(20, values.length); r++) {
    for (var c = 1; c < 16; c++) {
      if (String(values[r][c]).trim().toLowerCase() === 'meta' || String(values[r][c]).trim().toLowerCase() === 'goal') {
        for (var k = r + 1; k < Math.min(r + 30, values.length); k++) {
          var nm = String(values[k][c - 1]).trim();
          if (!nm) break;
          goals[nm.toLowerCase()] = Number(values[k][c]) || 0;
        }
        r = 99; break;
      }
    }
  }

  // Sum every task row per person (blocks: header row has "Miles" in col B, ends at "Total" in col F)
  var people = [];
  var cur = null;
  for (var j = 0; j < values.length; j++) {
    var row = values[j];
    var a = String(row[0]).trim();
    var b = String(row[1]).trim();
    var f = String(row[5]).trim();
    if (a && /^(millas|miles)$/i.test(b)) {
      var name = a.replace(/^Tareas\s+/i, '').replace(/'s Tasks$/i, '').replace(/ Tasks$/i, '').trim();
      cur = { name: name, total: 0, week: 0, bonus: 0, goal: goals[name.toLowerCase()] || 1000 };
      people.push(cur);
      continue;
    }
    if (!cur) continue;
    if (/^Total/i.test(f)) { cur = null; continue; }
    if (!a) continue;
    var isBonusRow = /^Bono|^Bonus/i.test(a);
    for (var w = 1; w <= 10; w++) {
      var v = Number(row[5 + w]) || 0;
      cur.total += v;
      if (isBonusRow) cur.bonus += v; // bonus is a real extra: kept in the total, left out of the pace comparison
      if (w === weekForData) cur.week += v;
    }
  }

  var out = {
    currentWeek: currentWeek,
    weekStart: '', weekEnd: '', programEnd: '', daysLeft: '',
    people: people,
    readAt: { ms: Date.now(), txt: Utilities.formatDate(new Date(), tz, 'M/d h:mm a z') }
  };

  if (start instanceof Date) {
    var sp = Utilities.formatDate(new Date(start.getTime() + 43200000), tz, 'yyyy-MM-dd').split('-'); // start date in the sheet's time zone (+12 h absorbs any midnight offset)
    var ws = new Date(Number(sp[0]), Number(sp[1]) - 1, Number(sp[2]) + (weekForData - 1) * 7);
    var we = new Date(ws.getFullYear(), ws.getMonth(), ws.getDate() + 6);
    var pe = new Date(Number(sp[0]), Number(sp[1]) - 1, Number(sp[2]) + 69);
    var now = new Date();
    var today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    out.weekStart = (ws.getMonth() + 1) + '/' + ws.getDate();
    out.weekEnd = (we.getMonth() + 1) + '/' + we.getDate();
    out.programEnd = (pe.getMonth() + 1) + '/' + pe.getDate();
    out.daysLeft = Math.max(0, Math.round((pe - today) / 86400000) + 1);
  }
  return out;
}

// Performance overview: order seconds, finished planting and labels, last 12 weeks, all people.
// Order seconds and planting come from the two IMPORT tabs of this spreadsheet; labels are read from the CG Inventory App.
function getPerformance() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var tz = ss.getSpreadsheetTimeZone();

  // Order seconds goal: first "Segundos de orden" row on the DASH tab (column D)
  var goal = 14;
  var dash = ss.getSheetByName(SHEET_NAME).getDataRange().getValues();
  for (var g = 0; g < dash.length; g++) {
    if (/segundos de orden|order seconds/i.test(String(dash[g][0])) && Number(dash[g][3]) > 0) { goal = Number(dash[g][3]); break; }
  }

  // Order seconds (team): header row 4, weeks in rows 5-16 (column B = week start)
  var os = ss.getSheetByName('IMPORT order seconds').getRange(4, 1, 14, 5).getValues();
  var weekRows = [];
  for (var r = 1; r < os.length; r++) {
    if (os[r][1] instanceof Date) weekRows.push(os[r]);
  }
  weekRows.sort(function (a, b) { return b[1] - a[1]; }); // newest week first (left side)

  var weeks = weekRows.map(function (row) {
    var d = row[1];
    return { key: Utilities.formatDate(d, tz, 'yyyy-MM-dd'), n: String(row[0]).trim(), label: Utilities.formatDate(d, tz, 'M/d') };
  });

  // Order seconds for the whole team (not by person): C = team seconds per unit weighted by units picked (Wed + Fri), D = total units.
  var teamByWeek = {};
  weekRows.forEach(function (row) {
    var sec = row[2];
    if (sec === '' || sec === null || isNaN(Number(sec))) return;
    teamByWeek[Utilities.formatDate(row[1], tz, 'yyyy-MM-dd')] = { sec: Number(sec), units: Number(row[3]) || 0 };
  });
  var order = [{
    name: '',
    vals: weeks.map(function (w) { return teamByWeek[w.key] || null; })
  }];
  if (!order[0].vals.some(function (v) { return v !== null; })) order = [];

  // Finished planting (IMPORT tab, goals in row 4, header row 5, data from row 6): A = week start, B = person,
  // L = hours, P = % of goal speed (hours at goal speed / hours with a goal)
  var pl = ss.getSheetByName('IMPORT finished planting');
  var goalsFinished = [];
  var gnF = pl.getRange(4, 5, 2, 5).getValues(); // row 4 = goals per hour, row 5 = size names (E:I)
  for (var gf = 0; gf < 5; gf++) if (String(gnF[1][gf]).trim() && Number(gnF[0][gf]) > 0) goalsFinished.push({ name: String(gnF[1][gf]).trim(), goal: Number(gnF[0][gf]) });
  var plRows = pl.getLastRow() >= 6 ? pl.getRange(6, 1, pl.getLastRow() - 5, 17).getValues() : [];
  var byPerson = {};
  plRows.forEach(function (row) {
    if (!(row[0] instanceof Date)) return;
    var name = String(row[1]).trim();
    if (!name) return;
    var key = Utilities.formatDate(row[0], tz, 'yyyy-MM-dd');
    var hrs = Number(row[11]) || 0;
    var ratio = row[15];
    var pctF = Math.round(Number(ratio) * 100);
    var noteF = null; // 'few' = fewer hours than the minimum (flagged by the source tab), 'high' = 200% or more
    if (String(row[16]).trim()) noteF = { k: 'few' };
    else if (pctF >= 200) noteF = { k: 'high' };
    if (!byPerson[name]) byPerson[name] = {};
    byPerson[name][key] = (hrs > 0 && ratio !== '' && !isNaN(Number(ratio))) ? { pct: pctF, hrs: Math.round(hrs * 10) / 10, note: noteF } : null;
  });
  var planting = Object.keys(byPerson).map(function (name) {
    var vals = weeks.map(function (w) { return byPerson[name][w.key] || null; });
    return { name: name, vals: vals };
  }).filter(function (p) {
    return p.vals.some(function (v) { return v !== null; });
  });
  planting.sort(function (a, b) { return a.name.localeCompare(b.name); });

  // Plugs (IMPORT tab, goals in row 4, header row 5, data from row 6): A = week start, B = person,
  // J = hours, N = % of goal speed
  var pg = ss.getSheetByName('IMPORT plugs planting');
  var goalsPlugs = [];
  var gnP = pg.getRange(4, 5, 2, 3).getValues(); // row 4 = goals per hour, row 5 = source names (E:G)
  for (var gp = 0; gp < 3; gp++) if (String(gnP[1][gp]).trim() && Number(gnP[0][gp]) > 0) goalsPlugs.push({ name: String(gnP[1][gp]).trim(), goal: Number(gnP[0][gp]) });
  var pgRows = pg.getLastRow() >= 6 ? pg.getRange(6, 1, pg.getLastRow() - 5, 15).getValues() : [];
  var plugByPerson = {};
  pgRows.forEach(function (row) {
    if (!(row[0] instanceof Date)) return;
    var name = String(row[1]).trim();
    if (!name) return;
    var key = Utilities.formatDate(row[0], tz, 'yyyy-MM-dd');
    var hrs = Number(row[9]) || 0;
    var ratio = row[13];
    var pctP = Math.round(Number(ratio) * 100);
    var noteP = null;
    if (String(row[14]).trim()) noteP = { k: 'few' };
    else if (pctP >= 200) noteP = { k: 'high' };
    if (!plugByPerson[name]) plugByPerson[name] = {};
    plugByPerson[name][key] = (hrs > 0 && ratio !== '' && !isNaN(Number(ratio))) ? { pct: pctP, hrs: Math.round(hrs * 10) / 10, note: noteP } : null;
  });
  var plugs = Object.keys(plugByPerson).map(function (name) {
    var vals = weeks.map(function (w) { return plugByPerson[name][w.key] || null; });
    return { name: name, vals: vals };
  }).filter(function (p) {
    return p.vals.some(function (v) { return v !== null; });
  });
  plugs.sort(function (a, b) { return a.name.localeCompare(b.name); });

  // Labels (IMPORT tab, goals in row 4, header row 5, data from row 6): A = week start, B = person,
  // L = hours, P = % of goal speed
  var lb = ss.getSheetByName('IMPORT labels');
  var goalsLabels = [];
  var gnL = lb.getRange(4, 5, 2, 5).getValues(); // row 4 = goals per hour, row 5 = size names (E:I)
  for (var gl = 0; gl < 5; gl++) if (String(gnL[1][gl]).trim() && Number(gnL[0][gl]) > 0) goalsLabels.push({ name: String(gnL[1][gl]).trim(), goal: Number(gnL[0][gl]) });
  var labelRows = lb.getLastRow() >= 6 ? lb.getRange(6, 1, lb.getLastRow() - 5, 17).getValues() : [];
  var lblByPerson = {};
  labelRows.forEach(function (row) {
    if (!(row[0] instanceof Date)) return;
    var name = String(row[1]).trim();
    if (!name) return;
    var key = Utilities.formatDate(row[0], tz, 'yyyy-MM-dd');
    var hrs = Number(row[11]) || 0;
    var ratio = row[15];
    var pctL = Math.round(Number(ratio) * 100);
    var noteL = null;
    if (String(row[16]).trim()) noteL = { k: 'few' };
    else if (pctL >= 200) noteL = { k: 'high' };
    if (!lblByPerson[name]) lblByPerson[name] = {};
    lblByPerson[name][key] = (hrs > 0 && ratio !== '' && !isNaN(Number(ratio))) ? { pct: pctL, hrs: Math.round(hrs * 10) / 10, note: noteL } : null;
  });
  var labels = Object.keys(lblByPerson).map(function (name) {
    var vals = weeks.map(function (w) { return lblByPerson[name][w.key] || null; });
    return { name: name, vals: vals };
  }).filter(function (p) {
    return p.vals.some(function (v) { return v !== null; });
  });
  labels.sort(function (a, b) { return a.name.localeCompare(b.name); });

  // Only people in the race (a block on the DASH tab: header row with "Millas" in column B)
  var raceNames = {};
  dash.forEach(function (dr) {
    var dn = String(dr[0]).trim();
    if (dn && /^(millas|miles)$/i.test(String(dr[1]).trim())) raceNames[dn.replace(/^Tareas\s+/i, '').replace(/'s Tasks$/i, '').replace(/ Tasks$/i, '').trim().toLowerCase()] = true;
  });
  function inRace(p) { return raceNames[String(p.name).trim().toLowerCase()] === true; }
  var extraShown = { blanca: true, jose: true }; // shown in Finished and Plugs even though not in the race (no scores)
  function inRaceOrExtra(p) { return inRace(p) || extraShown[String(p.name).trim().toLowerCase()] === true; }
  planting = planting.filter(inRaceOrExtra);
  plugs = plugs.filter(inRaceOrExtra);
  labels = labels.filter(inRace);

  // Planting entries (IMPORT tab, header row 4, data from row 5): A source, B date, C time, D person, E qty, F plant, G size,
  // I entry type, M goal per hour, N status, O plants counted, P hours credited, Q hours at goal speed
  var entries = [];
  var en = ss.getSheetByName('IMPORT planting entries');
  var enRows = (en && en.getLastRow() >= 5) ? en.getRange(5, 1, en.getLastRow() - 4, 17).getDisplayValues() : [];
  var enLb = ss.getSheetByName('IMPORT label entries'); // label records have their own tab, same columns
  if (enLb && enLb.getLastRow() >= 5) enRows = enRows.concat(enLb.getRange(5, 1, enLb.getLastRow() - 4, 17).getDisplayValues());
  function num(x) { var n = Number(String(x).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
  var weekStarts = weeks.map(function (w) { return w.key; });
  enRows.forEach(function (r) {
    var m = String(r[1]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m || !String(r[3]).trim()) return;
    var src = /^fin/i.test(r[0]) ? 'planting' : (/^plug/i.test(r[0]) ? 'plugs' : (/^lab/i.test(r[0]) ? 'labels' : ''));
    if (!src) return;
    var dk = m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
    var wk = '';
    for (var wi = 0; wi < weekStarts.length; wi++) {
      var ws = weekStarts[wi].split('-');
      var t0 = Date.UTC(Number(ws[0]), Number(ws[1]) - 1, Number(ws[2]));
      var t1 = Date.UTC(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
      if (t1 >= t0 && t1 < t0 + 7 * 86400000) { wk = weekStarts[wi]; break; }
    }
    entries.push([src, dk, String(r[2]).trim(), String(r[3]).trim(), String(r[4]).trim() === '' ? '' : num(r[4]), String(r[5]).trim(), String(r[6]).trim(),
      String(r[8]).trim(), String(r[13]).trim(), num(r[14]), Math.round(num(r[15]) * 100) / 100, Math.round(num(r[16]) * 100) / 100, num(r[12]), wk, String(r[9]).trim(), String(r[10]).trim() === '' ? null : num(r[10])]);
  });
  entries.sort(function (a, b) { return a[1] < b[1] ? 1 : (a[1] > b[1] ? -1 : 0); }); // newest day first

  // Weighted average of the last 28 days per person: hours at goal speed / hours with a goal
  var tp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd').split('-');
  var cut = new Date(Date.UTC(Number(tp[0]), Number(tp[1]) - 1, Number(tp[2]) - 27));
  var cutKey = Utilities.formatDate(cut, 'UTC', 'yyyy-MM-dd');
  var avgs = { planting: {}, plugs: {}, labels: {} };
  entries.forEach(function (e) {
    if (e[1] < cutKey || e[7] === 'Marker' || !(e[12] > 0)) return;
    var a = avgs[e[0]][e[3]] || (avgs[e[0]][e[3]] = { atGoal: 0, hrs: 0 });
    a.atGoal += e[11]; a.hrs += e[10];
  });
  function addAvg(list, src) {
    list.forEach(function (p) {
      var a = avgs[src][p.name];
      p.avg = (a && a.hrs > 0) ? { pct: Math.round(a.atGoal / a.hrs * 100), hrs: Math.round(a.hrs * 10) / 10 } : null;
    });
  }
  addAvg(planting, 'planting'); addAvg(plugs, 'plugs'); addAvg(labels, 'labels');

  // Newest record in the data (date + time), so people can see how fresh the numbers are
  var latest = null, latestKey = '';
  entries.forEach(function (e) {
    var tm = String(e[2]).match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i), mins = 0;
    if (tm) { var hh = Number(tm[1]) % 12; if (/pm/i.test(tm[3] || '')) hh += 12; else if (!tm[3]) hh = Number(tm[1]); mins = hh * 60 + Number(tm[2]); }
    var lk = e[1] + ('000' + mins).slice(-4);
    if (lk > latestKey) { latestKey = lk; latest = { date: e[1], time: e[2] }; }
  });

  return {
    goal: goal,
    readAt: { ms: Date.now(), txt: Utilities.formatDate(new Date(), tz, 'M/d h:mm a z') },
    latest: latest,
    weeks: weeks.map(function (w) { return { n: w.n, label: w.label, key: w.key }; }),
    order: order,
    planting: planting,
    plugs: plugs,
    labels: labels,
    entries: entries,
    goals: { planting: goalsFinished, plugs: goalsPlugs, labels: goalsLabels }
  };
}


// "Today" view: the planting records of the last 7 days from the tab IMPORT planting entries, one array per record in the same layout as getPerformance().entries
// (week key left empty). Cached for 45 seconds so many viewers do not each read the sheet.
function getToday() {
  var cache = CacheService.getScriptCache();
  try { var hit = cache.get('today1'); if (hit) return JSON.parse(hit); } catch (e1) {}
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), tz = ss.getSpreadsheetTimeZone();
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), q = todayKey.split('-');
  var cutKey = Utilities.formatDate(new Date(Date.UTC(Number(q[0]), Number(q[1]) - 1, Number(q[2]) - 7)), 'UTC', 'yyyy-MM-dd');
  var en = ss.getSheetByName('IMPORT planting entries');
  var rows = (en && en.getLastRow() >= 5) ? en.getRange(5, 1, en.getLastRow() - 4, 17).getDisplayValues() : [];
  var enLb = ss.getSheetByName('IMPORT label entries'); // label records have their own tab, same columns
  if (enLb && enLb.getLastRow() >= 5) rows = rows.concat(enLb.getRange(5, 1, enLb.getLastRow() - 4, 17).getDisplayValues());
  function num(x) { var n = Number(String(x).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
  var entries = [], latest = null, latestKey = '';
  rows.forEach(function (r) {
    var m = String(r[1]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m || !String(r[3]).trim()) return;
    var src = /^fin/i.test(r[0]) ? 'planting' : (/^plug/i.test(r[0]) ? 'plugs' : (/^lab/i.test(r[0]) ? 'labels' : ''));
    if (!src) return;
    var dk = m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
    if (dk < cutKey || dk > todayKey) return;
    entries.push([src, dk, String(r[2]).trim(), String(r[3]).trim(), String(r[4]).trim() === '' ? '' : num(r[4]), String(r[5]).trim(), String(r[6]).trim(),
      String(r[8]).trim(), String(r[13]).trim(), num(r[14]), Math.round(num(r[15]) * 100) / 100, Math.round(num(r[16]) * 100) / 100, num(r[12]), '', String(r[9]).trim(), String(r[10]).trim() === '' ? null : num(r[10])]);
    var tm = String(r[2]).match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i), mins = 0;
    if (tm) { var hh = Number(tm[1]) % 12; if (/pm/i.test(tm[3] || '')) hh += 12; else if (!tm[3]) hh = Number(tm[1]); mins = hh * 60 + Number(tm[2]); }
    var lk = dk + ('000' + mins).slice(-4);
    if (lk > latestKey) { latestKey = lk; latest = { date: dk, time: String(r[2]).trim() }; }
  });
  var out = { today: todayKey, entries: entries, latest: latest, readAt: { ms: Date.now(), txt: Utilities.formatDate(new Date(), tz, 'M/d h:mm a z') } };
  try { cache.put('today1', JSON.stringify(out), 45); } catch (e2) {}
  return out;
}


// "Data accuracy" view: per week (Monday start) counts of record issues from IMPORT planting entries (Finished + Plugs), and % good data.
// Real records = entry type not Marker. Good = status OK. Start records ('Empieza', no qty) are normal and not an issue; qty 1 on a real plant instead of Empieza is counted as marker. Cached 5 minutes.
function getAccuracy() {
  var cache = CacheService.getScriptCache();
  try { var hit = cache.get('acc2'); if (hit) return JSON.parse(hit); } catch (e1) {}
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), tz = ss.getSpreadsheetTimeZone();
  var en = ss.getSheetByName('IMPORT planting entries');
  var rows = (en && en.getLastRow() >= 5) ? en.getRange(5, 1, en.getLastRow() - 4, 17).getDisplayValues() : [];
  var wk = {};
  rows.forEach(function (r) {
    var m = String(r[1]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m || !String(r[3]).trim()) return;
    var d = new Date(Date.UTC(Number(m[3]), Number(m[1]) - 1, Number(m[2])));
    var dow = (d.getUTCDay() + 6) % 7; // Monday = 0
    var key = Utilities.formatDate(new Date(d.getTime() - dow * 86400000), 'UTC', 'yyyy-MM-dd');
    var w = wk[key] = wk[key] || { week: key, all: 0, real: 0, ok: 0, start: 0, marker: 0, fast: 0, slow: 0, first: 0, repeat: 0 };
    w.all++;
    var st = String(r[13]).trim();
    if (String(r[8]).trim() === 'Marker' || st === 'Marker') {
      // a proper start record is the plant 'Empieza' with no quantity: not an issue. A start made with qty 1 on a real plant is the issue.
      if (/^empieza$/i.test(String(r[5]).trim()) || String(r[4]).trim() === '') w.start++; else w.marker++;
      return;
    }
    w.real++;
    if (st === 'OK') w.ok++;
    else if (/too fast/i.test(st)) w.fast++;
    else if (/too slow/i.test(st)) w.slow++;
    else if (/first entry/i.test(st)) w.first++;
    if (String(r[11]).trim() === '1') w.repeat++;
  });
  var weeks = Object.keys(wk).sort().slice(-12).map(function (k) { return wk[k]; });
  var out = { weeks: weeks, readAt: { ms: Date.now(), txt: Utilities.formatDate(new Date(), tz, 'M/d h:mm a z') } };
  try { cache.put('acc2', JSON.stringify(out), 300); } catch (e2) {}
  return out;
}

// "Timeline" view: per person and day, when each kind of work happened. Planting, plugs and labels come from the IMPORT tabs of this spreadsheet (one record per point);
// order pulling comes from CG BLANCA (tab 'performance': per day and picker, first and last pick), so pulling is one block per person and day. Last 14 days. Cached 60 seconds.
var PULL_SS_ID = '1PxfE7QZfGWrJXTupcwfLZJ3bQ06VKzMPw6SsPQnkJ0o';
var AVAIL_SS_ID = '1_q9SAZVD_GMBw1TVWCcXXcec5iIPKnV2GIclzUwunmI'; // CG availability sheet, tab AVAIL CG: column BA = last edited in app (time), BB = last edited by
// Cache for big results (a cache entry holds at most 100 KB): the JSON is gzipped, turned into text and split in 90 KB pieces.
function tlCachePut(key, obj, sec) {
  try {
    var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(obj), 'application/octet-stream', 'x')).getBytes());
    var n = Math.ceil(b64.length / 90000), all = {};
    for (var i = 0; i < n; i++) all[key + '_' + i] = b64.substr(i * 90000, 90000);
    all[key] = String(n);
    CacheService.getScriptCache().putAll(all, sec);
  } catch (e) {}
}
function tlCacheGet(key) {
  try {
    var c = CacheService.getScriptCache(), n = Number(c.get(key));
    if (!n) return null;
    var keys = [], i;
    for (i = 0; i < n; i++) keys.push(key + '_' + i);
    var got = c.getAll(keys), s = '';
    for (i = 0; i < n; i++) { if (!got[key + '_' + i]) return null; s += got[key + '_' + i]; }
    return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(s), 'application/x-gzip', 'x')).getDataAsString());
  } catch (e) { return null; }
}
function getTimeline() {
  var cache = CacheService.getScriptCache();
  var hitTl = tlCacheGet('tl5'); if (hitTl) return hitTl;
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), tz = ss.getSpreadsheetTimeZone();
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), q = todayKey.split('-');
  var cutKey = Utilities.formatDate(new Date(Date.UTC(Number(q[0]), Number(q[1]) - 1, Number(q[2]) - 14)), 'UTC', 'yyyy-MM-dd');
  function num(x) { var n = Number(String(x).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
  function mins(s) {
    var m = String(s).match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
    if (!m) return -1;
    var h = Number(m[1]) % 12; if (/pm/i.test(m[3] || '')) h += 12; else if (!m[3]) h = Number(m[1]);
    return h * 60 + Number(m[2]);
  }
  // read only from the first row of the last 14 days down (the tabs hold 6 weeks and more), not the whole tab
  function recentRows(sh) {
    var last = sh ? sh.getLastRow() : 0;
    if (last < 5) return [];
    var col = sh.getRange(5, 2, last - 4, 1).getDisplayValues(), first = -1;
    for (var i = 0; i < col.length; i++) {
      var dm = String(col[i][0]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (dm && (dm[3] + '-' + ('0' + dm[1]).slice(-2) + '-' + ('0' + dm[2]).slice(-2)) >= cutKey) { first = i; break; }
    }
    if (first < 0) return [];
    return sh.getRange(5 + first, 1, last - 4 - first, 17).getDisplayValues();
  }
  var rows = recentRows(ss.getSheetByName('IMPORT planting entries')).concat(recentRows(ss.getSheetByName('IMPORT label entries')));
  var recs = [];
  rows.forEach(function (r) {
    var m = String(r[1]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m || !String(r[3]).trim()) return;
    var src = /^fin/i.test(r[0]) ? 'planting' : (/^plug/i.test(r[0]) ? 'plugs' : (/^lab/i.test(r[0]) ? 'labels' : ''));
    if (!src) return;
    var dk = m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
    if (dk < cutKey || dk > todayKey) return;
    var tm = mins(r[2]); if (tm < 0) return;
    var gap = String(r[10]).trim() === '' ? 0 : Math.round(num(r[10]) * 60);
    var mk = String(r[8]).trim() === 'Marker' || String(r[13]).trim() === 'Marker';
    // [source, day, person, minute of day, qty planted, status, minutes of credited work before this record, 1 = start marker, plant, qty entered, size, hours credited, hours at goal speed, minute of the previous record (-1 if none that day), goal per hour]
    recs.push([src, dk, String(r[3]).trim(), tm, num(r[14]), String(r[13]).trim(), (!mk && String(r[13]).trim() === 'OK') ? gap : 0, mk ? 1 : 0, String(r[5]).trim(), String(r[4]).trim() === '' ? '' : num(r[4]), String(r[6]).trim(), Math.round(num(r[15]) * 100) / 100, Math.round(num(r[16]) * 100) / 100, (String(r[9]).trim().split(' ')[0] === String(r[1]).trim()) ? mins(String(r[9]).trim().split(' ').slice(1).join(' ')) : -1, num(r[12])]);
  });
  var pa = tlCacheGet('tl5pa'), paHit = !!pa; // order pulling and CG Avail change slowly: cached 10 minutes
  var pulls = paHit ? pa.pulls : [], pullErr = paHit ? pa.pullErr : '';
  if (!paHit) try {
    var ps = SpreadsheetApp.openById(PULL_SS_ID).getSheetByName('performance');
    var lc = ps.getLastColumn(), v = ps.getRange(11, 1, 40, lc).getDisplayValues();
    v.forEach(function (r) {
      var m = String(r[1]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
      if (!m) return;
      var yy = Number(m[3]); if (yy < 100) yy += 2000;
      var dk = yy + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
      if (dk < cutKey || dk > todayKey) return;
      for (var c = 14; c + 9 < lc; c += 10) { // Picker blocks of 10 columns from column O: email, Name, Ayudante, Picks, First, Last, Hours, Breaks, Qty, Seconds
        var nm = String(r[c + 1]).trim(), a = mins(r[c + 4]), b = mins(r[c + 5]);
        if (!nm || a < 0 || b < 0) continue;
        pulls.push([dk, nm, a, b, num(r[c + 3]), num(r[c + 8]), Math.round(num(r[c + 6]) * 100) / 100, num(r[c + 9])]); // day, person, first pick, last pick, picks sent, qty picked, hours picked, seconds per unit
      }
    });
  } catch (e3) { pullErr = String(e3.message || e3); }
  // CG Avail: Jessica's edits, one block per day from her first to her last edit (the sheet keeps only the latest edit time per row)
  var avail = paHit ? pa.avail : [], availErr = paHit ? pa.availErr : '';
  if (!paHit) try {
    var av = SpreadsheetApp.openById(AVAIL_SS_ID).getSheetByName('AVAIL CG');
    var vv = av.getRange(4, 53, Math.max(1, av.getLastRow() - 3), 2).getDisplayValues();
    var byDay = {};
    vv.forEach(function (r) {
      var m = String(r[0]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2})/);
      if (!m || !/^jessica/i.test(String(r[1]).trim())) return;
      var dk = m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
      if (dk < cutKey || dk > todayKey) return;
      var mm = Number(m[4]) * 60 + Number(m[5]), o = byDay[dk] = byDay[dk] || { a: mm, b: mm, n: 0 };
      o.a = Math.min(o.a, mm); o.b = Math.max(o.b, mm); o.n++;
    });
    Object.keys(byDay).forEach(function (k) { avail.push([k, 'Jessica', byDay[k].a, byDay[k].b, byDay[k].n]); }); // day, person, first edit, last edit, rows edited
  } catch (e4) { availErr = String(e4.message || e4); }
  var out = { today: todayKey, recs: recs, pulls: pulls, pullErr: pullErr, avail: avail, availErr: availErr, readAt: { ms: Date.now(), txt: Utilities.formatDate(new Date(), tz, 'M/d h:mm a z') } };
  if (!paHit && !pullErr && !availErr) tlCachePut('tl5pa', { pulls: pulls, pullErr: pullErr, avail: avail, availErr: availErr }, 600);
  tlCachePut('tl5', out, 120);
  return out;
}

// Raw planting records for the "See raw data" view: every column of the IMPORT planting entries tab, newest first
function getRawEntries(src) {
  var en = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(src === 'labels' ? 'IMPORT label entries' : 'IMPORT planting entries'); // labels have their own records
  if (!en || en.getLastRow() < 4) return { head: [], rows: [] };
  var vals = en.getRange(4, 1, en.getLastRow() - 3, 17).getDisplayValues();
  var head = vals[0];
  function sortKey(r) {
    var m = String(r[1]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    var t = String(r[2]).match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
    var mins = 0;
    if (t) { var h = Number(t[1]) % 12; if (/pm/i.test(t[3] || '')) h += 12; else if (!t[3]) h = Number(t[1]); mins = h * 60 + Number(t[2]); }
    return m ? (m[3] + ('0' + m[1]).slice(-2) + ('0' + m[2]).slice(-2) + ('000' + mins).slice(-4)) : '';
  }
  var rows = vals.slice(1).filter(function (r) { return String(r[3]).trim() !== ''; });
  rows.sort(function (a, b) { var ka = sortKey(a), kb = sortKey(b); return ka < kb ? 1 : (ka > kb ? -1 : 0); });
  return { head: head, rows: rows };
}


// Scores screen: each person's DASH table (points per task and week) plus the data behind the system-scored cells.
// Order seconds rows and planting goal rows are recognised by the IMPORT tab their formula reads; every other row is typed in by a reviewer.
// lang 'en' takes the task texts from the DASH EN tab (same layout as DASH).
function getScoreTable(lang) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var tz = ss.getSpreadsheetTimeZone();
  var sh = ss.getSheetByName(SHEET_NAME);
  var rng = sh.getDataRange();
  var raw = rng.getValues();
  var shown = rng.getDisplayValues();
  var forms = rng.getFormulas();
  var enSh = lang === 'en' ? ss.getSheetByName('DASH EN') : null;
  var txt = enSh ? enSh.getDataRange().getDisplayValues() : shown;

  function key(d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); }
  function num(x) { return x === '' || x === null || isNaN(Number(x)) ? null : Number(x); }

  // Start date by label in column A, then the 10 weeks (Monday keys) and whether each week is over (system scores appear after it)
  var start = null;
  for (var s = 0; s < Math.min(raw.length, 30); s++) {
    var lb = String(raw[s][0]).trim().toLowerCase();
    if ((lb === 'fecha de inicio' || lb === 'start date') && raw[s][1] instanceof Date) start = raw[s][1];
  }
  if (!start) throw new Error('Start date not found on the DASH tab');
  var sp = key(start).split('-');
  function addDays(n) { return Utilities.formatDate(new Date(Date.UTC(Number(sp[0]), Number(sp[1]) - 1, Number(sp[2]) + n)), 'UTC', 'yyyy-MM-dd'); }
  function md(k) { var q = k.split('-'); return Number(q[1]) + '/' + Number(q[2]); }
  var todayKey = key(new Date());
  var weeks = [];
  for (var w = 1; w <= 10; w++) {
    var k0 = addDays(7 * (w - 1));
    weeks.push({ n: w, key: k0, label: md(k0) + ' \u2013 ' + md(addDays(7 * (w - 1) + 6)), over: todayKey >= addDays(7 * w), endLabel: md(addDays(7 * w)) });
  }

  // Team order seconds per week (IMPORT order seconds: A week #, B week start, C team sec/unit, D units)
  var orders = {};
  var osh = ss.getSheetByName('IMPORT order seconds');
  if (osh) osh.getRange(5, 1, 12, 5).getValues().forEach(function (r) {
    if (r[1] instanceof Date && num(r[2]) !== null) orders[key(r[1])] = { sec: Number(r[2]), units: Number(r[3]) || 0 };
  });

  // Planting per person and week: Finished (L hours, O hours at goal speed) and Plugs (J hours, M hours at goal speed)
  var plantAll = {}, pnames = {};
  function addPlant(tab, hCol, gCol, which) {
    var t = ss.getSheetByName(tab);
    if (!t || t.getLastRow() < 6) return;
    t.getRange(6, 1, t.getLastRow() - 5, 15).getValues().forEach(function (r) {
      if (!(r[0] instanceof Date)) return;
      var nm = String(r[1]).trim();
      if (!nm) return;
      var lk = nm.toLowerCase();
      if (!pnames[lk]) pnames[lk] = nm;
      var byWeek = plantAll[lk] || (plantAll[lk] = {});
      var wk = byWeek[key(r[0])] || (byWeek[key(r[0])] = {});
      var x = wk[which] || (wk[which] = { h: 0, g: 0 });
      x.h += Number(r[hCol]) || 0;
      x.g += Number(r[gCol]) || 0;
    });
  }
  addPlant('IMPORT finished planting', 11, 14, 'f');
  addPlant('IMPORT plugs planting', 9, 12, 'p');
  addPlant('IMPORT labels', 11, 14, 'l'); // Labels: L hours, O hours at goal speed

  // One block per person on DASH: header row (name in A, "Millas" in B) down to the "Total:" row (label in column F)
  var people = [], plant = {};
  for (var i = 0; i < raw.length; i++) {
    var hn = String(shown[i][0]).trim();
    if (!hn || !/^(millas|miles)$/i.test(String(shown[i][1]).trim())) continue;
    var name = hn.replace(/^Tareas\s+/i, '').replace(/'s Tasks$/i, '').replace(/ Tasks$/i, '').trim();
    var rows = [], total = null;
    for (var j = i + 1; j < raw.length; j++) {
      if (/^total:?$/i.test(String(shown[j][5]).trim())) { total = raw[j].slice(6, 16).map(num); break; }
      var ta = String(shown[j][0]).trim();
      if (!ta && !String(shown[j][1]).trim() && !String(shown[j][4]).trim()) break;
      var f = '';
      for (var c = 6; c < 16; c++) if (forms[j][c]) { f = forms[j][c]; break; }
      var kind = /IMPORT order seconds/i.test(f) ? 'order' : (/IMPORT (finished|plugs) planting|IMPORT labels/i.test(f) ? 'planting' : 'typed');
      var tx = (txt[j] && String(txt[j][1]).trim() === String(shown[j][1]).trim()) ? txt[j] : shown[j];
      rows.push({
        task: String(tx[0]).trim(), pts: Number(raw[j][1]) || 0, how: String(tx[2]).trim(), goal: Number(raw[j][3]) || 0,
        who: String(tx[4]).trim(), when: String(tx[5]).trim(), bonus: /^(bono|bonus)/i.test(ta), kind: kind,
        v: raw[j].slice(6, 16).map(num),
        fm: forms[j].slice(6, 16).map(function (x) { return !!x; })
      });
    }
    var lk2 = name.toLowerCase();
    people.push({ name: name, key: lk2, pn: pnames[lk2] || name, rows: rows, total: total });
    if (plantAll[lk2]) plant[lk2] = plantAll[lk2];
  }

  return { weeks: weeks, orders: orders, plant: plant, people: people };
}


// ---------- Start tab: links by theme, featured links, favorites per person ----------
// Sheet tab 'START links': rows 1-3 notes, header row 4, data from row 5.
// Columns: A Theme, B Title, C Link, D Description, E Order, F Added by, G Date, H Featured (x = shown in "Lo mas importante"), I Icon (one emoji), J Description EN (English description; D is the Spanish one), K Featured order (position inside Most important). Tab 'START themes' (created by the app): A Theme, B Theme (English), C Icon, D Order (card position)
// Sheet tab 'START favorites': rows 1-3 notes, header row 4, data from row 5. Columns: A Person, B Title, C Link, D Date

// Names that can save favorites: the people on the DASH tab (same rule as getOverview), Blanca, Jose and the managers
function startPeople() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var vals = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  var out = [], seen = {};
  function add(n) { n = String(n).trim(); if (n && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = true; out.push(n); } }
  vals.forEach(function (r) {
    var a = String(r[0]).trim(), b = String(r[1]).trim();
    if (a && /^(millas|miles)$/i.test(b)) add(a.replace(/^Tareas\s+/i, '').replace(/'s Tasks$/i, '').replace(/ Tasks$/i, ''));
  });
  add('Blanca'); add('Jose'); add('Victor');
  MANAGERS.forEach(add);
  out.sort(function (a, b) { return a.localeCompare(b); });
  return out;
}

// Links saved as favorites by one person
function startFavs(person) {
  person = String(person || '').trim().toLowerCase();
  if (!person) return [];
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('START favorites');
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 5) return [];
  var v = sh.getRange(5, 1, last - 4, 3).getDisplayValues(), out = [];
  v.forEach(function (r) { if (String(r[0]).trim().toLowerCase() === person && String(r[2]).trim()) out.push(String(r[2]).trim()); });
  return out;
}

// All links + the list of people + the favorites of "person" (optional) + the themes in display order
function getLinks(person) {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('START links');
  if (!sh) return { links: [], missing: true, people: [], favs: [], themes: [] };
  var mt = {}; // names of the links in My links (a link that is not in START links belongs to this person alone)
  var rows = startRows_(sh);
  var links = rows.map(function (r) {
    return { row: r.row, theme: r.theme, title: r.title, link: r.link, desc: r.desc, descEn: r.descEn, order: r.order, feat: r.feat, featOrd: r.featOrd, icon: r.icon };
  });
  var themes = startThemeState_(rows).map(function (e) { return { name: e.name, nameEn: e.nameEn, icon: e.icon }; });
  return { links: links, missing: false, people: startPeople(), favs: startFavs(person), themes: themes, myTop: startMyTop_(person, mt), myTitles: mt };
}

function startSafe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; } // keeps text that starts with = + - @ from becoming a formula

// Data rows of 'START links' (row 5 on) as objects; column K (Featured order) is read only if the sheet has it
function startRows_(sh) {
  var last = sh.getLastRow();
  if (last < 5) return [];
  var cols = Math.min(11, sh.getMaxColumns());
  var vals = sh.getRange(5, 1, last - 4, cols).getDisplayValues(), out = [];
  function num(v) { v = String(v == null ? '' : v).trim(); if (v === '') return ''; var n = Number(v); return isNaN(n) ? '' : n; }
  vals.forEach(function (r, i) {
    var title = String(r[1]).trim(), link = String(r[2]).trim();
    if (!title && !link) return;
    out.push({
      row: i + 5, theme: String(r[0]).trim() || 'General', title: title, link: link, desc: String(r[3]).trim(), descEn: String(r[9] || '').trim(),
      order: num(r[4]), feat: /^(x|y|yes|si|sí|true|1|★|✓)$/i.test(String(r[7]).trim()),
      featOrd: num(r[10]), icon: String(r[8] || '').trim()
    });
  });
  return out;
}

function startSortKey_(v) { return v === '' ? 1e9 : v; }
function startSortLinks_(a, b) { return (startSortKey_(a.order) - startSortKey_(b.order)) || (a.row - b.row); }
function startSortFeat_(a, b) { return (startSortKey_(a.featOrd) - startSortKey_(b.featOrd)) || startSortLinks_(a, b); }

// Tab 'START themes' (rows 1-3 notes, header row 4): A Theme, B Theme (English), C Icon, D Order. Created on the first theme edit.
function startThemesSheet_(create) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sh = ss.getSheetByName('START themes');
  if (!sh && create) {
    sh = ss.insertSheet('START themes');
    sh.getRange(1, 1, 3, 1).setValues([
      ['Sections (themes) of the Start page: English name, icon and the position of each card. Changed from the app (Start tab > Edit).'],
      ['Theme must match column A of the tab START links exactly. A theme that has no row here is shown after the others, in the order of its first link.'],
      ['You can change it here too. Order is a number (1 = first card).']
    ]);
    sh.getRange(4, 1, 1, 4).setValues([['Theme', 'Theme (English)', 'Icon', 'Order']]).setFontWeight('bold');
    sh.setFrozenRows(4);
  }
  return sh;
}

// Themes in display order: [{name, nameEn, icon, order}]. Themes with an Order number first, then the others in the order of their first link.
function startThemeState_(rows) {
  var meta = {}, tsh = startThemesSheet_(false);
  if (tsh && tsh.getLastRow() >= 5) {
    tsh.getRange(5, 1, tsh.getLastRow() - 4, 4).getDisplayValues().forEach(function (r) {
      var k = String(r[0]).trim().toLowerCase();
      if (k && !meta[k]) { var o = String(r[3]).trim(); meta[k] = { name: String(r[0]).trim(), nameEn: String(r[1]).trim(), icon: String(r[2]).trim(), order: o === '' || isNaN(Number(o)) ? '' : Number(o) }; }
    });
  }
  var list = [], seen = {};
  rows.forEach(function (r) {
    var k = r.theme.toLowerCase();
    if (seen[k]) return;
    var m = meta[k] || { nameEn: '', icon: '', order: '' };
    seen[k] = { name: r.theme, nameEn: m.nameEn, icon: m.icon, order: m.order, first: list.length };
    list.push(seen[k]);
  });
  Object.keys(meta).forEach(function (k) { if (!seen[k]) { var m = meta[k]; seen[k] = { name: m.name, nameEn: m.nameEn, icon: m.icon, order: m.order, first: list.length }; list.push(seen[k]); } }); // v111: a theme without links (added on its own) stays
  list.sort(function (a, b) { return (startSortKey_(a.order) - startSortKey_(b.order)) || (a.first - b.first); });
  return list;
}

// Rewrites the whole 'START themes' table from the list (position = Order 1..n); themes without links are dropped
function startThemeWrite_(entries) {
  var sh = startThemesSheet_(true);
  var last = sh.getLastRow();
  if (last >= 5) sh.getRange(5, 1, last - 4, Math.max(4, sh.getMaxColumns())).clearContent();
  if (!entries.length) return;
  var data = entries.map(function (e, i) { return [startSafe_(e.name), startSafe_(e.nameEn || ''), startSafe_(e.icon || ''), i + 1]; });
  if (5 + data.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 5 + data.length - 1 - sh.getMaxRows());
  sh.getRange(5, 1, data.length, 4).setValues(data);
}

function startLinksSheet_() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('START links');
  if (!sh) throw new Error("The tab 'START links' is missing in the sheet.");
  if (sh.getMaxColumns() < 11) sh.insertColumnsAfter(sh.getMaxColumns(), 11 - sh.getMaxColumns());
  if (!String(sh.getRange(4, 11).getDisplayValue()).trim()) sh.getRange(4, 11).setValue('Featured order').setFontWeight('bold');
  return sh;
}

// Runs fn(sh, rows) under the script lock and returns the fresh links
function startWrite_(person, fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = startLinksSheet_();
    fn(sh, startRows_(sh));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getLinks(person);
}

// Adds a link (item.row = 0) or updates one (item.row = sheet row; origTitle/origLink must still match that row)
function saveLink(item) {
  var theme = String(item.theme || '').trim() || 'General';
  var title = String(item.title || '').trim();
  var link = String(item.link || '').trim();
  var desc = String(item.desc || '').trim();
  var descEn = String(item.descEn || '').trim();
  var icon = String(item.icon || '').trim();
  var feat = item.feat === true ? 'x' : '';
  var ordRaw = String(item.order == null ? '' : item.order).trim();
  if (!title || !/^https?:\/\/[^\s]+$/i.test(link)) throw new Error('Title and a link starting with http:// or https:// are required.');
  if (theme.length > 40 || title.length > 120 || link.length > 500 || desc.length > 400 || descEn.length > 400 || icon.length > 8) throw new Error('Text is too long.');
  var ord = '';
  if (ordRaw !== '') { ord = Number(ordRaw); if (isNaN(ord)) throw new Error('Order must be a number.'); }
  var safe = startSafe_;
  return startWrite_(item.person, function (sh, rows) {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var row = Number(item.row) || 0;
    // a theme typed in another spelling (upper/lower case) joins the existing theme
    rows.forEach(function (r) { if (r.theme.toLowerCase() === theme.toLowerCase()) theme = r.theme; });
    // v113: one link per address (with or without a slash at the end); only checked when the address is new
    var adr = function (u) { return String(u || '').trim().replace(/\/+$/, ''); };
    if (!row || adr(item.origLink) !== adr(link)) rows.forEach(function (r) { if (r.row !== row && adr(r.link) === adr(link)) throw new Error('This link already exists: ' + r.title); });
    if (row) {
      if (row < 5) throw new Error('Invalid row.');
      var cur = sh.getRange(row, 1, 1, 7).getDisplayValues()[0];
      if (String(cur[1]).trim() !== String(item.origTitle || '').trim() || String(cur[2]).trim() !== String(item.origLink || '').trim()) throw new Error('This link was changed in the meantime. Reload and try again.');
      sh.getRange(row, 1, 1, 5).setValues([[safe(theme), safe(title), link, safe(desc), ord]]);
      sh.getRange(row, 9, 1, 2).setValues([[safe(icon), safe(descEn)]]);
      if (String(cur[2]).trim() !== link) startFeatRelink_(String(cur[2]).trim(), link); // the personal Most important lists follow the new address
    } else {
      var last = sh.getLastRow(), target = 5;
      if (last >= 5) {
        var bc = sh.getRange(5, 2, last - 4, 2).getDisplayValues();
        for (var i = bc.length - 1; i >= 0; i--) { if (String(bc[i][0]).trim() || String(bc[i][1]).trim()) { target = i + 6; break; } }
      }
      var who = '';
      try { who = Session.getActiveUser().getEmail() || ''; } catch (e) {}
      var day = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
      if (target > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), target - sh.getMaxRows());
      sh.getRange(target, 1, 1, 7).setValues([[safe(theme), safe(title), link, safe(desc), ord, who, day]]);
      sh.getRange(target, 8, 1, 3).setValues([['', safe(icon), safe(descEn)]]);
    }
  });
}

// Deletes a link row (origTitle/origLink must still match that row)
function deleteLink(row, origTitle, origLink, person) {
  row = Number(row) || 0;
  if (row < 5) throw new Error('Invalid row.');
  return startWrite_(person, function (sh) {
    var cur = sh.getRange(row, 1, 1, 7).getDisplayValues()[0];
    if (String(cur[1]).trim() !== String(origTitle || '').trim() || String(cur[2]).trim() !== String(origLink || '').trim()) throw new Error('This link was changed in the meantime. Reload and try again.');
    sh.deleteRow(row);
    startMyForget_([String(origLink || '').trim()]);
  });
}

// Saves a new order of one list of links. items = [{row, title, link}] in the new order.
// featured = true: the list "Most important" (column K), else all links of one theme (column E). Positions are renumbered 1..n.
function reorderLinks(items, featured, person) {
  if (!items || !items.length || items.length > 500) throw new Error('Invalid list.');
  var changed = 'This link was changed in the meantime. Reload and try again.';
  return startWrite_(person, function (sh, rows) {
    var by = {}, seen = {}, picked = [], isF = featured === true || featured === 'true';
    rows.forEach(function (r) { by[r.row] = r; });
    items.forEach(function (it) {
      var r = by[Number(it.row)];
      if (!r || seen[r.row] || r.title !== String(it.title || '').trim() || r.link !== String(it.link || '').trim()) throw new Error(changed);
      seen[r.row] = true; picked.push(r);
    });
    var theme = picked[0].theme.toLowerCase();
    var cur = rows.filter(function (r) { return isF ? r.feat : r.theme.toLowerCase() === theme; });
    if (cur.length !== picked.length) throw new Error(changed);
    picked.forEach(function (r) { if (isF ? !r.feat : r.theme.toLowerCase() !== theme) throw new Error(changed); });
    picked.forEach(function (r, k) { sh.getRange(r.row, isF ? 11 : 5).setValue(k + 1); });
  });
}

// Most important (on Home for everyone): items = [{row, title, link}] = the whole new list in its order. All other links lose the mark.
function setFeatured(items, person) {
  items = items || [];
  if (items.length > 40) throw new Error('Too many links in Most important (40 at most).');
  return startWrite_(person, function (sh, rows) {
    var by = {}, pos = {};
    rows.forEach(function (r) { by[r.row] = r; });
    items.forEach(function (it, k) {
      var r = by[Number(it.row)];
      if (!r || pos[r.row] || r.title !== String(it.title || '').trim() || r.link !== String(it.link || '').trim()) throw new Error('This link was changed in the meantime. Reload and try again.');
      pos[r.row] = k + 1;
    });
    rows.forEach(function (r) {
      var p = pos[r.row] || '';
      if (!!p !== r.feat) sh.getRange(r.row, 8).setValue(p ? 'x' : '');
      if (r.featOrd !== p) sh.getRange(r.row, 11).setValue(p);
    });
  });
}

// Renames a theme (all its links), sets its English name and icon. Renaming to the name of another theme merges them.
function renameTheme(oldName, name, nameEn, icon, person) {
  oldName = String(oldName || '').trim(); name = String(name || '').trim(); nameEn = String(nameEn || '').trim(); icon = String(icon || '').trim();
  if (!oldName || !name) throw new Error('The theme needs a name.');
  if (name.length > 40 || nameEn.length > 40 || icon.length > 8) throw new Error('Text is too long.');
  return startWrite_(person, function (sh, rows) {
    var entries = startThemeState_(rows), mine = null, other = null;
    entries.forEach(function (e) {
      if (e.name.toLowerCase() === oldName.toLowerCase()) mine = e;
      else if (e.name.toLowerCase() === name.toLowerCase()) other = e;
    });
    if (!mine) throw new Error('This theme was changed in the meantime. Reload and try again.');
    rows.forEach(function (r) { if (r.theme.toLowerCase() === oldName.toLowerCase() && r.theme !== (other ? other.name : name)) sh.getRange(r.row, 1).setValue(startSafe_(other ? other.name : name)); });
    if (other) { other.nameEn = nameEn; other.icon = icon; entries.splice(entries.indexOf(mine), 1); }
    else { mine.name = name; mine.nameEn = nameEn; mine.icon = icon; }
    startThemeWrite_(entries);
  });
}

// v111: adds a theme on its own (no link needed); it shows as an empty card until links are added
function addTheme(name, nameEn, icon, person) {
  name = String(name || '').replace(/\s+/g, ' ').trim(); nameEn = String(nameEn || '').trim(); icon = String(icon || '').trim();
  if (!name) throw new Error('The theme needs a name.');
  if (name.length > 40 || nameEn.length > 40 || icon.length > 8) throw new Error('Text is too long.');
  return startWrite_(person, function (sh, rows) {
    var entries = startThemeState_(rows);
    entries.forEach(function (e) { if (e.name.toLowerCase() === name.toLowerCase()) throw new Error('A theme with this name already exists.'); });
    entries.push({ name: name, nameEn: nameEn, icon: icon });
    startThemeWrite_(entries);
  });
}

// ---------- v111: Most important per person. Tab 'START featured': rows 1-3 notes, header row 4, data from row 5. A Person, B Title, C Link, D Order, E Date.
// A person without rows sees the shared list (column Featured of START links). A row with an empty link means "my list is empty".
function startFeatSheet_(create) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sh = ss.getSheetByName('START featured');
  if (!sh && create) {
    sh = ss.insertSheet('START featured');
    sh.getRange(1, 1, 3, 1).setValues([
      ['The Most important cards of each person on the Start tab of the Dash app. One row per person and link, Order = position (1 = first).'],
      ['Person = the name picked in the app (nobody verifies it). A person with no rows here sees the shared list (column Featured of the tab START links).'],
      ['Do not change the header row or move columns: the app reads columns A to D by position. The app fills all columns.']
    ]);
    sh.getRange(4, 1, 1, 5).setValues([['Person', 'Title', 'Link', 'Order', 'Date']]).setFontWeight('bold');
    sh.setFrozenRows(4);
  }
  return sh;
}

// Links of one person in order, or null when the person has no own list yet
function startMyTop_(person, titles) {
  person = String(person || '').trim().toLowerCase();
  if (!person) return null;
  var sh = startFeatSheet_(false);
  if (!sh || sh.getLastRow() < 5) return null;
  var v = sh.getRange(5, 1, sh.getLastRow() - 4, 4).getDisplayValues(), mine = [], any = false;
  v.forEach(function (r, i) {
    if (String(r[0]).trim().toLowerCase() !== person) return;
    any = true;
    var link = String(r[2]).trim();
    if (link && titles) titles[link] = String(r[1]).trim();
    if (link) mine.push({ link: link, ord: Number(r[3]) || 0, i: i });
  });
  if (!any) return null;
  mine.sort(function (a, b) { return (a.ord - b.ord) || (a.i - b.i); });
  return mine.map(function (m) { return m.link; });
}

// Saves the whole Most important list of one person. items = [{title, link}] in the new order (an empty list is allowed). Returns the links like getLinks.
function setMyTop(person, items) {
  person = String(person || '').replace(/\s+/g, ' ').trim();
  if (person.length < 2 || person.length > 40) throw new Error('Invalid name.');
  items = items || [];
  if (items.length > 40) throw new Error('Too many links in Most important (40 at most).');
  var canon = '';
  startPeople().forEach(function (n) { if (n.toLowerCase() === person.toLowerCase()) canon = n; });
  var seen = {}, clean = [];
  items.forEach(function (it) {
    var link = String(it.link || '').trim(), title = String(it.title || '').trim().slice(0, 120);
    if (!/^https?:\/\/[^\s]+$/i.test(link) || link.length > 500) throw new Error('Invalid link.');
    if (seen[link]) return;
    seen[link] = true; clean.push({ title: title, link: link });
  });
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sh = startFeatSheet_(true), last = sh.getLastRow();
    var rows = last >= 5 ? sh.getRange(5, 1, last - 4, 1).getDisplayValues() : [];
    if (!canon) rows.forEach(function (r) { if (!canon && String(r[0]).trim().toLowerCase() === person.toLowerCase()) canon = String(r[0]).trim(); });
    if (!canon) canon = person;
    for (var i = rows.length - 1; i >= 0; i--) { if (String(rows[i][0]).trim().toLowerCase() === canon.toLowerCase()) sh.deleteRow(i + 5); }
    var day = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    var data = clean.length ? clean.map(function (it, k) { return [canon, startSafe_(it.title), it.link, k + 1, day]; }) : [[canon, '', '', 1, day]];
    var target = Math.max(5, sh.getLastRow() + 1);
    if (target + data.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), target + data.length - 1 - sh.getMaxRows());
    sh.getRange(target, 1, data.length, 5).setValues(data);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getLinks(canon);
}

// Links that were deleted for everyone also leave every My links list
function startMyForget_(links) {
  var sh = startFeatSheet_(false);
  if (!sh || sh.getLastRow() < 5) return;
  var v = sh.getRange(5, 3, sh.getLastRow() - 4, 1).getDisplayValues();
  for (var i = v.length - 1; i >= 0; i--) { var u = String(v[i][0]).trim(); if (u && links.indexOf(u) >= 0) sh.deleteRow(i + 5); }
}

// A link got a new address: the personal Most important rows and (v113) the favorites that point to the old address follow it
function startFeatRelink_(oldLink, newLink) {
  [startFeatSheet_(false), SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('START favorites')].forEach(function (sh) {
    if (!sh || sh.getLastRow() < 5) return;
    var rg = sh.getRange(5, 3, sh.getLastRow() - 4, 1), v = rg.getDisplayValues(), hit = false;
    v.forEach(function (r) { if (String(r[0]).trim() === oldLink) { r[0] = newLink; hit = true; } });
    if (hit) rg.setValues(v);
  });
}

// Deletes a theme with all its links
function deleteTheme(name, person) {
  name = String(name || '').trim();
  if (!name) throw new Error('Invalid theme.');
  return startWrite_(person, function (sh, rows) {
    var entries = startThemeState_(rows), keep = [], found = false;
    entries.forEach(function (e) { if (e.name.toLowerCase() === name.toLowerCase()) found = true; else keep.push(e); });
    if (!found) throw new Error('This theme was changed in the meantime. Reload and try again.');
    var del = rows.filter(function (r) { return r.theme.toLowerCase() === name.toLowerCase(); }).map(function (r) { return r.row; }).sort(function (a, b) { return b - a; });
    var gone = rows.filter(function (r) { return del.indexOf(r.row) >= 0; }).map(function (r) { return r.link; });
    del.forEach(function (r) { sh.deleteRow(r); });
    startMyForget_(gone.filter(function (u) { return !rows.some(function (r) { return r.link === u && del.indexOf(r.row) < 0; }); }));
    startThemeWrite_(keep);
  });
}

// Saves a new order of the theme cards. names = all theme names in the new order.
function reorderThemes(names, person) {
  var changed = 'This theme was changed in the meantime. Reload and try again.';
  return startWrite_(person, function (sh, rows) {
    var entries = startThemeState_(rows), map = {}, seen = {}, out = [];
    names = names || [];
    if (names.length !== entries.length) throw new Error(changed);
    entries.forEach(function (e) { map[e.name.toLowerCase()] = e; });
    names.forEach(function (n) {
      var k = String(n || '').trim().toLowerCase(), e = map[k];
      if (!e || seen[k]) throw new Error(changed);
      seen[k] = true; out.push(e);
    });
    startThemeWrite_(out);
  });
}

// Saves (on = true) or removes (on = false) one favorite of one person; returns that person's favorites
function toggleFavorite(person, title, link, on) {
  person = String(person || '').trim();
  link = String(link || '').trim();
  title = String(title || '').trim();
  person = person.replace(/\s+/g, ' ');
  if (person.length < 2 || person.length > 40) throw new Error('Invalid name.');
  var canon = '';
  startPeople().forEach(function (n) { if (n.toLowerCase() === person.toLowerCase()) canon = n; }); // listed people keep their spelling
  if (!/^https?:\/\/[^\s]+$/i.test(link) || link.length > 500) throw new Error('Invalid link.');
  function safe(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sh = ss.getSheetByName('START favorites');
    if (!sh) throw new Error("The tab 'START favorites' is missing in the sheet.");
    var last = sh.getLastRow();
    var rows = last >= 5 ? sh.getRange(5, 1, last - 4, 3).getDisplayValues() : [];
    if (!canon) rows.forEach(function (r) { if (!canon && String(r[0]).trim().toLowerCase() === person.toLowerCase()) canon = String(r[0]).trim(); }); // same typed name, same spelling as before
    if (!canon) canon = person;
    var hit = [];
    rows.forEach(function (r, i) { if (String(r[0]).trim().toLowerCase() === canon.toLowerCase() && String(r[2]).trim() === link) hit.push(i + 5); });
    if (on === true || on === 'true') {
      if (!hit.length) {
        var target = Math.max(5, last + 1);
        var day = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
        if (target > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), target - sh.getMaxRows());
        sh.getRange(target, 1, 1, 4).setValues([[canon, safe(title.slice(0, 120)), link, day]]);
      }
    } else {
      for (var i = hit.length - 1; i >= 0; i--) sh.deleteRow(hit[i]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return startFavs(canon);
}

// Priority 1-4 per plant #, read-only from the CG DATABASE sheet (tab 'PLANT LIST connected': column A = plant #, column P = URC prioridades 1-4). Plant # per item comes from the tab 'Incoming' (Plant # col Q, ID col V) of the Plug / Finished Planting sheet.
var PRIO_DB_ID = '1jO4v8F2rxtn0_PxFjbFCESLyYAUSxi6CjtxAr5zbNU8', PLUG_SHEET_ID = '1OK8tZaGvYjAKAPHNaqFfOqk0U9WfCxOTJscKKHY9LO4';
function getPrioMap_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('prioMap1');
  if (hit) return JSON.parse(hit);
  var sh = SpreadsheetApp.openById(PRIO_DB_ID).getSheetByName('PLANT LIST connected');
  var map = {};
  if (sh && sh.getLastRow() >= 6) {
    var n = sh.getLastRow() - 5, a = sh.getRange(6, 1, n, 1).getDisplayValues(), p = sh.getRange(6, 16, n, 1).getValues();
    for (var i = 0; i < n; i++) {
      var k = String(a[i][0]).trim(), pr = Number(p[i][0]);
      if (k && pr >= 1 && pr <= 4 && pr === Math.floor(pr)) map[k] = pr;
    }
  }
  try { cache.put('prioMap1', JSON.stringify(map), 600); } catch (e) {}
  return map;
}
function getPrioByItemId_(ids) { // { itemId: {plant, prio} } for the ids asked
  var out = {}, map = getPrioMap_();
  var sh = SpreadsheetApp.openById(PLUG_SHEET_ID).getSheetByName('Incoming');
  if (!sh || sh.getLastRow() < 4) return out;
  var want = {}; ids.forEach(function (x) { if (x) want[x] = 1; });
  var v = sh.getRange(4, 17, sh.getLastRow() - 3, 6).getDisplayValues(); // Q..V
  for (var r = 0; r < v.length; r++) {
    var id = String(v[r][5]).trim();
    if (!want[id]) continue;
    var pl = String(v[r][0]).trim();
    out[id] = { plant: pl, prio: map[pl] || 0 };
  }
  return out;
}

// ---------- Work week tab: incoming only (one week at a time), data from the tab 'IMPORT work week' ----------
// That tab imports from the sheet 'Plug / Finished Planting': overview B11:I13 of 'Labor Summary (goal rates)', and the incoming items of the week from 'Incoming_arrived'.
function getWorkWeek() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('IMPORT work week');
  if (!sh) return { missing: true };
  var head = sh.getRange(4, 2, 2, 1).getValues();
  var week = head[0][0], target = head[1][0];
  if (week === '' || String(week).charAt(0) === '#') return { error: 'import' };
  var ov = sh.getRange(9, 1, 3, 8), ovV = ov.getValues(), ovD = ov.getDisplayValues();
  var overview = [];
  for (var i = 0; i < 3; i++) {
    var area = String(ovD[i][0]).trim();
    if (!area) continue;
    if (area.charAt(0) === '#') return { error: 'import' };
    var planned = parseFloat(String(ovD[i][4]).replace(/,/g, '')); // what the sheet shows: a dash or empty means nothing planned, so no bar
    var planted = parseFloat(String(ovD[i][3]).replace(/,/g, '')) || 0;
    var rem = ovV[i][2] === '' ? NaN : Number(ovV[i][2]);
    overview.push({
      key: /plug/i.test(area) ? 'plug' : (/finished/i.test(area) ? 'finished' : 'hb'),
      area: area, period: String(ovD[i][1]), remaining: String(ovD[i][2]), planted: String(ovD[i][3]), planned: String(ovD[i][4]),
      pct: String(ovD[i][5]), hours: String(ovD[i][6]), workers: String(ovD[i][7]),
      remainingNum: isNaN(rem) ? null : rem,
      left: (isNaN(planned) || planned <= 0) ? null : Math.max(0, Math.min(1, 1 - planted / planned)) // same rule as the status bar in the source sheet
    });
  }
  // Second table: plug and finished planting for the weeks after the incoming week (block S:Z of the tab, rows 4 and 9-10)
  var plan = null;
  try {
    var pg = sh.getRange(9, 19, 3, 8), pd = pg.getDisplayValues(), pt = sh.getRange(4, 20).getValue(), prow = [];
    for (var j = 0; j < 3; j++) {
      var pa = String(pd[j][0]).trim();
      if (!pa || pa.charAt(0) === '#') continue;
      var ppl = parseFloat(String(pd[j][4]).replace(/,/g, '')), ppd = parseFloat(String(pd[j][3]).replace(/,/g, '')) || 0;
      prow.push({
        key: /plug/i.test(pa) ? 'plug' : (/HB/i.test(pa) ? 'hb' : 'finished'), area: pa, period: String(pd[j][1]), remaining: String(pd[j][2]), planted: String(pd[j][3]), planned: String(pd[j][4]),
        pct: String(pd[j][5]), hours: String(pd[j][6]), workers: String(pd[j][7]),
        left: (isNaN(ppl) || ppl <= 0) ? null : Math.max(0, Math.min(1, 1 - ppd / ppl))
      });
    }
    var tgp = (pt === '' || isNaN(Number(pt))) ? 1 : Number(pt);
    if (prow.length) plan = { target: tgp, rows: prow };
  } catch (ePlan) { plan = null; } // the incoming table still works without it
  // Plan lines behind the Planting weeks table (tab 'IMPORT work week lines': plug block A:N, finished block P:AC, header row 4, data from row 5)
  var planLines = { plug: [], finished: [], hb: [] };
  try {
    var ls = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('IMPORT work week lines');
    if (ls && ls.getLastRow() >= 5) {
      var nu = function (x) { return Number(String(x).replace(/,/g, '')) || 0; };
      ls.getRange(5, 1, ls.getLastRow() - 4, 45).getDisplayValues().forEach(function (r) {
        if (String(r[0]).trim() && String(r[0]).charAt(0) !== '#') planLines.plug.push({ item: String(r[0]).trim(), genus: r[1], variety: r[2], date: r[3], loc: r[4], goal: nu(r[5]), io: nu(r[6]), units: nu(r[7]), planted: String(r[9]).toUpperCase() === 'TRUE', qty: r[10], locP: r[11], actual: r[12], why: r[13] });
        if (String(r[15]).trim() && String(r[15]).charAt(0) !== '#') planLines.finished.push({ item: String(r[15]).trim(), genus: r[16], variety: r[17], date: r[18], loc: r[19], goal: nu(r[20]), io: nu(r[21]), units: nu(r[22]), planted: String(r[24]).toUpperCase() === 'TRUE', qty: r[25], locP: r[26], actual: r[27], why: '' });
        if (String(r[31]).trim() && String(r[31]).charAt(0) !== '#') planLines.hb.push({ item: String(r[31]).trim(), genus: r[32], variety: r[33], date: r[34], loc: r[35], goal: nu(r[36]), io: nu(r[37]), units: nu(r[38]), planted: String(r[40]).toUpperCase() === 'TRUE', qty: r[41], locP: r[42], actual: r[43], why: '' });
      });
    }
  } catch (eLines) { planLines = { plug: [], finished: [], hb: [] }; } // the Planting weeks table still works without the lines
  var items = [];
  var last = sh.getLastRow();
  if (last >= 14) {
    var rg = sh.getRange(14, 1, last - 13, 17), v = rg.getValues(), d = rg.getDisplayValues();
    for (var r = 0; r < v.length; r++) {
      var size = String(d[r][0]).trim(), genus = String(d[r][1]).trim(), variety = String(d[r][2]).trim();
      if (!genus && !size) continue;
      if (size.charAt(0) === '#') continue;
      var hasIn = /in/i.test(size), isHB = hasIn && /HB/i.test(variety); // same rules as the source sheet: size contains "in" = finished pots, variety contains HB = HBs
      items.push({
        size: size, genus: genus, variety: variety, goal: Number(v[r][3]) || 0, flats: String(d[r][4]), plug: String(d[r][5]).trim(),
        loc: String(d[r][6]).trim(), plantDate: String(d[r][7]), to: String(d[r][9]).trim(), vendor: String(d[r][10]).trim(),
        planted: v[r][13] === true || String(d[r][13]).toUpperCase() === 'TRUE', qtyPlanted: String(d[r][14]),
        area: isHB ? 'hb' : (hasIn ? 'finished' : 'plug'), id: String(d[r][12]).trim(), from: String(d[r][8]).trim(), plant: '', prio: 0, wk: String(d[r][11]).trim()
      });
    }
  }
  // v110: the table holds this week AND last week; the column 'Incoming week' splits them (last week = week - 1)
  var wkN = parseInt(week, 10), lastWk = String(wkN > 1 ? wkN - 1 : 52), litems = [];
  var thisItems = [];
  items.forEach(function (x) { if (x.wk === lastWk) litems.push(x); else thisItems.push(x); });
  items = thisItems;
  var lastWeek = { week: lastWk, items: litems };
  var labels = null;
  if (WW_LABELS_ON) { try { labels = getWorkLabels_(); } catch (eLab) { labels = { ok: false }; } } // the rest of the Work week still works without Labeling
  var prioOk = true;
  try {
    var pm = getPrioByItemId_(items.concat(litems).map(function (x) { return x.id; }));
    items.concat(litems).forEach(function (x) { var q = pm[x.id]; if (q) { x.plant = q.plant; x.prio = q.prio; } });
  } catch (e) { prioOk = false; } // the Work week still works without priorities
  return {
    prioOk: prioOk, last: lastWeek, plan: plan, planLines: planLines, labels: labels, missing: false, week: String(week), target: Number(target) || 0, overview: overview, items: items,
    readAt: { ms: Date.now(), txt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d h:mm a z') },
    planSheetUrl: 'https://docs.google.com/spreadsheets/d/1OK8tZaGvYjAKAPHNaqFfOqk0U9WfCxOTJscKKHY9LO4/edit?gid=969584319#gid=969584319&range=B14',
    sheetUrl: 'https://docs.google.com/spreadsheets/d/1CD6mirTQD70kw1Y1oR37-gbTuUoezTGtK5dwTH3XqVA/edit?gid=1205559600#gid=1205559600&range=A1'
  };
}


// ---------- Work week: Labeling ----------
// Lines of the tab 'Puse bandera' (Plug / Finished Planting sheet; columns A:V) that the CTG Planting app labels view lists:
// Planted on App = TRUE (Q), Actual Plant Date (V) in the last 28 days, not Primera Plantation, no HB in the variety. Labelled = Label added (R), exactly what the planting app's Add Labels tab shows. (Checked 2026-12-07: 18 of 126 such lines have no record on GF_Add_Labels, because the app sets the flag when the button is tapped, before the form is sent.)
// Remaining = qty planted of lines without a label. Hours = remaining / goal labels per hour of the size (tab IMPORT labels, E4:G4). Cached 5 minutes.
function getWorkLabels_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('wwLab4');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var sh = SpreadsheetApp.openById('1OK8tZaGvYjAKAPHNaqFfOqk0U9WfCxOTJscKKHY9LO4').getSheetByName('Puse bandera');
  if (!sh) return { ok: false };
  var tz = 'America/Los_Angeles', last = sh.getLastRow();
  var from = Utilities.formatDate(new Date(Date.now() - 28 * 86400000), tz, 'yyyy-MM-dd');
  var goal = {};
  try {
    var gv = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('IMPORT labels').getRange(4, 5, 1, 3).getValues()[0];
    goal['2in'] = Number(gv[0]) || 0; goal['4in'] = Number(gv[1]) || 0; goal['6in'] = Number(gv[2]) || 0;
  } catch (eG) {}
  var lines = [], done = 0, rem = 0, hours = 0;
  if (last >= 3) {
    sh.getRange(3, 1, last - 2, 22).getValues().forEach(function (r) {
      if (!(r[16] === true || String(r[16]).toUpperCase() === 'TRUE')) return;
      var d = r[21];
      if (!(d instanceof Date)) return;
      var ds = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
      if (ds < from) return;
      var genus = String(r[1]).trim(), variety = String(r[2]).trim(), size = String(r[0]).trim();
      if (!genus && !variety) return;
      if (genus === 'Primera' && variety === 'Plantation') return;
      if (/hb/i.test(variety) || /^hb/i.test(size)) return; // HBs left out: the planting app only checks the variety (case-insensitive); v97 also leaves out lines whose Size starts with HB (2 lines, 325 plants on 2026-12-07)
      var q = Number(r[19]) || 0, lb = (r[17] === true || String(r[17]).toUpperCase() === 'TRUE');
      lines.push({ item: size || '—', genus: genus, variety: variety, units: q, planted: lb, actual: Utilities.formatDate(d, tz, 'M/d/yyyy'), loc: String(r[20]).trim(), by: String(r[18]).trim(), date: '', locP: '', qty: '', why: '' });
      if (lb) done += q; else { rem += q; if (goal[size] > 0) hours += q / goal[size]; }
    });
  }
  var out = { ok: true, lines: lines, doneQty: done, remQty: rem, total: done + rem, hours: hours, url: 'https://docs.google.com/spreadsheets/d/1OK8tZaGvYjAKAPHNaqFfOqk0U9WfCxOTJscKKHY9LO4/edit?gid=' + sh.getSheetId() + '#gid=' + sh.getSheetId() };
  try { cache.put('wwLab4', JSON.stringify(out), 300); } catch (eC) {} // cache limit 100 KB: skip silently if too large
  return out;
}

// ---------- Ask tab (chat-style data lookup, no AI yet) ----------
// Reads the CG Production Management sheet: 'Production Plan' (header row 4, data from row 5), 'URC Orders' (header row 2, data from row 3)
// and 'Incoming Plan 2' (header row 3, data from row 4). The question is split into month / week / size / source words; every other word must appear in the plant name.
// To switch AI on later, replace the body of askQuestion with a call that sends the question plus these sections to the model.
var ASK_INC_ID = '1OK8tZaGvYjAKAPHNaqFfOqk0U9WfCxOTJscKKHY9LO4'; // Plug / Finished Planting: tab Incoming (header row 3, current week only)
var ASK_URC_ID = '1uYWyLoK2ujBrVxoFKKTE7zGQbXDNY-FtxcIKNgj82zE'; // CG URCs: tab URC ORDERS (header row 3)
var ASK_PROD_ID = '1eF53WTexVdCWSgOZtCrVjser62Dj2I3HXd6LWP9_PQE'; // CG Production Plan: tab Production Plan (header row 3)
var ASK_FIN_ID = '1uMv0lhxSOXaXw9XhmPjnyl2s6W10SPe09yZ7ac0RTlg'; // CG Inventory App: tab GF_Planting (finished planting records)
var ASK_PLUG_ID = '1rIkxAMl_mrXiMA-xyUWBS4GJas_Sb3I1FWQcPzMVuS8'; // CG INVENTORY: tab GF_PlugPlanting (plug planting records)
function askQuestion(question) {
  var q = String(question || '').trim().slice(0, 300);
  var t0 = Date.now();
  var tz = 'America/Los_Angeles'; // the business runs on Pacific time, whatever the spreadsheet's own time zone is
  function norm(s) { return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, ''); }
  function dkey(v) {
    if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    var s = String(v).trim(); if (!s) return '';
    var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
    var d = new Date(s); return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  }
  function num(x) { var n = Number(String(x).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
  function isoWeek(k) { var p = k.split('-'), d = new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]))); var day = d.getUTCDay() || 7; d.setUTCDate(d.getUTCDate() + 4 - day); var y0 = new Date(Date.UTC(d.getUTCFullYear(), 0, 1)); return Math.ceil(((d - y0) / 86400000 + 1) / 7); }
  function addDays(k, n) { var p = k.split('-'); return Utilities.formatDate(new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + n)), 'UTC', 'yyyy-MM-dd'); }
  var MN = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
  var MS = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var n = norm(q), rest = ' ' + n.replace(/[^a-z0-9 ]/g, ' ') + ' ';
  var notes = [], filterTxt = [];

  // when: month (optionally with a year), this week or next week
  var from = '', to = '', yearTxt = (rest.match(/ (20\d\d) /) || [])[1] || '';
  var mo = -1;
  for (var i = 0; i < 12; i++) if (rest.indexOf(' ' + MN[i] + ' ') >= 0 || rest.indexOf(' ' + MS[i] + ' ') >= 0) { mo = i; rest = rest.replace(' ' + MN[i] + ' ', ' ').replace(' ' + MS[i] + ' ', ' '); break; }
  if (mo >= 0) {
    var cy = Number(todayKey.slice(0, 4)), cm = Number(todayKey.slice(5, 7)) - 1;
    var yy = yearTxt ? Number(yearTxt) : (mo >= cm ? cy : cy + 1);
    from = yy + '-' + ('0' + (mo + 1)).slice(-2) + '-01';
    to = Utilities.formatDate(new Date(Date.UTC(yy, mo + 1, 0)), 'UTC', 'yyyy-MM-dd');
    filterTxt.push(MN[mo].charAt(0).toUpperCase() + MN[mo].slice(1) + ' ' + yy);
    if (!yearTxt) notes.push('No year given: using ' + yy + '.');
  } else {
    var wk = /( this week | esta semana )/.test(rest) ? 0 : (/( next week | proxima semana | semana que viene )/.test(rest) ? 1 : -1);
    if (wk >= 0) {
      var dow = new Date(todayKey + 'T12:00:00Z').getUTCDay(), mon = addDays(todayKey, -((dow + 6) % 7) + 7 * wk);
      from = mon; to = addDays(mon, 6); filterTxt.push((wk ? 'Next week' : 'This week') + ' (' + from + ' to ' + to + ')');
    }
  }
  rest = rest.replace(/ (this week|next week|esta semana|proxima semana|semana que viene|20\d\d) /g, ' ');

  // size, e.g. 4in, 4 in, 4inHB
  var size = '';
  var sm = rest.match(/ (\d{1,2}) ?(in|inch|inches|pulgada|pulgadas)( hb)? /);
  if (sm) { size = sm[1] + 'in' + (sm[3] ? 'hb' : ''); rest = rest.replace(sm[0], ' '); filterTxt.push(size); }
  else { var sm2 = rest.match(/ (\d{1,2}in)(hb)? /); if (sm2) { size = sm2[1] + (sm2[2] || ''); rest = rest.replace(sm2[0], ' '); filterTxt.push(size); } }

  // which data: incoming (URC orders) and/or the production plan
  var wantIn = /( incoming | arriv\w* | urc | urcs | llega\w* | pedid\w* | order | orders | vendor | received | recib\w* )/.test(rest);
  var wantPl = /( plan | planned | plant | planted | planting | production | produccion | ready | listo | goal | meta | siembra | sembrar )/.test(rest);
  if (!wantIn && !wantPl) { wantIn = true; wantPl = true; }
  var stop = ' how many much is are of this that for in on at the a an what which check show me tell give list all any to from by with and or do we our there be will when was were have has it its i can you please total qty quantity quantities amount need needed expected planned plan plant planted planting production ready goal incoming arriving arrives arrive urc urcs order orders vendor como cuantos cuantas cuanto cuanta hay de la el los las para en que se esta estan por con y o un una del al mes plantas planta pedidos pedido llega llegan meta ';
  var words = rest.split(' ').filter(function (w) { return w && stop.indexOf(' ' + w + ' ') < 0 && !/^\d+$/.test(w); });
  if (words.length) filterTxt.unshift('"' + words.join(' ') + '"');
  if (!words.length && !from && !size) {
    return { question: q, ok: false, sections: [], notes: [], filter: '', ms: Date.now() - t0 };
  }
  function nameOk(h) { var hh = norm(h); for (var w = 0; w < words.length; w++) if (hh.indexOf(words[w]) < 0) return false; return true; }
  function inRange(k) { return !!k && (!from || (k >= from && k <= to)); }
  var CAP = 500, sections = [];
  // The big tabs are read once and kept for 15 minutes in the script cache (compact rows, in slices under 100 KB per key)
  var cache = CacheService.getScriptCache();
  function load(key, build) {
    var cnt = Number(cache.get(key + '_n'));
    if (cnt) {
      var keys = []; for (var c = 0; c < cnt; c++) keys.push(key + '_' + c);
      var got = cache.getAll(keys), txt = '', whole = true;
      keys.forEach(function (kk) { if (got[kk] == null) whole = false; else txt += got[kk]; });
      if (whole) { try { return JSON.parse(txt); } catch (e1) {} }
    }
    var data = build(), js = JSON.stringify(data), parts = {}, np = 0;
    for (var p = 0; p < js.length; p += 30000) { parts[key + '_' + np] = js.slice(p, p + 30000); np++; }
    parts[key + '_n'] = String(np);
    try { cache.putAll(parts, 900); } catch (e2) {}
    return data;
  }

  if (wantPl) {
    var plan = load('askPlan2', function () {
      var pp = SpreadsheetApp.openById(ASK_PROD_ID).getSheetByName('Production Plan'), out = [];
      pp.getRange(4, 1, Math.max(1, pp.getLastRow() - 3), 18).getValues().forEach(function (r) {
        var goal = num(r[5]); if (!(goal > 0)) return;
        out.push([String(r[0]), (String(r[1]) + ' ' + String(r[2])).trim(), String(r[9]).trim(), dkey(r[3]), dkey(r[4]), goal, String(r[10]).trim(), String(r[11]).trim(), String(r[16]).trim()]);
      });
      return out;
    });
    var hit = [];
    plan.forEach(function (r) {
      if (size && norm(r[0]).replace(/\s/g, '') !== size) return;
      if (words.length && !nameOk(r[1] + ' ' + r[2])) return;
      hit.push({ size: r[0], plant: r[1], asst: r[2], pk: r[3], rk: r[4], goal: r[5], fc: r[6], tc: r[7], vendor: r[8] });
    });
    notes.push('Production Plan lines with Goal 0 are not shown. Data is refreshed every 15 minutes.');
    var head = ['Plant date', 'Size', 'Plant', 'Goal', 'From', 'To', 'Vendor'];
    function prow(h) { return [h.pk, h.size, h.plant + (h.asst ? ' (' + h.asst + ')' : ''), h.goal, h.fc, h.tc, h.vendor]; }
    if (from) {
      var pl = hit.filter(function (h) { return inRange(h.pk); }).sort(function (a, b) { return a.pk < b.pk ? -1 : 1; });
      sections.push({ title: 'Production Plan: to plant in this period (Plant date)', head: head, rows: pl.slice(0, CAP).map(prow), more: Math.max(0, pl.length - CAP), total: pl.reduce(function (s, h) { return s + h.goal; }, 0), totalLabel: 'Goal', count: pl.length });
    } else {
      var byM = {};
      hit.forEach(function (h) { if (!h.pk) return; var m = h.pk.slice(0, 7); byM[m] = byM[m] || { g: 0, c: 0 }; byM[m].g += h.goal; byM[m].c++; });
      var ms = Object.keys(byM).filter(function (m) { return m >= todayKey.slice(0, 7); }).sort();
      sections.push({ title: 'Production Plan: Goal by plant month (from this month on)', head: ['Plant month', 'Goal', 'Lines'], rows: ms.slice(0, 24).map(function (m) { return [m, byM[m].g, byM[m].c]; }), more: Math.max(0, ms.length - 24), total: ms.reduce(function (s, m) { return s + byM[m].g; }, 0), totalLabel: 'Goal', count: ms.length });
    }
  }

  if (wantPl) { // records that were actually planted, with the ready date the sheet already calculated
    var rcut = addDays(todayKey, -14); // keep records whose ready date is not older than 2 weeks
    function gfSection(key, srcId, tab, rows0, cols, title, typ) {
      var data = load(key, function () {
        var sh = SpreadsheetApp.openById(srcId).getSheetByName(tab), out = [];
        if (!sh || sh.getLastRow() < 3) return out;
        sh.getRange(3, 1, sh.getLastRow() - 2, 26).getValues().forEach(function (r) {
          var nm = String(r[cols.name]).trim(); if (!nm) return;
          var rk = dkey(r[cols.ready]); if (!rk || rk < rcut) return;
          out.push([rk, dkey(r[cols.ts]), nm, num(r[cols.qty]), String(r[cols.size]).trim()]);
        });
        return out;
      });
      var gh = [];
      data.forEach(function (r) {
        if (from ? !inRange(r[0]) : r[0] < todayKey) return;
        if (size && typ === 'Finished' && norm(r[4]).replace(/\s/g, '') !== size) return;
        if (words.length && !nameOk(r[2])) return;
        gh.push(r);
      });
      gh.sort(function (a, b) { return a[0] < b[0] ? -1 : 1; });
      sections.push({ title: title, head: ['Ready date', 'Planted', 'Plant', 'Qty', 'Size'], rows: gh.slice(0, CAP), more: Math.max(0, gh.length - CAP), total: gh.reduce(function (s, h) { return s + h[3]; }, 0), totalLabel: 'Qty', count: gh.length });
    }
    gfSection('askGfFin', ASK_FIN_ID, 'GF_Planting', 3, { name: 2, qty: 3, ts: 7, ready: 20, size: 22 }, 'Planted (Finished): getting ready ' + (from ? 'in this period' : 'from today on') + ' (ready date from GF_Planting)', 'Finished');
    gfSection('askGfPlug', ASK_PLUG_ID, 'GF_PlugPlanting', 3, { name: 1, qty: 2, ts: 3, ready: 17, size: 7 }, 'Planted (Plugs): getting ready ' + (from ? 'in this period' : 'from today on') + ' (ready date from GF_PlugPlanting)', 'Plugs');
    if (size) notes.push('The size filter applies to Finished planting records only (plug records show the tray size).');
  }

  if (wantIn) {
    var cutoff = addDays(todayKey, -365);
    var urc = load('askUrc2', function () {
      var uo = SpreadsheetApp.openById(ASK_URC_ID).getSheetByName('URC ORDERS'), out = [];
      uo.getRange(4, 1, Math.max(1, uo.getLastRow() - 3), 12).getValues().forEach(function (r) {
        if (!String(r[2]).trim()) return;
        var k = dkey(r[5]); if (!k || k < cutoff) return;
        out.push([k, String(r[0]), String(r[2]).trim(), num(r[4]), String(r[8]).trim() === '' ? '' : num(r[8]), String(r[9]).trim(), String(r[10]).trim(), String(r[11]).trim()]);
      });
      return out;
    });
    if (from && from < cutoff) notes.push('URC Orders older than ' + cutoff + ' are not included.');
    var uh = [];
    urc.forEach(function (r) {
      var k = r[0];
      if (from ? !inRange(k) : k < todayKey) return;
      if (words.length && !nameOk(r[2])) return;
      uh.push({ k: k, urc: r[1], name: r[2], qty: r[3], arr: r[4], from: r[5], to: r[6], vendor: r[7] });
    });
    uh.sort(function (a, b) { return a.k < b.k ? -1 : 1; });
    if (size) notes.push('URC Orders has no size column: the size filter is not applied there.');
    sections.push({ title: 'URC Orders: ' + (from ? 'ordered for this period' : 'ordered from today on'), head: ['Date', 'URC #', 'Name', 'Qty projected', 'Qty arrived', 'From', 'Vendor'], rows: uh.slice(0, CAP).map(function (h) { return [h.k, h.urc, h.name, h.qty, h.arr, h.from, h.vendor]; }), more: Math.max(0, uh.length - CAP), total: uh.reduce(function (s, h) { return s + h.qty; }, 0), totalLabel: 'Qty projected', count: uh.length });

    var ip = SpreadsheetApp.openById(ASK_INC_ID).getSheetByName('Incoming'); // only holds the current incoming week
    var iv = ip.getRange(4, 1, Math.max(1, ip.getLastRow() - 3), 21).getValues();
    var ih = [], isWeekQ = !!from && to === addDays(from, 6), fromWk = from ? isoWeek(from) : 0, listWk = {};
    iv.forEach(function (r) {
      var nm = (String(r[1]) + ' ' + String(r[2])).trim(); if (!nm) return;
      var wk = String(r[19]).trim(); listWk[wk] = 1;
      var pk = dkey(r[9]);
      if (from) { // a one-week question matches the list's Incoming Week (col T); a longer period matches the plant date
        if (isWeekQ) { if (wk !== String(fromWk)) return; } else if (!inRange(pk)) return;
      }
      if (size && norm(r[11]).replace(/\s/g, '') !== size) return;
      if (words.length && !nameOk(nm)) return;
      ih.push({ pk: pk, rk: dkey(r[20]), name: nm, qty: num(r[3]), goal: num(r[4]), to: String(r[11]).trim(), urc: String(r[18]), vendor: String(r[14]).trim() });
    });
    ih.sort(function (a, b) { return (a.pk || '9') < (b.pk || '9') ? -1 : 1; });
    notes.push('Incoming only holds the current incoming week (week ' + Object.keys(listWk).filter(Boolean).join(', ') + ')' + (isWeekQ ? '; this question is week ' + fromWk + '.' : '.'));
    sections.push({ title: 'Incoming: this week\'s incoming list (CTG Planting app)', head: ['Plant date', 'Ready date', 'Name', 'Qty projected', 'Goal', 'To', 'URC #', 'Vendor'], rows: ih.slice(0, CAP).map(function (h) { return [h.pk, h.rk, h.name, h.qty, h.goal, h.to, h.urc, h.vendor]; }), more: Math.max(0, ih.length - CAP), total: ih.reduce(function (s, h) { return s + h.goal; }, 0), totalLabel: 'Goal', count: ih.length });
  }
  return { question: q, ok: true, sections: sections, notes: notes, filter: filterTxt.join(' · '), ms: Date.now() - t0 };
}

// ---------- API for the GitHub Pages version of the app (Google sign-in) ----------
// The page at https://cascadetropicals.github.io/ctg-dash-app/ cannot use google.script.run, so it sends POST requests here (text/plain JSON).
// 1) action 'login': the page sends the Google ID token; it is checked with Google and answered with our own signed session (valid API_SESSION_DAYS days).
// 2) action 'rpc': the page sends the session plus the name of one of the functions below and its arguments; the function runs and its result is returned.
// Any Google account can sign in; each person then picks their own name in the app, as before. The old script.google.com address keeps working through doGet.
var GOOGLE_CLIENT_ID = '796335216653-im30hq9jmqe028l7fsjapeqnu5ptrqt6.apps.googleusercontent.com';
var API_SESSION_DAYS = 7;

// ---------- Time blocks (meetings, training ...): minutes that are not planting time ----------
// Tab 'TIME BLOCKS' (header row 4, data from row 5): A date, B person (or Everyone), C from, D to (time of day as a fraction of a day), E reason, F added by, G added at, H id.
// The CG Inventory App reads this tab and takes the minutes out of the gaps between records. Only managers can add or delete.
function tbMin_(x, tz) {
  if (x instanceof Date) { var p = Utilities.formatDate(x, tz, 'HH:mm').split(':'); return Number(p[0]) * 60 + Number(p[1]); }
  var n = Number(x); if (x === '' || isNaN(n)) return -1;
  return Math.round(n * 1440);
}
function tbIsManager_(name) {
  var n = String(name || '').trim().toLowerCase();
  for (var i = 0; i < MANAGERS.length; i++) if (MANAGERS[i].toLowerCase() === n) return true;
  return false;
}
var TB_DAYS_ = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
// weekdays text of a repeating block ("Mon,Wed"), in week order; empty = a one-day block
function tbDays_(v) {
  var have = {};
  String(v || '').split(',').forEach(function (x) { have[x.trim()] = 1; });
  return TB_DAYS_.filter(function (d) { return have[d]; });
}
function getTimeBlocks() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID), tz = ss.getSpreadsheetTimeZone();
  var sh = ss.getSheetByName('TIME BLOCKS');
  if (!sh) return { error: 'nosheet', blocks: [], people: [], managers: MANAGERS };
  var cutKey = Utilities.formatDate(new Date(Date.now() - 90 * 86400000), tz, 'yyyy-MM-dd');
  var tzP = 'America/Los_Angeles';
  var todayKey = Utilities.formatDate(new Date(), tzP, 'yyyy-MM-dd'), hiKey = Utilities.formatDate(new Date(Date.now() + 14 * 86400000), tzP, 'yyyy-MM-dd');
  var last = sh.getLastRow(), blocks = [], series = [];
  if (last >= 5) {
    sh.getRange(5, 1, last - 4, 10).getValues().forEach(function (r, i) {
      if (!(r[0] instanceof Date) || !String(r[1]).trim()) return;
      var f = tbMin_(r[2], tz), t = tbMin_(r[3], tz);
      if (f < 0 || t <= f) return;
      var day = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
      var id = String(r[7] || '') || ('r' + (i + 5)), person = String(r[1]).trim(), reason = String(r[4] || '').trim(), by = String(r[5] || '').trim();
      var days = tbDays_(r[8]);
      if (!days.length) {
        if (day < cutKey) return;
        blocks.push({ id: id, day: day, person: person, from: f, to: t, reason: reason, by: by });
        return;
      }
      // repeating block (column I = weekdays, column J = last day, empty = no end): one occurrence per matching day from the start day
      var until = r[9] instanceof Date ? Utilities.formatDate(r[9], tz, 'yyyy-MM-dd') : '';
      if (!until || until > todayKey) series.push({ id: id, person: person, from: f, to: t, reason: reason, by: by, days: days, start: day, until: until });
      var k = day > cutKey ? day : cutKey, end = until && until < hiKey ? until : hiKey;
      for (var n = 0; k <= end && n < 400; n++) {
        var ms = new Date(k + 'T12:00:00Z').getTime();
        if (days.indexOf(TB_DAYS_[(new Date(ms).getUTCDay() + 6) % 7]) >= 0) blocks.push({ id: id, day: k, person: person, from: f, to: t, reason: reason, by: by, rep: 1 });
        k = Utilities.formatDate(new Date(ms + 86400000), 'UTC', 'yyyy-MM-dd');
      }
    });
  }
  blocks.sort(function (a, b) { return a.day < b.day ? 1 : (a.day > b.day ? -1 : a.from - b.from); });
  // people = names seen in the planting records (same spelling as the source tab)
  var seen = {}, people = [];
  var pe = ss.getSheetByName('IMPORT planting entries');
  if (pe && pe.getLastRow() >= 5) pe.getRange(5, 4, pe.getLastRow() - 4, 1).getValues().forEach(function (r) {
    var n = String(r[0]).trim();
    if (n && !seen[n]) { seen[n] = 1; people.push(n); }
  });
  people.sort();
  return { blocks: blocks, series: series, people: people, managers: MANAGERS };
}
function tbWrite_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { fn(SpreadsheetApp.openById(SPREADSHEET_ID)); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  return getTimeBlocks();
}
// b = { day: 'yyyy-MM-dd', person, from: minutes, to: minutes, reason }; by = the signed-in name (must be a manager)
function saveTimeBlock(b, by) {
  if (!tbIsManager_(by)) throw new Error('Only managers can add time blocks.');
  var day = String(b && b.day || '');
  var list = (b && b.persons instanceof Array) ? b.persons : [b && b.person];
  var persons = [], seenP = {};
  list.forEach(function (p) { p = String(p || '').trim(); if (p && !seenP[p.toLowerCase()]) { seenP[p.toLowerCase()] = 1; persons.push(p); } });
  if (persons.some(function (p) { return p.toLowerCase() === 'everyone'; })) persons = ['Everyone'];
  var from = Number(b && b.from), to = Number(b && b.to);
  var reason = String(b && b.reason || '').trim().slice(0, 60);
  var rep = tbDays_((b && b.repeat instanceof Array ? b.repeat : []).join(','));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('Check the day.');
  if (!persons.length || persons.length > 60 || persons.some(function (p) { return p.length > 40; })) throw new Error('Choose who the block is for.');
  if (!reason) throw new Error('Type the reason.');
  if (isNaN(from) || isNaN(to) || from < 0 || to > 1440 || to <= from) throw new Error('Check the times: the end must be after the start.');
  if ((from >= 720 && from < 780) || (to > 720 && to <= 780)) throw new Error('A time block cannot start or end during lunch (12:00 PM to 1:00 PM). Split it around lunch.');
  return tbWrite_(function (ss) {
    var sh = ss.getSheetByName('TIME BLOCKS');
    if (!sh) throw new Error('The TIME BLOCKS tab is missing.');
    var tz = ss.getSpreadsheetTimeZone();
    var row = Math.max(sh.getLastRow(), 4) + 1, now = new Date(), dayDate = Utilities.parseDate(day, tz, 'yyyy-MM-dd');
    // one row per person (the CG Inventory App formulas match one name per row)
    var rows = persons.map(function (p) { return [dayDate, p, from / 1440, to / 1440, reason, String(by).trim(), now, Utilities.getUuid().slice(0, 8), rep.join(','), '']; });
    sh.getRange(row, 1, rows.length, 10).setValues(rows);
    sh.getRange(row, 1, rows.length, 1).setNumberFormat('m/d/yyyy');
    sh.getRange(row, 3, rows.length, 2).setNumberFormat('h:mm AM/PM');
    sh.getRange(row, 7, rows.length, 1).setNumberFormat('m/d/yyyy h:mm AM/PM');
  });
}
// id can be several ids separated by commas (the app shows one line per meeting for all the people in it)
function deleteTimeBlock(id, by) {
  if (!tbIsManager_(by)) throw new Error('Only managers can delete time blocks.');
  var want = {}, n = 0;
  String(id || '').split(',').forEach(function (x) { x = x.trim(); if (x) { want[x] = 1; n++; } });
  if (!n) throw new Error('No block.');
  return tbWrite_(function (ss) {
    var sh = ss.getSheetByName('TIME BLOCKS');
    if (!sh) throw new Error('The TIME BLOCKS tab is missing.');
    var last = sh.getLastRow();
    if (last < 5) return;
    var tz = ss.getSpreadsheetTimeZone(), today = Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM-dd');
    var rows = sh.getRange(5, 1, last - 4, 10).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (!want[String(rows[i][7]) || ('r' + (i + 5))]) continue;
      var start = rows[i][0] instanceof Date ? Utilities.formatDate(rows[i][0], tz, 'yyyy-MM-dd') : '';
      if (tbDays_(rows[i][8]).length && start && start < today) {
        // a repeating block that already ran: it ends today, the past days keep it (so old hours do not change)
        var c = sh.getRange(i + 5, 10);
        c.setValue(Utilities.parseDate(today, tz, 'yyyy-MM-dd')); c.setNumberFormat('m/d/yyyy');
      } else sh.deleteRow(i + 5);
    }
  });
}

// ---------- Feedback popup (anonymous, about once a month) ----------
// All texts, questions and limits are here. The FEEDBACK tab only receives the answers (no names, no devices, no exact times).
// Labeling section of the Work week: true = shown (set false to hide it and stop reading 'Puse bandera' for labels, together with WW_SHOW_LAB in Index.html)
var WW_LABELS_ON = true;

var FEEDBACK_CONFIG = {
  app: 'CTG App', version: 'v134', tab: 'FEEDBACK', mailTo: 'cttechsupportdev@gmail.com',
  centralId: '1yAnIV-9kSs0bNdCszVfXqQInZZMVT9tjtexDld_p3Ek', // Tech Projects workbook: the ONE central FEEDBACK tab for all apps
  scale: 5, maxText: 500, maxNote: 1000, maxPerRound: 300, maxPhotos: 3, maxPhotoChars: 1100000, maxPhotosPerRound: 150, photoFolder: 'App feedback photos',
  low: { en: 'Strongly disagree', es: 'Muy en desacuerdo' }, high: { en: 'Strongly agree', es: 'Muy de acuerdo' },
  scores: [
    { id: 'ease', en: 'The app is easy to use.', es: 'La app es fácil de usar.' },
    { id: 'trust', en: 'I trust the information in the app.', es: 'Confío en la información de la app.' }
  ],
  segment: { id: 'use', en: 'How often do you use the app?', es: '¿Con qué frecuencia usas la app?', options: [
    { id: 'daily', en: 'Daily', es: 'Todos los días' }, { id: 'weekly', en: 'A few times a week', es: 'Algunas veces por semana' }, { id: 'rare', en: 'Sometimes', es: 'A veces' } ] },
  open: { id: 'open', en: 'Is there anything that annoys you, or any suggestion to improve the app? (optional)', es: '¿Hay algo que te moleste o alguna sugerencia para mejorar la app? (opcional)',
    noteEn: 'Please do not write names.', noteEs: 'Por favor no escribas nombres.' }
};
function fbLang_(l) { return String(l) === 'es' ? 'es' : 'en'; }
function fbRound_() { return Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM'); }
function getFeedbackConfig(language) {
  var C = FEEDBACK_CONFIG, L = fbLang_(language);
  return {
    round: fbRound_(), scale: C.scale, maxText: C.maxText, maxPhotos: C.maxPhotos, low: C.low[L], high: C.high[L],
    scores: C.scores.map(function (q) { return { id: q.id, text: q[L] }; }),
    segment: { id: C.segment.id, text: C.segment[L], options: C.segment.options.map(function (o) { return { id: o.id, text: o[L] }; }) },
    open: { id: C.open.id, text: C.open[L], note: L === 'es' ? C.open.noteEs : C.open.noteEn }
  };
}
// payload = { language, scores: { ease: 1-5, trust: 1-5 }, segment, note, photos: [base64 JPEG, up to 3] }. Nothing about the person is sent or saved.
// A photo alone (no scores, no note) is a valid answer. Answers go to the ONE central FEEDBACK tab (Tech Projects workbook); if that cannot be opened they are kept in this app's own FEEDBACK tab so nothing is lost.
function fbPhotoBytes_(list) {
  var C = FEEDBACK_CONFIG, out = [];
  (list || []).slice(0, C.maxPhotos).forEach(function (s) {
    try {
      var str = String(s || '').replace(/^data:image\/[a-z]+;base64,/, '');
      if (!str || str.length > C.maxPhotoChars) return;
      var b = Utilities.base64Decode(str);
      if (b.length > 8 && (b[0] & 255) === 0xFF && (b[1] & 255) === 0xD8) out.push(b);
    } catch (e) {}
  });
  return out;
}
function fbFolder_() {
  var C = FEEDBACK_CONFIG, props = PropertiesService.getScriptProperties(), id = props.getProperty('FB_PHOTO_FOLDER'), f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) {
    var it = DriveApp.getFoldersByName(C.photoFolder);
    f = it.hasNext() ? it.next() : DriveApp.createFolder(C.photoFolder);
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {}
    props.setProperty('FB_PHOTO_FOLDER', f.getId());
  }
  return f;
}
function fbSavePhotos_(bytesList, day) {
  var C = FEEDBACK_CONFIG, links = [];
  if (!bytesList.length) return links;
  var folder = fbFolder_(), id = Utilities.getUuid().slice(0, 8);
  bytesList.forEach(function (b, i) {
    var f = folder.createFile(Utilities.newBlob(b, 'image/jpeg', C.app.replace(/\s+/g, '') + '_' + day + '_' + id + '_' + (i + 1) + '.jpg'));
    links.push(f.getUrl());
  });
  return links;
}
function submitFeedback(payload) {
  var C = FEEDBACK_CONFIG, p = payload || {}, L = fbLang_(p.language);
  var given = C.scores.filter(function (q) { var v = p.scores && p.scores[q.id]; return v !== undefined && v !== null && v !== ''; }).length;
  if (given && given < C.scores.length) throw new Error('Check the answers.');
  var scores = C.scores.map(function (q) {
    if (!given) return '';
    var v = Number(p.scores[q.id]);
    if (!(v >= 1 && v <= C.scale) || v !== Math.floor(v)) throw new Error('Check the answers.');
    return v;
  });
  var seg = String(p.segment || ''), segOk = '';
  C.segment.options.forEach(function (o) { if (o.id === seg) segOk = o.id; });
  var note = String(p.note || '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim().slice(0, C.maxNote); // tap-to-point feedback comes as '[Problem] text' + 'Where: page > section > "thing"'
  var photoBytes = fbPhotoBytes_(p.photos);
  if (!given && !photoBytes.length && !note) throw new Error('Check the answers.');
  var key = 'fb' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, [L, scores.join(), segOk, note, photoBytes.length, photoBytes.length ? photoBytes[0].length : 0].join('|')));
  var cache = CacheService.getScriptCache();
  if (cache.get(key)) return { ok: true, duplicate: true };
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  var round = fbRound_(), day = Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM-dd'), links = [];
  var cellNote = /^[=+\-@]/.test(note) ? "'" + note : note; // a leading apostrophe keeps = + - @ from turning into a formula
  try {
    var sh = null, central = false;
    try { sh = SpreadsheetApp.openById(C.centralId).getSheetByName(C.tab); central = !!sh; } catch (eC) { sh = null; central = false; }
    if (!sh) {
      var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
      sh = ss.getSheetByName(C.tab);
      if (!sh) {
        sh = ss.insertSheet(C.tab);
        sh.getRange(1, 1, 3, 1).setValues([['Anonymous feedback from the popup in the app (about once a month per person). One row per answer. This is the fallback tab: answers normally go to the central FEEDBACK tab in the Tech Projects workbook.'], ['Scores: 1 = ' + C.low.en + ', ' + C.scale + ' = ' + C.high.en + '. No names, devices or exact times are saved. Photos are saved in a Drive folder and linked in the last column.'], ['Rows are added by the app. Do not type above row 4.']]);
        var head = ['Date', 'App', 'Version', 'Language', 'Round'].concat(['Segment'], C.scores.map(function (q) { return q.id; }), ['Note', 'Photos', 'Sent by']);
        sh.getRange(4, 1, 1, head.length).setValues([head]).setFontWeight('bold').setFontColor('#000000').setBackground(null);
        sh.setFrozenRows(4);
      } else if (!String(sh.getRange(4, 10).getValue() || '')) {
        sh.getRange(4, 10).setValue('Photos').setFontWeight('bold').setFontColor('#000000').setBackground(null);
      }
    }
    var last = Math.max(sh.getLastRow(), 4), n = 0, nPh = 0;
    if (last > 4) {
      var rows = sh.getRange(5, 1, last - 4, central ? 18 : 10).getValues();
      rows.forEach(function (r) {
        if (String(r[4]) === round && (!central || String(r[1]) === C.app)) { n++; if (String(central ? r[17] : r[9])) nPh++; }
      });
    }
    if (n >= C.maxPerRound) throw new Error('Feedback is full for this month.');
    if (nPh >= C.maxPhotosPerRound) photoBytes = [];
    if (!given && !photoBytes.length && !note) throw new Error('Check the answers.');
    links = fbSavePhotos_(photoBytes, day);
    var row = central
      ? [day, C.app, C.version, L, round, segOk, C.scores[0].id, scores[0], '', C.scores[1].id, scores[1], '', cellNote, '', 'New', '', '', links.join('\n'), API_USER_]
      : [day, C.app, C.version, L, round, segOk].concat(scores, [cellNote, links.join('\n'), API_USER_]);
    sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();
    cache.put(key, '1', 60);
  } finally { lock.releaseLock(); }
  try {
    var low = given && scores.some(function (v) { return v <= 2; }), avg = given ? scores.reduce(function (a, b) { return a + b; }, 0) / scores.length : 0;
    var lines = ['Sent by: ' + (API_USER_ || 'unknown'), C.app + ' ' + C.version + ' - feedback', 'Date (Pacific): ' + day, 'Language: ' + L, 'Round: ' + round, 'Use: ' + (segOk || '(skipped)'), ''];
    C.scores.forEach(function (q, i) { lines.push(q.en + ' ' + (scores[i] === '' ? '(skipped)' : scores[i] + '/' + C.scale)); });
    lines.push('', 'Note: ' + (note || '(none)'));
    if (links.length) { lines.push('', 'Photos:'); links.forEach(function (u) { lines.push(u); }); }
    MailApp.sendEmail(C.mailTo, '[' + C.app + '] Feedback: ' + (given ? (Math.round(avg * 10) / 10) + '/' + C.scale : (note.match(/^\[\w+\] [^\n]{1,60}/) || ['no score'])[0]) + (low ? ' - LOW SCORE' : '') + (links.length ? ' + ' + links.length + ' photo' + (links.length > 1 ? 's' : '') : ''), lines.join('\n'));
  } catch (e) { Logger.log('Feedback mail failed: ' + e); }
  return { ok: true };
}

// ---------- Tasks tab (v114): replaces the AppSheet app "CG Tasks" ----------
// Data stays in the sheet CG Task Request: tab Work Requests (A:M), tab repeating tasks (A:S), lists in DD Table (A what, C people, E places).
// Facility requests are added to the sheet Facilities App, tab Facilities Tasks (A:S). Photos go to the same Drive folders AppSheet uses.
// Dates and times are written as Pacific time, like the phones did in AppSheet. Every change checks that the row is still the one the person saw.
var TK_SHEET_ID = '1XNyABcfJA8d2EiQnc-IpS6u5WJFqN075WrjPMg8AyEs', TK_FAC_ID = '1dSXhFF1_AoGKfDFKLd4Ekb7ane2uWfAaRYUja_mjMRk', TK_TZ = 'America/Los_Angeles';
var TK_FOLDERS = { 'Work Requests_Images': '1v9JpTJzOrYtPj5ajJ9HrMDij6fuZWRuP', 'repeating tasks_Images': '1Or4tA1sEdXGW4PKfxciubMNTAHZr2G1F', 'Facilities Tasks_Images': '1Ms5lzJ-GflASAjJ7jAFZNZVIuNygh8Aq' };
var TK_CHANGED = 'This task was changed in the meantime. The list was loaded again, please try once more.';

function tkTab_(id, name) {
  var sh = SpreadsheetApp.openById(id).getSheetByName(name);
  if (!sh) throw new Error("The tab '" + name + "' is missing.");
  return sh;
}
function tkSafe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
// '12/30/2026' or '12/30/2026 7:05:00' (as the sheet shows it) -> '2026-12-30'
function tkIso_(s) {
  var m = String(s || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) : '';
}
// '2026-12-30' (and 'HH:mm:ss') -> Date that the sheet shows as exactly this day and time
function tkCell_(sh, iso, time) { return Utilities.parseDate(iso + ' ' + (time || '00:00:00'), sh.getParent().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }
function tkNow_(sh) { var p = Utilities.formatDate(new Date(), TK_TZ, 'yyyy-MM-dd HH:mm:ss').split(' '); return tkCell_(sh, p[0], p[1]); }
function tkToday_() { return Utilities.formatDate(new Date(), TK_TZ, 'yyyy-MM-dd'); }
function tkSig_(r) { return [r[10], r[2], r[3]].join('|'); } // created + person + description of a Work Requests row
function tkRepSig_(r) { return [r[0], r[10], r[5]].join('|'); } // description + person + start date of a repeating task

// Like tkLocked_, but a form that was already saved (same id, the phone did not get the answer) is not saved a second time
function tkOnce_(id, fn) {
  var key = /^[a-z0-9]{8,40}$/.test(String(id || '')) ? 'tkid_' + id : '', cache = CacheService.getScriptCache();
  tkLocked_(function () {
    if (key && cache.get(key)) return;
    fn();
    SpreadsheetApp.flush();
    if (key) cache.put(key, '1', 21600);
  });
}

// Runs fn with the script lock, so two people cannot write at the same time
function tkLocked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}

// A script cannot write into a row that a filter hides (the value is lost without an error, or the copy fails).
// So a filter that somebody left on is taken off for a moment and always put back.
function tkUnfiltered_(sh, row, fn) {
  var f = sh.getFilter(), keep = [];
  if (f && sh.isRowHiddenByFilter(row)) {
    var first = f.getRange().getColumn(), n = f.getRange().getNumColumns();
    for (var c = first; c < first + n; c++) { var cr = f.getColumnFilterCriteria(c); if (cr) keep.push([c, cr.copy().build()]); }
  }
  try {
    keep.forEach(function (k) { f.removeColumnFilterCriteria(k[0]); });
    if (keep.length) SpreadsheetApp.flush();
    return fn();
  } finally {
    if (keep.length) { SpreadsheetApp.flush(); keep.forEach(function (k) { f.setColumnFilterCriteria(k[0], k[1]); }); }
  }
}

// Writes cells of one row
function tkWrite_(sh, row, col, values) {
  tkUnfiltered_(sh, row, function () { sh.getRange(row, col, 1, values.length).setValues([values]); });
}

// ---- Several pictures and videos per task (v131) ----
// The first picture stays in the picture cell of Work Requests, so AppSheet keeps showing it (for a video that is a still picture of it).
// All other files are in the tab 'Task Files', one row per file. Column A = when the task was created + its picture cell, that is the link to the task.
// Order 0 = this video belongs to the still picture in the picture cell. The files are in the Drive folder Work Requests_Images. Videos can be opened by anyone who has the link, pictures cannot.
var TK_FILES = { tab: 'Task Files', max: 6, folder: 'Work Requests_Images', maxVideo: 250 * 1024 * 1024 };
// Repeating tasks have the key 'R|' + their picture cell. The daily script copies that cell into every new task, so the new task finds the same files (nothing is copied).
// Type 'None' = this one task has no extra files, although its repeating task has some.
function tkFileKey_(r) { return r[10] + '|' + r[4]; }
function tkFilesOf_(m, r) { return m[tkFileKey_(r)] || (r[4] ? m['R|' + r[4]] : null) || []; }
function tkFilesTab_(ss, make) {
  var sh = ss.getSheetByName(TK_FILES.tab);
  if (sh || !make) return sh;
  sh = ss.insertSheet(TK_FILES.tab, ss.getNumSheets());
  sh.getRange(1, 1, 3, 1).setValues([['Extra pictures and videos of the tasks, one row per file. Written by the CTG App, please do not edit by hand.'], ['The first picture of a task is not here, it is in the picture column of the task itself.'], ['Task key = created time + picture of the task (R = repeating task, F = facility task). Order 0 = the picture in the picture column is the preview of this video.']]);
  sh.getRange(1, 1).setFontWeight('bold');
  sh.getRange(4, 1, 1, 8).setValues([['Task key', 'Task', 'Type', 'Drive file id', 'Link', 'Order', 'Added by', 'Added at (Pacific)']]).setFontWeight('bold');
  sh.setFrozenRows(4);
  return sh;
}
// { task key: [{ id, t: 'p' picture or 'v' video, o: order }] }
function tkFilesMap_(ss) {
  var sh = tkFilesTab_(ss, false), last = sh ? sh.getLastRow() : 0, m = {};
  if (last > 4) sh.getRange(5, 1, last - 4, 6).getDisplayValues().forEach(function (r) { if (r[0] && r[2] === 'None') m[r[0]] = m[r[0]] || []; else if (r[0] && r[3]) (m[r[0]] = m[r[0]] || []).push({ id: r[3], t: r[2] === 'Video' ? 'v' : 'p', o: Number(r[5]) || 0 }); });
  Object.keys(m).forEach(function (k) { m[k].sort(function (a, b) { return a.o - b.o; }); });
  return m;
}
// A file that this app put into the folder of the tasks; anything else in Drive is refused
function tkFile_(id) {
  if (!/^[\w-]{15,80}$/.test(String(id || ''))) throw new Error('File not found.');
  var f = DriveApp.getFileById(String(id)), p = f.getParents(), ok = false;
  while (p.hasNext()) if (p.next().getId() === TK_FOLDERS[TK_FILES.folder]) ok = true;
  if (!ok || f.getName().indexOf('ctgapp ') !== 0 || f.isTrashed()) throw new Error('File not found.');
  return f;
}
// Saves one picture before the task itself is saved, returns its id
function addTaskPhoto(b64) {
  var path = tkSavePhoto_(b64, TK_FILES.folder);
  if (!path) throw new Error('The photo could not be read.');
  return { id: DriveApp.getFolderById(TK_FOLDERS[TK_FILES.folder]).getFilesByName(path.slice(path.indexOf('/') + 1)).next().getId() };
}
// Gives the page an address to send one video straight to Drive (v = { mime, size, origin })
function startTaskVideo(v) {
  v = v || {};
  var ext = { 'video/mp4': 'mp4', 'video/quicktime': 'mov', 'video/webm': 'webm', 'video/3gpp': '3gp', 'video/x-m4v': 'm4v' }[String(v.mime)], size = Number(v.size) || 0, origin = String(v.origin || '');
  if (!ext) throw new Error('This kind of video does not work.');
  if (size < 1 || size > TK_FILES.maxVideo) throw new Error('The video is too big.');
  if (!/^https:\/\/(cascadetropicals\.github\.io|[a-z0-9-]+\.googleusercontent\.com)$/.test(origin)) throw new Error('Unknown page.');
  var name = 'ctgapp ' + Utilities.formatDate(new Date(), TK_TZ, 'yyyyMMdd HHmmss') + ' ' + Utilities.getUuid().slice(0, 6) + '.' + ext;
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', { method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), Origin: origin, 'X-Upload-Content-Type': String(v.mime), 'X-Upload-Content-Length': String(size) },
    payload: JSON.stringify({ name: name, mimeType: String(v.mime), parents: [TK_FOLDERS[TK_FILES.folder]] }) });
  var h = res.getHeaders(), url = h.Location || h.location;
  if (res.getResponseCode() !== 200 || !url) throw new Error('The video could not be sent.');
  return { url: url };
}
// Files that were sent but not used (window closed, X on the file): into the trash. Files of a saved task are never touched.
function dropTaskFiles(ids) {
  var ss = SpreadsheetApp.openById(TK_SHEET_ID), m = tkFilesMap_(ss), used = {}, sh = ss.getSheetByName('Work Requests'), last = sh.getLastRow(), n = 0;
  Object.keys(m).forEach(function (k) { m[k].forEach(function (f) { used[f.id] = true; }); });
  var pics = last >= 2 ? sh.getRange(2, 5, last - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
  var rs = ss.getSheetByName('repeating tasks'), rl = rs ? rs.getLastRow() : 0;
  if (rl >= 4) pics = pics.concat(rs.getRange(4, 12, rl - 3, 1).getDisplayValues().map(function (r) { return r[0]; }));
  var fs = SpreadsheetApp.openById(TK_FAC_ID), fm = tkFilesMap_(fs);
  Object.keys(fm).forEach(function (k) { fm[k].forEach(function (f) { used[f.id] = true; }); });
  [['Facilities Tasks', 3, 13], ['repeating tasks', 4, 21]].forEach(function (p) {
    var x = fs.getSheetByName(p[0]), l = x ? x.getLastRow() : 0;
    if (l >= p[1]) pics = pics.concat(x.getRange(p[1], p[2], l - p[1] + 1, 1).getDisplayValues().map(function (r) { return r[0]; }));
  });
  (ids || []).slice(0, 12).forEach(function (id) {
    try {
      var f = tkFile_(id);
      if (used[id] || pics.indexOf(TK_FILES.folder + '/' + f.getName()) >= 0 || Date.now() - f.getDateCreated().getTime() > 86400000) return;
      f.setTrashed(true); n++;
    } catch (e) {}
  });
  return { ok: true, n: n };
}
// The still picture of a video, made by Drive ('' while Drive is still working on it)
function tkStill_(id) {
  var res = UrlFetchApp.fetch('https://drive.google.com/thumbnail?id=' + id + '&sz=w1000', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true }), b = res.getBlob();
  if (res.getResponseCode() !== 200 || !/^image\//.test(b.getContentType() || '')) return '';
  try { b = b.getAs('image/jpeg'); } catch (e) { return ''; }
  return tkSavePhoto_(Utilities.base64Encode(b.getBytes()), TK_FILES.folder);
}
// files = the whole list of the form in its order: [{ pic: true }] = the picture that is in the cell, [{ id }] = a file in Drive. poster = still picture if the first file is a new video.
// Checks everything first, returns { pic: new value of the picture cell, rows: [[type, id, link, order]] }
function tkPlanFiles_(files, poster, pic, old) {
  files = (files || []).slice(0, TK_FILES.max);
  var out = { pic: '', rows: [] }, seen = {};
  files.forEach(function (x, i) {
    if (x.pic) { if (i === 0) out.pic = pic; return; }
    if (seen[x.id]) return;
    seen[x.id] = true;
    var f = tkFile_(x.id), video = /^video\//.test(f.getMimeType()), was = old.filter(function (o) { return o.id === x.id; })[0];
    if (!video && !/^image\//.test(f.getMimeType())) throw new Error('File not found.');
    if (i === 0) {
      if (!video) { out.pic = TK_FILES.folder + '/' + f.getName(); return; }
      out.pic = was && was.o === 0 && pic ? pic : tkSavePhoto_(poster, TK_FILES.folder) || tkStill_(x.id);
    }
    if (video && !was) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    out.rows.push([video ? 'Video' : 'Picture', x.id, 'https://drive.google.com/file/d/' + x.id + '/view', i]);
  });
  return out;
}
// Writes the rows of one task in 'Task Files' (oldKey = its rows until now)
function tkWriteFiles_(ss, oldKey, key, what, by, rows) {
  var sh = tkFilesTab_(ss, rows.length > 0), last = sh ? sh.getLastRow() : 0;
  if (!sh) return;
  if (oldKey && last > 4) { var a = sh.getRange(5, 1, last - 4, 1).getDisplayValues(); for (var i = a.length - 1; i >= 0; i--) if (a[i][0] === oldKey) sh.deleteRow(i + 5); }
  if (!rows.length) return;
  var at = Math.max(sh.getLastRow(), 4) + 1, now = Utilities.formatDate(new Date(), TK_TZ, 'yyyy-MM-dd HH:mm');
  if (at + rows.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), rows.length);
  sh.getRange(at, 1, rows.length, 8).setValues(rows.map(function (r) { return [key, tkSafe_(what)].concat(r, [tkSafe_(by), now]); }));
}

// All open tasks, the tasks finished in the last 14 days, the repeating tasks and the lists for the form
function getTaskList() {
  var sh = tkTab_(TK_SHEET_ID, 'Work Requests'), ss = sh.getParent(), last = sh.getLastRow(), today = tkToday_();
  var from = Utilities.formatDate(new Date(Date.now() - 14 * 86400000), TK_TZ, 'yyyy-MM-dd');
  var open = [], done = [], usedTo = {}, usedLoc = {}, usedWhat = {}, files = tkFilesMap_(ss);
  var rows = last >= 2 ? sh.getRange(2, 1, last - 1, 13).getDisplayValues() : [];
  rows.forEach(function (r, i) {
    if (!String(r[3]).trim() && !String(r[4]).trim()) return;
    var isDone = String(r[11]).toUpperCase() === 'TRUE', doneDay = isDone ? tkIso_(r[12]) : '';
    if (i > rows.length - 400) { usedTo[r[2]] = (usedTo[r[2]] || 0) + 1; usedLoc[r[5]] = (usedLoc[r[5]] || 0) + 1; usedWhat[r[3]] = (usedWhat[r[3]] || 0) + 1; }
    if (isDone && doneDay < from) return;
    (isDone ? done : open).push({ row: i + 2, sig: tkSig_(r), by: r[1], to: r[2], what: r[3], pic: r[4], loc: r[5], pri: r[6], due: tkIso_(r[7]), time: String(r[8]).replace(/^(\d{1,2}:\d{2}).*$/, '$1'), min: r[9], doneDay: doneDay, doneAt: r[12], files: tkFilesOf_(files, r) });
  });
  done.sort(function (a, b) { return a.doneDay < b.doneDay ? 1 : a.doneDay > b.doneDay ? -1 : b.row - a.row; });
  var dd = tkTab_(TK_SHEET_ID, 'DD Table').getDataRange().getDisplayValues().slice(1);
  function list(col, used) { // unique values of one column, the most used first
    var seen = {}, out = [];
    dd.forEach(function (r) { var v = String(r[col] || '').trim(); if (v && !seen[v]) { seen[v] = true; out.push(v); } });
    return out.sort(function (a, b) { return (used[b] || 0) - (used[a] || 0) || (a < b ? -1 : 1); });
  }
  var whats = list(0, usedWhat);
  ['Podar', 'Poner ganchos', 'Condensar', 'Barrer', 'Colgar', 'Mover', 'Poner palitos', 'Regresar', 'Tirar muertas'].forEach(function (w) { if (whats.indexOf(w) < 0) whats.push(w); });
  var reps = [], rsh = ss.getSheetByName('repeating tasks');
  if (rsh) rsh.getDataRange().getDisplayValues().forEach(function (r, i) {
    if (i < 3 || !String(r[0]).trim()) return;
    var act = String(r[8]).toUpperCase() === 'TRUE', o = { row: i + 1, sig: tkRepSig_(r), what: r[0], freq: r[1], int: Number(r[2]) || 1, days: String(r[3]).split(',').map(function (s) { return s.trim().toUpperCase(); }).filter(String), dom: r[4], start: tkIso_(r[5]), active: act, by: r[9], to: r[10], pic: r[11], files: r[11] ? files['R|' + r[11]] || [] : [], loc: r[12], pri: r[13], min: r[16] };
    o.next = act ? tkNext_(o, today) : '';
    reps.push(o);
  });
  return { today: today, open: open, done: done, reps: reps, people: list(2, usedTo), places: list(4, usedLoc), whats: whats };
}

// Every finished task, the newest first (button "Show all" in the list Done). Same fields as in getTaskList.
function getDoneTasks() {
  var sh = tkTab_(TK_SHEET_ID, 'Work Requests'), last = sh.getLastRow(), out = [], files = tkFilesMap_(sh.getParent());
  (last >= 2 ? sh.getRange(2, 1, last - 1, 13).getDisplayValues() : []).forEach(function (r, i) {
    if (String(r[11]).toUpperCase() !== 'TRUE' || (!String(r[3]).trim() && !String(r[4]).trim())) return;
    out.push({ row: i + 2, sig: tkSig_(r), by: r[1], to: r[2], what: r[3], pic: r[4], loc: r[5], pri: r[6], due: tkIso_(r[7]), time: String(r[8]).replace(/^(\d{1,2}:\d{2}).*$/, '$1'), min: r[9], doneDay: tkIso_(r[12]), doneAt: r[12], files: tkFilesOf_(files, r) });
  });
  return out.sort(function (a, b) { return a.doneDay < b.doneDay ? 1 : a.doneDay > b.doneDay ? -1 : b.row - a.row; });
}

// Next day (after today) on which a repeating task is due, same rule as the script of the sheet; '' if it has no frequency
function tkNext_(o, today) {
  if (!o.freq || !o.start) return '';
  function d(iso) { var p = iso.split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]) / 86400000; }
  var s = d(o.start), t = Math.max(s, d(today) + 1), map = { SU: 0, MO: 1, TU: 2, WE: 3, TH: 4, FR: 5, SA: 6 };
  var sd = new Date(s * 86400000), days = o.days.map(function (x) { return map[x]; }).filter(function (x) { return x !== undefined; });
  if (!days.length) days = [sd.getUTCDay()];
  for (var i = 0; i < 800; i++, t++) {
    var x = new Date(t * 86400000), ok = t === s && !o.strict;
    if (!ok && o.freq === 'Daily') ok = (t - s) % o.int === 0;
    if (!ok && o.freq === 'Weekly') ok = days.indexOf(x.getUTCDay()) >= 0 && (((t - x.getUTCDay()) - (s - sd.getUTCDay())) / 7) % o.int === 0;
    if (!ok && o.freq === 'Monthly') {
      var end = new Date(Date.UTC(x.getUTCFullYear(), x.getUTCMonth() + 1, 0)).getUTCDate(), rule = String(o.dom || '').trim().toUpperCase();
      var months = (x.getUTCFullYear() - sd.getUTCFullYear()) * 12 + x.getUTCMonth() - sd.getUTCMonth();
      ok = months % o.int === 0 && x.getUTCDate() === (rule === 'EOM' ? end : Math.min(parseInt(rule, 10) || sd.getUTCDate(), end));
    }
    if (ok) return x.toISOString().slice(0, 10);
  }
  return '';
}

// Marks a task done (on = true) or open again
function setTaskDone(row, sig, on) {
  row = Number(row) || 0;
  return tkLocked_(function () {
    var sh = tkTab_(TK_SHEET_ID, 'Work Requests');
    if (row < 2 || row > sh.getLastRow() || tkSig_(sh.getRange(row, 1, 1, 13).getDisplayValues()[0]) !== String(sig)) throw new Error(TK_CHANGED);
    tkWrite_(sh, row, 12, on === true ? [true, tkNow_(sh)] : [false, '']);
    return { ok: true };
  });
}

// Checks one text field
function tkText_(v, max, must, name) {
  v = String(v == null ? '' : v).replace(/[\u0000-\u0009\u000b-\u001f]/g, ' ').trim();
  if (must && !v) throw new Error('Missing: ' + name);
  if (v.length > max) throw new Error('Text is too long: ' + name);
  return v;
}
function tkDate_(v, name) { v = String(v || ''); if (!/^20\d\d-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(v)) throw new Error('Missing: ' + name); return v; }
function tkMin_(v) { if (v === '' || v == null) return ''; v = Number(v); if (!(v >= 0 && v <= 1440)) throw new Error('Check the minutes.'); return Math.round(v); }
function tkPri_(v) { v = Number(v) || 1; if (v < 1 || v > 3) throw new Error('Check the priority.'); return Math.round(v); }

// Saves a photo (base64 JPEG from the app) in the folder AppSheet uses; returns the path the sheet keeps ('Folder/name.jpg')
function tkSavePhoto_(b64, folder) {
  var s = String(b64 || '').replace(/^data:image\/[a-z]+;base64,/, '');
  if (!s) return '';
  if (s.length > 1400000) throw new Error('The photo is too big.');
  var b = Utilities.base64Decode(s);
  if (!(b.length > 8 && (b[0] & 255) === 0xFF && (b[1] & 255) === 0xD8)) throw new Error('The photo could not be read.');
  var name = 'ctgapp ' + Utilities.formatDate(new Date(), TK_TZ, 'yyyyMMdd HHmmss') + ' ' + Utilities.getUuid().slice(0, 6) + '.jpg';
  DriveApp.getFolderById(TK_FOLDERS[folder]).createFile(Utilities.newBlob(b, 'image/jpeg', name));
  return folder + '/' + name;
}

// Adds a row under the last one and copies format and checkbox from the row above
function tkAppend_(sh, values) {
  var last = sh.getLastRow(), n = values.length;
  if (last + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  tkUnfiltered_(sh, last, function () {
    var from = sh.getRange(last, 1, 1, n), to = sh.getRange(last + 1, 1, 1, n);
    if (last >= 2) { from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false); }
    to.setValues([values]);
  });
  return last + 1;
}

// New task (it.row = 0) or change of a task (it.row + it.sig). it = { row, sig, by, to, what, loc, pri, due, time, min, files, poster }; no files = the files stay as they are (photo = one picture, pages opened before v131)
function saveTask(it) {
  it = it || {};
  var to = tkText_(it.to, 40, true, 'person'), what = tkText_(it.what, 500, true, 'task'), loc = tkText_(it.loc, 300, false, 'place'), by = tkText_(it.by, 40, true, 'name');
  var due = tkDate_(it.due, 'date'), pri = tkPri_(it.pri), min = tkMin_(it.min), tm = String(it.time || '');
  if (tm && !/^([01]?\d|2[0-3]):[0-5]\d$/.test(tm)) throw new Error('Check the time.');
  var row = Number(it.row) || 0;
  tkOnce_(it.id, function () {
    var sh = tkTab_(TK_SHEET_ID, 'Work Requests'), time = tm ? (tm.length === 4 ? '0' + tm : tm) + ':00' : '';
    var tail = [pri, tkCell_(sh, due), time, min];
    if (!row) {
      var nw = it.files ? tkPlanFiles_(it.files, it.poster, '', []) : { pic: tkSavePhoto_(it.photo, TK_FILES.folder), rows: [] };
      var at = tkAppend_(sh, ['', tkSafe_(by), tkSafe_(to), tkSafe_(what), nw.pic, tkSafe_(loc)].concat(tail, [tkNow_(sh), false, '']));
      if (nw.rows.length) { SpreadsheetApp.flush(); tkWriteFiles_(sh.getParent(), '', tkFileKey_(sh.getRange(at, 1, 1, 13).getDisplayValues()[0]), what, by, nw.rows); }
      return;
    }
    var cur = row <= sh.getLastRow() ? sh.getRange(row, 1, 1, 13).getDisplayValues()[0] : [];
    if (tkSig_(cur) !== String(it.sig)) throw new Error(TK_CHANGED);
    var key = tkFileKey_(cur), fm = tkFilesMap_(sh.getParent()), old = tkFilesOf_(fm, cur), ch = it.files ? tkPlanFiles_(it.files, it.poster, cur[4], old) : { pic: tkSavePhoto_(it.photo, TK_FILES.folder) || cur[4], rows: old.map(function (o) { return [o.t === 'v' ? 'Video' : 'Picture', o.id, 'https://drive.google.com/file/d/' + o.id + '/view', o.o]; }) };
    tkWrite_(sh, row, 3, [tkSafe_(to), tkSafe_(what), ch.pic, tkSafe_(loc)].concat(tail));
    if (!ch.rows.length && ch.pic && fm['R|' + ch.pic]) ch.rows = [['None', '', '', 0]];
    if (it.files || ch.pic !== cur[4]) tkWriteFiles_(sh.getParent(), key, cur[10] + '|' + ch.pic, what, by, ch.rows);
  });
  return getTaskList();
}

function tkTomorrow_() { return new Date(Date.parse(tkToday_() + 'T00:00:00Z') + 86400000).toISOString().slice(0, 10); }
// Is one of these tasks ([description, person]) already in Work Requests for this day?
function tkThere_(iso, list) {
  var sh = tkTab_(TK_SHEET_ID, 'Work Requests'), last = sh.getLastRow();
  function key(what, who) { return String(what || '').trim().toLowerCase() + '|' + String(who || '').trim().toLowerCase(); }
  var keys = list.map(function (x) { return key(x[0], x[1]); });
  return last >= 2 && sh.getRange(2, 1, last - 1, 13).getDisplayValues().some(function (r) { return tkIso_(r[7]) === iso && keys.indexOf(key(r[3], r[2])) >= 0; });
}

// New repeating task (it.row = 0) or change of one. The daily script of the sheet adds it to the tasks the day before it is due.
function saveRepeatTask(it) {
  it = it || {};
  var to = tkText_(it.to, 40, true, 'person'), what = tkText_(it.what, 500, true, 'task'), loc = tkText_(it.loc, 300, false, 'place'), by = tkText_(it.by, 40, true, 'name');
  var start = tkDate_(it.start, 'date'), pri = tkPri_(it.pri), min = tkMin_(it.min), freq = String(it.freq), int = Math.round(Number(it.int) || 1);
  if (['Daily', 'Weekly', 'Monthly'].indexOf(freq) < 0) throw new Error('Missing: how often');
  if (int < 1 || int > 12) throw new Error('Check how often.');
  var days = freq === 'Weekly' ? (it.days || []).filter(function (d) { return /^(MO|TU|WE|TH|FR|SA|SU)$/.test(d); }) : [];
  if (freq === 'Weekly' && !days.length) throw new Error('Missing: day of the week');
  var dom = freq === 'Monthly' ? String(it.dom || '') : '';
  if (freq === 'Monthly' && !/^([1-9]|[12]\d|3[01]|EOM)$/.test(dom)) throw new Error('Missing: day of the month');
  var row = Number(it.row) || 0;
  tkOnce_(it.id, function () {
    var sh = tkTab_(TK_SHEET_ID, 'repeating tasks'), cur = [], active = it.active === true;
    if (row) {
      cur = row <= sh.getLastRow() && row > 3 ? sh.getRange(row, 1, 1, 19).getDisplayValues()[0] : [];
      if (tkRepSig_(cur) !== String(it.sig)) throw new Error(TK_CHANGED);
    }
    // a start date in the future moves to the first day that fits the rule (every Thursday, starting tomorrow = next Thursday)
    if (start >= tkToday_()) start = tkNext_({ freq: freq, int: int, days: days, dom: dom, start: start, strict: true }, tkToday_()) || start;
    var next = active ? tkNext_({ freq: freq, int: int, days: days, dom: dom, start: start }, tkToday_()) : '', nx = next ? tkCell_(sh, next) : '';
    var ss = sh.getParent(), pic0 = cur[11] || '', fk = null, pic;
    if (it.files) { // like in saveTask: the first picture stays in the picture cell, the others go to Task Files
      fk = tkPlanFiles_(it.files, it.poster, pic0, pic0 ? tkFilesMap_(ss)['R|' + pic0] || [] : []);
      if (fk.rows.length && !fk.pic) throw new Error('The video has no preview picture yet. Please try again in a few minutes, or put a photo first.');
      pic = fk.pic;
    } else pic = tkSavePhoto_(it.photo, 'repeating tasks_Images') || pic0;
    var a = [tkSafe_(what), freq, int, days.join(' , '), dom === '' ? '' : (dom === 'EOM' ? dom : Number(dom)), tkCell_(sh, start), nx];
    var b = [active, row ? cur[9] : tkSafe_(by), tkSafe_(to), pic, tkSafe_(loc), pri, nx];
    var c = [min, tkNow_(sh), API_USER_ || tkSafe_(by)];
    // Due tomorrow: the daily script may already have run today, so the task is added here (the script does not add it again)
    var add = next === tkTomorrow_() && !tkThere_(next, [[what, to], [cur[0], cur[10]]]);
    if (!row) tkAppend_(sh, a.concat([add ? nx : ''], b, [''], c));
    else { tkWrite_(sh, row, 1, a); if (add) tkWrite_(sh, row, 8, [nx]); tkWrite_(sh, row, 9, b); tkWrite_(sh, row, 17, c); } // Specific Time (P) stays
    // With another first picture the old rows stay: tasks that were already made still use them
    if (fk && pic) tkWriteFiles_(ss, 'R|' + pic, 'R|' + pic, what, by, fk.rows);
    if (add) { var w = tkTab_(TK_SHEET_ID, 'Work Requests'); tkAppend_(w, ['', b[1], b[2], a[0], pic, b[4], pri, tkCell_(w, next), cur[15] || '', min, tkNow_(w), false, '']); }
  });
  return getTaskList();
}

// ---- Facility tasks (v134) ----
// Sheet 'Facilities App', the same one the AppSheet app Facility Tasks uses. The CTG App shows and changes only the rows of CTG (column K; repeating tasks: column S).
// Files work like in the normal tasks: the first picture is in the photo column, the others are in the tab 'Task Files' of this sheet.
var FC_CO = 'CTG';
function fcTab_() {
  var sh = tkTab_(TK_FAC_ID, 'Facilities Tasks'), h = sh.getRange(2, 1, 1, 16).getDisplayValues()[0];
  if (!/location/i.test(h[1]) || !/to be completed/i.test(h[5]) || !/finished/i.test(h[8]) || !/CT or GP/i.test(h[10]) || !/requested/i.test(h[15])) throw new Error('The columns of the Facilities sheet have changed. Nothing was saved.');
  return sh;
}
function fcRepTab_() {
  var sh = tkTab_(TK_FAC_ID, 'repeating tasks'), h = sh.getRange(3, 1, 1, 25).getDisplayValues()[0];
  if (!/Project/i.test(h[0]) || !/Next_Add/i.test(h[6]) || !/Active/i.test(h[8]) || !/entered by/i.test(h[12]) || !/CT or GP/i.test(h[18]) || !/foto/i.test(h[20])) throw new Error('The columns of the Facilities sheet have changed. Nothing was saved.');
  return sh;
}
function fcOurs_(v) { return String(v || '').trim().toUpperCase() === FC_CO; }
function fcSig_(r) { return [r[0], r[2], r[15]].join('|'); }      // name + what to do + requested date
function fcRepSig_(r) { return [r[0], r[10], r[5], r[1]].join('|'); } // name + what to do + start date + frequency
function fcFileKey_(r) { return 'F|' + r[15] + '|' + r[12]; }
function fcFilesOf_(m, r) { return !r[12] ? [] : m[fcFileKey_(r)] || m['R|' + r[12]] || []; }
function fcWeek_(iso) { // same number as WEEKNUM in AppSheet
  var p = iso.split('-').map(Number), jan = new Date(Date.UTC(p[0], 0, 1)), doy = Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - jan.getTime()) / 86400000) + 1;
  return Math.floor((doy + jan.getUTCDay() - 1) / 7) + 1;
}
function fcAdd_(iso, n) { return new Date(Date.parse(iso + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10); }

// Open and finished facility tasks of CTG and the repeating ones
function getFacilityList() {
  var sh = fcTab_(), ss = sh.getParent(), last = sh.getLastRow(), today = tkToday_(), files = tkFilesMap_(ss), open = [], done = [], reps = [], kinds = {};
  (last >= 3 ? sh.getRange(3, 1, last - 2, 19).getDisplayValues() : []).forEach(function (r, i) {
    if (!fcOurs_(r[10]) || (!String(r[0]).trim() && !String(r[2]).trim())) return;
    var isDone = String(r[8]).toUpperCase() === 'TRUE';
    if (String(r[11]).trim().length > 2) kinds[String(r[11]).trim()] = (kinds[String(r[11]).trim()] || 0) + 1;
    (isDone ? done : open).push({ row: i + 3, sig: fcSig_(r), what: r[0], loc: r[1], desc: r[2], pri: r[3], by: r[4], due: tkIso_(r[5]), prog: r[7], help: r[9], kind: r[11], pic: r[12], mat: r[13], doneDay: isDone ? tkIso_(r[17]) || tkIso_(r[16]) : '', doneBy: r[18], files: fcFilesOf_(files, r) });
  });
  done.sort(function (a, b) { return a.doneDay < b.doneDay ? 1 : a.doneDay > b.doneDay ? -1 : b.row - a.row; });
  var rs = fcRepTab_(), rl = rs.getLastRow();
  (rl >= 4 ? rs.getRange(4, 1, rl - 3, 25).getDisplayValues() : []).forEach(function (r, i) {
    if (!String(r[0]).trim() || !fcOurs_(r[18])) return;
    var act = String(r[8]).toUpperCase() === 'TRUE';
    reps.push({ row: i + 4, sig: fcRepSig_(r), what: r[0], freq: r[1], int: Number(r[2]) || 1, days: String(r[3]).split(',').map(function (s) { return s.trim().toUpperCase(); }).filter(String), dom: r[4], start: tkIso_(r[5]), next: act ? tkIso_(r[6]) : '', active: act, loc: r[9], desc: r[10], pri: r[11], by: r[12], kind: r[19], pic: r[20], mat: r[21], files: r[20] ? files['R|' + r[20]] || [] : [] });
  });
  return { today: today, open: open, done: done, reps: reps, kinds: Object.keys(kinds).sort(function (a, b) { return kinds[b] - kinds[a]; }).slice(0, 12) };
}

// Marks a facility task done (on = true) or open again, with the time and the name
function setFacilityDone(row, sig, on, by) {
  row = Number(row) || 0;
  return tkLocked_(function () {
    var sh = fcTab_(), cur = row >= 3 && row <= sh.getLastRow() ? sh.getRange(row, 1, 1, 19).getDisplayValues()[0] : [];
    if (!fcOurs_(cur[10]) || fcSig_(cur) !== String(sig)) throw new Error(TK_CHANGED);
    fcWrite_(sh, row, [[17, on === true ? [tkNow_(sh), tkNow_(sh), tkSafe_(tkText_(by, 40, false, 'name'))] : [tkNow_(sh), '', '']], [9, [on === true]]]);
    return { ok: true };
  });
}

// New facility request (it.row = 0) or change of one. it = { row, sig, by, name, what, loc, pri, due, kind, mat, prog, help, files, poster }; photo = one picture, pages opened before v134
function saveFacilityTask(it) {
  it = it || {};
  var row = Number(it.row) || 0;
  var name = tkText_(it.name, 120, true, 'job'), what = tkText_(it.what, 500, !row, 'what to do'), loc = tkText_(it.loc, 120, !row, 'place'), by = tkText_(it.by, 40, true, 'name');
  var due = tkDate_(it.due, 'date'), pri = it.pri === '' && row ? null : tkPri_(it.pri), kind = tkText_(it.kind, 60, false, 'type') || 'Maintenance', mat = tkText_(it.mat, 300, false, 'materials');
  var prog = tkText_(it.prog, 300, false, 'progress'), help = tkText_(it.help, 120, false, 'help');
  tkOnce_(it.id, function () {
    var sh = fcTab_(), ss = sh.getParent();
    if (!row) {
      var nw = it.files ? tkPlanFiles_(it.files, it.poster, '', []) : { pic: tkSavePhoto_(it.photo, 'Facilities Tasks_Images'), rows: [] };
      if (nw.rows.length && !nw.pic) throw new Error(FC_NOPIC);
      var at = tkAppend_(sh, [tkSafe_(name), tkSafe_(loc), tkSafe_(what), pri, tkSafe_(by), tkCell_(sh, due), fcWeek_(due), '', false, '', FC_CO, tkSafe_(kind), nw.pic, tkSafe_(mat), false, tkCell_(sh, tkToday_()), tkNow_(sh), '', '']);
      if (nw.rows.length) { SpreadsheetApp.flush(); tkWriteFiles_(ss, '', fcFileKey_(sh.getRange(at, 1, 1, 19).getDisplayValues()[0]), name, by, nw.rows); }
      return;
    }
    var cur = row >= 3 && row <= sh.getLastRow() ? sh.getRange(row, 1, 1, 19).getDisplayValues()[0] : [];
    if (!fcOurs_(cur[10]) || fcSig_(cur) !== String(it.sig)) throw new Error(TK_CHANGED);
    var ch = null;
    if (it.files) {
      var fm = tkFilesMap_(ss);
      ch = tkPlanFiles_(it.files, it.poster, cur[12], fcFilesOf_(fm, cur));
      if (ch.rows.length && !ch.pic) throw new Error(FC_NOPIC);
      if (!ch.rows.length && ch.pic && fm['R|' + ch.pic]) ch.rows = [['None', '', '', 0]]; // the repeating task has more files, this one does not
    }
    fcWrite_(sh, row, [[1, [tkSafe_(name), tkSafe_(loc), tkSafe_(what)]], [6, [tkCell_(sh, due), fcWeek_(due), tkSafe_(prog)]], [10, [tkSafe_(help)]], [12, [tkSafe_(kind), ch ? ch.pic : tkSafe_(cur[12]), tkSafe_(mat)]], [17, [tkNow_(sh)]]].concat(pri !== null ? [[4, [pri]]] : []));
    if (ch) { var old = fcFileKey_(cur); cur[12] = ch.pic; tkWriteFiles_(ss, old, fcFileKey_(cur), name, by, ch.rows); }
  });
  return getFacilityList();
}
var FC_NOPIC = 'The video has no preview picture yet. Please try again in a few minutes, or put a photo first.';

// Writes several blocks of one row ([[column, values], ...]); a filter that hides the row is taken off and put back only once
function fcWrite_(sh, row, blocks) {
  tkUnfiltered_(sh, row, function () { blocks.forEach(function (b) { sh.getRange(row, b[0], 1, b[1].length).setValues([b[1]]); }); });
}

// Next date of a repeating facility task after today, same rule as the script of the sheet (updateNextAddDates). o = { freq, int, days, dom, start, last }
function fcNext_(o, today) {
  if (!o.freq || !o.start) return '';
  var map = { SU: 0, MO: 1, TU: 2, WE: 3, TH: 4, FR: 5, SA: 6 }, before = fcAdd_(o.start, -1), int = Math.max(1, Number(o.int) || 1);
  var has = !!o.last && o.last >= before, base = has ? o.last : today < before ? before : today;
  function at(y, m, day) { var end = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); return new Date(Date.UTC(y, m, Math.min(day, end))).toISOString().slice(0, 10); }
  function step(from, n) {
    var d = new Date(from + 'T00:00:00Z'), y = d.getUTCFullYear(), m = d.getUTCMonth(), wd = d.getUTCDay(), num = parseInt(o.dom, 10), x;
    if (o.freq === 'Daily') return fcAdd_(from, n);
    if (o.freq === 'Weekly') {
      var w = (o.days || []).map(function (k) { return map[k]; }).filter(function (k) { return k !== undefined; }).sort();
      if (!w.length) return fcAdd_(from, 7 * n);
      for (var i = 0; i < w.length; i++) if (w[i] > wd) return fcAdd_(from, w[i] - wd);
      return fcAdd_(from, 7 * n - wd + w[0]);
    }
    if (o.freq === 'Annually') {
      var sm = Number(o.start.slice(5, 7)) - 1, sd = num || Number(o.start.slice(8));
      if (has) return at(y + n, sm, sd);
      x = at(y, sm, sd); return x > from ? x : at(y + 1, sm, sd);
    }
    var day = String(o.dom).toUpperCase() === 'EOM' ? 31 : num || d.getUTCDate();
    x = at(y, m, day); return x > from ? x : at(y, m + n, day);
  }
  for (var k = 0; k < 800; k++) { base = step(base, has ? int : 1); has = true; if (base > today) return base; }
  return '';
}

// New repeating facility task (it.row = 0) or change of one. The daily script of the sheet adds it to the facility tasks the day before it is due.
function saveFacilityRepeat(it) {
  it = it || {};
  var row = Number(it.row) || 0;
  var name = tkText_(it.name, 120, true, 'job'), what = tkText_(it.what, 500, !row, 'what to do'), loc = tkText_(it.loc, 120, !row, 'place'), by = tkText_(it.by, 40, true, 'name');
  var start = tkDate_(it.start, 'date'), pri = it.pri === '' && row ? null : tkPri_(it.pri), kind = tkText_(it.kind, 60, false, 'type') || 'Maintenance', mat = tkText_(it.mat, 300, false, 'materials');
  var freq = String(it.freq), int = Math.round(Number(it.int) || 1);
  if (['Daily', 'Weekly', 'Monthly', 'Annually'].indexOf(freq) < 0) throw new Error('Missing: how often');
  if (int < 1 || int > 12) throw new Error('Check how often.');
  var days = freq === 'Weekly' ? (it.days || []).filter(function (d) { return /^(MO|TU|WE|TH|FR|SA|SU)$/.test(d); }) : [];
  if (freq === 'Weekly' && !days.length) throw new Error('Missing: day of the week');
  var dom = freq === 'Monthly' || freq === 'Annually' ? String(it.dom || '') : '';
  if (dom === '' && freq === 'Annually') dom = String(Number(start.slice(8)));
  if ((freq === 'Monthly' && !/^([1-9]|[12]\d|3[01]|EOM)$/.test(dom)) || (freq === 'Annually' && !/^([1-9]|[12]\d|3[01])$/.test(dom))) throw new Error('Missing: day of the month');
  tkOnce_(it.id, function () {
    var sh = fcRepTab_(), ss = sh.getParent(), cur = [], active = it.active === true, today = tkToday_();
    if (row) {
      cur = row >= 4 && row <= sh.getLastRow() ? sh.getRange(row, 1, 1, 25).getDisplayValues()[0] : [];
      if (!fcOurs_(cur[18]) || fcRepSig_(cur) !== String(it.sig)) throw new Error(TK_CHANGED);
    }
    var pic0 = cur[20] || '', fk = null, pic = pic0;
    if (it.files) {
      fk = tkPlanFiles_(it.files, it.poster, pic0, pic0 ? tkFilesMap_(ss)['R|' + pic0] || [] : []);
      if (fk.rows.length && !fk.pic) throw new Error(FC_NOPIC);
      pic = fk.pic;
    }
    var o = { freq: freq, int: int, days: days, dom: dom, start: start, last: tkIso_(cur[7]) }, next = active ? fcNext_(o, today) : '', add = '';
    // Due tomorrow: the daily script may already have run, so the task is added here, and the next date is the one after it
    if (next === tkTomorrow_()) { add = next; o.last = next; next = fcNext_(o, next); }
    var nx = next ? tkCell_(sh, next) : '', p = pri === null ? (cur[11] === '' ? '' : Number(cur[11]) || cur[11]) : pri, who = row ? cur[12] : by;
    var a = [tkSafe_(name), freq, int, days.join(' , '), dom === '' ? '' : dom === 'EOM' ? dom : Number(dom), tkCell_(sh, start), nx];
    var b = [active, tkSafe_(loc), tkSafe_(what), p, tkSafe_(who), nx];
    var c = [FC_CO, tkSafe_(kind), pic, tkSafe_(mat)], e = [tkNow_(sh), API_USER_ || tkSafe_(by)];
    if (!row) tkAppend_(sh, a.concat([add ? tkCell_(sh, add) : ''], b, ['', '', false, ''], c, [false], e));
    else fcWrite_(sh, row, [[1, a], [9, b], [19, c], [24, e]].concat(add ? [[8, [tkCell_(sh, add)]]] : []));
    // With another first picture the old rows stay: tasks that were already made still use them
    if (fk && pic) tkWriteFiles_(ss, 'R|' + pic, 'R|' + pic, name, by, fk.rows);
    if (!add) return;
    var w = fcTab_(), wl = w.getLastRow(), key = function (x) { return String(x || '').trim().toLowerCase(); };
    if (wl >= 3 && w.getRange(3, 1, wl - 2, 19).getDisplayValues().some(function (r) { return fcOurs_(r[10]) && tkIso_(r[5]) === add && (key(r[0]) === key(name) || key(r[0]) === key(cur[0] || name)); })) return;
    tkAppend_(w, [tkSafe_(name), tkSafe_(loc), tkSafe_(what), p, tkSafe_(who), tkCell_(w, add), fcWeek_(add), '', false, '', FC_CO, tkSafe_(kind), pic, tkSafe_(mat), false, tkCell_(w, today), tkNow_(w), '', '']);
  });
  return getFacilityList();
}

// Small pictures for the cards. paths = up to 12 'Folder/name.jpg' or 'id:<Drive file id>' (extra files of a task); returns { path: data URI or '' }. Kept 6 hours in the cache.
function getTaskPhotos(paths) {
  var out = {}, need = {}, found = [], cache = CacheService.getScriptCache();
  function key(p) { return 'tkp2_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, p, Utilities.Charset.UTF_8)); }
  (paths || []).slice(0, 12).forEach(function (p) {
    p = String(p);
    var i = p.indexOf('/'), fo = p.slice(0, i), hit = cache.get(key(p));
    out[p] = '';
    if (hit) out[p] = hit; else if (p.indexOf('id:') === 0) { try { found.push({ p: p, id: tkFile_(p.slice(3)).getId() }); } catch (e) {} } else if (TK_FOLDERS[fo]) (need[fo] = need[fo] || []).push(p.slice(i + 1));
  });
  Object.keys(need).forEach(function (fo) {
    var q = need[fo].map(function (n) { return "title = '" + n.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "'"; }).join(' or ');
    var it = DriveApp.getFolderById(TK_FOLDERS[fo]).searchFiles('(' + q + ')');
    while (it.hasNext()) { var f = it.next(); found.push({ p: fo + '/' + f.getName(), id: f.getId() }); }
  });
  if (!found.length) return out;
  var head = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  UrlFetchApp.fetchAll(found.map(function (x) { return { url: 'https://drive.google.com/thumbnail?id=' + x.id + '&sz=w240', headers: head, muteHttpExceptions: true }; })).forEach(function (res, i) {
    var b = res.getBlob();
    if (res.getResponseCode() !== 200 || !/^image\//.test(b.getContentType() || '')) return;
    var u = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
    out[found[i].p] = u;
    if (u.length < 95000) cache.put(key(found[i].p), u, 21600);
  });
  return out;
}

// The whole picture of one task
function getTaskPhoto(path) {
  path = String(path || '');
  if (path.indexOf('id:') === 0) { var fb = tkFile_(path.slice(3)).getBlob(); return /^image\//.test(fb.getContentType()) ? 'data:' + fb.getContentType() + ';base64,' + Utilities.base64Encode(fb.getBytes()) : ''; }
  var i = path.indexOf('/'), id = TK_FOLDERS[path.slice(0, i)];
  if (!id) return '';
  var it = DriveApp.getFolderById(id).getFilesByName(path.slice(i + 1));
  if (!it.hasNext()) return '';
  var b = it.next().getBlob();
  if (!/^image\//.test(b.getContentType()) || b.getBytes().length > 6000000) return '';
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

function apiFunctions_() {
  return {
    getInit: getInit, getTasks: getTasks, saveScores: saveScores, getOverview: getOverview, getPerformance: getPerformance, getToday: getToday,
    getAccuracy: getAccuracy, getTimeline: getTimeline, getRawEntries: getRawEntries, getScoreTable: getScoreTable, startPeople: startPeople,
    startFavs: startFavs, getLinks: getLinks, saveLink: saveLink, deleteLink: deleteLink, reorderLinks: reorderLinks, renameTheme: renameTheme, addTheme: addTheme, setMyTop: setMyTop, setFeatured: setFeatured,
    deleteTheme: deleteTheme, reorderThemes: reorderThemes, toggleFavorite: toggleFavorite, getWorkWeek: getWorkWeek, askQuestion: askQuestion,
    getTimeBlocks: getTimeBlocks, saveTimeBlock: saveTimeBlock, deleteTimeBlock: deleteTimeBlock,
    getTaskList: getTaskList, getDoneTasks: getDoneTasks, setTaskDone: setTaskDone, saveTask: saveTask, saveRepeatTask: saveRepeatTask, saveFacilityTask: saveFacilityTask, getFacilityList: getFacilityList, setFacilityDone: setFacilityDone, saveFacilityRepeat: saveFacilityRepeat, getTaskPhotos: getTaskPhotos, getTaskPhoto: getTaskPhoto, addTaskPhoto: addTaskPhoto, startTaskVideo: startTaskVideo, dropTaskFiles: dropTaskFiles,
    getFeedbackConfig: getFeedbackConfig, submitFeedback: submitFeedback
  };
}

function apiSecret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('API_SESSION_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('API_SESSION_SECRET', s); }
  return s;
}

function apiSign_(text) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, apiSecret_())); }

// Checks the Google ID token with Google; returns { email, name } or throws.
function apiVerifyGoogle_(idToken) {
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(String(idToken || '')), { muteHttpExceptions: true });
  var j = {};
  try { j = JSON.parse(r.getContentText()); } catch (e) {}
  if (r.getResponseCode() !== 200 || j.aud !== GOOGLE_CLIENT_ID || String(j.email_verified) !== 'true' || !j.email || Number(j.exp) * 1000 < Date.now())
    throw new Error('GOOGLE_SIGNIN_FAILED');
  return { email: String(j.email).toLowerCase(), name: String(j.name || '') };
}

function apiMakeSession_(email) {
  var body = Utilities.base64EncodeWebSafe(JSON.stringify({ e: email, x: Date.now() + API_SESSION_DAYS * 86400000 }));
  return body + '.' + apiSign_(body);
}

// Returns the signed-in email or throws SESSION_EXPIRED.
function apiCheckSession_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2 || apiSign_(parts[0]) !== parts[1]) throw new Error('SESSION_EXPIRED');
  var s = {};
  try { s = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (e) {}
  if (!s.e || Number(s.x) < Date.now()) throw new Error('SESSION_EXPIRED');
  return s.e;
}

var API_USER_ = ''; // signed-in email of this request

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'login') {
      var u = apiVerifyGoogle_(req.idToken);
      out = { ok: true, session: apiMakeSession_(u.email), email: u.email, name: u.name };
    } else if (req.action === 'rpc') {
      API_USER_ = apiCheckSession_(req.session);
      var fn = apiFunctions_()[String(req.fn)];
      if (typeof fn !== 'function') throw new Error('UNKNOWN_FUNCTION');
      var res = fn.apply(null, req.args || []);
      out = { ok: true, result: res === undefined ? null : res };
    } else {
      throw new Error('UNKNOWN_ACTION');
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
