/**
 * @OnlyCurrentDoc
 */

/**
 * Gameyboiz 2027 — ranking API
 * ---------------------------------------------------------------
 * Paste this into the sheet: Extensions > Apps Script > Code.gs
 * Then Deploy > New deployment > Web app
 *   Execute as: Me
 *   Who has access: Anyone
 * Copy the /exec URL into API_URL at the top of index.html.
 *
 * GET  -> { people, games, devices, legend }
 * POST -> { action:'saveScores',  person:'Arj', scores:{ 'Valheim': 8, 'Dota 2': '' } }
 *         { action:'saveDevices', name:'Arjun', values:{ 'PS5':'y' } }
 *
 * Only writes: 0–10 scores in a person's own column, and cells on Devices Owned.
 * Rows are matched by Title / Name each time, so re-ordering the sheet is safe.
 */

const GAMES_SHEET = 'Games List';
const DEVICES_SHEET = 'Devices Owned';

function doGet() {
  return out_(readAll_());
}

function doPost(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'saveScores') saveScores_(req.person, req.scores || {});
    else if (req.action === 'saveDevices') saveDevices_(req.name, req.values || {});
    else throw new Error('Unknown action');
    SpreadsheetApp.flush();
    return out_({ ok: true, data: readAll_() });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- read ---------- */

function readAll_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(GAMES_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  const head = v[0].map(function (s) { return String(s).trim(); });
  const idx = function (name) { return head.indexOf(name); };
  const get = function (row, name) { const i = idx(name); return i < 0 ? '' : String(row[i] || '').trim(); };

  const tCol = idx('Title');
  const sumCol = idx('Sum');
  const people = head.slice(0, tCol).filter(function (h, i) { return h && i !== sumCol; });

  const games = [];
  let legend = '';
  for (let r = 1; r < v.length; r++) {
    const row = v[r];
    const title = String(row[tCol] || '').trim();
    if (!title) continue;
    const players = get(row, 'Players');
    if (!players) { if (!legend) legend = title; continue; } // footnote row
    const scores = {};
    people.forEach(function (p) {
      const s = row[idx(p)];
      if (s !== '' && s != null && !isNaN(Number(s))) scores[p] = Number(s);
    });
    games.push({
      title: title,
      players: players,
      gpu: get(row, 'GPU Strain'),
      platforms: get(row, 'Platforms'),
      crossplay: get(row, 'Cross-Play'),
      notes: get(row, 'Notes'),
      scores: scores
    });
  }

  return { people: people, games: games, devices: readDevices_(ss), legend: legend };
}

function readDevices_(ss) {
  const sh = ss.getSheetByName(DEVICES_SHEET);
  if (!sh) return { columns: [], rows: {} };
  const v = sh.getDataRange().getDisplayValues();
  const columns = v[0].slice(1).map(function (s) { return String(s).trim(); }).filter(Boolean);
  const rows = {};
  for (let r = 1; r < v.length; r++) {
    const name = String(v[r][0] || '').trim();
    if (!name) continue;
    const vals = {};
    columns.forEach(function (c) { vals[c] = String(v[r][v[0].indexOf(c)] || '').trim(); });
    rows[name] = vals;
  }
  return { columns: columns, rows: rows };
}

/* ---------- write ---------- */

function saveScores_(person, scores) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(GAMES_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  const head = v[0].map(function (s) { return String(s).trim(); });
  const tCol = head.indexOf('Title');
  const pCol = head.indexOf(String(person || '').trim());
  if (pCol < 0 || pCol >= tCol || head[pCol] === 'Sum') throw new Error('Unknown person: ' + person);

  Object.keys(scores).forEach(function (title) {
    let r = -1;
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][tCol]).trim() === title) { r = i; break; }
    }
    if (r < 0) return; // title no longer in sheet
    const cell = sh.getRange(r + 1, pCol + 1);
    const raw = scores[title];
    if (raw === '' || raw === null || raw === undefined) { cell.clearContent(); return; }
    const n = Math.round(Number(raw));
    if (isNaN(n) || n < 0 || n > 10) throw new Error('Score must be 0–10: ' + title);
    cell.setValue(n);
  });
}

function saveDevices_(name, values) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DEVICES_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  const head = v[0].map(function (s) { return String(s).trim(); });
  name = String(name || '').trim();
  if (!name) throw new Error('Missing name');

  let r = -1;
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === name.toLowerCase()) { r = i; break; }
  }
  if (r < 0) { sh.appendRow([name]); r = sh.getLastRow() - 1; }

  Object.keys(values).forEach(function (colName) {
    const c = head.indexOf(colName);
    if (c < 1) return;
    sh.getRange(r + 1, c + 1).setValue(String(values[colName]).slice(0, 60));
  });
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
