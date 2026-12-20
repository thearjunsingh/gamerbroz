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
 *         ?action=search&term=deep+rock   -> Steam matches { items:[{id,name,img}] }
 *         ?action=details&appid=548430    -> form prefill from Steam (pitch, platforms, Deck rating…)
 * POST -> { action:'saveScores',  person:'Arj', scores:{ 'Valheim': 8, 'Dota 2': '' } }
 *         { action:'saveDevices', name:'Arjun', values:{ 'PS5':'y' } }
 *         { action:'addGame', person:'Arj', game:{ title, players, gpu, platforms,
 *           crossplay, notes, pitch, fans, steam }, score: 8 }
 *         { action:'setArt', title:'Deep Rock Galactic', link:'https://store.steampowered.com/app/548430/' }
 *
 * Only writes: 0–10 scores in a person's own column, cells on Devices Owned,
 * new game rows (only for someone who has scored every existing game),
 * and the Steam Link (artwork) cell of an existing game.
 * Rows are matched by Title / Name each time, so re-ordering the sheet is safe.
 */

const GAMES_SHEET = 'Games List';
const DEVICES_SHEET = 'Devices Owned';

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'search') return out_(steamSearch_(p.term));
    if (p.action === 'details') return out_(steamDetails_(p.appid));
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
  return out_(readAll_());
}

function doPost(e) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'saveScores') saveScores_(req.person, req.scores || {});
    else if (req.action === 'saveDevices') saveDevices_(req.name, req.values || {});
    else if (req.action === 'addGame') addGame_(req.person, req.game || {}, req.score);
    else if (req.action === 'setArt') setArt_(req.title, req.link);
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
      pitch: get(row, 'Pitch'),
      fans: get(row, 'For Fans Of'),
      steam: get(row, 'Steam Link'),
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

function addGame_(person, game, score) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(GAMES_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  const head = v[0].map(function (s) { return String(s).trim(); });
  const tCol = head.indexOf('Title'), pCol = head.indexOf('Players'), sumCol = head.indexOf('Sum');
  const who = head.indexOf(String(person || '').trim());
  if (who < 0 || who >= tCol || who === sumCol) throw new Error('Unknown person: ' + person);

  const clip = function (x, n) { return String(x == null ? '' : x).trim().slice(0, n); };
  const title = clip(game.title, 80);
  const players = Math.round(Number(game.players));
  if (!title) throw new Error('Title is required');
  if (!(players >= 1 && players <= 100)) throw new Error('Players must be 1–100');
  const gpu = ['Low', 'Medium', 'High'].indexOf(game.gpu) >= 0 ? game.gpu : '';

  // existing game rows: [sheetRow, title, players]
  const rows = [];
  for (let i = 1; i < v.length; i++) {
    const t = String(v[i][tCol] || '').trim(), p = String(v[i][pCol] || '').trim();
    if (t && p) rows.push([i + 1, t, Number(p)]);
  }
  if (rows.some(function (r) { return r[1].toLowerCase() === title.toLowerCase(); }))
    throw new Error(title + ' is already on the list');
  // must have scored every existing game
  const unrated = rows.filter(function (r) { return String(v[r[0] - 1][who]).trim() === ''; });
  if (unrated.length) throw new Error('Score all ' + rows.length + ' games before adding new ones');

  // insert into its player-count section: after the last game with players <= new count
  let after = null;
  rows.forEach(function (r) { if (r[2] <= players) after = r[0]; });
  let newRow, template;
  if (after) { sh.insertRowAfter(after); newRow = after + 1; template = after; }
  else { const first = rows.length ? rows[0][0] : 2; sh.insertRowBefore(first); newRow = first; template = first + 1; }

  const lastCol = sh.getLastColumn();
  sh.getRange(template, 1, 1, lastCol).copyTo(sh.getRange(newRow, 1, 1, lastCol), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  if (sumCol >= 0) sh.getRange(template, sumCol + 1).copyTo(sh.getRange(newRow, sumCol + 1)); // keeps =SUM(...) relative

  const set = function (name, val) { const c = head.indexOf(name); if (c >= 0) sh.getRange(newRow, c + 1).setValue(val); };
  set('Title', title);
  set('Players', players);
  set('GPU Strain', gpu);
  set('Platforms', clip(game.platforms, 120));
  set('Cross-Play', clip(game.crossplay, 60));
  set('Notes', clip(game.notes, 300));
  set('Pitch', clip(game.pitch, 300));
  set('For Fans Of', clip(game.fans, 150));
  if (game.steam) { const c = ensureCol_(sh, 'Steam Link'); sh.getRange(newRow, c + 1).setValue(artLink_(game.steam)); }
  const n = Math.round(Number(score));
  if (score !== '' && score != null && n >= 0 && n <= 10) sh.getRange(newRow, who + 1).setValue(n);
}

function setArt_(title, link) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(GAMES_SHEET);
  const v = sh.getDataRange().getDisplayValues();
  const tCol = v[0].map(function (s) { return String(s).trim(); }).indexOf('Title');
  let r = -1;
  for (let i = 1; i < v.length; i++) if (String(v[i][tCol]).trim() === String(title || '').trim()) { r = i + 1; break; }
  if (r < 0) throw new Error('Game not found: ' + title);
  const c = ensureCol_(sh, 'Steam Link');
  sh.getRange(r, c + 1).setValue(artLink_(link));
}

// Accepts a Steam store link, a bare Steam app id, or an https image link.
function artLink_(link) {
  const s = String(link || '').trim();
  const m = s.match(/store\.steampowered\.com\/app\/(\d+)/) || s.match(/^(\d+)$/);
  if (m) return 'https://store.steampowered.com/app/' + m[1] + '/';
  if (/^https:\/\/\S+\.(png|jpe?g|webp|gif)(\?\S*)?$/i.test(s) && s.length <= 300) return s;
  throw new Error('Paste a Steam store link or an https image link');
}

// Returns the 0-based column of a header, adding it at the end if missing.
function ensureCol_(sh, name) {
  const lastCol = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (s) { return String(s).trim(); });
  const i = head.indexOf(name);
  if (i >= 0) return i;
  sh.getRange(1, lastCol + 1).setValue(name);
  return lastCol;
}

/* ---------- Steam lookup (read-only, cached 6h) ---------- */

// Run this once from the editor (function dropdown > authorizeSteam > Run)
// to approve "Connect to an external service" for the Steam lookup.
function authorizeSteam() {
  const res = UrlFetchApp.fetch('https://store.steampowered.com/api/storesearch/?term=valheim&cc=US&l=en');
  Logger.log('Steam reachable: ' + res.getResponseCode());
}

function fetchJson_(url) {
  const cache = CacheService.getScriptCache();
  const key = 'u:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, url));
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'Accept-Language': 'en-US' } });
  if (res.getResponseCode() !== 200) throw new Error('Steam lookup failed (' + res.getResponseCode() + ')');
  const txt = res.getContentText();
  if (txt.length < 90000) cache.put(key, txt, 21600);
  return JSON.parse(txt);
}

function steamSearch_(term) {
  term = String(term || '').trim().slice(0, 60);
  if (term.length < 2) return { ok: true, items: [] };
  const j = fetchJson_('https://store.steampowered.com/api/storesearch/?term=' + encodeURIComponent(term) + '&cc=US&l=en');
  const items = (j.items || [])
    .filter(function (it) { return (it.type || 'app') === 'app'; })
    .slice(0, 6)
    .map(function (it) { return { id: it.id, name: it.name, img: it.tiny_image || '' }; });
  return { ok: true, items: items };
}

function steamDetails_(appid) {
  const id = String(appid || '').trim();
  if (!/^\d{1,9}$/.test(id)) throw new Error('Bad Steam id');
  const j = fetchJson_('https://store.steampowered.com/api/appdetails?appids=' + id + '&cc=US&l=english');
  const d = j[id] && j[id].success && j[id].data;
  if (!d) throw new Error('Not found on Steam');

  const clean = function (h) {
    return String(h || '').replace(/<[^>]*>/g, ' ')
      .replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
  };
  const cats = (d.categories || []).map(function (c) { return c.description; });
  const plat = [];
  if (!d.platforms || d.platforms.windows) plat.push('PC');
  if (d.platforms && d.platforms.mac) plat.push('Mac');
  if (d.platforms && d.platforms.linux) plat.push('Linux');

  // best-effort player count from the store text, e.g. "up to 4 players", "with up to 5 friends", "1-8 players"
  const text = clean(d.short_description) + ' ' + clean(d.about_the_game || d.detailed_description).slice(0, 6000);
  let players = 0, m;
  const tries = [
    [/up to (\d{1,2}) (?:players|people|crewmates)/gi, 0],
    [/up to (\d{1,2}) (?:friends|others|other players)/gi, 1],
    [/\b\d\s*(?:-|–|to)\s*(\d{1,2}) players/gi, 0],
    [/\b(\d{1,2})-player\b/gi, 0]
  ];
  tries.forEach(function (t) {
    while ((m = t[0].exec(text))) { const n = Number(m[1]) + t[1]; if (n >= 2 && n <= 64 && n > players) players = n; }
  });

  let deck = 0;
  try {
    const r = fetchJson_('https://store.steampowered.com/saleaction/ajaxgetdeckappcompatibilityreport?nAppID=' + id + '&l=english');
    deck = Number(r && r.results && r.results.resolved_category) || 0;
  } catch (e) { deck = 0; }
  const deckLabel = { 3: 'Verified', 2: 'Playable', 1: 'Unsupported' }[deck] || '';

  const notes = [];
  if (deckLabel) notes.push('Steam Deck ' + deckLabel);
  if (d.is_free) notes.push('Free');

  return {
    ok: true,
    id: Number(id),
    name: d.name || '',
    pitch: clean(d.short_description).slice(0, 300),
    platforms: plat.join(', '),
    crossplay: cats.some(function (c) { return /cross-platform/i.test(c); }) ? 'Yes (check which consoles)' : '',
    online: cats.filter(function (c) { return /online co-op|online pvp|lan co-op|remote play together/i.test(c); }),
    genres: (d.genres || []).map(function (g) { return g.description; }).slice(0, 3),
    deck: deckLabel,
    gpu: { 3: 'Low', 2: 'Medium', 1: 'High' }[deck] || '',
    notes: notes.join('. '),
    players: players || '',
    image: d.header_image || ''
  };
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
