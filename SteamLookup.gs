/**
 * Gameyboiz — Steam lookup (separate from the sheet script)
 * ---------------------------------------------------------------
 * Lives in its own Apps Script project so the sheet script never needs
 * the "connect to an external service" permission. It can't see the sheet.
 *
 * Setup: script.google.com > New project > paste this > Save
 *   1. Run authorizeSteam once and approve
 *   2. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone)
 *   3. Put the /exec URL in STEAM_API at the top of index.html
 *
 * GET ?action=search&term=deep+rock  -> { ok, items:[{id,name,img}] }
 * GET ?action=details&appid=548430   -> { ok, name, pitch, platforms, crossplay, gpu, deck, notes, players, image, ... }
 */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'search') return out_(steamSearch_(p.term));
    if (p.action === 'details') return out_(steamDetails_(p.appid));
    return out_({ ok: true, service: 'gameyboiz-steam' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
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
