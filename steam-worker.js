/**
 * Gameyboiz — Steam lookup, as a Cloudflare Worker (free tier is plenty).
 *
 * Setup: dash.cloudflare.com > Workers & Pages > Create > Create Worker
 *        > name it "gameyboiz-steam" > Deploy > Edit code > replace everything
 *        with this file > Deploy. Copy the *.workers.dev URL into STEAM_API
 *        at the top of index.html.
 *
 * GET ?action=search&term=deep+rock  -> { ok, items:[{id,name,img}] }
 * GET ?action=details&appid=548430   -> { ok, name, pitch, platforms, crossplay, gpu, deck, notes, players, image, ... }
 *
 * Read-only: it only fetches public Steam store data. No keys, no sheet access.
 */

const HEADERS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, OPTIONS',
  'Content-Type': 'application/json; charset=utf-8'
};

export default {
  async fetch(request) {
    if (request.method === 'OPTIONS') return new Response(null, { headers: HEADERS });
    const p = new URL(request.url).searchParams;
    try {
      let body;
      if (p.get('action') === 'search') body = await steamSearch(p.get('term'));
      else if (p.get('action') === 'details') body = await steamDetails(p.get('appid'));
      else body = { ok: true, service: 'gameyboiz-steam' };
      return new Response(JSON.stringify(body), { headers: { ...HEADERS, 'Cache-Control': 'public, max-age=3600' } });
    } catch (err) {
      return new Response(JSON.stringify({ ok: false, error: String((err && err.message) || err) }), { headers: HEADERS });
    }
  }
};

async function getJson(url) {
  const res = await fetch(url, {
    headers: { 'Accept-Language': 'en-US', 'User-Agent': 'Mozilla/5.0 (gameyboiz ranker)' },
    cf: { cacheTtl: 21600, cacheEverything: true }   // cache Steam responses for 6h at Cloudflare
  });
  if (!res.ok) throw new Error('Steam lookup failed (' + res.status + ')');
  return res.json();
}

async function steamSearch(term) {
  term = String(term || '').trim().slice(0, 60);
  if (term.length < 2) return { ok: true, items: [] };
  const j = await getJson('https://store.steampowered.com/api/storesearch/?term=' + encodeURIComponent(term) + '&cc=US&l=en');
  const items = (j.items || [])
    .filter(it => (it.type || 'app') === 'app')
    .slice(0, 6)
    .map(it => ({ id: it.id, name: it.name, img: it.tiny_image || '' }));
  return { ok: true, items };
}

const clean = h => String(h || '').replace(/<[^>]*>/g, ' ')
  .replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
  .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();

async function steamDetails(appid) {
  const id = String(appid || '').trim();
  if (!/^\d{1,9}$/.test(id)) throw new Error('Bad Steam id');
  const j = await getJson('https://store.steampowered.com/api/appdetails?appids=' + id + '&cc=US&l=english');
  const d = j[id] && j[id].success && j[id].data;
  if (!d) throw new Error('Not found on Steam');

  const cats = (d.categories || []).map(c => c.description);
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
  for (const [re, add] of tries) {
    while ((m = re.exec(text))) { const n = Number(m[1]) + add; if (n >= 2 && n <= 64 && n > players) players = n; }
  }

  let deck = 0;
  try {
    const r = await getJson('https://store.steampowered.com/saleaction/ajaxgetdeckappcompatibilityreport?nAppID=' + id + '&l=english');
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
    crossplay: cats.some(c => /cross-platform/i.test(c)) ? 'Yes (check which consoles)' : '',
    online: cats.filter(c => /online co-op|online pvp|lan co-op|remote play together/i.test(c)),
    genres: (d.genres || []).map(g => g.description).slice(0, 3),
    deck: deckLabel,
    gpu: { 3: 'Low', 2: 'Medium', 1: 'High' }[deck] || '',
    notes: notes.join('. '),
    players: players || '',
    image: d.header_image || ''
  };
}
