/**
 * Karaoke song search. Searches YouTube for the karaoke web app, with no API key.
 *
 * Setup:
 * 1. script.google.com > New project, and paste this file in.
 * 2. Services (+) > YouTube Data API v3 > Add.
 * 3. Run testSearch once and allow access.
 * 4. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 5. Copy the web app URL (it ends in /exec) into SEARCH_URL in index.html.
 */
function doGet(e) {
  const q = String((e && e.parameter && e.parameter.q) || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  let out;
  try {
    out = q ? { items: searchSongs_(q) } : { error: 'empty' };
  } catch (err) {
    console.error(err);
    out = { error: /quota|limit/i.test(String(err)) ? 'quota' : 'failed' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function searchSongs_(q) {
  if (!/karaoke|videoke/i.test(q)) q += ' karaoke';
  // Repeat searches come from the cache for 6 hours, which saves the daily search allowance.
  const cache = CacheService.getScriptCache();
  const key = 's1_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, q.toLowerCase(), Utilities.Charset.UTF_8));
  const saved = cache.get(key);
  if (saved) return JSON.parse(saved);

  // Only videos that are allowed to play inside other sites.
  const found = YouTube.Search.list('id', { q: q, type: 'video', videoEmbeddable: 'true', videoSyndicated: 'true', safeSearch: 'moderate', maxResults: 15 });
  const ids = (found.items || []).map(function (i) { return i.id.videoId; });
  if (!ids.length) return [];

  const byId = {};
  (YouTube.Videos.list('snippet,contentDetails', { id: ids.join(','), maxResults: 15 }).items || []).forEach(function (v) { byId[v.id] = v; });
  const items = ids.filter(function (id) { return byId[id]; }).map(function (id) {
    const v = byId[id];
    return { id: id, title: v.snippet.title, channel: v.snippet.channelTitle, length: length_(v.contentDetails.duration) };
  });
  cache.put(key, JSON.stringify(items), 21600);
  return items;
}

function length_(iso) {
  const m = /^P(?:\d+D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?$/.exec(iso || '') || [];
  const h = +m[1] || 0, min = +m[2] || 0, s = ('0' + (+m[3] || 0)).slice(-2);
  return h ? h + ':' + ('0' + min).slice(-2) + ':' + s : min + ':' + s;
}

function testSearch() {
  console.log(JSON.stringify(searchSongs_('wind beneath my wings'), null, 2));
}
