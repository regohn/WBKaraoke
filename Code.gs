/**
 * Karaoke song search and song database, for the karaoke web app. No API key.
 *
 * Setup:
 * 1. Services (+) > YouTube Data API v3 > Add.
 * 2. Run setup once and allow access. The log shows the link to your "Karaoke Songs" sheet.
 * 3. First time: Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *    Updating: Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy. The URL stays the same.
 */
const ADMIN_PIN = '231812'; // must match ADMIN_PIN in index.html
const HEADERS = ['Video ID', 'Title', 'Channel', 'Length', 'Saved on'];

// ?q=song searches YouTube. ?songs=1 lists the saved songs.
function doGet(e) {
  const p = (e && e.parameter) || {};
  const q = String(p.q || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  return reply_(function () {
    if (p.songs) return { songs: listSongs_() };
    return q ? { items: searchSongs_(q) } : { error: 'empty' };
  });
}

// Body: {"pin":"...","action":"save" or "remove","vid":"..."}
function doPost(e) {
  return reply_(function () {
    const d = JSON.parse(e.postData.contents);
    if (String(d.pin) !== ADMIN_PIN) return { error: 'pin' };
    if (!/^[\w-]{11}$/.test(d.vid || '')) return { error: 'video' };
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      if (d.action === 'save') return saveSong_(d.vid);
      if (d.action === 'remove') return removeSong_(d.vid);
      return { error: 'action' };
    } finally {
      SpreadsheetApp.flush();
      lock.releaseLock();
    }
  });
}

function reply_(work) {
  let out;
  try {
    out = work();
  } catch (err) {
    console.error(err);
    out = { error: /quota|limit/i.test(String(err)) ? 'quota' : 'failed' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  const book = SpreadsheetApp.create('Karaoke Songs');
  const sheet = book.getSheets()[0].setName('Songs');
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);
  props.setProperty('SHEET_ID', book.getId());
  return sheet;
}

function rows_(sheet) {
  const n = sheet.getLastRow() - 1;
  return n > 0 ? sheet.getRange(2, 1, n, 4).getDisplayValues() : [];
}

function listSongs_() {
  return rows_(sheet_())
    .filter(function (r) { return /^[\w-]{11}$/.test(r[0]); })
    .map(function (r) { return { vid: r[0], title: r[1], channel: r[2], length: r[3] }; })
    .reverse(); // newest first
}

function saveSong_(vid) {
  const sheet = sheet_();
  if (rows_(sheet).some(function (r) { return r[0] === vid; })) return { ok: true };
  // Details come from YouTube, not from the sender.
  const v = (YouTube.Videos.list('snippet,contentDetails', { id: vid }).items || [])[0];
  if (!v) return { error: 'video' };
  const text = function (s) { return "'" + s; }; // the quote keeps Sheets from reading text as a formula, number or time
  sheet.appendRow([text(vid), text(v.snippet.title), text(v.snippet.channelTitle), text(length_(v.contentDetails.duration)), new Date()]);
  return { ok: true };
}

function removeSong_(vid) {
  const sheet = sheet_(), rows = rows_(sheet);
  for (let i = rows.length - 1; i >= 0; i--) if (rows[i][0] === vid) sheet.deleteRow(i + 2);
  return { ok: true };
}

function searchSongs_(q) {
  if (!/karaoke|videoke/i.test(q)) q += ' karaoke';
  // Repeat searches come from the cache for 6 hours, which saves the daily search allowance.
  const cache = CacheService.getScriptCache();
  const key = 's2_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, q.toLowerCase(), Utilities.Charset.UTF_8));
  const saved = cache.get(key);
  if (saved) return JSON.parse(saved);

  // Only videos that are allowed to play inside other sites.
  const found = YouTube.Search.list('id', { q: q, type: 'video', videoEmbeddable: 'true', videoSyndicated: 'true', safeSearch: 'moderate', maxResults: 15 });
  const ids = (found.items || []).map(function (i) { return i.id.videoId; });
  if (!ids.length) return [];

  const byId = {};
  (YouTube.Videos.list('snippet,contentDetails,statistics', { id: ids.join(','), maxResults: 15 }).items || []).forEach(function (v) { byId[v.id] = v; });
  const icons = icons_(Object.keys(byId).map(function (id) { return byId[id].snippet.channelId; }));
  const items = ids.filter(function (id) { return byId[id]; }).map(function (id) {
    const v = byId[id];
    return {
      id: id, title: v.snippet.title, channel: v.snippet.channelTitle, length: length_(v.contentDetails.duration),
      views: short_((v.statistics || {}).viewCount), age: age_(v.snippet.publishedAt), icon: icons[v.snippet.channelId] || ''
    };
  });
  cache.put(key, JSON.stringify(items), 21600);
  return items;
}

// Channel pictures. Search still works without them.
function icons_(channelIds) {
  const out = {};
  try {
    const ids = channelIds.filter(function (c, i) { return c && channelIds.indexOf(c) === i; });
    (YouTube.Channels.list('snippet', { id: ids.join(','), maxResults: 50 }).items || []).forEach(function (c) { out[c.id] = c.snippet.thumbnails.default.url; });
  } catch (err) {
    console.warn(err);
  }
  return out;
}

function short_(n) { // 117432 -> 117K
  if (n === undefined || n === null) return '';
  n = Number(n);
  const cut = function (x) { return x < 10 ? Math.floor(x * 10) / 10 : Math.floor(x); };
  return n >= 1e9 ? cut(n / 1e9) + 'B' : n >= 1e6 ? cut(n / 1e6) + 'M' : n >= 1e3 ? cut(n / 1e3) + 'K' : String(n);
}

function age_(iso) {
  const days = Math.floor((Date.now() - new Date(iso).getTime()) / 864e5);
  if (isNaN(days)) return '';
  const say = function (n, unit) { return n + ' ' + unit + (n === 1 ? '' : 's') + ' ago'; };
  return days < 1 ? 'today' : days < 30 ? say(days, 'day') : days < 365 ? say(Math.floor(days / 30), 'month') : say(Math.floor(days / 365), 'year');
}

function length_(iso) {
  const m = /^P(?:\d+D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?$/.exec(iso || '') || [];
  const h = +m[1] || 0, min = +m[2] || 0, s = ('0' + (+m[3] || 0)).slice(-2);
  return h ? h + ':' + ('0' + min).slice(-2) + ':' + s : min + ':' + s;
}

function setup() {
  const sheet = sheet_();
  console.log('Your song database: ' + sheet.getParent().getUrl());
  console.log('Search test: ' + searchSongs_('wind beneath my wings').length + ' songs found');
}
