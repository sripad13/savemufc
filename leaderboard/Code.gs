/**
 * Save Manchester United – leaderboard backend (Google Apps Script).
 *
 * Setup:
 * 1. Create a new Google Sheet (e.g. "Save MUFC leaderboard").
 * 2. Extensions → Apps Script. Replace the contents of Code.gs with this file. Save.
 * 3. Deploy → New deployment → type "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy, authorise, and copy the Web app URL (ends in /exec).
 * 4. Put that URL in LB_URL in index.html.
 *
 * Scores land in a "Scores" tab. Delete a row there to remove a score.
 * Player sign-ups (name, country, X, email) land in a private "Players" tab.
 * Emails are never returned by the web app.
 *
 * After editing: Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy.
 * That keeps the same URL.
 */

const SHEET_NAME = 'Scores';
const TOP_N = 50;
const HEADERS = ['time', 'name', 'points', 'position', 'outcome', 'gd', 'bestWin', 'played', 'country', 'x'];
const PLAYERS_SHEET = 'Players';
const PLAYER_HEADERS = ['time', 'name', 'country', 'x', 'email'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < HEADERS.length) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sh;
}

function playersSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(PLAYERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PLAYERS_SHEET);
    sh.appendRow(PLAYER_HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function cleanName_(v) { return String(v || '').replace(/[<>"'`]/g, '').replace(/\s+/g, ' ').trim().slice(0, 20); }
function cleanCountry_(v) { const c = String(v || '').replace(/[<>"'`]/g, '').trim().slice(0, 40); return /^[A-Za-zÀ-ÿ .,&()'-]{2,40}$/.test(c) ? c : ''; }
function cleanX_(v) { const x = String(v || '').trim().replace(/^@+/, ''); return /^[A-Za-z0-9_]{1,15}$/.test(x) ? x : ''; }

function savePlayer_(d) {
  const name = cleanName_(d.name), country = cleanCountry_(d.country), x = cleanX_(d.x);
  const email = String(d.email || '').trim().slice(0, 80);
  if (!name || !country) return json_({ ok: false, error: 'invalid player' });
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return json_({ ok: false, error: 'invalid email' });
  const cache = CacheService.getScriptCache();
  const key = 'p:' + name.toLowerCase() + ':' + email.toLowerCase();
  if (cache.get(key)) return json_({ ok: true });
  cache.put(key, '1', 60);
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try { playersSheet_().appendRow([new Date(), name, country, x, email]); } finally { lock.releaseLock(); }
  return json_({ ok: true });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function rows_() {
  const values = sheet_().getDataRange().getValues().slice(1);
  return values
    .filter(r => r[1] !== '')
    .map(r => ({
      t: new Date(r[0]).getTime(),
      name: String(r[1]),
      points: Number(r[2]),
      position: Number(r[3]),
      outcome: String(r[4]),
      gd: Number(r[5]),
      bestWin: String(r[6] || ''),
      played: Number(r[7]),
      country: String(r[8] || ''),
      x: String(r[9] || '')
    }))
    .sort((a, b) => b.points - a.points || b.gd - a.gd || a.t - b.t);
}

function strip_(r) {
  return { name: r.name, country: r.country, x: r.x, points: r.points, position: r.position, outcome: r.outcome, gd: r.gd, bestWin: r.bestWin, played: r.played };
}

function doGet() {
  return json_(rows_().slice(0, TOP_N).map(strip_));
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  if (d.type === 'player') return savePlayer_(d);

  // Validate everything; the game can never produce values outside these ranges.
  const name = cleanName_(d.name);
  const country = cleanCountry_(d.country);
  const x = cleanX_(d.x);
  const points = Math.round(Number(d.points));
  const position = Math.round(Number(d.position));
  const gd = Math.round(Number(d.gd));
  const played = Math.round(Number(d.played));
  const outcome = String(d.outcome);
  const bestWin = String(d.bestWin || '').slice(0, 40);

  const valid =
    name.length >= 1 &&
    points >= 8 && points <= 8 + 3 * 25 &&
    position >= 1 && position <= 20 &&
    gd >= -120 && gd <= 120 &&
    played >= 1 && played <= 25 &&
    points <= 8 + 3 * played &&
    ['safe', 'down', 'sacked', 'left'].indexOf(outcome) > -1 &&
    (bestWin === '' || /^\d{1,2}–\d{1,2} vs [A-Za-z .&']{3,25} \((H|A)\)$/.test(bestWin));
  if (!valid) return json_({ ok: false, error: 'invalid score' });

  // Light spam protection: one submission per name every 20 seconds.
  const cache = CacheService.getScriptCache();
  const key = 'n:' + name.toLowerCase();
  if (cache.get(key)) return json_({ ok: false, error: 'too fast' });
  cache.put(key, '1', 20);

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const now = new Date();
    sheet_().appendRow([now, name, points, position, outcome, gd, bestWin, played, country, x]);
    const all = rows_();
    const rank = all.findIndex(r => r.t === now.getTime() && r.name === name) + 1;
    return json_({ ok: true, rank: rank || null, top: all.slice(0, TOP_N).map(strip_) });
  } finally {
    lock.releaseLock();
  }
}
