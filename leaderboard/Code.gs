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
 */

const SHEET_NAME = 'Scores';
const TOP_N = 50;
const HEADERS = ['time', 'name', 'points', 'position', 'outcome', 'gd', 'bestWin', 'played'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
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
      played: Number(r[7])
    }))
    .sort((a, b) => b.points - a.points || b.gd - a.gd || a.t - b.t);
}

function strip_(r) {
  return { name: r.name, points: r.points, position: r.position, outcome: r.outcome, gd: r.gd, bestWin: r.bestWin, played: r.played };
}

function doGet() {
  return json_(rows_().slice(0, TOP_N).map(strip_));
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }

  // Validate everything; the game can never produce values outside these ranges.
  const name = String(d.name || '').replace(/[<>"'`]/g, '').replace(/\s+/g, ' ').trim().slice(0, 20);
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
    ['safe', 'down', 'sacked'].indexOf(outcome) > -1 &&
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
    sheet_().appendRow([now, name, points, position, outcome, gd, bestWin, played]);
    const all = rows_();
    const rank = all.findIndex(r => r.t === now.getTime() && r.name === name) + 1;
    return json_({ ok: true, rank: rank || null, top: all.slice(0, TOP_N).map(strip_) });
  } finally {
    lock.releaseLock();
  }
}
