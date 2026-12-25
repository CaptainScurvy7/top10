// Leaderboard for the Top 10 game. In your Google Sheet: Extensions > Apps Script,
// paste this in, then Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Put the web app link in index.html.
const TAB = 'Leaderboard';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(TAB);
  if (!s) {
    s = ss.insertSheet(TAB);
    s.appendRow(['date', 'list_id', 'player', 'name', 'found', 'strikes', 'seconds']);
  }
  return s;
}

function top_(date, listId) {
  const scores = sheet_().getDataRange().getValues().slice(1)
    .filter(r => String(r[0]) === date && String(r[1]) === listId)
    .map(r => ({ name: String(r[3]), found: r[4], strikes: r[5], seconds: r[6] }))
    .sort((a, b) => b.found - a.found || a.strikes - b.strikes || a.seconds - b.seconds)
    .slice(0, 20);
  return ContentService.createTextOutput(JSON.stringify({ scores: scores }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return top_(String(e.parameter.date), String(e.parameter.list_id));
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const date = String(d.date), listId = String(d.list_id).slice(0, 40);
  const player = String(d.player).slice(0, 40), name = String(d.name).trim().slice(0, 20);
  const num = (v, max) => Math.min(max, Math.max(0, Math.floor(Number(v) || 0)));
  const today = Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_();
    const played = s.getDataRange().getValues()
      .some(r => String(r[0]) === date && String(r[1]) === listId && String(r[2]) === player);
    // The leading apostrophe stores text as text, so a name can't run as a formula.
    if (!played && name && date === today) {
      s.appendRow(["'" + date, "'" + listId, "'" + player, "'" + name,
        num(d.found, 50), num(d.strikes, 3), num(d.seconds, 86400)]);
    }
  } finally {
    lock.releaseLock();
  }
  return top_(date, listId);
}
