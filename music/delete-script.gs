/**
 * Deletes an album from the Music sheet when the music site asks, if the
 * passcode is right. This runs inside the Google sheet (Extensions > Apps
 * Script), not on the website. This copy is public, so NEVER write the
 * passcode here: it lives in Project Settings > Script properties, as PASSCODE.
 *
 * The next line limits the script to this one spreadsheet.
 * @OnlyCurrentDoc
 */
const MUSIC_TAB = 261477098;  // the number after "gid=" in the sheet's address
const MIN_LENGTH = 4;         // shortest passcode allowed
const MAX_WRONG = 10;         // wrong guesses before everyone waits; low, because 4 digits are easy to guess
const WAIT_SECONDS = 21600;   // 6 hours, the longest Google's cache allows

// Opening the web app's address in a browser shows whether it is set up.
function doGet() {
  const ready = passcode_().length >= MIN_LENGTH;
  return ContentService.createTextOutput(ready ? 'Ready.' : 'Not ready: add a PASSCODE of at least ' + MIN_LENGTH + ' characters in Script properties.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return reply_({ error: 'busy' });
  try {
    const ask = JSON.parse(e.postData.contents), real = passcode_();
    if (real.length < MIN_LENGTH) return reply_({ error: 'setup' });
    const cache = CacheService.getScriptCache(), wrong = Number(cache.get('wrong') || 0);
    if (wrong >= MAX_WRONG) return reply_({ error: 'wait' });
    if (typeof ask.passcode !== 'string' || ask.passcode.trim() !== real) {
      cache.put('wrong', String(wrong + 1), WAIT_SECONDS);
      return reply_({ error: 'passcode' });
    }
    if (typeof ask.artist !== 'string' || typeof ask.album !== 'string' || !ask.artist.trim()) return reply_({ error: 'request' });
    return reply_({ deleted: deleteAlbum_(ask.artist, ask.album) });
  } catch (err) {
    console.error(err);
    return reply_({ error: 'failed' });
  } finally {
    lock.releaseLock();
  }
}

// Removes every row for the album and lowers the "(N)" in the headings above.
// Returns how many rows went.
function deleteAlbum_(artist, album) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets().find(s => s.getSheetId() === MUSIC_TAB);
  if (!sheet) throw new Error('Music tab not found');
  const range = sheet.getRange(1, 1, sheet.getLastRow(), 3);  // Artist, Album, Status
  const rows = range.getDisplayValues(), formulas = range.getFormulas();
  const same = (a, b) => a.trim().toLowerCase() === b.trim().toLowerCase();
  const gone = [], fewer = {};
  let heading = -1;
  for (let i = 1; i < rows.length; i++) {
    if (formulas[i][0]) continue;  // the ranking at the top is all formulas and follows by itself
    if (!rows[i][2].trim()) { if (rows[i][0].trim()) heading = i; continue; }
    if (!same(rows[i][0], artist) || !same(rows[i][1], album)) continue;
    gone.push(i);
    if (heading > 0) fewer[heading] = (fewer[heading] || 0) + 1;
  }
  Object.keys(fewer).forEach(i => {
    const now = rows[i][0].replace(/\((\d+)((?: albums?)?\)\s*)$/, (_, n, end) => '(' + Math.max(0, n - fewer[i]) + end);
    if (now !== rows[i][0]) sheet.getRange(Number(i) + 1, 1).setValue(now);
  });
  gone.reverse().forEach(i => sheet.deleteRow(i + 1));  // from the bottom, so row numbers stay right
  SpreadsheetApp.flush();
  return gone.length;
}

function passcode_() {
  return (PropertiesService.getScriptProperties().getProperty('PASSCODE') || '').trim();
}

function reply_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
