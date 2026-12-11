/**
 * Reviews backend for chaitanya-astrologer.vercel.app
 * Sheet columns: Date | Name | Country | Rating | Review | Show | State
 * To hide a review from the website, untick its "Show" checkbox.
 */
const SHEET_NAME = 'Reviews';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Date', 'Name', 'Country', 'Rating', 'Review', 'Show', 'State']);
    sh.setFrozenRows(1);
    sh.getRange('A1:G1').setFontWeight('bold');
  }
  if (sh.getRange(1, 3).getValue() !== 'Country') sh.getRange(1, 3).setValue('Country');
  if (sh.getRange(1, 7).getValue() !== 'State') sh.getRange(1, 7).setValue('State').setFontWeight('bold');
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Stops a review starting with = + - @ from being treated as a formula
function clean_(v, max) {
  v = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const reviews = rows
    .filter(r => r[1] && r[4] && r[5] !== false)
    .map(r => ({
      date: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      name: String(r[1]).replace(/^'/, ''),
      country: String(r[2]).replace(/^'/, ''),
      rating: Number(r[3]) || 5,
      review: String(r[4]).replace(/^'/, ''),
      state: String(r[6] || '').replace(/^'/, '')
    }))
    .reverse();
  return json_({ ok: true, reviews: reviews });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request' }); }
  if (d.website) return json_({ ok: true });            // spam-bot trap
  const name = clean_(d.name, 60), state = clean_(d.state, 60), country = clean_(d.country, 60), review = clean_(d.review, 1000);
  const rating = Math.min(5, Math.max(1, parseInt(d.rating, 10) || 0));
  if (name.length < 2 || state.length < 2 || country.length < 2 || review.length < 5 || !rating) return json_({ ok: false, error: 'Please fill your name, country, state and review' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    sh.appendRow([new Date(), name, country, rating, review, true, state]);
    sh.getRange(sh.getLastRow(), 6).insertCheckboxes().setValue(true);
  } finally { lock.releaseLock(); }
  return json_({ ok: true });
}
