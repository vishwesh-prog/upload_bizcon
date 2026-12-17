// BizCon 2026 upload backend (Google Apps Script)
const FOLDERS = { deck: '1j4blj50A61xKMy639Z8VMsNKmVrQhS5O', video: '1e7ftNfCaIHdCwEOpcAUPvAZLygwGmpx3' };
const RULES = { deck: { ext: /\.pptx?$/i, mb: 50 }, video: { ext: /\.(mp4|mov)$/i, mb: 200 } };

// Run this once from the editor to grant Drive access.
function authorize() {
  // DriveApp.createFile(blob)  <- keeps full Drive permission in the consent screen
  Object.values(FOLDERS).forEach(id => Logger.log(DriveApp.getFolderById(id).getName()));
  UrlFetchApp.fetch('https://www.google.com');
}

function doPost(e) {
  let result;
  try {
    const d = JSON.parse(e.postData.contents);
    result = d.action === 'start' ? start(d) : chunk(d);
  } catch (err) {
    result = { error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function start(d) {
  const rule = RULES[d.kind];
  const clean = s => String(s || '').replace(/[^\p{L}\p{M}\p{N} _.-]/gu, '').trim().slice(0, 60);
  const team = clean(d.team), leader = clean(d.leader);
  if (!rule || !team || !leader) throw new Error('Team name and leader name are required.');
  const ext = String(d.fileName).match(rule.ext);
  if (!ext || !(d.size > 0 && d.size <= rule.mb * 1048576)) throw new Error('File type or size is not allowed.');
  const stamp = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MM HH.mm');
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Length': String(d.size) },
    payload: JSON.stringify({ name: `${team} - ${leader} - ${stamp}${ext[0].toLowerCase()}`, parents: [FOLDERS[d.kind]] })
  });
  const h = res.getHeaders(), id = Utilities.getUuid();
  CacheService.getScriptCache().put(id, JSON.stringify({ url: h.Location || h.location, size: d.size }), 21600);
  return { id };
}

function chunk(d) {
  const saved = CacheService.getScriptCache().get(d.id);
  if (!saved) throw new Error('Upload expired. Please submit again.');
  const s = JSON.parse(saved), bytes = Utilities.base64Decode(d.data);
  const res = UrlFetchApp.fetch(s.url, {
    method: 'put',
    contentType: 'application/octet-stream',
    headers: { 'Content-Range': `bytes ${d.offset}-${d.offset + bytes.length - 1}/${s.size}` },
    payload: bytes,
    muteHttpExceptions: true,
    followRedirects: false
  });
  if (![200, 201, 308].includes(res.getResponseCode())) throw new Error('Drive rejected the upload.');
  return { ok: true };
}
