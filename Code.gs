// BizCon 2026 upload backend (Google Apps Script)
const FOLDERS = { deck: '1j4blj50A61xKMy639Z8VMsNKmVrQhS5O', video: '1e7ftNfCaIHdCwEOpcAUPvAZLygwGmpx3' };
const RULES = { deck: { ext: /\.pptx?$/i, mb: 50 }, video: { ext: /\.(mp4|mov)$/i, mb: 200 } };

// Run this ONCE from the editor: grants access and creates the "BizCon 2026 Submissions" sheet.
function authorize() {
  // DriveApp.createFile(blob)  <- keeps full Drive permission in the consent screen
  Object.values(FOLDERS).forEach(id => Logger.log(DriveApp.getFolderById(id).getName()));
  UrlFetchApp.fetch('https://www.google.com');
  Logger.log('Sheet: ' + sheet().getParent().getUrl());
}

function sheet() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('sheet');
  if (!id) {
    const ss = SpreadsheetApp.create('BizCon 2026 Submissions');
    ss.getSheets()[0].appendRow(['No.', 'Time', 'Idea', 'Team', 'Leader', 'Type', 'File name', 'Link']);
    id = ss.getId();
    props.setProperty('sheet', id);
  }
  return SpreadsheetApp.openById(id).getSheets()[0];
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

const clean = s => String(s || '').replace(/[^\p{L}\p{M}\p{N} .-]/gu, '').replace(/\s+/g, ' ').replace(/^[ .-]+/, '').trim().slice(0, 60);

// Same idea + leader always gets the same number, so deck and video match and retries do not skip numbers.
function numberFor(idea, leader) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, (idea + '|' + leader).toLowerCase())
      .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
    let n = props.getProperty('n:' + hash);
    if (!n) {
      n = String(Number(props.getProperty('counter') || 0) + 1);
      props.setProperty('counter', n);
      props.setProperty('n:' + hash, n);
    }
    return Number(n);
  } finally {
    lock.releaseLock();
  }
}

function start(d) {
  const rule = RULES[d.kind];
  const idea = clean(d.idea), team = clean(d.team), leader = clean(d.leader);
  if (!rule || !idea || !team || !leader) throw new Error('Idea name, team name and leader name are required.');
  const ext = String(d.fileName).match(rule.ext);
  if (!ext || !(d.size > 0 && d.size <= rule.mb * 1048576)) throw new Error('File type or size is not allowed.');
  const n = numberFor(idea, leader);
  const name = ('000' + n).slice(-3) + '_' + idea + '_' + leader + ext[0].toLowerCase();
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Length': String(d.size) },
    payload: JSON.stringify({ name: name, parents: [FOLDERS[d.kind]] })
  });
  const h = res.getHeaders(), id = Utilities.getUuid();
  CacheService.getScriptCache().put(id, JSON.stringify({
    url: h.Location || h.location, size: d.size, row: [n, new Date(), idea, team, leader, d.kind, name]
  }), 21600);
  return { id, number: n };
}

function chunk(d) {
  const saved = CacheService.getScriptCache().get(d.id);
  if (!saved) throw new Error('Upload expired. Please submit again.');
  const s = JSON.parse(saved), bytes = Utilities.base64Decode(d.data);
  const res = UrlFetchApp.fetch(s.url, {
    method: 'put',
    contentType: 'application/octet-stream',
    headers: { 'Content-Range': 'bytes ' + d.offset + '-' + (d.offset + bytes.length - 1) + '/' + s.size },
    payload: bytes,
    muteHttpExceptions: true,
    followRedirects: false
  });
  const code = res.getResponseCode();
  if (![200, 201, 308].includes(code)) throw new Error('Drive rejected the upload.');
  if (code !== 308) {
    const fileId = JSON.parse(res.getContentText()).id;
    sheet().appendRow(s.row.concat('https://drive.google.com/file/d/' + fileId + '/view'));
    CacheService.getScriptCache().remove(d.id);
  }
  return { ok: true };
}
