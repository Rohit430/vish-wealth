/**
 * VishWealth — Family Finance Manager Google Sheets API (Code.gs)
 *
 * Tabs auto-created: Accounts, FDs, Investments, Transactions, Config, Backup_New, Backup_Old, Backup_Old_Old
 * Setup: Extensions -> Apps Script -> Paste this -> Save -> Deploy -> New deployment (Web app, Anyone)
 */

var SCHEMA = {
  Accounts: ['id', 'name', 'kind', 'owner', 'balance', 'categoryId', 'note', 'updatedAt'],
  FDs: ['id', 'bank', 'purpose', 'owner', 'principal', 'withdrawn', 'rate', 'startDate', 'maturityDate', 'maturityAmount', 'renewMonths', 'autoRenew', 'status', 'categoryId', 'note', 'receipts', 'createdAt'],
  Investments: ['id', 'name', 'category', 'owner', 'categoryId', 'invested', 'currentValue', 'date', 'note', 'updatedAt'],
  Transactions: ['id', 'date', 'kind', 'targetId', 'targetType', 'fromLabel', 'toLabel', 'categoryId', 'amount', 'mode', 'purpose', 'note', 'extRef', 'createdAt']
};

var NUMERIC_FIELDS = { balance: true, principal: true, withdrawn: true, rate: true, maturityAmount: true, renewMonths: true, invested: true, currentValue: true, amount: true };
var CACHE_KEY_PREFIX = 'vw_state_v3_';
var CACHE_TTL_SEC = 21600;
var CACHE_CHUNK_CHARS = 30000;

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  if (p.action === 'flipkartPrice') {
    return jsonOut_(fetchFlipkartPrice_(p.pid || 'CONEARGTTX8K9B46', p.url || ''));
  }
  if (p.action === 'fdReceiptData' && p.fileId) {
    return jsonOut_(getFdReceiptDataFromDrive_(p.fileId));
  }
  var lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (_) {}
  try {
    var cached = getCachedState_();
    if (cached) {
      return jsonOut_(cached);
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var payload = {
      status: 'ok',
      accounts: readSheet_(ss, 'Accounts', SCHEMA.Accounts),
      fds: readSheet_(ss, 'FDs', SCHEMA.FDs),
      investments: readSheet_(ss, 'Investments', SCHEMA.Investments),
      transactions: readSheet_(ss, 'Transactions', SCHEMA.Transactions),
      meta: readMetaConfig_(ss)
    };
    putCachedState_(payload);
    return jsonOut_(payload);
  } catch (err) {
    return jsonOut_({ status: 'error', message: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); } catch (_) {}
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var data = JSON.parse(raw);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (data && data.action === 'getBackups') {
      return jsonOut_({ status: 'ok', backups: readBackups_(ss) });
    }
    if (data && data.action === 'uploadFdReceipt') {
      return jsonOut_(uploadFdReceiptToDrive_(data));
    }
    if (data && data.action === 'deleteFdReceipt') {
      return jsonOut_(deleteFdReceiptFromDrive_(data.fileId));
    }

    var snapshot = {
      accounts: Array.isArray(data.accounts) ? data.accounts : [],
      fds: Array.isArray(data.fds) ? data.fds : [],
      investments: Array.isArray(data.investments) ? data.investments : [],
      transactions: Array.isArray(data.transactions) ? data.transactions : [],
      meta: (data.meta && typeof data.meta === 'object') ? data.meta : {}
    };

    rotateBackups_(ss, snapshot);
    writeSheet_(ss, 'Accounts', SCHEMA.Accounts, snapshot.accounts);
    writeSheet_(ss, 'FDs', SCHEMA.FDs, snapshot.fds);
    writeSheet_(ss, 'Investments', SCHEMA.Investments, snapshot.investments);
    writeSheet_(ss, 'Transactions', SCHEMA.Transactions, snapshot.transactions);
    writeMetaConfig_(ss, snapshot.meta);

    var out = {
      status: 'ok',
      accounts: snapshot.accounts,
      fds: snapshot.fds,
      investments: snapshot.investments,
      transactions: snapshot.transactions,
      meta: snapshot.meta
    };
    putCachedState_(out);
    return jsonOut_({ status: 'ok' });
  } catch (err) {
    return jsonOut_({ status: 'error', message: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function readSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) return [];
  var vals = sh.getDataRange().getValues();
  if (!vals || vals.length < 2) return [];
  var cols = vals[0].map(function (c) { return String(c || '').trim(); });
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var rows = [];
  for (var i = 1; i < vals.length; i++) {
    var rowArr = vals[i];
    var hasAny = false;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      var key = headers[j];
      var ci = cols.indexOf(key);
      var raw = ci >= 0 ? rowArr[ci] : '';
      if (raw !== '' && raw !== null && raw !== undefined) hasAny = true;
      if (NUMERIC_FIELDS[key]) {
        obj[key] = Number(raw) || 0;
      } else if (raw instanceof Date) {
        obj[key] = Utilities.formatDate(raw, tz, 'yyyy-MM-dd');
      } else {
        obj[key] = raw === null || raw === undefined ? '' : String(raw);
      }
    }
    if (hasAny) rows.push(obj);
  }
  return rows;
}

function writeSheet_(ss, name, headers, rows) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  var out = [headers];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i] || {};
    var line = [];
    for (var j = 0; j < headers.length; j++) {
      var k = headers[j];
      var v = r[k];
      if (NUMERIC_FIELDS[k]) line.push(Number(v) || 0);
      else if (v && typeof v === 'object') line.push(JSON.stringify(v));
      else line.push(v === undefined || v === null ? '' : String(v));
    }
    out.push(line);
  }
  if (out.length > 0) {
    var range = sh.getRange(1, 1, out.length, headers.length);
    for (var c = 0; c < headers.length; c++) {
      if (!NUMERIC_FIELDS[headers[c]]) {
        sh.getRange(1, c + 1, out.length, 1).setNumberFormat('@');
      }
    }
    range.setValues(out);
  }
}

function readMetaConfig_(ss) {
  var sh = ss.getSheetByName('Config');
  if (!sh) return {};
  var vals = sh.getDataRange().getValues();
  var meta = {};
  for (var i = 0; i < vals.length; i++) {
    var k = String(vals[i][0] || '').trim();
    var v = String(vals[i][1] || '');
    if (!k) continue;
    try { meta[k] = JSON.parse(v); } catch (_) { meta[k] = v; }
  }
  return meta;
}

function writeMetaConfig_(ss, meta) {
  var sh = ss.getSheetByName('Config') || ss.insertSheet('Config');
  sh.clearContents();
  var keys = Object.keys(meta || {});
  if (keys.length === 0) return;
  var rows = keys.map(function (k) {
    return [String(k), typeof meta[k] === 'string' ? meta[k] : JSON.stringify(meta[k])];
  });
  sh.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
}

function rotateBackups_(ss, nextSnapshot) {
  var cur = readSheetRawJson_(ss, 'Backup_New');
  var old1 = readSheetRawJson_(ss, 'Backup_Old');
  if (old1) writeSheetRawJson_(ss, 'Backup_Old_Old', old1);
  if (cur) writeSheetRawJson_(ss, 'Backup_Old', cur);
  writeSheetRawJson_(ss, 'Backup_New', JSON.stringify(nextSnapshot));
}

function readBackups_(ss) {
  return {
    latest: readSheetRawJson_(ss, 'Backup_New'),
    old: readSheetRawJson_(ss, 'Backup_Old'),
    oldOld: readSheetRawJson_(ss, 'Backup_Old_Old')
  };
}

function readSheetRawJson_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) return '';
  var vals = sh.getDataRange().getValues();
  if (!vals || vals.length === 0) return '';
  var out = '';
  for (var i = 0; i < vals.length; i++) {
    out += String(vals[i][0] || '');
  }
  return out;
}

function writeSheetRawJson_(ss, name, jsonStr) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  var s = String(jsonStr || '');
  if (!s) return;
  var chunks = [];
  for (var i = 0; i < s.length; i += 45000) {
    chunks.push([s.slice(i, i + 45000)]);
  }
  sh.getRange(1, 1, chunks.length, 1).setNumberFormat('@').setValues(chunks);
}

function getCachedState_() {
  try {
    var cache = CacheService.getScriptCache();
    var countStr = cache.get(CACHE_KEY_PREFIX + 'n');
    if (!countStr) return null;
    var n = Number(countStr) || 0;
    if (n <= 0) return null;
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(CACHE_KEY_PREFIX + i);
    var map = cache.getAll(keys);
    var joined = '';
    for (var j = 0; j < n; j++) {
      if (!map[keys[j]]) return null;
      joined += map[keys[j]];
    }
    return JSON.parse(joined);
  } catch (_) { return null; }
}

function putCachedState_(obj) {
  try {
    var cache = CacheService.getScriptCache();
    var s = JSON.stringify(obj);
    var parts = {};
    var n = 0;
    for (var i = 0; i < s.length; i += CACHE_CHUNK_CHARS) {
      parts[CACHE_KEY_PREFIX + n] = s.slice(i, i + CACHE_CHUNK_CHARS);
      n++;
    }
    parts[CACHE_KEY_PREFIX + 'n'] = String(n);
    cache.putAll(parts, CACHE_TTL_SEC);
  } catch (_) {}
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function uploadFdReceiptToDrive_(data) {
  try {
    var b64 = String((data && data.base64) || '');
    if (!b64) return { status: 'error', message: 'Missing file data' };
    var root = getOrCreateSubFolder_(DriveApp.getRootFolder(), 'VishWealth');
    var recRoot = getOrCreateSubFolder_(root, 'FD Receipts');
    var ownerName = sanitizeDriveName_(data.owner || 'Family') || 'Family';
    var ownerFolder = getOrCreateSubFolder_(recRoot, ownerName);

    var origName = String(data.fileName || 'receipt.jpg');
    var extMatch = origName.match(/\.([a-zA-Z0-9]{2,5})$/);
    var ext = extMatch ? extMatch[1].toLowerCase() : 'jpg';
    var bankPart = sanitizeDriveName_(data.bank || 'FD') || 'FD';
    var datePart = sanitizeDriveName_(data.startDate || Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd'));
    var amtPart = Math.round(Number(data.principal) || 0);
    var suffix = Utilities.getUuid().slice(0, 4);
    var cleanName = bankPart + '_' + datePart + '_Rs' + amtPart + '_' + suffix + '.' + ext;

    var bytes = Utilities.base64Decode(b64);
    var blob = Utilities.newBlob(bytes, String(data.mimeType || 'image/jpeg'), cleanName);
    var file = ownerFolder.createFile(blob);
    return {
      status: 'ok',
      fileId: file.getId(),
      name: file.getName(),
      url: 'https://drive.google.com/file/d/' + file.getId() + '/view',
      folderPath: 'VishWealth / FD Receipts / ' + ownerName,
      uploadedAt: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd')
    };
  } catch (err) {
    return { status: 'error', message: String(err) };
  }
}

function deleteFdReceiptFromDrive_(fileId) {
  try {
    if (!fileId) return { status: 'ok' };
    DriveApp.getFileById(String(fileId)).setTrashed(true);
    return { status: 'ok' };
  } catch (err) {
    return { status: 'error', message: String(err) };
  }
}

function getFdReceiptDataFromDrive_(fileId) {
  try {
    var file = DriveApp.getFileById(String(fileId));
    var blob = file.getBlob();
    return {
      status: 'ok',
      name: file.getName(),
      mimeType: blob.getContentType() || 'image/jpeg',
      base64: Utilities.base64Encode(blob.getBytes())
    };
  } catch (err) {
    return { status: 'error', message: String(err) };
  }
}

function getOrCreateSubFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent.createFolder(name);
}

function sanitizeDriveName_(s) {
  return String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
}

function authorizePermissions() {
  SpreadsheetApp.getActiveSpreadsheet().getName();
  var tmp = DriveApp.getRootFolder().createFolder('_VishWealth_Auth_Check');
  tmp.setTrashed(true);
  return 'Authorized Sheets + Full Drive!';
}

function fetchFlipkartPrice_(pid, rawUrl) {
  try {
    var target = rawUrl || ('https://www.flipkart.com/p/itm?pid=' + encodeURIComponent(pid || 'CONEARGTTX8K9B46'));
    var res = UrlFetchApp.fetch(target, {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36' }
    });
    if (res.getResponseCode() !== 200) return { status: 'error', code: res.getResponseCode() };
    var html = res.getContentText();
    var m = html.match(/"offers"\s*:\s*\{[^}]*"price"\s*:\s*(\d+)/);
    if (m && Number(m[1]) > 0) return { status: 'ok', price: Number(m[1]), source: 'flipkart' };
    return { status: 'error', message: 'Price not found' };
  } catch (err) {
    return { status: 'error', message: String(err) };
  }
}
