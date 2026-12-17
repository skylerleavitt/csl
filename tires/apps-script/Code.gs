/**
 * CSL Ford Tire Storage — backend for https://skylerleavitt.github.io/csl/tires/
 * Works on the "TIRE STORAGE" Google Sheet (SHEET_ID below). Data lives in the "Tire App" tab;
 * photos go to the "Tire Storage Photos" Drive folder next to the sheet.
 *
 * Deploy: Deploy › New deployment › Web app · Execute as: Me · Who has access: Anyone.
 * After code changes: Deploy › Manage deployments › edit › Version: New version (keeps the URL).
 * Staff PIN: set the first time someone opens the app (stored in Script Properties as PIN).
 */

var TAB = 'Tire App';
var PHOTO_FOLDER = 'Tire Storage Photos';
var COLS = ['ID', 'Status', 'Area', 'Spot', 'Customer', 'Phone', 'Work order', 'Vehicle', 'Tire size',
  'Brand / model', 'Season', 'Qty', 'On rims', 'Tread', 'Notes', 'Photos', 'Stored on', 'Picked up on',
  'Updated', 'Updated by'];
var KEYS = ['id', 'status', 'area', 'spot', 'customer', 'phone', 'wo', 'vehicle', 'size',
  'brand', 'season', 'qty', 'rims', 'tread', 'notes', 'photos', 'storedOn', 'pickedUpOn',
  'updated', 'updatedBy'];

var SHEET_ID = '1c2pCc7KziSLnAbK5XOOfG5dMjmGFLOZuzo-QVS0Ykxg'; // TIRE STORAGE
function book() { return SpreadsheetApp.openById(SHEET_ID); }

function doGet() { return out({ ok: true, app: 'csl-tires' }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents || '{}');
    var props = PropertiesService.getScriptProperties();
    var pin = props.getProperty('PIN');
    if (req.action === 'status') return out({ ok: true, pinSet: !!pin });
    if (req.action === 'setPin') {
      var lock0 = LockService.getScriptLock(); lock0.waitLock(10000);
      try {
        pin = props.getProperty('PIN');
        if (pin && String(req.pin) !== pin) return out({ ok: false, error: 'Wrong PIN' });
        var np = String(req.newPin || '').trim();
        if (!/^[0-9]{4,8}$/.test(np)) return out({ ok: false, error: 'PIN must be 4 to 8 digits' });
        props.setProperty('PIN', np);
        return out({ ok: true });
      } finally { lock0.releaseLock(); }
    }
    if (!pin) return out({ ok: false, error: 'NO_PIN' });
    if (String(req.pin) !== pin) { Utilities.sleep(800); return out({ ok: false, error: 'BAD_PIN' }); }

    if (req.action === 'list') return out({ ok: true, items: readAll(), at: new Date().toISOString() });
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      if (req.action === 'save') return out({ ok: true, item: save(req.item || {}, req.by) });
      if (req.action === 'photo') return out({ ok: true, item: addPhoto(req.id, req.data, req.by) });
      if (req.action === 'delPhoto') return out({ ok: true, item: delPhoto(req.id, req.photo, req.by) });
      if (req.action === 'delete') { del(req.id); return out({ ok: true }); }
    } finally { lock.releaseLock(); }
    return out({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- sheet ---------- */
function sheet() {
  var ss = book();
  var sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB, 0);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#1d3a6b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@'); sh.getRange('G:G').setNumberFormat('@'); sh.getRange('F:F').setNumberFormat('@');
    importOldTabs_(sh);
  }
  return sh;
}

function readAll() {
  var sh = sheet(), n = sh.getLastRow();
  if (n < 2) return [];
  var vals = sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues();
  return vals.filter(function (r) { return r[0]; }).map(rowToItem);
}

function rowToItem(r) {
  var o = {};
  KEYS.forEach(function (k, i) { o[k] = r[i]; });
  o.photos = o.photos ? o.photos.split(/\s*,\s*/).filter(String) : [];
  return o;
}
function itemToRow(o) {
  return KEYS.map(function (k) {
    var v = o[k];
    if (k === 'photos') return (v || []).join(', ');
    return v == null ? '' : String(v);
  });
}
function findRow(sh, id) {
  var n = sh.getLastRow();
  if (n < 2) return -1;
  var ids = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (var i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return -1;
}
function today() { return Utilities.formatDate(new Date(), 'America/Edmonton', 'yyyy-MM-dd'); }
function stamp() { return Utilities.formatDate(new Date(), 'America/Edmonton', 'yyyy-MM-dd HH:mm'); }
function cleanBy(by) { return String(by || '').slice(0, 40); }

function save(item, by) {
  var sh = sheet();
  var editable = ['status', 'area', 'spot', 'customer', 'phone', 'wo', 'vehicle', 'size', 'brand', 'season',
    'qty', 'rims', 'tread', 'notes', 'storedOn', 'pickedUpOn'];
  var cur, row = item.id ? findRow(sh, item.id) : -1;
  if (row > 0) {
    cur = rowToItem(sh.getRange(row, 1, 1, COLS.length).getDisplayValues()[0]);
  } else {
    cur = { id: 'T' + Date.now().toString(36).toUpperCase(), status: 'Stored', photos: [], storedOn: today() };
  }
  editable.forEach(function (k) { if (k in item) cur[k] = String(item[k] == null ? '' : item[k]).slice(0, 500); });
  if (cur.status === 'Picked up' && !cur.pickedUpOn) cur.pickedUpOn = today();
  if (cur.status === 'Stored') cur.pickedUpOn = '';
  cur.updated = stamp(); cur.updatedBy = cleanBy(by);
  if (row > 0) sh.getRange(row, 1, 1, COLS.length).setValues([itemToRow(cur)]);
  else sh.appendRow(itemToRow(cur));
  return cur;
}

function del(id) {
  var sh = sheet(), row = findRow(sh, id);
  if (row > 0) sh.deleteRow(row);
}

/* ---------- photos ---------- */
function photoFolder() {
  var props = PropertiesService.getScriptProperties();
  var fid = props.getProperty('PHOTO_FOLDER_ID');
  if (fid) { try { return DriveApp.getFolderById(fid); } catch (e) { } }
  var file = DriveApp.getFileById(book().getId());
  var parents = file.getParents();
  var parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var f = parent.createFolder(PHOTO_FOLDER);
  props.setProperty('PHOTO_FOLDER_ID', f.getId());
  return f;
}

function addPhoto(id, dataUrl, by) {
  var sh = sheet(), row = findRow(sh, id);
  if (row < 0) throw new Error('Tire record not found');
  var m = /^data:(image\/[a-z]+);base64,(.+)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('Not a picture');
  var bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 8 * 1024 * 1024) throw new Error('Picture too big');
  var cur = rowToItem(sh.getRange(row, 1, 1, COLS.length).getDisplayValues()[0]);
  var name = id + ' ' + (cur.customer || 'tire') + ' ' + stamp().replace(/[: ]/g, '-') + '.jpg';
  var f = photoFolder().createFile(Utilities.newBlob(bytes, m[1], name));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  cur.photos.push(f.getId());
  cur.updated = stamp(); cur.updatedBy = cleanBy(by);
  sh.getRange(row, 1, 1, COLS.length).setValues([itemToRow(cur)]);
  return cur;
}

function delPhoto(id, photoId, by) {
  var sh = sheet(), row = findRow(sh, id);
  if (row < 0) throw new Error('Tire record not found');
  var cur = rowToItem(sh.getRange(row, 1, 1, COLS.length).getDisplayValues()[0]);
  if (cur.photos.indexOf(photoId) < 0) return cur;
  cur.photos = cur.photos.filter(function (p) { return p !== photoId; });
  try { DriveApp.getFileById(photoId).setTrashed(true); } catch (e) { }
  cur.updated = stamp(); cur.updatedBy = cleanBy(by);
  sh.getRange(row, 1, 1, COLS.length).setValues([itemToRow(cur)]);
  return cur;
}

/* ---------- one-time import from the current tabs ---------- */
function importOldTabs_(sh) {
  var ss = book(), rows = [], n = 0;
  ss.getSheets().forEach(function (s) {
    var name = s.getName();
    var isSeaCan = /^sea can 09\/2026/i.test(name);
    var isBay = /^alignment bay\/oil drum area 09\/2026/i.test(name);
    if (!isSeaCan && !isBay) return;
    var v = s.getDataRange().getDisplayValues();
    for (var i = 1; i < v.length; i++) {
      var it = parseOldRow(v[i], isSeaCan);
      if (!it) continue;
      n++;
      it.id = 'T' + (Date.now() + n).toString(36).toUpperCase();
      it.updated = stamp(); it.updatedBy = 'Imported from ' + name;
      rows.push(itemToRow(it));
    }
  });
  if (rows.length) sh.getRange(2, 1, rows.length, COLS.length).setValues(rows);
}

/* Shared with the app's test (tires/import.test.js). Keep in step. */
function parseOldRow(r, isSeaCan) {
  function t(x) { return String(x == null ? '' : x).trim(); }
  var loc = t(r[0]), cust = t(r[1]), wo = t(r[2]).replace(/\.0$/, ''), size = t(r[3]), brand = t(r[4]),
    rims = t(r[5]), veh = t(r[6]), notes = t(r[7]), extra = t(r[8]);
  if (!loc && !cust && !size && !brand) return null;
  if (/^empty$/i.test(cust)) return null;
  if (!cust && !size && !brand && !wo) return null;
  var area = '', spot = '';
  if (isSeaCan) {
    if (/^[A-H][0-9]{1,2}$/i.test(loc)) { area = 'Sea Can'; spot = loc.toUpperCase(); }
    else area = 'Front of Sea Can';
  } else {
    area = /floor/i.test(loc) ? 'Alignment Bay - Floor' : /oil/i.test(loc) ? 'Oil Drum Area' : 'Alignment Bay';
  }
  var status = 'Stored', picked = '';
  var pm = /pick(?:ed)?\s*up\s*([0-9]{1,2})\/([0-9]{1,2})\/([0-9]{4})/i.exec(extra + ' ' + notes);
  if (pm) { status = 'Picked up'; picked = pm[3] + '-' + ('0' + pm[1]).slice(-2) + '-' + ('0' + pm[2]).slice(-2); }
  if (extra) notes = notes ? notes + ' · ' + extra : extra;
  var unit = '';
  if (!isSeaCan && /blood tribe/i.test(cust) && veh && !/^unit/i.test(veh) && /^[A-Z][0-9]$/i.test(veh)) { unit = 'UNIT# ' + veh; veh = ''; }
  if (/^unit/i.test(veh)) { unit = veh.toUpperCase(); veh = ''; }
  if (unit) notes = notes ? unit + ' · ' + notes : unit;
  if (/^apppointment|^appointment/i.test(wo)) { notes = notes ? wo + ' · ' + notes : wo; wo = ''; }
  return {
    status: status, area: area, spot: spot,
    customer: !cust || /^unmarked$/i.test(cust) ? 'UNMARKED' : cust,
    phone: '', wo: wo, vehicle: veh, size: size, brand: brand,
    season: season(brand + ' ' + notes), qty: '4', rims: rimsOf(rims), tread: '', notes: notes,
    photos: [], storedOn: '', pickedUpOn: picked
  };
}
function season(s) {
  s = s.toUpperCase();
  if (/WINTER|X-ICE|BLIZZAK|STUDDED|I-PIKE|ICE GUARD|ICE CONTACT|ICE PRO|ULTRAGRIP/.test(s)) return 'Winter';
  if (/SUMMER/.test(s)) return 'Summer';
  if (/A\/T|ALL TERRAIN|AT2|ENFORCER|DUELLER/.test(s)) return 'All terrain';
  if (/A\/S|ALL SEASON|M\+S/.test(s)) return 'All season';
  return '';
}
function rimsOf(s) {
  var u = s.toUpperCase();
  if (!u) return '';
  if (/^NO/.test(u)) return 'No';
  if (/STEEL/.test(u)) return 'Steel wheels';
  if (/ALUM|ALLOY/.test(u)) return 'Alloy wheels';
  if (/YES/.test(u)) return 'Yes';
  return s;
}
