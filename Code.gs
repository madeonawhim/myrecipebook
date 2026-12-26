/**
 * Recipe box backend (Google Apps Script)
 *
 * Paste this into Extensions > Apps Script in your recipe Google Sheet,
 * then deploy as a web app:
 *   Execute as: Me
 *   Who has access: Anyone
 *
 * The script creates a "Recipes" tab with the right headers the first time it runs.
 */

// Only the owner can add, edit or delete recipes and photos. Everyone else can only read
// (and tap hearts). The site asks for this passcode on the "Owner login" page. Change it to your own.
const OWNER_PASSCODE = '01031983';
const SHEET_NAME = 'Recipes';
const HEADERS = ['id', 'title', 'tags', 'servings', 'prepMin', 'cookMin', 'ingredients', 'steps', 'notes', 'addedBy', 'favorite', 'updated', 'prepared', 'photos', 'favoritedBy', 'basedOn', 'meal', 'mood'];
const OWNER_ACTIONS = ['save', 'delete', 'uploadPhoto', 'deletePhoto', 'checkOwner'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getRange(1, HEADERS.length).getValue() !== HEADERS[HEADERS.length - 1]) {
    // an older sheet without the newest column: add the missing header cells
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return vals
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      const o = {};
      HEADERS.forEach(function (h, i) {
        const v = r[i];
        if (v instanceof Date) o[h] = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        else o[h] = String(v == null ? '' : v);
      });
      return o;
    });
}

function save_(rec) {
  if (!rec || !String(rec.title || '').trim()) throw new Error('missing_title');
  const sh = sheet_();
  const last = sh.getLastRow();
  const ids = last > 1
    ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); })
    : [];
  let id = String(rec.id || '');
  const idx = id ? ids.indexOf(id) : -1;
  if (!id) id = 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);

  const clean = function (v, max) { return String(v == null ? '' : v).slice(0, max); };
  const row = [
    id,
    clean(rec.title, 200),
    clean(rec.tags, 300),
    clean(rec.servings, 40),
    clean(rec.prepMin, 10),
    clean(rec.cookMin, 10),
    clean(rec.ingredients, 10000),
    clean(rec.steps, 20000),
    clean(rec.notes, 5000),
    clean(rec.addedBy, 60),
    String(rec.favorite) === 'true' ? 'true' : 'false',
    new Date().toISOString(),
    clean(rec.prepared, 600), // comma-separated list of YYYY-MM-DD dates
    clean(rec.photos, 400), // comma-separated Google Drive file ids
    '', // favoritedBy: only changed by the 'favorite' action
    clean(rec.basedOn, 1500), // links or text, one per line
    clean(rec.meal, 80), // comma-separated: breakfast, lunch, dinner, snack, dessert (used by the spin)
    clean(rec.mood, 80) // comma-separated: cozy, fresh, spicy, sweet, quick (used by the spin)
  ];

  const rowNum = idx === -1 ? Math.max(last, 1) + 1 : idx + 2;
  const photosCol = HEADERS.indexOf('photos') + 1;
  const oldPhotos = idx === -1 ? '' : sh.getRange(rowNum, photosCol).getValue();
  if (idx !== -1) {
    // keep who has favorited it, and the old shared favorite flag, exactly as they are in the sheet
    const favCol = HEADERS.indexOf('favoritedBy');
    const oldRow = sh.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0];
    row[favCol] = String(oldRow[favCol] == null ? '' : oldRow[favCol]);
    row[HEADERS.indexOf('favorite')] = String(oldRow[HEADERS.indexOf('favorite')] == null ? 'false' : oldRow[HEADERS.indexOf('favorite')]);
  }
  const range = sh.getRange(rowNum, 1, 1, HEADERS.length);
  range.setNumberFormat('@'); // store everything as plain text so nothing is treated as a formula
  range.setValues([row]);
  // photos that were taken off the recipe go to the Drive trash
  const keep = ids_(row[photosCol - 1]);
  ids_(oldPhotos).forEach(function (pid) { if (keep.indexOf(pid) === -1) trashPhoto_(pid); });
  return id;
}

function remove_(id) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const idx = ids.indexOf(String(id));
  if (idx !== -1) {
    ids_(sh.getRange(idx + 2, HEADERS.indexOf('photos') + 1).getValue()).forEach(trashPhoto_);
    sh.deleteRow(idx + 2);
  }
}

// add or remove one person's name in a recipe's favoritedBy cell
function favorite_(id, name, on) {
  const nm = String(name == null ? '' : name).replace(/[,;|]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 40);
  if (!nm) throw new Error('missing_name');
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) throw new Error('not_found');
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const idx = ids.indexOf(String(id));
  if (idx === -1) throw new Error('not_found');
  const cell = sh.getRange(idx + 2, HEADERS.indexOf('favoritedBy') + 1);
  let list = String(cell.getValue() || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean);
  list = list.filter(function (x) { return x.toLowerCase() !== nm.toLowerCase(); });
  if (on) list.push(nm);
  cell.setNumberFormat('@');
  cell.setValue(list.join(', ').slice(0, 600));
}

/* ---------- photos (stored in a Google Drive folder) ---------- */

function ids_(s) {
  return String(s == null ? '' : s).split(/[,;\s]+/).filter(function (x) { return /^[\w-]{10,}$/.test(x); });
}

function photoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('PHOTO_FOLDER');
  if (saved) { try { return DriveApp.getFolderById(saved); } catch (e) {} }
  const f = DriveApp.createFolder('Nom Nom Nom photos');
  props.setProperty('PHOTO_FOLDER', f.getId());
  return f;
}

function uploadPhoto_(b64, mime) {
  if (!/^image\/(jpeg|png|webp)$/.test(String(mime || ''))) throw new Error('bad_photo_type');
  if (!b64 || String(b64).length > 5000000) throw new Error('photo_too_big');
  const ext = mime === 'image/png' ? 'png' : (mime === 'image/webp' ? 'webp' : 'jpg');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, 'recipe-' + Date.now() + '.' + ext);
  const file = photoFolder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}

// only ever trashes files that sit inside the photos folder
function trashPhoto_(id) {
  try {
    const file = DriveApp.getFileById(id);
    const folderId = photoFolder_().getId();
    const parents = file.getParents();
    while (parents.hasNext()) {
      if (parents.next().getId() === folderId) { file.setTrashed(true); return; }
    }
  } catch (e) {}
}

/** Run this once from the editor to give the script permission to use Google Drive for photos. */
function authorizeDrive() {
  Logger.log('Photos folder: ' + photoFolder_().getUrl());
}

function doGet() {
  return ContentService.createTextOutput('Recipe box backend is running.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const req = JSON.parse(e.postData.contents);

    // everything that changes recipes or photos needs the owner passcode
    if (OWNER_ACTIONS.indexOf(req.action) !== -1 && String(req.passcode == null ? '' : req.passcode) !== OWNER_PASSCODE) {
      Utilities.sleep(1500); // slows down anyone guessing
      return json_({ ok: false, error: 'not_owner' });
    }

    switch (req.action) {
      case 'checkOwner':
        return json_({ ok: true });
      case 'list':
        return json_({ ok: true, recipes: readAll_() });
      case 'save': {
        const savedId = save_(req.recipe);
        return json_({ ok: true, savedId: savedId, recipes: readAll_() });
      }
      case 'favorite':
        favorite_(req.id, req.name, req.on === true || req.on === 'true');
        return json_({ ok: true, recipes: readAll_() });
      case 'uploadPhoto':
        return json_({ ok: true, fileId: uploadPhoto_(req.data, req.mime) });
      case 'deletePhoto':
        trashPhoto_(String(req.fileId || ''));
        return json_({ ok: true });
      case 'delete':
        remove_(req.id);
        return json_({ ok: true, recipes: readAll_() });
      default:
        return json_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
