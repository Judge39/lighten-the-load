/**
 * Moving Inventory: Google Apps Script backend.
 * Bind this script to a Google Sheet (Extensions > Apps Script), then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Only myself).
 */

const SHEET_NAME = 'Items';
const PHOTO_FOLDER = 'Moving Inventory Photos';
const HEADERS = [
  'ID', 'Item', 'Room', 'Category', 'Qty', 'Value each', 'Total value',
  'Decision', 'Owner', 'Status', 'Notes', 'Photo', 'Created', 'Updated'
];
// Field name used by the web app for each column, in the same order.
const FIELDS = [
  'id', 'name', 'room', 'category', 'qty', 'value', 'total',
  'decision', 'owner', 'status', 'notes', 'photo', 'created', 'updated'
];
const DEFAULT_ROOMS = [
  'Living room', 'Kitchen', 'Dining', 'Main bedroom', 'Bedroom 2', 'Office',
  'Bathroom', 'Laundry', 'Garage', 'Shed 1', 'Shed 2', 'Shed 3'
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Moving Inventory')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** Run once from the editor to create the sheet and authorise the script. */
function setup() {
  getSheet_();
  getPhotoFolder_();
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME, 0);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('F:G').setNumberFormat('$#,##0.00');
    sh.getRange('M:N').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return sh;
}

function getPhotoFolder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

function rowToItem_(row) {
  const item = {};
  FIELDS.forEach((f, i) => {
    const v = row[i];
    item[f] = v instanceof Date ? v.toISOString() : v;
  });
  item.qty = Number(item.qty) || 1;
  item.value = Number(item.value) || 0;
  item.total = Number(item.total) || item.qty * item.value;
  return item;
}

/** Everything the app needs on load. */
function getData() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  const items = last < 2 ? [] :
    sh.getRange(2, 1, last - 1, HEADERS.length).getValues()
      .filter(r => r[0] !== '')
      .map(rowToItem_);
  const rooms = DEFAULT_ROOMS.slice();
  items.forEach(i => { if (i.room && rooms.indexOf(i.room) < 0) rooms.push(i.room); });
  return { items: items, rooms: rooms };
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function savePhoto_(dataUrl, name) {
  const m = /^data:(image\/[\w+.-]+);base64,(.+)$/.exec(dataUrl);
  if (!m) throw new Error('Photo was not a valid image');
  const safe = String(name || 'item').replace(/[^\w\- ]+/g, '').slice(0, 40) || 'item';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1],
    safe + ' ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '.jpg');
  return getPhotoFolder_().createFile(blob).getUrl();
}

/**
 * Create or update one item. `item.id` set = update, otherwise create.
 * `item.photoData` (data URL) is saved to Drive; `item.clientId` lets the app
 * retry safely without creating duplicates.
 */
function saveItem(item) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const now = new Date();
    let id = item.id || item.clientId || Utilities.getUuid().slice(0, 8);
    let rowNum = findRow_(sh, id);
    let existing = null;
    if (rowNum > 0) existing = rowToItem_(sh.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0]);

    let photo = existing ? existing.photo : '';
    if (item.photoData) photo = savePhoto_(item.photoData, item.name);
    else if (item.removePhoto) photo = '';

    if (rowNum < 0) rowNum = sh.getLastRow() + 1;
    const qty = Math.max(1, Number(item.qty) || 1);
    const value = Math.max(0, Number(item.value) || 0);
    const row = [
      id,
      String(item.name || '').trim(),
      String(item.room || '').trim(),
      item.category || '',
      qty,
      value,
      '=E' + rowNum + '*F' + rowNum,
      item.decision || 'Undecided',
      item.owner || 'Mine',
      item.status || 'To do',
      item.notes || '',
      photo,
      existing ? new Date(existing.created) : now,
      now
    ];
    sh.getRange(rowNum, 1, 1, HEADERS.length).setValues([row]);
    SpreadsheetApp.flush();
    return rowToItem_(sh.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0]);
  } finally {
    lock.releaseLock();
  }
}

/** Quick field change from the list, e.g. status or decision. */
function updateField(id, field, value) {
  const allowed = { decision: 8, owner: 9, status: 10, room: 3 };
  if (!allowed[field]) throw new Error('Field not editable: ' + field);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const r = findRow_(sh, id);
    if (r < 0) throw new Error('Item not found');
    sh.getRange(r, allowed[field]).setValue(value);
    sh.getRange(r, 14).setValue(new Date());
    return rowToItem_(sh.getRange(r, 1, 1, HEADERS.length).getValues()[0]);
  } finally {
    lock.releaseLock();
  }
}

function deleteItem(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const r = findRow_(sh, id);
    if (r > 0) sh.deleteRow(r); // Sheets shifts the Total formulas below automatically.
    return true;
  } finally {
    lock.releaseLock();
  }
}
