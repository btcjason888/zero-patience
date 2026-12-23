const SAVE_COLUMNS = [
  'saveId', 'playerId', 'nickname', 'scene', 'checkpoint',
  'patience', 'energy', 'dormChoice', 'titles', 'ending',
  'visitedStalls', 'courtOffer', 'courtShot',
];

// PIN 版。沿用原始 A:M，既有未驗證玩家的資料不會自動轉移。
const PROFILE_COLUMNS = ['playerId', 'nickname', 'verifier', 'failures', 'lockedUntil', 'sessionHash', 'expires'];
const API_VERSION = 4;
const ID = /^[0-9a-f]{32}$/;
const KEY = /^[0-9a-f]{64}$/;

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e.postData || e.postData.contents.length > 16384) return json_({ ok: false, code: 'DATA' });
    const req = JSON.parse(e.postData.contents);
    if (req.version !== API_VERSION) return json_({ ok: false, code: 'VERSION' });
    if (!lock.tryLock(12000)) return json_({ ok: false, code: 'BUSY' });
    const props = PropertiesService.getScriptProperties();
    const book = SpreadsheetApp.openById(props.getProperty('SAVE_SHEET_ID'));
    const saves = saveSheet_(book);
    if (req.action === 'status') return json_({ ok: true, version: API_VERSION });
    const result = handle_(book, saves, props, req);
    SpreadsheetApp.flush();
    return json_({ ok: true, ...result });
  } catch (error) {
    const code = ['DATA','AUTH','PIN','LOCKED','MISSING','DUPLICATE','SETUP'].includes(error.message) ? error.message : 'FAILED';
    return json_({ ok: false, code });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function uuid_() {
  return Utilities.getUuid().replace(/-/g, '').toLowerCase();
}

function sign_(value, key) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(value, key));
}

function matches_(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function rowOf_(sheet, id) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return 0;
  const cell = sheet.getRange(2, 1, count, 1).createTextFinder(id)
    .matchEntireCell(true).matchCase(true).findNext();
  return cell ? cell.getRow() : 0;
}

function profiles_(book) {
  let sheet = book.getSheetByName('Players');
  if (!sheet) {
    sheet = book.insertSheet('Players');
    sheet.getRange(1, 1, 1, PROFILE_COLUMNS.length).setValues([PROFILE_COLUMNS]);
    sheet.setFrozenRows(1);
  }
  const header = sheet.getRange(1, 1, 1, PROFILE_COLUMNS.length).getValues()[0];
  if (!PROFILE_COLUMNS.every((v, i) => header[i] === v)) throw new Error('SETUP');
  return sheet;
}

function verifyPin_(sheet, row, record, proof, key) {
  const now = Date.now();
  if (Number(record[4]) > now) throw new Error('LOCKED');
  if (!matches_(record[2], sign_('pin:' + record[0] + ':' + proof, key))) {
    const failures = Number(record[3]) + 1;
    sheet.getRange(row, 4, 1, 2).setValues([[failures >= 5 ? 0 : failures, failures >= 5 ? now + 300000 : 0]]);
    SpreadsheetApp.flush();
    throw new Error(failures >= 5 ? 'LOCKED' : 'PIN');
  }
  sheet.getRange(row, 4, 1, 2).setValues([[0, 0]]);
}

function handle_(book, saves, props, req) {
  const { action, playerId, proof, token, saveId, save, nickname } = req;
  if (typeof playerId !== 'string' || !ID.test(playerId)) throw new Error('AUTH');
  if (['register','login','delete'].includes(action) &&
      (typeof proof !== 'string' || !KEY.test(proof))) throw new Error('PIN');
  const players = profiles_(book);
  let key = props.getProperty('PIN_SECRET_V4');
  if (!key) {
    if (players.getLastRow() > 1) throw new Error('SETUP');
    key = uuid_() + uuid_();
    props.setProperty('PIN_SECRET_V4', key);
  }
  let row = rowOf_(players, playerId);
  if (action === 'register') {
    if (typeof nickname !== 'string' || !nickname || nickname.length > 24 || nickname.trim() !== nickname ||
        /[\p{Cc}\p{Cf}]/u.test(nickname) || /^[=+@'-]/u.test(nickname.normalize('NFKC'))) throw new Error('DATA');
    const n = saves.getLastRow() - 1;
    if (row || (n > 0 && saves.getRange(2, 2, n, 1).createTextFinder(playerId).matchEntireCell(true).findNext())) {
      throw new Error('DUPLICATE');
    }
    row = players.getLastRow() + 1;
    players.getRange(row, 1, 1, 3).setNumberFormat('@');
    players.getRange(row, 1, 1, 7).setValues([[playerId, nickname, sign_('pin:' + playerId + ':' + proof, key), 0, 0, '', 0]]);
  }
  if (!row) throw new Error('AUTH');
  const account = players.getRange(row, 1, 1, 7).getValues()[0];
  if (action === 'login' || action === 'register') {
    verifyPin_(players, row, account, proof, key);
    const fresh = uuid_() + uuid_();
    const expires = Date.now() + 3600000;
    players.getRange(row, 6, 1, 2).setValues([[sign_('session:' + fresh, key), expires]]);
    return { token: fresh, expires, playerId, nickname: account[1] };
  }
  if (typeof token !== 'string' || !KEY.test(token) || Number(account[6]) <= Date.now() ||
      !matches_(account[5], sign_('session:' + token, key))) throw new Error('AUTH');
  if (action === 'logout') {
    players.getRange(row, 6, 1, 2).setValues([['', 0]]);
    return {};
  }
  if (action === 'list') {
    const n = saves.getLastRow() - 1;
    const rows = n ? saves.getRange(2, 1, n, SAVE_COLUMNS.length).getValues() : [];
    return { saves: rows.filter(r => r[1] === playerId).map(fromRow_).reverse() };
  }
  if (typeof saveId !== 'string' || !ID.test(saveId)) throw new Error('DATA');
  const index = rowOf_(saves, saveId);
  if (action !== 'create') {
    if (!index || saves.getRange(index, 2).getValue() !== playerId) throw new Error('MISSING');
    if (action === 'read') return { save: fromRow_(saves.getRange(index, 1, 1, SAVE_COLUMNS.length).getValues()[0]) };
    if (action === 'delete') {
      verifyPin_(players, row, account, proof, key);
      saves.deleteRow(index);
      return { deleted: saveId };
    }
  } else if (index) throw new Error('DUPLICATE');
  if (!save || !['create','update'].includes(action) || save?.playerId !== playerId ||
      save.nickname !== account[1] || save.courtPreview || !Array.isArray(save.titles) ||
      save.titles.length > 10 || save.titles.some(t => typeof t !== 'string' || t.length > 64) ||
      (save.courtOffer != null && !['towel','water','both'].includes(save.courtOffer)) ||
      (save.courtShot != null && !['player','teammate'].includes(save.courtShot))) throw new Error('DATA');
  validateSave_(action, saveId, save);
  const values = SAVE_COLUMNS.map(k => ['titles','visitedStalls'].includes(k) ? JSON.stringify(save[k] ?? []) : (save[k] ?? ''));
  if (values.some(v => !['string','number'].includes(typeof v) || (typeof v === 'string' && /^[=+@-]/.test(v)))) throw new Error('DATA');
  const target = index || saves.getLastRow() + 1;
  saves.getRange(target, 1, 1, 3).setNumberFormat('@');
  saves.getRange(target, 1, 1, SAVE_COLUMNS.length).setValues([values]);
  return { save: fromRow_(values) };
}

function saveSheet_(book) {
  const sheet = book.getSheetByName('Saves') || book.getSheetByName('saves');
  if (!sheet) throw new Error('找不到 Saves 分頁。');
  const columns = sheet.getRange(1, 1, 1, SAVE_COLUMNS.length).getValues()[0];
  if (columns.some((value, index) => value !== SAVE_COLUMNS[index])) {
    throw new Error('Saves 的 A1:M1 表頭不符。請先執行 migrateSaveColumns。');
  }
  return sheet;
}

function fromRow_(row) {
  const save = Object.fromEntries(SAVE_COLUMNS.map((key, index) => [key, row[index]]));
  for (const key of ['playerId', 'nickname', 'dormChoice', 'ending']) {
    if (save[key] === '') save[key] = null;
  }
  save.titles = JSON.parse(save.titles || '[]');
  save.visitedStalls = JSON.parse(save.visitedStalls || '[]');
  for (const key of ['courtOffer', 'courtShot']) {
    if (save[key] === '') delete save[key];
  }
  return save;
}

function validateSave_(action, saveId, save) {
  const nickname = save?.nickname;
  const statsValid = save && [save.patience, save.energy].every(
    (value) => Number.isInteger(value) && value >= 0 && value <= 50
  );
  if (!save || save.saveId !== saveId ||
      typeof save.playerId !== 'string' || !/^[a-f0-9]{32}$/.test(save.playerId) ||
      typeof nickname !== 'string' || !nickname || nickname !== nickname.trim() ||
      nickname.length > 24 || /[\p{Cc}\p{Cf}]/u.test(nickname) ||
      /^[=+@-]/u.test(nickname.normalize('NFKC')) || !statsValid ||
      !Array.isArray(save.titles) || save.titles.some((title) => typeof title !== 'string')) {
    throw new Error('存檔欄位不正確。');
  }

  const point = save.scene + '/' + save.checkpoint;
  const opening = point === 'dorm/opening' && save.dormChoice === null && save.ending === null;
  const doorOrCampus = ['dorm/door', 'campus/entry'].includes(point) &&
    ['snooze', 'wake'].includes(save.dormChoice) && save.ending === null;
  const ending = point === 'dorm/ending' &&
    save.dormChoice === 'gag' && save.ending === '開始即結束';
  const normalRoute = ['snooze', 'wake'].includes(save.dormChoice);
  const visits = save.visitedStalls;
  const validVisits = Array.isArray(visits) && new Set(visits).size === visits.length &&
    visits.every((id) => ['01', '02', '03'].includes(id));
  const restroom = normalRoute && validVisits && save.ending === null && (
    point === 'restroom/entry' && visits.length < 3 ||
    point === 'restroom/decision' && visits.length === 3 ||
    point === 'court/entry' && visits.length === 3);
  const court = normalRoute && validVisits && visits.length === 3 &&
    ['towel', 'water', 'both'].includes(save.courtOffer) && (
      point === 'court/decision' && save.ending === null ||
      point === 'court/release' && save.courtShot === 'player' && save.ending === null ||
      ['player', 'teammate'].includes(save.courtShot) && (
        point === 'court/flight' && save.ending === null ||
        point === 'court/ending' && save.ending ===
          (save.patience > 0 ? '忍耐值挑戰成功' : '本場 MVP：大冰奶')));
  if (visits != null && !validVisits ||
      save.courtOffer != null && !['towel', 'water', 'both'].includes(save.courtOffer) ||
      save.courtShot != null && !['player', 'teammate'].includes(save.courtShot)) {
    throw new Error('路線欄位不正確。');
  }
  if (!(action === 'create' ? opening : opening || doorOrCampus || ending || restroom || court)) {
    throw new Error('存檔檢查點不正確。');
  }
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function migrateSaveColumns() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const id = PropertiesService.getScriptProperties().getProperty('SAVE_SHEET_ID');
    const book = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
    const sheet = book.getSheetByName('Saves');
    if (!sheet) throw new Error('找不到 Saves 分頁。');
    const oldWidth = SAVE_COLUMNS.indexOf('visitedStalls');
    const oldHeader = sheet.getRange(1, 1, 1, oldWidth).getValues()[0];
    if (oldHeader.some((value, index) => value !== SAVE_COLUMNS[index])) {
      throw new Error('Saves 原有表頭不符，請先檢查表頭。');
    }
    const missing = SAVE_COLUMNS.length - sheet.getMaxColumns();
    if (missing > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), missing);
    const fields = SAVE_COLUMNS.slice(oldWidth);
    const header = sheet.getRange(1, oldWidth + 1, 1, fields.length);
    const current = header.getValues()[0];
    if (current.every((value, index) => value === fields[index])) return;
    const area = sheet.getRange(1, oldWidth + 1, sheet.getLastRow(), fields.length);
    if (!area.isBlank()) throw new Error('Saves 的 K:M 已有資料，請先檢查欄位。');
    header.setValues([fields]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

