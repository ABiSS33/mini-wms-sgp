/**
 * Мини-WMS Backend (Google Apps Script + Google Sheets + Google Drive) v2.3
 * - Защита секретным ключом API_TOKEN (PropertiesService → Script Properties → API_TOKEN)
 * - Поддержка action: 'wipe' и dbEpoch (очистка базы без «воскрешения» старых данных)
 * - Поддержка action: 'uploadPhoto' — сохранение сжатых фото брака и паллет в папку «Мини-WMS Фото» на Google Диске
 * - Сборка мусора (GC): окончательное удаление записей deleted:true старше 14 дней
 * - Чанкинг JSON в _WMS_DB + LockService + LWW-слияние всех коллекций
 * - Зеркалирование на читаемые листы (включая Зону СГП и ссылки на Фото) + автоархивация отгрузок >30 дней
 */

const DB_SHEET_NAME = '_WMS_DB';
const PHOTO_FOLDER_NAME = 'Мини-WMS Фото';
const CHUNK_SIZE = 45000;
const GC_DAYS = 14;
const DEFAULT_API_TOKEN = '';

function getExpectedToken_() {
  try {
    const prop = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
    if (prop && String(prop).trim()) return String(prop).trim();
  } catch (e) {}
  return DEFAULT_API_TOKEN;
}

function isAuthorized_(providedToken) {
  const expected = getExpectedToken_();
  if (!expected) return true;
  return String(providedToken || '').trim() === expected;
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (!isAuthorized_(params.token)) {
    return jsonResponse_({ ok: false, error: 'Unauthorized: invalid API_TOKEN' });
  }
  const action = params.action || 'pull';
  try {
    const state = readStateFromDb_();
    if (action === 'ping') {
      return jsonResponse_({
        ok: true,
        lastUpdated: state ? (state.lastUpdated || 0) : 0,
        dbEpoch: state ? (state.dbEpoch || 1) : 1
      });
    }
    return jsonResponse_({ ok: true, state: state });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    if (!isAuthorized_(body.token)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid API_TOKEN' });
    }

    // Загрузка сжатого фото (брак или паллета) на Google Диск
    if (body.action === 'uploadPhoto' && body.base64) {
      const url = savePhotoToDrive_(body.base64, body.filename || ('photo_' + Date.now() + '.jpg'), body.mimeType || 'image/jpeg');
      return jsonResponse_({ ok: true, url: url });
    }

    // Полная очистка / сброс базы с повышением dbEpoch
    if (body.action === 'wipe' && body.state) {
      const wiped = sanitizeCloudState_(body.state);
      const remote = readStateFromDb_();
      const prevEpoch = remote ? Number(remote.dbEpoch || 1) : 1;
      wiped.dbEpoch = Math.max(prevEpoch + 1, Number(wiped.dbEpoch || Date.now()));
      wiped.lastUpdated = Date.now();
      wiped.cashBalance = computeCashBalance_(wiped.cashOps, wiped.cashClosings);

      writeStateToDb_(wiped);
      mirrorReadableSheets_(wiped);
      return jsonResponse_({ ok: true, wiped: true, dbEpoch: wiped.dbEpoch, lastUpdated: wiped.lastUpdated, state: wiped });
    }

    if (body.action === 'push' && body.state) {
      const incoming = sanitizeCloudState_(body.state);
      const remote = readStateFromDb_();

      if (remote && Number(incoming.dbEpoch || 1) < Number(remote.dbEpoch || 1)) {
        return jsonResponse_({
          ok: false,
          staleEpoch: true,
          dbEpoch: remote.dbEpoch,
          lastUpdated: remote.lastUpdated,
          state: remote,
          error: 'База на сервере была очищена (устаревший dbEpoch).'
        });
      }

      const merged = remote ? mergeStates_(remote, incoming) : incoming;
      merged.dbEpoch = Math.max(Number(remote ? remote.dbEpoch : 1), Number(incoming.dbEpoch || 1));
      merged.lastUpdated = Date.now();

      garbageCollectDeleted_(merged);
      archiveOldShipments_(merged);
      writeStateToDb_(merged);
      mirrorReadableSheets_(merged);

      return jsonResponse_({ ok: true, dbEpoch: merged.dbEpoch, lastUpdated: merged.lastUpdated, state: merged });
    }
    return jsonResponse_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function savePhotoToDrive_(base64Data, filename, mimeType) {
  const cleanB64 = String(base64Data).replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
  const bytes = Utilities.base64Decode(cleanB64);
  const blob = Utilities.newBlob(bytes, mimeType, filename);

  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return file.getUrl();
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sanitizeCloudState_(st) {
  const clean = Object.assign({}, st);
  delete clean.currentRoleId;
  delete clean.activeModule;
  return clean;
}

function getOrCreateSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function readStateFromDb_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(DB_SHEET_NAME);
  if (!sh || sh.getLastRow() === 0) return null;
  const values = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  const raw = values.map(r => r[0]).join('');
  if (!raw) return null;
  return JSON.parse(raw);
}

function writeStateToDb_(stateObj) {
  const sh = getOrCreateSheet_(DB_SHEET_NAME);
  const raw = JSON.stringify(stateObj);
  const chunks = [];
  for (let i = 0; i < raw.length; i += CHUNK_SIZE) {
    chunks.push([raw.slice(i, i + CHUNK_SIZE)]);
  }
  sh.clearContents();
  if (chunks.length > 0) {
    sh.getRange(1, 1, chunks.length, 1).setValues(chunks);
  }
}

function mergeCollectionLWW_(remoteArr, incomingArr, keyField) {
  const key = keyField || 'id';
  const map = {};
  (remoteArr || []).forEach(item => { if (item && item[key]) map[item[key]] = item; });
  (incomingArr || []).forEach(item => {
    if (!item || !item[key]) return;
    const k = item[key];
    const existing = map[k];
    if (!existing || Number(item.updatedAt || 0) >= Number(existing.updatedAt || 0)) {
      map[k] = item;
    }
  });
  return Object.keys(map).map(k => map[k]);
}

function mergeStates_(remote, incoming) {
  const merged = Object.assign({}, remote, incoming);
  delete merged.currentRoleId;
  delete merged.activeModule;

  merged.receiving = mergeCollectionLWW_(remote.receiving, incoming.receiving, 'id');
  merged.boxes = mergeCollectionLWW_(remote.boxes, incoming.boxes, 'id');
  merged.ozonBoxes = mergeCollectionLWW_(remote.ozonBoxes, incoming.ozonBoxes, 'id');
  merged.palletTasks = mergeCollectionLWW_(remote.palletTasks, incoming.palletTasks, 'id');
  merged.pallets = mergeCollectionLWW_(remote.pallets, incoming.pallets, 'id');
  merged.shipments = mergeCollectionLWW_(remote.shipments, incoming.shipments, 'id');
  merged.defects = mergeCollectionLWW_(remote.defects, incoming.defects, 'id');
  merged.cashOps = mergeCollectionLWW_(remote.cashOps, incoming.cashOps, 'id');
  merged.cashClosings = mergeCollectionLWW_(remote.cashClosings, incoming.cashClosings, 'id');
  merged.staff = mergeCollectionLWW_(remote.staff, incoming.staff, 'id');
  merged.exchange1C = mergeCollectionLWW_(remote.exchange1C, incoming.exchange1C, 'external_id');
  merged.auditLog = mergeCollectionLWW_(remote.auditLog, incoming.auditLog, 'id')
    .sort((a, b) => new Date(b.date || 0) - new Date(a.date || 0))
    .slice(0, 500);

  merged.boxCounter = Math.max(Number(remote.boxCounter || 1001), Number(incoming.boxCounter || 1001));
  if (remote.roleBindings || incoming.roleBindings) {
    const rRb = Number(remote.roleBindingsUpdatedAt || 0);
    const iRb = Number(incoming.roleBindingsUpdatedAt || 0);
    if (remote.roleBindings && rRb > iRb) {
      merged.roleBindings = remote.roleBindings;
      merged.roleBindingsUpdatedAt = rRb;
    } else if (incoming.roleBindings) {
      merged.roleBindings = incoming.roleBindings;
      merged.roleBindingsUpdatedAt = iRb || Date.now();
    }
  }
  if (remote.consumables || incoming.consumables) {
    const rTs = Number((remote.consumables && remote.consumables.updatedAt) || 0);
    const iTs = Number((incoming.consumables && incoming.consumables.updatedAt) || 0);
    merged.consumables = (incoming.consumables && iTs >= rTs) ? incoming.consumables : (remote.consumables || incoming.consumables);
  }
  merged.cashBalance = computeCashBalance_(merged.cashOps, merged.cashClosings);
  return merged;
}

function garbageCollectDeleted_(state) {
  const cutoff = Date.now() - GC_DAYS * 24 * 60 * 60 * 1000;
  const keys = ['receiving', 'boxes', 'ozonBoxes', 'palletTasks', 'pallets', 'shipments', 'defects', 'cashOps', 'cashClosings', 'staff', 'exchange1C'];
  keys.forEach(k => {
    if (Array.isArray(state[k])) {
      state[k] = state[k].filter(item => !(item && item.deleted && Number(item.updatedAt || 0) < cutoff));
    }
  });
}

function computeCashBalance_(cashOps, cashClosings) {
  const activeClosings = (cashClosings || []).filter(c => !c.deleted);
  const lastCloseTs = activeClosings.reduce((max, c) => Math.max(max, new Date(c.date || 0).getTime() || 0), 0);
  return (cashOps || [])
    .filter(op => !op.deleted && op.opType === 'sale')
    .filter(op => (new Date(op.createdAt || op.date || 0).getTime() || 0) > lastCloseTs)
    .reduce((sum, op) => sum + (Number(op.total) || 0), 0);
}

function archiveOldShipments_(state) {
  if (!state.shipments || !state.shipments.length) return;
  const cutoff = Date.now() - 30 * 24 * 60 * 60 * 1000;
  const keep = [];
  const toArchive = [];
  state.shipments.forEach(s => {
    if (s.deleted) { keep.push(s); return; }
    const ts = new Date(s.createdAt).getTime();
    if (!isNaN(ts) && ts < cutoff) toArchive.push(s);
    else keep.push(s);
  });
  if (toArchive.length > 0) {
    const sh = getOrCreateSheet_('Архив_Отгрузок');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['ID', 'Дата', 'Канал', 'Юрлицо', 'Направление', 'Паллет', 'Коробов', 'Штук', 'Ответственный', 'Фото паллет']);
    }
    const rows = toArchive.map(s => [s.id, s.createdAt, s.channel, s.entity, s.direction, s.palletCount || 0, s.boxCount || 0, s.totalQty || 0, s.author || '', (s.photoUrls || []).join(', ')]);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    state.shipments = keep;
  }
}

function writeTable_(sheetName, headers, rows) {
  const sh = getOrCreateSheet_(sheetName);
  sh.clearContents();
  const data = [headers].concat(rows);
  sh.getRange(1, 1, data.length, headers.length).setValues(data);
  sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
}

function mirrorReadableSheets_(state) {
  writeTable_('Приём',
    ['ID', 'Канал', 'Номенклатура', 'Размер', 'Штрихкод', 'Юрлицо', 'План', 'Вне плана', 'Дата'],
    (state.receiving || []).filter(r => !r.deleted).map(r => [r.id, r.channel, r.article, r.size, r.barcode || '', r.entity, r.plan, r.unscheduled ? 'Да' : 'Нет', r.createdAt || ''])
  );

  writeTable_('Коробки_СГП',
    ['ШК', 'Статус', 'Зона СГП', 'Паллета', 'Юрлицо', 'Номенклатура', 'Состав', 'Штук', 'КИЗ (шт)', 'Упаковщик', 'Дата'],
    (state.boxes || []).filter(b => !b.deleted).map(b => [b.id, b.status, b.zone || '', b.palletId || '', b.entity, b.article, (b.items || []).map(i => i.size + ':' + i.qty).join(', '), b.totalQty, (b.kizCodes || []).length, b.packerName || '', b.createdAt || ''])
  );

  const ozonRows = [];
  (state.ozonBoxes || []).filter(b => !b.deleted).forEach(b => {
    (b.items || []).forEach(it => {
      ozonRows.push([b.direction, b.boxNumber, b.status, it.article, it.size, it.barcode, it.plan, it.picked, b.packerName || '', b.completedAt || '']);
    });
  });
  writeTable_('Ozon_Сборка',
    ['Направление', 'Короб', 'Статус', 'Артикул', 'Размер', 'Штрихкод', 'План', 'Собрано', 'Упаковщик', 'Дата завершения'],
    ozonRows
  );

  writeTable_('Отгрузки',
    ['ID', 'Дата', 'Канал', 'Юрлицо', 'Направление', 'Паллет', 'Коробов', 'Штук', 'Ответственный', 'Фото паллет'],
    (state.shipments || []).filter(s => !s.deleted).map(s => [s.id, s.createdAt, s.channel, s.entity, s.direction, s.palletCount || 0, s.boxCount || 0, s.totalQty || 0, s.author || '', (s.photoUrls || []).join(', ')])
  );

  writeTable_('Брак',
    ['ID', 'Дата', 'Номенклатура', 'Размер', 'Вид брака', 'Всего', 'Остаток', 'Автор', 'Фото брака'],
    (state.defects || []).filter(d => !d.deleted).map(d => [d.id, d.createdAt, d.article, d.size, d.type, d.qty, d.remaining, d.author || '', d.photoUrl || ''])
  );

  writeTable_('Журнал_действий',
    ['Дата', 'Пользователь', 'Действие'],
    (state.auditLog || []).filter(a => !a.deleted).map(a => [a.date, a.user, a.action])
  );
}
