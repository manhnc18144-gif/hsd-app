/**
 * Google Apps Script — Web App Quản lý Quét Barcode, HSD, Xuất trả, Tab Lịch & Nhắc nhở Android
 * File Google Sheets: AppSheet_QuanLy_HSD_XuatTra
 *
 * BẢN TỐI ƯU & HOÀN THIỆN:
 *  1. saveHsdRecord() ghi nhanh 1 dòng vào tab "Xuất trả" hoặc "Ko Xuất trả" và trả về ngay cho UI.
 *  2. Đồng bộ tab "Lịch" và Google Calendar chạy nền qua syncCalendarAndRemindersInBackground().
 *  3. Tra cứu Barcode qua tab phụ "Master_TraCuu" có CacheService 6 giờ (chia chunk < 85 KB),
 *     tự động chuyển trang thái lịch khi chỉnh sửa/xóa bản ghi và đồng bộ Calendar theo tag [HSD_APP_TAG:...].
 */

const SHEET_MASTER_TRACUU = 'Master_TraCuu';
const SHEET_XUAT_TRA = 'Xuất trả';
const SHEET_KO_XUAT_TRA = 'Ko Xuất trả';
const SHEET_LICH = 'Lịch';
const SHEET_DANH_MUC = 'Danh mục';

const ALIASES_XUAT_TRA = ['Xuất trả', 'Xuat tra', 'Xuat_Tra'];
const ALIASES_KO_XUAT_TRA = ['Ko Xuất trả', 'Không xuất trả', 'ko xuất trả', 'Khong xuat tra', 'Ko_Xuat_Tra', 'Khong_Xuat_Tra'];
const ALIASES_LICH = ['Lịch', 'Lich', 'Lịch HSD', 'Lich_HSD'];
const ALIASES_DANH_MUC = ['Danh mục', 'Danh muc', 'Danh_Muc', 'DanhMuc'];

const FILTER_OPTIONS = ['Cả 2', 'Chỉ báo date', 'Chỉ báo mail'];
const ANDROID_CALENDAR_NAME = 'Cảnh báo HSD & Xuất trả';

const HEADERS_XUAT_TRA = ['Barcode', 'Tên sản phẩm', 'Danh mục', 'Ngày dự tính', 'HSD', 'Trạng thái'];
const HEADERS_KO_XUAT_TRA = ['Barcode', 'Tên sản phẩm', 'Danh mục', 'HSD', 'Trạng thái'];

const MASTER_CACHE_KEY = 'MASTER_TRACUU_MAP_V1';
const MASTER_CACHE_META_KEY = 'MASTER_TRACUU_META_V1';
const MASTER_CACHE_TTL = 21600; // 6 giờ
const MASTER_CACHE_CHUNK_SIZE = 85000;

const RECORDS_CACHE_KEY = 'HSD_RECORDS_EVENTS_V1';
const RECORDS_CACHE_TTL = 120; // 2 phút, tự xóa ngay khi lưu/sửa/xóa

function getOrCreateDanhMucSheet_(ss) {
  let sheet = findSheetByAliases_(ss, ALIASES_DANH_MUC);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DANH_MUC);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1).setValue('Tên danh mục').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function findTenDanhMucColIdx_(sheet) {
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return 0;
  const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normalizeHeaderKey_(h));
  const idx = findColIndexByAliases_(hdr, ['tên danh mục', 'ten danh muc', 'ten_danh_muc', 'danh mục', 'danh_muc'], -1);
  if (idx >= 0) return idx;
  if (String(hdr[0] || '').trim() === '') {
    sheet.getRange(1, 1).setValue('Tên danh mục').setFontWeight('bold');
  }
  return 0;
}

function addCustomCategory(rawCategory) {
  const cat = String(rawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  if (!cat) {
    return { ok: false, message: 'Vui lòng nhập tên danh mục.', categories: getAllCategoriesList_() };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateDanhMucSheet_(ss);
    const colIdx = findTenDanhMucColIdx_(sheet);
    const existing = getAllCategoriesList_();
    const exists = existing.some(x => x.toLowerCase() === cat.toLowerCase());
    if (!exists) {
      const colValues = sheet.getRange(1, colIdx + 1, Math.max(1, sheet.getLastRow()), 1).getValues();
      let lastNonEmptyRow = 1;
      for (let r = colValues.length - 1; r >= 1; r--) {
        if (String(colValues[r][0] || '').trim() !== '') {
          lastNonEmptyRow = r + 1;
          break;
        }
      }
      const targetCell = sheet.getRange(lastNonEmptyRow + 1, colIdx + 1);
      targetCell.setNumberFormat('@');
      targetCell.setValue(cat);
      SpreadsheetApp.flush();
      invalidateRecordsCache_();
    }
    return { ok: true, category: cat, categories: getAllCategoriesList_() };
  } finally {
    lock.releaseLock();
  }
}

function updateCustomCategory(oldRawCategory, newRawCategory) {
  const oldCat = String(oldRawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  const newCat = String(newRawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  if (!oldCat || !newCat) {
    return { ok: false, message: 'Tên danh mục không được để trống.', categories: getAllCategoriesList_() };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateDanhMucSheet_(ss);
    const colIdx = findTenDanhMucColIdx_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { ok: false, message: 'Chưa có danh mục nào để sửa.', categories: getAllCategoriesList_() };
    }

    const existing = getAllCategoriesList_();
    const duplicate = existing.some(x => x.toLowerCase() === newCat.toLowerCase() && x.toLowerCase() !== oldCat.toLowerCase());
    if (duplicate) {
      return { ok: false, message: 'Danh mục "' + newCat + '" đã tồn tại.', categories: existing };
    }

    const vals = sheet.getRange(2, colIdx + 1, lastRow - 1, 1).getValues();
    let updatedCount = 0;
    for (let i = 0; i < vals.length; i++) {
      const cur = String(vals[i][0] || '').replace(/[\u00A0\s]+/g, ' ').trim();
      if (cur.toLowerCase() === oldCat.toLowerCase()) {
        const cell = sheet.getRange(i + 2, colIdx + 1);
        cell.setNumberFormat('@');
        cell.setValue(newCat);
        updatedCount++;
      }
    }

    const targetTabs = [findSheetByAliases_(ss, ALIASES_XUAT_TRA), findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA)];
    for (let t = 0; t < targetTabs.length; t++) {
      const sh = targetTabs[t];
      if (!sh || sh.getLastRow() < 2) continue;
      const shVals = sh.getDataRange().getValues();
      const hdr = shVals[0].map(h => normalizeHeaderKey_(h));
      const cCat = findColIndexByAliases_(hdr, ['danh mục', 'danh_muc', 'tên danh mục'], 2);
      for (let r = 1; r < shVals.length; r++) {
        const cur = String(shVals[r][cCat] || '').replace(/[\u00A0\s]+/g, ' ').trim();
        if (cur.toLowerCase() === oldCat.toLowerCase()) {
          sh.getRange(r + 1, cCat + 1).setValue(newCat);
        }
      }
    }

    SpreadsheetApp.flush();
    invalidateRecordsCache_();
    return {
      ok: updatedCount > 0,
      message: updatedCount > 0 ? ('Đã cập nhật danh mục thành "' + newCat + '"') : 'Không tìm thấy danh mục cần sửa.',
      categories: getAllCategoriesList_()
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteCustomCategory(rawCategory) {
  const cat = String(rawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  if (!cat) {
    return { ok: false, message: 'Tên danh mục không hợp lệ.', categories: getAllCategoriesList_() };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = findSheetByAliases_(ss, ALIASES_DANH_MUC);
    if (!sheet || sheet.getLastRow() < 2) {
      return { ok: false, message: 'Không tìm thấy danh mục để xóa.', categories: getAllCategoriesList_() };
    }
    const colIdx = findTenDanhMucColIdx_(sheet);
    const lastRow = sheet.getLastRow();
    const vals = sheet.getRange(2, colIdx + 1, lastRow - 1, 1).getValues();
    let deletedCount = 0;

    for (let i = vals.length - 1; i >= 0; i--) {
      const cur = String(vals[i][0] || '').replace(/[\u00A0\s]+/g, ' ').trim();
      if (cur.toLowerCase() === cat.toLowerCase()) {
        if (sheet.getLastColumn() <= 1) {
          sheet.deleteRow(i + 2);
        } else {
          sheet.getRange(i + 2, colIdx + 1).clearContent();
        }
        deletedCount++;
      }
    }

    SpreadsheetApp.flush();
    invalidateRecordsCache_();
    return {
      ok: deletedCount > 0,
      message: deletedCount > 0 ? ('Đã xóa danh mục "' + cat + '"') : 'Không tìm thấy danh mục cần xóa.',
      categories: getAllCategoriesList_()
    };
  } finally {
    lock.releaseLock();
  }
}

function getAllCategoriesList_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = findSheetByAliases_(ss, ALIASES_DANH_MUC);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const colIdx = findTenDanhMucColIdx_(sheet);
  const numRows = sheet.getLastRow() - 1;
  const vals = sheet.getRange(2, colIdx + 1, numRows, 1).getValues();
  const seen = {};
  const list = [];

  for (let i = 0; i < vals.length; i++) {
    const s = String(vals[i][0] || '').replace(/[\u00A0\s]+/g, ' ').trim();
    if (!s) continue;
    const key = s.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      list.push(s);
    }
  }
  return list;
}

function clearMasterTraCuuCacheInternal_() {
  const cache = CacheService.getScriptCache();
  try {
    const metaRaw = cache.get(MASTER_CACHE_META_KEY);
    const keys = [MASTER_CACHE_META_KEY];
    if (metaRaw) {
      const meta = JSON.parse(metaRaw);
      const count = Number(meta && meta.chunks) || 0;
      for (let i = 0; i < count; i++) {
        keys.push(MASTER_CACHE_KEY + '_' + i);
      }
    }
    cache.removeAll(keys);
  } catch (_) {}
}

function writeMasterCache_(rows) {
  const cache = CacheService.getScriptCache();
  clearMasterTraCuuCacheInternal_();
  const json = JSON.stringify(rows);
  if (!json || json.length > MASTER_CACHE_CHUNK_SIZE * 25) return;

  const totalChunks = Math.ceil(json.length / MASTER_CACHE_CHUNK_SIZE);
  const entries = {};
  for (let i = 0; i < totalChunks; i++) {
    const start = i * MASTER_CACHE_CHUNK_SIZE;
    entries[MASTER_CACHE_KEY + '_' + i] = json.slice(start, start + MASTER_CACHE_CHUNK_SIZE);
  }
  entries[MASTER_CACHE_META_KEY] = JSON.stringify({
    chunks: totalChunks,
    savedAt: Date.now(),
    totalRows: rows.length
  });
  cache.putAll(entries, MASTER_CACHE_TTL);
}

function readMasterCache_() {
  const cache = CacheService.getScriptCache();
  try {
    const metaRaw = cache.get(MASTER_CACHE_META_KEY);
    if (!metaRaw) return null;
    const meta = JSON.parse(metaRaw);
    const chunks = Number(meta && meta.chunks) || 0;
    if (chunks <= 0) return null;

    const keys = [];
    for (let i = 0; i < chunks; i++) {
      keys.push(MASTER_CACHE_KEY + '_' + i);
    }
    const map = cache.getAll(keys);
    let combined = '';
    for (let i = 0; i < chunks; i++) {
      const part = map[MASTER_CACHE_KEY + '_' + i];
      if (typeof part !== 'string') return null;
      combined += part;
    }
    const parsed = JSON.parse(combined);
    return Array.isArray(parsed) ? parsed : null;
  } catch (_) {
    return null;
  }
}

function invalidateRecordsCache_() {
  try {
    CacheService.getScriptCache().remove(RECORDS_CACHE_KEY);
  } catch (_) {}
}

function getCachedRecordsAndEvents_(ss, tz, forceReload) {
  const cache = CacheService.getScriptCache();
  if (!forceReload) {
    try {
      const raw = cache.get(RECORDS_CACHE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.records) && Array.isArray(parsed.events)) {
          return parsed;
        }
      }
    } catch (_) {}
  }
  const fresh = collectRecordsAndEvents_(ss, tz);
  try {
    const serialized = JSON.stringify(fresh);
    if (serialized && serialized.length < 95000) {
      cache.put(RECORDS_CACHE_KEY, serialized, RECORDS_CACHE_TTL);
    }
  } catch (_) {}
  return fresh;
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Quản lý HSD')
    .addItem('Chuẩn hóa tiêu đề cột & Tạo tab Lịch', 'refreshCalendarSheet')
    .addItem('Đồng bộ nhắc trước 10 ngày lên Google Calendar (Android)', 'syncAndroidRemindersNow')
    .addItem('Bật tự động kiểm tra thông báo 07:00 hàng ngày', 'setupDailyAndroidTrigger')
    .addItem('Làm ấm cache Master_TraCuu ngay', 'warmUpMasterTraCuuCacheMenu')
    .addItem('Làm mới bộ nhớ đệm Master_TraCuu', 'clearMasterTraCuuCache')
    .addItem('Kiểm tra tab Master_TraCuu', 'testMasterBarcodeConnection')
    .addToUi();
}

function clearMasterTraCuuCache() {
  try {
    clearMasterTraCuuCacheInternal_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = findMasterTraCuuSheet_(ss);
    if (sheet) {
      loadMasterTraCuuRows_(sheet, true);
    }
    SpreadsheetApp.getUi().alert('Đã làm mới bộ nhớ đệm Master_TraCuu thành công.');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Lỗi xóa cache: ' + e.message);
  }
}

function testMasterBarcodeConnection() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = findMasterTraCuuSheet_(ss);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '" trong bảng tính.');
    return;
  }
  const rows = loadMasterTraCuuRows_(sheet);
  SpreadsheetApp.getUi().alert(
    'Kết nối tab ' + SHEET_MASTER_TRACUU + ' thành công!\n' +
    '• Số dòng sản phẩm: ' + rows.length + ' mã'
  );
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName().trim().toLowerCase();
  const isLich = ALIASES_LICH.map(a => a.toLowerCase()).indexOf(sheetName) !== -1;
  if (isLich) {
    const r = e.range.getRow();
    const c = e.range.getColumn();
    if (r === 2 && (c === 2 || c === 4 || c === 6)) {
      renderCalendarSheet_(e.source);
    }
  }
}

function refreshCalendarSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
  const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
  if (xtSheet) normalizeSheetHeaders_(xtSheet);
  if (koXtSheet) normalizeSheetHeaders_(koXtSheet);
  invalidateRecordsCache_();
  renderCalendarSheet_(ss);
}

function syncAndroidRemindersNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
  const count = syncAndroidCalendarEvents_(ss, tz);
  SpreadsheetApp.getUi().alert('Đã đồng bộ ' + count + ' lời nhắc trước 10 ngày lên Google Calendar ("' + ANDROID_CALENDAR_NAME + '") cho điện thoại Android!');
}

function setupDailyAndroidTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'dailyAndroidReminderJob') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('dailyAndroidReminderJob')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();
  SpreadsheetApp.getUi().alert('Đã bật tự động đồng bộ nhắc nhở Android lúc 07:00 sáng hàng ngày.');
}

function dailyAndroidReminderJob() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
  syncAndroidCalendarEvents_(ss, tz);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Quản lý HSD & Xuất trả')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function normalizeSheetHeaders_(sheet) {
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return [];
  const range = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  const rawHeaders = range.getValues()[0];
  let changed = false;
  const cleaned = rawHeaders.map(h => {
    const original = String(h === null || h === undefined ? '' : h);
    const trimmed = original.replace(/[\u00A0\s]+/g, ' ').trim();
    if (original !== trimmed) changed = true;
    return trimmed;
  });
  if (changed) {
    range.setValues([cleaned]);
  }
  return cleaned;
}

function findMasterTraCuuSheet_(ss) {
  const target = normalizeHeaderKey_(SHEET_MASTER_TRACUU);
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (normalizeHeaderKey_(sheets[i].getName()) === target) {
      return sheets[i];
    }
  }
  return null;
}

function loadMasterTraCuuRows_(sheet, forceReload) {
  if (!forceReload) {
    const cached = readMasterCache_();
    if (cached) return cached;
  }
  if (!sheet || sheet.getLastRow() < 2) return [];
  const vals = sheet.getDataRange().getValues();
  const hdr = vals[0].map(h => normalizeHeaderKey_(h));

  const cVatTu = findColIndexByAliases_(hdr, ['vật tư', 'vât tư', 'vat tu', 'ma vat tu', 'mã vật tư'], 0);
  const cPosDesc = findColIndexByAliases_(hdr, ['pos article description', 'tên sản phẩm', 'ten_sp', 'ten sp'], 1);
  const cGtin = findColIndexByAliases_(hdr, ['gtin', 'barcode', 'mã vạch'], 2);
  const cPrice = findColIndexByAliases_(hdr, ['normal selling price', 'giá bán', 'gia ban'], 3);
  const cUom = findColIndexByAliases_(hdr, ['uom', 'danh mục', 'danh_muc', 'đơn vị'], 4);

  const items = [];
  for (let i = 1; i < vals.length; i++) {
    const row = vals[i];
    const gtin = formatBarcodeCell_(row[cGtin]);
    const vatTu = formatBarcodeCell_(row[cVatTu]);
    const posDesc = String(row[cPosDesc] || '').trim();
    if (!gtin && !vatTu && !posDesc) continue;

    items.push({
      vatTu: vatTu,
      gtin: gtin,
      posDesc: posDesc,
      price: String(row[cPrice] || '').trim(),
      uom: String(row[cUom] || '').trim()
    });
  }
  writeMasterCache_(items);
  return items;
}

function findColIndexByAliases_(normHeaders, aliases, fallback) {
  for (let i = 0; i < aliases.length; i++) {
    const idx = normHeaders.indexOf(normalizeHeaderKey_(aliases[i]));
    if (idx >= 0) return idx;
  }
  return fallback;
}

function warmUpMasterTraCuuCache(forceReload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) {
    return { ok: true, skipped: true };
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const masterSheet = findMasterTraCuuSheet_(ss);
    if (!masterSheet) {
      return { ok: false, message: 'Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '".' };
    }
    const rows = loadMasterTraCuuRows_(masterSheet, Boolean(forceReload));
    return {
      ok: true,
      totalRows: rows.length,
      updatedAt: Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM')
    };
  } finally {
    lock.releaseLock();
  }
}

function warmUpMasterTraCuuCacheMenu() {
  const res = warmUpMasterTraCuuCache(true);
  if (res && res.ok) {
    SpreadsheetApp.getUi().alert('Đã làm ấm cache Master_TraCuu (' + (res.totalRows || 0) + ' mã) lúc ' + (res.updatedAt || ''));
  } else {
    SpreadsheetApp.getUi().alert((res && res.message) || 'Không thể làm ấm cache.');
  }
}

function getInitialData(forceReload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
  const reload = Boolean(forceReload);

  if (reload) {
    invalidateRecordsCache_();
  }

  const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
  const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
  if (xtSheet) normalizeSheetHeaders_(xtSheet);
  if (koXtSheet) normalizeSheetHeaders_(koXtSheet);

  const masterSheet = findMasterTraCuuSheet_(ss);
  const masterRows = loadMasterTraCuuRows_(masterSheet, reload);

  const masterInfo = masterSheet ? {
    fileName: SHEET_MASTER_TRACUU,
    updatedAt: reload ? 'Vừa làm mới Cache 6h' : 'Cache 6h',
    totalRows: masterRows.length
  } : null;

  const masterProducts = masterRows.map(item => ({
    barcode: item.gtin || item.vatTu,
    name: item.posDesc,
    category: item.uom || 'POS',
    vatTu: item.vatTu,
    price: item.price,
    uom: item.uom,
    latestHsd: '',
    returnDays: null,
    fromMaster: true
  }));

  const parsed = getCachedRecordsAndEvents_(ss, tz, reload);
  const seenBarcodes = {};
  masterProducts.forEach(p => {
    if (p.barcode) seenBarcodes[p.barcode] = p;
    if (p.vatTu) seenBarcodes[p.vatTu] = p;
  });

  parsed.records.forEach(rec => {
    if (!rec.barcode) return;
    const matchKey = seenBarcodes[rec.barcode] ? rec.barcode : rec.barcode.replace(/^0+/, '');
    if (seenBarcodes[matchKey]) {
      seenBarcodes[matchKey].latestHsd = rec.hsdDisplay;
      seenBarcodes[matchKey].returnDays = rec.returnDays;
    } else {
      const fallbackItem = {
        barcode: rec.barcode,
        name: rec.name,
        category: rec.category || 'POS',
        vatTu: '',
        price: '',
        uom: rec.category || '',
        latestHsd: rec.hsdDisplay,
        returnDays: rec.returnDays,
        fromMaster: false
      };
      masterProducts.push(fallbackItem);
      seenBarcodes[rec.barcode] = fallbackItem;
    }
  });

  return {
    products: masterProducts,
    history: parsed.records.slice().reverse(),
    calendarEvents: parsed.events,
    categories: getAllCategoriesList_(),
    masterInfo: masterInfo,
    masterWarning: masterSheet ? '' : ('Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '".')
  };
}

function lookupBarcodeInMaster(rawCode) {
  const code = String(rawCode || '').replace(/[\u00A0\s]+/g, '').trim();
  if (!code) {
    return { found: false, message: 'Vui lòng nhập hoặc quét mã barcode.' };
  }

  const cleanTarget = code.replace(/^0+/, '');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = findMasterTraCuuSheet_(ss);
  const masterRows = loadMasterTraCuuRows_(masterSheet);

  let matchedItem = null;
  for (let i = 0; i < masterRows.length; i++) {
    const item = masterRows[i];
    const gtinClean = item.gtin.replace(/^0+/, '');
    const vatTuClean = item.vatTu.replace(/^0+/, '');
    if (
      item.gtin === code ||
      (cleanTarget && gtinClean === cleanTarget) ||
      item.vatTu === code ||
      (cleanTarget && vatTuClean === cleanTarget)
    ) {
      matchedItem = item;
      break;
    }
  }

  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
  let prevReturnDays = null;
  let prevHsd = '';
  let sheetFallbackProduct = null;

  if (matchedItem || !masterSheet) {
    const parsed = getCachedRecordsAndEvents_(ss, tz, false);
    for (let i = parsed.records.length - 1; i >= 0; i--) {
      const rec = parsed.records[i];
      const recClean = String(rec.barcode || '').replace(/^0+/, '');
      if (rec.barcode === code || (cleanTarget && recClean === cleanTarget)) {
        prevReturnDays = rec.returnDays;
        prevHsd = rec.hsdDisplay;
        sheetFallbackProduct = {
          barcode: rec.barcode || code,
          name: rec.name,
          category: rec.category || 'POS',
          vatTu: '',
          nhaMay: '',
          price: '',
          uom: rec.category || '',
          latestHsd: prevHsd,
          returnDays: prevReturnDays,
          fromMaster: false
        };
        break;
      }
    }
  }

  if (!matchedItem) {
    if (!masterSheet && sheetFallbackProduct) {
      return {
        found: true,
        fileName: 'Dữ liệu đã lưu trên Sheets',
        updatedAt: '',
        product: sheetFallbackProduct
      };
    }
    if (!masterSheet) {
      return {
        found: false,
        message: 'Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '" trong Google Sheets.'
      };
    }
    return {
      found: false,
      fileName: SHEET_MASTER_TRACUU,
      updatedAt: '',
      message: 'Không tìm thấy mã "' + code + '" trong tab ' + SHEET_MASTER_TRACUU + '.'
    };
  }

  return {
    found: true,
    fileName: SHEET_MASTER_TRACUU,
    updatedAt: 'Cache',
    product: {
      barcode: matchedItem.gtin || code,
      name: matchedItem.posDesc,
      category: matchedItem.uom || 'POS',
      vatTu: matchedItem.vatTu,
      nhaMay: '',
      price: matchedItem.price,
      uom: matchedItem.uom,
      latestHsd: prevHsd,
      returnDays: prevReturnDays,
      fromMaster: true
    }
  };
}

function normalizeHeaderKey_(val) {
  return String(val || '')
    .normalize('NFC')
    .replace(/[\u00A0\s]+/g, ' ')
    .trim()
    .toLowerCase();
}

function barcodesMatch_(a, b) {
  const s1 = formatBarcodeCell_(a);
  const s2 = formatBarcodeCell_(b);
  if (!s1 || !s2) return false;
  if (s1 === s2) return true;
  const c1 = s1.replace(/^0+/, '');
  const c2 = s2.replace(/^0+/, '');
  return Boolean(c1 && c2 && c1 === c2);
}

function formatBarcodeCell_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') {
    return val.toFixed(0);
  }
  return String(val).replace(/[\u00A0\s]+/g, '').trim().replace(/\.0$/, '');
}

function saveHsdRecord(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(4000)) {
    throw new Error('Hệ thống đang bận đồng bộ, vui lòng thử lại sau 2 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';

    const now = new Date();
    const barcode = String(payload.barcode || '').trim();
    const name = String(payload.name || '').trim();
    const category = String(payload.category || '').trim();
    if (!category) {
      throw new Error('Vui lòng chọn 1 danh mục sản phẩm trước khi lưu.');
    }
    const hsdIso = String(payload.hsdIso || '').trim();
    const hsdDate = parseIsoToDate_(hsdIso);
    if (!hsdDate) {
      throw new Error('Hạn sử dụng (hsdIso) không hợp lệ.');
    }

    const rawReturn = payload.returnDays;
    const isEmptyReturn = rawReturn === '' || rawReturn === null || rawReturn === undefined;
    const parsedReturn = isEmptyReturn ? 0 : Number(rawReturn);
    const hasReturn = !isEmptyReturn && !isNaN(parsedReturn) && parsedReturn > 0;

    const retIso = hasReturn ? addDaysIso_(hsdIso, -parsedReturn) : '';
    const retDate = hasReturn ? parseIsoToDate_(retIso) : '';

    const hsdDisplay = Utilities.formatDate(hsdDate, tz, 'dd/MM/yyyy');
    const retDisplay = retDate ? Utilities.formatDate(retDate, tz, 'dd/MM/yyyy') : '';

    if (hasReturn && (!retDate || retIso >= hsdIso)) {
      return {
        ok: false,
        wrongMailDate: true,
        message: 'Sai ngày báo mail: Ngày dự tính báo mail (' + (retDisplay || retIso || 'trống') + ') phải trước ngày HSD (' + hsdDisplay + ').'
      };
    }

    let targetSheet;
    let recordId;

    if (hasReturn) {
      targetSheet = ss.getSheetByName(SHEET_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_XUAT_TRA, ALIASES_XUAT_TRA, HEADERS_XUAT_TRA);
      if (targetSheet.getLastRow() > 1) {
        const vals = targetSheet.getDataRange().getValues();
        const hdr = vals[0].map(h => String(h || '').trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cRetDate = colIdx_(hdr, ['Ngày dự tính', 'Ngay_Xuat_Tra'], 3);
        const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 4);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 5);
        for (let i = 1; i < vals.length; i++) {
          const rBc = formatBarcodeCell_(vals[i][cBc]);
          const rHsdIso = parseSheetDateToIso_(vals[i][cHsd], tz);
          const rRetIso = parseSheetDateToIso_(vals[i][cRetDate], tz);
          if (barcodesMatch_(rBc, barcode) && rHsdIso === hsdIso) {
            const existingRetDisp = rRetIso ? formatIsoToDisplay_(rRetIso) : '';
            if (rRetIso === retIso) {
              return {
                ok: false,
                duplicate: true,
                targetSheet: targetSheet.getName(),
                message: 'Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ', Ngày báo mail: ' + retDisplay + ') đã được báo trước đó trong tab "' + targetSheet.getName() + '".',
                existingInfo: {
                  barcode: barcode,
                  name: name,
                  hsdDisplay: hsdDisplay,
                  retDisplay: retDisplay,
                  statusText: String(vals[i][cStatus] || '').trim()
                }
              };
            } else {
              return {
                ok: false,
                wrongMailDate: true,
                targetSheet: targetSheet.getName(),
                message: 'Sai ngày báo mail! Sản phẩm "' + name + '" (HSD: ' + hsdDisplay + ') đã được báo với ngày báo mail đúng là ' + (existingRetDisp || '(trống)') + ', không phải ' + retDisplay + '.',
                existingInfo: {
                  barcode: barcode,
                  name: name,
                  hsdDisplay: hsdDisplay,
                  expectedRetDisplay: existingRetDisp,
                  inputRetDisplay: retDisplay
                }
              };
            }
          }
        }
      }

      const nextRow = targetSheet.getLastRow() + 1;
      recordId = 'XT_' + nextRow;
      const statusMerged = formatMergedReturnStatus_('', '');
      const xtRow = [barcode, name, category, retDate, hsdDate, statusMerged];
      targetSheet.getRange(nextRow, 1, 1, xtRow.length)
        .setValues([xtRow])
        .setNumberFormats([['@', '@', '@', 'dd/MM/yyyy', 'dd/MM/yyyy', '@']]);
    } else {
      targetSheet = ss.getSheetByName(SHEET_KO_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_KO_XUAT_TRA, ALIASES_KO_XUAT_TRA, HEADERS_KO_XUAT_TRA);
      if (targetSheet.getLastRow() > 1) {
        const vals = targetSheet.getDataRange().getValues();
        const hdr = vals[0].map(h => String(h || '').trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 3);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 4);
        for (let i = 1; i < vals.length; i++) {
          const rBc = formatBarcodeCell_(vals[i][cBc]);
          const rHsdIso = parseSheetDateToIso_(vals[i][cHsd], tz);
          if (barcodesMatch_(rBc, barcode) && rHsdIso === hsdIso) {
            return {
              ok: false,
              duplicate: true,
              targetSheet: targetSheet.getName(),
              message: 'Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được báo trước đó trong tab "' + targetSheet.getName() + '".',
              existingInfo: {
                barcode: barcode,
                name: name,
                hsdDisplay: hsdDisplay,
                retDisplay: '',
                statusText: String(vals[i][cStatus] || '').trim()
              }
            };
          }
        }
      }

      const nextRow = targetSheet.getLastRow() + 1;
      recordId = 'KOXT_' + nextRow;
      const koXtRow = [barcode, name, category, hsdDate, ''];
      targetSheet.getRange(nextRow, 1, 1, koXtRow.length)
        .setValues([koXtRow])
        .setNumberFormats([['@', '@', '@', 'dd/MM/yyyy', '@']]);
    }

    invalidateRecordsCache_();
    const createdAt = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm');

    const createdEvents = [];
    if (hasReturn) {
      createdEvents.push({
        eventId: recordId + '__green',
        recordId: recordId,
        barcode: barcode,
        name: name,
        category: category,
        type: 'green',
        dateIso: retIso,
        dateDisplay: retDisplay,
        hsdIso: hsdIso,
        hsdDisplay: hsdDisplay,
        hsdShort: hsdDisplay.slice(0, 5),
        retDisplay: retDisplay,
        returnDays: parsedReturn,
        note: '',
        status: '',
        createdAt: createdAt
      });
    }
    createdEvents.push({
      eventId: recordId + '__red',
      recordId: recordId,
      barcode: barcode,
      name: name,
      category: category,
      type: 'red',
      dateIso: hsdIso,
      dateDisplay: hsdDisplay,
      hsdIso: hsdIso,
      hsdDisplay: hsdDisplay,
      hsdShort: hsdDisplay.slice(0, 5),
      retDisplay: retDisplay,
      returnDays: hasReturn ? parsedReturn : 0,
      note: '',
      status: '',
      createdAt: createdAt
    });

    return {
      ok: true,
      targetSheet: targetSheet.getName(),
      record: {
        id: recordId,
        barcode: barcode,
        name: name,
        category: category,
        hsdDisplay: hsdDisplay,
        returnDays: hasReturn ? parsedReturn : null,
        retDisplay: retDisplay,
        createdAt: createdAt,
        isReturnable: hasReturn,
        targetSheet: targetSheet.getName(),
        greenStatus: '',
        redStatus: '',
        rawStatusText: hasReturn ? formatMergedReturnStatus_('', '') : ''
      },
      calendarEvents: createdEvents
    };
  } finally {
    lock.releaseLock();
  }
}

function syncCalendarAndRemindersInBackground(skipGoogleCalendar) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1500)) {
    return { ok: true, skipped: true };
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    renderCalendarSheet_(ss);
    if (!skipGoogleCalendar) {
      try {
        syncAndroidCalendarEvents_(ss, tz);
      } catch (_) {}
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function updateEventStatus(recordId, eventType, newStatus, meta) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const rawId = String(recordId || '').trim();
    const parts = rawId.split('_');
    const prefix = parts[0];
    const rowIdx = parseInt(parts[1], 10);
    const info = meta || {};
    let updated = false;

    if (prefix === 'XT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
      if (xtSheet && rowIdx <= xtSheet.getLastRow()) {
        const hdr = xtSheet.getRange(1, 1, 1, xtSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 5);
        const rowBc = formatBarcodeCell_(xtSheet.getRange(rowIdx, cBc + 1).getValue());
        if (!info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode)) {
          const curRaw = xtSheet.getRange(rowIdx, cStatus + 1).getValue();
          const parsedSt = parseMergedReturnStatus_(curRaw);
          if (eventType === 'green') parsedSt.green = newStatus;
          else parsedSt.red = newStatus;
          xtSheet.getRange(rowIdx, cStatus + 1).setValue(formatMergedReturnStatus_(parsedSt.green, parsedSt.red));
          updated = true;
        }
      }
    } else if (prefix === 'KOXT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
      if (koXtSheet && rowIdx <= koXtSheet.getLastRow()) {
        const hdr = koXtSheet.getRange(1, 1, 1, koXtSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 4);
        const rowBc = formatBarcodeCell_(koXtSheet.getRange(rowIdx, cBc + 1).getValue());
        if (!info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode)) {
          koXtSheet.getRange(rowIdx, cStatus + 1).setValue(statusCodeToLabel_(newStatus));
          updated = true;
        }
      }
    }

    if (!updated && info.barcode) {
      const targetBc = formatBarcodeCell_(info.barcode);
      const targetHsd = String(info.hsdDisplay || '').trim();

      const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
      if (xtSheet && xtSheet.getLastRow() > 1) {
        const vals = xtSheet.getDataRange().getValues();
        const hdr = vals[0].map(h => String(h).trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 4);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 5);
        for (let i = vals.length - 1; i >= 1; i--) {
          const rBc = formatBarcodeCell_(vals[i][cBc]);
          const rHsdIso = parseSheetDateToIso_(vals[i][cHsd], tz);
          const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
          if (barcodesMatch_(rBc, targetBc) && (!targetHsd || rHsdDisp === targetHsd)) {
            const parsedSt = parseMergedReturnStatus_(vals[i][cStatus]);
            if (eventType === 'green') parsedSt.green = newStatus;
            else parsedSt.red = newStatus;
            xtSheet.getRange(i + 1, cStatus + 1).setValue(formatMergedReturnStatus_(parsedSt.green, parsedSt.red));
            updated = true;
            break;
          }
        }
      }

      if (!updated) {
        const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
        if (koXtSheet && koXtSheet.getLastRow() > 1) {
          const vals = koXtSheet.getDataRange().getValues();
          const hdr = vals[0].map(h => String(h).trim());
          const cBc = colIdx_(hdr, ['Barcode'], 0);
          const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 3);
          const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 4);
          for (let i = vals.length - 1; i >= 1; i--) {
            const rBc = formatBarcodeCell_(vals[i][cBc]);
            const rHsdIso = parseSheetDateToIso_(vals[i][cHsd], tz);
            const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
            if (barcodesMatch_(rBc, targetBc) && (!targetHsd || rHsdDisp === targetHsd)) {
              koXtSheet.getRange(i + 1, cStatus + 1).setValue(statusCodeToLabel_(newStatus));
              updated = true;
              break;
            }
          }
        }
      }
    }

    if (!updated) {
      return {
        ok: false,
        message: 'Không tìm thấy dòng tương ứng trên Google Sheets (ID: ' + rawId + '). Hãy bấm nút Làm mới (Sync).'
      };
    }

    SpreadsheetApp.flush();
    invalidateRecordsCache_();
    return { ok: true, status: newStatus };
  } finally {
    lock.releaseLock();
  }
}

function deleteHsdRecord(recordId, meta) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const rawId = String(recordId || '').trim();
    const parts = rawId.split('_');
    const prefix = parts[0];
    const rowIdx = parseInt(parts[1], 10);
    const info = meta || {};
    let deletedAny = false;

    if (prefix === 'XT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
      if (xtSheet && rowIdx <= xtSheet.getLastRow()) {
        const hdr = xtSheet.getRange(1, 1, 1, xtSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const rowBc = formatBarcodeCell_(xtSheet.getRange(rowIdx, cBc + 1).getValue());
        if (!info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode)) {
          xtSheet.deleteRow(rowIdx);
          deletedAny = true;
        }
      }
    } else if (prefix === 'KOXT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
      if (koXtSheet && rowIdx <= koXtSheet.getLastRow()) {
        const hdr = koXtSheet.getRange(1, 1, 1, koXtSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const rowBc = formatBarcodeCell_(koXtSheet.getRange(rowIdx, cBc + 1).getValue());
        if (!info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode)) {
          koXtSheet.deleteRow(rowIdx);
          deletedAny = true;
        }
      }
    }

    if (!deletedAny && info.barcode) {
      const targetBc = formatBarcodeCell_(info.barcode);
      const targetHsd = String(info.hsdDisplay || '').trim();
      const targetSheets = [
        { sh: findSheetByAliases_(ss, ALIASES_XUAT_TRA), hsdCol: 4 },
        { sh: findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA), hsdCol: 3 }
      ];
      for (let t = 0; t < targetSheets.length && !deletedAny; t++) {
        const sh = targetSheets[t].sh;
        if (!sh || sh.getLastRow() <= 1) continue;
        const vals = sh.getDataRange().getValues();
        for (let i = vals.length - 1; i >= 1; i--) {
          const rBc = formatBarcodeCell_(vals[i][0]);
          const rHsdIso = parseSheetDateToIso_(vals[i][targetSheets[t].hsdCol], tz);
          const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
          if (barcodesMatch_(rBc, targetBc) && (!targetHsd || rHsdDisp === targetHsd)) {
            sh.deleteRow(i + 1);
            deletedAny = true;
            break;
          }
        }
      }
    }

    if (deletedAny) {
      SpreadsheetApp.flush();
      invalidateRecordsCache_();
    }

    return { ok: deletedAny };
  } finally {
    lock.releaseLock();
  }
}

function collectRecordsAndEvents_(ss, tz) {
  const records = [];
  const events = [];

  const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
  if (koXtSheet && koXtSheet.getLastRow() > 1) {
    const vals = koXtSheet.getDataRange().getValues();
    const hdr = vals[0].map(h => String(h || '').trim());
    const cBc = colIdx_(hdr, ['Barcode'], 0);
    const cName = colIdx_(hdr, ['Tên sản phẩm', 'Ten_SP'], 1);
    const cCat = colIdx_(hdr, ['Danh mục', 'Danh_Muc'], 2);
    const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 3);
    const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 4);

    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      const name = String(r[cName] || '').trim();
      if (!name) continue;
      const hsdIso = parseSheetDateToIso_(r[cHsd], tz);
      if (!hsdIso) continue;

      const rowNum = i + 1;
      const id = 'KOXT_' + rowNum;
      const barcode = formatBarcodeCell_(r[cBc]);
      const category = String(r[cCat] || '').trim();
      const hsdDisp = formatIsoToDisplay_(hsdIso);
      const redStatus = normalizeStatusCode_(r[cStatus]);

      records.push({
        id: id,
        barcode: barcode,
        name: name,
        category: category,
        hsdDisplay: hsdDisp,
        returnDays: null,
        retDisplay: '',
        createdAt: koXtSheet.getName(),
        isReturnable: false,
        targetSheet: koXtSheet.getName(),
        greenStatus: '',
        redStatus: redStatus,
        rawStatusText: String(r[cStatus] || '').trim()
      });

      events.push({
        eventId: id + '__red',
        recordId: id,
        barcode: barcode,
        name: name,
        category: category,
        type: 'red',
        dateIso: hsdIso,
        dateDisplay: hsdDisp,
        hsdIso: hsdIso,
        hsdDisplay: hsdDisp,
        hsdShort: hsdDisp.slice(0, 5),
        retDisplay: '',
        returnDays: 0,
        note: '',
        status: redStatus
      });
    }
  }

  const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
  if (xtSheet && xtSheet.getLastRow() > 1) {
    const vals = xtSheet.getDataRange().getValues();
    const hdr = vals[0].map(h => String(h || '').trim());
    const cBc = colIdx_(hdr, ['Barcode'], 0);
    const cName = colIdx_(hdr, ['Tên sản phẩm', 'Ten_SP'], 1);
    const cCat = colIdx_(hdr, ['Danh mục', 'Danh_Muc'], 2);
    const cRetDate = colIdx_(hdr, ['Ngày dự tính', 'Ngay_Xuat_Tra'], 3);
    const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 4);
    const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 5);

    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      const name = String(r[cName] || '').trim();
      if (!name) continue;
      const targetIso = parseSheetDateToIso_(r[cRetDate], tz);
      const hsdIso = parseSheetDateToIso_(r[cHsd], tz);
      if (!targetIso && !hsdIso) continue;

      const rowNum = i + 1;
      const id = 'XT_' + rowNum;
      const barcode = formatBarcodeCell_(r[cBc]);
      const category = String(r[cCat] || '').trim();
      const hsdDisp = hsdIso ? formatIsoToDisplay_(hsdIso) : '';
      const targetDisp = targetIso ? formatIsoToDisplay_(targetIso) : '';
      const mergedSt = parseMergedReturnStatus_(r[cStatus]);
      const diffDays = (targetIso && hsdIso) ? diffIsoDays_(targetIso, hsdIso) : 0;

      records.push({
        id: id,
        barcode: barcode,
        name: name,
        category: category,
        hsdDisplay: hsdDisp,
        returnDays: diffDays > 0 ? diffDays : null,
        retDisplay: targetDisp,
        createdAt: xtSheet.getName(),
        isReturnable: true,
        targetSheet: xtSheet.getName(),
        greenStatus: mergedSt.green,
        redStatus: mergedSt.red,
        rawStatusText: formatMergedReturnStatus_(mergedSt.green, mergedSt.red)
      });

      if (targetIso) {
        events.push({
          eventId: id + '__green',
          recordId: id,
          barcode: barcode,
          name: name,
          category: category,
          type: 'green',
          dateIso: targetIso,
          dateDisplay: targetDisp,
          hsdIso: hsdIso,
          hsdDisplay: hsdDisp,
          hsdShort: hsdDisp ? hsdDisp.slice(0, 5) : '',
          retDisplay: targetDisp,
          returnDays: diffDays > 0 ? diffDays : 0,
          note: '',
          status: mergedSt.green
        });
      }

      if (hsdIso) {
        events.push({
          eventId: id + '__red',
          recordId: id,
          barcode: barcode,
          name: name,
          category: category,
          type: 'red',
          dateIso: hsdIso,
          dateDisplay: hsdDisp,
          hsdIso: hsdIso,
          hsdDisplay: hsdDisp,
          hsdShort: hsdDisp ? hsdDisp.slice(0, 5) : '',
          retDisplay: targetDisp,
          returnDays: diffDays > 0 ? diffDays : 0,
          note: '',
          status: mergedSt.red
        });
      }
    }
  }

  return { records: records, events: events };
}

function statusCodeToLabel_(code) {
  if (code === 'bao_date') return 'Báo date';
  if (code === 'het') return 'Hết';
  return '';
}

function formatMergedReturnStatus_(greenCode, redCode) {
  const gText = statusCodeToLabel_(greenCode) || 'Chưa xử lý';
  const rText = statusCodeToLabel_(redCode) || 'Chưa xử lý';
  return 'Trả: ' + gText + ' | HSD: ' + rText;
}

function parseMergedReturnStatus_(rawVal) {
  const s = String(rawVal || '').trim();
  if (!s) return { green: '', red: '' };
  if (s.indexOf('|') !== -1) {
    const parts = s.split('|');
    const gPart = (parts[0] || '').replace(/^trả\s*:/i, '').trim();
    const rPart = (parts[1] || '').replace(/^hsd\s*:/i, '').trim();
    return {
      green: normalizeStatusCode_(gPart),
      red: normalizeStatusCode_(rPart)
    };
  }
  const single = normalizeStatusCode_(s);
  return { green: single, red: '' };
}

function normalizeStatusCode_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'bao_date' || s === 'báo date' || s === 'bao date' || s === 'báo mail' || s === 'bao mail') return 'bao_date';
  if (s === 'het' || s === 'hết') return 'het';
  return '';
}

function parseFilterMode_(rawVal) {
  const s = String(rawVal || '').trim().toLowerCase();
  if (s.indexOf('đỏ') !== -1 || s.indexOf('do') !== -1 || s.indexOf('date') !== -1) return { mode: 'red', label: 'Chỉ báo date' };
  if (s.indexOf('xanh') !== -1 || s.indexOf('mail') !== -1) return { mode: 'green', label: 'Chỉ báo mail' };
  return { mode: 'both', label: 'Cả 2' };
}

function renderCalendarSheet_(ss, optMonth, optYear) {
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
  let sheet = findSheetByAliases_(ss, ALIASES_LICH);
  if (!sheet) sheet = ss.insertSheet(SHEET_LICH);

  const now = new Date();
  const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const todayParts = todayIso.split('-').map(Number);

  let month = optMonth || Number(sheet.getRange('B2').getValue());
  let year = optYear || Number(sheet.getRange('D2').getValue());
  if (!Number.isInteger(month) || month < 1 || month > 12) month = todayParts[1];
  if (!Number.isInteger(year) || year < 2000 || year > 2100) year = todayParts[0];

  const filterInfo = parseFilterMode_(sheet.getRange('F2').getValue());
  const filterMode = filterInfo.mode;

  const parsed = getCachedRecordsAndEvents_(ss, tz, false);
  const allEvents = parsed.events;
  const monthPrefix = year + '-' + pad2_(month) + '-';
  const eventsByDate = {};
  let redTotal = 0;
  let greenTotal = 0;

  allEvents.forEach(ev => {
    if (ev.dateIso.indexOf(monthPrefix) === 0) {
      if (ev.type === 'red') redTotal++;
      else greenTotal++;

      if (filterMode === 'both' || ev.type === filterMode) {
        if (!eventsByDate[ev.dateIso]) eventsByDate[ev.dateIso] = [];
        eventsByDate[ev.dateIso].push(ev);
      }
    }
  });

  Object.keys(eventsByDate).forEach(k => {
    eventsByDate[k].sort((a, b) => (a.type !== b.type ? (a.type === 'red' ? -1 : 1) : a.name.localeCompare(b.name)));
  });

  sheet.getRange('A1:G1').breakApart().merge();
  sheet.getRange('A1')
    .setValue('LỊCH THEO DÕI HSD & XUẤT TRẢ — THÁNG ' + pad2_(month) + '/' + year)
    .setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(13)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);

  sheet.getRange('A2:G2').setValues([[
    'Tháng:',
    month,
    'Năm:',
    year,
    'Hiển thị:',
    filterInfo.label,
    'Báo date: ' + redTotal + '  |  Báo mail: ' + greenTotal
  ]]);

  sheet.getRange('A2').setBackground('#f1f5f9').setFontColor('#334155').setFontWeight('bold').setHorizontalAlignment('right').setVerticalAlignment('middle');
  sheet.getRange('B2').setBackground('#ffffff').setFontColor('#1a73e8').setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, '#1a73e8', SpreadsheetApp.BorderStyle.SOLID)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['1','2','3','4','5','6','7','8','9','10','11','12'], true).build());

  sheet.getRange('C2').setBackground('#f1f5f9').setFontColor('#334155').setFontWeight('bold').setHorizontalAlignment('right').setVerticalAlignment('middle');
  sheet.getRange('D2').setBackground('#ffffff').setFontColor('#1a73e8').setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, '#1a73e8', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange('E2').setBackground('#f1f5f9').setFontColor('#334155').setFontWeight('bold').setHorizontalAlignment('right').setVerticalAlignment('middle');

  const f2Bg = filterMode === 'red' ? '#fee2e2' : (filterMode === 'green' ? '#dcfce7' : '#eff6ff');
  const f2Fc = filterMode === 'red' ? '#991b1b' : (filterMode === 'green' ? '#166534' : '#1a73e8');
  const f2Bd = filterMode === 'red' ? '#ef4444' : (filterMode === 'green' ? '#16a34a' : '#1a73e8');
  sheet.getRange('F2').setBackground(f2Bg).setFontColor(f2Fc).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, f2Bd, SpreadsheetApp.BorderStyle.SOLID)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FILTER_OPTIONS, true).build());

  sheet.getRange('G2').setBackground('#f8fafc').setFontColor('#334155').setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 28);

  sheet.getRange('A3:G3')
    .setValues([['Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7', 'Chủ nhật']])
    .setBackground('#e2e8f0')
    .setFontColor('#1e293b')
    .setFontWeight('bold')
    .setFontSize(10)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#94a3b8', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(3, 26);

  const maxRows = sheet.getMaxRows();
  if (maxRows >= 4) sheet.getRange(4, 1, maxRows - 3, 7).clear();

  const firstDate = new Date(year, month - 1, 1);
  const firstCol = (firstDate.getDay() + 6) % 7;
  const daysInMonth = new Date(year, month, 0).getDate();
  const totalWeeks = Math.ceil((firstCol + daysInMonth) / 7);

  const values = [], backgrounds = [], fontColors = [], fontWeights = [], fontLines = [], fontSizes = [], hAligns = [], vAligns = [];
  const weekRowMeta = [];

  for (let w = 0; w < totalWeeks; w++) {
    const weekDays = [];
    let maxItems = 0;

    for (let c = 0; c < 7; c++) {
      const dayNum = w * 7 + c - firstCol + 1;
      if (dayNum >= 1 && dayNum <= daysInMonth) {
        const iso = year + '-' + pad2_(month) + '-' + pad2_(dayNum);
        const list = eventsByDate[iso] || [];
        if (list.length > maxItems) maxItems = list.length;
        weekDays.push({ dayNum: dayNum, iso: iso, list: list });
      } else {
        weekDays.push(null);
      }
    }

    const slotRows = Math.max(4, maxItems);
    const startIdx = values.length;

    const hdrVal = [], hdrBg = [], hdrFc = [], hdrFw = [], hdrFl = [], hdrFs = [], hdrHa = [], hdrVa = [];
    for (let c = 0; c < 7; c++) {
      const cell = weekDays[c];
      if (!cell) {
        hdrVal.push(''); hdrBg.push('#f1f5f9'); hdrFc.push('#94a3b8'); hdrFw.push('normal');
      } else {
        const isToday = cell.iso === todayIso;
        const unresolved = cell.list.filter(ev => {
          const st = ev.status || '';
          if (!st) return true;
          if (ev.type === 'red' && st === 'bao_date') return true;
          return false;
        });
        const hasUnresolved = unresolved.length > 0;
        const hasUnresolvedRed = unresolved.some(ev => ev.type === 'red');
        hdrVal.push(cell.dayNum + '/' + pad2_(month) + (isToday ? ' • Hôm nay' : ''));
        if (hasUnresolved) {
          hdrBg.push('#063B8C');
          hdrFc.push('#ffffff');
          hdrFw.push('bold');
        } else {
          hdrBg.push(isToday ? '#C7F1F9' : '#E6F9FC');
          hdrFc.push(isToday ? '#063B8C' : (c === 6 ? '#f87171' : '#334155'));
          hdrFw.push(isToday ? 'bold' : 'normal');
        }
      }
      hdrFl.push('none'); hdrFs.push(9); hdrHa.push('left'); hdrVa.push('middle');
    }
    values.push(hdrVal); backgrounds.push(hdrBg); fontColors.push(hdrFc);
    fontWeights.push(hdrFw); fontLines.push(hdrFl); fontSizes.push(hdrFs); hAligns.push(hdrHa); vAligns.push(hdrVa);

    for (let r = 0; r < slotRows; r++) {
      const rowVal = [], rowBg = [], rowFc = [], rowFw = [], rowFl = [], rowFs = [], rowHa = [], rowVa = [];
      for (let c = 0; c < 7; c++) {
        const cell = weekDays[c];
        if (!cell) {
          rowVal.push(''); rowBg.push('#f1f5f9'); rowFc.push('#94a3b8'); rowFw.push('normal'); rowFl.push('none');
        } else {
          const item = cell.list[r];
          if (item) {
            const labelText = item.type === 'red'
              ? item.name
              : (item.name + (item.hsdShort ? ' (HSD: ' + item.hsdShort + ')' : ''));

            if (item.status === 'bao_date') {
              rowVal.push(labelText + (item.type === 'green' ? ' [Báo mail]' : ' [Báo date]'));
              rowBg.push(item.type === 'red' ? '#881337' : '#065f46');
              rowFc.push('#ffffff');
              rowFw.push('bold');
              rowFl.push('line-through');
            } else if (item.status === 'het') {
              rowVal.push(labelText + ' [Hết]');
              rowBg.push(item.type === 'red' ? '#fff1f2' : '#f0fdf4');
              rowFc.push('#dc2626');
              rowFw.push('bold');
              rowFl.push('line-through');
            } else if (item.type === 'red') {
              rowVal.push(labelText);
              rowBg.push('#fee2e2');
              rowFc.push('#991b1b');
              rowFw.push('bold');
              rowFl.push('none');
            } else {
              rowVal.push(labelText);
              rowBg.push('#dcfce7');
              rowFc.push('#166534');
              rowFw.push('bold');
              rowFl.push('none');
            }
          } else {
            rowVal.push(''); rowBg.push('#ffffff'); rowFc.push('#334155'); rowFw.push('normal'); rowFl.push('none');
          }
        }
        rowFs.push(9); rowHa.push('left'); rowVa.push('middle');
      }
      values.push(rowVal); backgrounds.push(rowBg); fontColors.push(rowFc);
      fontWeights.push(rowFw); fontLines.push(rowFl); fontSizes.push(rowFs); hAligns.push(rowHa); vAligns.push(rowVa);
    }

    weekRowMeta.push({
      headerSheetRow: 4 + startIdx,
      endSheetRow: 4 + startIdx + slotRows,
      slotRows: slotRows
    });
  }

  if (values.length > 0) {
    const gridRange = sheet.getRange(4, 1, values.length, 7);
    gridRange
      .setValues(values)
      .setBackgrounds(backgrounds)
      .setFontColors(fontColors)
      .setFontWeights(fontWeights)
      .setFontLines(fontLines)
      .setFontSizes(fontSizes)
      .setHorizontalAlignments(hAligns)
      .setVerticalAlignments(vAligns)
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, '#E6F9FC', SpreadsheetApp.BorderStyle.SOLID);

    weekRowMeta.forEach(meta => {
      sheet.setRowHeight(meta.headerSheetRow, 22);
      for (let r = meta.headerSheetRow + 1; r <= meta.endSheetRow; r++) sheet.setRowHeight(r, 24);
      sheet.getRange(meta.headerSheetRow, 1, meta.slotRows + 1, 7)
        .setBorder(true, true, true, true, true, null, '#98E4F3', SpreadsheetApp.BorderStyle.SOLID);
    });
  }

  for (let col = 1; col <= 7; col++) sheet.setColumnWidth(col, 200);
  sheet.setFrozenRows(3);
}

function syncAndroidCalendarEvents_(ss, tz) {
  let cals = CalendarApp.getCalendarsByName(ANDROID_CALENDAR_NAME);
  let cal = cals && cals.length > 0 ? cals[0] : CalendarApp.createCalendar(ANDROID_CALENDAR_NAME, { timeZone: tz });

  const today = new Date();
  const startRange = new Date(today.getFullYear(), today.getMonth() - 1, 1);
  const endRange = new Date(today.getFullYear() + 2, 11, 31);

  const existing = cal.getEvents(startRange, endRange);
  const existingByTag = {};
  const tagRegex = /\[HSD_APP_TAG:([^\]]+)\]/;

  existing.forEach(ev => {
    const desc = ev.getDescription() || '';
    const m = tagRegex.exec(desc);
    if (!m) return;
    const tagId = m[1];
    if (!existingByTag[tagId]) {
      existingByTag[tagId] = ev;
    } else {
      ev.deleteEvent();
    }
  });

  const parsed = getCachedRecordsAndEvents_(ss, tz, false);
  const activeTags = {};
  let syncedCount = 0;

  parsed.events.forEach(ev => {
    if (ev.status === 'het') return;
    const p = String(ev.dateIso || '').split('-').map(Number);
    if (p.length !== 3) return;

    const eventStart = new Date(p[0], p[1] - 1, p[2], 8, 0, 0);
    const eventEnd = new Date(p[0], p[1] - 1, p[2], 8, 30, 0);

    const title = ev.type === 'green'
      ? ('[Xuất trả NCC] ' + ev.name + ' (HSD: ' + ev.hsdDisplay + ')')
      : ('[Hết HSD] ' + ev.name + ' (' + ev.dateDisplay + ')');

    const desc = [
      ev.type === 'green'
        ? ('Ngày dự tính xuất trả: ' + ev.dateDisplay + ' | HSD gốc: ' + ev.hsdDisplay)
        : ('Hạn sử dụng gốc: ' + ev.dateDisplay + ' (Không xuất trả)'),
      ev.status === 'bao_date' ? 'Trạng thái: Đã báo date' : 'Trạng thái: Chưa xử lý',
      '[HSD_APP_TAG:' + ev.eventId + ']'
    ].filter(Boolean).join('\n');

    activeTags[ev.eventId] = true;
    const prevEv = existingByTag[ev.eventId];

    if (prevEv) {
      const sameStart = prevEv.getStartTime().getTime() === eventStart.getTime();
      const sameEnd = prevEv.getEndTime().getTime() === eventEnd.getTime();
      if (sameStart && sameEnd) {
        if (prevEv.getTitle() !== title) prevEv.setTitle(title);
        if ((prevEv.getDescription() || '') !== desc) prevEv.setDescription(desc);
        syncedCount++;
        return;
      }
      prevEv.deleteEvent();
    }

    const calEvent = cal.createEvent(title, eventStart, eventEnd, { description: desc });
    calEvent.removeAllReminders();
    calEvent.addPopupReminder(10 * 24 * 60);
    calEvent.addPopupReminder(1 * 24 * 60);
    syncedCount++;
  });

  Object.keys(existingByTag).forEach(tagId => {
    if (!activeTags[tagId]) {
      try {
        existingByTag[tagId].deleteEvent();
      } catch (_) {}
    }
  });

  return syncedCount;
}

function colIdx_(headers, names, fallback) {
  const normHeaders = headers.map(h => normalizeHeaderKey_(h));
  for (let i = 0; i < names.length; i++) {
    const idx = normHeaders.indexOf(normalizeHeaderKey_(names[i]));
    if (idx >= 0) return idx;
  }
  return fallback;
}

function findSheetByAliases_(ss, aliases) {
  const normalized = aliases.map(a => a.trim().toLowerCase());
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (normalized.indexOf(sheets[i].getName().trim().toLowerCase()) !== -1) return sheets[i];
  }
  return null;
}

function getOrCreateSheet_(ss, defaultName, aliases, headers) {
  let sheet = findSheetByAliases_(ss, aliases);
  if (!sheet) sheet = ss.insertSheet(defaultName);
  if (sheet.getLastRow() === 0 && headers && headers.length > 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function pad2_(n) { return String(n).padStart(2, '0'); }

function parseIsoToDate_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || '').trim());
  if (!m) return null;
  const y = Number(m[1]);
  const monthIdx = Number(m[2]) - 1;
  const d = Number(m[3]);
  const dt = new Date(y, monthIdx, d);
  if (isNaN(dt.getTime()) || dt.getFullYear() !== y || dt.getMonth() !== monthIdx || dt.getDate() !== d) {
    return null;
  }
  return dt;
}

function addDaysIso_(iso, deltaDays) {
  const base = parseIsoToDate_(iso);
  if (!base) return '';
  const dt = new Date(base.getFullYear(), base.getMonth(), base.getDate() + Number(deltaDays || 0));
  return dt.getFullYear() + '-' + pad2_(dt.getMonth() + 1) + '-' + pad2_(dt.getDate());
}

function diffIsoDays_(startIso, endIso) {
  const a = parseIsoToDate_(startIso);
  const b = parseIsoToDate_(endIso);
  if (!a || !b) return 0;
  return Math.round((b - a) / 86400000);
}

function formatIsoToDisplay_(iso) {
  const p = String(iso || '').split('-');
  return p.length === 3 ? (p[2] + '/' + p[1] + '/' + p[0]) : iso;
}

function parseSheetDateToIso_(val, tz) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  const s = String(val).trim();
  const dmy = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(s);
  if (dmy) {
    let y = parseInt(dmy[3], 10);
    if (y < 100) y += 2000;
    return y + '-' + pad2_(parseInt(dmy[2], 10)) + '-' + pad2_(parseInt(dmy[1], 10));
  }
  const ymd = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (ymd) return ymd[1] + '-' + pad2_(parseInt(ymd[2], 10)) + '-' + pad2_(parseInt(ymd[3], 10));
  return '';
}

/**
 * Cổng API POST dành cho giao diện tách riêng trên GitHub Pages (gọi qua fetch).
 * Triển khai Web App với quyền: Execute as "Me" & Who has access "Anyone".
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action;
    const args = Array.isArray(body.args) ? body.args : [];

    const allowed = {
      getInitialData: getInitialData,
      warmUpMasterTraCuuCache: warmUpMasterTraCuuCache,
      lookupBarcodeInMaster: lookupBarcodeInMaster,
      saveHsdRecord: saveHsdRecord,
      syncCalendarAndRemindersInBackground: syncCalendarAndRemindersInBackground,
      updateEventStatus: updateEventStatus,
      deleteHsdRecord: deleteHsdRecord,
      addCustomCategory: addCustomCategory,
      updateCustomCategory: updateCustomCategory,
      deleteCustomCategory: deleteCustomCategory
    };

    if (!allowed[action]) {
      throw new Error('Hàm không được phép gọi: ' + action);
    }

    const result = allowed[action].apply(null, args);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message || String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
