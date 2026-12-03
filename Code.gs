/**
 * Google Apps Script — Web App Quản lý Quét Barcode, HSD, Xuất trả (PHIÊN BẢN MULTI-USER HOÀN CHỈNH)
 * File Google Sheets: AppSheet_QuanLy_HSD_XuatTra
 *
 * PHÂN TÁCH DỮ LIỆU & DANH MỤC RIÊNG THEO TỪNG USER_ID:
 *  1. Tab "Users": [User_ID, Display_Name, Password_Hash, Role, Active]
 *  2. Tab "Sessions": [Token, User_ID, Username, Display_Name, Expires_At]
 *  3. Tab "Master_TraCuu": Danh mục sản phẩm dùng chung toàn hệ thống (Cache 6h)
 *  4. Tab "Xuất trả": [Barcode, Tên sản phẩm, Danh mục, Ngày dự tính, HSD, Trạng thái, User_ID] -> Lọc riêng theo User_ID
 *  5. Tab "Ko Xuất trả": [Barcode, Tên sản phẩm, Danh mục, HSD, Trạng thái, User_ID] -> Lọc riêng theo User_ID
 *  6. Tab "Danh mục": [Tên danh mục, User_ID] -> Danh mục riêng của từng User_ID
 */

const SHEET_USERS = 'Users';
const SHEET_SESSIONS = 'Sessions';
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

const HEADERS_USERS = ['User_ID', 'Display_Name', 'Password_Hash', 'Role', 'Active'];
const HEADERS_SESSIONS = ['Token', 'User_ID', 'Username', 'Display_Name', 'Expires_At'];
const HEADERS_XUAT_TRA = ['Barcode', 'Tên sản phẩm', 'Danh mục', 'Ngày dự tính', 'HSD', 'Trạng thái', 'User_ID'];
const HEADERS_KO_XUAT_TRA = ['Barcode', 'Tên sản phẩm', 'Danh mục', 'HSD', 'Trạng thái', 'User_ID'];
const HEADERS_DANH_MUC = ['Tên danh mục', 'User_ID'];

const MASTER_CACHE_KEY = 'MASTER_TRACUU_MAP_V1';
const MASTER_CACHE_META_KEY = 'MASTER_TRACUU_META_V1';
const MASTER_CACHE_TTL = 21600; // 6 giờ
const MASTER_CACHE_CHUNK_SIZE = 85000;

const RECORDS_CACHE_PREFIX = 'HSD_RECORDS_EVENTS_V4_';
const RECORDS_CACHE_TTL = 120; // 2 phút
const SESSION_DURATION_MS = 7 * 24 * 60 * 60 * 1000; // 7 ngày

// ==================== QUẢN LÝ TÀI KHOẢN & PHIÊN ====================

function getOrCreateUsersSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_USERS);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS_USERS.length).setValues([HEADERS_USERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    const hash = createSaltedSha256_('123456');
    sheet.getRange(2, 1, 1, HEADERS_USERS.length)
      .setValues([['USR_ADMIN', 'Quản trị viên', hash, 'admin', true]])
      .setNumberFormats([['@', '@', '@', '@', '@']]);
  }
  return sheet;
}

function getOrCreateSessionsSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_SESSIONS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SESSIONS);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS_SESSIONS.length).setValues([HEADERS_SESSIONS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function sha256Hex_(raw) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(raw), Utilities.Charset.UTF_8);
  return digest.map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join('');
}

function createSaltedSha256_(password) {
  const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  return 'sha256$' + salt + '$' + sha256Hex_(salt + ':' + String(password));
}

function verifyPasswordHash_(password, storedHash) {
  const s = String(storedHash || '').trim();
  const pwd = String(password || '');
  if (!s) return false;
  if (s.indexOf('sha256$') === 0) {
    const parts = s.split('$');
    if (parts.length === 3) {
      return sha256Hex_(parts[1] + ':' + pwd) === parts[2];
    }
  }
  if (/^[a-f0-9]{64}$/i.test(s)) {
    return sha256Hex_(pwd).toLowerCase() === s.toLowerCase();
  }
  return pwd === s;
}

function normalizeUserId_(raw) {
  return String(raw || '').trim().toUpperCase().replace(/[^A-Z0-9._-]/g, '');
}

function isUserActive_(val) {
  if (val === true) return true;
  const s = String(val === null || val === undefined ? 'true' : val).trim().toLowerCase();
  return s !== 'false' && s !== '0' && s !== 'no' && s !== 'locked' && s !== 'disabled';
}

function getUsersColMap_(sheet) {
  const hdr = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(h => normalizeHeaderKey_(h));
  return {
    cUserId: findColIndexByAliases_(hdr, ['user_id', 'userid', 'id'], 0),
    cDisplayName: findColIndexByAliases_(hdr, ['display_name', 'displayname', 'tên hiển thị', 'username', 'name'], 1),
    cPasswordHash: findColIndexByAliases_(hdr, ['password_hash', 'passwordhash', 'password', 'mật khẩu'], 2),
    cRole: findColIndexByAliases_(hdr, ['role', 'vai trò', 'quyền'], 3),
    cActive: findColIndexByAliases_(hdr, ['active', 'status', 'trạng thái'], 4)
  };
}

function generateUniqueUserId_(sheet, cUserId) {
  const used = {};
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const vals = sheet.getRange(2, cUserId + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < vals.length; i++) {
      const id = normalizeUserId_(vals[i][0]);
      if (id) used[id] = true;
    }
  }
  for (let attempt = 0; attempt < 200; attempt++) {
    const num = Math.floor(1000 + Math.random() * 9000);
    const candidate = 'USR_' + num;
    if (!used[candidate]) return candidate;
  }
  return 'USR_' + String(Date.now()).slice(-4);
}

function registerUser(displayNameRaw, passwordRaw) {
  const displayName = String(displayNameRaw || '').replace(/[\u00A0\s]+/g, ' ').trim();
  const password = String(passwordRaw || '').trim();

  if (!displayName || displayName.length < 2) {
    return { ok: false, message: 'Vui lòng nhập Tên đăng nhập (ít nhất 2 ký tự).' };
  }
  if (!password || password.length < 4) {
    return { ok: false, message: 'Mật khẩu phải có ít nhất 4 ký tự.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateUsersSheet_(ss);
    const cols = getUsersColMap_(sheet);
    const lastRow = sheet.getLastRow();
    const loginLower = displayName.toLowerCase();

    if (lastRow >= 2) {
      const vals = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
      for (let i = 0; i < vals.length; i++) {
        const existingDisp = String(vals[i][cols.cDisplayName] || '').trim().toLowerCase();
        if (existingDisp && existingDisp === loginLower) {
          return { ok: false, message: 'Tên đăng nhập "' + displayName + '" đã tồn tại. Vui lòng chọn tên khác.' };
        }
      }
    }

    const generatedUserId = generateUniqueUserId_(sheet, cols.cUserId);
    const hash = createSaltedSha256_(password);
    const numCols = Math.max(sheet.getLastColumn(), 5);
    const newRow = new Array(numCols).fill('');
    newRow[cols.cUserId] = generatedUserId;
    newRow[cols.cDisplayName] = displayName;
    newRow[cols.cPasswordHash] = hash;
    newRow[cols.cRole] = 'user';
    newRow[cols.cActive] = true;

    const formats = new Array(numCols).fill('@');
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, numCols).setValues([newRow]).setNumberFormats([formats]);
    SpreadsheetApp.flush();

    const session = createUserSession_(ss, {
      userId: generatedUserId,
      username: displayName,
      displayName: displayName,
      role: 'user'
    });

    return {
      ok: true,
      message: 'Đăng ký thành công! Mã User_ID của bạn là ' + generatedUserId,
      token: session.token,
      user: session.user
    };
  } finally {
    lock.releaseLock();
  }
}

function loginUser(loginInputRaw, passwordRaw) {
  const rawInput = String(loginInputRaw || '').trim();
  const normIdInput = normalizeUserId_(rawInput);
  const lowerInput = rawInput.toLowerCase();
  const password = String(passwordRaw || '').trim();
  if (!rawInput || !password) {
    return { ok: false, message: 'Vui lòng nhập đầy đủ Tên đăng nhập và Mật khẩu.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateUsersSheet_(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { ok: false, message: 'Chưa có tài khoản nào trong tab Users.' };
  }

  const cols = getUsersColMap_(sheet);
  const vals = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

  for (let i = 0; i < vals.length; i++) {
    const rowUserId = normalizeUserId_(vals[i][cols.cUserId]);
    const rowDisplayName = String(vals[i][cols.cDisplayName] || '').trim();

    const matched = (rowDisplayName && rowDisplayName.toLowerCase() === lowerInput) ||
                    (rowUserId && rowUserId === normIdInput);
    if (!matched) continue;

    if (!isUserActive_(vals[i][cols.cActive])) {
      return { ok: false, message: 'Tài khoản đang bị khóa (Active = FALSE). Liên hệ quản trị viên.' };
    }

    const storedHash = vals[i][cols.cPasswordHash];
    if (!verifyPasswordHash_(password, storedHash)) {
      return { ok: false, message: 'Mật khẩu không chính xác.' };
    }

    const role = String(vals[i][cols.cRole] || 'user').trim().toLowerCase();
    const finalDisplay = rowDisplayName || rowUserId;
    const session = createUserSession_(ss, {
      userId: rowUserId,
      username: finalDisplay,
      displayName: finalDisplay,
      role: role
    });

    return {
      ok: true,
      token: session.token,
      user: session.user
    };
  }

  return { ok: false, message: 'Không tìm thấy tài khoản "' + rawInput + '" trong tab Users.' };
}

function createUserSession_(ss, userObj) {
  const token = Utilities.getUuid().replace(/-/g, '') + '_' + Date.now();
  const expiresMs = Date.now() + SESSION_DURATION_MS;
  const sessionData = {
    userId: normalizeUserId_(userObj.userId),
    username: userObj.username || userObj.userId,
    displayName: userObj.displayName || userObj.userId,
    role: userObj.role || 'user',
    expiresAt: expiresMs
  };

  CacheService.getScriptCache().put('SESSION_' + token, JSON.stringify(sessionData), 21600);

  try {
    const sessSheet = getOrCreateSessionsSheet_(ss);
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const expiresStr = Utilities.formatDate(new Date(expiresMs), tz, 'dd/MM/yyyy HH:mm:ss');
    const nextRow = sessSheet.getLastRow() + 1;
    sessSheet.getRange(nextRow, 1, 1, 5)
      .setValues([[token, sessionData.userId, sessionData.username, sessionData.displayName, expiresStr]])
      .setNumberFormats([['@', '@', '@', '@', '@']]);
  } catch (_) {}

  return { token: token, user: sessionData };
}

function requireUserSession_(token) {
  const cleanToken = String(token || '').trim();
  if (!cleanToken) {
    throw new Error('AUTH_REQUIRED: Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
  }

  const cache = CacheService.getScriptCache();
  const cachedRaw = cache.get('SESSION_' + cleanToken);
  if (cachedRaw) {
    const parsed = JSON.parse(cachedRaw);
    if (!parsed.expiresAt || parsed.expiresAt > Date.now()) {
      parsed.userId = normalizeUserId_(parsed.userId);
      cache.put('SESSION_' + cleanToken, JSON.stringify(parsed), 21600);
      return parsed;
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sessSheet = ss.getSheetByName(SHEET_SESSIONS);
  if (sessSheet && sessSheet.getLastRow() >= 2) {
    const vals = sessSheet.getRange(2, 1, sessSheet.getLastRow() - 1, 5).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').trim() === cleanToken) {
        const expVal = vals[i][4];
        const expTime = expVal instanceof Date ? expVal.getTime() : parseVnDateTimeToMs_(expVal);
        if (expTime && expTime < Date.now()) {
          throw new Error('AUTH_REQUIRED: Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
        }
        const userId = normalizeUserId_(vals[i][1]);
        const userObj = {
          userId: userId,
          username: String(vals[i][2] || userId).trim(),
          displayName: String(vals[i][3] || userId).trim(),
          role: 'user',
          expiresAt: expTime || (Date.now() + SESSION_DURATION_MS)
        };
        cache.put('SESSION_' + cleanToken, JSON.stringify(userObj), 21600);
        return userObj;
      }
    }
  }

  throw new Error('AUTH_REQUIRED: Phiên đăng nhập không hợp lệ hoặc đã hết hạn.');
}

function parseVnDateTimeToMs_(val) {
  const s = String(val || '').trim();
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(s);
  if (!m) return 0;
  return new Date(
    Number(m[3]),
    Number(m[2]) - 1,
    Number(m[1]),
    Number(m[4] || 23),
    Number(m[5] || 59),
    Number(m[6] || 59)
  ).getTime();
}

function logoutUser(token) {
  const cleanToken = String(token || '').trim();
  if (!cleanToken) return { ok: true };
  try {
    CacheService.getScriptCache().remove('SESSION_' + cleanToken);
  } catch (_) {}
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sessSheet = ss.getSheetByName(SHEET_SESSIONS);
    if (sessSheet && sessSheet.getLastRow() >= 2) {
      const vals = sessSheet.getRange(2, 1, sessSheet.getLastRow() - 1, 1).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        if (String(vals[i][0] || '').trim() === cleanToken) {
          sessSheet.deleteRow(i + 2);
          break;
        }
      }
    }
  } catch (_) {}
  return { ok: true };
}

function changeUserPassword(token, oldPassword, newPassword) {
  const user = requireUserSession_(token);
  const oldPass = String(oldPassword || '').trim();
  const newPass = String(newPassword || '').trim();
  if (!newPass || newPass.length < 4) {
    return { ok: false, message: 'Mật khẩu mới phải có ít nhất 4 ký tự.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateUsersSheet_(ss);
    const cols = getUsersColMap_(sheet);
    const vals = sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), sheet.getLastColumn()).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (normalizeUserId_(vals[i][cols.cUserId]) === user.userId) {
        if (!verifyPasswordHash_(oldPass, vals[i][cols.cPasswordHash])) {
          return { ok: false, message: 'Mật khẩu hiện tại không đúng.' };
        }
        const newHash = createSaltedSha256_(newPass);
        sheet.getRange(i + 2, cols.cPasswordHash + 1).setNumberFormat('@').setValue(newHash);
        SpreadsheetApp.flush();
        return { ok: true, message: 'Đổi mật khẩu thành công!' };
      }
    }
    return { ok: false, message: 'Không tìm thấy tài khoản trong tab Users.' };
  } finally {
    lock.releaseLock();
  }
}

// ==================== PHÂN TÁCH DỮ LIỆU & DANH MỤC THEO USER_ID ====================

function ensureUserIdColumn_(sheet) {
  if (!sheet) return -1;
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1).setValue('User_ID').setFontWeight('bold');
    return 0;
  }
  const lastCol = Math.max(1, sheet.getLastColumn());
  const hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => normalizeHeaderKey_(h));
  let idx = findColIndexByAliases_(hdr, ['user_id', 'userid', 'user', 'username', 'người dùng', 'tài khoản'], -1);
  if (idx === -1) {
    idx = lastCol;
    sheet.getRange(1, idx + 1).setValue('User_ID').setFontWeight('bold');
  }
  return idx;
}

function rowBelongsToUser_(rowUserIdVal, userId) {
  const owner = normalizeUserId_(rowUserIdVal);
  const target = normalizeUserId_(userId);
  if (!owner || !target) return false;
  return owner === target;
}

function getOrCreateDanhMucSheet_(ss) {
  let sheet = findSheetByAliases_(ss, ALIASES_DANH_MUC);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DANH_MUC);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS_DANH_MUC.length).setValues([HEADERS_DANH_MUC]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    ensureUserIdColumn_(sheet);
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

const USER_CATS_CACHE_PREFIX = 'USER_CATS_V1_';

function invalidateUserCategoriesCache_(userId) {
  try {
    if (userId) {
      CacheService.getScriptCache().remove(USER_CATS_CACHE_PREFIX + normalizeUserId_(userId));
    }
  } catch (_) {}
}

function getDanhMucSchemaFast_(ss) {
  const sheet = getOrCreateDanhMucSheet_(ss);
  const cache = CacheService.getScriptCache();
  const key = 'SCHEMA_DANHMUC_V1';
  try {
    const raw = cache.get(key);
    if (raw) {
      const p = JSON.parse(raw);
      if (p && typeof p.colIdx === 'number' && typeof p.userColIdx === 'number') {
        return { sheet: sheet, colIdx: p.colIdx, userColIdx: p.userColIdx, lastCol: p.lastCol };
      }
    }
  } catch (_) {}
  const colIdx = findTenDanhMucColIdx_(sheet);
  const userColIdx = ensureUserIdColumn_(sheet);
  const lastCol = Math.max(sheet.getLastColumn(), colIdx + 1, userColIdx + 1, 2);
  try {
    cache.put(key, JSON.stringify({ colIdx: colIdx, userColIdx: userColIdx, lastCol: lastCol }), 21600);
  } catch (_) {}
  return { sheet: sheet, colIdx: colIdx, userColIdx: userColIdx, lastCol: lastCol };
}

function addCustomCategory(token, rawCategory) {
  const user = requireUserSession_(token);
  const cat = String(rawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  if (!cat) {
    return { ok: false, message: 'Vui lòng nhập tên danh mục.', categories: getAllCategoriesList_(user.userId) };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3500)) {
    throw new Error('Hệ thống đang bận đồng bộ danh mục, thử lại sau 1 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const existing = getAllCategoriesList_(user.userId);
    const exists = existing.some(x => x.toLowerCase() === cat.toLowerCase());
    if (!exists) {
      const schema = getDanhMucSchemaFast_(ss);
      const sheet = schema.sheet;
      const nextRow = sheet.getLastRow() + 1;
      const newRow = new Array(schema.lastCol).fill('');
      newRow[schema.colIdx] = cat;
      newRow[schema.userColIdx] = user.userId;
      sheet.getRange(nextRow, 1, 1, schema.lastCol).setValues([newRow]);

      const updatedList = existing.concat([cat]);
      try {
        CacheService.getScriptCache().put(
          USER_CATS_CACHE_PREFIX + normalizeUserId_(user.userId),
          JSON.stringify(updatedList),
          600
        );
      } catch (_) {}
      return { ok: true, category: cat, categories: updatedList };
    }
    return { ok: true, category: cat, categories: existing };
  } finally {
    lock.releaseLock();
  }
}

function copyDefaultCategoriesForUser(token, sampleCategories) {
  const user = requireUserSession_(token);
  const defaults = Array.isArray(sampleCategories) && sampleCategories.length > 0
    ? sampleCategories
    : ['Hàng khô', 'Hàng lạnh', 'Sữa & Đồ uống', 'Bánh kẹo', 'Hóa mỹ phẩm'];
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const schema = getDanhMucSchemaFast_(ss);
    const sheet = schema.sheet;
    const existing = getAllCategoriesList_(user.userId);
    const seen = {};
    existing.forEach(c => { seen[c.toLowerCase()] = true; });

    const rowsToAdd = [];
    const addedNames = [];
    defaults.forEach(raw => {
      const clean = String(raw || '').replace(/[\u00A0\s]+/g, ' ').trim();
      if (clean && !seen[clean.toLowerCase()]) {
        seen[clean.toLowerCase()] = true;
        const r = new Array(schema.lastCol).fill('');
        r[schema.colIdx] = clean;
        r[schema.userColIdx] = user.userId;
        rowsToAdd.push(r);
        addedNames.push(clean);
      }
    });

    if (rowsToAdd.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAdd.length, schema.lastCol).setValues(rowsToAdd);
    }
    const updatedList = existing.concat(addedNames);
    try {
      CacheService.getScriptCache().put(
        USER_CATS_CACHE_PREFIX + normalizeUserId_(user.userId),
        JSON.stringify(updatedList),
        600
      );
    } catch (_) {}
    return {
      ok: true,
      addedCount: rowsToAdd.length,
      categories: updatedList
    };
  } finally {
    lock.releaseLock();
  }
}

function updateCustomCategory(token, oldRawCategory, newRawCategory) {
  const user = requireUserSession_(token);
  const oldCat = String(oldRawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  const newCat = String(newRawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  if (!oldCat || !newCat) {
    return { ok: false, message: 'Tên danh mục không được để trống.', categories: getAllCategoriesList_(user.userId) };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const schema = getDanhMucSchemaFast_(ss);
    const sheet = schema.sheet;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { ok: false, message: 'Chưa có danh mục nào để sửa.', categories: getAllCategoriesList_(user.userId) };
    }

    const existing = getAllCategoriesList_(user.userId, true);
    const duplicate = existing.some(x => x.toLowerCase() === newCat.toLowerCase() && x.toLowerCase() !== oldCat.toLowerCase());
    if (duplicate) {
      return { ok: false, message: 'Danh mục "' + newCat + '" đã tồn tại.', categories: existing };
    }

    const vals = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    let updatedCount = 0;
    for (let i = 0; i < vals.length; i++) {
      if (!rowBelongsToUser_(vals[i][schema.userColIdx], user.userId)) continue;
      const cur = String(vals[i][schema.colIdx] || '').replace(/[\u00A0\s]+/g, ' ').trim();
      if (cur.toLowerCase() === oldCat.toLowerCase()) {
        sheet.getRange(i + 2, schema.colIdx + 1).setValue(newCat);
        updatedCount++;
      }
    }

    const targetTabs = [findSheetByAliases_(ss, ALIASES_XUAT_TRA), findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA)];
    for (let t = 0; t < targetTabs.length; t++) {
      const sh = targetTabs[t];
      if (!sh || sh.getLastRow() < 2) continue;
      const uIdx = ensureUserIdColumn_(sh);
      const shVals = sh.getDataRange().getValues();
      const hdr = shVals[0].map(h => normalizeHeaderKey_(h));
      const cCat = findColIndexByAliases_(hdr, ['danh mục', 'danh_muc', 'tên danh mục'], 2);
      for (let r = 1; r < shVals.length; r++) {
        if (!rowBelongsToUser_(shVals[r][uIdx], user.userId)) continue;
        const cur = String(shVals[r][cCat] || '').replace(/[\u00A0\s]+/g, ' ').trim();
        if (cur.toLowerCase() === oldCat.toLowerCase()) {
          sh.getRange(r + 1, cCat + 1).setValue(newCat);
        }
      }
    }

    invalidateUserCategoriesCache_(user.userId);
    invalidateRecordsCache_(user.userId);
    return {
      ok: updatedCount > 0,
      message: updatedCount > 0 ? ('Đã cập nhật danh mục thành "' + newCat + '"') : 'Không tìm thấy danh mục cần sửa.',
      categories: getAllCategoriesList_(user.userId, true)
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteCustomCategory(token, rawCategory) {
  const user = requireUserSession_(token);
  const cat = String(rawCategory || '').replace(/[\u00A0\s]+/g, ' ').trim();
  if (!cat) {
    return { ok: false, message: 'Tên danh mục không hợp lệ.', categories: getAllCategoriesList_(user.userId) };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = findSheetByAliases_(ss, ALIASES_DANH_MUC);
    if (!sheet || sheet.getLastRow() < 2) {
      return { ok: false, message: 'Không tìm thấy danh mục để xóa.', categories: getAllCategoriesList_(user.userId) };
    }
    const schema = getDanhMucSchemaFast_(ss);
    const lastRow = sheet.getLastRow();
    const vals = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    let deletedCount = 0;

    for (let i = vals.length - 1; i >= 0; i--) {
      if (!rowBelongsToUser_(vals[i][schema.userColIdx], user.userId)) continue;
      const cur = String(vals[i][schema.colIdx] || '').replace(/[\u00A0\s]+/g, ' ').trim();
      if (cur.toLowerCase() === cat.toLowerCase()) {
        sheet.deleteRow(i + 2);
        deletedCount++;
      }
    }

    invalidateUserCategoriesCache_(user.userId);
    return {
      ok: deletedCount > 0,
      message: deletedCount > 0 ? ('Đã xóa danh mục "' + cat + '"') : 'Không tìm thấy danh mục cần xóa.',
      categories: getAllCategoriesList_(user.userId, true)
    };
  } finally {
    lock.releaseLock();
  }
}

function getAllCategoriesList_(userId, forceReload) {
  const uid = normalizeUserId_(userId);
  const cache = CacheService.getScriptCache();
  const cacheKey = USER_CATS_CACHE_PREFIX + uid;
  if (!forceReload && uid) {
    try {
      const raw = cache.get(cacheKey);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (_) {}
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = findSheetByAliases_(ss, ALIASES_DANH_MUC);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const colIdx = findTenDanhMucColIdx_(sheet);
  const userColIdx = ensureUserIdColumn_(sheet);
  const numRows = sheet.getLastRow() - 1;
  const vals = sheet.getRange(2, 1, numRows, sheet.getLastColumn()).getValues();
  const seen = {};
  const list = [];

  for (let i = 0; i < vals.length; i++) {
    if (!rowBelongsToUser_(vals[i][userColIdx], uid)) continue;
    const s = String(vals[i][colIdx] || '').replace(/[\u00A0\s]+/g, ' ').trim();
    if (!s) continue;
    const key = s.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      list.push(s);
    }
  }
  if (uid) {
    try {
      cache.put(cacheKey, JSON.stringify(list), 600);
    } catch (_) {}
  }
  return list;
}

// ==================== CACHE MASTER_TRACUU (DÙNG CHUNG) ====================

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

function invalidateRecordsCache_(userId) {
  try {
    if (userId) {
      const uid = normalizeUserId_(userId);
      CacheService.getScriptCache().removeAll([RECORDS_CACHE_PREFIX + uid, 'DUP_IDX_V1_' + uid]);
    }
  } catch (_) {}
}

function getCachedRecordsAndEvents_(ss, tz, userId, forceReload) {
  const cache = CacheService.getScriptCache();
  const cacheKey = RECORDS_CACHE_PREFIX + normalizeUserId_(userId);
  if (!forceReload) {
    try {
      const raw = cache.get(cacheKey);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.records) && Array.isArray(parsed.events)) {
          return parsed;
        }
      }
    } catch (_) {}
  }
  const fresh = collectRecordsAndEvents_(ss, tz, userId);
  try {
    const serialized = JSON.stringify(fresh);
    if (serialized && serialized.length < 95000) {
      cache.put(cacheKey, serialized, RECORDS_CACHE_TTL);
    }
  } catch (_) {}
  return fresh;
}

// ==================== MENU & TRIGGERS ====================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Quản lý HSD (Multi-User)')
    .addItem('Kiểm tra & Chuẩn hóa cột User_ID', 'initializeMultiUserSchema')
    .addItem('Làm ấm cache Master_TraCuu ngay', 'warmUpMasterTraCuuCacheMenu')
    .addItem('Làm mới bộ nhớ đệm Master_TraCuu', 'clearMasterTraCuuCache')
    .addItem('Kiểm tra tab Master_TraCuu', 'testMasterBarcodeConnection')
    .addToUi();
}

function initializeMultiUserSchema() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getOrCreateUsersSheet_(ss);
  getOrCreateSessionsSheet_(ss);
  const xtSheet = getOrCreateSheet_(ss, SHEET_XUAT_TRA, ALIASES_XUAT_TRA, HEADERS_XUAT_TRA);
  const koXtSheet = getOrCreateSheet_(ss, SHEET_KO_XUAT_TRA, ALIASES_KO_XUAT_TRA, HEADERS_KO_XUAT_TRA);
  const dmSheet = getOrCreateDanhMucSheet_(ss);
  ensureUserIdColumn_(xtSheet);
  ensureUserIdColumn_(koXtSheet);
  ensureUserIdColumn_(dmSheet);
  SpreadsheetApp.getUi().alert('Đã kiểm tra & chuẩn hóa xong các tab Users, Sessions và cột User_ID!');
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

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Quản lý HSD & Xuất trả (Multi-User)')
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

function warmUpMasterTraCuuCache(token, forceReload) {
  requireUserSession_(token);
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
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = findMasterTraCuuSheet_(ss);
  if (!masterSheet) {
    SpreadsheetApp.getUi().alert('Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '".');
    return;
  }
  const rows = loadMasterTraCuuRows_(masterSheet, true);
  SpreadsheetApp.getUi().alert('Đã làm ấm cache Master_TraCuu (' + rows.length + ' mã)');
}

// ==================== API CHÍNH (DỮ LIỆU & DANH MỤC RIÊNG THEO USER_ID) ====================

function getInitialData(token, forceReload) {
  const user = requireUserSession_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
  const reload = Boolean(forceReload);

  if (reload) {
    invalidateRecordsCache_(user.userId);
  }

  const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
  const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
  if (xtSheet) {
    normalizeSheetHeaders_(xtSheet);
    ensureUserIdColumn_(xtSheet);
  }
  if (koXtSheet) {
    normalizeSheetHeaders_(koXtSheet);
    ensureUserIdColumn_(koXtSheet);
  }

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
    category: '', // Không gán UOM làm danh mục riêng của user
    vatTu: item.vatTu,
    price: item.price,
    uom: item.uom,
    latestHsd: '',
    returnDays: null,
    fromMaster: true
  }));

  const parsed = getCachedRecordsAndEvents_(ss, tz, user.userId, reload);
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
      if (rec.category) seenBarcodes[matchKey].category = rec.category;
    } else {
      const fallbackItem = {
        barcode: rec.barcode,
        name: rec.name,
        category: rec.category || '',
        vatTu: '',
        price: '',
        uom: '',
        latestHsd: rec.hsdDisplay,
        returnDays: rec.returnDays,
        fromMaster: false
      };
      masterProducts.push(fallbackItem);
      seenBarcodes[rec.barcode] = fallbackItem;
    }
  });

  return {
    user: user,
    products: masterProducts,
    history: parsed.records.slice().reverse(),
    calendarEvents: parsed.events,
    categories: getAllCategoriesList_(user.userId, reload),
    masterInfo: masterInfo,
    masterWarning: masterSheet ? '' : ('Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '".')
  };
}

function lookupBarcodeInMaster(token, rawCode) {
  const user = requireUserSession_(token);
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
  let prevCategory = '';
  let sheetFallbackProduct = null;

  if (matchedItem || !masterSheet) {
    const parsed = getCachedRecordsAndEvents_(ss, tz, user.userId, false);
    for (let i = parsed.records.length - 1; i >= 0; i--) {
      const rec = parsed.records[i];
      const recClean = String(rec.barcode || '').replace(/^0+/, '');
      if (rec.barcode === code || (cleanTarget && recClean === cleanTarget)) {
        prevReturnDays = rec.returnDays;
        prevHsd = rec.hsdDisplay;
        prevCategory = rec.category || '';
        sheetFallbackProduct = {
          barcode: rec.barcode || code,
          name: rec.name,
          category: prevCategory,
          vatTu: '',
          nhaMay: '',
          price: '',
          uom: '',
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
        fileName: 'Dữ liệu đã lưu của ' + user.displayName,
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
      category: prevCategory,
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

function getSheetSchemaFast_(ss, sheet, defaultHeaders) {
  const name = sheet.getName();
  const cache = CacheService.getScriptCache();
  const cacheKey = 'SCHEMA_V1_' + name;
  try {
    const raw = cache.get(cacheKey);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed.uCol === 'number' && parsed.uCol >= 0) {
        return parsed;
      }
    }
  } catch (_) {}

  if (sheet.getLastRow() === 0 && defaultHeaders && defaultHeaders.length > 0) {
    sheet.getRange(1, 1, 1, defaultHeaders.length).setValues([defaultHeaders]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  const uCol = ensureUserIdColumn_(sheet);
  const lastCol = Math.max(1, sheet.getLastColumn());
  const hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const schema = {
    uCol: uCol,
    lastCol: lastCol,
    cBc: colIdx_(hdr, ['Barcode'], 0),
    cName: colIdx_(hdr, ['Tên sản phẩm', 'Ten_SP'], 1),
    cCat: colIdx_(hdr, ['Danh mục', 'Danh_Muc'], 2),
    cRetDate: colIdx_(hdr, ['Ngày dự tính', 'Ngay_Xuat_Tra'], 3),
    cHsd: colIdx_(hdr, ['HSD', 'Hạn sử dụng'], name === SHEET_XUAT_TRA ? 4 : 3),
    cStatus: colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], name === SHEET_XUAT_TRA ? 5 : 4)
  };
  try {
    cache.put(cacheKey, JSON.stringify(schema), 21600);
  } catch (_) {}
  return schema;
}

function getUserDuplicateIndex_(ss, tz, userId, forceRebuild) {
  const cache = CacheService.getScriptCache();
  const key = 'DUP_IDX_V1_' + normalizeUserId_(userId);
  if (!forceRebuild) {
    try {
      const raw = cache.get(key);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed;
      }
    } catch (_) {}
  }

  const parsed = getCachedRecordsAndEvents_(ss, tz, userId, Boolean(forceRebuild));
  const idx = { xt: {}, koxt: {} };
  (parsed.records || []).forEach(rec => {
    const bcClean = formatBarcodeCell_(rec.barcode).replace(/^0+/, '');
    const hsdDisp = String(rec.hsdDisplay || '').trim();
    if (!bcClean || !hsdDisp) return;
    const mapKey = bcClean + '|' + hsdDisp;
    if (rec.isReturnable) {
      idx.xt[mapKey] = String(rec.retDisplay || '').trim();
    } else {
      idx.koxt[mapKey] = true;
    }
  });

  try {
    const json = JSON.stringify(idx);
    if (json.length < 90000) cache.put(key, json, 600);
  } catch (_) {}
  return idx;
}

function updateUserDuplicateIndex_(userId, isReturnable, barcode, hsdDisplay, retDisplay) {
  try {
    const cache = CacheService.getScriptCache();
    const key = 'DUP_IDX_V1_' + normalizeUserId_(userId);
    const raw = cache.get(key);
    if (!raw) return;
    const idx = JSON.parse(raw);
    const bcClean = formatBarcodeCell_(barcode).replace(/^0+/, '');
    const mapKey = bcClean + '|' + String(hsdDisplay || '').trim();
    if (isReturnable) {
      idx.xt[mapKey] = String(retDisplay || '').trim();
    } else {
      idx.koxt[mapKey] = true;
    }
    cache.put(key, JSON.stringify(idx), 600);
  } catch (_) {}
}

function saveHsdRecord(token, payload) {
  const user = requireUserSession_(token);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3500)) {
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

    const dupIdx = getUserDuplicateIndex_(ss, tz, user.userId, false);
    const bcClean = formatBarcodeCell_(barcode).replace(/^0+/, '');
    const nameClean = String(name || '').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
    const mapKey = (bcClean || nameClean) + '|' + hsdDisplay;

    // Kiểm tra trùng CHÉO trên cả 2 bảng (Xuất trả & Ko Xuất trả) theo (Barcode + HSD)
    const existsInXt = Object.prototype.hasOwnProperty.call(dupIdx.xt, mapKey);
    const existsInKoXt = Boolean(dupIdx.koxt[mapKey]);

    if (existsInXt) {
      const existingRetDisp = dupIdx.xt[mapKey];
      if (!hasReturn) {
        return {
          ok: false,
          wrongMailDate: true,
          targetSheet: SHEET_XUAT_TRA,
          message: 'Trùng sản phẩm & khác ngày xuất trả! Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được lưu ở bảng "Xuất trả" với ngày báo mail ' + (existingRetDisp || '(trống)') + '.'
        };
      }
      if (existingRetDisp === retDisplay) {
        return {
          ok: false,
          duplicate: true,
          targetSheet: SHEET_XUAT_TRA,
          message: 'Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ', Ngày báo mail: ' + retDisplay + ') đã được bạn báo trước đó.'
        };
      } else {
        return {
          ok: false,
          wrongMailDate: true,
          targetSheet: SHEET_XUAT_TRA,
          message: 'Sai ngày xuất trả! Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được lưu với ngày báo mail ' + (existingRetDisp || '(trống)') + ', khác với ngày vừa nhập (' + retDisplay + ').'
        };
      }
    }

    if (existsInKoXt) {
      if (hasReturn) {
        return {
          ok: false,
          wrongMailDate: true,
          targetSheet: SHEET_KO_XUAT_TRA,
          message: 'Trùng sản phẩm & khác ngày xuất trả! Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã tồn tại ở bảng "Ko Xuất trả" (không có ngày xuất trả).'
        };
      }
      return {
        ok: false,
        duplicate: true,
        targetSheet: SHEET_KO_XUAT_TRA,
        message: 'Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được bạn báo trước đó.'
      };
    }

    let targetSheet;
    let recordId;

    if (hasReturn) {
      targetSheet = ss.getSheetByName(SHEET_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_XUAT_TRA, ALIASES_XUAT_TRA, HEADERS_XUAT_TRA);
      const schema = getSheetSchemaFast_(ss, targetSheet, HEADERS_XUAT_TRA);
      const nextRow = targetSheet.getLastRow() + 1;
      recordId = 'XT_' + nextRow;
      const statusMerged = formatMergedReturnStatus_('', '');
      const numCols = Math.max(schema.lastCol, schema.uCol + 1, 7);
      const xtRow = new Array(numCols).fill('');
      xtRow[0] = barcode;
      xtRow[1] = name;
      xtRow[2] = category;
      xtRow[3] = retDate;
      xtRow[4] = hsdDate;
      xtRow[5] = statusMerged;
      xtRow[schema.uCol] = user.userId;

      targetSheet.getRange(nextRow, 1, 1, numCols).setValues([xtRow]);
    } else {
      targetSheet = ss.getSheetByName(SHEET_KO_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_KO_XUAT_TRA, ALIASES_KO_XUAT_TRA, HEADERS_KO_XUAT_TRA);
      const schema = getSheetSchemaFast_(ss, targetSheet, HEADERS_KO_XUAT_TRA);
      const nextRow = targetSheet.getLastRow() + 1;
      recordId = 'KOXT_' + nextRow;
      const numCols = Math.max(schema.lastCol, schema.uCol + 1, 6);
      const koXtRow = new Array(numCols).fill('');
      koXtRow[0] = barcode;
      koXtRow[1] = name;
      koXtRow[2] = category;
      koXtRow[3] = hsdDate;
      koXtRow[4] = '';
      koXtRow[schema.uCol] = user.userId;

      targetSheet.getRange(nextRow, 1, 1, numCols).setValues([koXtRow]);
    }

    updateUserDuplicateIndex_(user.userId, hasReturn, barcode, hsdDisplay, retDisplay);
    invalidateRecordsCache_(user.userId);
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

function syncCalendarAndRemindersInBackground(token, skipGoogleCalendar) {
  const user = requireUserSession_(token);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1500)) {
    return { ok: true, skipped: true };
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    if (!skipGoogleCalendar) {
      try {
        syncAndroidCalendarEvents_(ss, tz, user.userId);
      } catch (_) {}
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function updateEventStatus(token, recordId, eventType, newStatus, meta) {
  const user = requireUserSession_(token);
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
        const uCol = ensureUserIdColumn_(xtSheet);
        const rowOwner = xtSheet.getRange(rowIdx, uCol + 1).getValue();
        if (rowBelongsToUser_(rowOwner, user.userId)) {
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
      }
    } else if (prefix === 'KOXT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
      if (koXtSheet && rowIdx <= koXtSheet.getLastRow()) {
        const uCol = ensureUserIdColumn_(koXtSheet);
        const rowOwner = koXtSheet.getRange(rowIdx, uCol + 1).getValue();
        if (rowBelongsToUser_(rowOwner, user.userId)) {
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
    }

    if (!updated && info.barcode) {
      const targetBc = formatBarcodeCell_(info.barcode);
      const targetHsd = String(info.hsdDisplay || '').trim();

      const xtSheet = findSheetByAliases_(ss, ALIASES_XUAT_TRA);
      if (xtSheet && xtSheet.getLastRow() > 1) {
        const uCol = ensureUserIdColumn_(xtSheet);
        const vals = xtSheet.getDataRange().getValues();
        const hdr = vals[0].map(h => String(h).trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 4);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 5);
        for (let i = vals.length - 1; i >= 1; i--) {
          if (!rowBelongsToUser_(vals[i][uCol], user.userId)) continue;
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
          const uCol = ensureUserIdColumn_(koXtSheet);
          const vals = koXtSheet.getDataRange().getValues();
          const hdr = vals[0].map(h => String(h).trim());
          const cBc = colIdx_(hdr, ['Barcode'], 0);
          const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 3);
          const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 4);
          for (let i = vals.length - 1; i >= 1; i--) {
            if (!rowBelongsToUser_(vals[i][uCol], user.userId)) continue;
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
        message: 'Không tìm thấy dòng thuộc tài khoản của bạn trên Google Sheets. Hãy bấm Sync.'
      };
    }

    SpreadsheetApp.flush();
    invalidateRecordsCache_(user.userId);
    return { ok: true, status: newStatus };
  } finally {
    lock.releaseLock();
  }
}

function deleteHsdRecord(token, recordId, meta) {
  const user = requireUserSession_(token);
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
        const uCol = ensureUserIdColumn_(xtSheet);
        const rowOwner = xtSheet.getRange(rowIdx, uCol + 1).getValue();
        if (rowBelongsToUser_(rowOwner, user.userId)) {
          const hdr = xtSheet.getRange(1, 1, 1, xtSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
          const cBc = colIdx_(hdr, ['Barcode'], 0);
          const rowBc = formatBarcodeCell_(xtSheet.getRange(rowIdx, cBc + 1).getValue());
          if (!info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode)) {
            xtSheet.deleteRow(rowIdx);
            deletedAny = true;
          }
        }
      }
    } else if (prefix === 'KOXT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
      if (koXtSheet && rowIdx <= koXtSheet.getLastRow()) {
        const uCol = ensureUserIdColumn_(koXtSheet);
        const rowOwner = koXtSheet.getRange(rowIdx, uCol + 1).getValue();
        if (rowBelongsToUser_(rowOwner, user.userId)) {
          const hdr = koXtSheet.getRange(1, 1, 1, koXtSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
          const cBc = colIdx_(hdr, ['Barcode'], 0);
          const rowBc = formatBarcodeCell_(koXtSheet.getRange(rowIdx, cBc + 1).getValue());
          if (!info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode)) {
            koXtSheet.deleteRow(rowIdx);
            deletedAny = true;
          }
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
        const uCol = ensureUserIdColumn_(sh);
        const vals = sh.getDataRange().getValues();
        for (let i = vals.length - 1; i >= 1; i--) {
          if (!rowBelongsToUser_(vals[i][uCol], user.userId)) continue;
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
      invalidateRecordsCache_(user.userId);
    }

    return { ok: deletedAny };
  } finally {
    lock.releaseLock();
  }
}

// ==================== LỌC DỮ LIỆU RIÊNG THEO TỪNG USER_ID ====================

function collectRecordsAndEvents_(ss, tz, userId) {
  const records = [];
  const events = [];

  const koXtSheet = findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
  if (koXtSheet && koXtSheet.getLastRow() > 1) {
    const uCol = ensureUserIdColumn_(koXtSheet);
    const vals = koXtSheet.getDataRange().getValues();
    const hdr = vals[0].map(h => String(h || '').trim());
    const cBc = colIdx_(hdr, ['Barcode'], 0);
    const cName = colIdx_(hdr, ['Tên sản phẩm', 'Ten_SP'], 1);
    const cCat = colIdx_(hdr, ['Danh mục', 'Danh_Muc'], 2);
    const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], 3);
    const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], 4);

    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      if (!rowBelongsToUser_(r[uCol], userId)) continue;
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
    const uCol = ensureUserIdColumn_(xtSheet);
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
      if (!rowBelongsToUser_(r[uCol], userId)) continue;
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

function syncAndroidCalendarEvents_(ss, tz, userId) {
  const calName = ANDROID_CALENDAR_NAME + ' (' + userId + ')';
  let cals = CalendarApp.getCalendarsByName(calName);
  let cal = cals && cals.length > 0 ? cals[0] : CalendarApp.createCalendar(calName, { timeZone: tz });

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

  const parsed = getCachedRecordsAndEvents_(ss, tz, userId, false);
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
      '[HSD_APP_TAG:' + userId + '_' + ev.eventId + ']'
    ].filter(Boolean).join('\n');

    const fullTag = userId + '_' + ev.eventId;
    activeTags[fullTag] = true;
    const prevEv = existingByTag[fullTag];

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

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action;
    const args = Array.isArray(body.args) ? body.args : [];

    const allowed = {
      loginUser: loginUser,
      registerUser: registerUser,
      logoutUser: logoutUser,
      changeUserPassword: changeUserPassword,
      getInitialData: getInitialData,
      warmUpMasterTraCuuCache: warmUpMasterTraCuuCache,
      lookupBarcodeInMaster: lookupBarcodeInMaster,
      saveHsdRecord: saveHsdRecord,
      syncCalendarAndRemindersInBackground: syncCalendarAndRemindersInBackground,
      updateEventStatus: updateEventStatus,
      deleteHsdRecord: deleteHsdRecord,
      addCustomCategory: addCustomCategory,
      copyDefaultCategoriesForUser: copyDefaultCategoriesForUser,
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
