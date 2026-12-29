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
const SHEET_NHOM_SP = 'Nhom_SanPham';
const SHEET_BAO_TRUOC = 'Bao_Truoc';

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
const HEADERS_NHOM_SP = ['User_ID', 'Date_Iso', 'Groups_Json', 'Updated_At'];
const HEADERS_BAO_TRUOC = ['User_ID', 'Item_Key', 'Advance_Days', 'Notify_Date_Iso', 'Updated_At'];
const HEADERS_MASTER_TRACUU = ['Vật tư', 'POS Article description', 'GTIN', 'Normal selling price', 'UOM'];

const MASTER_CACHE_KEY = 'MASTER_TRACUU_MAP_V1';
const MASTER_CACHE_META_KEY = 'MASTER_TRACUU_META_V1';
const MASTER_CACHE_TTL = 21600; // 6 giờ
const MASTER_CACHE_CHUNK_SIZE = 30000;

const RECORDS_CACHE_PREFIX = 'HSD_RECORDS_EVENTS_V4_';
const RECORDS_CACHE_TTL = 180; // 3 phút
const USER_DAYGROUPS_CACHE_PREFIX = 'USER_DAYGROUPS_V1_';
const USER_BAOTRUOC_CACHE_PREFIX = 'USER_BAOTRUOC_V1_';
const DUP_IDX_CACHE_TTL = 21600; // 6 giờ
const APP_TIMEZONE = 'Asia/Ho_Chi_Minh';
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

const USERS_CACHE_KEY = 'USERS_LOOKUP_V1';

function invalidateUsersCache_() {
  try {
    CacheService.getScriptCache().remove(USERS_CACHE_KEY);
  } catch (_) {}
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

function loadUsersListCached_(ss, forceReload) {
  const cache = CacheService.getScriptCache();
  if (!forceReload) {
    try {
      const raw = cache.get(USERS_CACHE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (_) {}
  }

  const sheet = getOrCreateUsersSheet_(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const cols = getUsersColMap_(sheet);
  const vals = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const list = [];
  for (let i = 0; i < vals.length; i++) {
    const rowUserId = normalizeUserId_(vals[i][cols.cUserId]);
    const rowDisplayName = String(vals[i][cols.cDisplayName] || '').trim();
    if (!rowUserId && !rowDisplayName) continue;
    list.push({
      userId: rowUserId,
      displayName: rowDisplayName,
      passwordHash: String(vals[i][cols.cPasswordHash] || '').trim(),
      role: String(vals[i][cols.cRole] || 'user').trim().toLowerCase(),
      active: isUserActive_(vals[i][cols.cActive])
    });
  }
  try {
    const json = JSON.stringify(list);
    if (json.length < 90000) cache.put(USERS_CACHE_KEY, json, 600);
  } catch (_) {}
  return list;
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

function registerUser(displayNameRaw, passwordRaw, includeInitialData, skipMasterProducts) {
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
    invalidateUsersCache_();

    const session = createUserSession_(ss, {
      userId: generatedUserId,
      username: displayName,
      displayName: displayName,
      role: 'user'
    });

    const resp = {
      ok: true,
      message: 'Đăng ký thành công! Mã User_ID của bạn là ' + generatedUserId,
      token: session.token,
      user: session.user
    };
    if (includeInitialData) {
      resp.initialData = buildInitialDataForUser_(ss, session.user, false, Boolean(skipMasterProducts));
    }
    return resp;
  } finally {
    lock.releaseLock();
  }
}

function loginUser(loginInputRaw, passwordRaw, includeInitialData, skipMasterProducts) {
  const rawInput = String(loginInputRaw || '').trim();
  const normIdInput = normalizeUserId_(rawInput);
  const lowerInput = rawInput.toLowerCase();
  const password = String(passwordRaw || '').trim();
  if (!rawInput || !password) {
    return { ok: false, message: 'Vui lòng nhập đầy đủ Tên đăng nhập và Mật khẩu.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let usersList = loadUsersListCached_(ss, false);
  if (usersList.length === 0) {
    usersList = loadUsersListCached_(ss, true);
  }
  if (usersList.length === 0) {
    return { ok: false, message: 'Chưa có tài khoản nào trong tab Users.' };
  }

  let matchedUser = null;
  for (let i = 0; i < usersList.length; i++) {
    const u = usersList[i];
    if ((u.displayName && u.displayName.toLowerCase() === lowerInput) || (u.userId && u.userId === normIdInput)) {
      matchedUser = u;
      break;
    }
  }

  if (!matchedUser) {
    usersList = loadUsersListCached_(ss, true);
    for (let i = 0; i < usersList.length; i++) {
      const u = usersList[i];
      if ((u.displayName && u.displayName.toLowerCase() === lowerInput) || (u.userId && u.userId === normIdInput)) {
        matchedUser = u;
        break;
      }
    }
  }

  if (!matchedUser) {
    return { ok: false, message: 'Không tìm thấy tài khoản "' + rawInput + '" trong tab Users.' };
  }

  if (!matchedUser.active) {
    return { ok: false, message: 'Tài khoản đang bị khóa (Active = FALSE). Liên hệ quản trị viên.' };
  }

  if (!verifyPasswordHash_(password, matchedUser.passwordHash)) {
    return { ok: false, message: 'Mật khẩu không chính xác.' };
  }

  const finalDisplay = matchedUser.displayName || matchedUser.userId;
  const session = createUserSession_(ss, {
    userId: matchedUser.userId,
    username: finalDisplay,
    displayName: finalDisplay,
    role: matchedUser.role || 'user'
  });

  const resp = {
    ok: true,
    token: session.token,
    user: session.user
  };
  if (includeInitialData) {
    resp.initialData = buildInitialDataForUser_(ss, session.user, false, Boolean(skipMasterProducts));
  }
  return resp;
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
    cleanupExpiredSessionsThrottled_(sessSheet);
  } catch (_) {}

  return { token: token, user: sessionData };
}

function cleanupExpiredSessionsThrottled_(sessSheet) {
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('SESS_CLEANUP_MARK_V1')) return;
    cache.put('SESS_CLEANUP_MARK_V1', '1', 21600);
    if (!sessSheet || sessSheet.getLastRow() <= 30) return;
    const nowMs = Date.now();
    const vals = sessSheet.getRange(2, 5, sessSheet.getLastRow() - 1, 1).getValues();
    let removed = 0;
    for (let i = vals.length - 1; i >= 0 && removed < 40; i--) {
      const expVal = vals[i][0];
      const expMs = expVal instanceof Date ? expVal.getTime() : parseVnDateTimeToMs_(expVal);
      if (expMs && expMs < nowMs) {
        sessSheet.deleteRow(i + 2);
        removed++;
      }
    }
  } catch (_) {}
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
      const nowMs = Date.now();
      if (!parsed.cachedAt || (nowMs - parsed.cachedAt) > 3600000) {
        parsed.cachedAt = nowMs;
        cache.put('SESSION_' + cleanToken, JSON.stringify(parsed), 21600);
      }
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
        let restoredRole = 'user';
        try {
          const usersList = loadUsersListCached_(ss, false);
          const foundUser = usersList.find(u => u.userId === userId);
          if (foundUser && foundUser.role) restoredRole = foundUser.role;
        } catch (_) {}
        const userObj = {
          userId: userId,
          username: String(vals[i][2] || userId).trim(),
          displayName: String(vals[i][3] || userId).trim(),
          role: restoredRole,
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
        invalidateUsersCache_();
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

// ==================== NHÓM SẢN PHẨM THEO NGÀY (THEO USER_ID) ====================

function getOrCreateNhomSpSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_NHOM_SP);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NHOM_SP);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS_NHOM_SP.length).setValues([HEADERS_NHOM_SP]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function invalidateUserDayGroupsCache_(userId) {
  try {
    if (userId) CacheService.getScriptCache().remove(USER_DAYGROUPS_CACHE_PREFIX + normalizeUserId_(userId));
  } catch (_) {}
}

function getUserDayGroups_(ss, userId, forceReload) {
  const uid = normalizeUserId_(userId);
  const result = {};
  if (!uid) return result;
  const cache = CacheService.getScriptCache();
  const cacheKey = USER_DAYGROUPS_CACHE_PREFIX + uid;
  if (!forceReload) {
    try {
      const raw = cache.get(cacheKey);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed;
      }
    } catch (_) {}
  }
  const sheet = ss.getSheetByName(SHEET_NHOM_SP);
  if (!sheet || sheet.getLastRow() < 2) {
    try { cache.put(cacheKey, '{}', 600); } catch (_) {}
    return result;
  }

  const numRows = sheet.getLastRow() - 1;
  const vals = sheet.getRange(2, 1, numRows, Math.max(4, sheet.getLastColumn())).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (!rowBelongsToUser_(vals[i][0], uid)) continue;
    const dateIso = String(vals[i][1] || '').trim();
    const rawJson = String(vals[i][2] || '').trim();
    if (!dateIso || !rawJson) continue;
    try {
      const parsed = JSON.parse(rawJson);
      if (Array.isArray(parsed) && parsed.length > 0) {
        result[dateIso] = parsed;
      }
    } catch (_) {}
  }
  try {
    const json = JSON.stringify(result);
    if (json.length < 90000) cache.put(cacheKey, json, 600);
  } catch (_) {}
  return result;
}

function saveDayProductGroups(token, dateIsoRaw, groupsRaw) {
  const user = requireUserSession_(token);
  const dateIso = String(dateIsoRaw || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateIso)) {
    return { ok: false, message: 'Ngày không hợp lệ.' };
  }

  const inputGroups = Array.isArray(groupsRaw) ? groupsRaw : [];
  const usedItemKeys = {};
  const sanitized = [];
  for (let i = 0; i < inputGroups.length; i++) {
    const g = inputGroups[i] || {};
    const name = String(g.name || '').replace(/[\u00A0\s]+/g, ' ').trim() || ('Nhóm ' + (sanitized.length + 1));
    const id = String(g.id || ('grp_' + (i + 1) + '_' + Date.now())).trim();
    const keys = [];
    if (Array.isArray(g.itemKeys)) {
      for (let k = 0; k < g.itemKeys.length; k++) {
        const ik = String(g.itemKeys[k] || '').trim();
        if (ik && !usedItemKeys[ik]) {
          usedItemKeys[ik] = true;
          keys.push(ik);
        }
      }
    }
    if (id === '__ungrouped_order__' && keys.length === 0) continue;
    sanitized.push({ id: id, name: name, itemKeys: keys });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    throw new Error('Hệ thống đang bận lưu nhóm, vui lòng thử lại sau 1 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const sheet = getOrCreateNhomSpSheet_(ss);
    const lastRow = sheet.getLastRow();
    let matchedRow = -1;

    if (lastRow >= 2) {
      const vals = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        if (rowBelongsToUser_(vals[i][0], user.userId) && String(vals[i][1] || '').trim() === dateIso) {
          matchedRow = i + 2;
          break;
        }
      }
    }

    if (sanitized.length === 0) {
      if (matchedRow >= 2) {
        sheet.deleteRow(matchedRow);
      }
      invalidateUserDayGroupsCache_(user.userId);
      return { ok: true, dateIso: dateIso, groups: [] };
    }

    const jsonStr = JSON.stringify(sanitized);
    const updatedAt = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
    const rowData = [user.userId, dateIso, jsonStr, updatedAt];
    const rowFormats = ['@', '@', '@', '@'];

    if (matchedRow >= 2) {
      sheet.getRange(matchedRow, 1, 1, 4).setNumberFormats([rowFormats]).setValues([rowData]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, 4).setNumberFormats([rowFormats]).setValues([rowData]);
    }

    invalidateUserDayGroupsCache_(user.userId);
    return { ok: true, dateIso: dateIso, groups: sanitized };
  } finally {
    lock.releaseLock();
  }
}


// ==================== BÁO TRƯỚC (THEO USER_ID) ====================

function getOrCreateBaoTruocSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_BAO_TRUOC);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_BAO_TRUOC);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS_BAO_TRUOC.length).setValues([HEADERS_BAO_TRUOC]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function invalidateUserBaoTruocCache_(userId) {
  try {
    if (userId) CacheService.getScriptCache().remove(USER_BAOTRUOC_CACHE_PREFIX + normalizeUserId_(userId));
  } catch (_) {}
}

function deleteBaoTruocRowsByKeys_(ss, userId, itemKeysRaw) {
  const uid = normalizeUserId_(userId);
  const keyList = (Array.isArray(itemKeysRaw) ? itemKeysRaw : [itemKeysRaw])
    .map(k => String(k || '').trim())
    .filter(Boolean);
  if (!uid || keyList.length === 0) return 0;

  const sheet = ss.getSheetByName(SHEET_BAO_TRUOC);
  if (!sheet || sheet.getLastRow() < 2) return 0;

  const keySet = {};
  keyList.forEach(k => { keySet[k] = true; });
  const lastRow = sheet.getLastRow();
  const vals = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  let deleted = 0;
  for (let i = vals.length - 1; i >= 0; i--) {
    if (rowBelongsToUser_(vals[i][0], uid) && keySet[String(vals[i][1] || '').trim()]) {
      sheet.deleteRow(i + 2);
      deleted++;
    }
  }
  if (deleted > 0) invalidateUserBaoTruocCache_(uid);
  return deleted;
}

function migrateBaoTruocKeyOnEdit_(ss, userId, oldKeyRaw, newKeyRaw, newBaseIso, tz) {
  const uid = normalizeUserId_(userId);
  const oldKey = String(oldKeyRaw || '').trim();
  const newKey = String(newKeyRaw || '').trim();
  if (!uid || !oldKey) return false;
  if (oldKey === newKey) return false;

  const sheet = ss.getSheetByName(SHEET_BAO_TRUOC);
  if (!sheet || sheet.getLastRow() < 2) return false;

  const lastRow = sheet.getLastRow();
  const vals = sheet.getRange(2, 1, lastRow - 1, Math.max(5, sheet.getLastColumn())).getValues();
  let changed = false;
  const updatedAt = Utilities.formatDate(new Date(), tz || APP_TIMEZONE, 'dd/MM/yyyy HH:mm');

  for (let i = vals.length - 1; i >= 0; i--) {
    if (!rowBelongsToUser_(vals[i][0], uid)) continue;
    if (String(vals[i][1] || '').trim() !== oldKey) continue;

    if (!newKey || !newBaseIso) {
      sheet.deleteRow(i + 2);
      changed = true;
    } else {
      const days = parseInt(vals[i][2], 10);
      if (Number.isInteger(days) && days > 0) {
        const newNotifyIso = addDaysIso_(newBaseIso, -days);
        if (newNotifyIso) {
          const rowData = [uid, newKey, String(days), newNotifyIso, updatedAt];
          sheet.getRange(i + 2, 1, 1, 5).setNumberFormats([['@', '@', '@', '@', '@']]).setValues([rowData]);
          changed = true;
        }
      }
    }
  }
  if (changed) invalidateUserBaoTruocCache_(uid);
  return changed;
}

function getUserBaoTruocMap_(ss, userId, forceReload) {
  const uid = normalizeUserId_(userId);
  const result = {};
  if (!uid) return result;
  const cache = CacheService.getScriptCache();
  const cacheKey = USER_BAOTRUOC_CACHE_PREFIX + uid;
  if (!forceReload) {
    try {
      const raw = cache.get(cacheKey);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed;
      }
    } catch (_) {}
  }
  const sheet = ss.getSheetByName(SHEET_BAO_TRUOC);
  if (!sheet || sheet.getLastRow() < 2) {
    try { cache.put(cacheKey, '{}', 600); } catch (_) {}
    return result;
  }

  const numRows = sheet.getLastRow() - 1;
  const vals = sheet.getRange(2, 1, numRows, Math.max(5, sheet.getLastColumn())).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (!rowBelongsToUser_(vals[i][0], uid)) continue;
    const itemKey = String(vals[i][1] || '').trim();
    const days = parseInt(vals[i][2], 10);
    const notifyDateIso = String(vals[i][3] || '').trim();
    const updatedAt = String(vals[i][4] || '').trim();
    if (!itemKey || !Number.isInteger(days) || days <= 0 || !/^\d{4}-\d{2}-\d{2}$/.test(notifyDateIso)) continue;
    result[itemKey] = {
      days: days,
      notifyDateIso: notifyDateIso,
      updatedAt: updatedAt
    };
  }
  try {
    const json = JSON.stringify(result);
    if (json.length < 90000) cache.put(cacheKey, json, 600);
  } catch (_) {}
  return result;
}

function saveBaoTruocItem(token, itemKeyRaw, advanceDaysRaw, notifyDateIsoRaw) {
  const user = requireUserSession_(token);
  const itemKey = String(itemKeyRaw || '').trim();
  if (!itemKey) {
    return { ok: false, message: 'Thiếu mã định danh sản phẩm.' };
  }

  const days = parseInt(advanceDaysRaw, 10);
  const notifyDateIso = String(notifyDateIsoRaw || '').trim();
  const isRemove = !Number.isInteger(days) || days <= 0 || !/^\d{4}-\d{2}-\d{2}$/.test(notifyDateIso);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    throw new Error('Hệ thống đang bận lưu Báo trước, vui lòng thử lại sau 1 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';
    const sheet = getOrCreateBaoTruocSheet_(ss);
    const lastRow = sheet.getLastRow();
    const matchedRows = [];

    if (lastRow >= 2) {
      const vals = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (rowBelongsToUser_(vals[i][0], user.userId) && String(vals[i][1] || '').trim() === itemKey) {
          matchedRows.push(i + 2);
        }
      }
    }

    if (isRemove) {
      for (let i = matchedRows.length - 1; i >= 0; i--) {
        sheet.deleteRow(matchedRows[i]);
      }
      invalidateUserBaoTruocCache_(user.userId);
      return { ok: true, removed: true, itemKey: itemKey };
    }

    const updatedAt = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
    const rowData = [user.userId, itemKey, String(days), notifyDateIso, updatedAt];
    const rowFormats = ['@', '@', '@', '@', '@'];

    if (matchedRows.length > 0) {
      // Xóa các dòng trùng nếu có, giữ lại dòng đầu tiên để cập nhật
      for (let i = matchedRows.length - 1; i >= 1; i--) {
        sheet.deleteRow(matchedRows[i]);
      }
      sheet.getRange(matchedRows[0], 1, 1, 5).setNumberFormats([rowFormats]).setValues([rowData]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, 5).setNumberFormats([rowFormats]).setValues([rowData]);
    }

    invalidateUserBaoTruocCache_(user.userId);
    return {
      ok: true,
      removed: false,
      itemKey: itemKey,
      entry: {
        days: days,
        notifyDateIso: notifyDateIso,
        updatedAt: updatedAt
      }
    };
  } finally {
    lock.releaseLock();
  }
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
  if (!json || json.length > MASTER_CACHE_CHUNK_SIZE * 60) return;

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

function invalidateRecordsOnlyCache_(userId) {
  try {
    if (userId) {
      const uid = normalizeUserId_(userId);
      CacheService.getScriptCache().remove(RECORDS_CACHE_PREFIX + uid);
    }
  } catch (_) {}
}

function buildDuplicateIndexFromRecords_(records) {
  const idx = { xt: {}, koxt: {} };
  (records || []).forEach(rec => {
    const bcClean = formatBarcodeCell_(rec.barcode).replace(/^0+/, '').toLowerCase();
    const nameClean = String(rec.name || '').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
    const hsdDisp = String(rec.hsdDisplay || '').trim();
    const idPart = bcClean || nameClean;
    if (!idPart || !hsdDisp) return;
    const mapKey = idPart + '|' + hsdDisp;
    if (rec.isReturnable) {
      idx.xt[mapKey] = String(rec.retDisplay || '').trim();
    } else {
      idx.koxt[mapKey] = true;
    }
  });
  return idx;
}

function saveUserDuplicateIndexToCache_(userId, idx) {
  try {
    if (!userId || !idx) return;
    const key = 'DUP_IDX_V1_' + normalizeUserId_(userId);
    const json = JSON.stringify(idx);
    if (json && json.length < 90000) {
      CacheService.getScriptCache().put(key, json, DUP_IDX_CACHE_TTL);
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
  getOrCreateNhomSpSheet_(ss);
  getOrCreateBaoTruocSheet_(ss);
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
  let output;
  try {
    output = HtmlService.createHtmlOutputFromFile('index');
  } catch (_) {
    output = HtmlService.createHtmlOutputFromFile('Index');
  }
  return output
    .setTitle('Quản lý HSD & Xuất trả (Multi-User)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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

function warmUpMasterTraCuuCacheSilent() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = findMasterTraCuuSheet_(ss);
  if (!masterSheet) return 0;
  return loadMasterTraCuuRows_(masterSheet, true).length;
}

function warmUpMasterTraCuuCacheMenu() {
  const count = warmUpMasterTraCuuCacheSilent();
  if (!count) {
    SpreadsheetApp.getUi().alert('Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '".');
    return;
  }
  SpreadsheetApp.getUi().alert('Đã làm ấm cache Master_TraCuu (' + count + ' mã)');
}

function addProductToMaster(token, payload) {
  requireUserSession_(token);
  const data = payload || {};
  const gtin = formatBarcodeCell_(data.gtin !== undefined ? data.gtin : data.barcode);
  const posDesc = String(data.posDesc !== undefined ? data.posDesc : (data.name || '')).replace(/[\u00A0\s]+/g, ' ').trim();
  const vatTu = formatBarcodeCell_(data.vatTu);
  const priceRaw = String(data.price !== undefined && data.price !== null ? data.price : '').replace(/[\u00A0\s]+/g, ' ').trim();
  const uom = String(data.uom || '').replace(/[\u00A0\s]+/g, ' ').trim();

  if (!gtin) {
    return { ok: false, message: 'Vui lòng nhập mã Barcode (GTIN).' };
  }
  if (!posDesc) {
    return { ok: false, message: 'Vui lòng nhập Tên sản phẩm (POS Article description).' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    throw new Error('Hệ thống đang bận cập nhật Master_TraCuu, vui lòng thử lại sau 2 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = findMasterTraCuuSheet_(ss);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_MASTER_TRACUU);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS_MASTER_TRACUU.length).setValues([HEADERS_MASTER_TRACUU]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }

    const lastCol = Math.max(sheet.getLastColumn(), HEADERS_MASTER_TRACUU.length);
    const hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => normalizeHeaderKey_(h));
    const cVatTu = findColIndexByAliases_(hdr, ['vật tư', 'vât tư', 'vat tu', 'ma vat tu', 'mã vật tư'], 0);
    const cPosDesc = findColIndexByAliases_(hdr, ['pos article description', 'tên sản phẩm', 'ten_sp', 'ten sp'], 1);
    const cGtin = findColIndexByAliases_(hdr, ['gtin', 'barcode', 'mã vạch'], 2);
    const cPrice = findColIndexByAliases_(hdr, ['normal selling price', 'giá bán', 'gia ban'], 3);
    const cUom = findColIndexByAliases_(hdr, ['uom', 'danh mục', 'danh_muc', 'đơn vị'], 4);

    // Kiểm tra trùng GTIN trong danh mục Master_TraCuu
    const masterRows = loadMasterTraCuuRows_(sheet, false);
    const cleanTarget = gtin.replace(/^0+/, '');
    for (let i = 0; i < masterRows.length; i++) {
      const item = masterRows[i];
      const itemGtinClean = String(item.gtin || '').replace(/^0+/, '');
      if (item.gtin === gtin || (cleanTarget && itemGtinClean === cleanTarget)) {
        return {
          ok: false,
          duplicate: true,
          message: 'Mã Barcode "' + gtin + '" đã tồn tại trong Master_TraCuu: "' + item.posDesc + '".',
          product: {
            barcode: item.gtin || gtin,
            name: item.posDesc,
            category: '',
            vatTu: item.vatTu || '',
            price: item.price || '',
            uom: item.uom || '',
            latestHsd: '',
            returnDays: null,
            fromMaster: true
          }
        };
      }
    }

    const numCols = Math.max(lastCol, cVatTu + 1, cPosDesc + 1, cGtin + 1, cPrice + 1, cUom + 1, 5);
    const newRow = new Array(numCols).fill('');
    const formats = new Array(numCols).fill('@');

    newRow[cVatTu] = vatTu;
    newRow[cPosDesc] = posDesc;
    newRow[cGtin] = gtin;
    newRow[cUom] = uom;

    if (priceRaw !== '') {
      const numericPrice = priceRaw.replace(/,/g, '');
      if (/^\d+(?:\.\d+)?$/.test(numericPrice)) {
        newRow[cPrice] = Number(numericPrice);
        formats[cPrice] = '#,##0';
      } else {
        newRow[cPrice] = priceRaw;
      }
    }

    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, numCols)
      .setNumberFormats([formats])
      .setValues([newRow]);

    // Cập nhật ngay vào cache chung 6h của Master_TraCuu để mọi tài khoản tra cứu thấy liền
    const updatedMasterRows = masterRows.concat([{
      vatTu: vatTu,
      gtin: gtin,
      posDesc: posDesc,
      price: priceRaw,
      uom: uom
    }]);
    writeMasterCache_(updatedMasterRows);

    return {
      ok: true,
      message: 'Đã lưu "' + posDesc + '" vào tab Master_TraCuu!',
      product: {
        barcode: gtin,
        name: posDesc,
        category: '',
        vatTu: vatTu,
        price: priceRaw,
        uom: uom,
        latestHsd: '',
        returnDays: null,
        fromMaster: true
      }
    };
  } finally {
    lock.releaseLock();
  }
}

// ==================== API CHÍNH (DỮ LIỆU & DANH MỤC RIÊNG THEO USER_ID) ====================

function getInitialData(token, forceReload, skipMasterProducts) {
  const user = requireUserSession_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return buildInitialDataForUser_(ss, user, Boolean(forceReload), Boolean(skipMasterProducts));
}

function buildInitialDataForUser_(ss, user, reload, skipMasterProducts) {
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';

  if (reload) {
    invalidateRecordsCache_(user.userId);
  }

  const parsed = getCachedRecordsAndEvents_(ss, tz, user.userId, reload);
  saveUserDuplicateIndexToCache_(user.userId, buildDuplicateIndexFromRecords_(parsed.records));
  const categories = getAllCategoriesList_(user.userId, reload);
  const dayGroups = getUserDayGroups_(ss, user.userId, reload);
  const baoTruocMap = getUserBaoTruocMap_(ss, user.userId, reload);

  let masterProducts = [];
  let masterInfo = null;
  let masterWarning = '';

  if (!skipMasterProducts) {
    const masterSheet = findMasterTraCuuSheet_(ss);
    const masterRows = loadMasterTraCuuRows_(masterSheet, reload);
    masterInfo = masterSheet ? {
      fileName: SHEET_MASTER_TRACUU,
      updatedAt: reload ? 'Vừa làm mới Cache 6h' : 'Cache 6h',
      totalRows: masterRows.length
    } : null;
    if (!masterSheet) {
      masterWarning = 'Không tìm thấy tab "' + SHEET_MASTER_TRACUU + '".';
    }

    masterProducts = masterRows.map(item => ({
      barcode: item.gtin || item.vatTu,
      name: item.posDesc,
      category: '',
      vatTu: item.vatTu,
      price: item.price,
      uom: item.uom,
      latestHsd: '',
      returnDays: null,
      fromMaster: true
    }));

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
  }

  return {
    user: user,
    products: masterProducts,
    masterSkipped: Boolean(skipMasterProducts),
    history: parsed.records.slice().reverse(),
    calendarEvents: parsed.events,
    categories: categories,
    dayGroups: dayGroups,
    baoTruocMap: baoTruocMap,
    masterInfo: masterInfo,
    masterWarning: masterWarning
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

function getSheetSchemaFast_(ss, sheet, defaultHeaders, isXuatTra) {
  const name = sheet.getName();
  const isXt = typeof isXuatTra === 'boolean' ? isXuatTra : (normalizeHeaderKey_(name) === normalizeHeaderKey_(SHEET_XUAT_TRA));
  const cache = CacheService.getScriptCache();
  const cacheKey = 'SCHEMA_V2_' + name;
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
    cHsd: colIdx_(hdr, ['HSD', 'Hạn sử dụng'], isXt ? 4 : 3),
    cStatus: colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], isXt ? 5 : 4)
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
  const idx = buildDuplicateIndexFromRecords_(parsed.records);
  saveUserDuplicateIndexToCache_(userId, idx);
  return idx;
}

function saveHsdRecord(token, payload) {
  const batchRes = saveHsdRecordsBatch(token, [payload]);
  if (batchRes && Array.isArray(batchRes.results) && batchRes.results.length > 0) {
    return batchRes.results[0];
  }
  return { ok: false, message: 'Không nhận được kết quả lưu từ máy chủ.' };
}

function saveHsdRecordsBatch(token, payloadsRaw) {
  const payloads = Array.isArray(payloadsRaw) ? payloadsRaw : [];
  if (payloads.length === 0) {
    return { ok: true, results: [] };
  }

  const cleanToken = String(token || '').trim();
  if (!cleanToken) {
    throw new Error('AUTH_REQUIRED: Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
  }

  // Gom đọc cache phiên + schema 2 bảng (+ dupIdx nếu có gợi ý userId) trong 1 lần gọi cache.getAll
  const cache = CacheService.getScriptCache();
  const firstHintUid = normalizeUserId_(payloads[0] && payloads[0].userIdHint);
  const prefetchKeys = [
    'SESSION_' + cleanToken,
    'SCHEMA_V2_' + SHEET_XUAT_TRA,
    'SCHEMA_V2_' + SHEET_KO_XUAT_TRA
  ];
  if (firstHintUid) {
    prefetchKeys.push('DUP_IDX_V1_' + firstHintUid);
  }

  let prefetched = {};
  try {
    prefetched = cache.getAll(prefetchKeys) || {};
  } catch (_) {
    prefetched = {};
  }

  let user = null;
  const cachedSessRaw = prefetched['SESSION_' + cleanToken];
  if (cachedSessRaw) {
    try {
      const parsedSess = JSON.parse(cachedSessRaw);
      if (parsedSess && (!parsedSess.expiresAt || parsedSess.expiresAt > Date.now())) {
        parsedSess.userId = normalizeUserId_(parsedSess.userId);
        user = parsedSess;
      }
    } catch (_) {}
  }
  if (!user) {
    user = requireUserSession_(cleanToken);
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    throw new Error('Hệ thống đang bận đồng bộ, vui lòng thử lại sau 2 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = APP_TIMEZONE;
    const now = new Date();
    const createdAt = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm');

    // Lấy chỉ mục chống trùng từ prefetch (nếu khớp đúng userId đã xác thực) hoặc từ cache/sheet
    let dupIdx = null;
    if (firstHintUid && firstHintUid === user.userId) {
      const prefDupRaw = prefetched['DUP_IDX_V1_' + user.userId];
      if (prefDupRaw) {
        try {
          const parsedDup = JSON.parse(prefDupRaw);
          if (parsedDup && typeof parsedDup === 'object' && parsedDup.xt && parsedDup.koxt) {
            dupIdx = parsedDup;
          }
        } catch (_) {}
      }
    }
    if (!dupIdx) {
      dupIdx = getUserDuplicateIndex_(ss, tz, user.userId, false);
    }

    const results = new Array(payloads.length);
    const xtItems = [];
    const koXtItems = [];

    for (let i = 0; i < payloads.length; i++) {
      const payload = payloads[i] || {};
      const barcode = formatBarcodeCell_(payload.barcode);
      const name = String(payload.name || '').trim();
      const category = String(payload.category || '').trim();
      if (!category) {
        results[i] = { ok: false, message: 'Vui lòng chọn 1 danh mục sản phẩm trước khi lưu.' };
        continue;
      }

      const hsdIso = String(payload.hsdIso || '').trim();
      const hsdDate = parseIsoToDate_(hsdIso);
      if (!hsdDate) {
        results[i] = { ok: false, message: 'Hạn sử dụng (hsdIso) không hợp lệ.' };
        continue;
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
        results[i] = {
          ok: false,
          wrongMailDate: true,
          message: 'Sai ngày báo mail: Ngày dự tính báo mail (' + (retDisplay || retIso || 'trống') + ') phải trước ngày HSD (' + hsdDisplay + ').'
        };
        continue;
      }

      const bcClean = barcode.replace(/^0+/, '').toLowerCase();
      const nameClean = String(name || '').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
      const mapKey = (bcClean || nameClean) + '|' + hsdDisplay;

      const existsInXt = Object.prototype.hasOwnProperty.call(dupIdx.xt, mapKey);
      const existsInKoXt = Boolean(dupIdx.koxt[mapKey]);

      if (existsInXt) {
        const existingRetDisp = dupIdx.xt[mapKey];
        if (!hasReturn) {
          results[i] = {
            ok: false,
            wrongMailDate: true,
            targetSheet: SHEET_XUAT_TRA,
            message: 'Trùng sản phẩm & khác ngày xuất trả! Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được lưu ở bảng "Xuất trả" với ngày báo mail ' + (existingRetDisp || '(trống)') + '.'
          };
        } else if (existingRetDisp === retDisplay) {
          results[i] = {
            ok: false,
            duplicate: true,
            targetSheet: SHEET_XUAT_TRA,
            message: 'Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ', Ngày báo mail: ' + retDisplay + ') đã được bạn báo trước đó.'
          };
        } else {
          results[i] = {
            ok: false,
            wrongMailDate: true,
            targetSheet: SHEET_XUAT_TRA,
            message: 'Sai ngày xuất trả! Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được lưu với ngày báo mail ' + (existingRetDisp || '(trống)') + ', khác với ngày vừa nhập (' + retDisplay + ').'
          };
        }
        continue;
      }

      if (existsInKoXt) {
        if (hasReturn) {
          results[i] = {
            ok: false,
            wrongMailDate: true,
            targetSheet: SHEET_KO_XUAT_TRA,
            message: 'Trùng sản phẩm & khác ngày xuất trả! Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã tồn tại ở bảng "Ko Xuất trả" (không có ngày xuất trả).'
          };
        } else {
          results[i] = {
            ok: false,
            duplicate: true,
            targetSheet: SHEET_KO_XUAT_TRA,
            message: 'Sản phẩm "' + name + '" (Mã: ' + barcode + ', HSD: ' + hsdDisplay + ') đã được bạn báo trước đó.'
          };
        }
        continue;
      }

      // Đánh dấu ngay trong dupIdx để chặn trùng ngay cả giữa các mã trong cùng 1 batch
      if (hasReturn) {
        dupIdx.xt[mapKey] = retDisplay;
        xtItems.push({
          idx: i,
          barcode: barcode,
          name: name,
          category: category,
          hsdIso: hsdIso,
          hsdDate: hsdDate,
          hsdDisplay: hsdDisplay,
          retIso: retIso,
          retDate: retDate,
          retDisplay: retDisplay,
          parsedReturn: parsedReturn
        });
      } else {
        dupIdx.koxt[mapKey] = true;
        koXtItems.push({
          idx: i,
          barcode: barcode,
          name: name,
          category: category,
          hsdIso: hsdIso,
          hsdDate: hsdDate,
          hsdDisplay: hsdDisplay
        });
      }
    }

    let wroteAny = false;

    // Ghi toàn bộ dòng Xuất trả trong 1 lần gọi Sheets API
    if (xtItems.length > 0) {
      const targetSheet = ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_XUAT_TRA, ALIASES_XUAT_TRA, HEADERS_XUAT_TRA);
      let schema = null;
      if (targetSheet.getName() === SHEET_XUAT_TRA && prefetched['SCHEMA_V2_' + SHEET_XUAT_TRA]) {
        try { schema = JSON.parse(prefetched['SCHEMA_V2_' + SHEET_XUAT_TRA]); } catch (_) {}
      }
      if (!schema || typeof schema.uCol !== 'number' || schema.uCol < 0) {
        schema = getSheetSchemaFast_(ss, targetSheet, HEADERS_XUAT_TRA, true);
      }

      const startRow = targetSheet.getLastRow() + 1;
      const numCols = Math.max(schema.lastCol, schema.uCol + 1, 7);
      const statusMerged = formatMergedReturnStatus_('', '');
      const rowsValues = [];
      const rowsFormats = [];

      for (let k = 0; k < xtItems.length; k++) {
        const it = xtItems[k];
        const rowNum = startRow + k;
        const recordId = 'XT_' + rowNum;
        const xtRow = new Array(numCols).fill('');
        const xtFormats = new Array(numCols).fill('@');
        xtRow[schema.cBc] = it.barcode;
        xtRow[schema.cName] = it.name;
        xtRow[schema.cCat] = it.category;
        xtRow[schema.cRetDate] = it.retDate;
        xtRow[schema.cHsd] = it.hsdDate;
        xtRow[schema.cStatus] = statusMerged;
        xtRow[schema.uCol] = user.userId;
        xtFormats[schema.cRetDate] = 'dd/mm/yyyy';
        xtFormats[schema.cHsd] = 'dd/mm/yyyy';
        rowsValues.push(xtRow);
        rowsFormats.push(xtFormats);

        results[it.idx] = {
          ok: true,
          targetSheet: targetSheet.getName(),
          record: {
            id: recordId,
            barcode: it.barcode,
            name: it.name,
            category: it.category,
            hsdDisplay: it.hsdDisplay,
            returnDays: it.parsedReturn,
            retDisplay: it.retDisplay,
            createdAt: createdAt,
            isReturnable: true,
            targetSheet: targetSheet.getName(),
            greenStatus: '',
            redStatus: '',
            rawStatusText: statusMerged
          },
          calendarEvents: [
            {
              eventId: recordId + '__green',
              recordId: recordId,
              barcode: it.barcode,
              name: it.name,
              category: it.category,
              type: 'green',
              dateIso: it.retIso,
              dateDisplay: it.retDisplay,
              hsdIso: it.hsdIso,
              hsdDisplay: it.hsdDisplay,
              hsdShort: it.hsdDisplay.slice(0, 5),
              retDisplay: it.retDisplay,
              returnDays: it.parsedReturn,
              note: '',
              status: '',
              createdAt: createdAt
            },
            {
              eventId: recordId + '__red',
              recordId: recordId,
              barcode: it.barcode,
              name: it.name,
              category: it.category,
              type: 'red',
              dateIso: it.hsdIso,
              dateDisplay: it.hsdDisplay,
              hsdIso: it.hsdIso,
              hsdDisplay: it.hsdDisplay,
              hsdShort: it.hsdDisplay.slice(0, 5),
              retDisplay: it.retDisplay,
              returnDays: it.parsedReturn,
              note: '',
              status: '',
              createdAt: createdAt
            }
          ]
        };
      }

      targetSheet.getRange(startRow, 1, rowsValues.length, numCols)
        .setNumberFormats(rowsFormats)
        .setValues(rowsValues);
      wroteAny = true;
    }

    // Ghi toàn bộ dòng Ko Xuất trả trong 1 lần gọi Sheets API
    if (koXtItems.length > 0) {
      const targetSheet = ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_KO_XUAT_TRA, ALIASES_KO_XUAT_TRA, HEADERS_KO_XUAT_TRA);
      let schema = null;
      if (targetSheet.getName() === SHEET_KO_XUAT_TRA && prefetched['SCHEMA_V2_' + SHEET_KO_XUAT_TRA]) {
        try { schema = JSON.parse(prefetched['SCHEMA_V2_' + SHEET_KO_XUAT_TRA]); } catch (_) {}
      }
      if (!schema || typeof schema.uCol !== 'number' || schema.uCol < 0) {
        schema = getSheetSchemaFast_(ss, targetSheet, HEADERS_KO_XUAT_TRA, false);
      }

      const startRow = targetSheet.getLastRow() + 1;
      const numCols = Math.max(schema.lastCol, schema.uCol + 1, 6);
      const rowsValues = [];
      const rowsFormats = [];

      for (let k = 0; k < koXtItems.length; k++) {
        const it = koXtItems[k];
        const rowNum = startRow + k;
        const recordId = 'KOXT_' + rowNum;
        const koXtRow = new Array(numCols).fill('');
        const koXtFormats = new Array(numCols).fill('@');
        koXtRow[schema.cBc] = it.barcode;
        koXtRow[schema.cName] = it.name;
        koXtRow[schema.cCat] = it.category;
        koXtRow[schema.cHsd] = it.hsdDate;
        koXtRow[schema.cStatus] = '';
        koXtRow[schema.uCol] = user.userId;
        koXtFormats[schema.cHsd] = 'dd/mm/yyyy';
        rowsValues.push(koXtRow);
        rowsFormats.push(koXtFormats);

        results[it.idx] = {
          ok: true,
          targetSheet: targetSheet.getName(),
          record: {
            id: recordId,
            barcode: it.barcode,
            name: it.name,
            category: it.category,
            hsdDisplay: it.hsdDisplay,
            returnDays: null,
            retDisplay: '',
            createdAt: createdAt,
            isReturnable: false,
            targetSheet: targetSheet.getName(),
            greenStatus: '',
            redStatus: '',
            rawStatusText: ''
          },
          calendarEvents: [
            {
              eventId: recordId + '__red',
              recordId: recordId,
              barcode: it.barcode,
              name: it.name,
              category: it.category,
              type: 'red',
              dateIso: it.hsdIso,
              dateDisplay: it.hsdDisplay,
              hsdIso: it.hsdIso,
              hsdDisplay: it.hsdDisplay,
              hsdShort: it.hsdDisplay.slice(0, 5),
              retDisplay: '',
              returnDays: 0,
              note: '',
              status: '',
              createdAt: createdAt
            }
          ]
        };
      }

      targetSheet.getRange(startRow, 1, rowsValues.length, numCols)
        .setNumberFormats(rowsFormats)
        .setValues(rowsValues);
      wroteAny = true;
    }

    if (wroteAny) {
      saveUserDuplicateIndexToCache_(user.userId, dupIdx);
      invalidateRecordsOnlyCache_(user.userId);
    }

    return { ok: true, results: results };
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
      const xtSheet = ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA);
      if (xtSheet && rowIdx <= xtSheet.getLastRow()) {
        const schema = getSheetSchemaFast_(ss, xtSheet, HEADERS_XUAT_TRA, true);
        const rowVals = xtSheet.getRange(rowIdx, 1, 1, Math.max(schema.lastCol, schema.uCol + 1)).getValues()[0];
        if (rowBelongsToUser_(rowVals[schema.uCol], user.userId)) {
          const rowBc = formatBarcodeCell_(rowVals[schema.cBc]);
          const rowHsdIso = parseSheetDateToIso_(rowVals[schema.cHsd], tz);
          const rowHsdDisp = rowHsdIso ? formatIsoToDisplay_(rowHsdIso) : '';
          const bcOk = !info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode);
          const hsdOk = !info.hsdDisplay || !rowHsdDisp || rowHsdDisp === String(info.hsdDisplay).trim();
          if (bcOk && hsdOk) {
            const parsedSt = parseMergedReturnStatus_(rowVals[schema.cStatus]);
            if (eventType === 'green') parsedSt.green = newStatus;
            else parsedSt.red = newStatus;
            xtSheet.getRange(rowIdx, schema.cStatus + 1).setValue(formatMergedReturnStatus_(parsedSt.green, parsedSt.red));
            updated = true;
          }
        }
      }
    } else if (prefix === 'KOXT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const koXtSheet = ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
      if (koXtSheet && rowIdx <= koXtSheet.getLastRow()) {
        const schema = getSheetSchemaFast_(ss, koXtSheet, HEADERS_KO_XUAT_TRA, false);
        const rowVals = koXtSheet.getRange(rowIdx, 1, 1, Math.max(schema.lastCol, schema.uCol + 1)).getValues()[0];
        if (rowBelongsToUser_(rowVals[schema.uCol], user.userId)) {
          const rowBc = formatBarcodeCell_(rowVals[schema.cBc]);
          const rowHsdIso = parseSheetDateToIso_(rowVals[schema.cHsd], tz);
          const rowHsdDisp = rowHsdIso ? formatIsoToDisplay_(rowHsdIso) : '';
          const bcOk = !info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode);
          const hsdOk = !info.hsdDisplay || !rowHsdDisp || rowHsdDisp === String(info.hsdDisplay).trim();
          if (bcOk && hsdOk) {
            koXtSheet.getRange(rowIdx, schema.cStatus + 1).setValue(statusCodeToLabel_(newStatus));
            updated = true;
          }
        }
      }
    }

    if (!updated && (info.barcode || info.name)) {
      const targetBc = formatBarcodeCell_(info.barcode);
      const targetName = String(info.name || '').normalize('NFC').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
      const targetHsd = String(info.hsdDisplay || '').trim();
      const searchOrder = prefix === 'KOXT' ? ['KOXT', 'XT'] : ['XT', 'KOXT'];

      for (let sIdx = 0; sIdx < searchOrder.length && !updated; sIdx++) {
        const isXt = searchOrder[sIdx] === 'XT';
        const sh = findSheetByAliases_(ss, isXt ? ALIASES_XUAT_TRA : ALIASES_KO_XUAT_TRA);
        if (!sh || sh.getLastRow() <= 1) continue;
        const uCol = ensureUserIdColumn_(sh);
        const vals = sh.getDataRange().getValues();
        const hdr = vals[0].map(h => String(h || '').trim());
        const cBc = colIdx_(hdr, ['Barcode'], 0);
        const cName = colIdx_(hdr, ['Tên sản phẩm', 'Ten_SP'], 1);
        const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], isXt ? 4 : 3);
        const cStatus = colIdx_(hdr, ['Trạng thái', 'Trang_Thai'], isXt ? 5 : 4);
        for (let i = 1; i < vals.length; i++) {
          if (!rowBelongsToUser_(vals[i][uCol], user.userId)) continue;
          const rBc = formatBarcodeCell_(vals[i][cBc]);
          const rName = String(vals[i][cName] || '').normalize('NFC').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
          const rHsdIso = parseSheetDateToIso_(vals[i][cHsd], tz);
          const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
          const prodMatch = targetBc ? barcodesMatch_(rBc, targetBc) : (targetName && rName === targetName);
          if (prodMatch && (!targetHsd || rHsdDisp === targetHsd)) {
            if (isXt) {
              const parsedSt = parseMergedReturnStatus_(vals[i][cStatus]);
              if (eventType === 'green') parsedSt.green = newStatus;
              else parsedSt.red = newStatus;
              sh.getRange(i + 1, cStatus + 1).setValue(formatMergedReturnStatus_(parsedSt.green, parsedSt.red));
            } else {
              sh.getRange(i + 1, cStatus + 1).setValue(statusCodeToLabel_(newStatus));
            }
            updated = true;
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

    let baoTruocCleared = false;
    if (newStatus === 'het') {
      const keysToClear = [];
      if (info.itemKey) keysToClear.push(String(info.itemKey).trim());
      if (Array.isArray(info.itemKeys)) {
        info.itemKeys.forEach(k => {
          const clean = String(k || '').trim();
          if (clean && keysToClear.indexOf(clean) === -1) keysToClear.push(clean);
        });
      }
      if (keysToClear.length > 0) {
        try {
          deleteBaoTruocRowsByKeys_(ss, user.userId, keysToClear);
          baoTruocCleared = true;
        } catch (_) {}
      }
    }

    SpreadsheetApp.flush();
    invalidateRecordsCache_(user.userId);
    return { ok: true, status: newStatus, baoTruocCleared: baoTruocCleared };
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
      const xtSheet = ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA);
      if (xtSheet && rowIdx <= xtSheet.getLastRow()) {
        const schema = getSheetSchemaFast_(ss, xtSheet, HEADERS_XUAT_TRA, true);
        const rowVals = xtSheet.getRange(rowIdx, 1, 1, Math.max(schema.lastCol, schema.uCol + 1)).getValues()[0];
        if (rowBelongsToUser_(rowVals[schema.uCol], user.userId)) {
          const rowBc = formatBarcodeCell_(rowVals[schema.cBc]);
          const rowHsdIso = parseSheetDateToIso_(rowVals[schema.cHsd], tz);
          const rowHsdDisp = rowHsdIso ? formatIsoToDisplay_(rowHsdIso) : '';
          const bcOk = !info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode);
          const hsdOk = !info.hsdDisplay || !rowHsdDisp || rowHsdDisp === String(info.hsdDisplay).trim();
          if (bcOk && hsdOk) {
            xtSheet.deleteRow(rowIdx);
            deletedAny = true;
          }
        }
      }
    } else if (prefix === 'KOXT' && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const koXtSheet = ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA);
      if (koXtSheet && rowIdx <= koXtSheet.getLastRow()) {
        const schema = getSheetSchemaFast_(ss, koXtSheet, HEADERS_KO_XUAT_TRA, false);
        const rowVals = koXtSheet.getRange(rowIdx, 1, 1, Math.max(schema.lastCol, schema.uCol + 1)).getValues()[0];
        if (rowBelongsToUser_(rowVals[schema.uCol], user.userId)) {
          const rowBc = formatBarcodeCell_(rowVals[schema.cBc]);
          const rowHsdIso = parseSheetDateToIso_(rowVals[schema.cHsd], tz);
          const rowHsdDisp = rowHsdIso ? formatIsoToDisplay_(rowHsdIso) : '';
          const bcOk = !info.barcode || !rowBc || barcodesMatch_(rowBc, info.barcode);
          const hsdOk = !info.hsdDisplay || !rowHsdDisp || rowHsdDisp === String(info.hsdDisplay).trim();
          if (bcOk && hsdOk) {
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
        { sh: findSheetByAliases_(ss, ALIASES_XUAT_TRA), hsdFallback: 4 },
        { sh: findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA), hsdFallback: 3 }
      ];
      for (let t = 0; t < targetSheets.length && !deletedAny; t++) {
        const sh = targetSheets[t].sh;
        if (!sh || sh.getLastRow() <= 1) continue;
        const uCol = ensureUserIdColumn_(sh);
        const vals = sh.getDataRange().getValues();
        const hdr = vals[0].map(h => String(h || '').trim());
        const cBc = colIdx_(hdr, ['Barcode', 'Ma_Vach', 'Mã vạch'], 0);
        const cHsd = colIdx_(hdr, ['HSD', 'Hạn sử dụng'], targetSheets[t].hsdFallback);
        for (let i = vals.length - 1; i >= 1; i--) {
          if (!rowBelongsToUser_(vals[i][uCol], user.userId)) continue;
          const rBc = formatBarcodeCell_(vals[i][cBc]);
          const rHsdIso = parseSheetDateToIso_(vals[i][cHsd], tz);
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


function updateHsdRecord(token, recordId, payload, meta) {
  const user = requireUserSession_(token);
  const data = payload || {};
  const info = meta || {};

  const category = String(data.category || '').trim();
  if (!category) {
    return { ok: false, message: 'Vui lòng chọn 1 danh mục sản phẩm trước khi lưu.' };
  }

  const hsdIso = String(data.hsdIso || '').trim();
  const hsdDate = parseIsoToDate_(hsdIso);
  if (!hsdDate) {
    return { ok: false, message: 'Hạn sử dụng (HSD) không hợp lệ.' };
  }

  const rawReturn = data.returnDays;
  const isEmptyReturn = rawReturn === '' || rawReturn === null || rawReturn === undefined;
  const parsedReturn = isEmptyReturn ? 0 : Number(rawReturn);
  const hasReturn = !isEmptyReturn && !isNaN(parsedReturn) && parsedReturn > 0;

  const retIso = hasReturn ? addDaysIso_(hsdIso, -parsedReturn) : '';
  const retDate = hasReturn ? parseIsoToDate_(retIso) : '';

  const tz = APP_TIMEZONE;
  const hsdDisplay = Utilities.formatDate(hsdDate, tz, 'dd/MM/yyyy');
  const retDisplay = retDate ? Utilities.formatDate(retDate, tz, 'dd/MM/yyyy') : '';

  if (hasReturn && (!retDate || retIso >= hsdIso)) {
    return {
      ok: false,
      wrongMailDate: true,
      message: 'Sai ngày báo mail: Ngày dự tính báo mail (' + (retDisplay || retIso || 'trống') + ') phải trước ngày HSD (' + hsdDisplay + ').'
    };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Hệ thống đang bận đồng bộ, vui lòng thử lại sau 2 giây.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawId = String(recordId || '').trim();
    const parts = rawId.split('_');
    const prefix = parts[0];
    const rowIdx = parseInt(parts[1], 10);

    let foundSheet = null;
    let foundIsXt = false;
    let foundRowIdx = -1;
    let foundSchema = null;
    let foundRowVals = null;

    // 1. Tìm nhanh đúng dòng theo recordId
    if ((prefix === 'XT' || prefix === 'KOXT') && Number.isInteger(rowIdx) && rowIdx >= 2) {
      const isXt = prefix === 'XT';
      const sh = isXt
        ? (ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA))
        : (ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA));
      if (sh && rowIdx <= sh.getLastRow()) {
        const schema = getSheetSchemaFast_(ss, sh, isXt ? HEADERS_XUAT_TRA : HEADERS_KO_XUAT_TRA, isXt);
        const rVals = sh.getRange(rowIdx, 1, 1, Math.max(schema.lastCol, schema.uCol + 1)).getValues()[0];
        if (rowBelongsToUser_(rVals[schema.uCol], user.userId)) {
          const rBc = formatBarcodeCell_(rVals[schema.cBc]);
          const rHsdIso = parseSheetDateToIso_(rVals[schema.cHsd], tz);
          const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
          const bcOk = !info.barcode || !rBc || barcodesMatch_(rBc, info.barcode);
          const hsdOk = !info.hsdDisplay || !rHsdDisp || rHsdDisp === String(info.hsdDisplay).trim();
          if (bcOk && hsdOk) {
            foundSheet = sh;
            foundIsXt = isXt;
            foundRowIdx = rowIdx;
            foundSchema = schema;
            foundRowVals = rVals;
          }
        }
      }
    }

    // 2. Fallback tìm theo barcode/tên + HSD cũ nếu chỉ số dòng đã dịch chuyển
    if (foundRowIdx < 2 && (info.barcode || info.name)) {
      const targetBc = formatBarcodeCell_(info.barcode);
      const targetName = String(info.name || '').normalize('NFC').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
      const targetHsd = String(info.hsdDisplay || '').trim();
      const searchOrder = prefix === 'KOXT' ? [false, true] : [true, false];

      for (let sIdx = 0; sIdx < searchOrder.length && foundRowIdx < 2; sIdx++) {
        const isXt = searchOrder[sIdx];
        const sh = isXt
          ? (ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA))
          : (ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA));
        if (!sh || sh.getLastRow() <= 1) continue;
        const schema = getSheetSchemaFast_(ss, sh, isXt ? HEADERS_XUAT_TRA : HEADERS_KO_XUAT_TRA, isXt);
        const vals = sh.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          if (!rowBelongsToUser_(vals[i][schema.uCol], user.userId)) continue;
          const rBc = formatBarcodeCell_(vals[i][schema.cBc]);
          const rName = String(vals[i][schema.cName] || '').normalize('NFC').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
          const rHsdIso = parseSheetDateToIso_(vals[i][schema.cHsd], tz);
          const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
          const prodMatch = targetBc ? barcodesMatch_(rBc, targetBc) : (targetName && rName === targetName);
          if (prodMatch && (!targetHsd || rHsdDisp === targetHsd)) {
            foundSheet = sh;
            foundIsXt = isXt;
            foundRowIdx = i + 1;
            foundSchema = schema;
            foundRowVals = vals[i];
            break;
          }
        }
      }
    }

    if (foundRowIdx < 2 || !foundSheet || !foundSchema || !foundRowVals) {
      return {
        ok: false,
        message: 'Không tìm thấy dòng sản phẩm thuộc tài khoản của bạn trên Google Sheets. Hãy bấm Sync.'
      };
    }

    // Luôn giữ nguyên Barcode & Tên sản phẩm gốc trên Google Sheets
    const barcode = formatBarcodeCell_(foundRowVals[foundSchema.cBc]);
    const name = String(foundRowVals[foundSchema.cName] || info.name || '').trim();
    const oldHsdIso = parseSheetDateToIso_(foundRowVals[foundSchema.cHsd], tz);
    const oldRetIso = foundIsXt ? parseSheetDateToIso_(foundRowVals[foundSchema.cRetDate], tz) : '';
    const oldRecordId = (foundIsXt ? 'XT_' : 'KOXT_') + foundRowIdx;

    // Giữ nguyên trạng thái hiện tại của sản phẩm
    let prevGreenStatus = '';
    let prevRedStatus = '';
    if (foundIsXt) {
      const parsedSt = parseMergedReturnStatus_(foundRowVals[foundSchema.cStatus]);
      prevGreenStatus = parsedSt.green;
      prevRedStatus = parsedSt.red;
    } else {
      prevRedStatus = normalizeStatusCode_(foundRowVals[foundSchema.cStatus]);
    }

    // Kiểm tra trùng với các dòng KHÁC (bỏ qua chính dòng đang sửa)
    const bcClean = barcode.replace(/^0+/, '').toLowerCase();
    const nameClean = String(name || '').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
    const idPart = bcClean || nameClean;
    const checkTabs = [
      { isXt: true, sh: ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA) },
      { isXt: false, sh: ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA) }
    ];
    for (let t = 0; t < checkTabs.length; t++) {
      const sh = checkTabs[t].sh;
      const isXt = checkTabs[t].isXt;
      if (!sh || sh.getLastRow() <= 1) continue;
      const sc = getSheetSchemaFast_(ss, sh, isXt ? HEADERS_XUAT_TRA : HEADERS_KO_XUAT_TRA, isXt);
      const vals = sh.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        const curRowNum = i + 1;
        if (isXt === foundIsXt && curRowNum === foundRowIdx) continue;
        if (!rowBelongsToUser_(vals[i][sc.uCol], user.userId)) continue;
        const rBcClean = formatBarcodeCell_(vals[i][sc.cBc]).replace(/^0+/, '').toLowerCase();
        const rNameClean = String(vals[i][sc.cName] || '').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
        const rIdPart = rBcClean || rNameClean;
        if (!rIdPart || rIdPart !== idPart) continue;
        const rHsdIso = parseSheetDateToIso_(vals[i][sc.cHsd], tz);
        const rHsdDisp = rHsdIso ? formatIsoToDisplay_(rHsdIso) : '';
        if (rHsdDisp === hsdDisplay) {
          return {
            ok: false,
            duplicate: true,
            message: 'Trùng dữ liệu! Sản phẩm "' + name + '" với HSD ' + hsdDisplay + ' đã tồn tại ở dòng khác.'
          };
        }
      }
    }

    let movedSheet = false;
    let newRecordId = oldRecordId;
    let targetSheetName = foundSheet.getName();
    let finalGreenStatus = hasReturn ? prevGreenStatus : '';
    let finalRedStatus = prevRedStatus;
    let finalRawStatusText = '';

    if (foundIsXt && hasReturn) {
      // Sửa ngay tại tab Xuất trả
      foundSheet.getRange(foundRowIdx, foundSchema.cCat + 1).setNumberFormat('@').setValue(category);
      foundSheet.getRange(foundRowIdx, foundSchema.cRetDate + 1).setNumberFormat('dd/mm/yyyy').setValue(retDate);
      foundSheet.getRange(foundRowIdx, foundSchema.cHsd + 1).setNumberFormat('dd/mm/yyyy').setValue(hsdDate);
      finalRawStatusText = formatMergedReturnStatus_(finalGreenStatus, finalRedStatus);
    } else if (!foundIsXt && !hasReturn) {
      // Sửa ngay tại tab Ko Xuất trả
      foundSheet.getRange(foundRowIdx, foundSchema.cCat + 1).setNumberFormat('@').setValue(category);
      foundSheet.getRange(foundRowIdx, foundSchema.cHsd + 1).setNumberFormat('dd/mm/yyyy').setValue(hsdDate);
      finalRawStatusText = statusCodeToLabel_(finalRedStatus);
    } else if (!foundIsXt && hasReturn) {
      // Chuyển từ Ko Xuất trả -> Xuất trả
      const xtSheet = ss.getSheetByName(SHEET_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_XUAT_TRA, ALIASES_XUAT_TRA, HEADERS_XUAT_TRA);
      const xtSchema = getSheetSchemaFast_(ss, xtSheet, HEADERS_XUAT_TRA, true);
      const numCols = Math.max(xtSchema.lastCol, xtSchema.uCol + 1, 7);
      const newRow = new Array(numCols).fill('');
      const formats = new Array(numCols).fill('@');
      finalGreenStatus = '';
      finalRawStatusText = formatMergedReturnStatus_(finalGreenStatus, finalRedStatus);
      newRow[xtSchema.cBc] = barcode;
      newRow[xtSchema.cName] = name;
      newRow[xtSchema.cCat] = category;
      newRow[xtSchema.cRetDate] = retDate;
      newRow[xtSchema.cHsd] = hsdDate;
      newRow[xtSchema.cStatus] = finalRawStatusText;
      newRow[xtSchema.uCol] = user.userId;
      formats[xtSchema.cRetDate] = 'dd/mm/yyyy';
      formats[xtSchema.cHsd] = 'dd/mm/yyyy';

      const nextRow = xtSheet.getLastRow() + 1;
      xtSheet.getRange(nextRow, 1, 1, numCols).setNumberFormats([formats]).setValues([newRow]);
      foundSheet.deleteRow(foundRowIdx);

      movedSheet = true;
      newRecordId = 'XT_' + nextRow;
      targetSheetName = xtSheet.getName();
    } else {
      // Chuyển từ Xuất trả -> Ko Xuất trả
      const koXtSheet = ss.getSheetByName(SHEET_KO_XUAT_TRA) || findSheetByAliases_(ss, ALIASES_KO_XUAT_TRA) || getOrCreateSheet_(ss, SHEET_KO_XUAT_TRA, ALIASES_KO_XUAT_TRA, HEADERS_KO_XUAT_TRA);
      const koSchema = getSheetSchemaFast_(ss, koXtSheet, HEADERS_KO_XUAT_TRA, false);
      const numCols = Math.max(koSchema.lastCol, koSchema.uCol + 1, 6);
      const newRow = new Array(numCols).fill('');
      const formats = new Array(numCols).fill('@');
      finalGreenStatus = '';
      finalRawStatusText = statusCodeToLabel_(finalRedStatus);
      newRow[koSchema.cBc] = barcode;
      newRow[koSchema.cName] = name;
      newRow[koSchema.cCat] = category;
      newRow[koSchema.cHsd] = hsdDate;
      newRow[koSchema.cStatus] = finalRawStatusText;
      newRow[koSchema.uCol] = user.userId;
      formats[koSchema.cHsd] = 'dd/mm/yyyy';

      const nextRow = koXtSheet.getLastRow() + 1;
      koXtSheet.getRange(nextRow, 1, 1, numCols).setNumberFormats([formats]).setValues([newRow]);
      foundSheet.deleteRow(foundRowIdx);

      movedSheet = true;
      newRecordId = 'KOXT_' + nextRow;
      targetSheetName = koXtSheet.getName();
    }

    // Đồng bộ cập nhật khóa trong tab Bao_Truoc nếu HSD thay đổi hoặc bỏ Xuất trả
    try {
      if (idPart) {
        if (oldHsdIso && oldHsdIso !== hsdIso) {
          migrateBaoTruocKeyOnEdit_(ss, user.userId, 'red|' + idPart + '|' + oldHsdIso, 'red|' + idPart + '|' + hsdIso, hsdIso, tz);
        }
        if (foundIsXt && oldRetIso) {
          const oldGreenKey = 'green|' + idPart + '|' + (oldHsdIso || oldRetIso);
          if (!hasReturn) {
            migrateBaoTruocKeyOnEdit_(ss, user.userId, oldGreenKey, '', '', tz);
          } else if (oldHsdIso !== hsdIso || oldRetIso !== retIso) {
            migrateBaoTruocKeyOnEdit_(ss, user.userId, oldGreenKey, 'green|' + idPart + '|' + (hsdIso || retIso), retIso, tz);
          }
        }
      }
    } catch (_) {}

    SpreadsheetApp.flush();
    invalidateRecordsCache_(user.userId);

    const updatedRecord = {
      id: newRecordId,
      barcode: barcode,
      name: name,
      category: category,
      hsdDisplay: hsdDisplay,
      returnDays: hasReturn ? parsedReturn : null,
      retDisplay: retDisplay,
      createdAt: targetSheetName,
      isReturnable: hasReturn,
      targetSheet: targetSheetName,
      greenStatus: finalGreenStatus,
      redStatus: finalRedStatus,
      rawStatusText: finalRawStatusText
    };

    const updatedEvents = [];
    if (hasReturn) {
      updatedEvents.push({
        eventId: newRecordId + '__green',
        recordId: newRecordId,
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
        status: finalGreenStatus
      });
    }
    updatedEvents.push({
      eventId: newRecordId + '__red',
      recordId: newRecordId,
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
      status: finalRedStatus
    });

    return {
      ok: true,
      movedSheet: movedSheet,
      oldRecordId: oldRecordId,
      targetSheet: targetSheetName,
      record: updatedRecord,
      calendarEvents: updatedEvents
    };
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
  const gText = greenCode === 'bao_date' ? 'Báo mail' : (statusCodeToLabel_(greenCode) || 'Chưa xử lý');
  const rText = statusCodeToLabel_(redCode) || 'Chưa xử lý';
  return 'Trả: ' + gText + ' | HSD: ' + rText;
}

function parseMergedReturnStatus_(rawVal) {
  const s = String(rawVal || '').normalize('NFC').trim();
  if (!s) return { green: '', red: '' };
  if (s.indexOf('|') !== -1) {
    const parts = s.split('|');
    const gPart = String(parts[0] || '').trim().replace(/^(?:trả|tra)\s*:/i, '').trim();
    const rPart = String(parts[1] || '').trim().replace(/^hsd\s*:/i, '').trim();
    return {
      green: normalizeStatusCode_(gPart),
      red: normalizeStatusCode_(rPart)
    };
  }
  if (/^hsd\s*:/i.test(s)) {
    const rOnly = s.replace(/^hsd\s*:/i, '').trim();
    return { green: '', red: normalizeStatusCode_(rOnly) };
  }
  const gOnly = s.replace(/^(?:trả|tra)\s*:/i, '').trim();
  const single = normalizeStatusCode_(gOnly);
  return { green: single, red: '' };
}

function normalizeStatusCode_(val) {
  const s = String(val || '').normalize('NFC').replace(/[\u00A0\s]+/g, ' ').trim().toLowerCase();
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
    if (ev.status === 'het' || (ev.type === 'green' && ev.status === 'bao_date')) return;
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
      addProductToMaster: addProductToMaster,
      saveHsdRecord: saveHsdRecord,
      saveHsdRecordsBatch: saveHsdRecordsBatch,
      syncCalendarAndRemindersInBackground: syncCalendarAndRemindersInBackground,
      updateEventStatus: updateEventStatus,
      updateHsdRecord: updateHsdRecord,
      deleteHsdRecord: deleteHsdRecord,
      addCustomCategory: addCustomCategory,
      copyDefaultCategoriesForUser: copyDefaultCategoriesForUser,
      updateCustomCategory: updateCustomCategory,
      deleteCustomCategory: deleteCustomCategory,
      saveDayProductGroups: saveDayProductGroups,
      saveBaoTruocItem: saveBaoTruocItem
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
