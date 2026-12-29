/**
 * 공동 여행 플래너 웹앱 (Google Apps Script)
 * - 독립 프로젝트: travel-planner (기존 household-budget과 프로젝트·데이터 완전 분리)
 * - 실행 모드: USER_ACCESSING (웹 앱에 액세스하는 Google 계정 기준 서버 측 권한 검증)
 * - 데이터 저장소: 관리자 최초 접속 시 자동 생성되는 단일 Google 스프레드시트 (SPREADSHEET_ID 공유)
 * - 허용 사용자 및 관리자 권한: Script Properties(ALLOWED_USERS_JSON) 저장 (시트 변조 방지)
 * - 동시성 제어: LockService + expectedUpdatedAt 낙관적 잠금 충돌 감지 + SyncMeta/CacheService 실시간 동기화
 */

const APP_CONFIG = {
  SPREADSHEET_NAME: '공동 여행 플래너 데이터',
  TIMEZONE: 'Asia/Seoul',
  PROP_KEYS: {
    SPREADSHEET_ID: 'SPREADSHEET_ID',
    ALLOWED_USERS: 'ALLOWED_USERS_JSON',
    OWNER_EMAIL: 'OWNER_EMAIL'
  },
  SHEETS: {
    TRIPS: 'Trips',
    SCHEDULES: 'Schedules',
    TRANSPORTS: 'Transports',
    ACCOMMODATIONS: 'Accommodations',
    EXPENSES: 'Expenses',
    CHECKLISTS: 'Checklists',
    NOTES: 'Notes',
    MEDIA: 'Media',
    SYNC: 'SyncMeta',
    LOGS: 'ActivityLog'
  },
  CACHE_KEYS: {
    REVISION: 'travel_sync_revision_v1',
    META: 'travel_sync_meta_v1',
    SHEETS_READY_PREFIX: 'travel_sheets_ready_v1_',
    STATE_PREFIX: 'travel_state_v1_'
  },
  MAX_ACTIVITY_LOGS: 250,
  LOCK_TIMEOUT_MS: 15000
};

const SHEET_HEADERS = {
  Trips: [
    'id', 'title', 'subtitle', 'startDate', 'endDate', 'cities',
    'travelers', 'coverImage', 'baseCurrency', 'ratesJson', 'rateDate',
    'memo', 'updatedAt', 'updatedBy'
  ],
  Schedules: [
    'id', 'tripId', 'date', 'startTime', 'endTime', 'duration',
    'title', 'location', 'type', 'completed', 'estimatedCost', 'currency',
    'mapUrl', 'bookingUrl', 'memo', 'sortOrder', 'updatedAt', 'updatedBy'
  ],
  Transports: [
    'id', 'tripId', 'category', 'title', 'carrierCode',
    'depDateTime', 'depTimezone', 'arrDateTime', 'arrTimezone',
    'origin', 'destination', 'seatInfo', 'bookingRef',
    'amount', 'currency', 'paymentStatus', 'bookingUrl',
    'memo', 'sortOrder', 'updatedAt', 'updatedBy'
  ],
  Accommodations: [
    'id', 'tripId', 'name', 'city', 'nights',
    'checkIn', 'checkOut', 'address', 'bookingRef',
    'cost', 'currency', 'paymentStatus', 'bookingUrl', 'mapUrl',
    'memo', 'sortOrder', 'updatedAt', 'updatedBy'
  ],
  Expenses: [
    'id', 'tripId', 'date', 'category', 'title', 'currency',
    'estimatedAmount', 'actualAmount', 'exchangeRate',
    'paymentStatus', 'paidBy', 'memo', 'updatedAt', 'updatedBy'
  ],
  Checklists: [
    'id', 'tripId', 'category', 'title', 'dueInfo',
    'checked', 'checkedBy', 'bookingUrl', 'memo',
    'sortOrder', 'updatedAt', 'updatedBy'
  ],
  Notes: [
    'id', 'tripId', 'date', 'title', 'content',
    'photoUrlsJson', 'linksJson', 'pinned', 'updatedAt', 'updatedBy'
  ],
  Media: ['key', 'chunkIndex', 'data', 'updatedAt'],
  SyncMeta: ['key', 'value'],
  ActivityLog: ['revision', 'timestamp', 'user', 'tripId', 'action', 'detail']
};

/**
 * 웹앱 진입점
 */
function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  const requestedTripId = (e && e.parameter && e.parameter.tripId) ? String(e.parameter.tripId).trim() : '';

  const bootData = {
    authorized: false,
    authReason: '',
    detectedEmail: '',
    errorMessage: '',
    user: null,
    initialState: null
  };

  try {
    const auth = authorizeActiveUser_();
    bootData.authorized = auth.authorized;
    bootData.authReason = auth.reason || '';
    bootData.detectedEmail = auth.detectedEmail || '';
    bootData.user = auth.user || null;

    if (auth.authorized) {
      bootData.initialState = buildPlannerState_(requestedTripId, auth.user);
    }
  } catch (err) {
    bootData.authorized = false;
    bootData.authReason = (err && err.code) ? err.code : 'INIT_ERROR';
    bootData.errorMessage = String(err && err.message ? err.message : err);
  }

  template.bootJson = JSON.stringify(bootData);

  return template
    .evaluate()
    .setTitle('여행 플래너')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * 관리자 초기 셋업 / 기존 스프레드시트 연결 및 엑셀 초기 데이터 시드
 */
function setupProject(existingSpreadsheetId) {
  const admin = requireAdmin_();
  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const props = PropertiesService.getScriptProperties();
    if (existingSpreadsheetId && String(existingSpreadsheetId).trim()) {
      const cleanId = String(existingSpreadsheetId).trim();
      const ss = SpreadsheetApp.openById(cleanId);
      props.setProperty(APP_CONFIG.PROP_KEYS.SPREADSHEET_ID, ss.getId());
      CacheService.getScriptCache().remove(APP_CONFIG.CACHE_KEYS.SHEETS_READY_PREFIX + ss.getId());
    }
    const ss = ensureSpreadsheet_(admin, true);
    const seeded = seedHoneymoonTripIfEmpty_(ss, admin);
    return {
      ok: true,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      name: ss.getName(),
      owner: admin.email,
      seeded: seeded
    };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * 인증 및 Script Properties 기반 허용 사용자 / 관리자 권한 관리
 * ========================================================================== */

function getActiveUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function readAllowedUsersFromProps_(activeEmailForBootstrap) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(APP_CONFIG.PROP_KEYS.ALLOWED_USERS);

  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        return parsed
          .filter(function (u) { return u && normalizeEmail_(u.email) !== ''; })
          .map(function (u) {
            const email = normalizeEmail_(u.email);
            return {
              email: email,
              name: String(u.name || '').trim() || email.split('@')[0],
              role: String(u.role || 'editor').toLowerCase() === 'admin' ? 'admin' : 'editor',
              active: u.active !== false,
              addedAt: String(u.addedAt || '')
            };
          });
      }
    } catch (e) {
      return [];
    }
  }

  const ownerEmail = normalizeEmail_(props.getProperty(APP_CONFIG.PROP_KEYS.OWNER_EMAIL));
  const currentEmail = normalizeEmail_(activeEmailForBootstrap);
  if (ownerEmail && currentEmail === ownerEmail) {
    const lock = LockService.getScriptLock();
    lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
    try {
      const recheck = props.getProperty(APP_CONFIG.PROP_KEYS.ALLOWED_USERS);
      if (recheck) {
        return JSON.parse(recheck);
      }
      const initialUsers = [{
        email: ownerEmail,
        name: ownerEmail.split('@')[0],
        role: 'admin',
        active: true,
        addedAt: new Date().toISOString()
      }];
      props.setProperty(APP_CONFIG.PROP_KEYS.ALLOWED_USERS, JSON.stringify(initialUsers));
      return initialUsers;
    } finally {
      lock.releaseLock();
    }
  }

  return [];
}

function writeAllowedUsersToProps_(users) {
  const sanitized = users.map(function (u) {
    const email = normalizeEmail_(u.email);
    return {
      email: email,
      name: String(u.name || '').trim() || email.split('@')[0],
      role: u.role === 'admin' ? 'admin' : 'editor',
      active: u.active !== false,
      addedAt: String(u.addedAt || new Date().toISOString())
    };
  });
  PropertiesService.getScriptProperties().setProperty(
    APP_CONFIG.PROP_KEYS.ALLOWED_USERS,
    JSON.stringify(sanitized)
  );
  return sanitized;
}

function authorizeActiveUser_() {
  const activeEmail = normalizeEmail_(getActiveUserEmail_());
  if (!activeEmail) {
    return {
      authorized: false,
      detectedEmail: '',
      reason: 'IDENTITY_UNAVAILABLE',
      user: null
    };
  }

  const users = readAllowedUsersFromProps_(activeEmail);
  const matched = users.find(function (u) {
    return u.email === activeEmail && u.active === true;
  });

  if (!matched) {
    return {
      authorized: false,
      detectedEmail: activeEmail,
      reason: 'NOT_ALLOWED',
      user: null
    };
  }

  return {
    authorized: true,
    detectedEmail: activeEmail,
    reason: '',
    user: {
      email: matched.email,
      name: matched.name,
      role: matched.role
    }
  };
}

function requireAuthorized_() {
  const auth = authorizeActiveUser_();
  if (!auth.authorized || !auth.user) {
    const msg = auth.reason === 'IDENTITY_UNAVAILABLE'
      ? 'Google 계정 이메일을 확인할 수 없어 접근이 차단되었습니다.'
      : '허용되지 않은 계정입니다. 관리자에게 접근 권한 등록을 요청해 주세요.';
    const err = new Error(msg);
    err.code = auth.reason || 'UNAUTHORIZED';
    throw err;
  }
  return auth.user;
}

function requireAdmin_() {
  const user = requireAuthorized_();
  if (user.role !== 'admin') {
    const err = new Error('관리자 권한이 필요합니다.');
    err.code = 'FORBIDDEN';
    throw err;
  }
  return user;
}

/* ============================================================================
 * 스프레드시트 초기화 및 엑셀 데이터 초기 마이그레이션
 * ========================================================================== */

function ensureSpreadsheet_(user, forceCheckSheets) {
  const props = PropertiesService.getScriptProperties();
  let savedId = props.getProperty(APP_CONFIG.PROP_KEYS.SPREADSHEET_ID);
  let ss = null;
  let createdNew = false;

  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
    } catch (e) {
      const err = new Error(
        '공용 여행 플래너 스프레드시트에 접근할 수 없습니다. 관리자에게 스프레드시트 편집자 공유 권한을 요청해 주세요.'
      );
      err.code = 'SPREADSHEET_ACCESS_DENIED';
      throw err;
    }
  } else {
    if (!user || user.role !== 'admin') {
      const err = new Error('여행 플래너 초기 설정이 아직 완료되지 않았습니다. 관리자가 먼저 접속해 초기 설정을 완료해야 합니다.');
      err.code = 'NOT_INITIALIZED';
      throw err;
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
    try {
      savedId = props.getProperty(APP_CONFIG.PROP_KEYS.SPREADSHEET_ID);
      if (savedId) {
        ss = SpreadsheetApp.openById(savedId);
      } else {
        ss = SpreadsheetApp.create(APP_CONFIG.SPREADSHEET_NAME);
        props.setProperty(APP_CONFIG.PROP_KEYS.SPREADSHEET_ID, ss.getId());
        createdNew = true;
      }
    } finally {
      lock.releaseLock();
    }
  }

  const cache = CacheService.getScriptCache();
  const readyKey = APP_CONFIG.CACHE_KEYS.SHEETS_READY_PREFIX + ss.getId();
  if (createdNew || forceCheckSheets || !cache.get(readyKey)) {
    ensureSheets_(ss, createdNew);
    seedHoneymoonTripIfEmpty_(ss, user);
    cache.put(readyKey, '1', 21600);
  }
  return ss;
}

function ensureSheets_(ss, createdNew) {
  Object.keys(SHEET_HEADERS).forEach(function (sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    const headers = SHEET_HEADERS[sheetName];
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#0F2A4A')
        .setFontColor('#FFFFFF');
    } else if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  });

  if (createdNew) {
    ['시트1', 'Sheet1'].forEach(function (name) {
      const def = ss.getSheetByName(name);
      if (def && ss.getSheets().length > 1) {
        ss.deleteSheet(def);
      }
    });
  }

  const syncSheet = ss.getSheetByName(APP_CONFIG.SHEETS.SYNC);
  if (syncSheet.getLastRow() <= 1) {
    const now = new Date().toISOString();
    syncSheet.getRange(2, 1, 4, 2).setValues([
      ['revision', '1'],
      ['lastUpdatedAt', now],
      ['lastUpdatedBy', 'system'],
      ['lastAction', '여행 플래너가 초기화되었습니다.']
    ]);
  }
}

/**
 * Trips 시트가 비어 있으면 엑셀 원본 신혼여행 데이터를 1회 자동 등록
 */
function seedHoneymoonTripIfEmpty_(ss, user) {
  const tripSheet = ss.getSheetByName(APP_CONFIG.SHEETS.TRIPS);
  if (tripSheet.getLastRow() > 1) {
    return false;
  }

  const seed = getInitialHoneymoonSeed_();
  if (!seed || !seed.trip) {
    return false;
  }
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.TRIPS), SHEET_HEADERS.Trips, [seed.trip]);
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.SCHEDULES), SHEET_HEADERS.Schedules, seed.schedules);
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.TRANSPORTS), SHEET_HEADERS.Transports, seed.transports);
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.ACCOMMODATIONS), SHEET_HEADERS.Accommodations, seed.accommodations);
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.EXPENSES), SHEET_HEADERS.Expenses, seed.expenses);
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.CHECKLISTS), SHEET_HEADERS.Checklists, seed.checklists);
  appendObjectsAsRows_(ss.getSheetByName(APP_CONFIG.SHEETS.NOTES), SHEET_HEADERS.Notes, seed.notes);

  bumpSyncMeta_(
    ss,
    user || { name: '초기 시드', email: '' },
    seed.trip.id,
    '초기 데이터 등록',
    '초기 여행 데이터를 등록했습니다.'
  );
  return true;
}

/**
 * 날짜/시간 자동변환 방지를 위해 문자열 컬럼은 텍스트 서식(@) 지정 후 일괄 기록
 */
function appendObjectsAsRows_(sheet, headers, objects) {
  if (!objects || objects.length === 0) return;
  const rows = objects.map(function (obj) {
    return headers.map(function (key) {
      const val = obj[key];
      return val === undefined || val === null ? '' : val;
    });
  });
  const startRow = sheet.getLastRow() + 1;
  const range = sheet.getRange(startRow, 1, rows.length, headers.length);
  setTextFormatsForStringCols_(sheet, headers, startRow, rows.length);
  range.setValues(rows);
}

const NUMERIC_OR_BOOL_COLS = {
  completed: true,
  checked: true,
  pinned: true,
  estimatedCost: true,
  sortOrder: true,
  amount: true,
  nights: true,
  cost: true,
  estimatedAmount: true,
  actualAmount: true,
  exchangeRate: true
};

function setTextFormatsForStringCols_(sheet, headers, startRow, numRows) {
  headers.forEach(function (h, idx) {
    if (!NUMERIC_OR_BOOL_COLS[h]) {
      sheet.getRange(startRow, idx + 1, numRows, 1).setNumberFormat('@');
    }
  });
}

/* ============================================================================
 * 값 정규화 및 제네릭 시트 I/O 헬퍼
 * ========================================================================== */

function normalizeDateStr_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, APP_CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

function normalizeTimeStr_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, APP_CONFIG.TIMEZONE, 'HH:mm');
  }
  return String(val || '').trim();
}

function normalizeDateTimeStr_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
  }
  return String(val || '').trim();
}

function normalizeBool_(val) {
  if (val === true) return true;
  const s = String(val || '').trim().toUpperCase();
  return s === 'TRUE' || s === '1' || s === 'YES';
}

function normalizeNumber_(val, fallback) {
  const n = Number(val);
  return isFinite(n) ? n : (fallback !== undefined ? fallback : 0);
}

function safeJsonParse_(raw, fallback) {
  if (!raw) return fallback;
  if (typeof raw === 'object') return raw;
  try {
    return JSON.parse(String(raw));
  } catch (e) {
    return fallback;
  }
}

function makeUid_(prefix) {
  return prefix + '_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

function sanitizeUrl_(url) {
  const s = String(url || '').trim();
  if (!s) return '';
  if (/^https?:\/\//i.test(s)) return s;
  return '';
}

function sanitizeCoverImage_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/^media:[A-Za-z0-9_-]+$/.test(s)) {
    return s;
  }
  if (/^https?:\/\//i.test(s)) {
    return s.slice(0, 2000);
  }
  if (/^data:image\/(jpeg|jpg|png|webp);base64,[A-Za-z0-9+/=]+$/i.test(s)) {
    if (s.length > 400000) {
      throw new Error('이미지 용량이 너무 큽니다 (최대 300KB). 다른 사진을 선택해 주세요.');
    }
    return s;
  }
  throw new Error('지원하지 않는 이미지 형식입니다. 사진 파일을 업로드하거나 http(s) 이미지 주소를 입력해 주세요.');
}

function ensureMediaSheet_(ss) {
  let sheet = ss.getSheetByName(APP_CONFIG.SHEETS.MEDIA);
  if (!sheet) {
    sheet = ss.insertSheet(APP_CONFIG.SHEETS.MEDIA);
    sheet.getRange(1, 1, 1, SHEET_HEADERS.Media.length).setValues([SHEET_HEADERS.Media]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, SHEET_HEADERS.Media.length)
      .setFontWeight('bold')
      .setBackground('#0F2A4A')
      .setFontColor('#FFFFFF');
  }
  return sheet;
}

function saveMediaChunks_(ss, mediaKey, dataStr, now) {
  const sheet = ensureMediaSheet_(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = keys.length - 1; i >= 0; i--) {
      if (String(keys[i][0] || '').trim() === mediaKey) {
        sheet.deleteRow(i + 2);
      }
    }
  }
  if (!dataStr) return '';

  const CHUNK_SIZE = 44000;
  const rows = [];
  for (let offset = 0, idx = 0; offset < dataStr.length; offset += CHUNK_SIZE, idx++) {
    rows.push([mediaKey, idx, dataStr.slice(offset, offset + CHUNK_SIZE), now]);
  }
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, 1).setNumberFormat('@');
  sheet.getRange(startRow, 3, rows.length, 2).setNumberFormat('@');
  sheet.getRange(startRow, 1, rows.length, SHEET_HEADERS.Media.length).setValues(rows);
  return 'media:' + mediaKey;
}

function readMediaChunks_(ss, mediaRef) {
  const ref = String(mediaRef || '').trim();
  if (!/^media:[A-Za-z0-9_-]+$/.test(ref)) return ref;
  const mediaKey = ref.slice(6);
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.MEDIA);
  if (!sheet || sheet.getLastRow() <= 1) return '';
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, SHEET_HEADERS.Media.length).getValues();
  const matched = rows
    .filter(function (r) { return String(r[0] || '').trim() === mediaKey; })
    .sort(function (a, b) { return Number(a[1] || 0) - Number(b[1] || 0); });
  return matched.map(function (r) { return String(r[2] || ''); }).join('');
}

function readChapterImagesForTrip_(ss, tripId) {
  const cleanTripId = String(tripId || '').trim();
  if (!cleanTripId) return {};
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.MEDIA);
  if (!sheet || sheet.getLastRow() <= 1) return {};
  const prefix = 'chthumb_' + cleanTripId + '__';
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, SHEET_HEADERS.Media.length).getValues();
  const grouped = {};
  rows.forEach(function (r) {
    const key = String(r[0] || '').trim();
    if (key.indexOf(prefix) === 0) {
      const chKey = key.slice(prefix.length);
      if (!grouped[chKey]) grouped[chKey] = [];
      grouped[chKey].push({ idx: Number(r[1] || 0), data: String(r[2] || '') });
    }
  });
  const out = {};
  Object.keys(grouped).forEach(function (chKey) {
    out[chKey] = grouped[chKey]
      .sort(function (a, b) { return a.idx - b.idx; })
      .map(function (c) { return c.data; })
      .join('');
  });
  return out;
}

function readTripMediaBundle_(ss, tripId, coverImageRef) {
  const cleanTripId = String(tripId || '').trim();
  const coverRef = String(coverImageRef || '').trim();
  const needCoverMedia = /^media:[A-Za-z0-9_-]+$/.test(coverRef);
  const coverKey = needCoverMedia ? coverRef.slice(6) : '';
  const chPrefix = cleanTripId ? ('chthumb_' + cleanTripId + '__') : '';

  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.MEDIA);
  if (!sheet || sheet.getLastRow() <= 1) {
    return { coverImage: needCoverMedia ? '' : coverRef, chapterImages: {} };
  }

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, SHEET_HEADERS.Media.length).getValues();
  const coverChunks = [];
  const chapterGrouped = {};

  for (let i = 0; i < rows.length; i++) {
    const key = String(rows[i][0] || '').trim();
    if (!key) continue;
    if (coverKey && key === coverKey) {
      coverChunks.push({ idx: Number(rows[i][1] || 0), data: String(rows[i][2] || '') });
    } else if (chPrefix && key.indexOf(chPrefix) === 0) {
      const chKey = key.slice(chPrefix.length);
      if (!chapterGrouped[chKey]) chapterGrouped[chKey] = [];
      chapterGrouped[chKey].push({ idx: Number(rows[i][1] || 0), data: String(rows[i][2] || '') });
    }
  }

  let coverImage = needCoverMedia ? '' : coverRef;
  if (coverKey && coverChunks.length > 0) {
    coverImage = coverChunks
      .sort(function (a, b) { return a.idx - b.idx; })
      .map(function (c) { return c.data; })
      .join('');
  }

  const chapterImages = {};
  Object.keys(chapterGrouped).forEach(function (chKey) {
    chapterImages[chKey] = chapterGrouped[chKey]
      .sort(function (a, b) { return a.idx - b.idx; })
      .map(function (c) { return c.data; })
      .join('');
  });

  return { coverImage: coverImage, chapterImages: chapterImages };
}

function readCachedJsonChunked_(cache, baseKey) {
  try {
    const metaRaw = cache.get(baseKey + '_m');
    if (!metaRaw) return null;
    const count = Number(metaRaw);
    if (!count || count < 1 || count > 20) return null;
    const keys = [];
    for (let i = 0; i < count; i++) keys.push(baseKey + '_' + i);
    const map = cache.getAll ? cache.getAll(keys) : null;
    let joined = '';
    for (let i = 0; i < count; i++) {
      const part = map ? map[keys[i]] : cache.get(keys[i]);
      if (part === null || part === undefined) return null;
      joined += part;
    }
    return JSON.parse(joined);
  } catch (e) {
    return null;
  }
}

function writeCachedJsonChunked_(cache, baseKey, obj, ttlSec) {
  try {
    const raw = JSON.stringify(obj);
    const CHUNK = 85000;
    const count = Math.ceil(raw.length / CHUNK);
    if (count > 10) return;
    const batch = {};
    batch[baseKey + '_m'] = String(count);
    for (let i = 0; i < count; i++) {
      batch[baseKey + '_' + i] = raw.slice(i * CHUNK, (i + 1) * CHUNK);
    }
    if (cache.putAll) {
      cache.putAll(batch, ttlSec || 3600);
    } else {
      Object.keys(batch).forEach(function (k) { cache.put(k, batch[k], ttlSec || 3600); });
    }
  } catch (e) {
    // 캐시 용량 초과 시 무시하고 정상 동작
  }
}

function readSheetRecords_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  const headers = SHEET_HEADERS[sheetName];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const out = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!String(r[0] || '').trim()) continue;
    const obj = { _rowNumber: i + 2 };
    for (let c = 0; c < headers.length; c++) {
      obj[headers[c]] = r[c];
    }
    out.push(obj);
  }
  return out;
}

function writeSingleRow_(sheet, sheetName, rowNumber, record) {
  const headers = SHEET_HEADERS[sheetName];
  const rowValues = headers.map(function (h) {
    const v = record[h];
    return v === undefined || v === null ? '' : v;
  });
  setTextFormatsForStringCols_(sheet, headers, rowNumber, 1);
  sheet.getRange(rowNumber, 1, 1, headers.length).setValues([rowValues]);
}

/* ============================================================================
 * 동기화 메타 & 활동 이력
 * ========================================================================== */

function readSyncMeta_(ss) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(APP_CONFIG.CACHE_KEYS.META);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {
      // fallback
    }
  }

  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.SYNC);
  const lastRow = sheet.getLastRow();
  const map = {};
  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    rows.forEach(function (r) {
      if (r[0]) map[String(r[0])] = String(r[1] || '');
    });
  }

  const meta = {
    revision: Math.max(1, Number(map.revision || 1)),
    lastUpdatedAt: map.lastUpdatedAt || new Date().toISOString(),
    lastUpdatedBy: map.lastUpdatedBy || 'system',
    lastAction: map.lastAction || ''
  };
  cache.put(APP_CONFIG.CACHE_KEYS.META, JSON.stringify(meta), 3600);
  cache.put(APP_CONFIG.CACHE_KEYS.REVISION, String(meta.revision), 3600);
  return meta;
}

function bumpSyncMeta_(ss, user, tripId, action, detail) {
  const current = readSyncMeta_(ss);
  const nextRevision = current.revision + 1;
  const now = new Date().toISOString();
  const actor = user ? (user.name || user.email) : 'system';
  const summary = detail || action;

  const syncSheet = ss.getSheetByName(APP_CONFIG.SHEETS.SYNC);
  syncSheet.getRange(2, 1, 4, 2).setValues([
    ['revision', String(nextRevision)],
    ['lastUpdatedAt', now],
    ['lastUpdatedBy', actor],
    ['lastAction', summary]
  ]);

  const meta = {
    revision: nextRevision,
    lastUpdatedAt: now,
    lastUpdatedBy: actor,
    lastAction: summary
  };

  const cache = CacheService.getScriptCache();
  cache.put(APP_CONFIG.CACHE_KEYS.META, JSON.stringify(meta), 3600);
  cache.put(APP_CONFIG.CACHE_KEYS.REVISION, String(nextRevision), 3600);

  const logSheet = ss.getSheetByName(APP_CONFIG.SHEETS.LOGS);
  logSheet.appendRow([nextRevision, now, actor, tripId || '', action, summary]);

  if (nextRevision % 20 === 0) {
    const totalRows = logSheet.getLastRow();
    if (totalRows > APP_CONFIG.MAX_ACTIVITY_LOGS + 1) {
      logSheet.deleteRows(2, totalRows - (APP_CONFIG.MAX_ACTIVITY_LOGS + 1));
    }
  }

  return {
    sync: meta,
    activity: {
      revision: nextRevision,
      timestamp: now,
      user: actor,
      tripId: tripId || '',
      action: action,
      detail: summary
    }
  };
}

function readRecentActivities_(ss, limit) {
  const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.LOGS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const count = Math.min(limit || 30, lastRow - 1);
  const startRow = lastRow - count + 1;
  const rows = sheet.getRange(startRow, 1, count, SHEET_HEADERS.ActivityLog.length).getValues();
  return rows.reverse().map(function (r) {
    return {
      revision: Number(r[0] || 0),
      timestamp: String(r[1] || ''),
      user: String(r[2] || ''),
      tripId: String(r[3] || ''),
      action: String(r[4] || ''),
      detail: String(r[5] || '')
    };
  });
}

/* ============================================================================
 * 도메인 데이터 직렬화 및 상태 구성
 * ========================================================================== */

function serializeTrip_(r) {
  const rates = safeJsonParse_(r.ratesJson, { KRW: 1, EUR: 1427, CHF: 1545, USD: 1400, JPY: 9.5 });
  if (!rates.KRW) rates.KRW = 1;
  return {
    id: String(r.id || '').trim(),
    title: String(r.title || '').trim(),
    subtitle: String(r.subtitle || '').trim(),
    startDate: normalizeDateStr_(r.startDate),
    endDate: normalizeDateStr_(r.endDate),
    cities: String(r.cities || '').trim(),
    travelers: String(r.travelers || '').trim(),
    coverImage: (function (v) { try { return sanitizeCoverImage_(v); } catch (e) { return ''; } })(r.coverImage),
    baseCurrency: String(r.baseCurrency || 'KRW').trim() || 'KRW',
    rates: rates,
    rateDate: normalizeDateStr_(r.rateDate),
    memo: String(r.memo || '').trim(),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function serializeSchedule_(r) {
  return {
    id: String(r.id || '').trim(),
    tripId: String(r.tripId || '').trim(),
    date: normalizeDateStr_(r.date),
    startTime: normalizeTimeStr_(r.startTime),
    endTime: normalizeTimeStr_(r.endTime),
    duration: String(r.duration || '').trim(),
    title: String(r.title || '').trim(),
    location: String(r.location || '').trim(),
    type: String(r.type || 'sightseeing').trim(),
    completed: normalizeBool_(r.completed),
    estimatedCost: normalizeNumber_(r.estimatedCost, 0),
    currency: String(r.currency || 'EUR').trim(),
    mapUrl: sanitizeUrl_(r.mapUrl),
    bookingUrl: sanitizeUrl_(r.bookingUrl),
    memo: String(r.memo || '').trim(),
    sortOrder: normalizeNumber_(r.sortOrder, 0),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function serializeTransport_(r) {
  return {
    id: String(r.id || '').trim(),
    tripId: String(r.tripId || '').trim(),
    category: String(r.category || 'train').trim(),
    title: String(r.title || '').trim(),
    carrierCode: String(r.carrierCode || '').trim(),
    depDateTime: normalizeDateTimeStr_(r.depDateTime),
    depTimezone: String(r.depTimezone || 'CET').trim(),
    arrDateTime: normalizeDateTimeStr_(r.arrDateTime),
    arrTimezone: String(r.arrTimezone || 'CET').trim(),
    origin: String(r.origin || '').trim(),
    destination: String(r.destination || '').trim(),
    seatInfo: String(r.seatInfo || '').trim(),
    bookingRef: String(r.bookingRef || '').trim(),
    amount: normalizeNumber_(r.amount, 0),
    currency: String(r.currency || 'KRW').trim(),
    paymentStatus: String(r.paymentStatus || 'planned').trim(),
    bookingUrl: sanitizeUrl_(r.bookingUrl),
    memo: String(r.memo || '').trim(),
    sortOrder: normalizeNumber_(r.sortOrder, 0),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function serializeAccommodation_(r) {
  return {
    id: String(r.id || '').trim(),
    tripId: String(r.tripId || '').trim(),
    name: String(r.name || '').trim(),
    city: String(r.city || '').trim(),
    nights: Math.max(0, Math.round(normalizeNumber_(r.nights, 1))),
    checkIn: String(r.checkIn || '').trim(),
    checkOut: String(r.checkOut || '').trim(),
    address: String(r.address || '').trim(),
    bookingRef: String(r.bookingRef || '').trim(),
    cost: normalizeNumber_(r.cost, 0),
    currency: String(r.currency || 'EUR').trim(),
    paymentStatus: String(r.paymentStatus || 'paid').trim(),
    bookingUrl: sanitizeUrl_(r.bookingUrl),
    mapUrl: sanitizeUrl_(r.mapUrl),
    memo: String(r.memo || '').trim(),
    sortOrder: normalizeNumber_(r.sortOrder, 0),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function serializeExpense_(r) {
  return {
    id: String(r.id || '').trim(),
    tripId: String(r.tripId || '').trim(),
    date: normalizeDateStr_(r.date),
    category: String(r.category || 'etc').trim(),
    title: String(r.title || '').trim(),
    currency: String(r.currency || 'KRW').trim(),
    estimatedAmount: normalizeNumber_(r.estimatedAmount, 0),
    actualAmount: normalizeNumber_(r.actualAmount, 0),
    exchangeRate: normalizeNumber_(r.exchangeRate, 0),
    paymentStatus: String(r.paymentStatus || 'planned').trim(),
    paidBy: String(r.paidBy || '').trim(),
    memo: String(r.memo || '').trim(),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function serializeChecklist_(r) {
  return {
    id: String(r.id || '').trim(),
    tripId: String(r.tripId || '').trim(),
    category: String(r.category || '기타').trim(),
    title: String(r.title || '').trim(),
    dueInfo: String(r.dueInfo || '').trim(),
    checked: normalizeBool_(r.checked),
    checkedBy: String(r.checkedBy || '').trim(),
    bookingUrl: sanitizeUrl_(r.bookingUrl),
    memo: String(r.memo || '').trim(),
    sortOrder: normalizeNumber_(r.sortOrder, 0),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function serializeNote_(r) {
  return {
    id: String(r.id || '').trim(),
    tripId: String(r.tripId || '').trim(),
    date: normalizeDateStr_(r.date),
    title: String(r.title || '').trim(),
    content: String(r.content || ''),
    photos: safeJsonParse_(r.photoUrlsJson, []),
    links: safeJsonParse_(r.linksJson, []),
    pinned: normalizeBool_(r.pinned),
    updatedAt: String(r.updatedAt || ''),
    updatedBy: String(r.updatedBy || '')
  };
}

function buildPlannerState_(requestedTripId, user, options) {
  const includeMedia = Boolean(options && options.includeMedia);
  const reqKey = String(requestedTripId || '').trim() || '__default__';
  const cache = CacheService.getScriptCache();

  // 리비전 기반 경량 텍스트 상태 캐시 히트 시 스프레드시트 open/read 10회 전부 생략
  if (!includeMedia) {
    const cachedMetaRaw = cache.get(APP_CONFIG.CACHE_KEYS.META);
    if (cachedMetaRaw) {
      try {
        const cachedSync = JSON.parse(cachedMetaRaw);
        if (cachedSync && cachedSync.revision) {
          const stateKey = APP_CONFIG.CACHE_KEYS.STATE_PREFIX + reqKey + '_r' + cachedSync.revision;
          const cachedPayload = readCachedJsonChunked_(cache, stateKey);
          if (cachedPayload) {
            return Object.assign({}, cachedPayload, {
              sync: cachedSync,
              user: user,
              isAdmin: user && user.role === 'admin',
              mediaDeferred: true,
              serverToday: Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd')
            });
          }
        }
      } catch (e) {
        // fallback to sheet read
      }
    }
  }

  const ss = ensureSpreadsheet_(user);
  const trips = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRIPS)
    .map(serializeTrip_)
    .sort(function (a, b) {
      return String(a.startDate || '').localeCompare(String(b.startDate || ''));
    });

  let activeTrip = null;
  if (requestedTripId) {
    activeTrip = trips.find(function (t) { return t.id === requestedTripId; }) || null;
  }
  if (!activeTrip && trips.length > 0) {
    activeTrip = trips[0];
  }
  const activeTripId = activeTrip ? activeTrip.id : '';

  let chapterImages = {};
  if (activeTrip) {
    const rawCoverRef = activeTrip.coverImage || '';
    activeTrip.coverImageRef = rawCoverRef;
    if (includeMedia) {
      const bundle = readTripMediaBundle_(ss, activeTripId, rawCoverRef);
      activeTrip.coverImage = bundle.coverImage;
      chapterImages = bundle.chapterImages;
    } else if (rawCoverRef.indexOf('media:') === 0) {
      // 초기 부팅 HTML 경량화를 위해 대용량 Base64 이미지는 getTripMedia로 비동기 로딩
      activeTrip.coverImage = '';
    }
  }

  const schedules = readSheetRecords_(ss, APP_CONFIG.SHEETS.SCHEDULES)
    .filter(function (r) { return String(r.tripId).trim() === activeTripId; })
    .map(serializeSchedule_)
    .sort(function (a, b) {
      if (a.date !== b.date) return a.date.localeCompare(b.date);
      if (a.sortOrder !== b.sortOrder) return a.sortOrder - b.sortOrder;
      return String(a.startTime || '99:99').localeCompare(String(b.startTime || '99:99'));
    });

  const transports = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRANSPORTS)
    .filter(function (r) { return String(r.tripId).trim() === activeTripId; })
    .map(serializeTransport_)
    .sort(function (a, b) {
      if (a.sortOrder !== b.sortOrder) return a.sortOrder - b.sortOrder;
      return String(a.depDateTime || '').localeCompare(String(b.depDateTime || ''));
    });

  const accommodations = readSheetRecords_(ss, APP_CONFIG.SHEETS.ACCOMMODATIONS)
    .filter(function (r) { return String(r.tripId).trim() === activeTripId; })
    .map(serializeAccommodation_)
    .sort(function (a, b) {
      if (a.sortOrder !== b.sortOrder) return a.sortOrder - b.sortOrder;
      return String(a.checkIn || '').localeCompare(String(b.checkIn || ''));
    });

  const expenses = readSheetRecords_(ss, APP_CONFIG.SHEETS.EXPENSES)
    .filter(function (r) { return String(r.tripId).trim() === activeTripId; })
    .map(serializeExpense_)
    .sort(function (a, b) {
      if (a.date !== b.date) return String(a.date || '9999').localeCompare(String(b.date || '9999'));
      return a.id.localeCompare(b.id);
    });

  const checklists = readSheetRecords_(ss, APP_CONFIG.SHEETS.CHECKLISTS)
    .filter(function (r) { return String(r.tripId).trim() === activeTripId; })
    .map(serializeChecklist_)
    .sort(function (a, b) {
      if (a.sortOrder !== b.sortOrder) return a.sortOrder - b.sortOrder;
      return a.id.localeCompare(b.id);
    });

  const notes = readSheetRecords_(ss, APP_CONFIG.SHEETS.NOTES)
    .filter(function (r) { return String(r.tripId).trim() === activeTripId; })
    .map(serializeNote_)
    .sort(function (a, b) {
      if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
      return String(b.updatedAt || '').localeCompare(String(a.updatedAt || ''));
    });

  const sync = readSyncMeta_(ss);
  const activities = readRecentActivities_(ss, 30);

  const coreState = {
    trips: trips,
    activeTripId: activeTripId,
    activeTrip: activeTrip,
    schedules: schedules,
    transports: transports,
    accommodations: accommodations,
    expenses: expenses,
    checklists: checklists,
    notes: notes,
    chapterImages: chapterImages,
    swissComparison: activeTripId === 'trip_honeymoon_2027' ? getSwissPassComparisonTable_() : null,
    sync: sync,
    activities: activities,
    spreadsheetUrl: ss.getUrl()
  };

  if (!includeMedia && sync && sync.revision) {
    const stateKey = APP_CONFIG.CACHE_KEYS.STATE_PREFIX + reqKey + '_r' + sync.revision;
    writeCachedJsonChunked_(cache, stateKey, coreState, 3600);
  }

  return Object.assign({}, coreState, {
    user: user,
    isAdmin: user && user.role === 'admin',
    mediaDeferred: !includeMedia,
    serverToday: Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd')
  });
}

/* ============================================================================
 * 클라이언트 호출 API (조회 및 동기화)
 * ========================================================================== */

function getPlannerState(tripId) {
  const user = requireAuthorized_();
  return {
    ok: true,
    state: buildPlannerState_(String(tripId || '').trim(), user)
  };
}

/**
 * 대용량 배경·챕터 이미지만 단일 시트 스캔으로 비동기 조회
 */
function getTripMedia(tripId) {
  const user = requireAuthorized_();
  const targetTripId = String(tripId || '').trim();
  if (!targetTripId) {
    return { ok: true, tripId: '', revision: 0, coverImage: '', chapterImages: {} };
  }
  const ss = ensureSpreadsheet_(user);
  const trips = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRIPS).map(serializeTrip_);
  const found = trips.find(function (t) { return t.id === targetTripId; });
  const coverRef = found ? (found.coverImage || '') : '';
  const bundle = readTripMediaBundle_(ss, targetTripId, coverRef);
  const sync = readSyncMeta_(ss);
  return {
    ok: true,
    tripId: targetTripId,
    revision: sync.revision,
    coverImage: bundle.coverImage,
    chapterImages: bundle.chapterImages
  };
}

function checkSync(tripId, clientRevision) {
  const user = requireAuthorized_();
  const cache = CacheService.getScriptCache();
  let serverRev = Number(cache.get(APP_CONFIG.CACHE_KEYS.REVISION) || '0');

  if (!serverRev) {
    const ss = ensureSpreadsheet_(user);
    serverRev = readSyncMeta_(ss).revision;
  }

  if (serverRev <= Number(clientRevision || 0)) {
    return {
      ok: true,
      upToDate: true,
      revision: serverRev
    };
  }

  return {
    ok: true,
    upToDate: false,
    revision: serverRev,
    state: buildPlannerState_(String(tripId || '').trim(), user)
  };
}

/* ============================================================================
 * 여행(Trips) CRUD 및 환율 관리
 * ========================================================================== */

function saveTrip(payload) {
  const user = requireAuthorized_();
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');

  const title = String(payload.title || '').trim();
  if (!title) throw new Error('여행명을 입력해 주세요.');
  const startDate = normalizeDateStr_(payload.startDate);
  const endDate = normalizeDateStr_(payload.endDate);
  if (!startDate || !endDate) throw new Error('여행 시작일과 종료일을 입력해 주세요.');
  if (endDate < startDate) throw new Error('종료일은 시작일보다 빠를 수 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.TRIPS);
    const records = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRIPS);
    const now = new Date().toISOString();
    const actor = user.name || user.email;
    const id = String(payload.id || '').trim();

    const defaultRates = { KRW: 1, EUR: 1427, CHF: 1545, USD: 1400, JPY: 9.5 };
    const inputRates = payload.rates && typeof payload.rates === 'object' ? payload.rates : defaultRates;
    const cleanRates = { KRW: 1 };
    Object.keys(inputRates).forEach(function (cur) {
      const k = String(cur || '').trim().toUpperCase();
      const v = Number(inputRates[cur]);
      if (k && isFinite(v) && v > 0) cleanRates[k] = v;
    });
    cleanRates.KRW = 1;

    let savedId = id;
    if (id) {
      const existing = records.find(function (r) { return String(r.id).trim() === id; });
      if (!existing) {
        return {
          ok: false,
          conflict: true,
          conflictType: 'DELETED',
          message: '다른 사용자가 이 여행을 이미 삭제했습니다.',
          state: buildPlannerState_('', user)
        };
      }
      if (payload.expectedUpdatedAt && !payload.forceOverwrite && String(existing.updatedAt || '') !== payload.expectedUpdatedAt) {
        return {
          ok: false,
          conflict: true,
          conflictType: 'MODIFIED',
          message: (existing.updatedBy || '다른 사용자') + '님이 방금 이 여행 정보를 수정했습니다.',
          state: buildPlannerState_(id, user)
        };
      }

      const rawCover = sanitizeCoverImage_(payload.coverImage);
      let storedCover = rawCover;
      if (rawCover && rawCover.length > 44000) {
        storedCover = saveMediaChunks_(ss, 'cover_' + id, rawCover, now);
      } else if (!rawCover || /^https?:\/\//i.test(rawCover)) {
        saveMediaChunks_(ss, 'cover_' + id, '', now);
      }

      const updated = {
        id: id,
        title: title.slice(0, 100),
        subtitle: String(payload.subtitle || '').trim().slice(0, 140),
        startDate: startDate,
        endDate: endDate,
        cities: String(payload.cities || '').trim().slice(0, 200),
        travelers: String(payload.travelers || '').trim().slice(0, 80),
        coverImage: storedCover,
        baseCurrency: String(payload.baseCurrency || 'KRW').trim() || 'KRW',
        ratesJson: JSON.stringify(cleanRates),
        rateDate: normalizeDateStr_(payload.rateDate) || Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd'),
        memo: String(payload.memo || '').trim().slice(0, 500),
        updatedAt: now,
        updatedBy: actor
      };
      writeSingleRow_(sheet, APP_CONFIG.SHEETS.TRIPS, existing._rowNumber, updated);
      bumpSyncMeta_(ss, user, id, '여행 수정', actor + "님이 '" + title + "' 여행 정보를 수정했습니다.");
    } else {
      savedId = makeUid_('trip');
      const rawNewCover = sanitizeCoverImage_(payload.coverImage);
      let storedNewCover = rawNewCover;
      if (rawNewCover && rawNewCover.length > 44000) {
        storedNewCover = saveMediaChunks_(ss, 'cover_' + savedId, rawNewCover, now);
      }
      const created = {
        id: savedId,
        title: title.slice(0, 100),
        subtitle: String(payload.subtitle || '').trim().slice(0, 140),
        startDate: startDate,
        endDate: endDate,
        cities: String(payload.cities || '').trim().slice(0, 200),
        travelers: String(payload.travelers || '').trim().slice(0, 80),
        coverImage: storedNewCover,
        baseCurrency: String(payload.baseCurrency || 'KRW').trim() || 'KRW',
        ratesJson: JSON.stringify(cleanRates),
        rateDate: normalizeDateStr_(payload.rateDate) || Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd'),
        memo: String(payload.memo || '').trim().slice(0, 500),
        updatedAt: now,
        updatedBy: actor
      };
      appendObjectsAsRows_(sheet, SHEET_HEADERS.Trips, [created]);
      bumpSyncMeta_(ss, user, savedId, '여행 등록', actor + "님이 새 여행 '" + title + "'을(를) 추가했습니다.");
    }

    return {
      ok: true,
      savedId: savedId,
      state: buildPlannerState_(savedId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

function saveTripRates(tripId, ratesObj, rateDate) {
  const user = requireAuthorized_();
  const targetTripId = String(tripId || '').trim();
  if (!targetTripId) throw new Error('여행 ID가 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.TRIPS);
    const records = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRIPS);
    const existing = records.find(function (r) { return String(r.id).trim() === targetTripId; });
    if (!existing) throw new Error('해당 여행을 찾을 수 없습니다.');

    const cleanRates = { KRW: 1 };
    Object.keys(ratesObj || {}).forEach(function (k) {
      const code = String(k || '').trim().toUpperCase();
      const val = Number(ratesObj[k]);
      if (code && isFinite(val) && val > 0) cleanRates[code] = val;
    });
    cleanRates.KRW = 1;

    const now = new Date().toISOString();
    const actor = user.name || user.email;
    const cleanDate = normalizeDateStr_(rateDate) || Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd');

    existing.ratesJson = JSON.stringify(cleanRates);
    existing.rateDate = cleanDate;
    existing.updatedAt = now;
    existing.updatedBy = actor;
    writeSingleRow_(sheet, APP_CONFIG.SHEETS.TRIPS, existing._rowNumber, existing);

    const meta = bumpSyncMeta_(ss, user, targetTripId, '환율 수정', actor + '님이 적용 환율을 업데이트했습니다.');
    return {
      ok: true,
      rates: cleanRates,
      rateDate: cleanDate,
      sync: meta.sync,
      activity: meta.activity,
      state: buildPlannerState_(targetTripId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 대시보드 히어로 배경 사진 빠른 변경 / 초기화 (업로드 압축 이미지 또는 URL 지원)
 */
function saveTripCoverImage(tripId, coverImage) {
  const user = requireAuthorized_();
  const targetTripId = String(tripId || '').trim();
  if (!targetTripId) throw new Error('여행 ID가 없습니다.');

  const cleanCover = sanitizeCoverImage_(coverImage);

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.TRIPS);
    const records = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRIPS);
    const existing = records.find(function (r) { return String(r.id).trim() === targetTripId; });
    if (!existing) throw new Error('해당 여행을 찾을 수 없습니다.');

    const now = new Date().toISOString();
    const actor = user.name || user.email;
    const mediaKey = 'cover_' + targetTripId;
    let storedCover = cleanCover;
    if (cleanCover && cleanCover.length > 44000) {
      storedCover = saveMediaChunks_(ss, mediaKey, cleanCover, now);
    } else {
      saveMediaChunks_(ss, mediaKey, '', now);
    }
    existing.coverImage = storedCover;
    existing.updatedAt = now;
    existing.updatedBy = actor;
    writeSingleRow_(sheet, APP_CONFIG.SHEETS.TRIPS, existing._rowNumber, existing);

    const actionMsg = cleanCover ? '배경 사진 변경' : '배경 사진 초기화';
    const detailMsg = cleanCover
      ? actor + '님이 대시보드 배경 사진을 변경했습니다.'
      : actor + '님이 대시보드 배경 사진을 기본 디자인으로 초기화했습니다.';
    const meta = bumpSyncMeta_(ss, user, targetTripId, actionMsg, detailMsg);

    return {
      ok: true,
      coverImage: cleanCover,
      sync: meta.sync,
      activity: meta.activity,
      state: buildPlannerState_(targetTripId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 주요 여행 일정 챕터 썸네일 직접 업로드 / URL 지정 / 자동(위키피디아) 초기화
 */
function saveChapterImage(tripId, chapterKey, imageData) {
  const user = requireAuthorized_();
  const cleanTripId = String(tripId || '').trim();
  const cleanKey = String(chapterKey || '').trim().replace(/[^A-Za-z0-9_-]/g, '').slice(0, 60);
  if (!cleanTripId || !cleanKey) throw new Error('여행 또는 구간 식별자가 올바르지 않습니다.');

  const cleanImg = sanitizeCoverImage_(imageData);

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const now = new Date().toISOString();
    const actor = user.name || user.email;
    const mediaKey = 'chthumb_' + cleanTripId + '__' + cleanKey;
    saveMediaChunks_(ss, mediaKey, cleanImg, now);

    const actionMsg = cleanImg ? '구간 썸네일 변경' : '구간 썸네일 자동 복원';
    const detailMsg = cleanImg
      ? actor + '님이 주요 일정 썸네일 사진을 설정했습니다.'
      : actor + '님이 주요 일정 썸네일을 위키피디아 자동 연동으로 복원했습니다.';
    const meta = bumpSyncMeta_(ss, user, cleanTripId, actionMsg, detailMsg);

    return {
      ok: true,
      chapterKey: cleanKey,
      sync: meta.sync,
      activity: meta.activity,
      state: buildPlannerState_(cleanTripId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteTrip(tripId) {
  const user = requireAdmin_();
  const targetTripId = String(tripId || '').trim();
  if (!targetTripId) throw new Error('삭제할 여행 ID가 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const trips = readSheetRecords_(ss, APP_CONFIG.SHEETS.TRIPS);
    if (trips.length <= 1) {
      throw new Error('최소 1개의 여행 계획은 남겨두어야 합니다.');
    }
    const target = trips.find(function (t) { return String(t.id).trim() === targetTripId; });
    if (!target) throw new Error('삭제할 여행을 찾을 수 없습니다.');

    // 하위 도메인 데이터 함께 정리
    [
      APP_CONFIG.SHEETS.SCHEDULES,
      APP_CONFIG.SHEETS.TRANSPORTS,
      APP_CONFIG.SHEETS.ACCOMMODATIONS,
      APP_CONFIG.SHEETS.EXPENSES,
      APP_CONFIG.SHEETS.CHECKLISTS,
      APP_CONFIG.SHEETS.NOTES
    ].forEach(function (sheetName) {
      const sheet = ss.getSheetByName(sheetName);
      const recs = readSheetRecords_(ss, sheetName);
      recs
        .filter(function (r) { return String(r.tripId).trim() === targetTripId; })
        .map(function (r) { return r._rowNumber; })
        .sort(function (a, b) { return b - a; })
        .forEach(function (rowNum) { sheet.deleteRow(rowNum); });
    });

    ss.getSheetByName(APP_CONFIG.SHEETS.TRIPS).deleteRow(target._rowNumber);
    bumpSyncMeta_(ss, user, targetTripId, '여행 삭제', (user.name || user.email) + "님이 '" + target.title + "' 여행을 삭제했습니다.");

    return {
      ok: true,
      state: buildPlannerState_('', user)
    };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * 공통 단건 저장/삭제 엔진 (동시 수정 충돌 감지 포함)
 * ========================================================================== */

function upsertDomainRecord_(sheetName, idPrefix, tripId, payload, buildRecordFn, actionLabel, titleForLog) {
  const user = requireAuthorized_();
  const cleanTripId = String(tripId || '').trim();
  if (!cleanTripId) throw new Error('여행을 먼저 선택해 주세요.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(sheetName);
    const records = readSheetRecords_(ss, sheetName);
    const id = String(payload.id || '').trim();
    const now = new Date().toISOString();
    const actor = user.name || user.email;

    if (id) {
      const existing = records.find(function (r) { return String(r.id).trim() === id; });
      if (!existing) {
        return {
          ok: false,
          conflict: true,
          conflictType: 'DELETED',
          message: '다른 사용자가 이 항목을 이미 삭제했습니다.',
          state: buildPlannerState_(cleanTripId, user)
        };
      }
      if (payload.expectedUpdatedAt && !payload.forceOverwrite && String(existing.updatedAt || '') !== payload.expectedUpdatedAt) {
        return {
          ok: false,
          conflict: true,
          conflictType: 'MODIFIED',
          message: (existing.updatedBy || '다른 사용자') + '님이 방금 이 항목을 수정했습니다.',
          state: buildPlannerState_(cleanTripId, user)
        };
      }

      const updated = buildRecordFn(id, existing, records, now, actor);
      writeSingleRow_(sheet, sheetName, existing._rowNumber, updated);
      const meta = bumpSyncMeta_(ss, user, cleanTripId, actionLabel + ' 수정', actor + "님이 '" + titleForLog + "'을(를) 수정했습니다.");
      return {
        ok: true,
        savedId: id,
        sync: meta.sync,
        activity: meta.activity,
        state: buildPlannerState_(cleanTripId, user)
      };
    }

    const newId = makeUid_(idPrefix);
    const created = buildRecordFn(newId, null, records, now, actor);
    appendObjectsAsRows_(sheet, SHEET_HEADERS[sheetName], [created]);
    const meta = bumpSyncMeta_(ss, user, cleanTripId, actionLabel + ' 등록', actor + "님이 '" + titleForLog + "'을(를) 추가했습니다.");
    return {
      ok: true,
      savedId: newId,
      sync: meta.sync,
      activity: meta.activity,
      state: buildPlannerState_(cleanTripId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteDomainRecord_(sheetName, tripId, id, actionLabel, nameField) {
  const user = requireAuthorized_();
  const cleanTripId = String(tripId || '').trim();
  const cleanId = String(id || '').trim();
  if (!cleanId) throw new Error('삭제할 항목 ID가 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(sheetName);
    const records = readSheetRecords_(ss, sheetName);
    const target = records.find(function (r) { return String(r.id).trim() === cleanId; });
    if (!target) {
      return {
        ok: true,
        deleted: false,
        state: buildPlannerState_(cleanTripId, user)
      };
    }
    sheet.deleteRow(target._rowNumber);
    const actor = user.name || user.email;
    const label = String(target[nameField || 'title'] || cleanId);
    const meta = bumpSyncMeta_(ss, user, cleanTripId, actionLabel + ' 삭제', actor + "님이 '" + label + "'을(를) 삭제했습니다.");
    return {
      ok: true,
      deleted: true,
      sync: meta.sync,
      activity: meta.activity,
      state: buildPlannerState_(cleanTripId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * 1. 일자별 일정 (Schedules) API
 * ========================================================================== */

function saveSchedule(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');
  const title = String(payload.title || '').trim();
  if (!title) throw new Error('일정 활동명을 입력해 주세요.');
  const date = normalizeDateStr_(payload.date);
  if (!date) throw new Error('날짜를 선택해 주세요.');

  const validTypes = { sightseeing: 1, food: 1, transport: 1, lodging: 1, shopping: 1, note: 1 };
  const type = validTypes[payload.type] ? payload.type : 'sightseeing';

  return upsertDomainRecord_(
    APP_CONFIG.SHEETS.SCHEDULES,
    'sch',
    payload.tripId,
    payload,
    function (id, existing, allRecs, now, actor) {
      let sortOrder = existing ? normalizeNumber_(existing.sortOrder, 10) : 0;
      if (!existing) {
        const sameDay = allRecs.filter(function (r) {
          return String(r.tripId).trim() === String(payload.tripId).trim() && normalizeDateStr_(r.date) === date;
        });
        const maxSort = sameDay.reduce(function (m, r) { return Math.max(m, normalizeNumber_(r.sortOrder, 0)); }, 0);
        sortOrder = maxSort + 10;
      } else if (payload.sortOrder !== undefined && payload.sortOrder !== '') {
        sortOrder = normalizeNumber_(payload.sortOrder, sortOrder);
      }

      return {
        id: id,
        tripId: String(payload.tripId).trim(),
        date: date,
        startTime: String(payload.startTime || '').trim(),
        endTime: String(payload.endTime || '').trim(),
        duration: String(payload.duration || '').trim().slice(0, 40),
        title: title.slice(0, 140),
        location: String(payload.location || '').trim().slice(0, 160),
        type: type,
        completed: payload.completed === true,
        estimatedCost: Math.max(0, normalizeNumber_(payload.estimatedCost, 0)),
        currency: String(payload.currency || 'EUR').trim().toUpperCase(),
        mapUrl: sanitizeUrl_(payload.mapUrl),
        bookingUrl: sanitizeUrl_(payload.bookingUrl),
        memo: String(payload.memo || '').trim().slice(0, 500),
        sortOrder: sortOrder,
        updatedAt: now,
        updatedBy: actor
      };
    },
    '일정',
    title
  );
}

function toggleScheduleDone(tripId, scheduleId, completed) {
  const user = requireAuthorized_();
  const cleanTripId = String(tripId || '').trim();
  const cleanId = String(scheduleId || '').trim();
  if (!cleanId) throw new Error('일정 ID가 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.SCHEDULES);
    const records = readSheetRecords_(ss, APP_CONFIG.SHEETS.SCHEDULES);
    const existing = records.find(function (r) { return String(r.id).trim() === cleanId; });
    if (!existing) throw new Error('해당 일정을 찾을 수 없습니다.');

    const now = new Date().toISOString();
    const actor = user.name || user.email;
    const isDone = completed === true;
    // completed = 10th col, updatedAt = 17th col, updatedBy = 18th col
    sheet.getRange(existing._rowNumber, 10).setValue(isDone);
    sheet.getRange(existing._rowNumber, 17, 1, 2).setValues([[now, actor]]);

    const statusText = isDone ? '완료' : '미완료';
    const meta = bumpSyncMeta_(ss, user, cleanTripId, '일정 체크', actor + "님이 '" + existing.title + "' 일정을 " + statusText + ' 처리했습니다.');
    return {
      ok: true,
      id: cleanId,
      completed: isDone,
      updatedAt: now,
      updatedBy: actor,
      sync: meta.sync,
      activity: meta.activity
    };
  } finally {
    lock.releaseLock();
  }
}

function reorderSchedules(tripId, date, orderedIds) {
  const user = requireAuthorized_();
  const cleanTripId = String(tripId || '').trim();
  const cleanDate = normalizeDateStr_(date);
  if (!Array.isArray(orderedIds) || orderedIds.length === 0) {
    throw new Error('변경할 순서 정보가 없습니다.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.SCHEDULES);
    const records = readSheetRecords_(ss, APP_CONFIG.SHEETS.SCHEDULES);
    const dayRecs = records.filter(function (r) {
      return String(r.tripId).trim() === cleanTripId && normalizeDateStr_(r.date) === cleanDate;
    });
    if (dayRecs.length <= 1) return { ok: true, sync: readSyncMeta_(ss) };

    const byId = {};
    dayRecs.forEach(function (r) { byId[String(r.id).trim()] = r; });

    const ordered = [];
    const seen = {};
    orderedIds.forEach(function (id) {
      const cid = String(id || '').trim();
      if (byId[cid] && !seen[cid]) {
        ordered.push(byId[cid]);
        seen[cid] = true;
      }
    });
    dayRecs.forEach(function (r) {
      const cid = String(r.id).trim();
      if (!seen[cid]) ordered.push(r);
    });

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      // sortOrder = 16th col
      const colRange = sheet.getRange(2, 16, lastRow - 1, 1);
      const colVals = colRange.getValues();
      ordered.forEach(function (rec, idx) {
        const arrIdx = rec._rowNumber - 2;
        if (arrIdx >= 0 && arrIdx < colVals.length) {
          colVals[arrIdx][0] = (idx + 1) * 10;
        }
      });
      colRange.setValues(colVals);
    }

    const actor = user.name || user.email;
    const meta = bumpSyncMeta_(ss, user, cleanTripId, '일정 순서 변경', actor + '님이 ' + cleanDate + ' 일정 순서를 변경했습니다.');
    return {
      ok: true,
      sync: meta.sync,
      activity: meta.activity,
      state: buildPlannerState_(cleanTripId, user)
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteSchedule(tripId, scheduleId) {
  return deleteDomainRecord_(APP_CONFIG.SHEETS.SCHEDULES, tripId, scheduleId, '일정', 'title');
}

/* ============================================================================
 * 2. 교통편 (Transports) API
 * ========================================================================== */

function saveTransport(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');
  const title = String(payload.title || '').trim();
  if (!title) throw new Error('교통편 제목을 입력해 주세요.');

  return upsertDomainRecord_(
    APP_CONFIG.SHEETS.TRANSPORTS,
    'trn',
    payload.tripId,
    payload,
    function (id, existing, allRecs, now, actor) {
      let sortOrder = existing ? normalizeNumber_(existing.sortOrder, 10) : 0;
      if (!existing) {
        const same = allRecs.filter(function (r) { return String(r.tripId).trim() === String(payload.tripId).trim(); });
        sortOrder = same.reduce(function (m, r) { return Math.max(m, normalizeNumber_(r.sortOrder, 0)); }, 0) + 10;
      }
      return {
        id: id,
        tripId: String(payload.tripId).trim(),
        category: String(payload.category || 'train').trim(),
        title: title.slice(0, 140),
        carrierCode: String(payload.carrierCode || '').trim().slice(0, 80),
        depDateTime: String(payload.depDateTime || '').trim(),
        depTimezone: String(payload.depTimezone || 'CET').trim(),
        arrDateTime: String(payload.arrDateTime || '').trim(),
        arrTimezone: String(payload.arrTimezone || 'CET').trim(),
        origin: String(payload.origin || '').trim().slice(0, 140),
        destination: String(payload.destination || '').trim().slice(0, 140),
        seatInfo: String(payload.seatInfo || '').trim().slice(0, 100),
        bookingRef: String(payload.bookingRef || '').trim().slice(0, 100),
        amount: Math.max(0, normalizeNumber_(payload.amount, 0)),
        currency: String(payload.currency || 'KRW').trim().toUpperCase(),
        paymentStatus: String(payload.paymentStatus || 'planned').trim(),
        bookingUrl: sanitizeUrl_(payload.bookingUrl),
        memo: String(payload.memo || '').trim().slice(0, 500),
        sortOrder: sortOrder,
        updatedAt: now,
        updatedBy: actor
      };
    },
    '교통편',
    title
  );
}

function deleteTransport(tripId, transportId) {
  return deleteDomainRecord_(APP_CONFIG.SHEETS.TRANSPORTS, tripId, transportId, '교통편', 'title');
}

/* ============================================================================
 * 3. 숙소 (Accommodations) API
 * ========================================================================== */

function saveAccommodation(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');
  const name = String(payload.name || '').trim();
  if (!name) throw new Error('숙소명을 입력해 주세요.');

  return upsertDomainRecord_(
    APP_CONFIG.SHEETS.ACCOMMODATIONS,
    'acc',
    payload.tripId,
    payload,
    function (id, existing, allRecs, now, actor) {
      let sortOrder = existing ? normalizeNumber_(existing.sortOrder, 10) : 0;
      if (!existing) {
        const same = allRecs.filter(function (r) { return String(r.tripId).trim() === String(payload.tripId).trim(); });
        sortOrder = same.reduce(function (m, r) { return Math.max(m, normalizeNumber_(r.sortOrder, 0)); }, 0) + 10;
      }
      return {
        id: id,
        tripId: String(payload.tripId).trim(),
        name: name.slice(0, 140),
        city: String(payload.city || '').trim().slice(0, 80),
        nights: Math.max(0, Math.round(normalizeNumber_(payload.nights, 1))),
        checkIn: String(payload.checkIn || '').trim(),
        checkOut: String(payload.checkOut || '').trim(),
        address: String(payload.address || '').trim().slice(0, 240),
        bookingRef: String(payload.bookingRef || '').trim().slice(0, 100),
        cost: Math.max(0, normalizeNumber_(payload.cost, 0)),
        currency: String(payload.currency || 'EUR').trim().toUpperCase(),
        paymentStatus: String(payload.paymentStatus || 'paid').trim(),
        bookingUrl: sanitizeUrl_(payload.bookingUrl),
        mapUrl: sanitizeUrl_(payload.mapUrl),
        memo: String(payload.memo || '').trim().slice(0, 600),
        sortOrder: sortOrder,
        updatedAt: now,
        updatedBy: actor
      };
    },
    '숙소',
    name
  );
}

function deleteAccommodation(tripId, accommodationId) {
  return deleteDomainRecord_(APP_CONFIG.SHEETS.ACCOMMODATIONS, tripId, accommodationId, '숙소', 'name');
}

/* ============================================================================
 * 4. 경비 (Expenses) API
 * ========================================================================== */

function saveExpense(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');
  const title = String(payload.title || '').trim();
  if (!title) throw new Error('지출 항목명을 입력해 주세요.');

  return upsertDomainRecord_(
    APP_CONFIG.SHEETS.EXPENSES,
    'exp',
    payload.tripId,
    payload,
    function (id, existing, allRecs, now, actor) {
      const est = Math.max(0, normalizeNumber_(payload.estimatedAmount, 0));
      const act = Math.max(0, normalizeNumber_(payload.actualAmount, 0));
      const rate = Math.max(0, normalizeNumber_(payload.exchangeRate, 0));
      const status = payload.paymentStatus === 'paid' || act > 0 ? 'paid' : 'planned';
      return {
        id: id,
        tripId: String(payload.tripId).trim(),
        date: normalizeDateStr_(payload.date),
        category: String(payload.category || 'etc').trim(),
        title: title.slice(0, 140),
        currency: String(payload.currency || 'KRW').trim().toUpperCase(),
        estimatedAmount: est,
        actualAmount: act,
        exchangeRate: rate,
        paymentStatus: status,
        paidBy: String(payload.paidBy || '').trim().slice(0, 60),
        memo: String(payload.memo || '').trim().slice(0, 400),
        updatedAt: now,
        updatedBy: actor
      };
    },
    '경비',
    title
  );
}

function deleteExpense(tripId, expenseId) {
  return deleteDomainRecord_(APP_CONFIG.SHEETS.EXPENSES, tripId, expenseId, '경비', 'title');
}

/* ============================================================================
 * 5. 준비물·예약 체크리스트 (Checklists) API
 * ========================================================================== */

function saveChecklistItem(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');
  const title = String(payload.title || '').trim();
  if (!title) throw new Error('항목 내용을 입력해 주세요.');

  return upsertDomainRecord_(
    APP_CONFIG.SHEETS.CHECKLISTS,
    'chk',
    payload.tripId,
    payload,
    function (id, existing, allRecs, now, actor) {
      let sortOrder = existing ? normalizeNumber_(existing.sortOrder, 10) : 0;
      if (!existing) {
        const same = allRecs.filter(function (r) { return String(r.tripId).trim() === String(payload.tripId).trim(); });
        sortOrder = same.reduce(function (m, r) { return Math.max(m, normalizeNumber_(r.sortOrder, 0)); }, 0) + 10;
      }
      const checked = payload.checked === true;
      return {
        id: id,
        tripId: String(payload.tripId).trim(),
        category: String(payload.category || '기타').trim().slice(0, 40),
        title: title.slice(0, 160),
        dueInfo: String(payload.dueInfo || '').trim().slice(0, 80),
        checked: checked,
        checkedBy: checked ? (String(payload.checkedBy || '').trim() || actor) : '',
        bookingUrl: sanitizeUrl_(payload.bookingUrl),
        memo: String(payload.memo || '').trim().slice(0, 400),
        sortOrder: sortOrder,
        updatedAt: now,
        updatedBy: actor
      };
    },
    '준비물',
    title
  );
}

function toggleChecklistItem(tripId, itemId, checked) {
  const user = requireAuthorized_();
  const cleanTripId = String(tripId || '').trim();
  const cleanId = String(itemId || '').trim();
  if (!cleanId) throw new Error('체크리스트 ID가 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const ss = ensureSpreadsheet_(user);
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.CHECKLISTS);
    const records = readSheetRecords_(ss, APP_CONFIG.SHEETS.CHECKLISTS);
    const existing = records.find(function (r) { return String(r.id).trim() === cleanId; });
    if (!existing) throw new Error('해당 준비물 항목을 찾을 수 없습니다.');

    const now = new Date().toISOString();
    const actor = user.name || user.email;
    const isChecked = checked === true;
    const checkedBy = isChecked ? actor : '';

    // checked = 6th col, checkedBy = 7th col, updatedAt = 11th, updatedBy = 12th
    sheet.getRange(existing._rowNumber, 6, 1, 2).setValues([[isChecked, checkedBy]]);
    sheet.getRange(existing._rowNumber, 11, 1, 2).setValues([[now, actor]]);

    const statusText = isChecked ? '완료' : '해제';
    const meta = bumpSyncMeta_(ss, user, cleanTripId, '준비물 체크', actor + "님이 '" + existing.title + "' 항목을 " + statusText + '했습니다.');
    return {
      ok: true,
      id: cleanId,
      checked: isChecked,
      checkedBy: checkedBy,
      updatedAt: now,
      updatedBy: actor,
      sync: meta.sync,
      activity: meta.activity
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteChecklistItem(tripId, itemId) {
  return deleteDomainRecord_(APP_CONFIG.SHEETS.CHECKLISTS, tripId, itemId, '준비물', 'title');
}

/* ============================================================================
 * 6. 여행 일지·메모·사진/링크 (Notes) API
 * ========================================================================== */

function saveNote(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('잘못된 요청입니다.');
  const title = String(payload.title || '').trim();
  if (!title) throw new Error('메모 제목을 입력해 주세요.');

  const photos = Array.isArray(payload.photos) ? payload.photos.filter(function (p) {
    return p && sanitizeUrl_(p.url);
  }).map(function (p) {
    return { label: String(p.label || '').trim().slice(0, 60), url: sanitizeUrl_(p.url) };
  }) : [];

  const links = Array.isArray(payload.links) ? payload.links.filter(function (l) {
    return l && sanitizeUrl_(l.url);
  }).map(function (l) {
    return { label: String(l.label || '').trim().slice(0, 60) || l.url, url: sanitizeUrl_(l.url) };
  }) : [];

  return upsertDomainRecord_(
    APP_CONFIG.SHEETS.NOTES,
    'note',
    payload.tripId,
    payload,
    function (id, existing, allRecs, now, actor) {
      return {
        id: id,
        tripId: String(payload.tripId).trim(),
        date: normalizeDateStr_(payload.date),
        title: title.slice(0, 140),
        content: String(payload.content || '').slice(0, 4000),
        photoUrlsJson: JSON.stringify(photos),
        linksJson: JSON.stringify(links),
        pinned: payload.pinned === true,
        updatedAt: now,
        updatedBy: actor
      };
    },
    '여행 일지',
    title
  );
}

function deleteNote(tripId, noteId) {
  return deleteDomainRecord_(APP_CONFIG.SHEETS.NOTES, tripId, noteId, '여행 일지', 'title');
}

/* ============================================================================
 * 관리자 전용: Script Properties 허용 사용자 관리 API
 * ========================================================================== */

function getAllowedUsers() {
  const admin = requireAdmin_();
  const ss = ensureSpreadsheet_(admin);
  const users = readAllowedUsersFromProps_(admin.email);
  return {
    ok: true,
    users: users,
    spreadsheetUrl: ss.getUrl(),
    spreadsheetId: ss.getId()
  };
}

function saveAllowedUser(userPayload) {
  const admin = requireAdmin_();
  const email = normalizeEmail_(userPayload && userPayload.email);
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('올바른 이메일 주소를 입력해 주세요.');
  }

  const name = String(userPayload.name || '').trim() || email.split('@')[0];
  const role = userPayload.role === 'admin' ? 'admin' : 'editor';
  const active = userPayload.active !== false;

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const users = readAllowedUsersFromProps_(admin.email);
    const idx = users.findIndex(function (u) { return u.email === email; });
    const existing = idx >= 0 ? users[idx] : null;

    if (existing && existing.role === 'admin' && existing.active && (role !== 'admin' || !active)) {
      const otherActiveAdmins = users.filter(function (u) {
        return u.email !== email && u.role === 'admin' && u.active;
      });
      if (otherActiveAdmins.length === 0) {
        throw new Error('최소 1명의 활성 관리자가 필요합니다.');
      }
    }

    const now = new Date().toISOString();
    const record = {
      email: email,
      name: name,
      role: role,
      active: active,
      addedAt: existing && existing.addedAt ? existing.addedAt : now
    };

    if (idx >= 0) {
      users[idx] = record;
    } else {
      users.push(record);
    }

    const savedUsers = writeAllowedUsersToProps_(users);
    const ss = ensureSpreadsheet_(admin);
    bumpSyncMeta_(ss, admin, '', '권한 설정', (admin.name || admin.email) + '님이 허용 사용자(' + name + ') 정보를 저장했습니다.');

    return {
      ok: true,
      users: savedUsers,
      spreadsheetUrl: ss.getUrl(),
      spreadsheetId: ss.getId()
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteAllowedUser(email) {
  const admin = requireAdmin_();
  const targetEmail = normalizeEmail_(email);
  if (!targetEmail) throw new Error('삭제할 이메일이 없습니다.');

  const lock = LockService.getScriptLock();
  lock.waitLock(APP_CONFIG.LOCK_TIMEOUT_MS);
  try {
    const users = readAllowedUsersFromProps_(admin.email);
    const existing = users.find(function (u) { return u.email === targetEmail; });
    const ss = ensureSpreadsheet_(admin);
    if (!existing) {
      return {
        ok: true,
        users: users,
        spreadsheetUrl: ss.getUrl(),
        spreadsheetId: ss.getId()
      };
    }

    if (targetEmail === admin.email) {
      throw new Error('현재 로그인한 본인 계정은 삭제할 수 없습니다.');
    }

    if (existing.role === 'admin' && existing.active) {
      const otherAdmins = users.filter(function (u) {
        return u.email !== targetEmail && u.role === 'admin' && u.active;
      });
      if (otherAdmins.length === 0) {
        throw new Error('최소 1명의 활성 관리자가 필요합니다.');
      }
    }

    const filtered = users.filter(function (u) { return u.email !== targetEmail; });
    const savedUsers = writeAllowedUsersToProps_(filtered);
    bumpSyncMeta_(ss, admin, '', '권한 삭제', (admin.name || admin.email) + '님이 허용 사용자(' + existing.name + ')를 제거했습니다.');

    return {
      ok: true,
      users: savedUsers,
      spreadsheetUrl: ss.getUrl(),
      spreadsheetId: ss.getId()
    };
  } finally {
    lock.releaseLock();
  }
}
