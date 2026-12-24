/**
 * 會議簽到系統模組（GPS + QR Code 四合一簽到）
 * 整併於 linebot-school-notifier，但權限、場次、紀錄、報表與 LIFF 皆獨立運作：
 * - 共用主試算表的 Teacher_List（A 姓名、B Email、C 接收通知、D 身分標籤、E 備註、F LINE UID、G 暱稱、H 綁定時間、I 薪資識別碼(末3碼)、J 綁定狀態）
 * - 簽到資料表（會議地點與時間設定、簽到紀錄、簽到管理員名單）獨立存取：
 *   若設定指令碼屬性 CHECKIN_SPREADSHEET_ID，則讀寫該獨立試算表；未設定時 fallback 至主試算表。
 * - 簽到管理員權限僅檢查「簽到管理員名單」（相容舊名「管理員名單」）與各場次「會議管理員」，
 *   與公告系統 ADMIN_USER_ID 及收件系統各科召集人完全分離。
 */

const CHECKIN_TZ = 'Asia/Taipei';
const CHECKIN_CACHE_TTL_SECONDS = 1200; // 快取存活時間：20 分鐘
const CHECKIN_SHEET_TEACHERS = 'Teacher_List';
const CHECKIN_SHEET_MEETINGS = '會議地點與時間設定';
const CHECKIN_SHEET_LOGS = '簽到紀錄';
const CHECKIN_SHEET_ADMINS = '簽到管理員名單';
const CHECKIN_SHEET_ADMINS_LEGACY = '管理員名單';

const CHECKIN_CACHE_KEY_TEACHERS = 'CHECKIN_TEACHER_LIST';
const CHECKIN_CACHE_KEY_MEETINGS = 'CHECKIN_MEETING_SETTINGS';
const CHECKIN_CACHE_KEY_ADMINS = 'CHECKIN_SYSTEM_ADMINS';
const CHECKIN_CACHE_KEY_SETTINGS = 'CHECKIN_SYSTEM_SETTINGS';
const CHECKIN_CACHE_PREFIX_REPORT_DL = 'CHECKIN_REPORT_DL_';

const CHECKIN_API_ACTIONS = [
  'getInitialData',
  'bindUser',
  'processQrCheckIn',
  'processGpsAutoCheckIn',
  'getAdminDashboardData',
  'adminManualCheckIn',
  'sendReminders',
  'getMeetingSettingsData',
  'saveMeetingSetting',
  'toggleMeetingStatus'
];

// ==========================
// 1. 模組路由判斷與資料庫/設定輔助
// ==========================
function checkinIsApiAction_(action) {
  return CHECKIN_API_ACTIONS.includes(String(action || '').trim());
}

function checkinProps_() {
  return PropertiesService.getScriptProperties();
}

function checkinGetAppCache_() {
  return CacheService.getScriptCache();
}

function checkinMasterDb_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const id = String(checkinProps_().getProperty('SPREADSHEET_ID') || '').trim();
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('找不到主試算表（Teacher_List），請確認程式繫結於主試算表或已設定 SPREADSHEET_ID。');
}

function checkinGetDb_() {
  const checkinId = String(checkinProps_().getProperty('CHECKIN_SPREADSHEET_ID') || '').trim();
  if (checkinId) {
    return SpreadsheetApp.openById(checkinId);
  }
  return checkinMasterDb_();
}

function checkinGetLineToken_() {
  const fromProp = String(checkinProps_().getProperty('LINE_CHANNEL_ACCESS_TOKEN') || '').trim();
  if (fromProp) return fromProp;
  return checkinGetSystemSetting_('LINE_CHANNEL_ACCESS_TOKEN');
}

function checkinGetLiffId_() {
  const fromProp = String(checkinProps_().getProperty('CHECKIN_LIFF_ID') || '').trim();
  if (fromProp) return fromProp;
  return checkinGetSystemSetting_('LIFF_ID');
}

function checkinBuildLiffUrl_() {
  const id = checkinGetLiffId_();
  if (!id) return '';
  let webUrl = '';
  try {
    webUrl = ScriptApp.getService().getUrl() || '';
  } catch (e) {
    webUrl = '';
  }
  const params = [`liffId=${encodeURIComponent(id)}`];
  if (webUrl) params.push(`gasUrl=${encodeURIComponent(webUrl)}`);
  return `https://liff.line.me/${id}?${params.join('&')}`;
}

function checkinGetAdminSheet_(ss) {
  const db = ss || checkinGetDb_();
  return db.getSheetByName(CHECKIN_SHEET_ADMINS) || db.getSheetByName(CHECKIN_SHEET_ADMINS_LEGACY);
}

// ==========================
// 2. CacheService 記憶體快取（全數加上 CHECKIN_ 前綴）
// ==========================
function checkinGetCachedTeachers_() {
  const cache = checkinGetAppCache_();
  const cached = cache.get(CHECKIN_CACHE_KEY_TEACHERS);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  const ss = checkinMasterDb_();
  const teacherSheet = ss.getSheetByName(CHECKIN_SHEET_TEACHERS);
  if (!teacherSheet) return [];

  const data = teacherSheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const name = row[0] ? row[0].toString().trim() : '';
    if (!name) continue;
    const email = row[1] ? row[1].toString().trim().toLowerCase() : '';
    const isActive = row[2] !== false && String(row[2] || '').trim().toUpperCase() !== 'FALSE';
    const group = row[3] ? row[3].toString().trim() : '';
    const lineUserId = row[5] ? row[5].toString().trim() : '';
    let idCode = row[8] !== undefined && row[8] !== null ? row[8].toString().trim() : '';
    if (idCode.length > 0 && idCode.length < 3) idCode = idCode.padStart(3, '0');

    list.push({
      rowIndex: i + 1,
      name: name,
      email: email,
      isActive: isActive,
      group: group,
      lineUserId: lineUserId,
      idCode: idCode,
      status: lineUserId ? '已綁定' : '未綁定'
    });
  }

  try {
    const jsonStr = JSON.stringify(list);
    if (jsonStr.length < 100000) {
      cache.put(CHECKIN_CACHE_KEY_TEACHERS, jsonStr, CHECKIN_CACHE_TTL_SECONDS);
    }
  } catch (e) {
    Logger.log('簽到教師快取寫入失敗：' + e);
  }
  return list;
}

function checkinClearTeacherCache_() {
  try {
    checkinGetAppCache_().remove(CHECKIN_CACHE_KEY_TEACHERS);
  } catch (e) {}
}

function checkinGetCachedMeetings_() {
  const cache = checkinGetAppCache_();
  const cached = cache.get(CHECKIN_CACHE_KEY_MEETINGS);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  const ss = checkinGetDb_();
  const sheet = ss.getSheetByName(CHECKIN_SHEET_MEETINGS);
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  const meetings = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0] && row[0] !== 0) continue;
    const rawMode = row[8] ? row[8].toString().trim() : '純QR';
    const checkInMode = ['純QR', 'GPS自動', 'GPS+QR備援', 'QR+GPS雙重'].includes(rawMode) ? rawMode : '純QR';
    const lat = (row[9] !== '' && row[9] !== undefined && row[9] !== null && !isNaN(Number(row[9]))) ? Number(row[9]) : null;
    const lng = (row[10] !== '' && row[10] !== undefined && row[10] !== null && !isNaN(Number(row[10]))) ? Number(row[10]) : null;
    const radius = (row[11] !== '' && row[11] !== undefined && row[11] !== null && !isNaN(Number(row[11])) && Number(row[11]) > 0) ? Number(row[11]) : 100;

    meetings.push({
      rowIndex: i + 1,
      name: row[0] ? row[0].toString().trim() : '',
      dateRule: row[1] instanceof Date ? Utilities.formatDate(row[1], CHECKIN_TZ, 'yyyy/MM/dd') : (row[1] ? row[1].toString().trim() : ''),
      startTime: row[2] instanceof Date ? Utilities.formatDate(row[2], CHECKIN_TZ, 'HH:mm') : (row[2] ? row[2].toString().trim() : ''),
      endTime: row[3] instanceof Date ? Utilities.formatDate(row[3], CHECKIN_TZ, 'HH:mm') : (row[3] ? row[3].toString().trim() : ''),
      passcode: row[4] ? row[4].toString().trim() : '',
      status: row[5] ? row[5].toString().trim() : '停用',
      target: row[6] ? row[6].toString().trim() : '全體',
      meetingAdmins: row[7] ? row[7].toString().trim() : '',
      checkInMode: checkInMode,
      lat: lat,
      lng: lng,
      radius: radius
    });
  }

  try {
    const jsonStr = JSON.stringify(meetings);
    if (jsonStr.length < 100000) {
      cache.put(CHECKIN_CACHE_KEY_MEETINGS, jsonStr, CHECKIN_CACHE_TTL_SECONDS);
    }
  } catch (e) {
    Logger.log('簽到會議快取寫入失敗：' + e);
  }
  return meetings;
}

function checkinClearMeetingCache_() {
  try {
    checkinGetAppCache_().remove(CHECKIN_CACHE_KEY_MEETINGS);
  } catch (e) {}
}

function checkinGetCachedSystemAdmins_() {
  const cache = checkinGetAppCache_();
  const cached = cache.get(CHECKIN_CACHE_KEY_ADMINS);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  const adminSheet = checkinGetAdminSheet_();
  if (!adminSheet) return [];

  const adminData = adminSheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < adminData.length; i++) {
    if (adminData[i][1]) {
      list.push(adminData[i][1].toString().trim());
    }
  }
  try {
    cache.put(CHECKIN_CACHE_KEY_ADMINS, JSON.stringify(list), CHECKIN_CACHE_TTL_SECONDS);
  } catch (e) {}
  return list;
}

function checkinClearAdminCache_() {
  try {
    checkinGetAppCache_().remove(CHECKIN_CACHE_KEY_ADMINS);
  } catch (e) {}
}

function checkinGetCachedSystemSettings_() {
  const cache = checkinGetAppCache_();
  const cached = cache.get(CHECKIN_CACHE_KEY_SETTINGS);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  const ss = checkinGetDb_();
  const sheet = ss.getSheetByName('系統參數') || ss.getSheetByName('系統參數與聯絡設定');
  const settings = {};
  if (sheet) {
    const data = sheet.getDataRange().getValues();
    for (let i = 0; i < data.length; i++) {
      const k = data[i][0] ? data[i][0].toString().trim().toUpperCase().replace(/[^A-Z0-9]/g, '') : '';
      const v = data[i][1] ? data[i][1].toString().trim() : '';
      if (k) settings[k] = v;
    }
  }
  try {
    cache.put(CHECKIN_CACHE_KEY_SETTINGS, JSON.stringify(settings), CHECKIN_CACHE_TTL_SECONDS);
  } catch (e) {}
  return settings;
}

function checkinClearSettingsCache_() {
  try {
    checkinGetAppCache_().remove(CHECKIN_CACHE_KEY_SETTINGS);
  } catch (e) {}
}

function checkinClearAllCaches() {
  checkinClearTeacherCache_();
  checkinClearMeetingCache_();
  checkinClearAdminCache_();
  checkinClearSettingsCache_();
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      active.toast('簽到系統快取已全部清除，下次連線將重新載入試算表最新資料！', '🔄 簽到快取清除完成', 5);
    }
  } catch (e) {}
  return '簽到系統快取已全部清除！';
}

function checkinGetSystemSetting_(keyName) {
  if (!keyName) return '';
  const props = checkinProps_();
  const upperKey = keyName.trim().toUpperCase();
  const withPrefix = props.getProperty('CHECKIN_' + upperKey);
  if (withPrefix !== null && String(withPrefix).trim() !== '') {
    return String(withPrefix).trim();
  }
  const direct = props.getProperty(upperKey);
  if (direct !== null && String(direct).trim() !== '') {
    return String(direct).trim();
  }
  const searchKey = upperKey.replace(/[^A-Z0-9]/g, '');
  const settings = checkinGetCachedSystemSettings_();
  return settings[searchKey] || '';
}

// ==========================
// 3. HTTP API 主路由（供 Code.gs doGet / doPost 委派呼叫）
// ==========================
function checkinHandleGet_(e) {
  try {
    if (e && e.parameter && e.parameter.action === 'downloadReport' && e.parameter.token) {
      const token = e.parameter.token.toString().trim();
      const raw = checkinGetAppCache_().get(CHECKIN_CACHE_PREFIX_REPORT_DL + token);
      if (!raw) {
        return HtmlService.createHtmlOutput(
          "<div style='font-family:sans-serif;padding:24px;text-align:center;'>" +
          "<h3>⚠️ 報表下載連結已過期或無效</h3>" +
          "<p>連結有效期限為 15 分鐘，請回到 LINE 官方帳號重新輸入「簽到報表」。</p></div>"
        );
      }
      const meta = JSON.parse(raw);
      const csvContent = checkinBuildMeetingReportCsv_(meta.meetingName);
      if (!csvContent) {
        return ContentService.createTextOutput('找不到指定的會議資料').setMimeType(ContentService.MimeType.TEXT);
      }
      const safeFileName = meta.meetingName.replace(/[\\/:*?"<>|]/g, '_') + '_歷次簽到報表.csv';
      return ContentService.createTextOutput('\uFEFF' + csvContent)
        .setMimeType(ContentService.MimeType.CSV)
        .downloadAsFile(safeFileName);
    }
    return ContentService.createTextOutput('會議簽到模組 API 運作正常').setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return ContentService.createTextOutput('下載異常: ' + err.toString()).setMimeType(ContentService.MimeType.TEXT);
  }
}

function checkinHandlePost_(e, req) {
  try {
    const action = req && req.action ? String(req.action).trim() : '';
    let result;

    switch (action) {
      case 'getInitialData':
        result = checkinGetInitialData_(req.myLineUserId);
        break;
      case 'bindUser':
        result = checkinBindUser_(req.myLineUserId, req.name, req.verifyCode || req.idCode || req.email, req.displayName);
        break;
      case 'processQrCheckIn':
        result = checkinProcessQrCheckIn_(req.myLineUserId, req.scannedCode, req.lat, req.lng);
        break;
      case 'processGpsAutoCheckIn':
        result = checkinProcessGpsAutoCheckIn_(req.myLineUserId, req.lat, req.lng, req.accuracy);
        break;
      case 'getAdminDashboardData':
        result = checkinGetAdminDashboardData_(req.targetMeetingName, req.myLineUserId);
        break;
      case 'adminManualCheckIn':
        result = checkinAdminManualCheckIn_(req.name, req.myLineUserId, req.targetMeetingName);
        break;
      case 'sendReminders':
        result = checkinSendReminders_(req.targetIds, req.meetingName);
        break;
      case 'getMeetingSettingsData':
        result = checkinGetMeetingSettingsData_(req.myLineUserId);
        break;
      case 'saveMeetingSetting':
        result = checkinSaveMeetingSetting_(req.myLineUserId, req.meetingData);
        break;
      case 'toggleMeetingStatus':
        result = checkinToggleMeetingStatus_(req.myLineUserId, req.rowIndex, req.newStatus);
        break;
      default:
        result = { success: false, message: '無效的簽到操作指令' };
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: '簽到後端執行異常: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ==========================
// 4. 初始化身分驗證與共用 Teacher_List 綁定
// ==========================
function checkinGetInitialData_(myLineUserId) {
  let isBound = false;
  let userName = '';
  let userGroup = '';
  let userTitle = '';

  if (myLineUserId) {
    const teachers = checkinGetCachedTeachers_();
    const cleanMyId = myLineUserId.toString().trim();

    for (let i = 0; i < teachers.length; i++) {
      if (teachers[i].lineUserId && teachers[i].lineUserId === cleanMyId) {
        isBound = true;
        userName = teachers[i].name;
        userGroup = teachers[i].group;
        if (userGroup) {
          userTitle = userGroup.split(/[,，/、;\s]+/)[0];
        }
        break;
      }
    }
  }

  if (!isBound) {
    return {
      isBound: false,
      adminContact: checkinGetSystemSetting_('ADMIN_CONTACT_NAME'),
      adminPhone: checkinGetSystemSetting_('ADMIN_CONTACT_PHONE')
    };
  }

  const isSysAdmin = checkinIsSystemAdmin_(myLineUserId);
  const manageableMeetings = checkinGetManageableMeetingsForUser_(userName, myLineUserId);
  const isAdmin = isSysAdmin || manageableMeetings.length > 0;

  const activeMeetings = checkinGetActiveMeetingsForUser_(userName, userGroup);
  const signedMap = checkinGetTodaySignedMapForUser_(myLineUserId);

  const meetingsWithStatus = activeMeetings.map(m => {
    const signedInfo = signedMap.get(m.name);
    return {
      name: m.name,
      dateRule: m.dateRule || '',
      startTime: m.startTime || '',
      endTime: m.endTime || '',
      passcode: m.passcode,
      target: m.target,
      checkInMode: m.checkInMode || '純QR',
      hasGps: (m.lat !== null && m.lng !== null),
      radius: m.radius || 100,
      isSigned: Boolean(signedInfo),
      signedTime: signedInfo ? signedInfo.time : '',
      signedMethod: signedInfo ? signedInfo.method : '',
      signedDist: signedInfo ? signedInfo.dist : ''
    };
  });

  return {
    isBound: true,
    userName: userName,
    userTitle: userTitle,
    isAdmin: isAdmin,
    isSysAdmin: isSysAdmin,
    activeMeetings: meetingsWithStatus
  };
}

function checkinBindUser_(myLineUserId, name, verifyCode, displayName) {
  const cleanUid = String(myLineUserId || '').trim();
  const cleanName = String(name || '').trim();
  const rawVerify = String(verifyCode || '').trim();
  const cleanDisplayName = String(displayName || '').trim();

  if (!cleanUid) {
    return { success: false, message: '無法取得您的 LINE 身分識別碼，請重新開啟 LIFF 頁面。' };
  }
  if (!cleanName || !rawVerify) {
    return { success: false, message: '請填寫完整的教師姓名與薪資編號末 3 碼（或公務 Email）！' };
  }

  const isEmailInput = rawVerify.includes('@');
  const cleanEmail = isEmailInput ? rawVerify.toLowerCase() : '';
  const cleanIdCode = !isEmailInput ? rawVerify.padStart(3, '0') : '';

  const ss = checkinMasterDb_();
  const teacherSheet = ss.getSheetByName(CHECKIN_SHEET_TEACHERS);
  if (!teacherSheet) {
    return { success: false, message: '找不到主試算表的「Teacher_List」工作表！' };
  }

  const data = teacherSheet.getDataRange().getValues();
  let targetRowIndex = -1;

  for (let i = 1; i < data.length; i++) {
    const rowName = data[i][0] ? data[i][0].toString().trim() : '';
    const rowEmail = data[i][1] ? data[i][1].toString().trim().toLowerCase() : '';
    const rowLineId = data[i][5] ? data[i][5].toString().trim() : '';
    let rowIdCode = data[i][8] !== undefined && data[i][8] !== null ? data[i][8].toString().trim() : '';
    if (rowIdCode.length > 0 && rowIdCode.length < 3) {
      rowIdCode = rowIdCode.padStart(3, '0');
    }

    const matched = rowName === cleanName && (isEmailInput
      ? (rowEmail !== '' && rowEmail === cleanEmail)
      : (rowIdCode !== '' && rowIdCode === cleanIdCode));

    if (matched) {
      if (rowLineId !== '') {
        if (rowLineId === cleanUid) {
          return { success: false, message: '您已完成綁定，無需重複操作。' };
        }
        return { success: false, message: '⚠️ 此身分已被其他 LINE 帳號綁定，若有疑慮請聯絡管理員。' };
      }
      targetRowIndex = i + 1;
      break;
    }
  }

  if (targetRowIndex === -1) {
    return {
      success: false,
      message: isEmailInput
        ? '⚠️ 查無此人或 Email 不符！請確認姓名與 Teacher_List 中的公務 Email 一致，或改用薪資編號末 3 碼綁定。'
        : '⚠️ 查無此人或薪資識別碼不符！請確認姓名與 Teacher_List I 欄末 3 碼一致，或改用公務 Email 綁定。'
    };
  }

  const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy-MM-dd HH:mm:ss');
  teacherSheet.getRange(targetRowIndex, 6).setValue(cleanUid); // F 欄：LINE UID
  teacherSheet.getRange(targetRowIndex, 7).setValue(cleanDisplayName || cleanName); // G 欄：LINE 暱稱
  teacherSheet.getRange(targetRowIndex, 8).setValue(nowStr); // H 欄：綁定時間

  // J 欄：綁定狀態（若已有公式則保留公式不覆寫）
  const statusCell = teacherSheet.getRange(targetRowIndex, 10);
  if (!statusCell.getFormula()) {
    statusCell.setValue('已綁定');
  }

  checkinClearTeacherCache_();
  return { success: true, message: '🎉 身分綁定成功！（已同步至全校共用名冊 Teacher_List）' };
}

// ==========================
// 5. QR Code 比對與 GPS 自動簽到（含地理圍欄）
// ==========================
function checkinCalculateDistanceMeters_(lat1, lng1, lat2, lng2) {
  const R = 6371000;
  const toRad = deg => deg * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLng = toRad(lng2 - lng1);
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
            Math.sin(dLng / 2) * Math.sin(dLng / 2);
  const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
}

function checkinGetTodaySignedMapForUser_(myLineUserId) {
  const signedMap = new Map();
  if (!myLineUserId) return signedMap;
  const cleanId = myLineUserId.toString().trim();
  const todayStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd');
  const recordSheet = checkinGetDb_().getSheetByName(CHECKIN_SHEET_LOGS);
  if (!recordSheet) return signedMap;

  const lastRow = recordSheet.getLastRow();
  if (lastRow > 1) {
    const records = recordSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    for (let i = records.length - 1; i >= 0; i--) {
      if (!records[i][0]) continue;
      const rDate = new Date(records[i][0]);
      const rTime = Utilities.formatDate(rDate, CHECKIN_TZ, 'yyyy/MM/dd');
      if (rTime !== todayStr && (records.length - i) > 150) break;

      const rMeeting = records[i][1] ? records[i][1].toString().trim() : '';
      const rLineId = records[i][3] ? records[i][3].toString().trim() : '';
      const rStatus = records[i][4] ? records[i][4].toString().trim() : '';

      if (rTime === todayStr && rLineId === cleanId && (rStatus === '成功' || rStatus === '管理員代簽')) {
        if (!signedMap.has(rMeeting)) {
          signedMap.set(rMeeting, {
            time: Utilities.formatDate(rDate, CHECKIN_TZ, 'yyyy/MM/dd HH:mm:ss'),
            dist: records[i][6] ? records[i][6].toString().trim() : '-',
            method: records[i][8] ? records[i][8].toString().trim() : (rStatus === '管理員代簽' ? '管理員代簽' : '簽到')
          });
        }
      }
    }
  }
  return signedMap;
}

function checkinEnsureLogSheet_() {
  const ss = checkinGetDb_();
  let sheet = ss.getSheetByName(CHECKIN_SHEET_LOGS);
  if (!sheet) {
    sheet = ss.insertSheet(CHECKIN_SHEET_LOGS);
    sheet.appendRow(['簽到時間', '會議名稱', '教師姓名', 'LINE User ID', '簽到狀態', '驗證訊息', '距離紀錄', 'GPS座標', '簽到方式']);
  }
  return sheet;
}

function checkinProcessQrCheckIn_(myLineUserId, scannedCode, lat, lng) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(myLineUserId);
  if (!teacherInfo || !teacherInfo.name) {
    return { success: false, message: '請先完成身分綁定！' };
  }

  const teacherName = teacherInfo.name;
  const teacherGroup = teacherInfo.group;

  const activeMeetings = checkinGetActiveMeetingsForUser_(teacherName, teacherGroup);
  if (!activeMeetings || activeMeetings.length === 0) {
    return { success: false, message: '您目前無需要參加的開會場次，或已超過簽到時間。' };
  }

  const cleanCode = String(scannedCode || '').trim();
  const targetMeeting = activeMeetings.find(m => m.passcode && m.passcode.trim() === cleanCode);
  if (!targetMeeting) {
    return { success: false, message: '⚠️ 簽到失敗：條碼不符！您掃描的不是您當前需參加會議的官方 QR Code。' };
  }

  const signedMap = checkinGetTodaySignedMapForUser_(myLineUserId);
  if (signedMap.has(targetMeeting.name)) {
    const existing = signedMap.get(targetMeeting.name);
    return {
      success: false,
      message: `您已於 ${existing.time} 完成【${targetMeeting.name}】簽到（${existing.method}），請勿重複簽到！`
    };
  }

  if (targetMeeting.checkInMode === 'GPS自動') {
    return {
      success: false,
      message: `⚠️ 【${targetMeeting.name}】為純「GPS自動」簽到場次，請點擊【立即使用 GPS 自動簽到】或於 LINE 傳送位置簽到！`
    };
  }

  let distNote = '-';
  let coordNote = '-';
  let methodNote = targetMeeting.checkInMode === 'GPS+QR備援' ? '掃描簽到(QR備援)' : '掃描簽到';
  let verifyMsg = targetMeeting.checkInMode === 'GPS+QR備援' ? 'QR碼備援驗證通過' : 'QR碼驗證通過';

  if (targetMeeting.checkInMode === 'QR+GPS雙重') {
    if (targetMeeting.lat === null || targetMeeting.lng === null) {
      return { success: false, message: `⚠️ 【${targetMeeting.name}】已設為雙重驗證，但管理員尚未設定會場 GPS 座標，請聯絡管理員！` };
    }
    const numLat = Number(lat);
    const numLng = Number(lng);
    if (lat === undefined || lat === null || lng === undefined || lng === null || isNaN(numLat) || isNaN(numLng)) {
      return { success: false, needGps: true, message: `⚠️ 【${targetMeeting.name}】需要「QR + GPS 雙重驗證」，請允許手機位置權限後再試！` };
    }
    const dist = Math.round(checkinCalculateDistanceMeters_(numLat, numLng, targetMeeting.lat, targetMeeting.lng));
    if (dist > targetMeeting.radius) {
      return {
        success: false,
        message: `⚠️ 雙重驗證失敗：您目前距離會場約 ${dist} 公尺（超出允許半徑 ${targetMeeting.radius} 公尺），請於會場範圍內簽到！`
      };
    }
    distNote = `距離 ${dist}m`;
    coordNote = `${numLat.toFixed(6)},${numLng.toFixed(6)}`;
    methodNote = '掃描簽到(含GPS)';
    verifyMsg = 'QR+GPS雙重驗證通過';
  } else if (lat !== undefined && lat !== null && lng !== undefined && lng !== null && !isNaN(Number(lat)) && !isNaN(Number(lng))) {
    const numLat = Number(lat);
    const numLng = Number(lng);
    coordNote = `${numLat.toFixed(6)},${numLng.toFixed(6)}`;
    if (targetMeeting.lat !== null && targetMeeting.lng !== null) {
      const dist = Math.round(checkinCalculateDistanceMeters_(numLat, numLng, targetMeeting.lat, targetMeeting.lng));
      distNote = `距離 ${dist}m`;
    }
  }

  const recordSheet = checkinEnsureLogSheet_();
  const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd HH:mm:ss');
  recordSheet.appendRow([
    nowStr, targetMeeting.name, teacherName, myLineUserId,
    '成功', verifyMsg, distNote, coordNote, methodNote
  ]);

  const meetingTimeInfo = (targetMeeting.dateRule || targetMeeting.startTime)
    ? `\n📅 會議時段：${targetMeeting.dateRule} ${targetMeeting.startTime}-${targetMeeting.endTime}（對象：${targetMeeting.target || '全體'}）`
    : '';
  const distSuffix = (distNote && distNote !== '-') ? `（${distNote}）` : '';
  return {
    success: true,
    message: `🎉 【${targetMeeting.name}】簽到成功！${meetingTimeInfo}\n🕒 簽到時間：${nowStr}\n📌 簽到方式：${methodNote}${distSuffix}`
  };
}

function checkinProcessGpsAutoCheckIn_(myLineUserId, lat, lng, accuracy) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(myLineUserId);
  if (!teacherInfo || !teacherInfo.name) {
    return { success: false, message: '請先完成身分綁定！' };
  }

  const numLat = Number(lat);
  const numLng = Number(lng);
  if (lat === undefined || lat === null || lng === undefined || lng === null || isNaN(numLat) || isNaN(numLng)) {
    return { success: false, message: '無法取得有效的 GPS 座標。' };
  }

  const activeMeetings = checkinGetActiveMeetingsForUser_(teacherInfo.name, teacherInfo.group);
  const signedMap = checkinGetTodaySignedMapForUser_(myLineUserId);
  const gpsCandidates = activeMeetings.filter(m =>
    !signedMap.has(m.name) && (m.checkInMode === 'GPS自動' || m.checkInMode === 'GPS+QR備援') && m.lat !== null && m.lng !== null
  );

  if (gpsCandidates.length === 0) {
    return { success: false, checkedIn: [], outOfRange: [], message: '目前無待自動簽到的 GPS 會議。' };
  }

  const recordSheet = checkinEnsureLogSheet_();
  const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd HH:mm:ss');
  const checkedIn = [];
  const outOfRange = [];

  gpsCandidates.forEach(m => {
    const dist = Math.round(checkinCalculateDistanceMeters_(numLat, numLng, m.lat, m.lng));
    if (dist <= m.radius) {
      recordSheet.appendRow([
        nowStr, m.name, teacherInfo.name, myLineUserId,
        '成功', 'GPS定位驗證通過', `距離 ${dist}m`, `${numLat.toFixed(6)},${numLng.toFixed(6)}`, 'GPS自動簽到'
      ]);
      checkedIn.push({
        name: m.name,
        dateRule: m.dateRule || '',
        startTime: m.startTime || '',
        endTime: m.endTime || '',
        target: m.target || '全體',
        distance: dist,
        mode: m.checkInMode
      });
    } else {
      outOfRange.push({ name: m.name, distance: dist, radius: m.radius, mode: m.checkInMode });
    }
  });

  if (checkedIn.length > 0) {
    const details = checkedIn.map(c =>
      `• 【${c.name}】（${c.dateRule} ${c.startTime}-${c.endTime}｜距離 ${c.distance}m）`
    ).join('\n');
    return {
      success: true,
      checkedIn: checkedIn,
      outOfRange: outOfRange,
      message: `🎉 GPS 自動簽到成功！\n${details}\n🕒 簽到時間：${nowStr}`
    };
  }

  const nearest = outOfRange[0];
  const accMsg = (accuracy && !isNaN(Number(accuracy))) ? `（手機定位誤差 ±${Math.round(Number(accuracy))}m）` : '';
  const hint = nearest.mode === 'GPS+QR備援' ? '請靠近會場或改用下方 QR Code / 驗證碼備援簽到。' : '請靠近會場後點擊重試（本場僅限 GPS 簽到）。';
  return {
    success: false,
    checkedIn: [],
    outOfRange: outOfRange,
    message: `您目前距離【${nearest.name}】約 ${nearest.distance} 公尺（允許範圍 ${nearest.radius} 公尺內）${accMsg}，${hint}`
  };
}

// ==========================
// 6. 簽到管理員看板（僅授權予簽到管理員名單／各場次會議管理員）
// ==========================
function checkinGetAdminDashboardData_(targetMeetingName, myLineUserId) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(myLineUserId);
  const userName = teacherInfo ? teacherInfo.name : '';

  const manageableMeetings = checkinGetManageableMeetingsForUser_(userName, myLineUserId);
  if (manageableMeetings.length === 0) {
    return { success: false, message: '⚠️ 您無權限開啟簽到管理員看板或當前無可管理的會議。' };
  }

  let meetingInfo = null;
  if (targetMeetingName) {
    meetingInfo = manageableMeetings.find(m => m.name === targetMeetingName);
  }
  if (!meetingInfo) {
    meetingInfo = manageableMeetings[0];
  }

  const recordSheet = checkinGetDb_().getSheetByName(CHECKIN_SHEET_LOGS);
  const todayStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd');
  const checkedSet = new Set();
  if (recordSheet) {
    const records = recordSheet.getDataRange().getValues();
    for (let i = 1; i < records.length; i++) {
      if (!records[i][0]) continue;
      const rTime = Utilities.formatDate(new Date(records[i][0]), CHECKIN_TZ, 'yyyy/MM/dd');
      if (rTime === todayStr && records[i][1] === meetingInfo.name && (records[i][4] === '成功' || records[i][4] === '管理員代簽')) {
        checkedSet.add(records[i][2].toString().trim());
      }
    }
  }

  const uncheckedList = [];
  let totalCount = 0;
  const teachers = checkinGetCachedTeachers_();
  for (let i = 0; i < teachers.length; i++) {
    const tName = teachers[i].name;
    if (!tName) continue;
    const tGroup = teachers[i].group;

    if (checkinIsTeacherMatchMeetingTarget_(tName, tGroup, meetingInfo.target)) {
      totalCount++;
      if (!checkedSet.has(tName)) {
        uncheckedList.push({
          name: tName,
          lineUserId: teachers[i].lineUserId,
          isBound: teachers[i].status === '已綁定'
        });
      }
    }
  }

  return {
    success: true,
    data: {
      meetingName: meetingInfo.name,
      totalCount: totalCount,
      checkedCount: checkedSet.size,
      uncheckedList: uncheckedList,
      allMeetings: manageableMeetings.map(m => m.name)
    }
  };
}

function checkinAdminManualCheckIn_(name, myLineUserId, targetMeetingName) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(myLineUserId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const manageableMeetings = checkinGetManageableMeetingsForUser_(userName, myLineUserId);
  if (manageableMeetings.length === 0) {
    return { success: false, message: '⚠️ 您無權限執行管理員代簽！' };
  }

  const meetingInfo = (targetMeetingName && manageableMeetings.find(m => m.name === targetMeetingName))
    || checkinGetMeetingByName_(targetMeetingName)
    || checkinGetLatestEnabledMeeting_();
  if (!meetingInfo) {
    return { success: false, message: '找不到目標會議！' };
  }

  const recordSheet = checkinEnsureLogSheet_();
  const adminName = userName || '管理員';
  const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd HH:mm:ss');
  recordSheet.appendRow([nowStr, meetingInfo.name, name, '-', '管理員代簽', '-', '-', '-', `代簽 (${adminName})`]);
  return { success: true, message: `已成功為 ${name} 老師手動代簽【${meetingInfo.name}】！` };
}

function checkinSendReminders_(targetIds, meetingName) {
  const token = checkinGetLineToken_();
  if (!token) return { success: false, message: '未設定 LINE_CHANNEL_ACCESS_TOKEN！' };
  const validIds = (Array.isArray(targetIds) ? targetIds : []).filter(id => id && String(id).trim() !== '');
  if (validIds.length === 0) return { success: false, message: '未簽到同仁皆尚未綁定 LINE 帳號。' };

  const liffUrl = checkinBuildLiffUrl_();
  const linkHint = liffUrl ? `\n開啟簽到頁面：${liffUrl}` : '';

  let successCount = 0;
  validIds.forEach(id => {
    const payload = {
      to: String(id).trim(),
      messages: [{
        type: 'text',
        text: `🔔 【會議簽到提醒】\n您好：「${meetingName}」目前開放簽到中，請點開簽到頁面或傳送位置完成簽到。${linkHint}`
      }]
    };
    try {
      const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
        method: 'post',
        headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + token },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      if (res.getResponseCode() === 200) successCount++;
    } catch (e) {}
  });
  return { success: true, message: `已成功發送提醒給 ${successCount} 位同仁！` };
}

// ==========================
// 7. 權限檢查與會議比對輔助
// ==========================
function checkinIsSystemAdmin_(myLineUserId) {
  if (!myLineUserId) return false;
  const adminIds = checkinGetCachedSystemAdmins_();
  return adminIds.includes(myLineUserId.toString().trim());
}

function checkinGetManageableMeetingsForUser_(userName, myLineUserId, includeDisabled) {
  const allMeetings = checkinGetCachedMeetings_();
  const sysAdmin = checkinIsSystemAdmin_(myLineUserId);
  const manageableList = [];

  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (!m.name) continue;
    if (!includeDisabled && m.status !== '啟用') continue;

    if (sysAdmin || checkinIsNameInMeetingAdmins_(userName, m.meetingAdmins)) {
      manageableList.push({
        name: m.name,
        passcode: m.passcode,
        target: m.target,
        status: m.status
      });
    }
  }
  return manageableList;
}

function checkinIsNameInMeetingAdmins_(userName, meetingAdminsStr) {
  if (!userName || !meetingAdminsStr) return false;
  const adminNames = meetingAdminsStr.split(/[,，、\s]+/).map(s => s.trim()).filter(Boolean);
  return adminNames.includes(userName.trim());
}

function checkinGetTeacherInfoByLineId_(myLineUserId) {
  if (!myLineUserId) return null;
  const teachers = checkinGetCachedTeachers_();
  const cleanMyId = myLineUserId.toString().trim();
  for (let i = 0; i < teachers.length; i++) {
    if (teachers[i].lineUserId && teachers[i].lineUserId === cleanMyId) {
      return {
        name: teachers[i].name,
        group: teachers[i].group
      };
    }
  }
  return null;
}

function checkinGetActiveMeetingsForUser_(teacherName, teacherGroup) {
  const allMeetings = checkinGetCachedMeetings_();
  const now = new Date();
  const currentMinutes = now.getHours() * 60 + now.getMinutes();

  const activeMeetings = [];
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status !== '啟用') continue;
    if (checkinIsMeetingOnDate_(m.dateRule, now)) {
      const startMin = checkinParseTimeToMinutes_(m.startTime);
      const endMin = checkinParseTimeToMinutes_(m.endTime);
      if (startMin !== -1 && endMin !== -1 && currentMinutes >= startMin && currentMinutes <= endMin) {
        if (checkinIsTeacherMatchMeetingTarget_(teacherName, teacherGroup, m.target)) {
          activeMeetings.push({
            name: m.name,
            dateRule: m.dateRule || '',
            startTime: m.startTime || '',
            endTime: m.endTime || '',
            passcode: m.passcode,
            target: m.target,
            checkInMode: m.checkInMode || '純QR',
            lat: m.lat,
            lng: m.lng,
            radius: m.radius || 100
          });
        }
      }
    }
  }
  return activeMeetings;
}

function checkinGetMeetingByName_(name, includeDisabled) {
  if (!name) return null;
  const allMeetings = checkinGetCachedMeetings_();
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.name === name.trim() && (includeDisabled || m.status === '啟用')) {
      return {
        name: m.name,
        passcode: m.passcode,
        target: m.target,
        status: m.status
      };
    }
  }
  return null;
}

function checkinGetLatestEnabledMeeting_() {
  const allMeetings = checkinGetCachedMeetings_();
  for (let i = allMeetings.length - 1; i >= 0; i--) {
    const m = allMeetings[i];
    if (m.status === '啟用') {
      return {
        name: m.name,
        passcode: m.passcode,
        target: m.target
      };
    }
  }
  return null;
}

function checkinGetAllEnabledMeetingNames_() {
  const allMeetings = checkinGetCachedMeetings_();
  const list = [];
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status === '啟用' && m.name) list.push(m.name);
  }
  return list;
}

function checkinIsTeacherMatchMeetingTarget_(teacherName, teacherGroupsStr, meetingTargetStr) {
  if (!meetingTargetStr || meetingTargetStr === '全體' || meetingTargetStr === '全體教師') return true;
  const targets = String(meetingTargetStr).split(/[,，、/;；\s]+/).map(s => s.trim()).filter(Boolean);
  const teacherGroups = String(teacherGroupsStr || '').split(/[,，、/;；\s]+/).map(s => s.trim()).filter(Boolean);
  if (targets.includes(teacherName)) return true;
  for (let i = 0; i < teacherGroups.length; i++) {
    if (teacherGroups[i] && targets.includes(teacherGroups[i])) return true;
  }
  return false;
}

function checkinIsMeetingOnDate_(dayRuleVal, targetDate) {
  if (!dayRuleVal) return false;
  const dayMap = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
  const currentDayStr = dayMap[targetDate.getDay()];
  const dateStr1 = Utilities.formatDate(targetDate, CHECKIN_TZ, 'yyyy/MM/dd');
  const ruleStr = dayRuleVal instanceof Date
    ? Utilities.formatDate(dayRuleVal, CHECKIN_TZ, 'yyyy/MM/dd')
    : dayRuleVal.toString().trim();
  return ruleStr.includes(currentDayStr) || ruleStr.includes(dateStr1);
}

function checkinParseTimeToMinutes_(timeVal) {
  if (timeVal instanceof Date) return timeVal.getHours() * 60 + timeVal.getMinutes();
  if (typeof timeVal === 'string' && timeVal.includes(':')) {
    const parts = timeVal.split(':');
    return parseInt(parts[0], 10) * 60 + parseInt(parts[1], 10);
  }
  return -1;
}

function checkinGetTodayEnabledMeetings_() {
  const allMeetings = checkinGetCachedMeetings_();
  const now = new Date();
  const meetings = [];

  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status !== '啟用') continue;

    if (checkinIsMeetingOnDate_(m.dateRule, now)) {
      meetings.push({
        name: m.name,
        passcode: m.passcode,
        target: m.target || '全體',
        meetingAdmin: m.meetingAdmins
      });
    }
  }
  return meetings;
}

// ==========================
// 8. LINE Bot 對話查詢與 GPS 位置訊息處理（供 Code.gs 轉交）
// ==========================
function checkinHandleLocationMessage_(event, userId, message) {
  checkinProcessLineLocationCheckIn_(
    userId,
    event.replyToken,
    message.latitude,
    message.longitude,
    message.address || ''
  );
}

/**
 * 處理簽到相關聊天查詢指令；回傳 true 表示已由簽到模組處理完成，false 則交回 Code.gs 處理。
 */
function checkinHandleChatQuery_(event, userId, text) {
  const rawText = String(text || '').trim();
  if (!rawText) return false;
  const lowerText = rawText.toLowerCase();
  const replyToken = event.replyToken;

  // 1. 全體開放：簽到入口與查詢
  if (rawText === '會議簽到' || rawText === '簽到' || lowerText === '!checkin') {
    const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
    const sysAdmin = checkinIsSystemAdmin_(userId);
    const manageable = teacherInfo ? checkinGetManageableMeetingsForUser_(teacherInfo.name, userId, true) : [];
    if (sysAdmin || manageable.length > 0) {
      checkinSendAdminMenu_(userId, replyToken, teacherInfo ? teacherInfo.name : '');
    } else {
      const liffUrl = checkinBuildLiffUrl_();
      const linkLine = liffUrl ? `\n簽到頁面連結：\n${liffUrl}` : '\n（尚未設定 CHECKIN_LIFF_ID，請聯繫管理員設定）';
      const msgText = teacherInfo && teacherInfo.name
        ? `👋 您好，${teacherInfo.name} 老師！\n您可以點擊下方「📍 傳送位置簽到」直接 GPS 定位簽到，或點「📱 開啟簽到頁面」掃描 QR Code！${linkLine}`
        : `👋 您好！您尚未完成教師身分綁定。\n請先開啟簽到頁面或於聊天室輸入「身分綁定」完成綁定：${linkLine}`;
      checkinReplyLineMessage_(replyToken, [{ type: 'text', text: msgText }], checkinGetGeneralUserQuickReplyItems_(Boolean(teacherInfo && teacherInfo.name)));
    }
    return true;
  }

  // 2. 簽到管理員專屬查詢指令
  const isCheckinAdminCmd =
    rawText === '簽到選單' ||
    rawText === '索取條碼' ||
    rawText === '簽到條碼' ||
    lowerText === '簽到qr' ||
    rawText === '簽到概況' ||
    rawText === '簽到狀況' ||
    rawText === '簽到統計' ||
    rawText === '未簽到名單' ||
    rawText === '未簽到' ||
    rawText === '未到名單' ||
    rawText === '簽到報表' ||
    /^報表[：:]/.test(rawText) ||
    rawText === '簽到快取';

  if (!isCheckinAdminCmd) {
    return false;
  }

  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const sysAdmin = checkinIsSystemAdmin_(userId);
  const manageableMeetings = checkinGetManageableMeetingsForUser_(userName, userId, true);
  const isCheckinAdmin = sysAdmin || manageableMeetings.length > 0;

  if (!isCheckinAdmin) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: '⚠️ 此查詢指令僅限「簽到管理員」（簽到管理員名單或各場次會議管理員）使用。\n一般同仁請點擊「📍 傳送位置簽到」或輸入「會議簽到」開啟簽到頁面。'
    }], checkinGetGeneralUserQuickReplyItems_(Boolean(teacherInfo && teacherInfo.name)));
    return true;
  }

  if (rawText === '簽到選單') {
    checkinSendAdminMenu_(userId, replyToken, userName);
  } else if (rawText === '索取條碼' || rawText === '簽到條碼' || lowerText === '簽到qr') {
    checkinProcessAdminQrCodeRequest_(userId, replyToken);
  } else if (/^報表[：:]/.test(rawText)) {
    const targetName = rawText.replace(/^報表[：:]/, '').trim();
    checkinProcessAdminReportRequest_(userId, replyToken, targetName);
  } else if (rawText === '簽到報表') {
    checkinSendAdminReportSelectionMenu_(userId, replyToken, userName);
  } else if (rawText === '簽到概況' || rawText === '簽到狀況' || rawText === '簽到統計') {
    checkinProcessAdminStatusRequest_(userId, replyToken);
  } else if (rawText === '未簽到名單' || rawText === '未簽到' || rawText === '未到名單') {
    checkinProcessAdminUncheckedListRequest_(userId, replyToken);
  } else if (rawText === '簽到快取') {
    checkinProcessAdminClearCacheRequest_(userId, replyToken);
  }

  return true;
}

function checkinGetGeneralUserQuickReplyItems_(isBound) {
  const liffUrl = checkinBuildLiffUrl_();
  const items = [];

  if (isBound) {
    items.push({
      type: 'action',
      action: { type: 'location', label: '📍 傳送位置簽到' }
    });
  }

  if (liffUrl) {
    items.push({
      type: 'action',
      action: {
        type: 'uri',
        label: isBound ? '📱 開啟簽到頁面' : '🔗 首次身分綁定',
        uri: liffUrl
      }
    });
  }

  return items;
}

function checkinGetAdminQuickReplyItems_() {
  const liffUrl = checkinBuildLiffUrl_();
  const items = [
    { type: 'action', action: { type: 'location', label: '📍 傳送位置簽到' } },
    { type: 'action', action: { type: 'message', label: '📷 索取條碼', text: '索取條碼' } },
    { type: 'action', action: { type: 'message', label: '📊 簽到概況', text: '簽到概況' } },
    { type: 'action', action: { type: 'message', label: '👥 未簽到名單', text: '未簽到名單' } },
    { type: 'action', action: { type: 'message', label: '📈 簽到報表', text: '簽到報表' } },
    { type: 'action', action: { type: 'message', label: '🔄 簽到快取', text: '簽到快取' } }
  ];

  if (liffUrl) {
    items.push({
      type: 'action',
      action: { type: 'uri', label: '📱 開啟簽到看板', uri: liffUrl }
    });
  }

  items.push({ type: 'action', action: { type: 'message', label: '❓ 簽到選單', text: '簽到選單' } });
  return items;
}

function checkinSendAdminMenu_(userId, replyToken, userName) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const name = userName || (teacherInfo ? teacherInfo.name : '管理員');
  const sysAdmin = checkinIsSystemAdmin_(userId);
  const roleName = sysAdmin ? '簽到最高管理員' : '會議管理員';

  const menuText =
`👮‍♂️ 【會議簽到・管理員查詢選單】
您好，${name}（${roleName}）！

本選單僅管理「會議簽到」，與公告及收件系統相互獨立：

📍 【傳送位置簽到】：直接傳送地圖定位完成 GPS 簽到
📷 【索取條碼】：產生今日會議現場簽到 QR Code
📊 【簽到概況】：查看今日會議應到/實到統計
👥 【未簽到名單】：列出尚未完成簽到的同仁
📈 【簽到報表】：選擇會議產生歷次出席報表與 CSV 下載
🔄 【簽到快取】：手動清除簽到模組快取
📱 【開啟簽到看板】：進入簽到 LIFF 與管理後台

👇 請點擊鍵盤上方快捷按鈕即可直接執行！`;

  checkinReplyLineMessage_(replyToken, [{ type: 'text', text: menuText }], checkinGetAdminQuickReplyItems_());
}

function checkinProcessLineLocationCheckIn_(userId, replyToken, lat, lng, address) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const sysAdmin = checkinIsSystemAdmin_(userId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const manageableMeetings = teacherInfo ? checkinGetManageableMeetingsForUser_(userName, userId) : [];
  const isAdmin = sysAdmin || manageableMeetings.length > 0;

  if (!teacherInfo || !teacherInfo.name) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: '⚠️ 您尚未完成教師身分綁定，無法進行位置簽到！請先點下方按鈕完成綁定（或輸入「身分綁定」）。'
    }], checkinGetGeneralUserQuickReplyItems_(false));
    return;
  }

  const quickReply = isAdmin ? checkinGetAdminQuickReplyItems_() : checkinGetGeneralUserQuickReplyItems_(true);
  const activeMeetings = checkinGetActiveMeetingsForUser_(teacherInfo.name, teacherInfo.group);

  if (!activeMeetings || activeMeetings.length === 0) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: `ℹ️ ${teacherInfo.name} 老師您好：您目前時段無需要簽到的開放中會議。`
    }], quickReply);
    return;
  }

  const signedMap = checkinGetTodaySignedMapForUser_(userId);
  const unsigned = activeMeetings.filter(m => !signedMap.has(m.name));
  if (unsigned.length === 0) {
    const summaryLines = activeMeetings.map(m => {
      const info = signedMap.get(m.name);
      return `• 【${m.name}】(${m.dateRule} ${m.startTime}-${m.endTime})\n   🕒 ${info ? info.time : '今日已簽到'}（${info ? info.method : '已完成'}）`;
    }).join('\n');
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: `✅ ${teacherInfo.name} 老師您好：您今日需參加的會議皆已完成簽到！\n\n${summaryLines}`
    }], quickReply);
    return;
  }

  const gpsAutoMeetings = unsigned.filter(m => (m.checkInMode === 'GPS自動' || m.checkInMode === 'GPS+QR備援') && m.lat !== null && m.lng !== null);
  const dualMeetings = unsigned.filter(m => m.checkInMode === 'QR+GPS雙重');
  const qrOnlyMeetings = unsigned.filter(m => m.checkInMode === '純QR' || ((m.checkInMode === 'GPS自動' || m.checkInMode === 'GPS+QR備援') && (m.lat === null || m.lng === null)));

  const recordSheet = checkinEnsureLogSheet_();
  const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd HH:mm:ss');
  const numLat = Number(lat);
  const numLng = Number(lng);

  const successList = [];
  const outOfRangeList = [];

  gpsAutoMeetings.forEach(m => {
    const dist = Math.round(checkinCalculateDistanceMeters_(numLat, numLng, m.lat, m.lng));
    if (dist <= m.radius) {
      recordSheet.appendRow([
        nowStr, m.name, teacherInfo.name, userId,
        '成功', 'LINE位置驗證通過', `距離 ${dist}m`, `${numLat.toFixed(6)},${numLng.toFixed(6)}`, 'LINE位置簽到'
      ]);
      successList.push(`✅ 【${m.name}】\n   📅 ${m.dateRule} ${m.startTime}-${m.endTime}｜距離會場 ${dist}m`);
    } else {
      outOfRangeList.push(`❌ 【${m.name}】：距離約 ${dist}m（需在 ${m.radius}m 內）`);
    }
  });

  const replyLines = [];
  if (successList.length > 0) {
    replyLines.push(`🎉 ${teacherInfo.name} 老師，位置簽到成功！\n🕒 簽到時間：${nowStr}\n${successList.join('\n')}`);
  }
  if (outOfRangeList.length > 0) {
    replyLines.push(`⚠️ 以下場次距離超出範圍：\n${outOfRangeList.join('\n')}`);
  }
  if (dualMeetings.length > 0) {
    const names = dualMeetings.map(m => `【${m.name}】`).join('、');
    replyLines.push(`🔒 ${names} 為「QR + GPS 雙重驗證」場次，請點擊下方【📱 開啟簽到頁面】掃描現場 QR Code 完成簽到。`);
  }
  if (qrOnlyMeetings.length > 0 && successList.length === 0 && outOfRangeList.length === 0) {
    const names = qrOnlyMeetings.map(m => `【${m.name}】`).join('、');
    replyLines.push(`📷 ${names} 未開啟純 GPS 簽到，請點擊下方【📱 開啟簽到頁面】掃描現場 QR Code 或輸入驗證碼。`);
  }

  checkinReplyLineMessage_(replyToken, [{
    type: 'text',
    text: replyLines.join('\n\n')
  }], quickReply);
}

function checkinProcessAdminQrCodeRequest_(userId, replyToken) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const sysAdmin = checkinIsSystemAdmin_(userId);

  const todayMeetings = checkinGetTodayEnabledMeetings_();
  const allowedMeetings = todayMeetings.filter(m => sysAdmin || checkinIsNameInMeetingAdmins_(userName, m.meetingAdmin));

  if (allowedMeetings.length === 0) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: 'ℹ️ 您目前無簽到管理權限，或今日無可管理的啟用中會議。'
    }], checkinGetAdminQuickReplyItems_());
    return;
  }

  const messages = [];
  allowedMeetings.forEach(meeting => {
    if (!meeting.passcode) {
      messages.push({ type: 'text', text: `📌 【${meeting.name}】未設定現場驗證碼。` });
    } else {
      const qrImageUrl = `https://api.qrserver.com/v1/create-qr-code/?size=500x500&data=${encodeURIComponent(meeting.passcode)}`;
      messages.push({ type: 'text', text: `📷 【${meeting.name}】現場簽到 QR Code\n驗證碼：${meeting.passcode}` });
      messages.push({ type: 'image', originalContentUrl: qrImageUrl, previewImageUrl: qrImageUrl });
    }
  });

  checkinReplyLineMessage_(replyToken, messages.slice(0, 5), checkinGetAdminQuickReplyItems_());
}

function checkinProcessAdminStatusRequest_(userId, replyToken) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const sysAdmin = checkinIsSystemAdmin_(userId);

  const todayMeetings = checkinGetTodayEnabledMeetings_();
  const allowedMeetings = todayMeetings.filter(m => sysAdmin || checkinIsNameInMeetingAdmins_(userName, m.meetingAdmin));

  if (allowedMeetings.length === 0) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: 'ℹ️ 今日查無您可管理的啟用中會議。'
    }], checkinGetAdminQuickReplyItems_());
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd');
  const recordSheet = checkinGetDb_().getSheetByName(CHECKIN_SHEET_LOGS);

  const checkedMap = new Map();
  if (recordSheet) {
    const lastRow = recordSheet.getLastRow();
    if (lastRow > 1) {
      const records = recordSheet.getRange(2, 1, lastRow - 1, 5).getValues();
      for (let i = records.length - 1; i >= 0; i--) {
        if (!records[i][0]) continue;
        const rTime = Utilities.formatDate(new Date(records[i][0]), CHECKIN_TZ, 'yyyy/MM/dd');
        if (rTime !== todayStr && (records.length - i) > 150) break;

        const rMeeting = records[i][1] ? records[i][1].toString().trim() : '';
        const rName = records[i][2] ? records[i][2].toString().trim() : '';
        const rStatus = records[i][4] ? records[i][4].toString().trim() : '';

        if (rTime === todayStr && (rStatus === '成功' || rStatus === '管理員代簽')) {
          if (!checkedMap.has(rMeeting)) checkedMap.set(rMeeting, new Set());
          checkedMap.get(rMeeting).add(rName);
        }
      }
    }
  }

  const teachers = checkinGetCachedTeachers_();
  let text = `📊 【今日會議簽到概況】\n📅 日期：${todayStr}\n`;

  allowedMeetings.forEach((m, idx) => {
    let totalCount = 0;
    for (let i = 0; i < teachers.length; i++) {
      if (teachers[i].name && checkinIsTeacherMatchMeetingTarget_(teachers[i].name, teachers[i].group, m.target || '全體')) {
        totalCount++;
      }
    }

    const checkedSet = checkedMap.get(m.name) || new Set();
    const checkedCount = checkedSet.size;
    const uncheckedCount = Math.max(0, totalCount - checkedCount);
    const rate = totalCount > 0 ? ((checkedCount / totalCount) * 100).toFixed(1) + '%' : '0%';

    text += `\n${idx + 1}. 📍 【${m.name}】`;
    text += `\n   👥 應到：${totalCount} 人 | ✅ 實到：${checkedCount} 人`;
    text += `\n   ⏳ 未到：${uncheckedCount} 人 | 📈 出席率：${rate}`;
  });

  text += '\n\n👉 點擊下方【👥 未簽到名單】可查看缺席名冊。';
  checkinReplyLineMessage_(replyToken, [{ type: 'text', text: text }], checkinGetAdminQuickReplyItems_());
}

function checkinProcessAdminUncheckedListRequest_(userId, replyToken) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const sysAdmin = checkinIsSystemAdmin_(userId);

  const todayMeetings = checkinGetTodayEnabledMeetings_();
  const allowedMeetings = todayMeetings.filter(m => sysAdmin || checkinIsNameInMeetingAdmins_(userName, m.meetingAdmin));

  if (allowedMeetings.length === 0) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: 'ℹ️ 今日查無您可管理的啟用中會議。'
    }], checkinGetAdminQuickReplyItems_());
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd');
  const recordSheet = checkinGetDb_().getSheetByName(CHECKIN_SHEET_LOGS);

  const checkedMap = new Map();
  if (recordSheet) {
    const lastRow = recordSheet.getLastRow();
    if (lastRow > 1) {
      const records = recordSheet.getRange(2, 1, lastRow - 1, 5).getValues();
      for (let i = records.length - 1; i >= 0; i--) {
        if (!records[i][0]) continue;
        const rTime = Utilities.formatDate(new Date(records[i][0]), CHECKIN_TZ, 'yyyy/MM/dd');
        if (rTime !== todayStr && (records.length - i) > 150) break;

        const rMeeting = records[i][1] ? records[i][1].toString().trim() : '';
        const rName = records[i][2] ? records[i][2].toString().trim() : '';
        const rStatus = records[i][4] ? records[i][4].toString().trim() : '';

        if (rTime === todayStr && (rStatus === '成功' || rStatus === '管理員代簽')) {
          if (!checkedMap.has(rMeeting)) checkedMap.set(rMeeting, new Set());
          checkedMap.get(rMeeting).add(rName);
        }
      }
    }
  }

  const teachers = checkinGetCachedTeachers_();
  let text = `👥 【今日未簽到名單】\n📅 日期：${todayStr}\n`;

  allowedMeetings.forEach(m => {
    const checkedSet = checkedMap.get(m.name) || new Set();
    const uncheckeds = [];

    for (let i = 0; i < teachers.length; i++) {
      const tName = teachers[i].name;
      if (tName && checkinIsTeacherMatchMeetingTarget_(tName, teachers[i].group, m.target || '全體')) {
        if (!checkedSet.has(tName)) {
          const boundTag = teachers[i].status === '已綁定' ? '已綁定' : '未綁定';
          uncheckeds.push(`${tName} (${boundTag})`);
        }
      }
    }

    text += `\n📌 【${m.name}】(未到 ${uncheckeds.length} 人)`;
    if (uncheckeds.length === 0) {
      text += '\n   🎉 全員皆已完成簽到！';
    } else {
      const displayList = uncheckeds.slice(0, 25);
      text += '\n   ' + displayList.join('、');
      if (uncheckeds.length > 25) {
        text += `\n   ...等共 ${uncheckeds.length} 人`;
      }
    }
  });

  text += '\n\n💡 提示：若需一鍵 LINE 催簽提醒或代簽，請點擊【📱 開啟簽到看板】。';
  checkinReplyLineMessage_(replyToken, [{ type: 'text', text: text }], checkinGetAdminQuickReplyItems_());
}

function checkinProcessAdminClearCacheRequest_(userId, replyToken) {
  checkinClearAllCaches();
  checkinReplyLineMessage_(replyToken, [{
    type: 'text',
    text: '🔄 【簽到快取已清除完成】\n已成功重整簽到模組快取！下次連線將直接讀取試算表之最新資料。'
  }], checkinGetAdminQuickReplyItems_());
}

function checkinSendAdminReportSelectionMenu_(userId, replyToken, userName) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const name = userName || (teacherInfo ? teacherInfo.name : '管理員');
  const manageableMeetings = checkinGetManageableMeetingsForUser_(name, userId, true);

  if (!manageableMeetings || manageableMeetings.length === 0) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: 'ℹ️ 目前查無您可管理或可產生報表的會議。'
    }], checkinGetAdminQuickReplyItems_());
    return;
  }

  const quickItems = manageableMeetings.slice(0, 12).map(m => ({
    type: 'action',
    action: {
      type: 'message',
      label: ('📈 ' + m.name).substring(0, 20),
      text: '報表：' + m.name
    }
  }));
  quickItems.push({
    type: 'action',
    action: { type: 'message', label: '🔙 返回簽到選單', text: '簽到選單' }
  });

  const listText = manageableMeetings.map((m, idx) =>
    `${idx + 1}. ${m.name} (${m.status || '啟用'})`
  ).join('\n');

  checkinReplyLineMessage_(replyToken, [{
    type: 'text',
    text: `📈 【產生歷次會議出席報表】\n請點擊下方按鈕選擇會議，系統將直接回傳歷次出席統計與 CSV 下載連結：\n\n${listText}`
  }], quickItems);
}

function checkinProcessAdminReportRequest_(userId, replyToken, meetingName) {
  const teacherInfo = checkinGetTeacherInfoByLineId_(userId);
  const userName = teacherInfo ? teacherInfo.name : '';
  const sysAdmin = checkinIsSystemAdmin_(userId);
  const manageableMeetings = checkinGetManageableMeetingsForUser_(userName, userId, true);
  const allowed = sysAdmin || manageableMeetings.some(m => m.name === meetingName);

  if (!allowed) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: `⚠️ 您無權限查詢或產生【${meetingName}】的出席報表。`
    }], checkinGetAdminQuickReplyItems_());
    return;
  }

  const reportData = checkinBuildMeetingReportData_(meetingName);
  if (!reportData.success) {
    checkinReplyLineMessage_(replyToken, [{
      type: 'text',
      text: `⚠️ ${reportData.message}`
    }], checkinGetAdminQuickReplyItems_());
    return;
  }

  const sheetRes = checkinGenerateAttendanceReport(meetingName);

  let downloadUrl = '';
  try {
    const webAppUrl = ScriptApp.getService().getUrl();
    if (webAppUrl) {
      const token = Utilities.getUuid().replace(/-/g, '');
      checkinGetAppCache_().put(CHECKIN_CACHE_PREFIX_REPORT_DL + token, JSON.stringify({ meetingName: meetingName }), 900);
      downloadUrl = `${webAppUrl}?action=downloadReport&token=${token}`;
    }
  } catch (e) {}

  let msgText = `📈 【${reportData.meetingName}】歷次簽到報表\n`;
  msgText += `📌 應到對象：${reportData.target}（每場應到 ${reportData.totalTarget} 人）\n`;
  msgText += `📅 累計開會：${reportData.sessionCount} 次\n`;

  if (reportData.sessionCount === 0) {
    msgText += '\n☕ 目前尚無任何簽到紀錄。';
  } else {
    msgText += `📊 整體出席率：${reportData.overallRate}（${reportData.totalActualAttendances}/${reportData.totalExpectedAttendances} 人次）\n`;
    msgText += '\n【各次開會出席摘要（由新到舊）】';

    const recentSessions = reportData.perDateSummary.slice().reverse().slice(0, 8);
    recentSessions.forEach(s => {
      const absentText = s.absentNames.length === 0
        ? '全員到齊'
        : (s.absentNames.length <= 8 ? `未到：${s.absentNames.join('、')}` : `未到 ${s.absentNames.length} 人`);
      msgText += `\n• ${s.dateKey}｜實到 ${s.attendedCount}/${s.totalTarget} (${s.rate})\n   ${absentText}`;
    });
    if (reportData.perDateSummary.length > 8) {
      msgText += `\n...另有 ${reportData.perDateSummary.length - 8} 場較早紀錄，請下載完整報表查看`;
    }
  }

  if (downloadUrl) {
    msgText += `\n\n📥 【免開試算表直接下載 CSV 報表（15 分鐘內有效）】\n${downloadUrl}`;
  }
  if (sheetRes && sheetRes.sheetUrl) {
    msgText += `\n\n📑 【試算表統計頁籤 (${sheetRes.sheetName})】\n${sheetRes.sheetUrl}`;
  }

  checkinReplyLineMessage_(replyToken, [{ type: 'text', text: msgText }], checkinGetAdminQuickReplyItems_());
}

function checkinReplyLineMessage_(replyToken, messages, quickReplyItems) {
  const token = checkinGetLineToken_();
  if (!token || !replyToken) return;

  if (quickReplyItems && quickReplyItems.length > 0 && messages.length > 0) {
    const lastMsg = messages[messages.length - 1];
    lastMsg.quickReply = { items: quickReplyItems };
  }

  const payload = { replyToken: replyToken, messages: messages };
  try {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
      method: 'post',
      headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + token },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log('簽到 LINE 回覆失敗: ' + e);
  }
}

// ==========================
// 9. 試算表初始化、彈窗與歷次報表
// ==========================
function checkinSetupSheets() {
  const ss = checkinGetDb_();
  const created = [];

  if (!ss.getSheetByName(CHECKIN_SHEET_MEETINGS)) {
    const meetingSheet = ss.insertSheet(CHECKIN_SHEET_MEETINGS);
    meetingSheet.appendRow([
      '會議名稱', '簽到日期/星期', '開始時間', '結束時間', '現場驗證碼',
      '啟用狀態', '應到對象', '會議管理員', '簽到模式', '會場緯度', '會場經度', '允許半徑(公尺)'
    ]);
    created.push(CHECKIN_SHEET_MEETINGS);
  }

  if (!ss.getSheetByName(CHECKIN_SHEET_LOGS)) {
    const logSheet = ss.insertSheet(CHECKIN_SHEET_LOGS);
    logSheet.appendRow([
      '簽到時間', '會議名稱', '教師姓名', 'LINE User ID',
      '簽到狀態', '驗證訊息', '距離紀錄', 'GPS座標', '簽到方式'
    ]);
    created.push(CHECKIN_SHEET_LOGS);
  }

  if (!ss.getSheetByName(CHECKIN_SHEET_ADMINS) && !ss.getSheetByName(CHECKIN_SHEET_ADMINS_LEGACY)) {
    const adminSheet = ss.insertSheet(CHECKIN_SHEET_ADMINS);
    adminSheet.appendRow(['管理員姓名', 'LINE User ID (簽到最高管理員)']);
    created.push(CHECKIN_SHEET_ADMINS);
  }

  const locationHint = String(checkinProps_().getProperty('CHECKIN_SPREADSHEET_ID') || '').trim()
    ? `獨立簽到試算表（${ss.getName()}）`
    : `目前主試算表（${ss.getName()}）`;

  const msg = created.length > 0
    ? `已於 ${locationHint} 建立以下簽到工作表：\n• ${created.join('\n• ')}\n\n教師名單直接共用主試算表的「Teacher_List」。`
    : `所有簽到工作表已存在於 ${locationHint}（教師名單直接共用主試算表的「Teacher_List」）。`;

  try {
    SpreadsheetApp.getUi().alert('會議簽到工作表初始化', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return msg;
}

function checkinShowQRCodeModal() {
  const template = HtmlService.createTemplateFromFile('QRCodeDialog');
  template.meetings = checkinGetEnabledMeetingsForQRCode_();
  const html = template.evaluate().setWidth(480).setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, '📷 現場驗證碼 QR Code');
}

function checkinShowReportModal() {
  const template = HtmlService.createTemplateFromFile('ReportDialog');
  template.meetings = checkinGetAllMeetingNames_();
  const html = template.evaluate().setWidth(420).setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, '📊 產生會議出席統計報表');
}

function checkinGetEnabledMeetingsForQRCode_() {
  const allMeetings = checkinGetCachedMeetings_();
  const meetings = [];
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.name && m.status === '啟用') {
      meetings.push({
        name: m.name,
        passcode: m.passcode,
        target: m.target
      });
    }
  }
  return meetings;
}

function checkinGetAllMeetingNames_() {
  const allMeetings = checkinGetCachedMeetings_();
  const names = [];
  for (let i = 0; i < allMeetings.length; i++) {
    if (allMeetings[i].name) names.push(allMeetings[i].name);
  }
  return names;
}

function checkinBuildMeetingReportData_(meetingName) {
  const ss = checkinGetDb_();
  const meetingInfo = checkinGetMeetingByName_(meetingName, true) || checkinGetLatestEnabledMeeting_();
  if (!meetingInfo) {
    return { success: false, message: '找不到指定的會議設定資料！' };
  }

  const targetName = meetingInfo.name;
  const recordSheet = ss.getSheetByName(CHECKIN_SHEET_LOGS);

  const teachers = checkinGetCachedTeachers_();
  const teacherGroupMap = new Map();
  const targetTeachers = [];
  for (let i = 0; i < teachers.length; i++) {
    const tName = teachers[i].name;
    if (!tName) continue;
    const tGroup = teachers[i].group || '';
    teacherGroupMap.set(tName, tGroup);
    if (checkinIsTeacherMatchMeetingTarget_(tName, tGroup, meetingInfo.target)) {
      targetTeachers.push({ name: tName, group: tGroup });
    }
  }

  const dateSet = new Set();
  const matrixMap = new Map();
  const detailRecords = [];

  if (recordSheet) {
    const lastRow = recordSheet.getLastRow();
    if (lastRow > 1) {
      const records = recordSheet.getRange(2, 1, lastRow - 1, 9).getValues();
      for (let i = 0; i < records.length; i++) {
        if (!records[i][0]) continue;
        const rMeeting = records[i][1] ? records[i][1].toString().trim() : '';
        const rStatus = records[i][4] ? records[i][4].toString().trim() : '';
        if (rMeeting !== targetName || (rStatus !== '成功' && rStatus !== '管理員代簽')) continue;

        const rDate = new Date(records[i][0]);
        const dateKey = Utilities.formatDate(rDate, CHECKIN_TZ, 'yyyy/MM/dd');
        const fullTime = Utilities.formatDate(rDate, CHECKIN_TZ, 'yyyy/MM/dd HH:mm:ss');
        const shortTime = Utilities.formatDate(rDate, CHECKIN_TZ, 'HH:mm');
        const rName = records[i][2] ? records[i][2].toString().trim() : '';
        const rDist = records[i][6] ? records[i][6].toString().trim() : '-';
        const rMethod = records[i][8] ? records[i][8].toString().trim() : (records[i][5] || '簽到');

        dateSet.add(dateKey);
        if (!matrixMap.has(rName)) matrixMap.set(rName, new Map());
        matrixMap.get(rName).set(dateKey, {
          fullTime: fullTime,
          shortTime: shortTime,
          method: rMethod,
          dist: rDist,
          status: rStatus
        });

        detailRecords.push({
          dateKey: dateKey,
          fullTime: fullTime,
          name: rName,
          group: teacherGroupMap.get(rName) || '-',
          status: rStatus === '管理員代簽' ? '已出席(代簽)' : '已出席',
          method: rMethod,
          dist: rDist
        });
      }
    }
  }

  const dates = Array.from(dateSet).sort();
  detailRecords.sort((a, b) => (b.fullTime > a.fullTime ? 1 : b.fullTime < a.fullTime ? -1 : 0));

  const sessionCount = dates.length;
  const totalTarget = targetTeachers.length;
  const perDateSummary = dates.map(dateKey => {
    let attendedCount = 0;
    const absentNames = [];
    targetTeachers.forEach(t => {
      const tDates = matrixMap.get(t.name);
      if (tDates && tDates.has(dateKey)) {
        attendedCount++;
      } else {
        absentNames.push(t.name);
      }
    });
    const rate = totalTarget > 0 ? ((attendedCount / totalTarget) * 100).toFixed(1) + '%' : '0%';
    return {
      dateKey: dateKey,
      attendedCount: attendedCount,
      totalTarget: totalTarget,
      rate: rate,
      absentNames: absentNames
    };
  });

  let totalActualAttendances = 0;
  const teacherMatrix = targetTeachers.map(t => {
    const tDates = matrixMap.get(t.name);
    let attendedSessions = 0;
    const cells = dates.map(dateKey => {
      const info = tDates ? tDates.get(dateKey) : null;
      if (info) {
        attendedSessions++;
        return `✅ ${info.shortTime} (${info.method})`;
      }
      return '❌ 未出席';
    });
    totalActualAttendances += attendedSessions;
    const personalRate = sessionCount > 0 ? ((attendedSessions / sessionCount) * 100).toFixed(1) + '%' : '0%';
    return {
      name: t.name,
      group: t.group || '-',
      attendedSessions: attendedSessions,
      totalSessions: sessionCount,
      personalRate: personalRate,
      cells: cells
    };
  });

  const totalExpectedAttendances = totalTarget * sessionCount;
  const overallRate = totalExpectedAttendances > 0
    ? ((totalActualAttendances / totalExpectedAttendances) * 100).toFixed(1) + '%'
    : '0%';

  return {
    success: true,
    meetingName: targetName,
    target: meetingInfo.target || '全體',
    dates: dates,
    sessionCount: sessionCount,
    totalTarget: totalTarget,
    totalExpectedAttendances: totalExpectedAttendances,
    totalActualAttendances: totalActualAttendances,
    overallRate: overallRate,
    perDateSummary: perDateSummary,
    teacherMatrix: teacherMatrix,
    detailRecords: detailRecords
  };
}

function checkinBuildMeetingReportCsv_(meetingName) {
  const data = checkinBuildMeetingReportData_(meetingName);
  if (!data.success) return '';

  const escapeCsv = val => {
    const str = (val === undefined || val === null) ? '' : val.toString();
    return `"${str.replace(/"/g, '""')}"`;
  };
  const lines = [];
  const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd HH:mm');

  lines.push([`【${data.meetingName}】歷次會議出席統計報表`, `報表產生時間：${nowStr}`].map(escapeCsv).join(','));
  lines.push(['統計場次數', '每場應到人數', '總應到人次', '總實到人次', '整體出席率'].map(escapeCsv).join(','));
  lines.push([data.sessionCount, data.totalTarget, data.totalExpectedAttendances, data.totalActualAttendances, data.overallRate].map(escapeCsv).join(','));
  lines.push('');

  lines.push(['=== 教師歷次出席總表 ==='].map(escapeCsv).join(','));
  const matrixHeaders = ['教師姓名', '職務/標籤', '累計出席次數', '個人出席率'].concat(
    data.dates.length > 0 ? data.dates : ['目前狀態']
  );
  lines.push(matrixHeaders.map(escapeCsv).join(','));

  data.teacherMatrix.forEach(t => {
    const row = [
      t.name,
      t.group,
      `${t.attendedSessions}/${t.totalSessions}`,
      t.personalRate
    ].concat(data.dates.length > 0 ? t.cells : ['尚無開會紀錄']);
    lines.push(row.map(escapeCsv).join(','));
  });

  lines.push('');
  lines.push(['=== 所有同會議簽到明細紀錄 (由新到舊) ==='].map(escapeCsv).join(','));
  lines.push(['開會日期', '簽到時間', '教師姓名', '職務/標籤', '簽到狀態', '簽到方式', '誤差距離'].map(escapeCsv).join(','));
  data.detailRecords.forEach(r => {
    lines.push([r.dateKey, r.fullTime, r.name, r.group, r.status, r.method, r.dist].map(escapeCsv).join(','));
  });

  return lines.join('\r\n');
}

function checkinGenerateAttendanceReport(meetingName) {
  try {
    const ss = checkinGetDb_();
    const data = checkinBuildMeetingReportData_(meetingName);
    if (!data.success) return { success: false, message: data.message };

    const cleanSheetName = `報表_${data.meetingName.substring(0, 15)}`;
    let reportSheet = ss.getSheetByName(cleanSheetName);
    if (reportSheet) {
      reportSheet.clear();
    } else {
      reportSheet = ss.insertSheet(cleanSheetName);
    }

    reportSheet.getRange('A1')
      .setValue(`📊 【${data.meetingName}】歷次會議出席統計報表 (共 ${data.sessionCount} 次)`)
      .setFontSize(14)
      .setFontWeight('bold');

    reportSheet.getRange('A2:F2')
      .setValues([['統計場次數', '每場應到人數', '總應到人次', '總實到人次', '整體出席率', '報表建立時間']])
      .setFontWeight('bold')
      .setBackground('#e2e8f0')
      .setHorizontalAlignment('center');

    const nowStr = Utilities.formatDate(new Date(), CHECKIN_TZ, 'yyyy/MM/dd HH:mm');
    reportSheet.getRange('A3:F3')
      .setValues([[data.sessionCount, data.totalTarget, data.totalExpectedAttendances, data.totalActualAttendances, data.overallRate, nowStr]])
      .setHorizontalAlignment('center');

    const dateCols = data.dates.length > 0 ? data.dates : ['目前狀態'];
    const matrixHeaders = ['教師姓名', '職務/標籤', '累計出席', '個人出席率'].concat(dateCols);
    const totalMatrixCols = matrixHeaders.length;

    reportSheet.getRange(5, 1, 1, totalMatrixCols)
      .setValues([matrixHeaders])
      .setFontWeight('bold')
      .setBackground('#1DB446')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');

    let nextRow = 6;
    if (data.teacherMatrix.length > 0) {
      const matrixRows = [];
      const bgColors = [];
      const fontColors = [];
      const fontWeights = [];

      data.teacherMatrix.forEach(t => {
        const statusCells = data.dates.length > 0 ? t.cells : ['尚無紀錄'];
        const row = [t.name, t.group, `${t.attendedSessions}/${t.totalSessions}`, t.personalRate].concat(statusCells);
        matrixRows.push(row);

        const rowBg = ['#ffffff', '#ffffff', '#ffffff', '#ffffff'];
        const rowFg = ['#202124', '#5f6368', '#202124', '#202124'];
        const rowFw = ['bold', 'normal', 'bold', 'bold'];

        statusCells.forEach(val => {
          if (val.startsWith('✅')) {
            rowBg.push('#d4edda');
            rowFg.push('#155724');
            rowFw.push('bold');
          } else if (val.startsWith('❌')) {
            rowBg.push('#f8d7da');
            rowFg.push('#721c24');
            rowFw.push('bold');
          } else {
            rowBg.push('#f8f9fa');
            rowFg.push('#6c757d');
            rowFw.push('normal');
          }
        });
        bgColors.push(rowBg);
        fontColors.push(rowFg);
        fontWeights.push(rowFw);
      });

      const matrixRange = reportSheet.getRange(6, 1, matrixRows.length, totalMatrixCols);
      matrixRange.setValues(matrixRows);
      matrixRange.setBackgrounds(bgColors);
      matrixRange.setFontColors(fontColors);
      matrixRange.setFontWeights(fontWeights);
      nextRow = 6 + matrixRows.length + 2;
    } else {
      nextRow = 8;
    }

    reportSheet.getRange(nextRow, 1)
      .setValue(`📋 所有【${data.meetingName}】歷史簽到明細紀錄 (共 ${data.detailRecords.length} 筆)`)
      .setFontSize(12)
      .setFontWeight('bold');
    nextRow++;

    const detailHeaders = ['開會日期', '簽到時間', '教師姓名', '職務/標籤', '簽到狀態', '簽到方式', '誤差距離'];
    reportSheet.getRange(nextRow, 1, 1, detailHeaders.length)
      .setValues([detailHeaders])
      .setFontWeight('bold')
      .setBackground('#007bff')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
    nextRow++;

    if (data.detailRecords.length > 0) {
      const detailRows = data.detailRecords.map(r => [
        r.dateKey, r.fullTime, r.name, r.group, r.status, r.method, r.dist
      ]);
      reportSheet.getRange(nextRow, 1, detailRows.length, detailHeaders.length).setValues(detailRows);
    }

    const maxCols = Math.max(totalMatrixCols, detailHeaders.length);
    reportSheet.autoResizeColumns(1, maxCols);
    try {
      ss.setActiveSheet(reportSheet);
    } catch (e) {}

    const sheetUrl = `${ss.getUrl()}#gid=${reportSheet.getSheetId()}`;
    return {
      success: true,
      sheetName: cleanSheetName,
      sheetUrl: sheetUrl,
      message: `🎉 已成功產生【${cleanSheetName}】歷次統計報表（共 ${data.sessionCount} 場、${data.detailRecords.length} 筆明細）！`
    };
  } catch (e) {
    return { success: false, message: '產生報表失敗：' + e.toString() };
  }
}

// ==========================
// 10. 簽到最高管理員：會議地點與時間設定 API
// ==========================
function checkinGetMeetingSettingsData_(myLineUserId) {
  if (!checkinIsSystemAdmin_(myLineUserId)) {
    return { success: false, message: '⚠️ 權限不足，僅限簽到最高管理員操作！' };
  }

  const meetings = checkinGetCachedMeetings_();
  return { success: true, meetings: meetings };
}

function checkinSaveMeetingSetting_(myLineUserId, meetingData) {
  if (!checkinIsSystemAdmin_(myLineUserId)) {
    return { success: false, message: '⚠️ 權限不足，僅限簽到最高管理員操作！' };
  }

  const ss = checkinGetDb_();
  const sheet = ss.getSheetByName(CHECKIN_SHEET_MEETINGS);
  if (!sheet) return { success: false, message: `找不到「${CHECKIN_SHEET_MEETINGS}」頁籤！` };

  const rowIndex = Number(meetingData.rowIndex || 0);
  const latVal = (meetingData.lat !== '' && meetingData.lat !== undefined && meetingData.lat !== null && !isNaN(Number(meetingData.lat))) ? Number(meetingData.lat) : '';
  const lngVal = (meetingData.lng !== '' && meetingData.lng !== undefined && meetingData.lng !== null && !isNaN(Number(meetingData.lng))) ? Number(meetingData.lng) : '';
  const radiusVal = (meetingData.radius !== '' && meetingData.radius !== undefined && meetingData.radius !== null && !isNaN(Number(meetingData.radius)) && Number(meetingData.radius) > 0) ? Number(meetingData.radius) : 100;
  const modeVal = meetingData.checkInMode || '純QR';

  const rowValues = [
    meetingData.name,
    meetingData.dateRule,
    meetingData.startTime,
    meetingData.endTime,
    meetingData.passcode,
    meetingData.status,
    meetingData.target || '全體',
    meetingData.meetingAdmins || '',
    modeVal,
    latVal,
    lngVal,
    radiusVal
  ];

  if (rowIndex > 1) {
    sheet.getRange(rowIndex, 1, 1, 12).setValues([rowValues]);
    checkinClearMeetingCache_();
    return { success: true, message: `🎉 成功更新【${meetingData.name}】會議設定！` };
  } else {
    sheet.appendRow(rowValues);
    checkinClearMeetingCache_();
    return { success: true, message: `🎉 成功新增【${meetingData.name}】會議設定！` };
  }
}

function checkinToggleMeetingStatus_(myLineUserId, rowIndex, newStatus) {
  if (!checkinIsSystemAdmin_(myLineUserId)) {
    return { success: false, message: '⚠️ 權限不足，僅限簽到最高管理員操作！' };
  }

  const ss = checkinGetDb_();
  const sheet = ss.getSheetByName(CHECKIN_SHEET_MEETINGS);
  if (!sheet) return { success: false, message: `找不到「${CHECKIN_SHEET_MEETINGS}」頁籤！` };

  sheet.getRange(Number(rowIndex), 6).setValue(newStatus);
  checkinClearMeetingCache_();
  return { success: true, message: `已將該會議切換為【${newStatus}】！` };
}
