/**
 * 學校召集人 LINE Bot 訊息智慧彙整與派報系統
 * Google Apps Script (GAS) 核心程式碼
 */

// ==========================
// 1. 環境變數與設定 (請在「專案設定 > 指令碼屬性」中填入)
// ==========================
const SCRIPT_PROPERTIES = PropertiesService.getScriptProperties();
const LINE_CHANNEL_ACCESS_TOKEN = SCRIPT_PROPERTIES.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
const GEMINI_API_KEY = SCRIPT_PROPERTIES.getProperty('GEMINI_API_KEY');
const DRIVE_FOLDER_ID = SCRIPT_PROPERTIES.getProperty('DRIVE_FOLDER_ID'); // 存放圖片與PDF的Drive資料夾ID
const ADMIN_USER_ID = SCRIPT_PROPERTIES.getProperty('ADMIN_USER_ID');     // 管理員 LINE User ID (選填)
const TARGET_GROUP_ID = SCRIPT_PROPERTIES.getProperty('TARGET_GROUP_ID'); // 指定監聽的群組ID (選填)
const LIFF_ID = SCRIPT_PROPERTIES.getProperty('LIFF_ID');                 // LINE LIFF ID (選填，供LIFF發文預覽介面使用)
const INBOX_LIFF_ID = SCRIPT_PROPERTIES.getProperty('INBOX_LIFF_ID');     // 教師收件 LIFF ID (選填，供「上傳文件」按鈕使用)
const CHECKIN_LIFF_ID = SCRIPT_PROPERTIES.getProperty('CHECKIN_LIFF_ID'); // 會議簽到 LIFF ID (選填，供「會議簽到」按鈕使用)

const SHEET_RAW = 'Raw_Messages';           // 原始接收訊息表
const SHEET_TEACHERS = 'Teacher_List';      // 教師Email通訊錄
const SHEET_DIGEST = 'Digest_Summaries';    // 彙整派報歷史記錄
const SHEET_MEMBERS = 'Member_Directory';   // 群組發言人與處室單位對照表

function getActiveGeminiApiKey() {
  return GEMINI_API_KEY || SCRIPT_PROPERTIES.getProperty('GEMINI_API_KEY');
}

function isUserAdmin(userId) {
  if (!ADMIN_USER_ID) return false;
  return userId === ADMIN_USER_ID;
}

// ==========================
// 1-1. Google 試算表擴充功能選單與資料表欄位自動升級
// ==========================
function onOpen(e) {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('校務通報管理')
      .addItem('教師身分標籤編輯器（寫入 D 欄）', 'openMemberTagEditor')
      .addItem('檢查 / 補齊資料表欄位', 'ensureAllSheetSchemas')
      .addItem('整併舊 Member_Directory 至 Teacher_List', 'runMigrateMemberDirectoryDialog')
      .addSeparator()
      .addSubMenu(ui.createMenu('教師收件管理（各科獨立表）')
        .addItem('初始化「科別總控表 / 處室派發 / 全校缺交總覽」', 'inboxSetupSheets')
        .addItem('派發「處室派發項目」至各科試算表與資料夾', 'inboxDispatchOfficeTasks')
        .addSeparator()
        .addItem('立即巡查 Drive 並更新各科與全校缺交總覽', 'inboxUpdateMissingReport')
        .addItem('產生各科「繳交統計矩陣」與全校總表', 'inboxGenerateMatrixReport')
        .addItem('依項目編號一鍵彙整全校檔案至處室資料夾', 'inboxCollectFilesForOffice')
        .addSeparator()
        .addItem('產生各科教師首次綁定碼', 'inboxGenerateBindingCodes')
        .addItem('立即執行各科 AI 待整理歸檔', 'inboxOrganizeAll')
        .addItem('立即發送各科召集人收件報告', 'inboxSendDailyReport')
        .addItem('立即執行截止前未交教師提醒', 'inboxSendDeadlineReminders')
        .addItem('安裝收件定時排程（早晚巡查報告＋截止提醒＋AI整理）', 'inboxInstallTriggers'))
      .addSubMenu(ui.createMenu('會議簽到管理（共用 Teacher_List）')
        .addItem('初始化簽到工作表（會議設定／紀錄／簽到管理員）', 'checkinSetupSheets')
        .addItem('產生會議驗證碼 QR Code', 'checkinShowQRCodeModal')
        .addItem('產生會議出席統計報表', 'checkinShowReportModal')
        .addItem('清除簽到系統快取', 'checkinClearAllCaches'))
      .addSeparator()
      .addItem('查看 LIFF / Web App 網址設定', 'showLiffSetupDialog')
      .addItem('立即測試寄信給管理員', 'testSendEmailToAdmin')
      .addToUi();
  } catch (err) {
    console.warn('onOpen 初始化選單略過（非試算表UI環境）: ' + err.message);
  }
}

function openMemberTagEditor() {
  ensureAllSheetSchemas();
  const html = HtmlService.createTemplateFromFile('MemberTagEditor')
    .evaluate()
    .setTitle('教師身分標籤編輯器（D 欄）')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

function ensureAllSheetSchemas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return '找不到作用中的試算表。';

  let rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) {
    rawSheet = initRawSheet(ss);
  } else if (rawSheet.getLastColumn() < 14 || String(rawSheet.getRange(1, 14).getValue() || '').trim() === '') {
    rawSheet.getRange(1, 14).setValue('發送對象 (target_audience)');
  }

  let teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  if (!teacherSheet) {
    teacherSheet = initTeacherSheet(ss);
  } else {
    if (teacherSheet.getLastColumn() < 4 || String(teacherSheet.getRange(1, 4).getValue() || '').trim() === '') {
      teacherSheet.getRange(1, 4).setValue('科別/處室/身分標籤 (Department / Role_Tags)');
    }
    if (teacherSheet.getLastColumn() < 9 || String(teacherSheet.getRange(1, 9).getValue() || '').trim() === '') {
      teacherSheet.getRange(1, 9).setValue('薪資識別碼 (末3碼)');
    }
    if (teacherSheet.getLastColumn() < 10 || String(teacherSheet.getRange(1, 10).getValue() || '').trim() === '') {
      teacherSheet.getRange(1, 10).setValue('綁定狀態 (bind_status)');
    }
  }

  if (typeof inboxSetupMasterSheet_ === 'function') {
    inboxSetupMasterSheet_();
  }

  return '資料表欄位檢查完成！（人員身分統一維護於 Teacher_List D 欄，Raw_Messages 已含 target_audience 欄位，並已確認「科別總控表」）';
}

function runMigrateMemberDirectoryDialog() {
  const resultMsg = migrateMemberDirectoryToTeacherList();
  SpreadsheetApp.getUi().alert('整併 Member_Directory 結果', resultMsg, SpreadsheetApp.getUi().ButtonSet.OK);
}

function showLiffSetupDialog() {
  let webAppUrl = '';
  try {
    webAppUrl = ScriptApp.getService().getUrl() || '';
  } catch (e) {
    webAppUrl = '';
  }
  const inboxId = String(INBOX_LIFF_ID || SCRIPT_PROPERTIES.getProperty('INBOX_LIFF_ID') || '').trim();
  const checkinId = String(CHECKIN_LIFF_ID || SCRIPT_PROPERTIES.getProperty('CHECKIN_LIFF_ID') || '').trim();
  const checkinSheetId = String(SCRIPT_PROPERTIES.getProperty('CHECKIN_SPREADSHEET_ID') || '').trim();
  const msg = `【LIFF / Web App 部署參考】\n\n` +
              `1. Web App 網址（可設為 LINE Developers > LIFF > Endpoint URL）：\n${webAppUrl || '(尚未部署為 Web App，請點右上角 部署 > 新增部署)'}\n\n` +
              `2. 目前指令碼屬性 LIFF_ID（發文預覽）：\n${LIFF_ID || '(尚未設定，系統將自動改用 Web App 個人化授權網址)'}\n\n` +
              `3. 目前指令碼屬性 INBOX_LIFF_ID（教師收件）：\n${inboxId || '(尚未設定；設定後選單將自動顯示「上傳文件」按鈕)'}\n\n` +
              `4. 目前指令碼屬性 CHECKIN_LIFF_ID（會議簽到）：\n${checkinId || '(尚未設定；設定後選單將自動顯示「會議簽到」按鈕)'}\n\n` +
              `5. 選填指令碼屬性 CHECKIN_SPREADSHEET_ID（獨立簽到試算表）：\n${checkinSheetId || '(未設定；預設直接存放於主試算表，教師名單皆共用 Teacher_List)'}\n\n` +
              `提示：在 Apps Script 專案中確認已建立 LiffApp、MemberTagEditor、QRCodeDialog、ReportDialog 等 HTML 與 CheckInModule.gs 後重新部署；前端簽到頁為 GitHub Pages 的 docs/checkin.html。`;
  SpreadsheetApp.getUi().alert('LIFF 與 Web App 設定資訊', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ==========================
// 2. 測試專用函式專區
// ==========================
function testSendEmailToAdmin() {
  console.log('開始執行管理員寄信測試 (testSendEmailToAdmin)...');
  const adminEmail = Session.getActiveUser().getEmail();
  console.log(`測試信收件者 Email：${adminEmail}`);
  if (!adminEmail) {
    console.error('無法自動偵測管理員 Email，請手動指定。');
    return;
  }

  const remainingQuota = MailApp.getRemainingDailyQuota();
  console.log(`今日剩餘寄信額度：${remainingQuota} 封`);

  const mockDigest = {
    summary: '教務處：段考範圍核對；人事室：11/17教職員健檢。',
    items: [
      {
        department: '教務處',
        category: '教務與段考',
        title: '【教務處】115-1 第二次段考範圍核對',
        official_sender: '教務處教學組 (林組長)',
        points: [
          '各科範圍表已擬定，請召集人與任課老師核對內容',
          '無疑義將於今日下午正式公告全校'
        ],
        links: [
          { label: '線上核對表單（測試連結）', url: 'https://docs.google.com/forms/' }
        ]
      },
      {
        department: '人事室',
        category: '人事公告',
        title: '【人事室】115年度教職員工健康檢查',
        official_sender: '人事室',
        points: [
          '11/17(二) 07:10~11:30 活動中心（11:15截止報到）',
          '帶身分證並空腹8小時（可服血壓藥）',
          '11/13(五) 16:00前至人事室領採集管'
        ],
        links: []
      }
    ]
  };

  const htmlBody = generateHtmlEmail('測試', mockDigest, 0);
  const plainText = generatePlainTextEmail('測試', mockDigest, 0);
  const subject = buildDigestSubject('測試', mockDigest.items, '【測試】');

  try {
    GmailApp.sendEmail(adminEmail, subject, plainText, {
      htmlBody: htmlBody,
      name: '校務通報秘書'
    });
    console.log(`【測試信發送成功！】已寄至：${adminEmail}，無任何亂碼問號！`);
  } catch (err) {
    console.error('寄件失敗：' + err.message);
  }
}

function testGeminiApi() {
  console.log('開始測試 Gemini API 連線與動態模型解析...');
  if (!getActiveGeminiApiKey()) return '尚未設定 GEMINI_API_KEY！';

  const mockMessages = [
    {
      sender: '教務處教學組 (林組長)',
      department: '教務處',
      type: 'text',
      content: '@All 各位老師大家好，附件為 115-1 第二次段考範圍通知，煩請協助確認內容，若沒問題今天下午正式公告全校。',
      time: '14:51'
    }
  ];

  try {
    const result = analyzeAndSummarizeWithGemini(mockMessages.map((m, idx) => ({
      rowIndex: idx + 1,
      sender: m.sender,
      department: m.department,
      type: m.type,
      content: m.content,
      timestamp: new Date()
    })));

    if (result && result.items && result.items.length > 0) {
      return `【Gemini 測試成功！】\n成功辨識公告：${result.items[0].title}\n摘要：${result.summary}`;
    }
    return 'API 有回應但未成功解析出公告。';
  } catch (err) {
    return '測試失敗：' + err.message;
  }
}

// ==========================
// 3. 動態偵測與模型候選邏輯
// ==========================
function getLatestFlashModelName() {
  const defaultModel = 'gemini-flash-lite-latest';
  const apiKey = getActiveGeminiApiKey();
  if (!apiKey) return defaultModel;

  const listUrl = `https://generativelanguage.googleapis.com/v1beta/models?key=${apiKey}`;
  try {
    const response = UrlFetchApp.fetch(listUrl, { 'muteHttpExceptions': true });
    const result = JSON.parse(response.getContentText());
    if (result.models && Array.isArray(result.models)) {
      const flashModels = result.models
        .filter(m => {
          const name = m.name.toLowerCase();
          const hasGen = m.supportedGenerationMethods && m.supportedGenerationMethods.includes('generateContent');
          const isFlash = name.includes('flash');
          const isExcluded = name.includes('tts') || name.includes('image') || name.includes('computer-use') || name.includes('omni') || name.includes('exp');
          return hasGen && isFlash && !isExcluded;
        })
        .map(m => m.name.replace('models/', ''));

      if (flashModels.length > 0) {
        flashModels.sort((a, b) => b.localeCompare(a, undefined, { numeric: true, sensitivity: 'base' }));
        return flashModels[0];
      }
    }
  } catch (err) {
    Logger.log('取得模型清單失敗: ' + err.toString());
  }
  return defaultModel;
}

function getCandidateModels() {
  const dynamicModel = getLatestFlashModelName();
  return Array.from(new Set([
    'gemini-flash-lite-latest',
    dynamicModel,
    'gemini-flash-latest',
    'gemini-3.6-flash',
    'gemini-2.5-flash'
  ].filter(Boolean)));
}

// ==========================
// 4. LINE Webhook 與 LIFF Web App 入口
// ==========================
function parseQueryParamsSafe(queryStr) {
  const out = {};
  if (!queryStr) return out;
  const cleaned = queryStr.toString().replace(/^\?/, '');
  cleaned.split('&').forEach(pair => {
    if (!pair) return;
    const eqIdx = pair.indexOf('=');
    const k = eqIdx >= 0 ? decodeURIComponent(pair.slice(0, eqIdx)) : decodeURIComponent(pair);
    const v = eqIdx >= 0 ? decodeURIComponent(pair.slice(eqIdx + 1)) : '';
    if (k) out[k] = v;
  });
  return out;
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  // 若從 https://liff.line.me/xxx?uid=... 開啟且 Endpoint 為 GAS，參數會包在 liff.state 內
  const liffStateParams = params['liff.state'] ? parseQueryParamsSafe(params['liff.state']) : {};
  const merged = Object.assign({}, liffStateParams, params);

  if (merged.action === 'downloadReport' && merged.token && typeof checkinHandleGet_ === 'function') {
    return checkinHandleGet_(e);
  }
  if (merged.action === 'downloadInboxStats' && merged.token && typeof inboxHandleGet_ === 'function') {
    return inboxHandleGet_(e);
  }

  if (merged.page === 'member-editor') {
    ensureAllSheetSchemas();
    return HtmlService.createTemplateFromFile('MemberTagEditor')
      .evaluate()
      .setTitle('Member / 教師身分標籤編輯器')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const template = HtmlService.createTemplateFromFile('LiffApp');
  template.liffId = LIFF_ID || '';
  template.initialUid = merged.uid || '';
  template.initialToken = merged.token || '';
  template.initialTab = merged.tab || 'post';
  return template.evaluate()
    .setTitle('校務通報｜發文與預覽工作台')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function handleLiffHttpApi(json) {
  const actionMap = {
    resolveLiffContext: args => resolveLiffContext(args[0]),
    previewAudienceRecipients: args => previewAudienceRecipients(args[0]),
    submitLiffPost: args => submitLiffPost(args[0], args[1]),
    updateLiffPost: args => updateLiffPost(args[0], args[1], args[2]),
    deleteLiffPost: args => deleteLiffPost(args[0], args[1]),
    generateLiffAiDigestPreview: args => generateLiffAiDigestPreview(args[0])
  };
  const fn = actionMap[json.liffApiAction];
  if (!fn) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unknown API action' })).setMimeType(ContentService.MimeType.JSON);
  }
  try {
    const result = fn(Array.isArray(json.args) ? json.args : []);
    return ContentService.createTextOutput(JSON.stringify({ ok: true, data: result })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const json = JSON.parse(e.postData.contents);
    if (json && json.liffApiAction) {
      return handleLiffHttpApi(json);
    }
    if (json && json.action && typeof inboxIsApiAction_ === 'function' && inboxIsApiAction_(json.action) && typeof handleInboxPost_ === 'function') {
      return handleInboxPost_(e, json);
    }
    if (json && json.action && typeof checkinIsApiAction_ === 'function' && checkinIsApiAction_(json.action)) {
      return checkinHandlePost_(e, json);
    }
    const events = json.events;
    if (!events || events.length === 0) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let rawSheet = ss.getSheetByName(SHEET_RAW);
    if (!rawSheet) rawSheet = initRawSheet(ss);

    let teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
    if (!teacherSheet) teacherSheet = initTeacherSheet(ss);

    for (let i = 0; i < events.length; i++) {
      const event = events[i];
      const sourceType = event.source.type;
      const userId = event.source.userId || '';
      const rawSenderName = getUserDisplayName(event.source);

      // --- [新好友加入或解除封鎖事件] ---
      if (event.type === 'follow') {
        const boundProfile = findTeacherProfileByUid(teacherSheet, userId);
        sendWelcomeAndBindingPrompt(event.replyToken, rawSenderName, boundProfile, userId);
        continue;
      }

      if (event.type !== 'message') continue;

      const message = event.message;
      const timestamp = new Date(event.timestamp);
      const groupId = event.source.groupId || event.source.roomId || '';
      const messageId = message.id;
      const messageType = message.type;

      // 1 對 1 私人對話處理
      if (sourceType === 'user') {
        handleOneOnOneChat(event, userId, rawSenderName, message, rawSheet, teacherSheet);
        continue;
      }

      // 群組過濾
      if (TARGET_GROUP_ID && groupId !== TARGET_GROUP_ID) {
        continue;
      }

      const payload = extractMessagePayload(message, timestamp);
      const affiliation = registerOrUpdateMember(teacherSheet, userId, rawSenderName, timestamp, payload.textContent);

      const sessionGroupId = generateSessionGroupId(rawSheet, affiliation.officialSender, timestamp);

      rawSheet.appendRow([
        messageId,
        timestamp,
        userId,
        rawSenderName,
        affiliation.department,
        affiliation.officialSender,
        messageType,
        payload.textContent,
        payload.driveFileId,
        payload.driveFileUrl,
        sessionGroupId,
        false,
        '',
        'ALL'
      ]);
    }

    return ContentService.createTextOutput(JSON.stringify({ status: 'success' })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error('doPost Error: ' + err.message);
    notifyAdmin(`[警告] LINE Webhook 發生錯誤：${err.message}`);
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ==========================
// 5. 1 對 1 私聊處理：發布公告、全民預覽、身分綁定、信箱修改、管理員審核
// ==========================
function setUserPostMode(userId, active) {
  if (!userId) return;
  const key = `POST_MODE_${userId}`;
  if (active) {
    SCRIPT_PROPERTIES.setProperty(key, JSON.stringify({ active: true, startedAt: Date.now() }));
  } else {
    SCRIPT_PROPERTIES.deleteProperty(key);
  }
}

function isUserInPostMode(userId) {
  if (!userId) return false;
  const raw = SCRIPT_PROPERTIES.getProperty(`POST_MODE_${userId}`);
  if (!raw) return false;
  try {
    const state = JSON.parse(raw);
    const maxAgeMs = 30 * 60 * 1000;
    if (state && state.active && (Date.now() - state.startedAt < maxAgeMs)) {
      return true;
    }
  } catch (e) {
    // 忽略損毀狀態並自動清除
  }
  SCRIPT_PROPERTIES.deleteProperty(`POST_MODE_${userId}`);
  return false;
}

function extractMessagePayload(message, timestamp, overrideText) {
  const messageType = message.type;
  let textContent = '';
  let driveFileId = '';
  let driveFileUrl = '';

  if (messageType === 'text') {
    textContent = (typeof overrideText === 'string') ? overrideText : (message.text || '');
  } else if (messageType === 'image' || messageType === 'file') {
    const fileName = message.fileName || `IMG_${Utilities.formatDate(timestamp, 'GMT+8', 'yyyyMMdd_HHmmss')}.jpg`;
    const driveFile = saveLineContentToDrive(message.id, fileName);
    if (driveFile) {
      driveFileId = driveFile.getId();
      driveFileUrl = driveFile.getUrl();
      textContent = `[附件: ${fileName}]`;
    }
  }

  return {
    textContent: textContent,
    driveFileId: driveFileId,
    driveFileUrl: driveFileUrl
  };
}

function handleOneOnOneChat(event, userId, rawSenderName, message, rawSheet, teacherSheet) {
  const isAdmin = isUserAdmin(userId);
  const boundProfile = findTeacherProfileByUid(teacherSheet, userId);
  const inPostMode = isUserInPostMode(userId);
  const timestamp = new Date(event.timestamp);

  // 非文字訊息：位置訊息優先轉交簽到模組；其餘僅在「發文模式」下允許直接上傳圖片或附件納入派報，避免一般私訊誤傳
  if (message.type !== 'text') {
    if (message.type === 'location' && typeof checkinHandleLocationMessage_ === 'function') {
      checkinHandleLocationMessage_(event, userId, message);
      return;
    }
    if (inPostMode && (message.type === 'image' || message.type === 'file')) {
      setUserPostMode(userId, false);
      const replyMsg = handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, null, rawSheet, teacherSheet, boundProfile, isAdmin);
      replyForUser(event.replyToken, userId, boundProfile, replyMsg);
      return;
    }
    replyForUser(event.replyToken, userId, boundProfile, '您好！如需傳送公告圖片或附件至派報信件，請先點擊下方【發布公告】進入發文模式後再上傳；一般身分設定請輸入文字即可！');
    return;
  }

  const text = message.text.trim();
  const textLower = text.toLowerCase();

  // 1. 取消發文模式
  if (textLower === '取消' || textLower === '取消發文' || textLower === '!cancel') {
    setUserPostMode(userId, false);
    replyForUser(event.replyToken, userId, boundProfile, '已退出發文模式。如需其他服務，請點選下方功能按鈕！');
    return;
  }

  // 2. 全體開放指令：【預覽信件】 (!preview) — 所有人皆可查看即將派送的報告
  if (textLower === '!preview' || textLower === '預覽信件' || textLower === '預覽') {
    setUserPostMode(userId, false);
    const previewMsg = buildPreviewMessage(rawSheet, isAdmin);
    replyForUser(event.replyToken, userId, boundProfile, previewMsg);
    return;
  }

  // 2-1. 全體開放指令：【上傳文件】 (!upload) — 開啟多科收件 LIFF
  if (textLower === '!upload' || textLower === '上傳文件' || textLower === '收件' || textLower === '繳交文件') {
    setUserPostMode(userId, false);
    const inboxUrl = buildInboxLiffUrl();
    if (inboxUrl) {
      replyForUser(event.replyToken, userId, boundProfile, `【教師文件收件】\n請點擊以下連結開啟收件介面，依科別與項目上傳檔案：\n${inboxUrl}`);
    } else {
      replyForUser(event.replyToken, userId, boundProfile, '尚未設定收件 LIFF（INBOX_LIFF_ID），請管理員至 GAS「專案設定 > 指令碼屬性」新增 INBOX_LIFF_ID 後即可啟用。');
    }
    return;
  }

  // 2-2. 召集人 / 管理員指令：【巡查缺交】 (!missing [ALL|科別|處室])
  const missingMatch = text.match(/^(?:!missing|查詢缺交|缺交查詢|巡查缺交)(?:\s+(.+))?$/i);
  if (missingMatch && typeof inboxHandleMissingCommand_ === 'function') {
    setUserPostMode(userId, false);
    const missingReport = inboxHandleMissingCommand_(userId, missingMatch[1] || '', isAdmin);
    replyForUser(event.replyToken, userId, boundProfile, missingReport);
    return;
  }

  // 2-3. 會議簽到模組查詢與簽到管理員專屬指令（獨立於公告與收件）
  if (typeof checkinHandleChatQuery_ === 'function' && checkinHandleChatQuery_(event, userId, text)) {
    setUserPostMode(userId, false);
    return;
  }

  // 3. 身分綁定 / 信箱查詢與修改流程 (指令觸發時優先執行並退出發文模式)
  if (textLower === '身分綁定' || textLower === '綁定' || textLower === '修改email' || textLower === '修改信箱' || textLower === '!bind') {
    setUserPostMode(userId, false);
    if (boundProfile) {
      const msg = `【教師身分綁定狀態】\n\n` +
                  `• 姓名：${boundProfile.name} 老師\n` +
                  `• 處室/科別：${boundProfile.department}\n` +
                  `• 目前通知信箱 (舊Mail)：\n  ${boundProfile.email}\n` +
                  `• 接收狀態：${boundProfile.isActive ? '啟用中' : '暫停接收'}\n\n` +
                  `[如需修改接收信箱]：\n` +
                  `請直接在此回覆您的「新Email」即可！\n` +
                  `範例：修改信箱 new_email@school.tp.edu.tw\n` +
                  `（或直接輸入新的信箱地址）`;
      replyForUser(event.replyToken, userId, boundProfile, msg);
      return;
    } else {
      const promptMsg = `【教師身分綁定】\n` +
                        `您好 ${rawSenderName} 老師！請依照以下格式回覆您的姓名與公務 Email：\n\n` +
                        `範例：\n` +
                        `綁定 王大明 daming@school.tp.edu.tw\n\n` +
                        `（系統將自動在 Teacher_List 名冊中連結您的身分與 LINE 帳號！）`;
      replyForUser(event.replyToken, userId, boundProfile, promptMsg);
      return;
    }
  }

  // 4. 查詢個人 LINE UID
  if (textLower === '我的id' || textLower === 'id' || textLower === '!id') {
    setUserPostMode(userId, false);
    replyForUser(event.replyToken, userId, boundProfile, `您的 LINE User ID 為：\n${userId}\n\nLINE 暱稱：${rawSenderName}`);
    return;
  }

  // 5. 管理員專屬指令（若管理員於發文模式誤觸指令，優先執行指令）
  const toggleMatch = text.match(/^(剔除|保留|切換|!toggle|!exclude|!include)\s*(\d+)$/i);
  const isAdminOnlyCmd = Boolean(
    toggleMatch ||
    textLower === '!testmail' || textLower === '試寄給我' || textLower === '寄給我預覽' ||
    textLower === '!confirm' || textLower === '確認寄出' || textLower === '!send' || textLower === '立即派報' ||
    textLower === '!status' || textLower === '查詢狀態' || textLower === '狀態' ||
    textLower === '!members' || textLower === '人員名冊' || textLower === '名冊' ||
    textLower === '!test' || textLower === '測試ai' || textLower === '測試'
  );

  if (isAdmin && isAdminOnlyCmd) {
    setUserPostMode(userId, false);
    if (toggleMatch) {
      const action = toggleMatch[1];
      const itemIndex = parseInt(toggleMatch[2], 10);
      replyForUser(event.replyToken, userId, boundProfile, toggleReviewItem(itemIndex, action));
      return;
    }
    if (textLower === '!testmail' || textLower === '試寄給我' || textLower === '寄給我預覽') {
      const adminEmail = boundProfile ? boundProfile.email : Session.getActiveUser().getEmail();
      replyForUser(event.replyToken, userId, boundProfile, sendPreviewEmailToAdmin(rawSheet, adminEmail));
      return;
    }
    if (textLower === '!confirm' || textLower === '確認寄出' || textLower === '!send' || textLower === '立即派報') {
      replyForUser(event.replyToken, userId, boundProfile, executeApprovedDigest(rawSheet, teacherSheet));
      return;
    }
    if (textLower === '!status' || textLower === '查詢狀態' || textLower === '狀態') {
      const pendingCount = getPendingMessageCount(rawSheet);
      replyForUser(event.replyToken, userId, boundProfile, `系統狀態報告：\n目前試算表中待派報的公務訊息共有 【${pendingCount}】 筆。\n\n您可點選下方【預覽信件】先審核並挑選發布內容！`);
      return;
    }
    if (textLower === '!members' || textLower === '人員名冊' || textLower === '名冊') {
      replyForUser(event.replyToken, userId, boundProfile, getMemberDirectorySummary(teacherSheet));
      return;
    }
    if (textLower === '!test' || textLower === '測試ai' || textLower === '測試') {
      replyForUser(event.replyToken, userId, boundProfile, '正在連線測試 Gemini AI 模型中，請稍候約 1~3 秒...');
      notifyAdmin(testGeminiApi());
      return;
    }
  }

  // 6. 全體開放指令：【發布公告 / 發文】(!post)
  // 6a. 單行直接發文：例如「發文 明天段考改期... https://...」或「!post 內容」
  const inlinePostMatch = text.match(/^(?:!post|發文|發布公告|我要發文)[\s:：]+([\s\S]+)$/i);
  if (inlinePostMatch) {
    setUserPostMode(userId, false);
    const postContent = inlinePostMatch[1].trim();
    const replyMsg = handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, postContent, rawSheet, teacherSheet, boundProfile, isAdmin);
    replyForUser(event.replyToken, userId, boundProfile, replyMsg);
    return;
  }

  // 6b. 點擊按鈕或單獨輸入指令進入互動式發文模式
  if (textLower === '!post' || textLower === '發文' || textLower === '發布公告' || textLower === '我要發文') {
    setUserPostMode(userId, true);
    const postPrompt = `【進入發布公告模式】\n` +
                       `請直接輸入並傳送您要投稿到「半日 Mail 通報」的文章內容（可附上相關網址連結，亦支援上傳圖片或檔案附件）。\n\n` +
                       `• 若要直接一次完成，下次亦可直接輸入：\n  發文 您的公告內容...\n` +
                       `• 若不發文，請點擊下方【取消發文】或輸入「取消」。`;
    replyForUser(event.replyToken, userId, boundProfile, postPrompt);
    return;
  }

  // 6c. 已在發文模式中：接收任何文字作為公告內容（優先於 Email 正則判斷，避免公告內含聯絡信箱被誤判為改信箱）
  if (inPostMode) {
    setUserPostMode(userId, false);
    const replyMsg = handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, text, rawSheet, teacherSheet, boundProfile, isAdmin);
    replyForUser(event.replyToken, userId, boundProfile, replyMsg);
    return;
  }

  // 7. 收到 Email 格式輸入 (非發文模式下才處理初次綁定或修改舊信箱)
  const emailRegex = /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/;
  const emailMatch = text.match(emailRegex);
  if (emailMatch) {
    const newEmail = emailMatch[0].trim();

    if (boundProfile) {
      const oldEmail = boundProfile.email;
      teacherSheet.getRange(boundProfile.rowIndex, 2).setValue(newEmail);
      teacherSheet.getRange(boundProfile.rowIndex, 3).setValue(true);
      teacherSheet.getRange(boundProfile.rowIndex, 8).setValue(Utilities.formatDate(new Date(), 'GMT+8', 'yyyy-MM-dd HH:mm:ss'));

      notifyAdmin(`[同仁變更信箱] 【${boundProfile.name}】已將通知信箱更新！\n舊信箱：${oldEmail}\n新信箱：${newEmail}`);

      const successMsg = `【通知信箱已成功修改！】\n\n` +
                         `• 教師姓名：${boundProfile.name} 老師\n` +
                         `• 舊通知信箱：${oldEmail}\n` +
                         `• 新通知信箱 (已更新)：\n  ${newEmail}\n\n` +
                         `未來每日 12:00 與 16:00 的公務半日整理將準時寄送至您的「新信箱」！`;

      const updatedProfile = findTeacherProfileByUid(teacherSheet, userId);
      replyForUser(event.replyToken, userId, updatedProfile, successMsg);
      return;
    } else {
      let extractedName = text.replace(newEmail, '').replace(/綁定|修改信箱|修改email|老師|主任|組長|：|:/g, '').trim();
      if (!extractedName) extractedName = rawSenderName;

      const bindResult = bindTeacherProfile(teacherSheet, userId, rawSenderName, extractedName, newEmail);
      const updatedProfile = findTeacherProfileByUid(teacherSheet, userId);
      replyForUser(event.replyToken, userId, updatedProfile, bindResult);
      return;
    }
  }

  // 8. 非管理員嘗試執行管理員指令（放行 !menu / !help 顯示卡片選單）
  if (!isAdmin && textLower !== '!menu' && textLower !== '!help' &&
      (isAdminOnlyCmd || text.startsWith('!') || text.includes('狀態') || text.includes('派報') || text.includes('名冊'))) {
    replyForUser(event.replyToken, userId, boundProfile, '抱歉，此管理指令為系統管理員專屬權限。一般同仁開放使用「發布公告」、「預覽信件」與「身分綁定 / 修改Email」功能！');
    return;
  }

  sendAppropriateMenu(event.replyToken, userId, rawSenderName, boundProfile);
}

function resolvePostSenderAffiliation(teacherSheet, userId, rawSenderName, boundProfile) {
  const profile = boundProfile || (teacherSheet && userId ? findTeacherProfileByUid(teacherSheet, userId) : null);
  const displayName = (profile && profile.name) ? profile.name : rawSenderName;
  const rawDept = (profile && profile.department && profile.department !== '待確認處室' && profile.department !== '一般科別')
    ? profile.department
    : '';
  const tags = parseRoleTags(rawDept);
  const primaryDept = tags.length > 0 ? tags[0] : '';
  const officialSender = primaryDept ? `${primaryDept} (${displayName})` : displayName;

  return {
    displayName: displayName,
    department: primaryDept || '一般同仁投稿',
    officialSender: officialSender
  };
}

function handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, overrideText, rawSheet, teacherSheet, boundProfile, isAdmin) {
  const senderInfo = resolvePostSenderAffiliation(teacherSheet, userId, rawSenderName, boundProfile);
  const payload = extractMessagePayload(message, timestamp, overrideText);

  if (!payload.textContent) {
    return '無法讀取您傳送的公告內容或附件，請重新點擊【發布公告】後再試一次！';
  }

  const sessionGroupId = generateSessionGroupId(rawSheet, senderInfo.officialSender, timestamp);

  rawSheet.appendRow([
    message.id,
    timestamp,
    userId,
    senderInfo.displayName,
    senderInfo.department,
    senderInfo.officialSender,
    message.type,
    payload.textContent,
    payload.driveFileId,
    payload.driveFileUrl,
    sessionGroupId,
    false,
    'DIRECT_POST',
    'ALL'
  ]);
  clearReviewCache();

  const detectedUrls = extractUrlsFromText(payload.textContent);
  const urlNote = detectedUrls.length > 0
    ? `\n• 偵測到網址 (${detectedUrls.length} 個)：\n  ${detectedUrls.join('\n  ')}`
    : '';
  const snippet = payload.textContent.length > 60
    ? `${payload.textContent.substring(0, 60)}...`
    : payload.textContent;

  if (!isAdmin) {
    notifyAdmin(`[同仁私訊投稿通知]\n• 發布人：${senderInfo.officialSender}\n• 內容：${snippet}${urlNote}`);
  }

  return `【公告已成功收錄！】\n\n` +
         `• 發布身分：${senderInfo.officialSender}\n` +
         `• 收錄內容：${snippet}${urlNote}\n\n` +
         `本文章已排入下一次定時派報（每日 12:00 / 16:00），時間到將自動彙整寄出！\n` +
         `您可點擊下方【預覽信件】確認報告內容，或點擊【開啟LIFF發文】指定發送對象或修改內容。`;
}

// ==========================
// 6. 預覽系統與管理員審核核心
// ==========================
function getOrBuildReviewDigest(rawSheet) {
  const pendingRows = getPendingRows(rawSheet);
  if (pendingRows.length === 0) {
    return { pendingRows: [], items: [], summary: '' };
  }

  const cacheKey = 'ACTIVE_REVIEW_DIGEST';
  const idsKey = 'ACTIVE_REVIEW_IDS';
  const summaryKey = 'ACTIVE_REVIEW_SUMMARY';

  const currentPendingIds = pendingRows
    .map(r => `${r.rowIndex}:${r.messageId}:${r.content}:${r.targetAudience || 'ALL'}`)
    .join('|');
  const cachedJson = SCRIPT_PROPERTIES.getProperty(cacheKey);
  const cachedIds = SCRIPT_PROPERTIES.getProperty(idsKey);
  let previousState = [];

  if (cachedJson) {
    try {
      previousState = JSON.parse(cachedJson);
    } catch (e) { previousState = []; }
  }

  // 若待處理訊息內容與對象無異動且已有快取，沿用快取（保留管理員剔除設定並節省 API 額度）
  if (previousState.length > 0 && cachedIds === currentPendingIds) {
    return {
      pendingRows: pendingRows,
      items: previousState,
      summary: SCRIPT_PROPERTIES.getProperty(summaryKey) || '本半日公務通報'
    };
  }

  // 重新分析並整合網址與目標對象，同時保留管理員先前的剔除狀態
  const digestResult = analyzeAndSummarizeWithGemini(pendingRows);
  const rawItems = digestResult.items || [];

  const items = rawItems.map((item, idx) => {
    const existing = previousState.find(r => r.title === item.title);
    return {
      index: idx + 1,
      department: item.department || '學校行政處室',
      category: item.category || '公務通知',
      title: item.title,
      official_sender: item.official_sender || item.sender || '行政同仁',
      source_rows: item.source_rows || [],
      points: item.points || [],
      links: item.links || [],
      target_audience: normalizeTargetAudienceList(item.target_audience),
      included: existing ? existing.included : true
    };
  });

  const summary = digestResult.summary || '半日公務通報';
  SCRIPT_PROPERTIES.setProperty(cacheKey, JSON.stringify(items));
  SCRIPT_PROPERTIES.setProperty(summaryKey, summary);
  SCRIPT_PROPERTIES.setProperty(idsKey, currentPendingIds);

  return {
    pendingRows: pendingRows,
    items: items,
    summary: summary
  };
}

function buildPreviewMessage(rawSheet, isAdmin) {
  const reviewData = getOrBuildReviewDigest(rawSheet);
  if (reviewData.pendingRows.length === 0) {
    return '目前試算表中【無任何待處理新訊息】，暫無可預覽之信件內容。\n（您可點擊下方【發布公告】或【開啟LIFF發文】直接投稿文章到下一期報表！）';
  }
  if (!reviewData.items || reviewData.items.length === 0) {
    return '目前累積的訊息經 AI 判讀皆屬「召集人內部事項」，預計略過不寄信。';
  }

  return formatPreviewText(reviewData.items, reviewData.summary, isAdmin);
}

function formatPreviewText(items, summary, isAdmin) {
  let listStr = '';
  let activeCount = 0;

  items.forEach(it => {
    if (!isAdmin && !it.included) return;
    const statusIcon = it.included ? '[發送]' : '[剔除不發]';
    if (it.included) activeCount++;
    const audienceList = normalizeTargetAudienceList(it.target_audience);
    const audienceLine = !isAllAudience(audienceList)
      ? `\n    對象：指定發送【${audienceList.join('、')}】`
      : '';
    const linksPreview = (it.links && it.links.length > 0)
      ? `\n    網址：${it.links.map(l => l.url).join(' 、 ')}`
      : '';
    const senderInfo = (it.official_sender && it.department && it.official_sender.includes(it.department))
      ? it.official_sender
      : `${it.department} (${it.official_sender})`;
    listStr += `\n[${it.index}] ${isAdmin ? statusIcon + ' ' : ''}${it.title}\n` +
               `    單位：${senderInfo}${audienceLine}\n` +
               `    摘要：${(it.points[0] || '').substring(0, 35)}...${linksPreview}\n`;
  });

  if (activeCount === 0 && !isAdmin) {
    return '目前尚無預計對全體同仁發送的公告項目。';
  }

  const header = `【即將發出之半日通報預覽】\n` +
                 `本期總結：${summary}\n` +
                 `預計發送：${activeCount} / ${items.length} 則項目\n` +
                 `------------------------------------\n` +
                 `${listStr}\n` +
                 `------------------------------------\n`;

  if (isAdmin) {
    return header +
           `[如何選擇發送項目？]\n` +
           `• 輸入「剔除 1」可將第 1 項取消發送\n` +
           `• 輸入「保留 1」可重新納入發送\n\n` +
           `審核完成後，請點擊下方：\n` +
           `• 【試寄給我】：先寄一封到您信箱看版面\n` +
           `• 【確認寄出】：正式發信給指定老師！`;
  }

  return header +
         `以上公告預計於每日 12:00 / 16:00 自動整理派送至指定教師信箱。\n` +
         `如需修改已投稿訊息或調整發送對象，請點擊下方【開啟LIFF發文】！`;
}

function toggleReviewItem(index, action) {
  const cacheKey = 'ACTIVE_REVIEW_DIGEST';
  const cachedJson = SCRIPT_PROPERTIES.getProperty(cacheKey);
  if (!cachedJson) return '尚未建立預覽清單，請先點選【預覽信件】！';

  let items = JSON.parse(cachedJson);
  const target = items.find(it => it.index === index);
  if (!target) return `找不到編號為 [${index}] 的項目，目前共有 1 ~ ${items.length} 項。`;

  if (action.includes('剔除') || action.includes('exclude')) {
    target.included = false;
  } else if (action.includes('保留') || action.includes('include')) {
    target.included = true;
  } else {
    target.included = !target.included;
  }

  SCRIPT_PROPERTIES.setProperty(cacheKey, JSON.stringify(items));
  const summary = SCRIPT_PROPERTIES.getProperty('ACTIVE_REVIEW_SUMMARY') || '';

  return `已更新第 [${index}] 項狀態為：${target.included ? '[發送]' : '[剔除不發]'}\n\n` +
         formatPreviewText(items, summary, true);
}

function sendPreviewEmailToAdmin(rawSheet, adminEmail) {
  const reviewData = getOrBuildReviewDigest(rawSheet);
  if (reviewData.pendingRows.length === 0) return '目前試算表中無任何待處理新訊息！';

  const approvedItems = reviewData.items.filter(it => it.included);
  if (approvedItems.length === 0) {
    return '目前所有項目皆被設為「剔除」，無任何內容可寄送！請至少保留一項。';
  }

  const digestData = { summary: reviewData.summary, items: approvedItems };
  const attachments = collectAttachments(reviewData.pendingRows);
  const htmlBody = generateHtmlEmail('預覽', digestData, attachments.length);
  const plainText = generatePlainTextEmail('預覽', digestData, attachments.length);
  const subject = buildDigestSubject('預覽', approvedItems, '【預覽】');

  try {
    GmailApp.sendEmail(adminEmail, subject, plainText, {
      htmlBody: htmlBody,
      attachments: attachments,
      name: '校務通報秘書 (預覽)'
    });
    return `預覽信已成功發送至您的信箱：\n${adminEmail}\n\n請開啟手機 Gmail 查看排版，確認無誤後點擊【確認寄出】！`;
  } catch (err) {
    return `試寄失敗：${err.message}`;
  }
}

function clearReviewCache() {
  SCRIPT_PROPERTIES.deleteProperty('ACTIVE_REVIEW_DIGEST');
  SCRIPT_PROPERTIES.deleteProperty('ACTIVE_REVIEW_SUMMARY');
  SCRIPT_PROPERTIES.deleteProperty('ACTIVE_REVIEW_IDS');
}

function executeApprovedDigest(rawSheet, teacherSheet) {
  const reviewData = getOrBuildReviewDigest(rawSheet);
  if (reviewData.pendingRows.length === 0) {
    return '目前無待發送的新訊息。';
  }

  const approvedItems = reviewData.items.filter(it => it.included);
  if (approvedItems.length === 0) {
    return '所有項目皆已被管理員剔除或為召集人內部事項，本次不寄發信件。';
  }

  const activeTeachers = getTeacherRecipientsWithTags(teacherSheet);

  if (activeTeachers.length === 0) {
    return '派報中斷：Teacher_List 工作表中沒有啟用 (TRUE) 的教師 Email！';
  }

  try {
    const dispatchStats = sendTargetedDigests('即時', approvedItems, reviewData.pendingRows, activeTeachers, reviewData.summary);
    if (dispatchStats.totalRecipientsReached === 0) {
      return '派報完成提醒：沒有教師符合本次指定發送對象條件，未實際寄出信件。';
    }

    clearReviewCache();
    markRowsAsProcessed(rawSheet, reviewData.pendingRows, 'ADMIN_APPROVED_SENT');

    return `【派報完成！】已成功將 ${approvedItems.length} 則經您審核確認之公務通報精準發送給 ${dispatchStats.totalRecipientsReached} 位目標教師！（共寄出 ${dispatchStats.emailBatchesSent} 組分眾批次）`;
  } catch (e) {
    return `寄件失敗：${e.message}`;
  }
}

function getPendingRows(rawSheet) {
  const data = rawSheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const pendingRows = [];
  for (let r = 1; r < data.length; r++) {
    const isProcessed = data[r][11];
    if (isProcessed === false || isProcessed === 'FALSE') {
      pendingRows.push({
        rowIndex: r + 1,
        messageId: data[r][0],
        timestamp: data[r][1],
        userId: data[r][2],
        rawSender: data[r][3],
        department: data[r][4],
        sender: data[r][5] || data[r][3],
        type: data[r][6],
        content: data[r][7],
        fileId: data[r][8],
        fileUrl: data[r][9],
        groupId: data[r][10],
        sourceNote: data[r][12] === 'DIRECT_POST' ? '私訊投稿(必收錄)' : '群組訊息',
        targetAudience: (data[r][13] || 'ALL').toString().trim() || 'ALL'
      });
    }
  }
  return pendingRows;
}

function collectAttachments(rows) {
  const attachments = [];
  const processedFileIds = new Set();
  rows.forEach(row => {
    if (row.fileId && !processedFileIds.has(row.fileId)) {
      try {
        const file = DriveApp.getFileById(row.fileId);
        attachments.push(file.getAs(file.getMimeType()));
        processedFileIds.add(row.fileId);
      } catch (e) {
        console.warn('讀取附件失敗: ' + row.fileId, e);
      }
    }
  });
  return attachments;
}

// ==========================
// 7. 身分綁定核心資料庫處理函式
// ==========================
function findTeacherProfileByUid(sheet, userId) {
  if (!sheet || !userId) return null;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][5] === userId) {
      return {
        rowIndex: i + 1,
        name: data[i][0],
        email: data[i][1],
        isActive: (data[i][2] === true || data[i][2] === 'TRUE'),
        department: data[i][3] || '一般科別',
        notes: data[i][4],
        userId: data[i][5],
        displayName: data[i][6],
        boundAt: data[i][7]
      };
    }
  }
  return null;
}

function bindTeacherProfile(sheet, userId, displayName, nameInput, emailInput) {
  if (!sheet) return '系統尚未建立 Teacher_List 工作表，請聯繫管理員！';

  const data = sheet.getDataRange().getValues();
  let matchedRow = -1;
  let department = '';
  let officialName = nameInput;

  const cleanInputName = nameInput.replace(/\s+|老師/g, '').toLowerCase();

  for (let i = 1; i < data.length; i++) {
    const sheetName = String(data[i][0] || '').replace(/\s+|老師/g, '').toLowerCase();
    const sheetEmail = String(data[i][1] || '').trim().toLowerCase();
    const sheetUid = String(data[i][5] || '').trim();

    if ((sheetUid && sheetUid === userId) ||
        (cleanInputName && sheetName && (sheetName.includes(cleanInputName) || cleanInputName.includes(sheetName))) ||
        (sheetEmail && sheetEmail === emailInput.toLowerCase())) {
      matchedRow = i + 1;
      officialName = (data[i][0] && data[i][0] !== displayName) ? data[i][0] : nameInput;
      department = data[i][3] || '';
      break;
    }
  }

  const timeStr = Utilities.formatDate(new Date(), 'GMT+8', 'yyyy-MM-dd HH:mm:ss');

  if (matchedRow > 0) {
    sheet.getRange(matchedRow, 1).setValue(officialName);
    sheet.getRange(matchedRow, 2).setValue(emailInput);
    sheet.getRange(matchedRow, 3).setValue(true);
    sheet.getRange(matchedRow, 6).setValue(userId);
    sheet.getRange(matchedRow, 7).setValue(displayName);
    sheet.getRange(matchedRow, 8).setValue(timeStr);

    notifyAdmin(`[同仁身分綁定成功] 【${officialName}】已完成 LINE 綁定！\nEmail：${emailInput}\nLINE 暱稱：${displayName}`);

    return `【身分綁定成功！】\n\n` +
           `• 教師姓名：${officialName}\n` +
           `• 通知信箱：${emailInput}\n` +
           `• 科別/身分標籤：${department || '待設定'}\n` +
           `• 綁定 LINE 暱稱：${displayName}\n\n` +
           `系統已將您的 LINE 與教師通訊錄成功串接！\n` +
           `每日 12:00 與 16:00 的公務半日整理將準時寄送至您的 Email。\n\n` +
           `若未來欲更換信箱，隨時在此點選「修改Email」即可！`;
  } else {
    sheet.appendRow([
      nameInput,
      emailInput,
      true,
      '',
      '由LINE同仁自助綁定新增',
      userId,
      displayName,
      timeStr
    ]);

    notifyAdmin(`[新同仁自助註冊] 【${nameInput}】已登記至名冊！\nEmail：${emailInput}\nLINE 暱稱：${displayName}`);

    return `【註冊與綁定完成！】\n\n` +
           `• 教師姓名：${nameInput}\n` +
           `• 通知信箱：${emailInput}\n` +
           `• 綁定 LINE 暱稱：${displayName}\n\n` +
           `系統已為您在教師名冊中建立檔案並開啟通知！每日 12:00 與 16:00 派報將寄送至該信箱。`;
  }
}

function sendWelcomeAndBindingPrompt(replyToken, displayName, boundProfile, userId) {
  if (boundProfile) {
    const welcomeBackText = `您好 ${boundProfile.name} 老師！歡迎回到「校務通報秘書」！\n\n` +
                            `您目前已綁定通知信箱：\n${boundProfile.email}\n\n` +
                            `若需修改接收信箱，請直接點擊下方【修改Email】！`;
    replyForUser(replyToken, userId, boundProfile, welcomeBackText);
  } else {
    const welcomeText = `您好 ${displayName} 老師！歡迎加入「校務通報秘書」！\n\n` +
                        `本系統每日於 12:00 與 16:00 自動彙整召集人群組之重要行政公文、段考範圍與活動調移，派送至全體同仁信箱。\n\n` +
                        `[請先進行身分綁定]：\n` +
                        `請直接依照下方範例格式回覆您的「姓名」與「公務Email」：\n` +
                        `範例：綁定 王大明 daming@school.tp.edu.tw\n\n` +
                        `點擊下方「身分綁定」即可開始！`;
    replyForUser(replyToken, userId, boundProfile, welcomeText);
  }
}

// ==========================
// 8. 定時自動派報 (12:00 / 16:00 觸發)
// ==========================
function runDigest1200() {
  processAndSendDigest('中午 12:00');
}

function runDigest1600() {
  processAndSendDigest('下午 16:00');
}

function processAndSendDigest(timeSlotLabel) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  const digestSheet = ss.getSheetByName(SHEET_DIGEST);
  if (!rawSheet || !teacherSheet) return;

  const reviewData = getOrBuildReviewDigest(rawSheet);
  const pendingRows = reviewData.pendingRows;
  if (pendingRows.length === 0) {
    console.log(`[${timeSlotLabel}] 該時段完全無待處理新訊息，系統略過不寄信。`);
    return;
  }

  const approvedItems = reviewData.items.filter(it => it.included);
  const summary = reviewData.summary || '本半日公務通報';

  if (approvedItems.length === 0) {
    console.log(`[${timeSlotLabel}] 訊息皆屬召集人內部工作或已被管理員剔除，系統不寄信。`);
    clearReviewCache();
    markRowsAsProcessed(rawSheet, pendingRows, `${timeSlotLabel}_SKIPPED`);
    return;
  }

  const activeTeachers = getTeacherRecipientsWithTags(teacherSheet);

  if (activeTeachers.length === 0) {
    notifyAdmin('[警告] 派報中斷：Teacher_List 工作表中沒有啟用 (TRUE) 的教師 Email！');
    return;
  }

  try {
    const dispatchStats = sendTargetedDigests(timeSlotLabel, approvedItems, pendingRows, activeTeachers, summary);
    const totalAttachments = collectAttachments(pendingRows).length;

    if (digestSheet && dispatchStats.totalRecipientsReached > 0) {
      digestSheet.appendRow([
        `DIG-${Utilities.formatDate(new Date(), 'GMT+8', 'yyyyMMdd-HHmm')}`,
        new Date(),
        timeSlotLabel,
        approvedItems.map(it => it.department || it.category).join('、'),
        approvedItems[0].title,
        summary,
        totalAttachments,
        dispatchStats.totalRecipientsReached,
        'SUCCESS'
      ]);
    }

    clearReviewCache();
    notifyAdmin(`[派報完成] 已完成 [${timeSlotLabel}] 訊息派報，共發布 ${approvedItems.length} 則公務公告，精準寄給 ${dispatchStats.totalRecipientsReached} 位老師（共 ${dispatchStats.emailBatchesSent} 組對象）！`);
  } catch (e) {
    console.error('Gmail 寄送失敗: ' + e.message);
    notifyAdmin(`[錯誤] 寄發 Email 失敗：${e.message}`);
  }

  markRowsAsProcessed(rawSheet, pendingRows, `${timeSlotLabel}_SENT`);
}

// ==========================
// 9. Gemini API 智慧分類、網址擷取與單位身分發文
// ==========================
function extractUrlsFromText(text) {
  if (!text) return [];
  const regex = /https?:\/\/[A-Za-z0-9\-._~:/?#\[\]@!$&'()*+,;=%]+/gi;
  const matches = text.toString().match(regex) || [];
  const cleaned = matches.map(raw => {
    let url = raw.replace(/[.,;!?]+$/, '');
    if (url.endsWith(')') && !url.includes('(')) url = url.slice(0, -1);
    if (url.endsWith(']') && !url.includes('[')) url = url.slice(0, -1);
    return url;
  });
  return Array.from(new Set(cleaned.filter(u => /^https?:\/\/.+/i.test(u))));
}

function normalizeItemLinks(links) {
  if (!Array.isArray(links)) return [];
  const seen = new Set();
  const normalized = [];

  links.forEach(entry => {
    let rawUrl = '';
    let label = '';
    if (typeof entry === 'string') {
      rawUrl = entry;
    } else if (entry && typeof entry === 'object') {
      rawUrl = entry.url || entry.href || '';
      label = (entry.label || entry.title || '').toString().trim();
    }

    const parsedUrls = extractUrlsFromText(rawUrl);
    parsedUrls.forEach(u => {
      if (!seen.has(u)) {
        seen.add(u);
        normalized.push({
          label: label || '相關連結',
          url: u
        });
      }
    });
  });

  return normalized;
}

function isInternalConvenorText(text) {
  if (!text) return false;
  const excludeKeywords = ['僅召集人', '召集人開會', '請召集人簽到', '請召集人回覆私訊'];
  if (excludeKeywords.some(kw => text.includes(kw))) return true;
  return /召集人.{0,8}(?:內部|領題|領取試卷|繳交|催繳|審題表|開會)/.test(text);
}

function enrichDigestWithLinks(digestResult, rows) {
  if (!digestResult || !Array.isArray(digestResult.items)) return digestResult;

  const rowByIndex = {};
  const rowsByGroup = {};

  rows.forEach(r => {
    rowByIndex[r.rowIndex] = r;
    if (r.groupId) {
      if (!rowsByGroup[r.groupId]) rowsByGroup[r.groupId] = [];
      rowsByGroup[r.groupId].push(r);
    }
  });

  const claimedUrls = new Set();
  const claimedRowIndices = new Set();
  let hasAnySourceRows = false;

  // 第一輪：整合 Gemini 回傳 links、points 內含網址、source_rows 原始網址與發送對象標籤
  digestResult.items.forEach(item => {
    const linkList = normalizeItemLinks(item.links || []);
    const seenUrls = new Set(linkList.map(l => l.url));
    const collectedTargetTags = [];

    const addUrls = (urls, defaultLabel) => {
      urls.forEach(u => {
        if (!seenUrls.has(u)) {
          seenUrls.add(u);
          linkList.push({ label: defaultLabel, url: u });
        }
      });
    };

    if (Array.isArray(item.points)) {
      item.points.forEach(pt => addUrls(extractUrlsFromText(pt), '相關連結'));
    }

    if (Array.isArray(item.source_rows) && item.source_rows.length > 0) {
      hasAnySourceRows = true;
      item.source_rows.forEach(rid => {
        claimedRowIndices.add(rid);
        const srcRow = rowByIndex[rid];
        if (!srcRow) return;
        collectedTargetTags.push(...normalizeTargetAudienceList(srcRow.targetAudience));
        addUrls(extractUrlsFromText(srcRow.content), '公告附件連結');
        if (srcRow.groupId && rowsByGroup[srcRow.groupId]) {
          rowsByGroup[srcRow.groupId].forEach(gr => {
            claimedRowIndices.add(gr.rowIndex);
            addUrls(extractUrlsFromText(gr.content), '公告附件連結');
          });
        }
      });
    }

    if (collectedTargetTags.length > 0) {
      item.target_audience = normalizeTargetAudienceList(collectedTargetTags);
    } else {
      item.target_audience = normalizeTargetAudienceList(item.target_audience);
    }

    linkList.forEach(l => claimedUrls.add(l.url));
    item.links = linkList;
  });

  // 第二輪保底：若為「私訊投稿(必收錄)」或 Gemini 完全未回傳 source_rows 時，依發布者與處室自動補上非內部事項之漏網網址
  if (digestResult.items.length > 0) {
    rows.forEach(r => {
      if (claimedRowIndices.has(r.rowIndex)) return;
      const rowUrls = extractUrlsFromText(r.content);
      if (rowUrls.length === 0) return;

      const isForcedPost = (r.sourceNote === '私訊投稿(必收錄)');
      if (!isForcedPost) {
        if (hasAnySourceRows) return; // Gemini 已明確標記收錄列，未標記者視為已過濾之內部事項
        if (isInternalConvenorText(r.content)) return;
      }

      const missingUrls = rowUrls.filter(u => !claimedUrls.has(u));
      if (missingUrls.length === 0) return;

      let bestItem = null;
      let bestScore = -1;
      digestResult.items.forEach(item => {
        let score = 0;
        if (item.official_sender && r.sender && (item.official_sender === r.sender || item.official_sender.includes(r.rawSender || ''))) score += 4;
        if (item.department && r.department && item.department === r.department) score += 2;
        const itemText = `${item.title || ''} ${(item.points || []).join(' ')}`;
        if (itemText.includes('網址') || itemText.includes('連結') || itemText.includes('表單') || itemText.includes('網站')) score += 1;
        if (score > bestScore) {
          bestScore = score;
          bestItem = item;
        }
      });

      if (!bestItem || bestScore <= 0) {
        if (isForcedPost) {
          bestItem = digestResult.items[0];
        } else {
          return;
        }
      }

      const existingSet = new Set(bestItem.links.map(l => l.url));
      missingUrls.forEach(u => {
        if (!existingSet.has(u)) {
          existingSet.add(u);
          claimedUrls.add(u);
          bestItem.links.push({ label: '原訊息網址連結', url: u });
        }
      });
    });
  }

  return digestResult;
}

function analyzeAndSummarizeWithGemini(rows) {
  const apiKey = getActiveGeminiApiKey();
  if (!apiKey) return enrichDigestWithLinks(fallbackRuleFilter(rows), rows);

  const promptRows = rows.map(r => ({
    row_id: r.rowIndex,
    sender: r.sender,
    department: r.department || '未指定處室',
    type: r.type,
    source_mode: r.sourceNote || '群組訊息',
    target_audience: r.targetAudience || 'ALL',
    content: r.content,
    extracted_urls: extractUrlsFromText(r.content),
    time: Utilities.formatDate(new Date(r.timestamp), 'GMT+8', 'HH:mm')
  }));

  const promptText = `
你是一位專業的高中行政教務秘書。以下是學校「召集人群組」與「同仁透過機器人投稿」的訊息清單：
${JSON.stringify(promptRows)}

【重要任務與極簡手機預覽規範】：
1. 判斷每一則訊息「是否需要公告給全體老師」：
   - 需公告：全校時程、段考範圍與核對、公文更正、學務活動調課、榮譽榜、人事退休福利、健檢、校園環境清理等。
   - 若 source_mode 為「私訊投稿(必收錄)」，代表同仁主動透過 LINE Bot 視窗投稿的公告文章，務必收錄於 items 中不可剔除。
   - 【指定發送對象隔離】：若兩則訊息的 target_audience 不同（例如一則為 ALL，另一則為高一導師），「務必分開成獨立項目 (items)，絕對不可合併」，並於輸出項目中完整保留對應之 target_audience！
   - 僅限召集人內部事項【剔除不收錄】：例如催繳審題表、召集人會議領取試卷、私訊答覆等。
2. 【極簡高密度摘要原則（老師不點開信件即可直接預覽重點）】：
   - title：請用「【處室】簡短核心動作/主題」格式（例：【總務處】今日14:30整理導師室冰箱），務必精簡，去掉「公告」、「相關事宜」、「注意事項與時程」等冗贅尾字。
   - points：每則 1～3 點，每點盡量控制在 25 字以內，直接列出「時間、地點、對象、具體要求、截止期限」；絕不重複標題已出現的詞，嚴禁寫「請各位老師留意」、「煩請協助轉知」等客套廢話。
   - official_sender：若能辨識具體承辦人姓名請填入（如「林老師」）；若無具體姓名，直接填處室名稱即可，嚴禁填寫「學校行政」、「行政同仁」等無意義代稱。
   - summary：用 25 字以內簡述各則主題，禁止出現「今日召集人群組訊息包含 N 則...」、「提醒相關事宜」等 AI 套話。
3. 【處室單位名義連結】：
   - 若訊息發布者的文字未自帶單位名稱，請連結其後端對應的處室單位（如「教務處」、「學務處」、「總務處」、「人事室」）。
4. 【網址連結 100% 完整保留規範】（極重要！）：
   - 若訊息 content 或 extracted_urls 中包含任何 http/https 網址（如 Google 表單、報名連結、網站公文、Meet 連結），「絕不可省略或僅以文字代稱」。
   - 必須在該項目的 "source_rows" 填入對應的 row_id，並將所有完整網址放入 "links" 陣列（附上簡短清楚的 label 說明與完整 url）。
5. 請勿在輸出文字中使用會產生編碼衝突的特殊 Emoji 符號，保持純文字乾淨專業。
6. 輸出嚴格的 JSON 格式（不要包含 markdown 代碼區塊），結構如下：
{
  "summary": "25字內精簡主題總覽",
  "items": [
    {
      "department": "發布處室單位",
      "category": "教務與段考 | 學務與活動 | 人事公告 | 緊急更正 | 榮譽榜 | 行政公告",
      "title": "【處室】簡短明確之核心標題",
      "official_sender": "具體承辦人或處室名稱",
      "source_rows": [2],
      "target_audience": ["ALL"],
      "points": ["精簡重點1（含時地動作）", "精簡重點2"],
      "links": [
        { "label": "連結名稱（如：報名表單）", "url": "https://..." }
      ]
    }
  ]
}
`;

  const candidateModels = getCandidateModels();
  let lastError = null;

  for (let m = 0; m < candidateModels.length; m++) {
    const currentModel = candidateModels[m];
    try {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${currentModel}:generateContent?key=${apiKey}`;
      const payload = {
        contents: [{ parts: [{ text: promptText }] }],
        generationConfig: { responseMimeType: 'application/json' }
      };

      const response = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      const responseCode = response.getResponseCode();
      const contentText = response.getContentText();

      if (responseCode !== 200) {
        lastError = new Error(`HTTP ${responseCode}: ${contentText}`);
        continue;
      }

      const resJson = JSON.parse(contentText);
      const candidateText = resJson.candidates[0].content.parts[0].text;
      const parsed = JSON.parse(candidateText);
      return enrichDigestWithLinks(parsed, rows);
    } catch (err) {
      lastError = err;
    }
  }

  console.error('Gemini 呼叫失敗，改用備援規則: ' + (lastError ? lastError.message : ''));
  return enrichDigestWithLinks(fallbackRuleFilter(rows), rows);
}

function fallbackRuleFilter(rows) {
  const items = [];
  rows.forEach(r => {
    const isInternal = isInternalConvenorText(r.content);
    const isForced = (r.sourceNote === '私訊投稿(必收錄)');
    if ((isForced || !isInternal) && r.content && !r.content.startsWith('[附件:')) {
      const dept = r.department || '學校行政處室';
      const urls = extractUrlsFromText(r.content);
      items.push({
        department: dept,
        category: '一般通報',
        title: `【${dept}】${r.sender} 發布事項`,
        official_sender: r.sender,
        source_rows: [r.rowIndex],
        target_audience: normalizeTargetAudienceList(r.targetAudience),
        points: [r.content],
        links: urls.map((u, idx) => ({ label: urls.length > 1 ? `相關連結 ${idx + 1}` : '相關連結', url: u }))
      });
    }
  });
  return { summary: '本半日彙整之公告事項。', items: items };
}

// ==========================
// 10. 人員身分識別與群組發言自動對照（統一維護於 Teacher_List）
// ==========================
function registerOrUpdateMember(teacherSheet, userId, displayName, timestamp, messageHint) {
  if (!teacherSheet) return { department: '', title: '', officialSender: displayName };

  const data = teacherSheet.getDataRange().getValues();
  let foundRow = -1;
  let teacherName = '';
  let rawDept = '';
  let existingDispName = '';
  let existingNotes = '';

  const cleanDisp = (displayName && displayName !== '群組同仁')
    ? displayName.replace(/\s+|老師/g, '').toLowerCase()
    : '';

  for (let i = 1; i < data.length; i++) {
    const uid = String(data[i][5] || '').trim();
    const rowName = String(data[i][0] || '').trim();
    const cleanRowName = rowName.replace(/\s+|老師/g, '').toLowerCase();

    if ((uid && uid === userId) || (!uid && cleanDisp && cleanRowName && cleanDisp === cleanRowName)) {
      foundRow = i + 1;
      teacherName = rowName;
      rawDept = String(data[i][3] || '').trim();
      existingNotes = String(data[i][4] || '').trim();
      existingDispName = String(data[i][6] || '').trim();
      break;
    }
  }

  const timeStr = Utilities.formatDate(timestamp, 'GMT+8', 'yyyy-MM-dd HH:mm:ss');
  const snippet = (messageHint || '').toString().replace(/\s+/g, ' ').trim().substring(0, 30);

  if (foundRow > 0) {
    if (userId) teacherSheet.getRange(foundRow, 6).setValue(userId);
    if (displayName && (displayName !== '群組同仁' || !existingDispName)) {
      teacherSheet.getRange(foundRow, 7).setValue(displayName);
      if (!teacherName || teacherName === '群組同仁') {
        teacherSheet.getRange(foundRow, 1).setValue(displayName);
        teacherName = displayName;
      }
    }
    if (teacherName === '群組同仁' && snippet && existingNotes.indexOf('訊息線索') === -1) {
      teacherSheet.getRange(foundRow, 5).setValue(`由群組發言自動新增（待補姓名與Email）｜線索：${snippet}`);
    }
  } else {
    // 群組首次發言且尚未建立資料之人員：寫入 Teacher_List（接收通知暫為 FALSE，待管理員手動補填姓名、Email 與 D 欄身分）
    const noteText = snippet
      ? `由群組發言自動新增（待補Email與身分）｜線索：${snippet}`
      : '由群組發言自動新增（待補Email與身分）';
    teacherSheet.appendRow([
      displayName,
      '',
      false,
      '',
      noteText,
      userId,
      displayName,
      timeStr
    ]);
  }

  const cleanDept = (rawDept && rawDept !== '待確認處室' && rawDept !== '一般科別') ? rawDept : '';
  const tags = parseRoleTags(cleanDept);
  const primaryDept = tags.length > 0 ? tags[0] : '';
  const nameToShow = (teacherName && teacherName !== '群組同仁') ? teacherName : displayName;
  const finalSender = primaryDept ? `${primaryDept} (${nameToShow})` : nameToShow;

  return {
    department: primaryDept,
    title: cleanDept,
    officialSender: finalSender
  };
}

function getMemberDirectorySummary(teacherSheet) {
  if (!teacherSheet) return '尚未建立 Teacher_List 工作表。';
  const data = teacherSheet.getDataRange().getValues();
  if (data.length <= 1) return '目前 Teacher_List 中尚未有任何人員資料。';

  let total = 0;
  let unsetDeptCount = 0;
  let boundCount = 0;
  let listStr = '';

  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim() || String(data[i][6] || '').trim() || '未知名稱';
    const email = String(data[i][1] || '').trim();
    const dept = String(data[i][3] || '').trim();
    const uid = String(data[i][5] || '').trim();
    if (!name && !email && !uid) continue;

    total++;
    if (!dept) unsetDeptCount++;
    if (uid) boundCount++;
    if (total <= 30) {
      listStr += `• ${name}｜${dept || '[未設身分]'}｜${uid ? '已綁LINE' : '未綁LINE'}\n`;
    }
  }

  const moreNote = total > 30 ? `\n（僅顯示前 30 位，共 ${total} 位）` : '';
  return `【全校教師與群組人員名冊 (Teacher_List)】\n` +
         `總計 ${total} 位（已綁定 LINE：${boundCount} 位；待設定 D 欄身分：${unsetDeptCount} 位）：\n\n` +
         `${listStr}${moreNote}\n\n` +
         `提示：可直接在試算表「Teacher_List」D 欄填寫身分標籤（如：自然科、高一導師），或使用試算表選單「校務通報管理 > 教師身分標籤編輯器」！`;
}

// ==========================
// 11. 權限隔離選單與 Quick Reply
// ==========================
function getQuickReplyForUser(userId, boundProfile) {
  const isAdmin = isUserAdmin(userId);
  const inPostMode = isUserInPostMode(userId);

  if (inPostMode) {
    return {
      items: [
        { type: 'action', action: { type: 'message', label: '取消發文', text: '!cancel' } },
        { type: 'action', action: { type: 'message', label: '預覽信件', text: '!preview' } },
        { type: 'action', action: { type: 'message', label: '我的ID', text: '!id' } }
      ]
    };
  }

  const bindLabel = boundProfile ? '修改Email' : '身分綁定';
  const bindText = boundProfile ? '修改Email' : '身分綁定';
  const liffUrl = buildLiffPortalUrl(userId, 'post');
  const liffBtn = liffUrl
    ? [{ type: 'action', action: { type: 'uri', label: '開啟LIFF發文', uri: liffUrl } }]
    : [];
  const inboxUrl = buildInboxLiffUrl();
  const inboxBtn = inboxUrl
    ? [{ type: 'action', action: { type: 'uri', label: '上傳文件', uri: inboxUrl } }]
    : [];
  const checkinUrl = buildCheckInLiffUrl();
  const checkinBtn = checkinUrl
    ? [{ type: 'action', action: { type: 'uri', label: '會議簽到', uri: checkinUrl } }]
    : [];

  if (isAdmin) {
    return {
      items: [
        ...liffBtn,
        ...inboxBtn,
        ...checkinBtn,
        { type: 'action', action: { type: 'message', label: '發布公告', text: '!post' } },
        { type: 'action', action: { type: 'message', label: '預覽信件', text: '!preview' } },
        { type: 'action', action: { type: 'message', label: '試寄給我', text: '!testmail' } },
        { type: 'action', action: { type: 'message', label: '確認寄出', text: '!confirm' } },
        { type: 'action', action: { type: 'message', label: '巡查缺交', text: '!missing' } },
        { type: 'action', action: { type: 'message', label: '查詢狀態', text: '!status' } },
        { type: 'action', action: { type: 'message', label: '人員名冊', text: '!members' } },
        { type: 'action', action: { type: 'message', label: bindLabel, text: bindText } },
        { type: 'action', action: { type: 'message', label: '我的ID', text: '!id' } }
      ]
    };
  } else {
    return {
      items: [
        ...liffBtn,
        ...inboxBtn,
        ...checkinBtn,
        { type: 'action', action: { type: 'message', label: '發布公告', text: '!post' } },
        { type: 'action', action: { type: 'message', label: '預覽信件', text: '!preview' } },
        { type: 'action', action: { type: 'message', label: bindLabel, text: bindText } },
        { type: 'action', action: { type: 'message', label: '我的ID', text: '!id' } }
      ]
    };
  }
}

function replyForUser(replyToken, userId, boundProfile, text) {
  if (!LINE_CHANNEL_ACCESS_TOKEN || !replyToken) return;
  try {
    const url = 'https://api.line.me/v2/bot/message/reply';
    UrlFetchApp.fetch(url, {
      method: 'post',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${LINE_CHANNEL_ACCESS_TOKEN}`
      },
      payload: JSON.stringify({
        replyToken: replyToken,
        messages: [{
          type: 'text',
          text: text,
          quickReply: getQuickReplyForUser(userId, boundProfile)
        }]
      }),
      muteHttpExceptions: true
    });
  } catch (e) {
    console.error('replyForUser 失敗: ' + e.message);
  }
}

function replyFlexForUser(replyToken, userId, boundProfile, flexMessage) {
  if (!LINE_CHANNEL_ACCESS_TOKEN || !replyToken || !flexMessage) return;
  try {
    const url = 'https://api.line.me/v2/bot/message/reply';
    const messagePayload = Object.assign({}, flexMessage, {
      quickReply: getQuickReplyForUser(userId, boundProfile)
    });
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${LINE_CHANNEL_ACCESS_TOKEN}`
      },
      payload: JSON.stringify({
        replyToken: replyToken,
        messages: [messagePayload]
      }),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      console.error('replyFlexForUser HTTP ' + res.getResponseCode() + ': ' + res.getContentText());
    }
  } catch (e) {
    console.error('replyFlexForUser 失敗: ' + e.message);
  }
}

function buildLiffCardMenuFlex(userId, rawSenderName, boundProfile, isAdmin) {
  const liffUrl = buildLiffPortalUrl(userId, 'post');
  const inboxUrl = buildInboxLiffUrl();
  const checkinUrl = buildCheckInLiffUrl();
  const displayName = boundProfile ? `${boundProfile.name} 老師` : `${rawSenderName || '同仁'} 老師`;
  const bindBtnLabel = boundProfile ? '修改通知信箱' : '立即身分綁定';
  const bindBtnText = boundProfile ? '修改Email' : '身分綁定';
  const statusLine = boundProfile
    ? `已綁定｜${boundProfile.department || '一般科別'}`
    : '尚未綁定 Email，建議先完成綁定';

  const bubbles = [];

  // 卡片 1：校務發文幫手（發文 LIFF）
  if (liffUrl && /^https:\/\//.test(liffUrl)) {
    bubbles.push({
      type: 'bubble',
      size: 'kilo',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#1E3A5F',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '📢 校務發文幫手', color: '#FFFFFF', weight: 'bold', size: 'lg' },
          { type: 'text', text: '公告投稿・對象篩選・預覽修改', color: '#CBD5E1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: `您好，${displayName}`, weight: 'bold', size: 'sm', color: '#0F172A' },
          { type: 'text', text: statusLine, size: 'xs', color: boundProfile ? '#0F766E' : '#B45309', wrap: true },
          { type: 'separator', margin: 'sm' },
          {
            type: 'text',
            text: '透過網頁介面發布公務公告、指定接收群組，自動納入 12:00 / 16:00 半日摘要派報。',
            size: 'xs',
            color: '#475569',
            wrap: true,
            margin: 'sm'
          }
        ]
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '12px',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#2563EB',
            height: 'sm',
            action: { type: 'uri', label: '開啟發文工作台', uri: liffUrl }
          },
          {
            type: 'button',
            style: 'secondary',
            height: 'sm',
            action: { type: 'message', label: '預覽下次派報', text: '!preview' }
          }
        ]
      }
    });
  }

  // 卡片 2：教師文件收件（收件 LIFF）
  if (inboxUrl && /^https:\/\//.test(inboxUrl)) {
    bubbles.push({
      type: 'bubble',
      size: 'kilo',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#143E30',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '📁 教師文件收件', color: '#FFFFFF', weight: 'bold', size: 'lg' },
          { type: 'text', text: '多科分流・雲端歸檔・即時收據', color: '#D1FAE5', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '各科作業與檔案繳交', weight: 'bold', size: 'sm', color: '#172F26' },
          { type: 'text', text: '支援 Word / Excel / PDF / 圖片', size: 'xs', color: '#135A40' },
          { type: 'separator', margin: 'sm' },
          {
            type: 'text',
            text: '選擇所屬科別項目並上傳檔案，系統自動存入對應科別雲端資料夾並回傳收據。',
            size: 'xs',
            color: '#475569',
            wrap: true,
            margin: 'sm'
          }
        ]
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '12px',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#135A40',
            height: 'sm',
            action: { type: 'uri', label: '開啟收件上傳', uri: inboxUrl }
          },
          {
            type: 'button',
            style: 'secondary',
            height: 'sm',
            action: { type: 'message', label: bindBtnLabel, text: bindBtnText }
          }
        ]
      }
    });
  }

  // 卡片 3：會議簽到系統（簽到 LIFF）
  if (checkinUrl && /^https:\/\//.test(checkinUrl)) {
    bubbles.push({
      type: 'bubble',
      size: 'kilo',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#0F766E',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '📍 會議簽到系統', color: '#FFFFFF', weight: 'bold', size: 'lg' },
          { type: 'text', text: 'GPS 自動簽到・QR 掃碼・獨立報表', color: '#CCFBF1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '四合一智慧會議簽到', weight: 'bold', size: 'sm', color: '#134E4A' },
          { type: 'text', text: '共用 Teacher_List，簽到權限獨立管理', size: 'xs', color: '#0F766E', wrap: true },
          { type: 'separator', margin: 'sm' },
          {
            type: 'text',
            text: '支援 GPS 自動定位、QR Code 掃描、雙備援與雙重驗證；簽到管理員可查詢概況、未到名單與報表。',
            size: 'xs',
            color: '#475569',
            wrap: true,
            margin: 'sm'
          }
        ]
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '12px',
        contents: [
          {
            type: 'button',
            style: 'primary',
            color: '#0D9488',
            height: 'sm',
            action: { type: 'uri', label: '開啟簽到頁面', uri: checkinUrl }
          },
          {
            type: 'button',
            style: 'secondary',
            height: 'sm',
            action: { type: 'message', label: '簽到指令 / 查詢', text: '會議簽到' }
          }
        ]
      }
    });
  }

  // 卡片 4（管理員專屬）：管理員審核控制台
  if (isAdmin) {
    bubbles.push({
      type: 'bubble',
      size: 'kilo',
      header: {
        type: 'box',
        layout: 'vertical',
        backgroundColor: '#334155',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '⚙️ 管理員控制台', color: '#FFFFFF', weight: 'bold', size: 'lg' },
          { type: 'text', text: '派報審核・狀態查詢・名冊管理', color: '#CBD5E1', size: 'xs', margin: 'xs' }
        ]
      },
      body: {
        type: 'box',
        layout: 'vertical',
        spacing: 'sm',
        paddingAll: '16px',
        contents: [
          { type: 'text', text: '管理員快捷操作', weight: 'bold', size: 'sm', color: '#0F172A' },
          {
            type: 'text',
            text: '可查詢目前累積待派報筆數、試寄預覽版面給自己，或立即正式寄出給目標教師。',
            size: 'xs',
            color: '#475569',
            wrap: true,
            margin: 'sm'
          }
        ]
      },
      footer: {
        type: 'box',
        layout: 'vertical',
        spacing: 'xs',
        paddingAll: '12px',
        contents: [
          {
            type: 'button',
            style: 'secondary',
            height: 'sm',
            action: { type: 'message', label: '查詢待派報狀態', text: '!status' }
          },
          {
            type: 'button',
            style: 'secondary',
            height: 'sm',
            action: { type: 'message', label: '試寄給我預覽', text: '!testmail' }
          },
          {
            type: 'button',
            style: 'primary',
            color: '#0F172A',
            height: 'sm',
            action: { type: 'message', label: '確認正式寄出', text: '!confirm' }
          }
        ]
      }
    });
  }

  if (bubbles.length === 0) return null;

  return {
    type: 'flex',
    altText: '校務通報・教師收件・會議簽到選單（請於手機開啟查看）',
    contents: bubbles.length === 1
      ? bubbles[0]
      : { type: 'carousel', contents: bubbles }
  };
}

function sendAppropriateMenu(replyToken, userId, rawSenderName, boundProfile) {
  const isAdmin = isUserAdmin(userId);
  const cardMenu = buildLiffCardMenuFlex(userId, rawSenderName, boundProfile, isAdmin);
  if (cardMenu) {
    replyFlexForUser(replyToken, userId, boundProfile, cardMenu);
    return;
  }

  const liffUrl = buildLiffPortalUrl(userId, 'post');
  const liffLine = liffUrl ? `\n• 開啟 LIFF 發文預覽工作台：\n  ${liffUrl}\n` : '';
  const inboxUrl = buildInboxLiffUrl();
  const inboxLine = inboxUrl ? `\n• 上傳文件（多科收件 LIFF）：\n  ${inboxUrl}\n` : '';
  const checkinUrl = buildCheckInLiffUrl();
  const checkinLine = checkinUrl ? `\n• 會議簽到（GPS / QR LIFF）：\n  ${checkinUrl}\n` : '';

  if (isAdmin) {
    const adminMenuText = `【召集人通報秘書・管理員審核控制台】\n` +
                          `您好 管理員！您可以透過 LIFF 工作台或指令操作：\n` +
                          `${liffLine}${inboxLine}${checkinLine}\n` +
                          `${inboxUrl ? '• 上傳文件 (!upload)：開啟收件 LIFF 上傳各科文件\n' : ''}` +
                          `${checkinUrl ? '• 會議簽到：開啟 GPS/QR 簽到或進入簽到管理查詢\n' : ''}` +
                          `• 發布公告 (!post)：透過對話框投稿文章進入下次派報\n` +
                          `• 預覽信件 (!preview)：查看即將發出之公告清單並選擇項目\n` +
                          `• 試寄給我 (!testmail)：將挑選好的內容先寄給您看版面\n` +
                          `• 確認寄出 (!confirm)：確認無誤後，正式群發給目標老師\n` +
                          `• 狀態查詢 (!status)：查看目前待派報訊息筆數\n` +
                          `• 人員名冊 (!members)：查看群組發言人處室設定\n` +
                          `${boundProfile ? '• 修改Email：變更您的個人接收信箱' : '• 身分綁定：綁定您的個人教師資料'}\n` +
                          `• 我的ID (!id)：查詢您的 33 碼 LINE User ID`;

    replyForUser(replyToken, userId, boundProfile, adminMenuText);
  } else {
    let teacherMenuText = '';
    if (boundProfile) {
      teacherMenuText = `【校務通報秘書・同仁專區】\n` +
                        `您好 ${boundProfile.name} 老師！\n\n` +
                        `您目前已完成身分綁定：\n` +
                        `• 通知信箱：${boundProfile.email}\n` +
                        `• 所屬處室：${boundProfile.department}\n` +
                        `${liffLine}${inboxLine}${checkinLine}\n` +
                        `【開放使用功能】：\n` +
                        `• 開啟LIFF發文：網頁介面發文、指定接收對象、預覽與修改\n` +
                        `${inboxUrl ? '• 上傳文件 (!upload)：開啟收件 LIFF 上傳各科文件\n' : ''}` +
                        `${checkinUrl ? '• 會議簽到：開啟 GPS/QR 簽到或傳送位置簽到\n' : ''}` +
                        `• 發布公告 (!post)：在對話框快速投稿文章/網址\n` +
                        `• 預覽信件 (!preview)：即時預覽下一班報表預計發送內容\n` +
                        `• 修改Email：更換您的公務通知接收信箱\n` +
                        `• 我的ID (!id)：查詢個人 LINE User ID`;
    } else {
      teacherMenuText = `【校務通報秘書・同仁專區】\n` +
                        `您好 ${rawSenderName} 老師！\n\n` +
                        `本機器人整理「召集人群組」及「同仁投稿」之公務通知，於每日 12:00 / 16:00 精準派送至目標同仁信箱。\n` +
                        `${liffLine}${inboxLine}${checkinLine}\n` +
                        `• 點擊【開啟LIFF發文】可使用視覺化發文與指定對象功能\n` +
                        `${inboxUrl ? '• 點擊【上傳文件】可開啟收件 LIFF 上傳各科文件\n' : ''}` +
                        `${checkinUrl ? '• 點擊【會議簽到】可開啟 GPS/QR 簽到頁面\n' : ''}` +
                        `• 點擊【發布公告】或【預覽信件】可快速操作\n` +
                        `• 點擊【身分綁定】可綁定您的教師姓名與通知信箱！`;
    }

    replyForUser(replyToken, userId, boundProfile, teacherMenuText);
  }
}

// ==========================
// 12. 輔助函式 (Drive存檔、LINE Reply、純文字與 HTML 電子郵件產生)
// ==========================

function formatTextWithLinksHtml(text) {
  if (!text) return '';
  const regex = /(https?:\/\/[A-Za-z0-9\-._~:/?#\[\]@!$&'()*+,;=%]+)/gi;
  const parts = text.toString().split(regex);
  return parts.map((part, idx) => {
    if (idx % 2 === 1 && /^https?:\/\//i.test(part)) {
      let cleanUrl = part.replace(/[.,;!?]+$/, '');
      if (cleanUrl.endsWith(')') && !cleanUrl.includes('(')) cleanUrl = cleanUrl.slice(0, -1);
      if (cleanUrl.endsWith(']') && !cleanUrl.includes('[')) cleanUrl = cleanUrl.slice(0, -1);
      const trailing = part.slice(cleanUrl.length);
      const safeUrl = escapeHtml(cleanUrl);
      return `<a href="${safeUrl}" target="_blank" rel="noopener noreferrer" style="color: #2563eb; text-decoration: underline; word-break: break-all;">${safeUrl}</a>${escapeHtml(trailing)}`;
    }
    return escapeHtml(part);
  }).join('');
}

function isGenericSender(senderName, department) {
  if (!senderName) return true;
  const trimmed = senderName.toString().trim();
  const deptTrimmed = (department || '').toString().trim();
  if (!trimmed || trimmed === deptTrimmed) return true;
  const genericList = ['學校行政', '學校行政處室', '行政同仁', '未指定處室', '一般同仁投稿', '群組同仁'];
  return genericList.includes(trimmed);
}

function formatCardTitle(item) {
  let title = (item.title || '').toString().trim();
  const dept = (item.department || '').toString().trim();
  if (!title.startsWith('【') && dept && !['學校行政處室', '學校行政', '未指定處室'].includes(dept)) {
    title = `【${dept}】${title}`;
  }
  return title;
}

function buildDigestSubject(timeSlotLabel, items, prefixTag) {
  const dateStr = Utilities.formatDate(new Date(), 'GMT+8', 'MM/dd');
  let slotShort = (timeSlotLabel || '').toString().trim();
  if (slotShort.includes('12:00')) slotShort = '午';
  else if (slotShort.includes('16:00')) slotShort = '下午';

  const topicParts = (items || []).slice(0, 2).map(it => {
    const cleanTitle = (it.title || '').replace(/^【[^】]+】\s*/, '').trim();
    const deptPrefix = it.department && !['學校行政處室', '學校行政', '一般同仁投稿', '未指定處室'].includes(it.department)
      ? `${it.department}：`
      : '';
    const combined = `${deptPrefix}${cleanTitle}`;
    return combined.length > 18 ? `${combined.substring(0, 18)}…` : combined;
  });

  const topicsText = topicParts.length > 0 ? topicParts.join('；') : '無新公告';
  const countNote = (items && items.length > 1) ? ` (共${items.length}則)` : '';
  const prefix = prefixTag ? `${prefixTag}` : '';
  return `${prefix}[${dateStr} ${slotShort}] ${topicsText}${countNote}`;
}

/**
 * 徹底解決「問號亂碼」與「手機預覽冗字過多」：
 * 去除重複 Preheader / 廢話摘要盒 / 冗贅標籤，讓手機預覽前 10 行直接呈現編號重點與連結，免點開即可閱讀
 */
function generateHtmlEmail(timeSlotLabel, digest, attachmentCount) {
  const items = digest.items || [];
  const attCount = typeof attachmentCount === 'number' ? attachmentCount : 0;
  const dateStr = Utilities.formatDate(new Date(), 'GMT+8', 'MM/dd');

  let slotDisplay = (timeSlotLabel || '').toString().trim();
  if (slotDisplay === '中午 12:00') slotDisplay = '午';
  else if (slotDisplay === '下午 16:00') slotDisplay = '下午';

  let cardsHtml = '';
  items.forEach((item, idx) => {
    let listHtml = '';
    (item.points || []).forEach(pt => {
      listHtml += `<li style="margin-bottom: 5px; color: #1e293b; line-height: 1.55;">${formatTextWithLinksHtml(pt)}</li>`;
    });

    const normalizedLinks = normalizeItemLinks(item.links || []);
    let linksHtml = '';
    if (normalizedLinks.length > 0) {
      const linkItemsHtml = normalizedLinks.map(lk => {
        const safeHref = escapeHtml(lk.url);
        const safeLabel = escapeHtml(lk.label || '相關連結');
        return `<div style="margin-top: 4px; font-size: 13px; line-height: 1.45; word-break: break-all;">` +
               `<strong style="color: #1e40af;">${safeLabel}：</strong>` +
               `<a href="${safeHref}" target="_blank" rel="noopener noreferrer" style="color: #2563eb; text-decoration: underline;">${safeHref}</a>` +
               `</div>`;
      }).join('');
      linksHtml = `<div style="margin-top: 8px; padding: 8px 10px; background-color: #f8fafc; border-radius: 4px; border: 1px solid #e2e8f0;">${linkItemsHtml}</div>`;
    }

    const displayTitle = formatCardTitle(item);
    const audienceList = normalizeTargetAudienceList(item.target_audience);
    const targetBadgeHtml = !isAllAudience(audienceList)
      ? `<div style="font-size: 12px; color: #0369a1; margin-bottom: 4px; font-weight: bold;">指定對象：${escapeHtml(audienceList.join('、'))}</div>`
      : '';
    const showSender = !isGenericSender(item.official_sender, item.department);
    const senderSublineHtml = showSender
      ? `<div style="font-size: 12px; color: #64748b; margin-bottom: 6px;">發布：${escapeHtml(item.official_sender)}</div>`
      : '';

    cardsHtml += `
      <div style="background-color: #ffffff; border: 1px solid #cbd5e1; border-left: 4px solid #1e40af; border-radius: 6px; padding: 14px 16px; margin-bottom: 14px;">
        <div style="font-size: 16px; font-weight: bold; color: #0f172a; line-height: 1.4; margin-bottom: 6px;">
          <span style="color: #1e40af;">${idx + 1}.</span> ${escapeHtml(displayTitle)}
        </div>
        ${targetBadgeHtml}
        ${senderSublineHtml}
        <ul style="margin: 0; padding-left: 18px; font-size: 14px;">
          ${listHtml}
        </ul>
        ${linksHtml}
      </div>
    `;
  });

  const attachmentFooterHtml = attCount > 0
    ? `<div style="margin-top: 12px; padding: 10px 12px; background-color: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; font-size: 12px; color: #1e40af; text-align: center;">夾帶 ${attCount} 個檔案附件，請於信件下方開啟下載</div>`
    : '';

  return `<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta http-equiv="Content-Type" content="text/html; charset=UTF-8">
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>校務通報</title>
</head>
<body style="margin: 0; padding: 12px; background-color: #f1f5f9; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, 'Microsoft JhengHei', sans-serif; color: #1e293b; -webkit-font-smoothing: antialiased;">
  <div style="max-width: 680px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; overflow: hidden; border: 1px solid #e2e8f0;">
    <div style="background-color: #1e3a8a; color: #ffffff; padding: 12px 16px; font-size: 14px; font-weight: bold;">
      校務通報 ｜ ${escapeHtml(dateStr)} ${escapeHtml(slotDisplay)} (共 ${items.length} 則)
    </div>

    <div style="padding: 16px;">
      ${cardsHtml}
      ${attachmentFooterHtml}
      <div style="margin-top: 12px; text-align: center; font-size: 11px; color: #94a3b8;">
        召集人通報秘書自動發送
      </div>
    </div>
  </div>
</body>
</html>`;
}

/**
 * 極簡純文字版本（確保只抓純文字預覽的收信軟體第一行就顯示實質重點與網址）
 */
function generatePlainTextEmail(timeSlotLabel, digest, attachmentCount) {
  const items = digest.items || [];
  const attCount = typeof attachmentCount === 'number' ? attachmentCount : 0;
  let plain = '';

  items.forEach((item, idx) => {
    const displayTitle = formatCardTitle(item);
    plain += `${idx + 1}. ${displayTitle}\n`;
    const audienceList = normalizeTargetAudienceList(item.target_audience);
    if (!isAllAudience(audienceList)) {
      plain += `指定對象：${audienceList.join('、')}\n`;
    }
    if (!isGenericSender(item.official_sender, item.department)) {
      plain += `發布：${item.official_sender}\n`;
    }
    (item.points || []).forEach(pt => {
      plain += `• ${pt}\n`;
    });
    const normalizedLinks = normalizeItemLinks(item.links || []);
    normalizedLinks.forEach(lk => {
      plain += `• ${lk.label}：${lk.url}\n`;
    });
    plain += '\n';
  });

  if (attCount > 0) {
    plain += `[夾帶 ${attCount} 個附件，請於下方開啟下載]\n`;
  }
  plain += `— ${timeSlotLabel} 校務通報秘書`;

  return plain.trim();
}

function escapeHtml(text) {
  if (!text) return '';
  return text.toString()
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function saveLineContentToDrive(messageId, fileName) {
  try {
    const url = `https://api-data.line.me/v2/bot/message/${messageId}/content`;
    const response = UrlFetchApp.fetch(url, {
      headers: { 'Authorization': `Bearer ${LINE_CHANNEL_ACCESS_TOKEN}` }
    });
    const blob = response.getBlob().setName(fileName);
    const folder = DRIVE_FOLDER_ID ? DriveApp.getFolderById(DRIVE_FOLDER_ID) : DriveApp.getRootFolder();
    return folder.createFile(blob);
  } catch (e) {
    console.error('下載 LINE 內容至 Drive 失敗: ' + e.message);
    return null;
  }
}

function notifyAdmin(message) {
  if (!ADMIN_USER_ID || !LINE_CHANNEL_ACCESS_TOKEN) return;
  try {
    const url = 'https://api.line.me/v2/bot/message/push';
    UrlFetchApp.fetch(url, {
      method: 'post',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${LINE_CHANNEL_ACCESS_TOKEN}`
      },
      payload: JSON.stringify({
        to: ADMIN_USER_ID,
        messages: [{
          type: 'text',
          text: message
        }]
      }),
      muteHttpExceptions: true
    });
  } catch (e) {
    console.error('管理員通知失敗: ' + e.message);
  }
}

function getUserDisplayName(source) {
  if (!source || !source.userId || !LINE_CHANNEL_ACCESS_TOKEN) return '群組同仁';

  // 未加好友的群組發言人需優先使用 Group / Room Member Profile API 才能取得暱稱
  const urlsToTry = [];
  if (source.type === 'group' && source.groupId) {
    urlsToTry.push(`https://api.line.me/v2/bot/group/${source.groupId}/member/${source.userId}`);
  } else if (source.type === 'room' && source.roomId) {
    urlsToTry.push(`https://api.line.me/v2/bot/room/${source.roomId}/member/${source.userId}`);
  }
  urlsToTry.push(`https://api.line.me/v2/bot/profile/${source.userId}`);

  for (let i = 0; i < urlsToTry.length; i++) {
    try {
      const res = UrlFetchApp.fetch(urlsToTry[i], {
        headers: { 'Authorization': `Bearer ${LINE_CHANNEL_ACCESS_TOKEN}` },
        muteHttpExceptions: true
      });
      if (res.getResponseCode() === 200) {
        const data = JSON.parse(res.getContentText());
        if (data && data.displayName) return data.displayName;
      }
    } catch (e) {
      // 繼續嘗試下一個端點或回退預設稱謂
    }
  }
  return '群組同仁';
}

function generateSessionGroupId(sheet, senderName, timestamp) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return Utilities.getUuid();

  const lastSender = sheet.getRange(lastRow, 6).getValue();
  const lastTime = new Date(sheet.getRange(lastRow, 2).getValue());
  const diffMinutes = (timestamp - lastTime) / (1000 * 60);

  if (lastSender === senderName && diffMinutes <= 2) {
    return sheet.getRange(lastRow, 11).getValue();
  }
  return Utilities.getUuid();
}

function getTeacherEmailList(sheet) {
  const values = sheet.getDataRange().getValues();
  const emails = [];
  for (let i = 1; i < values.length; i++) {
    const email = values[i][1];
    const enabled = values[i][2];
    if (email && (enabled === true || enabled === 'TRUE' || enabled === '')) {
      emails.push(email.toString().trim());
    }
  }
  return emails;
}

function getPendingMessageCount(sheet) {
  const data = sheet.getDataRange().getValues();
  let count = 0;
  for (let r = 1; r < data.length; r++) {
    if (data[r][11] === false || data[r][11] === 'FALSE') count++;
  }
  return count;
}

function markRowsAsProcessed(sheet, rows, batchTag) {
  rows.forEach(r => {
    sheet.getRange(r.rowIndex, 12).setValue(true);
    sheet.getRange(r.rowIndex, 13).setValue(batchTag);
  });
}

function initRawSheet(ss) {
  const sheet = ss.insertSheet(SHEET_RAW);
  sheet.appendRow([
    '訊息ID (message_id)',
    '接收時間 (timestamp)',
    '發言人LINE ID (user_id)',
    '發言人暱稱 (display_name)',
    '所屬處室 (department)',
    '官方代表身分 (official_sender)',
    '類型 (message_type)',
    '訊息內容 (content)',
    'Drive檔案ID (drive_file_id)',
    'Drive網址 (drive_file_url)',
    '關聯群組碼 (session_group_id)',
    '已處理 (is_processed)',
    '處理批次 (batch_tag)',
    '發送對象 (target_audience)'
  ]);
  return sheet;
}

function initMemberSheet(ss) {
  const sheet = ss.insertSheet(SHEET_MEMBERS);
  sheet.appendRow([
    '發言人 LINE ID (user_id)',
    'LINE 顯示名稱 (display_name)',
    '所屬單位/處室 (department)',
    '職稱/身分 (title)',
    '官方發文代表名稱 (official_sender)',
    '最後發言時間 (last_seen)'
  ]);
  return sheet;
}

function initTeacherSheet(ss) {
  const sheet = ss.insertSheet(SHEET_TEACHERS);
  sheet.appendRow([
    '教師姓名 (Name)',
    '電子信箱 (Email)',
    '接收通知 (IsActive)',
    '科別/處室/身分標籤 (Department / Role_Tags)',
    '備註說明 (Notes)',
    'LINE UID (user_id)',
    'LINE 暱稱 (display_name)',
    '綁定時間 (bound_at)',
    '薪資識別碼 (末3碼)',
    '綁定狀態 (bind_status)'
  ]);
  return sheet;
}

// ==========================
// 13. 發送對象標籤篩選、LIFF 發文預覽修改與試算表 D 欄標籤編輯器（統一以 Teacher_List 為主檔）
// ==========================
function parseRoleTags(rawStr) {
  if (!rawStr) return [];
  const parts = rawStr.toString().split(/[,，、/;；\n]+/);
  const cleaned = parts.map(p => p.trim()).filter(Boolean);
  return Array.from(new Set(cleaned));
}

function normalizeTargetAudienceList(raw) {
  let list = [];
  if (Array.isArray(raw)) {
    raw.forEach(item => {
      list.push(...parseRoleTags(item));
    });
  } else if (raw) {
    list = parseRoleTags(raw);
  }
  const unique = Array.from(new Set(list.filter(Boolean)));
  if (unique.length === 0 || unique.includes('ALL') || unique.includes('全體教師')) {
    return ['ALL'];
  }
  return unique;
}

function isAllAudience(audienceList) {
  const normalized = normalizeTargetAudienceList(audienceList);
  return normalized.length === 1 && normalized[0] === 'ALL';
}

function getTeacherRecipientsWithTags(teacherSheet) {
  if (!teacherSheet) return [];
  const data = teacherSheet.getDataRange().getValues();
  const recipients = [];

  for (let i = 1; i < data.length; i++) {
    const name = (data[i][0] || '').toString().trim();
    const email = (data[i][1] || '').toString().trim();
    const enabled = data[i][2];
    const colDRaw = (data[i][3] || '').toString().trim();
    const uid = (data[i][5] || '').toString().trim();
    const displayName = (data[i][6] || '').toString().trim();

    const isActive = (enabled === true || enabled === 'TRUE' || enabled === '');
    if (!email || !isActive) continue;

    const tags = parseRoleTags(colDRaw).filter(t => t !== '待確認處室' && t !== '一般科別');

    recipients.push({
      rowIndex: i + 1,
      name: name || email,
      email: email,
      department: colDRaw,
      userId: uid,
      displayName: displayName,
      tags: tags
    });
  }
  return recipients;
}

function doesTagMatchTeacherTag(targetTag, teacherTag) {
  const t1 = (targetTag || '').trim().toLowerCase();
  const t2 = (teacherTag || '').trim().toLowerCase();
  if (!t1 || !t2) return false;
  if (t1 === t2) return true;

  const normTarget = t1.replace(/^全體?/, '');
  if (normTarget === t2) return true;

  // 年級群組導師匹配：「全高一導師 / 高一導師」可匹配「高一忠導師」、「高一孝導師」等
  const gradeMatch = normTarget.match(/^(高一|高二|高三|國一|國二|國三)導師$/);
  if (gradeMatch) {
    const grade = gradeMatch[1];
    return t2.startsWith(grade) && t2.endsWith('導師');
  }

  // 「全體導師 / 導師」匹配所有「*導師」
  if (normTarget === '導師' && t2.endsWith('導師')) {
    return true;
  }

  // 若非「導師」身分，允許「自然科教師」對應「自然科」
  if (!t1.includes('導師') && !t2.includes('導師')) {
    const base1 = normTarget.replace(/(教師|老師)$/g, '');
    const base2 = t2.replace(/(教師|老師)$/g, '');
    if (base1 && base1 === base2) return true;
  }
  return false;
}

function doesItemMatchTeacher(item, teacher) {
  const targets = normalizeTargetAudienceList(item.target_audience);
  if (isAllAudience(targets)) return true;
  const teacherTags = teacher.tags || [];
  return targets.some(targetTag =>
    teacherTags.some(tTag => doesTagMatchTeacherTag(targetTag, tTag))
  );
}

function getAudienceOptions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  const activeTeachers = getTeacherRecipientsWithTags(teacherSheet);

  const discoveredTags = new Set();
  const gradeHomerooms = ['高一', '高二', '高三', '國一', '國二', '國三'];

  if (teacherSheet) {
    const allData = teacherSheet.getDataRange().getValues();
    for (let i = 1; i < allData.length; i++) {
      const colTags = parseRoleTags(allData[i][3]).filter(t => t !== '待確認處室' && t !== '一般科別');
      colTags.forEach(tag => {
        discoveredTags.add(tag);
        if (tag.endsWith('導師')) {
          discoveredTags.add('全體導師');
          gradeHomerooms.forEach(g => {
            if (tag.startsWith(g)) discoveredTags.add(`全${g}導師`);
          });
        }
      });
    }
  }

  const tagCounts = {};
  discoveredTags.forEach(tag => {
    let matchCount = 0;
    activeTeachers.forEach(t => {
      if ((t.tags || []).some(tTag => doesTagMatchTeacherTag(tag, tTag))) {
        matchCount++;
      }
    });
    tagCounts[tag] = matchCount;
  });

  const tags = Object.keys(tagCounts)
    .sort((a, b) => {
      const aGroup = a.startsWith('全') ? 1 : 0;
      const bGroup = b.startsWith('全') ? 1 : 0;
      if (aGroup !== bGroup) return bGroup - aGroup;
      return tagCounts[b] - tagCounts[a] || a.localeCompare(b, 'zh-Hant');
    })
    .map(tag => ({ tag: tag, count: tagCounts[tag] }));

  return {
    totalActiveTeachers: activeTeachers.length,
    tags: tags
  };
}

function previewAudienceRecipients(selectedTags) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  const activeTeachers = getTeacherRecipientsWithTags(teacherSheet);
  const targets = normalizeTargetAudienceList(selectedTags);

  if (isAllAudience(targets)) {
    return {
      isAll: true,
      count: activeTeachers.length,
      names: activeTeachers.slice(0, 12).map(t => t.name)
    };
  }

  const matched = activeTeachers.filter(t =>
    targets.some(targetTag => (t.tags || []).some(tTag => doesTagMatchTeacherTag(targetTag, tTag)))
  );

  return {
    isAll: false,
    count: matched.length,
    names: matched.map(t => t.name)
  };
}

function sendTargetedDigests(timeSlotLabel, approvedItems, pendingRows, activeTeachers, summary) {
  const buckets = {};

  activeTeachers.forEach(teacher => {
    const matchedIndices = [];
    approvedItems.forEach((item, idx) => {
      if (doesItemMatchTeacher(item, teacher)) {
        matchedIndices.push(idx);
      }
    });
    if (matchedIndices.length === 0) return;

    const sig = matchedIndices.join(',');
    if (!buckets[sig]) {
      buckets[sig] = {
        indices: matchedIndices,
        emails: []
      };
    }
    buckets[sig].emails.push(teacher.email);
  });

  const bucketKeys = Object.keys(buckets);
  let totalRecipientsReached = 0;

  bucketKeys.forEach(sig => {
    const bucket = buckets[sig];
    const bucketItems = bucket.indices.map(idx => approvedItems[idx]);

    // 只收集屬於該分眾項目的附件，防止指定群組附件誤寄給其他人
    const sourceRowSet = new Set();
    let hasExplicitSourceRows = false;
    bucketItems.forEach(it => {
      if (Array.isArray(it.source_rows) && it.source_rows.length > 0) {
        hasExplicitSourceRows = true;
        it.source_rows.forEach(rid => sourceRowSet.add(rid));
      }
    });

    const bucketRows = hasExplicitSourceRows
      ? pendingRows.filter(r => sourceRowSet.has(r.rowIndex))
      : pendingRows;

    const attachments = collectAttachments(bucketRows);
    const digestData = { summary: summary, items: bucketItems };
    const htmlBody = generateHtmlEmail(timeSlotLabel, digestData, attachments.length);
    const plainText = generatePlainTextEmail(timeSlotLabel, digestData, attachments.length);
    const subject = buildDigestSubject(timeSlotLabel, bucketItems);

    GmailApp.sendEmail(bucket.emails.join(','), subject, plainText, {
      htmlBody: htmlBody,
      attachments: attachments,
      name: '校務通報秘書'
    });

    totalRecipientsReached += bucket.emails.length;
  });

  return {
    emailBatchesSent: bucketKeys.length,
    totalRecipientsReached: totalRecipientsReached
  };
}

// --- [LIFF 無狀態安全憑證 & 網址建構] ---
function getLiffAuthSecret() {
  let secret = SCRIPT_PROPERTIES.getProperty('LIFF_AUTH_SECRET');
  if (!secret) {
    secret = Utilities.getUuid();
    SCRIPT_PROPERTIES.setProperty('LIFF_AUTH_SECRET', secret);
  }
  return secret;
}

function signUserToken(userId) {
  if (!userId) return '';
  const sigBytes = Utilities.computeHmacSha256Signature(userId, getLiffAuthSecret());
  return sigBytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('').substring(0, 24);
}

function verifyUserToken(userId, token) {
  if (!userId || !token) return false;
  return signUserToken(userId) === token;
}

function buildLiffPortalUrl(userId, tab) {
  const token = signUserToken(userId);
  let webUrl = '';
  try {
    webUrl = ScriptApp.getService().getUrl() || '';
  } catch (e) {
    webUrl = '';
  }

  const params = [
    `uid=${encodeURIComponent(userId)}`,
    `token=${encodeURIComponent(token)}`,
    `tab=${encodeURIComponent(tab || 'post')}`
  ];
  if (webUrl) {
    params.push(`gasUrl=${encodeURIComponent(webUrl)}`);
  }

  if (LIFF_ID) {
    params.push(`liffId=${encodeURIComponent(LIFF_ID)}`);
    return `https://liff.line.me/${LIFF_ID}?${params.join('&')}`;
  }
  if (webUrl) {
    return `${webUrl}?page=liff&${params.join('&')}`;
  }
  return '';
}

function buildInboxLiffUrl() {
  const id = String(INBOX_LIFF_ID || SCRIPT_PROPERTIES.getProperty('INBOX_LIFF_ID') || '').trim();
  if (!id) return '';
  return `https://liff.line.me/${id}`;
}

function buildCheckInLiffUrl() {
  const id = String(CHECKIN_LIFF_ID || SCRIPT_PROPERTIES.getProperty('CHECKIN_LIFF_ID') || '').trim();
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

// --- [LIFF 前端 RPC 介面] ---
function authenticateLiffRequest(authPayload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  const payload = authPayload || {};

  let verifiedUid = '';
  let displayName = '';

  if (payload.liffUserId) {
    verifiedUid = payload.liffUserId.toString().trim();
    displayName = (payload.liffDisplayName || '').toString().trim();
  } else if (payload.urlUid && payload.urlToken && verifyUserToken(payload.urlUid, payload.urlToken)) {
    verifiedUid = payload.urlUid.toString().trim();
  }

  let profile = verifiedUid ? findTeacherProfileByUid(teacherSheet, verifiedUid) : null;

  // 若未帶 UID/Token，允許教師於網頁端以姓名或Email驗證載入身分（限非敏感發送與預覽）
  if (!profile && !verifiedUid && payload.manualQuery && teacherSheet) {
    const q = payload.manualQuery.toString().trim().toLowerCase();
    const data = teacherSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const n = String(data[i][0] || '').trim().toLowerCase();
      const em = String(data[i][1] || '').trim().toLowerCase();
      if (q && (n === q || em === q)) {
        profile = {
          rowIndex: i + 1,
          name: data[i][0],
          email: data[i][1],
          isActive: (data[i][2] === true || data[i][2] === 'TRUE'),
          department: data[i][3] || '',
          notes: data[i][4],
          userId: data[i][5] || `MANUAL_${i + 1}`,
          displayName: data[i][6] || data[i][0]
        };
        verifiedUid = profile.userId;
        break;
      }
    }
  }

  const rawDept = (profile && profile.department && profile.department !== '待確認處室' && profile.department !== '一般科別')
    ? profile.department
    : '';
  const roleTags = parseRoleTags(rawDept);
  const resolvedName = (profile && profile.name) || displayName || '';

  return {
    authenticated: Boolean(verifiedUid || profile),
    userId: verifiedUid,
    name: resolvedName || '教師同仁',
    displayName: displayName || (profile && profile.displayName) || resolvedName,
    department: roleTags[0] || '',
    email: profile ? profile.email : '',
    isBound: Boolean(profile),
    isAdmin: verifiedUid ? isUserAdmin(verifiedUid) : false,
    roleTags: roleTags
  };
}

function formatPendingPostsForLiff(rawSheet, currentUserId, isAdmin) {
  const rows = getPendingRows(rawSheet);
  return rows.map(r => {
    const targetList = normalizeTargetAudienceList(r.targetAudience);
    return {
      rowIndex: r.rowIndex,
      messageId: r.messageId,
      timestampStr: Utilities.formatDate(new Date(r.timestamp), 'GMT+8', 'MM/dd HH:mm'),
      userId: r.userId,
      sender: r.sender,
      department: r.department || '行政/教師',
      type: r.type,
      content: r.content,
      driveFileUrl: r.fileUrl || '',
      targetAudience: targetList,
      isAllAudience: isAllAudience(targetList),
      urls: extractUrlsFromText(r.content),
      sourceNote: r.sourceNote,
      canEdit: Boolean(isAdmin || (currentUserId && r.userId && r.userId === currentUserId))
    };
  }).reverse(); // 最新排在最前面
}

function resolveLiffContext(authPayload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) rawSheet = initRawSheet(ss);
  let teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  if (!teacherSheet) teacherSheet = initTeacherSheet(ss);

  const user = authenticateLiffRequest(authPayload);
  const audience = getAudienceOptions();
  const pendingPosts = formatPendingPostsForLiff(rawSheet, user.userId, user.isAdmin);

  return {
    user: user,
    audience: audience,
    pendingPosts: pendingPosts
  };
}

function submitLiffPost(authPayload, postData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) rawSheet = initRawSheet(ss);
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);

  const user = authenticateLiffRequest(authPayload);
  if (!user.authenticated) {
    throw new Error('請先於上方完成身分驗證（或由 LINE Bot 選單開啟 LIFF），再發送公告！');
  }

  const contentText = (postData && postData.content ? postData.content : '').toString().trim();
  const attachment = postData && postData.attachment ? postData.attachment : null;
  if (!contentText && !attachment) {
    throw new Error('請輸入公告內容或上傳附件！');
  }

  const targetList = normalizeTargetAudienceList(postData && postData.targetTags);
  const targetStr = isAllAudience(targetList) ? 'ALL' : targetList.join(',');
  const boundProfile = findTeacherProfileByUid(teacherSheet, user.userId);
  const senderInfo = resolvePostSenderAffiliation(teacherSheet, user.userId, user.name, boundProfile);

  const timestamp = new Date();
  const messageId = `LIFF_${Utilities.getUuid().substring(0, 8)}`;
  let driveFileId = '';
  let driveFileUrl = '';
  let finalText = contentText;
  let messageType = 'text';

  if (attachment && attachment.base64Data && attachment.fileName) {
    const bytes = Utilities.base64Decode(attachment.base64Data);
    const blob = Utilities.newBlob(bytes, attachment.mimeType || 'application/octet-stream', attachment.fileName);
    const folder = DRIVE_FOLDER_ID ? DriveApp.getFolderById(DRIVE_FOLDER_ID) : DriveApp.getRootFolder();
    const savedFile = folder.createFile(blob);
    driveFileId = savedFile.getId();
    driveFileUrl = savedFile.getUrl();
    messageType = (attachment.mimeType || '').startsWith('image/') ? 'image' : 'file';
    finalText = finalText ? `${finalText}\n[附件: ${attachment.fileName}]` : `[附件: ${attachment.fileName}]`;
  }

  const sessionGroupId = generateSessionGroupId(rawSheet, senderInfo.officialSender, timestamp);

  rawSheet.appendRow([
    messageId,
    timestamp,
    user.userId,
    senderInfo.displayName,
    senderInfo.department,
    senderInfo.officialSender,
    messageType,
    finalText,
    driveFileId,
    driveFileUrl,
    sessionGroupId,
    false,
    'DIRECT_POST',
    targetStr
  ]);

  clearReviewCache();

  if (!user.isAdmin) {
    const snippet = finalText.length > 60 ? `${finalText.substring(0, 60)}...` : finalText;
    notifyAdmin(`[LIFF 公告投稿通知]\n• 發布人：${senderInfo.officialSender}\n• 發送對象：${isAllAudience(targetList) ? '全體教師' : targetList.join('、')}\n• 內容：${snippet}`);
  }

  return {
    message: `已成功送出公告（對象：${isAllAudience(targetList) ? '全體教師' : targetList.join('、')}）！`,
    pendingPosts: formatPendingPostsForLiff(rawSheet, user.userId, user.isAdmin)
  };
}

function updateLiffPost(authPayload, rowIndex, updateData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) throw new Error('找不到 Raw_Messages 工作表');

  const user = authenticateLiffRequest(authPayload);
  if (!user.authenticated) throw new Error('未授權的操作');

  const rowValues = rawSheet.getRange(rowIndex, 1, 1, Math.max(14, rawSheet.getLastColumn())).getValues()[0];
  const rowOwnerUid = (rowValues[2] || '').toString().trim();
  const isProcessed = rowValues[11];

  if (isProcessed === true || isProcessed === 'TRUE') {
    throw new Error('此公告已完成派報寄出，無法再進行修改！');
  }
  if (!user.isAdmin && (!rowOwnerUid || rowOwnerUid !== user.userId)) {
    throw new Error('您僅可修改自己發布的待派報公告！');
  }

  const newContent = (updateData && updateData.content ? updateData.content : '').toString().trim();
  if (!newContent) throw new Error('公告內容不可空白！');

  const targetList = normalizeTargetAudienceList(updateData && updateData.targetTags);
  const targetStr = isAllAudience(targetList) ? 'ALL' : targetList.join(',');

  rawSheet.getRange(rowIndex, 8).setValue(newContent);
  rawSheet.getRange(rowIndex, 14).setValue(targetStr);
  clearReviewCache();

  return {
    message: '公告內容與發送對象已更新！',
    pendingPosts: formatPendingPostsForLiff(rawSheet, user.userId, user.isAdmin)
  };
}

function deleteLiffPost(authPayload, rowIndex) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) throw new Error('找不到 Raw_Messages 工作表');

  const user = authenticateLiffRequest(authPayload);
  if (!user.authenticated) throw new Error('未授權的操作');

  const rowValues = rawSheet.getRange(rowIndex, 1, 1, Math.max(14, rawSheet.getLastColumn())).getValues()[0];
  const rowOwnerUid = (rowValues[2] || '').toString().trim();
  const isProcessed = rowValues[11];

  if (isProcessed === true || isProcessed === 'TRUE') {
    throw new Error('此公告已完成派報寄出，無法撤回！');
  }
  if (!user.isAdmin && (!rowOwnerUid || rowOwnerUid !== user.userId)) {
    throw new Error('您僅可撤回自己發布的待派報公告！');
  }

  rawSheet.deleteRow(rowIndex);
  clearReviewCache();

  return {
    message: '已撤回並刪除該筆待發送公告！',
    pendingPosts: formatPendingPostsForLiff(rawSheet, user.userId, user.isAdmin)
  };
}

function generateLiffAiDigestPreview(authPayload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) return { items: [], summary: '' };
  const user = authenticateLiffRequest(authPayload);
  const reviewData = getOrBuildReviewDigest(rawSheet);
  const visibleItems = (reviewData.items || []).filter(it => user.isAdmin || it.included);
  return {
    summary: reviewData.summary || '',
    items: visibleItems
  };
}

// --- [試算表教師 D 欄身分標籤編輯器後端 API & 舊版整併工具] ---
function getMemberEditorBootstrap() {
  ensureAllSheetSchemas();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);

  const people = [];
  const tagCounts = {};

  if (teacherSheet) {
    const tData = teacherSheet.getDataRange().getValues();
    for (let i = 1; i < tData.length; i++) {
      const name = (tData[i][0] || '').toString().trim();
      const email = (tData[i][1] || '').toString().trim();
      const isActive = (tData[i][2] === true || tData[i][2] === 'TRUE' || tData[i][2] === '');
      const colDRaw = (tData[i][3] || '').toString().trim();
      const uid = (tData[i][5] || '').toString().trim();
      const displayName = (tData[i][6] || '').toString().trim();
      if (!name && !email && !uid) continue;

      const tags = parseRoleTags(colDRaw).filter(t => t !== '待確認處室' && t !== '一般科別');
      tags.forEach(t => {
        tagCounts[t] = (tagCounts[t] || 0) + 1;
      });

      people.push({
        rowIndex: i + 1,
        userId: uid,
        name: name || displayName || email,
        displayName: displayName,
        email: email,
        isActive: isActive,
        tags: tags
      });
    }
  }

  const existingTags = Object.keys(tagCounts)
    .sort((a, b) => tagCounts[b] - tagCounts[a] || a.localeCompare(b, 'zh-Hant'))
    .map(t => ({ tag: t, count: tagCounts[t] }));

  return {
    people: people,
    existingTags: existingTags
  };
}

function mutatePersonTag(personRef, tagName, isRemove) {
  const cleanTag = (tagName || '').toString().trim();
  if (!cleanTag) throw new Error('請先輸入身分標籤！');

  ensureAllSheetSchemas();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  if (!teacherSheet || !personRef || !personRef.rowIndex || personRef.rowIndex <= 1) {
    throw new Error('找不到對應的教師資料列！');
  }

  // 直接讀寫 Teacher_List 第 4 欄 (D 欄)
  const raw = (teacherSheet.getRange(personRef.rowIndex, 4).getValue() || '').toString();
  let tags = parseRoleTags(raw).filter(t => t !== '待確認處室' && t !== '一般科別');

  if (isRemove) {
    tags = tags.filter(t => t !== cleanTag);
  } else if (!tags.includes(cleanTag)) {
    tags.push(cleanTag);
  }
  teacherSheet.getRange(personRef.rowIndex, 4).setValue(tags.join('、'));

  return getMemberEditorBootstrap();
}

function addTagToPerson(personRef, tagName) {
  return mutatePersonTag(personRef, tagName, false);
}

function removeTagFromPerson(personRef, tagName) {
  return mutatePersonTag(personRef, tagName, true);
}

function migrateMemberDirectoryToTeacherList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const memberSheet = ss.getSheetByName(SHEET_MEMBERS);
  let teacherSheet = ss.getSheetByName(SHEET_TEACHERS);
  if (!teacherSheet) teacherSheet = initTeacherSheet(ss);

  if (!memberSheet) {
    return '目前試算表中沒有舊版 Member_Directory 分頁，無需整併（系統已統一使用 Teacher_List）。';
  }

  const mData = memberSheet.getDataRange().getValues();
  if (mData.length <= 1) {
    return '舊版 Member_Directory 內無任何人員資料，無需匯入。';
  }

  const tData = teacherSheet.getDataRange().getValues();
  let updatedCount = 0;
  let appendedCount = 0;

  for (let m = 1; m < mData.length; m++) {
    const uid = String(mData[m][0] || '').trim();
    const dispName = String(mData[m][1] || '').trim();
    const dept = String(mData[m][2] || '').trim();
    const title = String(mData[m][3] || '').trim();
    const officialSender = String(mData[m][4] || '').trim();
    if (!uid && !dispName) continue;

    const mergedTags = Array.from(new Set([...parseRoleTags(dept), ...parseRoleTags(title)]));
    const cleanDisp = dispName.replace(/\s+|老師/g, '').toLowerCase();

    let matchRow = -1;
    for (let t = 1; t < tData.length; t++) {
      const tUid = String(tData[t][5] || '').trim();
      const tName = String(tData[t][0] || '').replace(/\s+|老師/g, '').toLowerCase();
      const tDisp = String(tData[t][6] || '').replace(/\s+|老師/g, '').toLowerCase();
      if ((uid && tUid === uid) || (cleanDisp && (tName === cleanDisp || tDisp === cleanDisp))) {
        matchRow = t + 1;
        break;
      }
    }

    if (matchRow > 0) {
      if (uid && !tData[matchRow - 1][5]) teacherSheet.getRange(matchRow, 6).setValue(uid);
      if (dispName && !tData[matchRow - 1][6]) teacherSheet.getRange(matchRow, 7).setValue(dispName);
      if (mergedTags.length > 0) {
        const curTags = parseRoleTags(tData[matchRow - 1][3]).filter(x => x !== '待確認處室' && x !== '一般科別');
        const nextTags = Array.from(new Set([...curTags, ...mergedTags]));
        teacherSheet.getRange(matchRow, 4).setValue(nextTags.join('、'));
        tData[matchRow - 1][3] = nextTags.join('、');
      }
      updatedCount++;
    } else {
      const newRow = [
        dispName || '未知名稱',
        '',
        false,
        mergedTags.join('、'),
        officialSender ? `原Member名冊匯入(${officialSender})` : '由舊Member_Directory整併匯入',
        uid,
        dispName,
        ''
      ];
      teacherSheet.appendRow(newRow);
      tData.push(newRow);
      appendedCount++;
    }
  }

  return `整併完成！\n• 更新既有人員（同步UID與D欄標籤）：${updatedCount} 筆\n• 新增人員至 Teacher_List：${appendedCount} 筆\n\n確認資料無誤後，您可直接刪除舊的 Member_Directory 分頁！`;
}
