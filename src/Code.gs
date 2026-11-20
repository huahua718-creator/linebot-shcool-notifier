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
        official_sender: '教務處教學組 (黃怡瑜老師)',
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
      name: '竹林召集人通報秘書'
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
      sender: '教務處教學組 (黃怡瑜 Lia 老師)',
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
// 4. LINE Webhook 接收端
// ==========================
function doPost(e) {
  try {
    const json = JSON.parse(e.postData.contents);
    const events = json.events;
    if (!events || events.length === 0) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let rawSheet = ss.getSheetByName(SHEET_RAW);
    if (!rawSheet) rawSheet = initRawSheet(ss);

    let memberSheet = ss.getSheetByName(SHEET_MEMBERS);
    if (!memberSheet) memberSheet = initMemberSheet(ss);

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
        handleOneOnOneChat(event, userId, rawSenderName, message, rawSheet, memberSheet, teacherSheet);
        continue;
      }

      // 群組過濾
      if (TARGET_GROUP_ID && groupId !== TARGET_GROUP_ID) {
        continue;
      }

      const affiliation = registerOrUpdateMember(memberSheet, userId, rawSenderName, timestamp);
      const payload = extractMessagePayload(message, timestamp);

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
        ''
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

function handleOneOnOneChat(event, userId, rawSenderName, message, rawSheet, memberSheet, teacherSheet) {
  const isAdmin = isUserAdmin(userId);
  const boundProfile = findTeacherProfileByUid(teacherSheet, userId);
  const inPostMode = isUserInPostMode(userId);
  const timestamp = new Date(event.timestamp);

  // 非文字訊息：僅在「發文模式」下允許直接上傳圖片或附件納入派報，避免一般私訊誤傳
  if (message.type !== 'text') {
    if (inPostMode && (message.type === 'image' || message.type === 'file')) {
      setUserPostMode(userId, false);
      const replyMsg = handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, null, rawSheet, memberSheet, boundProfile, isAdmin);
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
      replyForUser(event.replyToken, userId, boundProfile, getMemberDirectorySummary(memberSheet));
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
    const replyMsg = handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, postContent, rawSheet, memberSheet, boundProfile, isAdmin);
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
    const replyMsg = handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, text, rawSheet, memberSheet, boundProfile, isAdmin);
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

  // 8. 非管理員嘗試執行管理員指令
  if (!isAdmin && (isAdminOnlyCmd || text.startsWith('!') || text.includes('狀態') || text.includes('派報') || text.includes('名冊'))) {
    replyForUser(event.replyToken, userId, boundProfile, '抱歉，此管理指令為系統管理員專屬權限。一般同仁開放使用「發布公告」、「預覽信件」與「身分綁定 / 修改Email」功能！');
    return;
  }

  sendAppropriateMenu(event.replyToken, userId, rawSenderName, boundProfile);
}

function resolvePostSenderAffiliation(memberSheet, userId, rawSenderName, boundProfile) {
  let department = '';
  let officialSender = '';
  const displayName = boundProfile && boundProfile.name ? boundProfile.name : rawSenderName;

  if (memberSheet && userId) {
    const data = memberSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === userId) {
        department = data[i][2] || '';
        officialSender = data[i][4] || '';
        break;
      }
    }
  }

  if (!department && boundProfile && boundProfile.department && boundProfile.department !== '待確認處室') {
    department = boundProfile.department;
  }

  if (!officialSender) {
    officialSender = department ? `${department} (${displayName})` : displayName;
  }

  return {
    displayName: displayName,
    department: department || '一般同仁投稿',
    officialSender: officialSender
  };
}

function handleDirectPostSubmission(event, userId, rawSenderName, message, timestamp, overrideText, rawSheet, memberSheet, boundProfile, isAdmin) {
  const senderInfo = resolvePostSenderAffiliation(memberSheet, userId, rawSenderName, boundProfile);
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
    'DIRECT_POST'
  ]);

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
         `您可點擊下方【預覽信件】確認報告內容，或再次點選【發布公告】補充文字或圖片附件。`;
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

  const currentPendingIds = pendingRows.map(r => r.messageId).join(',');
  const cachedJson = SCRIPT_PROPERTIES.getProperty(cacheKey);
  const cachedIds = SCRIPT_PROPERTIES.getProperty(idsKey);
  let previousState = [];

  if (cachedJson) {
    try {
      previousState = JSON.parse(cachedJson);
    } catch (e) { previousState = []; }
  }

  // 若無新訊息且已有快取，直接沿用快取（保留管理員的剔除/保留設定且省額度）
  if (previousState.length > 0 && cachedIds === currentPendingIds) {
    return {
      pendingRows: pendingRows,
      items: previousState,
      summary: SCRIPT_PROPERTIES.getProperty(summaryKey) || '本半日公務通報'
    };
  }

  // 重新分析並整合網址，同時保留管理員先前的剔除狀態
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
      points: item.points || [],
      links: item.links || [],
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
    return '目前試算表中【無任何待處理新訊息】，暫無可預覽之信件內容。\n（您可點擊下方【發布公告】直接投稿文章到下一期報表！）';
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
    const linksPreview = (it.links && it.links.length > 0)
      ? `\n    網址：${it.links.map(l => l.url).join(' 、 ')}`
      : '';
    const senderInfo = (it.official_sender && it.department && it.official_sender.includes(it.department))
      ? it.official_sender
      : `${it.department} (${it.official_sender})`;
    listStr += `\n[${it.index}] ${isAdmin ? statusIcon + ' ' : ''}${it.title}\n` +
               `    單位：${senderInfo}\n` +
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
           `• 【確認寄出】：正式發信給全體老師！`;
  }

  return header +
         `以上公告預計於每日 12:00 / 16:00 自動整理派送至全體教師信箱。\n` +
         `如需新增公告文章，請點擊下方【發布公告】！`;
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
      name: '竹林召集人通報秘書 (預覽)'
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

  const digestData = { summary: reviewData.summary, items: approvedItems };
  const attachments = collectAttachments(reviewData.pendingRows);
  const htmlBody = generateHtmlEmail('即時通報', digestData, attachments.length);
  const plainText = generatePlainTextEmail('即時通報', digestData, attachments.length);
  const recipients = getTeacherEmailList(teacherSheet);

  if (recipients.length === 0) {
    return '派報中斷：Teacher_List 工作表中沒有啟用 (TRUE) 的教師 Email！';
  }

  const subject = buildDigestSubject('即時', approvedItems);

  try {
    GmailApp.sendEmail(recipients.join(','), subject, plainText, {
      htmlBody: htmlBody,
      attachments: attachments,
      name: '竹林召集人通報秘書'
    });

    clearReviewCache();
    markRowsAsProcessed(rawSheet, reviewData.pendingRows, 'ADMIN_APPROVED_SENT');

    return `【派報完成！】已成功將 ${approvedItems.length} 則經您審核確認之公務通報發送給全體 ${recipients.length} 位老師！`;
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
        sourceNote: data[r][12] === 'DIRECT_POST' ? '私訊投稿(必收錄)' : '群組訊息'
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

    if ((cleanInputName && sheetName && (sheetName.includes(cleanInputName) || cleanInputName.includes(sheetName))) ||
        (sheetEmail && sheetEmail === emailInput.toLowerCase())) {
      matchedRow = i + 1;
      officialName = data[i][0] || nameInput;
      department = data[i][3] || '一般科別';
      break;
    }
  }

  const timeStr = Utilities.formatDate(new Date(), 'GMT+8', 'yyyy-MM-dd HH:mm:ss');

  if (matchedRow > 0) {
    sheet.getRange(matchedRow, 2).setValue(emailInput);
    sheet.getRange(matchedRow, 3).setValue(true);
    sheet.getRange(matchedRow, 6).setValue(userId);
    sheet.getRange(matchedRow, 7).setValue(displayName);
    sheet.getRange(matchedRow, 8).setValue(timeStr);

    notifyAdmin(`[同仁身分綁定成功] 【${officialName}】已完成 LINE 綁定！\nEmail：${emailInput}\nLINE 暱稱：${displayName}`);

    return `【身分綁定成功！】\n\n` +
           `• 教師姓名：${officialName}\n` +
           `• 通知信箱：${emailInput}\n` +
           `• 所屬處室/科別：${department}\n` +
           `• 綁定 LINE 暱稱：${displayName}\n\n` +
           `系統已將您的 LINE 與教師通訊錄成功串接！\n` +
           `每日 12:00 與 16:00 的公務半日整理將準時寄送至您的 Email。\n\n` +
           `若未來欲更換信箱，隨時在此點選「修改Email」即可！`;
  } else {
    sheet.appendRow([
      nameInput,
      emailInput,
      true,
      '待確認處室',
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
    const welcomeBackText = `您好 ${boundProfile.name} 老師！歡迎回到「竹林召集人通報秘書」！\n\n` +
                            `您目前已綁定通知信箱：\n${boundProfile.email}\n\n` +
                            `若需修改接收信箱，請直接點擊下方【修改Email】！`;
    replyForUser(replyToken, userId, boundProfile, welcomeBackText);
  } else {
    const welcomeText = `您好 ${displayName} 老師！歡迎加入「竹林召集人通報秘書」！\n\n` +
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

  const digestData = { summary: summary, items: approvedItems };
  const attachments = collectAttachments(pendingRows);
  const htmlBody = generateHtmlEmail(timeSlotLabel, digestData, attachments.length);
  const plainText = generatePlainTextEmail(timeSlotLabel, digestData, attachments.length);
  const recipients = getTeacherEmailList(teacherSheet);

  if (recipients.length === 0) {
    notifyAdmin('[警告] 派報中斷：Teacher_List 工作表中沒有啟用 (TRUE) 的教師 Email！');
    return;
  }

  const subject = buildDigestSubject(timeSlotLabel, approvedItems);

  try {
    GmailApp.sendEmail(recipients.join(','), subject, plainText, {
      htmlBody: htmlBody,
      attachments: attachments,
      name: '竹林召集人通報秘書'
    });

    if (digestSheet) {
      digestSheet.appendRow([
        `DIG-${Utilities.formatDate(new Date(), 'GMT+8', 'yyyyMMdd-HHmm')}`,
        new Date(),
        timeSlotLabel,
        approvedItems.map(it => it.department || it.category).join('、'),
        approvedItems[0].title,
        summary,
        attachments.length,
        recipients.length,
        'SUCCESS'
      ]);
    }

    clearReviewCache();
    notifyAdmin(`[派報完成] 已完成 [${timeSlotLabel}] 訊息派報，共發布 ${approvedItems.length} 則公務公告，發送給 ${recipients.length} 位老師！`);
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

  // 第一輪：整合 Gemini 回傳 links、points 內含網址、以及 source_rows / 同群組訊息的原始網址
  digestResult.items.forEach(item => {
    const linkList = normalizeItemLinks(item.links || []);
    const seenUrls = new Set(linkList.map(l => l.url));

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
        addUrls(extractUrlsFromText(srcRow.content), '公告附件連結');
        if (srcRow.groupId && rowsByGroup[srcRow.groupId]) {
          rowsByGroup[srcRow.groupId].forEach(gr => {
            claimedRowIndices.add(gr.rowIndex);
            addUrls(extractUrlsFromText(gr.content), '公告附件連結');
          });
        }
      });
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
   - 僅限召集人內部事項【剔除不收錄】：例如催繳審題表、召集人會議領取試卷、私訊答覆等。
2. 【極簡高密度摘要原則（老師不點開信件即可直接預覽重點）】：
   - title：請用「【處室】簡短核心動作/主題」格式（例：【總務處】今日14:30整理導師室冰箱），務必精簡，去掉「公告」、「相關事宜」、「注意事項與時程」等冗贅尾字。
   - points：每則 1～3 點，每點盡量控制在 25 字以內，直接列出「時間、地點、對象、具體要求、截止期限」；絕不重複標題已出現的詞，嚴禁寫「請各位老師留意」、「煩請協助轉知」等客套廢話。
   - official_sender：若能辨識具體承辦人姓名請填入（如「黃怡瑜老師」）；若無具體姓名，直接填處室名稱即可，嚴禁填寫「學校行政」、「行政同仁」等無意義代稱。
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
        points: [r.content],
        links: urls.map((u, idx) => ({ label: urls.length > 1 ? `相關連結 ${idx + 1}` : '相關連結', url: u }))
      });
    }
  });
  return { summary: '本半日彙整之公告事項。', items: items };
}

// ==========================
// 10. 發言人名冊管理 (Member_Directory)
// ==========================
function registerOrUpdateMember(sheet, userId, displayName, timestamp) {
  if (!sheet) return { department: '', title: '', officialSender: displayName };

  const data = sheet.getDataRange().getValues();
  let foundRow = -1;
  let department = '';
  let title = '';
  let officialSender = '';

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === userId) {
      foundRow = i + 1;
      department = data[i][2];
      title = data[i][3];
      officialSender = data[i][4];
      break;
    }
  }

  const timeStr = Utilities.formatDate(timestamp, 'GMT+8', 'yyyy-MM-dd HH:mm:ss');

  if (foundRow > 0) {
    sheet.getRange(foundRow, 2).setValue(displayName);
    sheet.getRange(foundRow, 6).setValue(timeStr);
  } else {
    sheet.appendRow([userId, displayName, '', '', '', timeStr]);
  }

  let finalSender = officialSender;
  if (!finalSender) {
    if (department) {
      finalSender = `${department} (${displayName})`;
    } else {
      finalSender = displayName;
    }
  }

  return {
    department: department,
    title: title,
    officialSender: finalSender
  };
}

function getMemberDirectorySummary(sheet) {
  if (!sheet) return '尚未建立 Member_Directory 工作表。';
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return '目前群組名冊中尚未有任何人員發言紀錄。';

  let total = data.length - 1;
  let unsetCount = 0;
  let listStr = '';

  for (let i = 1; i < data.length; i++) {
    const name = data[i][1] || '未知名稱';
    const dept = data[i][2] || '[未設定處室]';
    if (!data[i][2]) unsetCount++;
    listStr += `• ${name} 處室：${dept}\n`;
  }

  return `【群組發言人與單位名冊】\n總計已記錄 ${total} 位發言人（其中 ${unsetCount} 位待設定處室）：\n\n${listStr}\n提示：請至 Google 試算表「Member_Directory」分頁填寫對應處室，系統將自動以該處室名義發文！`;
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

  if (isAdmin) {
    return {
      items: [
        { type: 'action', action: { type: 'message', label: '發布公告', text: '!post' } },
        { type: 'action', action: { type: 'message', label: '預覽信件', text: '!preview' } },
        { type: 'action', action: { type: 'message', label: '試寄給我', text: '!testmail' } },
        { type: 'action', action: { type: 'message', label: '確認寄出', text: '!confirm' } },
        { type: 'action', action: { type: 'message', label: '查詢狀態', text: '!status' } },
        { type: 'action', action: { type: 'message', label: '人員名冊', text: '!members' } },
        { type: 'action', action: { type: 'message', label: bindLabel, text: bindText } },
        { type: 'action', action: { type: 'message', label: '我的ID', text: '!id' } }
      ]
    };
  } else {
    return {
      items: [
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

function sendAppropriateMenu(replyToken, userId, rawSenderName, boundProfile) {
  const isAdmin = isUserAdmin(userId);

  if (isAdmin) {
    const adminMenuText = `【召集人通報秘書・管理員審核控制台】\n` +
                          `您好 管理員！您可以直接發文投稿，或預覽並挑選要發出的公告：\n\n` +
                          `• 發布公告 (!post)：直接透過對話框投稿文章進入下次派報\n` +
                          `• 預覽信件 (!preview)：查看即將發出之公告清單並選擇項目\n` +
                          `• 試寄給我 (!testmail)：將挑選好的內容先寄給您看版面\n` +
                          `• 確認寄出 (!confirm)：確認無誤後，正式群發給全體老師\n` +
                          `• 狀態查詢 (!status)：查看目前待派報訊息筆數\n` +
                          `• 人員名冊 (!members)：查看群組發言人處室設定\n` +
                          `${boundProfile ? '• 修改Email：變更您的個人接收信箱' : '• 身分綁定：綁定您的個人教師資料'}\n` +
                          `• 我的ID (!id)：查詢您的 33 碼 LINE User ID`;

    replyForUser(replyToken, userId, boundProfile, adminMenuText);
  } else {
    let teacherMenuText = '';
    if (boundProfile) {
      teacherMenuText = `【竹林召集人通報秘書・同仁專區】\n` +
                        `您好 ${boundProfile.name} 老師！\n\n` +
                        `您目前已完成身分綁定：\n` +
                        `• 通知信箱：${boundProfile.email}\n` +
                        `• 所屬處室：${boundProfile.department}\n\n` +
                        `【開放使用功能】：\n` +
                        `• 發布公告 (!post)：在此投稿文章/網址，將於 12:00 / 16:00 隨報寄出\n` +
                        `• 預覽信件 (!preview)：即時預覽下一班報表預計發送的公告內容\n` +
                        `• 修改Email：更換您的公務通知接收信箱\n` +
                        `• 我的ID (!id)：查詢個人 LINE User ID`;
    } else {
      teacherMenuText = `【竹林召集人通報秘書・同仁專區】\n` +
                        `您好 ${rawSenderName} 老師！\n\n` +
                        `本機器人整理「召集人群組」及「同仁投稿」之公務通知，於每日 12:00 / 16:00 寄至全體信箱。\n\n` +
                        `• 點擊【發布公告】可投稿文章到派報信件\n` +
                        `• 點擊【預覽信件】可查看目前待發送的報表內容\n` +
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
    const showSender = !isGenericSender(item.official_sender, item.department);
    const senderSublineHtml = showSender
      ? `<div style="font-size: 12px; color: #64748b; margin-bottom: 6px;">發布：${escapeHtml(item.official_sender)}</div>`
      : '';

    cardsHtml += `
      <div style="background-color: #ffffff; border: 1px solid #cbd5e1; border-left: 4px solid #1e40af; border-radius: 6px; padding: 14px 16px; margin-bottom: 14px;">
        <div style="font-size: 16px; font-weight: bold; color: #0f172a; line-height: 1.4; margin-bottom: 6px;">
          <span style="color: #1e40af;">${idx + 1}.</span> ${escapeHtml(displayTitle)}
        </div>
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
  <title>竹林校務通報</title>
</head>
<body style="margin: 0; padding: 12px; background-color: #f1f5f9; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, 'Microsoft JhengHei', sans-serif; color: #1e293b; -webkit-font-smoothing: antialiased;">
  <div style="max-width: 680px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; overflow: hidden; border: 1px solid #e2e8f0;">
    <div style="background-color: #1e3a8a; color: #ffffff; padding: 12px 16px; font-size: 14px; font-weight: bold;">
      竹林校務通報 ｜ ${escapeHtml(dateStr)} ${escapeHtml(slotDisplay)} (共 ${items.length} 則)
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
  plain += `— ${timeSlotLabel} 竹林召集人通報秘書`;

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
  if (source.userId && LINE_CHANNEL_ACCESS_TOKEN) {
    try {
      const url = `https://api.line.me/v2/bot/profile/${source.userId}`;
      const res = UrlFetchApp.fetch(url, {
        headers: { 'Authorization': `Bearer ${LINE_CHANNEL_ACCESS_TOKEN}` },
        muteHttpExceptions: true
      });
      const data = JSON.parse(res.getContentText());
      return data.displayName || '群組同仁';
    } catch (e) {
      return '群組同仁';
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
    '處理批次 (batch_tag)'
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
    '任教科別/處室 (Department)',
    '備註說明 (Notes)',
    'LINE UID (user_id)',
    'LINE 暱稱 (display_name)',
    '綁定時間 (bound_at)'
  ]);
  return sheet;
}
