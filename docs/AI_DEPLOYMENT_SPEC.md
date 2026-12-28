# 🤖 AI 自動化部署與系統技術規格書（三合一 LIFF 版）

> **文件用途**：本文件專為協助他校資訊組長、行政同仁或教師，**搭配 AI 程式助理（Antigravity、Gemini、Claude、ChatGPT、Cursor 等）**快速完成本專案之跨校複製、客製化修改、Google Sheets / GAS 後端部署、前端託管與 LINE Developers **三大 LIFF App** 整合設定。
>
> 請嚴格遵守本文件中的所有**欄位定義、API 契約、命名隔離與不變量**，以確保三個 LIFF 模組正常協作且零衝突。

---

## 0. 給人類使用者的「AI 一鍵啟動指令」

將本專案交給 AI 助理後，直接貼上以下文字即可開始引導式部署：

```text
請先完整閱讀 docs/AI_DEPLOYMENT_SPEC.md 與 README.md，並檢查 src/ 與 docs/ 的程式架構。
我想將這套「三合一 LINE 校務系統（公告派報＋教師收件＋會議簽到）」部署到我們學校。
請先向我確認：
1. 貴校名稱與公務信箱網域（例如 @xxsh.edu.tw）
2. 這次要啟用哪幾個 LIFF 模組（公告派報 / 教師文件收件 / 會議簽到）
3. 會議簽到要共用主試算表，還是獨立另一份簽到試算表
確認後再一步步引導我收集必要的 Google Sheet ID、Drive Folder ID、API Key、LINE Token 與 LIFF ID，幫我完成客製化修改、部署與驗收測試。
```

---

## 1. 三合一 LIFF 架構與模組隔離原則（AI 必讀）

本系統採用 **100% 免費無伺服器架構**（Google Apps Script + GitHub Pages / Vercel）：
- **單一 LINE 官方帳號（Messaging API）** 與 **單一 LINE Login Channel（同 Provider）**
- **單一 GAS Web App 統一路由後端**（[`src/Code.gs`](../src/Code.gs) 負責分流）
- **單一全校教師主檔 `Teacher_List`**（一次綁定，三系統通用）
- **三個完全獨立的前端 LIFF、管理員權限、資料表與報表**

```mermaid
flowchart LR
    U[教師 / 處室 / 管理員] -->|私訊 / 卡片 / 位置| BOT[LINE Bot Webhook]
    U -->|LIFF 1| L1[docs/liff.html<br/>GitHub Pages]
    U -->|LIFF 2| L2[school-inbox/index.html<br/>Vercel / 靜態託管]
    U -->|LIFF 3| L3[docs/checkin.html<br/>GitHub Pages]

    BOT --> R[GAS Web App doGet / doPost<br/>src/Code.gs]
    L1 --> R
    L2 --> R
    L3 --> R

    R --> M1[公告派報<br/>Code.gs]
    R --> M2[教師收件<br/>InboxModule.gs]
    R --> M3[會議簽到<br/>CheckInModule.gs]

    M1 & M2 & M3 --> TL[(主試算表 Teacher_List A~J)]
    M1 --> S1[(Raw_Messages / Digest_Summaries)]
    M2 --> S2[(科別總控表 / 處室派發項目 / 全校總覽<br/>+ 各科獨立試算表 & Drive)]
    M3 --> S3[(會議設定 / 簽到紀錄 / 簽到管理員名單<br/>可用 CHECKIN_SPREADSHEET_ID 獨立)]
```

### 1.1 完整檔案清單與職責

| 檔案路徑 | 執行環境 | 模組 | 職責 |
| :--- | :--- | :--- | :--- |
| `src/appsscript.json` | GAS | 共用 | 專案設定（`timeZone: "Asia/Taipei"`、`runtimeVersion: "V8"`、`webapp.access: "ANYONE_ANONYMOUS"`）。 |
| `src/Code.gs` | GAS | 路由＋公告 | `onOpen`、`doGet`、`doPost` 統一路由；LINE Webhook 處理、Flex 卡片選單、公告派報、Gemini 摘要、分眾寄信、D 欄標籤編輯器 API。 |
| `src/InboxModule.gs` | GAS | 教師收件 | 多科分流、Drive 實檔巡查、處室派發與彙整、AI 待整理歸檔、4 層繳交統計（個人進度 / 看板 API / 矩陣報表 / 截止前提醒）、15 分鐘 CSV 下載。 |
| `src/CheckInModule.gs` | GAS | 會議簽到 | 四合一簽到（`純QR` / `GPS自動` / `GPS+QR備援` / `QR+GPS雙重`）、CacheService 快取、LINE 位置訊息簽到、簽到管理員指令、15 分鐘 CSV 下載。 |
| `src/LiffApp.html` | GAS HTML | 公告派報 | GAS Web App 備援版發文工作台（未設 `LIFF_ID` 時由 `doGet()` 提供）。 |
| `src/MemberTagEditor.html` | GAS HTML | 共用 | 試算表側邊欄：即時搜尋並直寫 `Teacher_List` D 欄身分標籤。 |
| `src/QRCodeDialog.html` | GAS HTML | 會議簽到 | 試算表彈窗：顯示與下載已啟用會議的現場 QR Code。 |
| `src/ReportDialog.html` | GAS HTML | 會議簽到 | 試算表彈窗：呼叫 `checkinGenerateAttendanceReport()` 產出歷次出席矩陣。 |
| `docs/liff.html` | GitHub Pages | **LIFF 1** | **正式公告發文工作台**（避免 GAS 雙層 iframe 沙盒問題）。支援由網址 `?liffId=...&gasUrl=...` 自動設定。 |
| `docs/checkin.html` | GitHub Pages | **LIFF 3** | **正式會議簽到前端**（LocalStorage 0 秒秒開、`scanCodeV2`、GPS、分權管理看板、會議設定）。支援自動帶參數或本機設定卡片。 |
| 獨立 `school-inbox` Repo | Vercel / Pages | **LIFF 2** | **教師文件收件前端**（含純前端 Canvas 壓縮與 PDF 1.4 照片打包、個人進度、召集人統計看板與一鍵催交）。 |
| `linebot_school_template.xlsx` | 範本 | 主表範本 | 主試算表初始範本。 |
| `school_inbox_subject_template.xlsx` | 範本 | 收件範本 | 各科獨立收件試算表範本（6 張工作表）。 |

### 1.2 選用啟用與權限隔離不變量
- **按需啟用**：省略 `INBOX_LIFF_ID` 或 `CHECKIN_LIFF_ID` 時，LINE Bot 的 Flex 卡片選單與 Quick Reply 會自動隱藏對應入口，不報錯、不影響其他模組。
- **嚴格權限分離**：
  - 公告派報管理員：僅檢查 Script Property `ADMIN_USER_ID`。
  - 教師收件召集人：僅檢查各科 `系統設定.REPORT_LINE_USER_ID`（`ADMIN_USER_ID` 具全校總覽權）。
  - 會議簽到管理員：僅檢查 `簽到管理員名單`（相容舊名 `管理員名單`）與各場次 `會議管理員` 欄位，**不繼承 `ADMIN_USER_ID`**。
- **命名空間隔離**：GAS 全域共處同一命名空間，所有收件函式/常數皆須以 `inbox` / `INBOX_` 開頭，所有簽到函式/常數與 CacheService key 皆須以 `checkin` / `CHECKIN_` 開頭；新增程式碼後務必檢查零重複宣告。

---

## 2. 跨校客製化檢查清單

AI 協助新學校部署時，請依序確認與替換：

1. **校名與系統顯示文字**：搜尋 `src/Code.gs`、`src/LiffApp.html`、`docs/liff.html`、`src/MemberTagEditor.html` 中的 `校務通報秘書`、`校務通報`、`校務通報管理`、`學校召集人群組`，替換為貴校名稱。
2. **信箱網域範例**：將 `bindTeacherProfile()` 與 `sendWelcomeAndBindingPrompt()` 中的範例信箱改為貴校網域。
3. **派報時段（選填）**：預設為 `runDigest1200()` 與 `runDigest1600()`；可依需求新增時段並同步調整 Triggers。
4. **時區設定**：預設全專案使用 `Asia/Taipei`（`appsscript.json`、`INBOX_TZ`、`CHECKIN_TZ`）。
5. **群組內部事項過濾（選填）**：於 `src/Code.gs` 的 `analyzeAndSummarizeWithGemini()` Prompt 與 `isInternalConvenorText()` 調整不對外公告的關鍵字。
6. **公開 Repo 資安檢查**：切勿將真實 `LINE_CHANNEL_ACCESS_TOKEN`、`GEMINI_API_KEY`、私人試算表 ID 或 `.clasp.json` commit 進公開 Repo。

---

## 3. Google 試算表資料庫精確規格（Strict Schema）

### 3.1 主試算表共用主檔：`Teacher_List`（10 欄 A～J）

| 欄 (Index) | 標題 | 型態與說明 |
| :--- | :--- | :--- |
| A (0) | `教師姓名 (Name)` | 真實姓名（三系統比對主鍵之一） |
| B (1) | `電子信箱 (Email)` | 公告派報收件信箱；亦可用於公告與簽到綁定驗證 |
| C (2) | `接收通知 (IsActive)` | `TRUE` / `FALSE`（群組未建檔發言人自動新增時預設 `FALSE`） |
| D (3) | `科別/處室/身分標籤 (Department / Role_Tags)` | 多標籤以逗號 `,` 或頓號 `、` 分隔；同時供「公告分眾」與「簽到應到對象」比對 |
| E (4) | `備註說明 (Notes)` | 備註或匯入紀錄 |
| F (5) | `LINE UID (user_id)` | `U` 開頭 33 碼；三系統共用身分識別碼 |
| G (6) | `LINE 暱稱 (display_name)` | LINE 顯示名稱 |
| H (7) | `綁定時間 (bound_at)` | `yyyy-MM-dd HH:mm:ss` |
| I (8) | `薪資識別碼 (末3碼)` | 簽到系統綁定驗證碼（1～2 碼自動 `padStart(3, '0')`）；留空亦可改用 Email 綁定 |
| J (9) | `綁定狀態 (bind_status)` | 建議填入動態公式 `=IF(F2="","未綁定","已綁定")`；程式寫入時**若該格已有公式會自動保留不覆寫** |

> **智慧年級導師比對 (`doesTagMatchTeacherTag`)**：D 欄填入 `高一忠導師`、`高一孝導師` 等時，公告 LIFF 自動產生 **`全高一導師`** 選項（同理支援 `全高二導師`～`全國三導師`、`全體導師`）。

### 3.2 公告派報工作表（位於主試算表）
- **`Raw_Messages`（14 欄 A～N）**：`message_id`, `timestamp`, `user_id`, `display_name`, `department`, `official_sender`, `message_type`, `content`, `drive_file_id`, `drive_file_url`, `session_group_id`, `is_processed`, `batch_tag`（投稿標記 `DIRECT_POST`）, `target_audience`（預設 `ALL` 或標籤逗號字串）。
- **`Digest_Summaries`（9 欄 A～I）**：`digest_id`, `send_time`, `time_slot`, `category`, `topic_title`, `summary_body`, `attachments_count`, `recipients_count`, `status`。

### 3.3 教師文件收件工作表（主控表 ＋ 各科獨立表）

**主試算表管理分頁**（執行 `inboxSetupSheets()` 自動建立）：
- **`科別總控表`**：`subject_id`, `subject_name`, `coordinator_name`, `spreadsheet_id`, `active`
- **`處室派發項目`**：`office_name`, `target_subjects`, `task_id`, `task_name`, `target_folder_name`, `deadline`, `status`, `required_teachers`, `last_dispatched_at`
- **`全校缺交總覽`**：`check_date`, `office_name`, `subject_id`, `subject_name`, `task_id`, `task_name`, `deadline`, `submitted_count`, `missing_count`, `missing_names`
- **`全校繳交統計總表`**：由 `inboxGenerateMatrixReport()` 動態生成。

**各科獨立試算表**（複製 `school_inbox_subject_template.xlsx`，並授予 GAS 部署帳號「編輯者」權限）：
- **`教師名單`**：`teacher_id`, `name`, `line_user_id`, `group`, `active`（首次登入若主表 `Teacher_List` 已有同名且已綁定唯一 UID，系統會自動同步綁定）
- **`收件項目`**：`task_id`, `task_name`, `target_folder_name`（支援多層路徑如 `115上/段考`）, `deadline`（`yyyy-mm-dd`）, `status`（`OPEN`/`開放`/`開啟`）, `required_teachers`（`ALL` 或 `teacher_id` 清單）, `office_name`
- **`收件紀錄`**：`timestamp`, `teacher_id`, `teacher_name`, `task_id`, `original_filename`, `saved_filename`, `file_id`, `file_url`, `sort_status`, `folder_name`, `drive_folder_id`
  - **手動狀態相容設計（不改欄位）**：紙本已交與免交標記寫入 `file_id` 與 `sort_status` 為 `MANUAL_PAPER` / `MANUAL_EXEMPT`，備註存於 `saved_filename`。
- **`缺交統計`**：`check_date`, `task_id`, `task_name`, `deadline`, `submitted_count`, `missing_count`, `missing_names`（採「Drive 實檔 ∪ 收件紀錄 ∪ 手動標記」判定）
- **`本科公告`**：`date`, `source`, `content`, `is_reported`
- **`系統設定`**：Key / Value：
  - `DRIVE_FOLDER_ID`、`REPORT_LINE_USER_ID`、`REPORT_EMAIL`、`REPORT_CHANNEL`（`LINE`/`EMAIL`/`BOTH`）
  - `INBOX_FOLDER_NAME`（預設 `_待整理_Inbox`）
  - `USE_TEACHER_SUBFOLDER`（預設 `TRUE`：項目資料夾下自動建「教師姓名」子資料夾）
  - `REQUIRE_BIND_CODE`（預設 `TRUE`）
  - `AI_INCLUDE_FILE_CONTENT`（預設 `FALSE`）
  - `AUTO_REMIND_TEACHERS`（預設 `TRUE`：啟用每日 08:30 截止前自動私訊未交教師）
  - `REMIND_DAYS_BEFORE`（預設 `1`：於截止前 N 天及當天各提醒一次，每人每日最多 1 封）
- **`繳交統計矩陣`**（執行 `inboxGenerateMatrixReport()` 自動生成）：教師 × 項目著色矩陣（綠準時／黃逾期／藍紙本／灰免交／紅缺交）。

### 3.4 會議簽到工作表（位於主試算表，或獨立 `CHECKIN_SPREADSHEET_ID`）
執行 `checkinSetupSheets()` 自動建立：
- **`會議地點與時間設定`（12 欄 A～L）**：`會議名稱`, `簽到日期/星期`（`yyyy/MM/dd` 或 `週一`～`週日`）, `開始時間`, `結束時間`, `現場驗證碼`, `啟用狀態`（`啟用`/`停用`）, `應到對象`（`全體` 或對應 `Teacher_List` D 欄標籤/姓名）, `會議管理員`（姓名，逗號分隔）, `簽到模式`（`純QR` / `GPS自動` / `GPS+QR備援` / `QR+GPS雙重`）, `會場緯度`, `會場經度`, `允許半徑(公尺)`（預設 `100`）。
- **`簽到紀錄`（9 欄 A～I）**：`簽到時間`, `會議名稱`, `教師姓名`, `LINE User ID`, `簽到狀態`（`成功` / `管理員代簽`）, `驗證訊息`, `距離紀錄`, `GPS座標`, `簽到方式`。
- **`簽到管理員名單`**（相容舊名 `管理員名單`）：`管理員姓名`, `LINE User ID`。

---

## 4. Google Apps Script (GAS) 部署與 Script Properties

### 4.1 `clasp` 部署注意事項
- 建議 `.clasp.json` 設定 `"rootDir": "src"`，並將 `.clasp.json` 保留在 `.gitignore`。
- **禁止同時存在 `程式碼.js` 與 `Code.gs`**（會造成重複函式錯誤）。
- **跨網域部署限制**：若試算表擁有者為學校 Workspace 帳號、而本機 `clasp` 登入外部 Gmail，仍可 `clasp push --force`，但 `clasp deploy` 會出現 `Only users in the same domain as the script owner may deploy this script.`。此時需由擁有者帳號於 Apps Script 網頁介面點 **部署 → 管理部署作業 → 編輯 → 新版本 → 部署**（維持同一個 `/exec` 網址不變）。
- Web App 部署必選：**執行身分＝我**、**誰可以存取＝所有人 (Anyone)**。

### 4.2 Script Properties 完整清單
| Key | 必填 | 模組 | 說明 |
| :--- | :--- | :--- | :--- |
| `LINE_CHANNEL_ACCESS_TOKEN` | **是** | 共用 | Messaging API Channel Long-lived Token |
| `GEMINI_API_KEY` | **是** | 公告 / 收件 | Google AI Studio API Key |
| `DRIVE_FOLDER_ID` | **是** | 公告 | 公告附件 Google Drive 資料夾 ID |
| `ADMIN_USER_ID` | 建議 | 公告 / 收件 | 管理員 LINE User ID（不影響簽到權限） |
| `TARGET_GROUP_ID` | 選填 | 公告 | 限定監聽單一群組 ID；留空監聽全部加入群組 |
| `SPREADSHEET_ID` | 選填 | 共用 | 綁定試算表執行時可不填；獨立專案時必填主表 ID |
| `LINE_LOGIN_CHANNEL_ID` | 選填 | 收件 | 用於驗證 ID Token；未填時會自動從 `INBOX_LIFF_ID` 或 `LIFF_ID` 擷取 `-` 前綴 |
| `LIFF_ID` | 建議 | **LIFF 1** | 公告發文工作台 LIFF ID |
| `INBOX_LIFF_ID` | 選填 | **LIFF 2** | 教師文件收件 LIFF ID（設定後顯示按鈕與卡片） |
| `CHECKIN_LIFF_ID` | 選填 | **LIFF 3** | 會議簽到 LIFF ID（設定後顯示按鈕與卡片） |
| `CHECKIN_SPREADSHEET_ID` | 選填 | 簽到 | 獨立簽到試算表 ID；未填時預設放在主試算表 |

---

## 5. HTTP API 統一路由契約（`doGet` / `doPost`）

> **⚠️ CORS 關鍵規則**：所有 LIFF 前端對 GAS 的 `fetch POST` 必須使用 `Content-Type: text/plain;charset=utf-8`（不可使用 `application/json`，否則瀏覽器會觸發 GAS 不支援的 `OPTIONS` 預檢而失敗）。

### 5.1 `doGet(e)` 端點
| Query 參數 | 模組 | 行為 |
| :--- | :--- | :--- |
| `action=downloadReport&token=...` | 簽到 | 驗證 15 分鐘有效快取 `CHECKIN_REPORT_DL_<token>`，下載 UTF-8 BOM 會議出席報表 CSV。 |
| `action=downloadInboxStats&token=...` | 收件 | 驗證 15 分鐘有效快取 `INBOX_REPORT_DL_<token>`，下載 UTF-8 BOM 繳交統計矩陣 CSV。 |
| `page=member-editor` | 共用 | 開啟 `MemberTagEditor.html`。 |
| 其他 | 公告 | 開啟備援版 `LiffApp.html`。 |

### 5.2 `doPost(e)` 端點分流順序
1. **`json.liffApiAction`（LIFF 1 — 公告）**：
   `resolveLiffContext`、`previewAudienceRecipients`、`submitLiffPost`、`updateLiffPost`、`deleteLiffPost`、`generateLiffAiDigestPreview`
2. **`json.action` ∈ `INBOX_API_ACTIONS`（LIFF 2 — 收件，皆須驗證 `idToken`）**：
   - `init`：回傳綁定身分、科別、各項目個人 `myStatus`、以及 `canViewStats` / `isSchoolAdmin` / `manageableSubjects`。
   - `upload`：上傳檔案（含前端打包之 A4 PDF，上限 15 MB）至項目資料夾（與姓名子資料夾）。
   - `stats`：回傳各科完成率、各項目已繳／未繳明細與 Drive 實檔聯集狀態。
   - `remind`：推播私訊催交提醒給勾選之已綁定缺交教師。
   - `manualStatus`：標記 `PAPER` / `EXEMPT` / `CLEAR` 並即時重算缺交統計。
   - `exportStatsCsv`：產生 15 分鐘有效之 CSV 下載連結。
3. **`json.action` ∈ `CHECKIN_API_ACTIONS`（LIFF 3 — 簽到）**：
   `getInitialData`、`bindUser`（接受 `verifyCode` 為末 3 碼或公務 Email）、`processQrCheckIn`、`processGpsAutoCheckIn`、`getAdminDashboardData`、`adminManualCheckIn`、`sendReminders`、`getMeetingSettingsData`、`saveMeetingSetting`、`toggleMeetingStatus`
4. **`json.events`（LINE Bot Webhook）**：
   - `message.type === 'location'` → 轉交 `checkinHandleLocationMessage_` 執行 GPS 位置簽到。
   - `!missing ...` → 轉交 `inboxHandleMissingCommand_` 巡查 Drive 缺交並附 CSV 連結。
   - `會議簽到` / `簽到` / `!checkin` / `簽到選單` / `索取條碼` / `簽到概況` / `未簽到名單` / `簽到報表` / `報表：<會議>` / `簽到快取` → 轉交 `checkinHandleChatQuery_`。
   - 其餘文字 → 由 `Code.gs` 處理公告、預覽、綁定與選單。

---

## 6. 前端託管與 LINE Developers 三 LIFF 設定規則

> **⚠️ 避坑指南**：切勿把 `script.google.com/macros/s/.../exec` 當作主要 LIFF `Endpoint URL`（雙層 iframe 沙盒會導致 `liff.login()` 無限跳轉）。一律使用 GitHub Pages 或 Vercel 等純靜態 HTTPS 網站。

1. **GitHub Pages**（託管本 Repo 的 `/docs`）：
   - Source：`Deploy from a branch` → Branch `main` / Folder **`/docs`**
   - 產生網址不可含 `/docs/`：
     - `https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/liff.html`
     - `https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/checkin.html`
   - 後端產生連結時會自動帶入 `?liffId=...&gasUrl=...`，並寫入 `localStorage`；兩個前端皆支援 `liff.state` 巢狀參數解析（`.replace(/^[^?]*\?/, '')`）。若要從 Rich Menu 不經 Bot 直接開啟，再將公開的 `DEFAULT_LIFF_ID` / `DEFAULT_GAS_URL` 填入 HTML。
2. **LINE Developers（同 Provider 雙 Channel）**：
   - **Messaging API Channel**：`Webhook URL` = GAS `/exec` URL，開啟 `Use webhook`，關閉自動回應訊息，允許加入群組。
   - **LINE Login Channel（Published）**：
     - **`Callback URL`**：必須完整列出全部 3 個 LIFF 前端網址（不可刪既有網址）。
     - **`LIFF` 分頁**：依序建立 3 個 LIFF App（`Full`、`openid` + `profile`、`On (aggressive)`）；其中 **會議簽到系統務必開啟 `Scan QR = On`**。
     - 建議同時核對 `school-inbox` 前端 `index.html` 的 `LIFF_ID` 與 `GAS_URL` 是否與目前正式環境一致。

---

## 7. 排程與快取不變量

| 排程函式 | 建議時間 | 用途 |
| :--- | :--- | :--- |
| `runDigest1200` | 每日 11:00–12:00 / 12:00–13:00 | 公告中午半日派報 |
| `runDigest1600` | 每日 16:00–17:00 | 公告下午半日派報 |
| `inboxRunScheduledJobs` | 每 5 分鐘（由 `inboxInstallTriggers()` 建立） | 07:50 晨間巡查、08:00 早報、**08:30 截止前未交教師提醒**、17:00 晚報、18:00 AI 歸檔、18:10 晚間巡查 |

- `inboxRunOnce_` 與 `INBOX_REMINDED_<date>_<hash>` 確保排程具備冪等性，不會重複發報或重複催交。
- `CheckInModule.gs` 所有 `CacheService` 鍵皆有 `CHECKIN_` 前綴（TTL 20 分鐘）；修改教師名單或會議設定後務必清除對應快取（選單提供 `checkinClearAllCaches()`）。

---

## 8. 部署完成驗收檢核表 (Verification Checklist)

- [ ] **GAS 核心測試**：執行 `testSendEmailToAdmin()` 收到零亂碼 HTML 測試信；執行 `testGeminiApi()` 回傳正常 JSON。
- [ ] **試算表選單與欄位**：重整主試算表出現 `校務通報管理`（含「教師收件管理」與「會議簽到管理」子選單）；`Teacher_List` 具 A～J 10 欄且 J 欄公式正常。
- [ ] **LINE Bot 卡片選單**：私訊 Bot 出現已啟用模組的 Flex 卡片與 Quick Reply 按鈕，未啟用的模組自動隱藏。
- [ ] **LIFF 1（公告）**：可開啟發文、選指定標籤即時計算人數、編輯與撤回。
- [ ] **LIFF 2（收件）**：
  - [ ] 一般教師看到「我的繳交進度」，且**看不到**「📊 繳交統計」分頁。
  - [ ] 上傳多張照片時自動出現合併為 A4 PDF 選項，可調順序/旋轉，成功存入項目資料夾並更新個人進度。
  - [ ] 召集人／管理員可展開明細、一鍵催交、標記紙本／免交、匯出 15 分鐘 CSV，且試算表可產生 `繳交統計矩陣`。
- [ ] **LIFF 3（簽到）**：
  - [ ] 開頁秒開、支援 `Scan QR` / 手動驗證碼 / GPS 自動定位與 LINE 傳送位置簽到。
  - [ ] **權限隔離驗證**：純公告 `ADMIN_USER_ID` 若未加入 `簽到管理員名單`，無法使用簽到管理看板與 `簽到概況` / `未簽到名單` 指令。
- [ ] **排程確認**：Apps Script 觸發條件頁已存在 `runDigest1200`、`runDigest1600` 與（選用）`inboxRunScheduledJobs`。
