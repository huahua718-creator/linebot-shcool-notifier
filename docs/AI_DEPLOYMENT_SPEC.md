# 🤖 他校教師快速部署 AI 執行規格書（AI Deployment & Customization Specification）

> **文件用途**：本文件專為協助「他校資訊組長、行政同仁或教師」**搭配 AI 助理（如 Antigravity、Gemini、Claude、ChatGPT 等）**快速完成本系統之**跨校複製、客製化修改、LINE Bot + LIFF + Google Sheets/GAS 自動化部署**而設計。
>
> 請直接將整個專案與本規格書交給您的 AI 助理，並提供貴校名稱、網域或 API 金鑰設定需求即可開始部署。

---

## 1. 系統核心架構總覽（AI 必讀）

本系統採用 **100% 零主機伺服器費用架構**（Google Apps Script + GitHub Pages）：

| 層級 | 技術與檔案 | 職責 |
| :--- | :--- | :--- |
| **前端 LIFF 工作台** | [`docs/liff.html`](../docs/liff.html)（GitHub Pages） | **推薦 LIFF Endpoint**（無 Google 雙層 iframe 沙盒問題，`liff.init()` / `liff.login()` 100% 原生相容）。提供教師發文、附件上傳、發送對象標籤篩選、預覽與修改撤回。 |
| **GAS 備援前端** | [`src/LiffApp.html`](../src/LiffApp.html) | 當未設定 `LIFF_ID` 時由 `doGet()` 提供，使用 HMAC 簽章憑證免密識別教師。 |
| **試算表側邊欄** | [`src/MemberTagEditor.html`](../src/MemberTagEditor.html) | Google 試算表自訂選單開啟之側邊欄，支援輸入/點選標籤、即時搜尋姓名並**直接寫入 `Teacher_List` D 欄**。 |
| **後端核心引擎** | [`src/Code.gs`](../src/Code.gs) | 處理 LINE Webhook (`doPost`)、LIFF HTTP JSON API (`handleLiffHttpApi`)、Web App (`doGet`)、Gemini 智慧摘要與網址擷取、分眾 Email 派報 (`sendTargetedDigests`)、試算表選單 (`onOpen`)。 |
| **資料庫** | Google Sheets（含 `Teacher_List`、`Raw_Messages`、`Digest_Summaries`） | 單一主檔架構：`Teacher_List` 同時管理教師 Email、LINE UID 與 D 欄身分標籤。 |

---

## 2. 跨校客製化調整清單（AI 需協助確認並替換之文字）

當為新學校部署時，AI 應搜尋 [`src/Code.gs`](../src/Code.gs)、[`src/LiffApp.html`](../src/LiffApp.html)、[`docs/liff.html`](../docs/liff.html) 與 [`src/MemberTagEditor.html`](../src/MemberTagEditor.html) 中的以下預設校名與文案，並依貴校需求調整：

1. **學校 / 系統顯示名稱替換**：
   - 搜尋預設字串：`校務通報秘書`、`校務通報`、`校務通報管理`、`學校召集人群組`
   - 替換為貴校專屬名稱（例如：`〇〇高中通報秘書`、`〇〇校務通報`、`〇〇通報管理`）
2. **定時派報時段調整（選填）**：
   - 預設函式為 `runDigest1200()`（`中午 12:00`）與 `runDigest1600()`（`下午 16:00`）。
   - 若他校需要不同時段（如 `08:30` 或 `17:00`），可於 `src/Code.gs` 新增 `runDigestHHMM()` 並搭配 Apps Script 時間觸發器。
3. **群組內部事項過濾準則（選填）**：
   - 在 `analyzeAndSummarizeWithGemini()` Prompt 與 `isInternalConvenorText()` 中，可依貴校群組性質調整「僅限內部討論不對外轉發」之關鍵字與判斷規則。
4. **預設測試範例（選填）**：
   - 在 `bindTeacherProfile()` 與 `sendWelcomeAndBindingPrompt()` 中將範例信箱 `daming@school.tp.edu.tw` 改為貴校公務信箱網域（例如 `@xxsh.ntpc.edu.tw`）。

---

## 3. Google 試算表結構規格（單一主檔原則）

AI 或使用者建立 Google 試算表後，系統執行 `ensureAllSheetSchemas()` 會自動補齊必要欄位；請確認包含以下 3 個主要工作表（**不再需要額外的 `Member_Directory`**）：

### 3.1 `Teacher_List`（全校教師與發言人唯一主檔，共 8 欄 A～H）
| 欄 | 英文識別 | 標題名稱 | 說明與格式 |
| :--- | :--- | :--- | :--- |
| A | `name` | `教師姓名 (Name)` | 真實姓名 |
| B | `email` | `電子信箱 (Email)` | 接收彙整通報之 Email（可留空待教師綁定） |
| C | `is_active` | `接收通知 (IsActive)` | `TRUE` 啟用寄信；群組未綁定人員自動建立時為 `FALSE` |
| D | `department` | `科別/處室/身分標籤 (Department / Role_Tags)` | **核心篩選欄位**：多身分請以逗號或頓號分隔，例如：`教務主任, 自然科`、`高一忠導師, 數學科` |
| E | `notes` | `備註說明 (Notes)` | 備註或匯入紀錄 |
| F | `user_id` | `LINE UID (user_id)` | LINE User ID（`U...` 33 碼），綁定或群組發言自動寫入 |
| G | `display_name` | `LINE 暱稱 (display_name)` | LINE 顯示名稱 |
| H | `bound_at` | `綁定時間 (bound_at)` | 綁定或最後更新時間 |

> **智慧年級導師與科別比對規則 (`doesTagMatchTeacherTag`)**：
> - 若 D 欄寫 `高一忠導師`、`高一孝導師`，系統會自動產生群組選項 **`全高一導師`** 並同時匹配該年級所有班導師；同理支援 **`全高二導師`、`全高三導師`、`全國一導師`、`全國二導師`、`全國三導師`、`全體導師`**。
> - 非導師標籤（如 `自然科`）可匹配 `自然科教師` / `自然科老師`。

### 3.2 `Raw_Messages`（待彙整與歷史訊息日誌，共 14 欄 A～N）
`A`: `message_id` ｜ `B`: `timestamp` ｜ `C`: `user_id` ｜ `D`: `display_name` ｜ `E`: `department` ｜ `F`: `official_sender` ｜ `G`: `message_type` ｜ `H`: `content` ｜ `I`: `drive_file_id` ｜ `J`: `drive_file_url` ｜ `K`: `session_group_id` ｜ `L`: `is_processed` ｜ `M`: `batch_tag`（LIFF/私訊投稿為 `DIRECT_POST`）｜ `N`: `target_audience`（預設 `ALL`，分眾為標籤逗號字串如 `全高一導師,自然科`）。

### 3.3 `Digest_Summaries`（派報成功紀錄，共 9 欄 A～I）
`digest_id`, `send_time`, `time_slot`, `category`, `topic_title`, `summary_body`, `attachments_count`, `recipients_count`, `status`。

---

## 4. Google Apps Script (GAS) 部署與參數規格

### 4.1 Apps Script 檔案清單（檔名須完全相符）
1. `Code.gs`（或預設的 `程式碼.js`）⬅️ 貼入 `src/Code.gs`
2. `LiffApp.html` ⬅️ 新增 HTML 檔，貼入 `src/LiffApp.html`
3. `MemberTagEditor.html` ⬅️ 新增 HTML 檔，貼入 `src/MemberTagEditor.html`

> **⚠️ 若使用 `clasp` 自動化部署注意事項**：
> - 勿同時保留 `程式碼.js` 與 `Code.gs`（會導致函式重複宣告）。若原本專案已有 `程式碼.js`，請直接覆蓋 `程式碼.js`。
> - `appsscript.json` 須設定 `"webapp": { "executeAs": "USER_DEPLOYING", "access": "ANYONE_ANONYMOUS" }` 與 `"timeZone": "Asia/Taipei"`。
> - 若試算表與指令碼位於學校 Google Workspace 網域且 `clasp` 使用外部 Gmail 帳號，會無法遠端執行 `clasp deploy`（`Only users in the same domain as the script owner may deploy this script`），此時仍可 `clasp push -f`，最後一步需由學校帳號本人在 Apps Script 網頁介面點擊「管理部署作業 > 建立新版本」。

### 4.2 Script Properties（指令碼屬性）設定表
| Key | 必填 | 說明 |
| :--- | :--- | :--- |
| `LINE_CHANNEL_ACCESS_TOKEN` | **是** | Messaging API Channel 的 Long-lived Token |
| `GEMINI_API_KEY` | **是** | Google AI Studio API Key（動態優先選用 `gemini-flash-lite-latest` 並自動降級備援） |
| `DRIVE_FOLDER_ID` | **是** | 存放圖片與 PDF 附件的 Google Drive 資料夾 ID |
| `ADMIN_USER_ID` | 建議 | 管理員 LINE User ID（僅此帳號開放審核、剔除、試寄、即時派報、查詢狀態指令） |
| `LIFF_ID` | 建議 | LINE Login Channel 建立之 LIFF ID（格式：`200xxxxxxx-xxxxxxxx`） |
| `TARGET_GROUP_ID` | 選填 | 若只監聽單一特定群組可填入群組 ID；留空則監聽所有加入之群組 |

---

## 5. GitHub Pages + LINE Developers（LIFF）聯動規格

> **⚠️ 架構關鍵避坑指南**：
> 切勿直接依賴 Google Apps Script 網址（`script.google.com/macros/s/.../exec`）作為主要 LIFF `Endpoint URL` 的登入頁！因 GAS 會將網頁包在 `script.googleusercontent.com` 雙層 iframe 中，會導致 `liff.init()` 遺失授權參數或造成 `liff.login()` 無限跳轉迴圈。

### 5.1 啟用 GitHub Pages 託管 `docs/liff.html`
1. 將專案 Fork 或 Push 至教師自己的 GitHub Repository。
2. 至 GitHub Repo **Settings ➡️ Pages**：
   - Source：`Deploy from a branch`
   - Branch：`main`、Folder：**`/docs`** ➡️ Save。
3. 取得的 LIFF Endpoint 正式網址為：
   `https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/liff.html`
   *(注意：網址路徑中不可包含 `/docs/`)*
4. **選用（支援 Rich Menu 靜態開啟）**：在 `docs/liff.html` 中填入 `DEFAULT_LIFF_ID` 與 `DEFAULT_GAS_URL`；若僅透過 Bot 選單【開啟LIFF發文】點擊進入，Bot 會自動透過 URL 參數傳遞 `gasUrl` 與 `liffId` 並存入 `localStorage`，無需修改 HTML 檔案。

### 5.2 LINE Developers Console 雙 Channel 設定
必須在**同一個 Provider** 下具備兩個 Channel（否則不同 Channel 的 `userId` 會不一致）：

1. **Messaging API Channel（機器人本體）**：
   - **Webhook URL**：填入 GAS Web App 部署網址 `https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`
   - 開啟 **Use webhook**，於 Official Account 後台關閉自動回應訊息並允許加入群組。
2. **LINE Login Channel（LIFF 頁面所在位置，Messaging API 下方沒有 LIFF！）**：
   - 狀態須切換為 **Published（已發布）**。
   - **`LINE Login` 分頁 ➡️ `Callback URL`**：填入 `https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/liff.html`。
   - **`LIFF` 分頁 ➡️ Add**：
     - Size：`Full`
     - Endpoint URL：`https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/liff.html`
     - Scopes：**`profile`、`openid`**
     - Bot link feature：`On (Aggressive)`，並關聯上述 Messaging API 官方帳號。
   - 將產生的 **LIFF ID** 填回 GAS 指令碼屬性 `LIFF_ID`。

---

## 6. 部署完成驗證檢核表 (Verification Checklist)

1. **GAS 測試函式驗證**：
   - 執行 `testSendEmailToAdmin()` ➡️ 確認管理員收到無亂碼且含測試超連結之精簡 HTML 郵件（手機長按可直接看重點）。
   - 執行 `testGeminiApi()` ➡️ 確認 Gemini 回傳正常 JSON。
2. **試算表選單驗證**：
   - 重新整理試算表，確認出現 **`校務通報管理`（或貴校自訂名稱）** ➡️ 打開 **教師身分標籤編輯器（寫入 D 欄）**，測試搜尋教師並點擊加入/移除標籤。
3. **LINE Bot 權限與私訊隔離驗證**：
   - 管理員私訊傳送 `!id`、`!status`、`!preview`、`!members` 正常運作。
   - 一般教師點擊僅看見 **`開啟LIFF發文`、`發布公告`、`預覽信件`、`身分綁定 / 修改Email`、`我的ID`**，無法使用管理員指令。
4. **LIFF 與分眾發送驗證**：
   - 點擊 **`開啟LIFF發文`**，測試發布一篇對象為「指定某身分標籤」的公告，確認右下人數計算正確，並可切換至「預覽與修改」分頁編輯內文、調整發送對象及撤回刪除。
5. **排程觸發器驗證**：
   - 於 Apps Script 建立 `runDigest1200` 與 `runDigest1600` 每日定時觸發器，並確認無待處理訊息時自動略過不寄空信。
