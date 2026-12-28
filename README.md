# 🏫 學校 LINE Bot 三合一智慧校務系統（公告派報・教師收件・會議簽到）

> 一套專為學校與機關設計的 **100% 免費、零主機成本、三 LIFF 職責分離** LINE 官方帳號整合系統。  
> 共用**同一個 LINE Bot、同一個 Google Apps Script (GAS) 後端部署、以及單一全校教師主檔 `Teacher_List`**，同時提供三大獨立運作、權限互不干涉的校務工具：
>
> 1. **📢 校務公告派報 LIFF**（群組監聽＋Gemini AI 摘要＋分眾 Email 派報）
> 2. **📁 教師文件收件 LIFF**（各科獨立試算表自治＋照片自動打包 A4 PDF＋4 層繳交統計與催交）
> 3. **📍 會議簽到系統 LIFF**（四合一 GPS / QR Code 簽到＋分權管理看板＋歷次出席報表）

---

## 🤖 給他校教師：搭配 AI 助理一鍵快速部署

如果您想將這套系統複製部署到貴校，只需 **Fork 本專案**（若要啟用「教師文件收件」前端，再搭配獨立收件前端專案），交給您的 AI 程式助理（如 Antigravity、Gemini、Claude、ChatGPT、Cursor），並貼上下方指令：

```text
請先完整閱讀專案中的 docs/AI_DEPLOYMENT_SPEC.md 與 README.md，並確認 src/ 與 docs/ 內的程式結構。
我想將這套「三合一 LINE 校務系統」部署到我們學校：
- 校名：【填入貴校名稱】
- 學校信箱網域：【例如 @xxsh.edu.tw】
- 預計啟用的 LIFF 模組：【校務公告 / 教師收件 / 會議簽到（可只選部分）】
請幫我客製化校名與文案，並一步步引導我完成 Google 試算表、Apps Script (GAS)、前端託管（GitHub Pages / Vercel）與 LINE Developers 三個 LIFF App 的設定與驗證。
```

---

## 🏗️ 三大 LIFF 統一架構（職責分離・權限獨立・可按需啟用）

本系統採用 **「單一 LINE Bot 入口 ＋ 單一 `Teacher_List` 主檔 ＋ 三個完全獨立的 LIFF 與管理權限」** 設計。老師只需加入官方帳號並綁定一次身分，就能順暢使用三個功能；但後台管理、資料表與報表彼此獨立，避免往後管理混亂。

```mermaid
flowchart LR
    U[教師 / 處室 / 管理員<br/>LINE App] -->|私訊指令 / 卡片選單 / 位置| BOT[LINE Messaging API<br/>單一官方帳號]

    U -->|LIFF 1| L1[公告發文工作台<br/>docs/liff.html<br/>GitHub Pages]
    U -->|LIFF 2| L2[教師文件收件<br/>獨立前端 Repo<br/>Vercel / 靜態託管]
    U -->|LIFF 3| L3[會議簽到系統<br/>docs/checkin.html<br/>GitHub Pages]

    BOT --> GAS[Google Apps Script Web App<br/>統一入口路由器 Code.gs]
    L1 -->|liffApiAction| GAS
    L2 -->|init / upload / stats / remind<br/>manualStatus / exportStatsCsv| GAS
    L3 -->|getInitialData / bindUser<br/>QR / GPS / 管理看板 API| GAS

    subgraph Backend [GAS 模組隔離]
        GAS --> M1[Code.gs<br/>公告派報與路由]
        GAS --> M2[InboxModule.gs<br/>多科收件與統計]
        GAS --> M3[CheckInModule.gs<br/>簽到與報表]
    end

    M1 & M2 & M3 --> TL[(共用主檔 Teacher_List<br/>姓名 / Email / D欄標籤<br/>F欄 LINE UID / I欄末3碼)]

    M1 --> D1[(主試算表<br/>Raw_Messages<br/>Digest_Summaries)]
    M2 --> D2[(總控表 + 各科獨立試算表<br/>各科獨立 Drive 資料夾)]
    M3 --> D3[(簽到工作表 / 可選獨立試算表<br/>會議設定 / 簽到紀錄 / 報表)]
```

### 三大 LIFF 模組對照表

| 項目 | 1️⃣ 校務公告派報 | 2️⃣ 教師文件收件 | 3️⃣ 會議簽到系統 |
| :--- | :--- | :--- | :--- |
| **前端頁面與託管** | [`docs/liff.html`](docs/liff.html)（GitHub Pages；另有 [`src/LiffApp.html`](src/LiffApp.html) GAS 備援版） | 獨立靜態前端 Repo `school-inbox`（Vercel 或 GitHub Pages） | [`docs/checkin.html`](docs/checkin.html)（GitHub Pages） |
| **GAS 指令碼屬性** | `LIFF_ID` | `INBOX_LIFF_ID` | `CHECKIN_LIFF_ID`（選填 `CHECKIN_SPREADSHEET_ID`） |
| **後端程式模組** | [`src/Code.gs`](src/Code.gs) | [`src/InboxModule.gs`](src/InboxModule.gs) | [`src/CheckInModule.gs`](src/CheckInModule.gs) |
| **試算表彈窗工具** | [`src/MemberTagEditor.html`](src/MemberTagEditor.html)（D 欄標籤編輯器） | 試算表內建選單（派發／巡查／矩陣／彙整） | [`src/QRCodeDialog.html`](src/QRCodeDialog.html)、[`src/ReportDialog.html`](src/ReportDialog.html) |
| **管理權限來源**（互不重疊） | GAS 屬性 `ADMIN_USER_ID` | 各科 `系統設定.REPORT_LINE_USER_ID`（召集人）＋ `ADMIN_USER_ID` | 簽到 `簽到管理員名單`（相容 `管理員名單`）＋ 各場次 `會議管理員` |
| **資料與報表歸屬** | 主試算表 `Raw_Messages`、`Digest_Summaries` | 主控表（總控／派發／全校缺交總覽／全校繳交統計總表）＋ 各科獨立試算表與 Drive 資料夾 | 主試算表或獨立簽到試算表（`會議地點與時間設定`、`簽到紀錄`、`報表_<會議名>`） |
| **選用啟用機制** | 未設 `LIFF_ID` 時改用 GAS 簽章網址 | 未設 `INBOX_LIFF_ID` 時自動隱藏按鈕與卡片 | 未設 `CHECKIN_LIFF_ID` 時自動隱藏按鈕與卡片 |
| **LINE LIFF 特殊需求** | `Scopes`: `openid`, `profile` | `Scopes`: `openid`, `profile` | `Scopes`: `openid`, `profile` ＋ **`Scan QR = On`** |

> **設計原則**：三個 LIFF 必須建立在**同一個 Provider 的同一個 LINE Login Channel** 下，才能確保同一位老師取得一致的 LINE User ID，實現「**一次綁定，三系統通用**」。

---

## ✨ 三大模組核心特色

### 1️⃣ 校務公告派報 LIFF（[`docs/liff.html`](docs/liff.html) ＋ [`src/Code.gs`](src/Code.gs)）
- **群組監聽＋智慧摘要**：自動攔截指定召集人群組的文字、圖片與 PDF，每日 **12:00 / 16:00** 由 Gemini AI 過濾內部雜談、摘要重點並 **100% 保留所有網址連結**。
- **D 欄智慧分眾派報**：在 `Teacher_List` D 欄維護多身分標籤（例：`教務主任, 自然科`、`高一忠導師`），系統自動整併 `全高一導師`～`全國三導師` 與 `全體導師`，每位老師每時段只會收到 1 封整合其身分的信件（且分眾附件不誤寄）。
- **零亂碼 HTML 郵件＋手機免點開預覽**：強制 UTF-8 與純 CSS 標籤，主旨直接呈現 `[日期 時段] 處室：核心事項`，內建審核剔除、試寄與 `MemberTagEditor.html` 側邊欄。

### 2️⃣ 教師文件收件 LIFF（獨立前端 ＋ [`src/InboxModule.gs`](src/InboxModule.gs)）
- **總控表＋各科自治架構**：管理者維護「科別總控表」、「處室派發項目」與全校總覽；各科召集人各自獨立維護本科的試算表（6 張表）與 Drive 資料夾，互不干涉。
- **照片自動壓縮打包成單一 A4 PDF**（前端功能）：選取多張照片時自動出現並預設勾選合併選項，支援縮圖預覽、調整頁碼順序（`↑`/`↓`）、旋轉 90°、自訂 PDF 檔名與超過 15 MB 自動降解析度重試壓縮；取消勾選仍可上傳原圖。
- **完整 4 層繳交統計與追蹤機制**：
  1. **教師端個人進度**：LIFF 頂部顯示已繳／待繳／免交項數與可點擊狀態標籤（`✅ 已繳`、`🟡 逾期已繳`、`📝 紙本`、`➖ 免交`、`⚠️ 逾期未繳`、`⏳ 未繳`），下拉選單同步標記。
  2. **召集人／管理員 LIFF 看板**：僅召集人與管理員可見「📊 繳交統計」分頁，支援跨科完成率進度條、重新巡查 Drive 實檔、勾選缺交名單**一鍵 LINE 催交**、手動標記**「紙本已交／免交／取消標記」**與 **15 分鐘有效 CSV 匯出**。
  3. **試算表著色矩陣報表**：一鍵產生各科 **`繳交統計矩陣`**（綠準時／黃逾期／藍紙本／灰免交／紅缺交）與主控表 **`全校繳交統計總表`**；LINE 指令 `!missing` 同步附 CSV 下載連結。
  4. **截止前自動私訊提醒**：每日 **08:30** 排程自動提醒即將截止的未交教師（預設截止前 1 天與當天，每人每日最多 1 封；已交／Drive 實檔／紙本／免交皆不打擾），可於各科 `系統設定` 透過 `AUTO_REMIND_TEACHERS` 與 `REMIND_DAYS_BEFORE` 開關調整。
- **支援處室一鍵派發與彙整**：可在主控表將處室收件項目一次派發至各科試算表與 Drive 資料夾，也能依項目編號一鍵彙整全校繳交檔案。

### 3️⃣ 會議簽到系統 LIFF（[`docs/checkin.html`](docs/checkin.html) ＋ [`src/CheckInModule.gs`](src/CheckInModule.gs)）
- **四合一簽到模式**：每場會議可獨立設定 `純QR`、`GPS自動`、`GPS+QR備援`（二擇一 ⭐）、`QR+GPS雙重`（防遠端代簽）。
- **極速秒開體驗**：前端 `LocalStorage` 0 秒秒開＋後端 `CacheService` 記憶體快取加速，倒序掃描今日簽到紀錄。
- **共用名冊、雙模式首次綁定**：共用主試算表 `Teacher_List`（D 欄供「應到對象」比對）；未綁定教師可透過「**薪資識別碼末 3 碼（I 欄）**」或「**公務 Email（B 欄）**」綁定。
- **聊天室位置簽到與分權報表**：支援直接傳送 LINE 地圖位置（`location`）完成 GPS 簽到；簽到管理員可查詢 `簽到概況`、`未簽到名單`、`索取條碼`、`簽到報表`（含 15 分鐘有效 CSV 下載連結），試算表內亦內建 QR Code 與歷次出席矩陣報表彈窗。

---

## 📂 專案目錄結構

```text
linebot-school-notifier/
├── README.md                            # 本說明文件（三合一架構與部署指南）
├── linebot_school_template.xlsx         # 主試算表範本（公告派報＋共用 Teacher_List）
├── school_inbox_subject_template.xlsx   # 各科獨立收件試算表範本（6 張工作表）
├── src/
│   ├── appsscript.json                  # GAS 專案設定檔（V8 / Asia/Taipei / Web App）
│   ├── Code.gs                          # ★ 核心主程式：統一路由器、公告派報、LIFF API、試算表選單
│   ├── InboxModule.gs                   # ★ 教師文件收件模組：多科分流、4 層繳交統計、派發彙整、排程
│   ├── CheckInModule.gs                 # ★ 會議簽到模組：四合一 GPS/QR 簽到、快取、位置簽到、報表
│   ├── LiffApp.html                     # 公告發文工作台（GAS Web App 備援版）
│   ├── MemberTagEditor.html             # 試算表側邊欄：教師身分標籤編輯器（直寫 D 欄）
│   ├── QRCodeDialog.html                # 試算表彈窗：會議驗證碼 QR Code 預覽與下載
│   └── ReportDialog.html                # 試算表彈窗：產生歷次會議出席統計報表
├── docs/
│   ├── AI_DEPLOYMENT_SPEC.md            # ★ 給 AI 助理與他校資訊組的完整部署技術規格書
│   ├── liff.html                        # ★ LIFF 1：公告發文工作台（GitHub Pages）
│   ├── checkin.html                     # ★ LIFF 3：會議簽到系統前端（GitHub Pages）
│   ├── message_schema.md                # 公告訊息欄位規格、連續圖文關聯邏輯與篩選準則
│   └── system_architecture.md           # 系統架構評估與序列圖
└── templates/
    └── email_digest_preview.html        # 派發給老師的 HTML 郵件版型預覽
```

> **說明**：LIFF 2（教師文件收件前端）建議託管於獨立靜態 Repo（例如 Vercel 或另一個 GitHub Pages 專案），透過同一個 GAS Web App URL 與 `src/InboxModule.gs` 通訊。

---

## 🚀 完整部署操作步驟指南 (Step-by-Step)

### 步驟 1：建立主 Google 試算表（Google Sheets）
1. 上傳 `linebot_school_template.xlsx` 至 Google 雲端硬碟，並另存為 Google 試算表。
2. 確認 **`Teacher_List`** 工作表包含完整 **10 欄（A～J）**：

| 欄 | 標題 | 用途 |
| :--- | :--- | :--- |
| A | `教師姓名 (Name)` | 真實姓名（三系統共用） |
| B | `電子信箱 (Email)` | 接收派報 Email、可用於綁定驗證 |
| C | `接收通知 (IsActive)` | `TRUE` 啟用公告派報 |
| D | `科別/處室/身分標籤 (Department / Role_Tags)` | 公告分眾篩選 ＋ 會議簽到「應到對象」比對（逗號或頓號分隔） |
| E | `備註說明 (Notes)` | 備註或系統自動建檔紀錄 |
| F | `LINE UID (user_id)` | LINE User ID（綁定後三系統通用） |
| G | `LINE 暱稱 (display_name)` | LINE 顯示名稱 |
| H | `綁定時間 (bound_at)` | 首次綁定或更新時間 |
| I | `薪資識別碼 (末3碼)` | 會議簽到首次綁定替代驗證碼（選填） |
| J | `綁定狀態 (bind_status)` | 建議填入動態公式 `=IF(F2="","未綁定","已綁定")` |

*(若要啟用「教師文件收件」，各科召集人再各自複製 `school_inbox_subject_template.xlsx` 作為本科試算表，並將 ID 填入主試算表的「科別總控表」。)*

---

### 步驟 2：建立 Google Drive 附件資料夾
1. 在 Google 雲端硬碟建立公告附件資料夾，複製網址列 `folders/` 後方的代碼作為 **`DRIVE_FOLDER_ID`**。
2. （收件模組）各科召集人另外建立本科資料夾並將 ID 填入本科試算表 `系統設定` 的 `DRIVE_FOLDER_ID`。

---

### 步驟 3：建立 Apps Script (GAS) 專案並放入檔案
1. 打開主試算表，點選 **「擴充功能」 ➡️ 「Apps Script」**。
2. 將 `src/` 目錄下**全部 8 個檔案**同步至 Apps Script（檔名須完全相符）：
   - 指令碼檔（`.gs`）：`Code.gs`、`InboxModule.gs`、`CheckInModule.gs`
   - HTML 檔（`.html`）：`LiffApp.html`、`MemberTagEditor.html`、`QRCodeDialog.html`、`ReportDialog.html`
   - 設定檔（選填顯示）：`appsscript.json`（時區 `Asia/Taipei`、V8 執行環境）
   > **提示**：如使用 `clasp`，可在專案根目錄建立 `.clasp.json`（設定 `"rootDir": "src"`，此檔已列入 `.gitignore`），執行 `clasp push --force` 即可一次同步。

---

### 步驟 4：設定「指令碼屬性（Script Properties）」
進入 Apps Script 左側 **⚙️「專案設定」 ➡️ 「指令碼屬性」**，依需要啟用的模組新增以下參數：

| 屬性名稱 (Key) | 說明與範例值 | 必填 / 選填 |
| :--- | :--- | :--- |
| `LINE_CHANNEL_ACCESS_TOKEN` | LINE Messaging API 的 Channel Access Token (long-lived) | **必填** |
| `GEMINI_API_KEY` | [Google AI Studio](https://aistudio.google.com/) 核發的 API Key | **必填** |
| `DRIVE_FOLDER_ID` | 公告附件存放之 Google Drive 資料夾 ID | **必填** |
| `ADMIN_USER_ID` | 公告與全校收件總管理員的 LINE User ID（`U` 開頭 33 碼） | 建議必填 |
| `TARGET_GROUP_ID` | 指定監聽的單一召集人群組 ID（留空則監聽所有加入群組） | 選填 |
| `LIFF_ID` | **LIFF 1**（公告發文工作台 `docs/liff.html`）之 LIFF ID | 公告 LIFF |
| `INBOX_LIFF_ID` | **LIFF 2**（教師文件收件前端）之 LIFF ID | 收件 LIFF（選填） |
| `CHECKIN_LIFF_ID` | **LIFF 3**（會議簽到 `docs/checkin.html`）之 LIFF ID | 簽到 LIFF（選填） |
| `CHECKIN_SPREADSHEET_ID` | 獨立簽到試算表 ID（留空則直接存放於主試算表，仍共用 `Teacher_List`） | 簽到隔離（選填） |

---

### 步驟 5：部署為 Google Apps Script Web App
1. 點擊右上角 **「部署」 ➡️ 「新增部署」**，種類選擇 **「網頁應用程式 (Web app)」**。
2. 設定：**執行身分**＝「**我**」，**誰可以存取**＝「**所有人 (Anyone)**」。
3. 完成授權後，複製產生的 **Web App `/exec` 網址**。

---

### 步驟 6：設定前端託管與 LINE Developers（同 Provider・三個 LIFF）

1. **啟用 GitHub Pages（託管 LIFF 1 與 LIFF 3）**：
   - 到 GitHub Repo **Settings ➡️ Pages**：Source 選 `Deploy from a branch`，Branch 選 `main`、資料夾選 **`/docs`** ➡️ Save。
   - 取得兩個前端網址：
     - 公告發文：`https://<帳號>.github.io/<Repo名稱>/liff.html`
     - 會議簽到：`https://<帳號>.github.io/<Repo名稱>/checkin.html`
2. **託管 LIFF 2（教師文件收件，選用）**：
   - 將收件前端專案部署至 Vercel 或 GitHub Pages，填入 `LIFF_ID` 與步驟 5 的共用 `GAS_URL`。
3. **LINE Developers 設定（⚠️ 三個 LIFF 必須建在同一個 Provider 下的同一個 LINE Login Channel）**：
   - **Messaging API Channel**：`Webhook URL` 填入步驟 5 的 GAS `/exec` 網址，開啟 `Use webhook`；於 Official Account 後台關閉自動回應訊息並開啟「允許加入群組」。
   - **LINE Login Channel**（狀態切換為 **Published**）：
     - **`LINE Login` 分頁 ➡️ `Callback URL`**：依序填入啟用中的 3 個前端網址（一行一個）。
     - **`LIFF` 分頁 ➡️ 依序新增 3 個 LIFF App**：

| LIFF App 名稱 | Size | Endpoint URL | Scopes | Add friend | Scan QR | 回填 GAS 屬性 |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| 校務公告工作台 | `Full` | `https://<帳號>.github.io/<Repo>/liff.html` | `openid`, `profile` | `On (aggressive)` | `Off` | `LIFF_ID` |
| 教師文件收件 | `Full` | `https://<您的收件前端網域>/` | `openid`, `profile` | `On (aggressive)` | `Off` | `INBOX_LIFF_ID` |
| 會議簽到系統 | `Full` | `https://<帳號>.github.io/<Repo>/checkin.html` | `openid`, `profile` | `On (aggressive)` | **`On`** | `CHECKIN_LIFF_ID` |

---

### 步驟 7：初始化工作表與設定定時排程
1. 重新整理主試算表，上方選單會出現 **`校務通報管理`**：
   - 點選 **`檢查 / 補齊資料表欄位`**（確保 `Teacher_List` A～J、`Raw_Messages` A～N 與 `科別總控表` 就緒）。
   - 如啟用會議簽到：點選 **`會議簽到管理` → `初始化簽到工作表`**，並於 `簽到管理員名單` 填入簽到最高管理員的 LINE User ID。
2. 設定自動排程：
   - **公告派報**：在 Apps Script 左側 **「觸發條件」** 新增每日定時觸發器：
     - `runDigest1200`（上午 11:00～12:00 或中午 12:00～13:00）
     - `runDigest1600`（下午 16:00～17:00）
   - **收件統計與提醒**：在試算表點選 **`校務通報管理` → `教師收件管理` → `安裝收件定時排程`**（自動涵蓋 07:50 / 18:10 Drive 實檔巡查、08:00 / 17:00 逐科報告、08:30 截止前未交教師提醒與 18:00 AI 歸檔）。

---

## 💬 LINE Bot 對話查詢與權限總覽

私訊官方帳號可喚出 **Flex 卡片選單** 與 **Quick Reply 快捷按鈕**；所有指令依角色嚴格隔離：

| 角色 | 開放指令與操作 |
| :--- | :--- |
| **👤 一般教師** | • 卡片選單：開啟 `發文工作台`、`文件收件`、`會議簽到`<br>• `身分綁定` / `修改Email`（綁定後三系統通用）<br>• `!post` / `發布公告`、`!preview` / `預覽信件`、`!upload` / `上傳文件`<br>• `會議簽到` / `簽到` / `!checkin`、直接 **傳送位置（`location`）** GPS 簽到<br>• `!id` / `我的ID`、`!cancel` / `取消` |
| **📢 公告管理員**<br>（`ADMIN_USER_ID`） | • `!status`（待派報筆數）、`!members`（發言人名冊）<br>• `剔除 N` / `保留 N`（挑選公告）、`!testmail`（試寄預覽）、`!confirm`（正式寄出）、`!test`（測試 Gemini AI） |
| **📁 收件召集人／管理員**<br>（`REPORT_LINE_USER_ID` / `ADMIN_USER_ID`） | • `!missing [ALL \| 科別代碼 \| 處室名稱]`：即時巡查 Drive 實檔並回傳缺交摘要＋**15 分鐘有效 CSV 下載連結**<br>• 其餘進階統計、一鍵催交與紙本／免交標記請於收件 LIFF 的 **「📊 繳交統計」** 分頁操作 |
| **📍 簽到管理員**<br>（`簽到管理員名單` / `會議管理員`） | • `簽到選單`、`索取條碼` / `簽到QR`、`簽到概況`、`未簽到名單`、`簽到報表` / `報表：<會議名稱>`（含 15 分鐘有效 CSV 下載連結）、`簽到快取` |

---

## 🔒 安全隔離、郵件防亂碼與維運說明

1. **1 對 1 私聊絕不外洩**：一般私訊（`source.type === 'user'`）不會寫入 `Raw_Messages`，僅在主動點擊「發布公告」進入發文模式後送出的內容才會納入派報。
2. **郵件零亂碼設計**：HTML 派報信件強制 UTF-8 標頭、以純 CSS 圓角徽章替代易亂碼的 Raw Emoji，並同步附帶純文字 Fallback 版本；主旨採用 `[日期 時段] 處室：核心事項`，手機鎖定畫面即可直接瀏覽重點。
3. **測試工具函式**：
   - 在 GAS 編輯器執行 **`testSendEmailToAdmin()`** 可單獨測試 HTML 郵件版面與每日 Gmail 剩餘額度。
   - 執行 **`testGeminiApi()`** 可確認 Gemini API 連線與 JSON 摘要輸出是否正常。
4. **跨校分享與資安**：公開儲存庫內不含任何學校真實 Token、API Key、試算表 ID 或個人部署網址；`docs/liff.html` 與 `docs/checkin.html` 皆支援由後端連結自動帶入 `liffId` 與 `gasUrl`，可直接 Fork 分享。
