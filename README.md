# 🏫 學校召集人群組 LINE Bot 智慧訊息彙整與定時郵件派報系統

本專案透過 LINE Messaging API 監聽學校「召集人群組」，將日常發布之重要行政通知、公文附件（PDF）、活動調課圖卡與榮譽榜即時轉存至 **Google 試算表（Google Sheets）** 與 **Google 雲端硬碟（Google Drive）**。每天 **12:00** 與 **16:00** 自動透過 **Gemini AI** 語意過濾「僅限召集人內部事項」，將需公告之重點條列摘要，並直接夾帶附件發送至全體教師 Email 信箱。

---

## 📂 專案目錄結構

```text
linebot-school-notifier/
├── README.md                      # 本說明文件（含完整部署指南）
├── linebot_school_template.xlsx   # Google 試算表範本（含教師通訊錄、原始日誌、派報紀錄）
├── src/
│   ├── Code.gs                    # Google Apps Script (GAS) 核心程式碼（Webhook、派報、LIFF API、試算表選單）
│   ├── InboxModule.gs             # 教師收件 LIFF 多科分流模組
│   ├── CheckInModule.gs           # ★ 會議簽到模組（GPS + QR Code 四合一簽到，共用 Teacher_List）
│   ├── LiffApp.html               # LINE LIFF 發文與預覽修改介面（GAS Web App 備援版）
│   ├── MemberTagEditor.html       # Google 試算表「教師身分標籤編輯器（直寫 D 欄）」側邊欄介面
│   ├── QRCodeDialog.html          # 試算表內建視窗：會議驗證碼 QR Code 預覽與下載
│   └── ReportDialog.html          # 試算表內建視窗：一鍵產生歷次會議出席統計報表
├── docs/
│   ├── AI_DEPLOYMENT_SPEC.md      # ★ 給他校教師與 AI 助理使用的完整快速部署規格書
│   ├── liff.html                  # ★ LINE LIFF 發文工作台（搭配 GitHub Pages，避開 GAS iframe 問題）
│   ├── checkin.html               # ★ LINE LIFF 會議簽到前端頁面（獨立 LIFF，支援 GPS / QR 掃碼）
│   ├── message_schema.md          # 訊息欄位規格、連續圖文關聯邏輯與篩選準則
│   └── system_architecture.md     # 系統架構評估與序列圖
└── templates/
    └── email_digest_preview.html  # 派發給老師的 HTML 郵件版型預覽
```

---

## 🤖 給他校教師：搭配 AI 助理快速部署（最快 10 分鐘上線）

如果您是其他學校的老師或資訊組同仁，只需 **Fork 本專案** 或下載程式碼後，將整份專案交給您的 AI 程式助理（如 Antigravity、Gemini、Claude、ChatGPT），並貼上下方指令即可請 AI 協助完成客製化與部署：

> **複製給 AI 的部署指令範本：**
> 「請先完整閱讀專案中的 [`docs/AI_DEPLOYMENT_SPEC.md`](docs/AI_DEPLOYMENT_SPEC.md) 規格書與 [`src/Code.gs`](src/Code.gs)。我想將這套學校通報系統部署到我們學校（校名：`【填入貴校名稱】`，學校信箱網域：`【例如 @xxsh.edu.tw】`），請幫我客製化校名文案，並一步步引導或透過工具幫我完成 Google 試算表、Apps Script (GAS)、GitHub Pages LIFF 與 LINE Developers 設定。」

---

## 🚀 完整部署操作步驟指南 (Step-by-Step)

本系統採用 **Google Apps Script (GAS) 純雲端架構**，無須租用主機，完全免費且與 Google 服務原生整合。請依照下列步驟進行設定：

### 步驟 1：建立 Google 試算表 (Google Sheets)
1. 前往 [Google 雲端硬碟](https://drive.google.com/)。
2. 將本專案內的 `linebot_school_template.xlsx` 上傳至雲端硬碟。
3. 點開後選擇「以 Google 試算表開啟」，或將其另存為 Google 試算表。
4. 在 **`Teacher_List`** 分頁中，填入學校老師的姓名、Email 信箱，並確保「接收通知」欄位設定為 `TRUE`。

---

### 步驟 2：建立 Google Drive 附件資料夾
1. 在 Google 雲端硬碟建立一個新資料夾（例如命名為：`學校召集人通知附件庫`）。
2. 點入該資料夾，複製網址列中 `folders/` 後方的英數代碼，這就是您的 **`DRIVE_FOLDER_ID`**。
   > 例如網址為 `https://drive.google.com/drive/folders/1a2b3c4d5e6f7...`，代碼即為 `1a2b3c4d5e6f7...`。

---

### 步驟 3：在 Google 試算表建立 Apps Script 專案
1. 在剛才建立的 Google 試算表上方選單，點選 **「擴充功能」 ➡️ 「Apps Script」**。
2. 將專案名稱重新命名為：`召集人LINE智慧通報秘書`。
3. 清空左側 `程式碼.gs` 的內容，將本專案 `src/Code.gs` 的完整程式碼複製並貼上，按上方「儲存 (Ctrl+S)」。
4. 在 Apps Script 左側檔案清單點擊 **「+」➡️「HTML」**，依序新增兩個 HTML 檔案（檔名請務必完全相符）：
   - 建立 **`LiffApp`**，貼上 `src/LiffApp.html` 完整內容。
   - 建立 **`MemberTagEditor`**，貼上 `src/MemberTagEditor.html` 完整內容。

---

### 步驟 4：設定「指令碼屬性 (Script Properties)」
為了資安與維護便利，金鑰與 ID 均統一放在屬性中：
1. 在 Apps Script 左側側邊欄點選 **⚙️「專案設定」**。
2. 往下滾動至 **「指令碼屬性」** 區塊，點擊 **「新增指令碼屬性」**，依序新增以下項目：

| 屬性名稱 (Key) | 說明與範例值 | 是否必填 |
| :--- | :--- | :--- |
| `LINE_CHANNEL_ACCESS_TOKEN` | LINE Developers 後台核發的 Channel Access Token (長權杖) | **必填** |
| `GEMINI_API_KEY` | [Google AI Studio](https://aistudio.google.com/) 免費取得的 API Key | **必填** |
| `DRIVE_FOLDER_ID` | 步驟 2 取得的 Google Drive 資料夾代碼 | **必填** |
| `ADMIN_USER_ID` | 管理員個人的 LINE User ID（以 `U` 開頭之 33 碼） | 選填（建議設定） |
| `LIFF_ID` | LINE Developers 建立「發文預覽」LIFF App 後取得之 ID（格式如 `1234567890-abcdefgh`） | 選填（建議設定） |
| `INBOX_LIFF_ID` | LINE Developers 建立「教師收件（`school-inbox`）」LIFF App 後取得之 ID；設定後對話選單將自動顯示「上傳文件」按鈕 | 選填（收件端整合） |
| `CHECKIN_LIFF_ID` | LINE Developers 建立「會議簽到（`docs/checkin.html`）」LIFF App 後取得之 ID（須開啟 `Scan QR = ON`）；設定後對話選單將自動顯示「會議簽到」按鈕 | 選填（簽到端整合） |
| `CHECKIN_SPREADSHEET_ID` | 獨立簽到試算表 ID（存放 `會議地點與時間設定`、`簽到紀錄`、`簽到管理員名單`）；未設定時預設存放於主試算表，教師名單皆共用 `Teacher_List` | 選填（簽到資料隔離） |

---

### 步驟 5：將 GAS 專案部署為 Web 應用程式 (Web App)
1. 點擊右上角藍色 **「部署」 ➡️ 「新增部署」**。
2. 點選左上角齒輪 ⚙️ 圖示，選擇 **「網頁應用程式 (Web app)」**。
3. 填寫部署資訊：
   - **說明**：`LINE Bot Webhook v1`
   - **執行身分**：選擇 **「我 (您的 Google 帳號)」**
   - **誰可以存取**：務必選擇 **「所有人 (Anyone)」**（這樣 LINE 伺服器才能把訊息送進來）
4. 點擊 **「部署」**，首次執行會要求授權存取 Google 試算表、雲端硬碟與 Gmail，依指示點擊允許。
5. 部署完成後，複製畫面上顯示的 **「網頁應用程式網址 (Web app URL)」**。

---

### 步驟 6：至 LINE Developers 設定 Webhook 與 LIFF（含 GitHub Pages）
1. 前往 [LINE Developers Console](https://developers.line.biz/)，點入您的 **Messaging API** Channel。
2. 切換至 **「Messaging API」** 標籤頁：
   - 找到 **Webhook URL**，將步驟 5 複製的 GAS 網頁應用程式網址貼上，點擊 **Update**。
   - 開啟 **Use webhook** 開關，點擊 **Verify** 確認顯示 `Success`。
3. 往下拉找到 **LINE Official Account features**：
   - 進入 LINE Official Account Manager，於「回應設定」中將聊天回應模式設為 **「Bot」**、關閉自動回應訊息，並開啟 **「允許加入群組」**。
4. **設定 LIFF 發文工作台（建議搭配免費 GitHub Pages，避開 GAS iframe 跳轉問題）**：
   - 到您的 GitHub Repo 開啟 **Settings ➡️ Pages**：Source 選 `Deploy from a branch`，Branch 選 `main`、資料夾選 **`/docs`** ➡️ **Save**，取得網址 `https://<帳號>.github.io/<Repo名稱>/liff.html`。
   - 回到 LINE Developers **同一個 Provider** 底下的 **LINE Login** Channel（若無請新建一個並切換為 **Published**）：
     - **`LINE Login` 分頁 ➡️ `Callback URL`**：填入上述 GitHub Pages 網址。
     - **`LIFF` 分頁 ➡️ Add**：Size 選 `Full`、Endpoint URL 填入上述 GitHub Pages 網址、Scopes 勾選 `profile` 與 `openid`、Bot link feature 選 `On (Aggressive)`。
   - 將產生的 **LIFF ID** 填回步驟 4 的 GAS 指令碼屬性 `LIFF_ID`。
5. **設定獨立的「會議簽到 LIFF」（`docs/checkin.html`）**：
   - 在同一個 LINE Login Channel 下**新增另一個 LIFF App**：
     - **Size** 選 `Full`
     - **Endpoint URL** 填入 `https://<帳號>.github.io/<Repo名稱>/checkin.html`
     - **Scopes** 勾選 `profile`、`openid`
     - **Scan QR** 務必設為 **`ON`**
   - 將產生的 **LIFF ID** 填回 GAS 指令碼屬性 **`CHECKIN_LIFF_ID`**（並視需要填入 `DEFAULT_LIFF_ID` 與共用 GAS Web App URL 至 `docs/checkin.html`）。
   - **對話查詢指令（權限獨立）**：
     - 一般教師：傳送 **`會議簽到`** / **`簽到`** / **`!checkin`** 或直接 **傳送位置 (`location`)** 完成 GPS 簽到。
     - 簽到管理員（僅檢查 `簽到管理員名單` 與各場次 `會議管理員`）：**`簽到選單`**、**`索取條碼`**、**`簽到概況`**、**`未簽到名單`**、**`簽到報表`**、**`簽到快取`**。

---

### 步驟 7：設定每日 12:00 與 16:00 定時觸發條件 (Triggers)
讓系統在每天固定時間自動整理並發送 Email：
1. 回到 Google Apps Script 畫面，點選左側側邊欄的 **⏰「觸發條件 (Triggers)」** 圖示。
2. 點選右下角 **「+ 新增觸發條件」**：
   - **第一組（中午派報）**：
     - 選擇要執行的功能：`runDigest1200`
     - 選取活動來源：**「時間導向」**
     - 選取類型：**「計時器 (以日為單位)」**
     - 選取時段：**「上午 11:00 至中午 12:00」** 或 **「中午 12:00 至下午 1:00」**
   - **第二組（下午派報）**：
     - 選擇要執行的功能：`runDigest1600`
     - 選取活動來源：**「時間導向」**
     - 選取時段：**「計時器 (以日為單位)」**
     - 選取時段：**「下午 4:00 至下午 5:00」**

---

## 🛠️ 管理員專用私訊功能與指令

只要加該 LINE Bot 官方帳號為好友，管理員便能享受以下專屬功能：

1. **查詢自己的 LINE User ID**：
   - 私訊傳送：`我的ID` 或 `id`
   - 機器人會立即回覆您的 33 碼 User ID（如 `U1a2b3c4...`），可直接填回步驟 4 的 `ADMIN_USER_ID`。
2. **查詢目前待處理筆數**：
   - 管理員私訊傳送：`!status`
   - 機器人回覆目前試算表中累積待發送的訊息數量。
3. **即時手動強制發送測試**：
   - 管理員私訊傳送：`!send`
   - 機器人會立即執行一次整理並寄送 Email，不必等待定時排程，隨時可用於測試驗證。

---

## 🧪 一鍵測試 Gemini API 連線與過濾效果

在程式碼 `src/Code.gs` 中已內建 **`testGeminiApi()`** 測試專用函式，您可以在不需要發 LINE 訊息的情況下，直接在 Apps Script 後台驗證 Gemini 是否調用成功：

### 操作步驟：
1. 打開 Google Apps Script 編輯器。
2. 確保「專案設定 > 指令碼屬性」已經填入 **`GEMINI_API_KEY`**。
3. 在編輯器上方工具列的函式下拉選單中，選取 **`testGeminiApi`**。
4. 點擊 **「執行」** 按鈕。
5. 下方「執行記錄 (Execution Log)」將會顯示：
   - 📌 使用的模型版本（預設：`gemini-2.5-flash`，具備 `gemini-1.5-flash` 自動備援機制）
   - ⏱️ API 回應耗時
   - 📋 傳回的結構化 JSON 摘要
   - 🎉 是否成功辨識「全校公告」並自動剔除「僅召集人內部領表」之事項！

---

## 📱 管理員對話框指令文字選單 (Quick Reply 快捷鍵)

為了讓管理員免去手動記憶或輸入指令的麻煩，系統在與機器人 **1 對 1 私訊** 時提供了 **「快捷按鈕 (Quick Reply)」** 與 **「指令文字選單」**：

### 1. 喚出選單方式：
- 私訊傳送任何文字（例如：`選單`、`menu`、`說明`、`!help` 或任意聊天文字），機器人便會回傳完整的 **管理員控制台面板**。

### 2. 懸浮快捷按鈕 (Quick Reply)：
在對話框鍵盤上方會常駐顯示橫向滾動的快捷按鈕，手指輕點即可一鍵觸發：
- 🔘 **【📊 查詢狀態】**：一鍵發送 `!status`，回報目前累積待整理的訊息筆數。
- 🔘 **【🚀 立即派報】**：一鍵發送 `!send`，立即執行半日訊息彙整與寄發 Email，免等定時排程。
- 🔘 **【🧪 測試AI】**：一鍵發送 `!test`，在手機上實時連線測試 Gemini AI 模型回應與語意解析。
- 🔘 **【🆔 我的ID】**：一鍵發送 `!id`，查詢自己的 33 碼 LINE User ID。
- 🔘 **【📋 指令選單】**：一鍵發送 `!menu`，重新叫出文字說明面板。

---

## 👥 單一教師與群組發言人主檔：`Teacher_List`（D 欄統一管理身分）

為減少多張試算表的維護成本，本系統已將原本的「群組發言人名冊」與「教師通訊錄」完全整併至 **`Teacher_List`** 單一主檔：

### 1. 自動建檔與整併機制：
- 只要有任何人在「召集人群組」發言，系統會自動透過 `user_id`（LINE User ID）比對 `Teacher_List` 的 F 欄。
- 若為尚未建檔之新發言人，會自動追加至 `Teacher_List`（先設 `接收通知 = FALSE` 待補 Email）；教師後續自助綁定 Email 時會依 UID 自動合併同一列，不會重複建檔。
- 若舊版試算表曾有 `Member_Directory` 分頁，可透過試算表選單 **`校務通報管理` ➡️ `整併舊 Member_Directory 至 Teacher_List`** 一鍵匯入。

### 2. D 欄身分標籤與智慧分眾規則：
- 在 **D 欄 (`科別/處室/身分標籤`)** 可填寫多個身分並以頓號 `、` 或逗號 `,` 分隔（例：`教務主任, 自然科`、`高一忠導師, 數學科`）。
- 彙整派報時，系統會以 D 欄第一項標籤作為處室代表發文（如 `【教務處公告】...`）。
- 進行分眾發送時，支援年級導師智慧整併：D 欄填寫 `高一忠導師`、`高一孝導師` 等各班導師，在 LIFF 選擇 **`全高一導師`** 即可一鍵對全高一導師精準發送（同理支援高二、高三、國一～國三及 `全體導師`）。

---

## 📧 一鍵測試 Gmail 寄件功能 (只寄給管理員)

若您設定好後想確認系統是否能正常寄出排版精美的 Email，程式碼中已內建 **`testSendEmailToAdmin()`** 專用測試函式：

### 操作步驟：
1. 打開 Google Apps Script 編輯器。
2. 在上方工具列函式下拉選單中，選取 **`testSendEmailToAdmin`**。
3. 點擊 **「執行」**。
4. 系統將會：
   - 自動偵測您目前 Google 帳號的 Email 信箱。
   - 檢查並在記錄中顯示您今日剩餘的 Gmail 寄信額度（通常每天有 100~1500 封）。
   - 立即寄出一封包含教務處與學務處範例公告的 HTML 測試信至您的信箱。
5. 去收件匣查收信件（主旨範例：`【測試】[11/30 測試] 教務處：115-1 第二次段考範圍…`）。
   > 💡 **注意事項**：初次測試時，請一併檢查 Gmail 的 **「垃圾郵件 (Spam)」** 或 **「促銷內容」** 分頁！

---

## 🔒 安全隔離規範：個人私聊傳訊會被記錄發送嗎？

**答：100% 絕對不會！**

系統設計了嚴格的訊息來源邊界隔離：
1. **1 對 1 私人對話（私訊）**：
   - 任何老師私訊機器人傳送的文字、照片或私密對話，系統判定為 `source.type === 'user'`，**絕對不會寫入 `Raw_Messages` 試算表，絕不會被當作公務公告公開發送**。
   - 私訊只用於：查詢個人 LINE ID、管理員指令操作（`!status`, `!send`, `!test`）與選單指引。
2. **群組對話（`source.type === 'group'`）**：
   - 只有在機器人所在的「召集人群組」中的公務發言，才會被收集並納入半日派報流程。

---

## 🤝 同仁自助加好友與身分綁定機制 (Onboarding & Binding)

當學校老師或處室同仁加入 LINE Bot 官方帳號時，系統會自動引導進行 **「姓名與 Email 綁定」**，並自動於 **`Teacher_List`** 試算表中建立連結：

### 1. 同事加入好友流程：
1. 同事掃描 QR Code 或搜尋 ID 加入該 LINE 機器人。
2. 系統立即自動回傳歡迎訊息與綁定引導：
   > *「您好！歡迎加入『校務通報秘書』！請直接回覆您的姓名與公務 Email 進行綁定（例：`綁定 王大明 daming@school.tp.edu.tw`）。」*
3. 同事直接在對話框回覆姓名與信箱（亦可點擊快捷按鈕 **【📝 身分綁定】**）。

### 2. 後端比對與連帶記錄邏輯：
- 系統自動在 **`Teacher_List`** 搜尋該同仁姓名或 Email：
  - **若名冊中已有名單**：
    - 自動在欄位 F 寫入該老師的 **`LINE UID (user_id)`**
    - 自動在欄位 G 寫入該老師的 **`LINE 暱稱 (display_name)`**
    - 自動在欄位 H 記錄 **`綁定時間 (bound_at)`**
    - 確保欄位 C「接收通知」開啟為 `TRUE`
  - **若名冊未預先建檔**：
    - 系統自動追加一列新同仁資料，標記為啟用，並私訊通知管理員！
4. 機器人回覆該老師綁定成功卡片，確認信箱與處室科別，每日 12:00 與 16:00 即自動寄發公務彙整信件！

---

## 🔒 角色權限隔離與「修改接收 Email」機制

系統嚴格劃分 **「管理員」** 與 **「一般同仁」** 之操作介面，防止非管理員同仁誤觸發派報或查看系統狀態：

### 1. 權限隔離規劃：
- **👑 管理員（`ADMIN_USER_ID`）**：
  - 開啟所有功能按鈕：`[ 發布公告 ]`、`[ 預覽信件 ]`、`[ 試寄給我 ]`、`[ 確認寄出 ]`、`[ 查詢狀態 ]`、`[ 人員名冊 ]`、`[ 修改Email / 身分綁定 ]`、`[ 我的ID ]`。
  - 具備挑選剔除（`剔除 N` / `保留 N`）、試寄測試與手動立即寄送權限。
- **👤 一般同仁（其他所有老師）**：
  - **開放權限**：`[ 發布公告 (!post) ]`、`[ 預覽信件 (!preview) ]`、`[ 身分綁定 / 修改Email ]`、`[ 我的ID (!id) ]`。
  - **管理保護**：隱藏並阻擋管理員專屬功能（剔除/保留項目、試寄、手動強制立即群發、查詢全體名冊/狀態）。

---

## 📣 全民投稿發文 (`!post`)、預覽 (`!preview`) 與網址完整保留機制

1. **經由 LINE Bot 視窗投稿公告（全員適用）**：
   - **互動式發文**：點擊 Quick Reply **`[ 發布公告 ]`**（或輸入 `!post` / `發文`），再直接輸入文章內容（可附上網址連結、圖片或檔案附件），系統即標記為 `DIRECT_POST` 納入下一班 **12:00 / 16:00** 派報信件。
   - **單行快速發文**：直接輸入 `發文 各位老師好，線上報名表單：https://...`，立即收錄排程！
   - 若要放棄投稿，輸入 `取消` 或點擊 **`[ 取消發文 ]`** 即可退出發文模式（非發文模式下的日常私訊依然受安全隔離保護，不會誤發）。
2. **即時預覽報告（全員適用）**：
   - 點擊 **`[ 預覽信件 ]`**（或輸入 `!preview` / `預覽`），即可檢視下一期即將發送的公告摘要與附帶網址，確認剛投稿的內容已被正確收錄。
3. **群組與投稿網址連結 100% 完整保留**：
   - Gemini AI 摘要提示明確要求保留所有 `http/https` 網址，並於後端透過 `enrichDigestWithLinks()` 與 `source_rows` 進行雙重校驗補全。
   - HTML 郵件卡片會將內文網址轉為可點擊超連結，同時於卡片下方呈現獨立的 **【相關網址連結】** 區塊，純文字備援信件亦會完整列出網址。

### 2. 「查詢舊 Mail 與輸入新 Mail 修改」完整流程：
- **首次綁定**：同仁點選「📝 身分綁定」➡️ 輸入 `姓名 信箱` 進行初次連動。
- **再次點選（已綁定同仁）**：
  - 系統自動顯示其目前已綁定之資訊：
    > *「👤【教師身分綁定狀態】*  
    > *• 姓名：王大明 老師*  
    > *• 目前通知信箱 (舊Mail)：`daming@school.tp.edu.tw`*  
    > *✏️ 若需修改接收信箱，請直接回覆新信箱（例：`修改信箱 new_email@school.tp.edu.tw`）。」*
  - 同仁回覆新信箱後，系統自動將 `Teacher_List` 中的信箱更新為新信箱，並私訊通知管理員！

---

## 🔍 管理員專屬：郵件預覽、挑選剔除與審核發布 (Preview & Curation)

為了避免非正式訊息或仍在變動中的活動被過早群發給全校老師，系統提供 **「即時審核與自選發布」** 功能：

### 操作步驟：
1. **點擊【🔍 預覽信件】（或輸入 `!preview`）**：
   - 機器人透過 Gemini AI 將目前累積的訊息整理為編號清單（如 `[1]`、`[2]`、`[3]`），並標記預計發送狀態。
2. **挑選/剔除特定項目**：
   - 輸入：`剔除 2`（將第 2 項標記為 ❌ 剔除不發）。
   - 輸入：`保留 2`（重新將第 2 項恢復為 ✅ 正常發送）。
3. **點擊【📧 試寄給我】（或輸入 `!testmail`）**：
   - 系統會先將目前審核通過的 HTML 信件**單獨寄一封至管理員的信箱**，讓您在手機 Gmail 檢查實際排版效果。
4. **點擊【🚀 確認寄出】（或輸入 `!confirm`）**：
   - 確認無誤後，正式將審核通過的項目發信給全體老師！

---

## 🛡️ 郵件亂碼與問號符號（）防護設計

在部分郵件用戶端（如 Windows Outlook、特定公務信箱或舊版 Webmail）中，4 位元組 UTF-8 表情符號（Emoji，如 🏫、💡、📎、📢）容易因為字元集解析錯誤而退化顯示為黑色菱形問號（``）。

本系統已採用全面防護機制解決此問題：
1. **標準 HTML5 宣告與 UTF-8 強制編碼標頭**：
   ```html
   <!DOCTYPE html>
   <html lang="zh-TW">
   <head>
     <meta http-equiv="Content-Type" content="text/html; charset=UTF-8">
     <meta charset="UTF-8">
     <meta name="viewport" content="width=device-width, initial-scale=1.0">
   ...
   ```
2. **純 CSS 精美圓角標籤替代 Raw Emoji**：
   - 主旨與標題全面改用優雅的 CSS 徽章（如 `[校務通報]`、`[重點摘要]`、`[附件公告]`、`[全校公務]`）。
   - 採用標準通用 Unicode 符號（如 `【`、`】`、`•`、`｜`、`✦`），確保在跨平台（iOS, Android, Windows, Mac, Webmail）100% 正常顯示零亂碼。
3. **雙格式備援（HTML + 純文字 Fallback）**：
   - 透過 `GmailApp.sendEmail` 同步傳送標準純文字版本，讓不支援 HTML 渲染的終端也能清晰閱讀。

---

## 📱 手機極簡免點開預覽優化

針對手機鎖定畫面通知、收件匣列表與 iOS 長按預覽視窗，系統採用「零冗字」高密度版面設計：
1. **主旨即主題 (`buildDigestSubject`)**：直接顯示 `[日期 時段] 處室：核心事項`，無需點信即可在列表掌握所有公告主題。
2. **移除重複 Preheader 與廢話摘要盒**：去除過去重複出現的隱藏前綴、`【重點速覽】` 與「發布單位/人員：學校行政」等固定冗字，開啟預覽第 1 行即直接顯示編號條列重點（`1. 【處室】標題` + `• 行動要點` + 網址）。
3. **依實際附件動態顯示說明**：僅在該次派報有 PDF 或圖片附件時才附註附件數量提醒。

---

## 🧩 LIFF 發文預覽工作台、發送對象篩選與試算表標籤編輯

### 1. LIFF 發文、預覽與修改介面 (`LiffApp.html`)
所有老師皆可點擊對話框快捷鈕 **【開啟LIFF發文】**（若未填 `LIFF_ID` 亦會自動以安全簽章網址開啟 GAS Web App）：
- **發布新訊息**：支援多行內文、網址自動識別、夾帶 5MB 內圖片/PDF 附件與即時預覽。
- **發送對象篩選**：預設為 **「全體教師」**；切換為 **「指定職稱 / 身分標籤」** 可多選如 `高一導師`、`自然科教師` 等標籤，並即時顯示預計收信人數與教師名單。
- **預覽與修改撤回**：在「預覽與修改」分頁查看本期所有待派報項目，點選自己發布的文章即可 **修改內文 / 調整發送對象** 或 **撤回刪除**，並支援一鍵檢視 AI 整合後的最終信件預覽。

### 2. 分眾精準派報機制 (`sendTargetedDigests`)
- 12:00 / 16:00 派報時系統會將每位老師歸入「符合其身分標籤」的公告清單中。
- 例如同時有一則「全體教師」與一則「高一導師」公告時，**高一導師只會收到 1 封整合兩則公告的信件**，非高一導師則只會收到全體公告（且不會夾帶分眾專屬附件）。

### 3. Google 試算表內建「教師身分標籤編輯器（寫入 D 欄）」
已將原本分開的人員與發言人名單完全整併至 **`Teacher_List` 單一主檔**，且身分標籤直接維護於 **D 欄**（多身分以頓號 `、` 分隔，如 `自然科、高一導師`）。打開 Google 試算表後，上方工具列將出現 **`校務通報管理` ➡️ `教師身分標籤編輯器（寫入 D 欄）`**：
1. **輸入或點選身分標籤**：例如輸入 `高一導師` 或 `自然科`（可點選既有標籤快速帶入）。
2. **搜尋教師姓名**：即時搜尋 `Teacher_List` 名單（支援姓名、LINE 暱稱、Email、現有 D 欄標籤）。
3. **單點快速賦予 / 移除標籤**：點擊 `+ 加入「標籤」` 即直接寫入 `Teacher_List` 的 **D 欄**；點選標籤旁的 `×` 即可移除。
4. **舊表一鍵整併**：若您的試算表先前已有舊版 `Member_Directory` 分頁，點選選單 **`整併舊 Member_Directory 至 Teacher_List`** 即可將舊名單與職稱自動合併至 `Teacher_List` D 欄。

