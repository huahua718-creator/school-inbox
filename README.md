# LINE 教師收件幫手（多科分流版）

沿用**同一個 LINE Bot、同一個收件 LIFF、同一份中央 Google 試算表**。教師用 LINE 登入後，系統從教師名單辨識可繳交的科別，再依**收件項目所屬科別**，將檔案自動存入對應召集人的 Google Drive 資料夾。

## 檔案結構

| 檔案 | 用途 |
| --- | --- |
| `index.html` | 單檔 LIFF，多科選單、跨科「其他」科別選擇與上傳收據 |
| `gas/Main.gs`、`gas/Data.gs` | LINE ID Token 驗證、多科權限與目標資料夾判定、Drive 歸檔與 Sheets 存取 |
| `gas/AiOrganizer.gs`、`gas/Gemini.gs` | 逐科待整理區 AI 分類（嚴格限制於本科資料夾內）與 Gemini 共用呼叫 |
| `gas/MissingTracker.gs`、`gas/DailyReport.gs` | 逐科缺交統計（依 `teacher_id`）、分科 LINE / Email 報告與獨立重試 |
| `gas/Setup.gs`、`gas/appsscript.json` | 初始化七張工作表、產生一次性綁定碼及安裝排程 |
| `vercel.json` | 將單一網頁建置為 Vercel 靜態網站 |

## 一、中央 Google 試算表（7 張工作表）

執行 `setupSheets()` 會自動建立並補齊以下 7 張工作表與預設六科（`CHI` 國文、`ENG` 英文、`MATH` 數學、`SOC` 社會、`SCI` 自然、`ART` 藝能）：

| 工作表 | 欄位與用途 |
| --- | --- |
| **科別與召集人** | `subject_id`, `subject_name`, `coordinator_name`, `drive_folder_id`, `report_line_user_id`, `report_email`, `report_channel`, `active`。每科一列；同一位召集人兼任兩科時，各佔一列並分別管理資料夾與報告。 |
| **教師名單** | `teacher_id`, `name`, `line_user_id`, `group`, `active`。`group` 填科別代碼，跨科教師以逗號分隔（例如 `MATH,SCI`）。 |
| **收件項目** | `subject_id`, `task_id`, `task_name`, `target_folder_name`, `deadline`, `status`, `required_teachers`。每個項目只屬一科，`required_teachers` 填 `ALL`（該科在職教師）或 `teacher_id` 清單。 |
| **收件紀錄** | `timestamp`, `subject_id`, `teacher_id`, `teacher_name`, `task_id`, `original_filename`, `saved_filename`, `file_id`, `file_url`, `sort_status`, `folder_name`, `drive_folder_id`。 |
| **缺交統計** | `check_date`, `subject_id`, `task_id`, `task_name`, `deadline`, `submitted_count`, `missing_count`, `missing_names`。依 `teacher_id` 計算，重交多份仍算一人。 |
| **學校公告** | `date`, `subject_id`, `source`, `content`, `is_reported`。`subject_id` 可指定單科或 `ALL`，各科收到後獨立記錄，失敗科別可單獨重試。 |
| **系統設定** | 全校共用設定：`INBOX_FOLDER_NAME`、`REQUIRE_BIND_CODE`、`AI_INCLUDE_FILE_CONTENT`。 |

## 二、Google Apps Script 部署

1. 建立中央 Google 試算表，並為每個科別準備專用 Google Drive 收件資料夾。若使用召集人個人雲端硬碟，請各召集人將資料夾「編輯者」權限授給 Apps Script 部署帳號。
2. 建立 Apps Script 專案，將 `gas/` 內每個 `.gs` 檔與 `appsscript.json` 貼入，時區設為 `Asia/Taipei`。
3. 在「專案設定 → 指令碼屬性」設定以下屬性後執行 `setupSheets()`：

| 指令碼屬性 | 說明 |
| --- | --- |
| `SPREADSHEET_ID` | 中央收件試算表 ID |
| `LINE_LOGIN_CHANNEL_ID` | 建立收件 LIFF 的 LINE Login Channel ID |
| `LINE_CHANNEL_ACCESS_TOKEN` | 既有 LINE Bot 的 Messaging API Channel Access Token |
| `GEMINI_API_KEY` | Google AI Studio Gemini API 金鑰 |
| `GEMINI_MODEL` | 選填，預設 `gemini-3.5-flash-lite` |

4. 填妥 `科別與召集人`、`教師名單` 與 `收件項目`，執行 `generateTeacherBindingCodes()` 產生一次性綁定碼。
5. 部署為「網頁應用程式」（執行身分：我；誰可以存取：所有人），取得 `/exec` 網址。

## 三、Vercel 與 LINE Bot 整合

1. 在 `index.html` 填入收件專用的 `LIFF_ID` 與 GAS `/exec` 網址，推送至 GitHub 自動部署至 Vercel（`https://school-inbox-xi.vercel.app/`）。
2. 在同一個 LINE Login Channel 新增收件 LIFF（Endpoint URL 填 Vercel 網址，Size 選 `Full`，Scopes 勾選 `openid`、`profile`）。
3. 在既有通知 Bot 的 GAS「指令碼屬性」新增 `INBOX_LIFF_ID`（填入收件 LIFF ID），既有 Bot 的快捷選單即會自動顯示「上傳文件」按鈕，與「開啟LIFF發文」並存。

## 四、排程與上線前驗收

- 執行一次 `updateMissingReport()` 與 `installTriggers()`（每日 08:00、17:00 逐科發送報告；18:00 逐科 AI 整理；18:10 更新缺交統計）。
- 報告內的連結僅指向本科收件資料夾，不暴露中央試算表連結。
- 上線前請完成四項驗收：
  1. **單科教師**只能看見並繳交本科項目。
  2. **跨科教師**（例如 `MATH,SCI`）繳交不同科項目時，檔案分別進入各自科別資料夾。
  3. **無權繳交或目標資料夾無法寫入**時，回傳失敗且不發出成功收據。
  4. **一人兼任兩科**時，兩科的檔案、缺交統計與早晚報告各自獨立處理與重試。
