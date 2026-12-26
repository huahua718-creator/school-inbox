# LINE 教師收件幫手（各科獨立試算表版）

沿用**同一個 LINE Bot 與同一個收件 LIFF**，但將資料拆分為 **「1 張管理者總控表 ＋ 各科召集人各自獨立維護的試算表與 Drive 資料夾」**。每位召集人完全自治本科的教師名單、收件項目、收件紀錄、缺交統計與本科公告，彼此互不干涉。

## 試算表架構

### 1. 管理者總控試算表（`school_inbox_master_template.xlsx`，3 張表）
僅由系統管理者維護，平時幾乎不需更動：
- **`科別總控表`**：`subject_id`, `subject_name`, `coordinator_name`, `spreadsheet_id`, `active`
- **`全校公告`**：`date`, `subject_id`（單科代碼或 `ALL`）, `source`, `content`, `is_reported`（各科收到後獨立記錄已讀，失敗科別可單獨重試）
- **`系統設定`**：`INBOX_FOLDER_NAME`、`REQUIRE_BIND_CODE`、`AI_INCLUDE_FILE_CONTENT`

### 2. 各科獨立收件試算表（`school_inbox_subject_template.xlsx`，6 張表）
每位召集人各複製一份並自行維護，並將該試算表與本科 Drive 資料夾的「編輯者」權限授給 GAS 部署帳號：
- **`教師名單`**：`teacher_id`, `name`, `line_user_id`, `group`, `active`（跨科教師在各自科別表填同一組 `line_user_id` 即可在同一個 LIFF 看到所有科別項目）
- **`收件項目`**：`task_id`, `task_name`, `target_folder_name`, `deadline`, `status`, `required_teachers`（`ALL` 或 `teacher_id` 清單；不同科別 `task_id` 互不衝突）
- **`收件紀錄`**：`timestamp`, `teacher_id`, `teacher_name`, `task_id`, `original_filename`, `saved_filename`, `file_id`, `file_url`, `sort_status`, `folder_name`, `drive_folder_id`
- **`缺交統計`**：`check_date`, `task_id`, `task_name`, `deadline`, `submitted_count`, `missing_count`, `missing_names`
- **`本科公告`**：`date`, `source`, `content`, `is_reported`（召集人自行新增本科提醒，會與總控表的全校公告合併發送至本科報告）
- **`系統設定`**：`DRIVE_FOLDER_ID`、`REPORT_LINE_USER_ID`、`REPORT_EMAIL`、`REPORT_CHANNEL`（`LINE`/`EMAIL`/`BOTH`）、`INBOX_FOLDER_NAME`

## GAS 與 LINE Bot 部署

1. 在 GAS「專案設定 → 指令碼屬性」填入：`SPREADSHEET_ID`（總控表 ID）、`LINE_LOGIN_CHANNEL_ID`、`LINE_CHANNEL_ACCESS_TOKEN`、`GEMINI_API_KEY`。
2. 執行 `setupSheets()` 一次初始化總控表與所有已填 `spreadsheet_id` 的科別試算表。
3. 部署為「網頁應用程式」（執行身分：我；誰可以存取：所有人），將 `/exec` 網址與收件 `LIFF_ID` 填入 `index.html` 並推送至 GitHub（Vercel 自動部署）。
4. 在既有通知 Bot 的 GAS 指令碼屬性新增 `INBOX_LIFF_ID`，對話框即會同時顯示「開啟LIFF發文」與「上傳文件」按鈕。
5. 執行 `updateMissingReport()` 與 `installTriggers()` 啟用每日早晚逐科報告與 18:00 逐科 AI 自動歸檔。

## 照片自動合併為 PDF 功能

收件 LIFF（`index.html`）內建純前端 A4 PDF 打包功能（無需額外 CDN 套件或後端改動）：
- 老師選取 1 張或多張照片後，自動出現並預設勾選 **「將照片合併為單一 PDF 上傳」**（取消勾選則維持單張原檔上傳）。
- 支援縮圖預覽、**調整頁碼順序（`↑` / `↓`）**、**旋轉 90°（`↻ 90°`）**、**移除**與自訂合併後的 PDF 檔名。
- 送出時會在手機端自動依方向排版為 A4 頁面並壓縮（超過 15 MB 自動降解析度重試壓縮），直接走現有 `upload` API 歸檔至所選繳交項目的指定 Drive 資料夾並計入缺交統計。

## 繳交統計與催交追蹤（4 層機制）

- **教師端個人進度**：登入後自動顯示「我的繳交進度」摘要與狀態標籤（`✅ 已繳`、`🟡 逾期已繳`、`📝 紙本`、`➖ 免交`、`⚠️ 逾期未繳`、`⏳ 未繳`），點擊標籤即可快速選取該項目上傳或補傳。
- **召集人／管理員「📊 繳交統計」分頁**：僅各科召集人與管理員可見，支援跨科總覽進度條、展開查看缺交／已繳名單、勾選缺交老師**一鍵 LINE 催交**、手動標記 **紙本已交／免交／取消標記**，以及 15 分鐘有效 **CSV 匯出**。
- **試算表著色矩陣與自動提醒**：由 GAS 端 `InboxModule.gs` 提供 `繳交統計矩陣` / `全校繳交統計總表`（綠準時／黃逾期／藍紙本／灰免交／紅缺交）及每日 **08:30** 截止前自動私訊未交教師（預設截止前 1 天與當天，可於各科 `系統設定` 調整 `AUTO_REMIND_TEACHERS` 與 `REMIND_DAYS_BEFORE`）。
