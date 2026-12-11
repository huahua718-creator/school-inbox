# LINE 教師收件幫手

教師從現有 LINE 官方帳號開啟 LIFF，即可選擇收件項目、上傳一份或多份文件並查看收據。召集人使用試算表管理名單、項目及公告，Google Drive 保存所有版本。

## 檔案

| 檔案 | 用途 |
| --- | --- |
| `index.html` | 單檔 LIFF，上傳表單及收據 |
| `gas/Main.gs`、`gas/Data.gs` | 身分驗證、API、Drive 歸檔與 Sheets 存取 |
| `gas/AiOrganizer.gs`、`gas/Gemini.gs` | 待整理檔案分類與 Gemini 共用呼叫 |
| `gas/MissingTracker.gs`、`gas/DailyReport.gs` | 缺交統計、LINE 推播與 Email |
| `gas/Setup.gs`、`gas/appsscript.json` | 初始化六張工作表、產生綁定碼及安裝排程 |
| `vercel.json` | 將單一網頁建置為 Vercel 靜態網站 |

## Google Apps Script

1. 建立一份 Google 試算表及一個 Drive 收件根資料夾。初次測試請使用專用資料夾。
2. 建立 Apps Script 專案，將 `gas/` 內每個 `.gs` 檔新增並貼入。可在「專案設定」顯示資訊清單，再貼入 `appsscript.json`。專案時區為 `Asia/Taipei`。
3. 在「專案設定 → 指令碼屬性」填入下表，再執行 `setupSheets()`。同一試算表可重跑初始化。
4. 在 `系統設定` 填入根目錄 ID 及通知設定。在 `教師名單` 填入唯一的編號與姓名，啟用教師的 `active` 填 `TRUE`。在 `收件項目` 填入唯一項目編號（保留 `OTHER` 給系統）、名稱、資料夾、截止日、`OPEN` 或 `CLOSED`，再填 `ALL` 或應繳的姓名。公告的 `is_reported` 填 `FALSE`。
5. 執行 `generateTeacherBindingCodes()`，在 Apps Script 執行記錄讀取新代碼，個別交給教師。遺失時清除對應 `line_user_id` 儲存格的備註再重跑。已綁定的教師換 LINE 帳號時，請先確認身分，再清除該格內容和備註並重發。能查看發碼執行記錄的人也能查看新碼。
6. 部署為「網頁應用程式」，設定「執行身分：我」與「誰可以存取：所有人」。確認 Google Workspace 政策允許匿名存取 GAS 網頁應用程式，教師身分由 LINE 憑證在後端驗證。複製結尾為 `/exec` 的部署 URL。日後更新 GAS 時，編輯現有部署並建立新版本，可保留 URL。

| 指令碼屬性 | 值 |
| --- | --- |
| `SPREADSHEET_ID` | 試算表網址中 `/d/` 與 `/edit` 間的 ID |
| `LINE_LOGIN_CHANNEL_ID` | 建立 LIFF 的 LINE Login 頻道 ID |
| `LINE_CHANNEL_ACCESS_TOKEN` | 既有官方帳號的 Messaging API Channel Access Token。使用 LINE 報告時填入 |
| `GEMINI_API_KEY` | Google AI Studio 的 Gemini API 金鑰 |
| `GEMINI_MODEL` | 選填。預設 `gemini-3.5-flash-lite` |

試算表設定中的 `REPORT_CHANNEL` 可用 `LINE`、`EMAIL` 或 `BOTH`。LINE 使用 `ADMIN_LINE_USER_ID`，請使用同一 LINE Developers Provider 所發的使用者 ID，並確認召集人可接收既有官方帳號的推播。`ADMIN_EMAIL` 用於 Email 報告，也可在 LINE API 明確失敗時備援。使用 `BOTH` 時兩個管道須各自成功。LINE API 成功代表平台已接受請求。

`REQUIRE_BIND_CODE` 預設為 `TRUE`。若切換為 `FALSE`，持有連結且已透過 LINE 登入者可自行選擇並綁定任一尚未綁定的在職教師。預先填入經確認的 `line_user_id` 也可讓教師開頁即自動帶入姓名。

## GitHub、Vercel 與 LINE

1. 將專案放入 GitHub，從 Vercel 匯入 Repo，選擇 Other 或使用 Repo 內的設定。取得正式 HTTPS 網址。
2. 在既有 Bot 的 LINE Developers Provider 建立或使用一個 LINE Login 頻道，新增 LIFF。Endpoint URL 填 Vercel 正式首頁網址，建議畫面尺寸 Full，Scopes 勾選 `openid` 及 `profile`。若需要讓頻道設定以外的教師登入，確認頻道已發布。
3. 將 LIFF ID 與 GAS `/exec` 網址填入 `index.html` 頂端的 `LIFF_ID`、`GAS_URL`，更新 Vercel 部署。金鑰只填在 GAS 指令碼屬性。
4. 將 `https://liff.line.me/{LIFF ID}` 放到現有 Bot 的圖文選單或訊息按鈕。確認頁面可從手機 LINE 開啟，再發給教師。

LIFF 初始化和上傳皆採用 POST `text/plain;charset=utf-8`。LINE ID token 放在請求本文，由 GAS 向 LINE 驗證。對 `/exec` 發送 GET 可確認服務的基本回應。

## 接入現有通知 Bot

本專案的正式入口為 [教師收件](https://school-inbox-xi.vercel.app/)，可填入新 LIFF 的 Endpoint URL。

[既有通知 Bot 的快捷選單](https://github.com/huahua718-creator/linebot-shcool-notifier/blob/400c2b6017bf1537a6af2aaeeb96ca7f9401c9db/src/Code.gs#L1529-L1575) 使用 `getQuickReplyForUser()` 產生按鈕。要放進 Bot 對話，可新增「上傳文件」URI 按鈕，連到 `https://liff.line.me/{收件 LIFF ID}`。也可以在 LINE Official Account Manager 的圖文選單加同一連結。發文入口使用既有 LIFF ID，收件入口使用另一個 LIFF ID，兩者可建在同一 LINE Login 頻道。收件後端使用自己的 Apps Script 部署及收件試算表。

## 排程與歸檔

- 先在 GAS 執行 `updateMissingReport()` 建立第一份統計。由後續維護專案的帳戶執行一次 `installTriggers()`。
- 台灣時間 08:00、17:00 附近發報告，18:00 附近執行 AI 整理，最早 18:10 且當日 AI 批次完成後更新缺交統計。五分鐘觸發器受 Apps Script 排程影響，報告會標示最近統計日期。晚間新增資料夾在次日上午報告中列出。
- 同一項目重交保留每個版本及每份收件紀錄。選了「其他」的檔案移入待整理區，AI 整理後仍以 `OTHER` 記錄。指定項目的缺交統計依教師名稱及原繳交項目計算，因此請教師優先選擇正式項目。
- 預設僅向 Gemini 提供待整理檔名、教師姓名、資料夾名稱及需要摘要的公告。若學校允許，可將 `AI_INCLUDE_FILE_CONTENT` 改為 `TRUE`，一併提供小於 5 MB 的支援圖片或 PDF。每批最多 20 檔，API 分類失敗時保留待整理並列入報告。規格中的 Gemini 2.5 Flash 原端點已自動轉送至 3.5 Flash-Lite。 [Google 模型公告](https://aistudio.google.com/docs/deprecations#gemini-2.5-flash-models)
- 上傳支援 `.doc`、`.docx`、`.xls`、`.xlsx`、`.pdf`，以及 JPEG、PNG、GIF、WebP、HEIC、HEIF、AVIF、BMP、TIFF、ICO、JFIF、DNG。單檔上限 15 MiB（15 × 1,024² 位元組）。
- 請從 LINE 手機端試一次首次綁定、15 MB 上傳、同一項目重交與選擇「其他」。在 GAS 手動執行 `organizeInbox()` 及 `updateMissingReport()` 查驗 Drive 和試算表，再執行 `sendDailyReport()` 試發至召集人。
