# 專案交接與 Antigravity 工作區規則（AGENTS.md）

## 1. 語言與互動偏好
- 本專案的所有詢問、回答、文件與介面文案，一律預設使用**台灣繁體中文（`zh-TW`）**與台灣慣用技術詞彙（例如：資料庫、檔案、資料夾、程式碼、伺服器、終端機、專案、設定）。
- 程式碼識別字、指令、檔案路徑與 API 名稱維持原樣，說明與回覆直接以台灣繁體中文呈現，不須再詢問語言偏好。

## 2. 專案架構概覽
本專案為純 **Python 3 標準函式庫**（零第三方 `pip` 相依套件）實作的 SQLite 資料查詢、AI 智慧分析與 Excel/CSV 批次匯入 Web 系統：
- `server.py`：HTTP 伺服器、靜態資源、認證 Cookie、查詢與匯入/備份 API。
- `excel_importer.py`：Excel（`.xlsx` / `.xlsm`）與 CSV 解析、欄位自動推斷、批次格式分組（`schema_signature`）合併、列層級去重與備份引擎。
- `ai_analyst.py`：呼叫本機 `agy` CLI 進行自然語言查表分析與匯入欄位語意推斷。
- `init_db.py` / `schema.sql`：初始化 `data.db`（系統使用者含個人 `ai_model`、Session、資料集索引、`import_history`）與結構遷移。
- `auth.py`：密碼雜湊與 Session 管理。
- `static/`（`index.html`、`app.js`、`style.css`）：單頁式前端介面。
- `tests/test_app.py`：共 26 項單元與 API 整合測試。

## 3. 不可破壞的核心產品規格
1. **AI 模型預設與選單限制**：
   - AGY 預設模型固定為 `gemini-4-hydrogen-medium`（`Gemini 4 Hydrogen (Medium)`）。
   - 管理員可為每個帳號指定可用的 Gemini 模型；AI 查詢與匯入 AI 分析都必須由伺服器強制套用登入帳號的 `ai_model`，不可採信客戶端傳入的模型值。
   - AI 查詢與匯入分析介面顯示該帳號指定的模型且不可自行更換；管理員帳號管理頁的模型選單只列出 Gemini 模型。
2. **使用者帳號建立與管理**：
   - 登入頁允許提出自助註冊申請；申請只能建立 `viewer`，採用預設模型並以 `account_status="pending"` 儲存，管理員開通前登入必須被拒絕；不可透過註冊請求指定角色、模型或開通狀態。
   - 管理員可查看待審核數量並開通待審核帳號，也可直接建立已開通的 `viewer`、`importer`、`admin` 帳號並指定 Gemini 模型；只有管理員可讀取帳號清單、開通帳號及更改帳號模型。
   - 帳號名稱為 3 至 32 個英數字、底線、句點或連字號；密碼為 8 至 256 個字元。
3. **批次匯入與同格式自動合併**：
   - 支援一次上傳多個 `.xlsx` / `.xlsm` / `.csv` 檔案。
   - 欄位結構相同（`schema_signature` 一致）的檔案會自動分組，預設合併寫入同一個獨立 `.db`（存放於 `databases/`）；亦支援透過 `append_custom:<dataset_id>` 附加到既有的同格式自訂資料表。
4. **原始檔與 `.db` 一致性自動備份**：
   - 每次匯入會自動建立兩類時間戳備份並寫入 `import_history`：
     - 原始上傳檔備份：`backups/uploads/`（含時間戳與 SHA-256 前綴）。
     - SQLite `.db` 快照備份：`backups/db/`（以 `sqlite3.Connection.backup()` 產生一致性快照）。
   - 前端「自動備份紀錄」提供原始檔與 `.db` 快照下載（`/api/backups`、`/api/backups/download`）。
5. **防重複檢查與預設自動略過**：
   - 同時提供檔案層（SHA-256）重複警示與資料列層（Row Signature）去重（偵測檔案內重複、跨檔重複與資料庫既有重複）。
   - 預設模式為 `dedupe_mode="skip"`（自動略過重複資料），並在介面顯示「已自動略過的重複資料明細」（來源檔案、工作表、原始列號、重複原因、資料預覽）。
6. **AI 結果顯示**：
   - AI 回答與歷史回答均使用安全 DOM 節點格式化標題、段落、清單、Markdown 表格、程式碼、引用與 HTTP(S) 連結，不可將模型輸出直接指定給 `innerHTML`。
   - 最新結果需呈現原始問題、資料集、取樣筆數、耗時、模型與複製回答操作。

## 4. 新電腦啟動與驗證指令
在新電腦取得專案並以 Antigravity 開啟為 Workspace 後，可依序執行：

```bash
# 1. 若未複製舊的 data.db，先初始化資料庫
python3 init_db.py

# 2. 執行全部自動化測試（應為 26 項全數通過）
python3 -m unittest discover -s tests -v

# 3. 啟動本機 Web 伺服器
python3 server.py --host 127.0.0.1 --port 8080
```

- **AI 功能前置條件**：本機需已安裝並登入 `agy` CLI（可執行 `agy --version` 與 `agy models` 驗證；若 `agy` 不在預設 `PATH`，可設定環境變數 `AGY_BIN`）。
- **預設測試帳號**：
  - 匯入員：`importer / import123`
  - 管理員：`admin / admin123`
  - 一般查詢：`viewer / viewer123`
