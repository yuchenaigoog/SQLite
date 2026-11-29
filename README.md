# SQLite 資料查詢與 Excel 匯入系統

這是一個零外部套件依賴的 Python 3 + SQLite 網頁系統，提供帳號分權登入、條件查詢、AI 資料分析，以及 **Excel (`.xlsx`) / CSV (`.csv`) 上傳分析與 SQLite 入庫**功能。支援使用者自助建立查詢帳號，也可由管理員建立不同角色的帳號並指定每個帳號使用的 Gemini 模型。

## 專案結構

- `schema.sql`：SQLite 資料表結構（`users` 含角色與個人 `ai_model`、`sessions`、`products`、`customers`、`imported_datasets`）
- `auth.py`：PBKDF2-HMAC-SHA256 密碼雜湊與 SQLite Session 管理
- `init_db.py`：資料庫初始化與遷移（含 `users.ai_model`）、預設帳號／範例資料寫入，以及 `--add-user` 帳號管理 CLI
- `excel_importer.py`：原生 `.xlsx` / `.csv` 解析、批次合併、重複資料去重、自動備份與寫入獨立 `.db`（`databases/*.db`）
- `ai_analyst.py`：以唯讀模式讀取 SQLite 統計與明細，透過本機 `agy` CLI 進行自然語言問答與匯入結構 AI 分析（僅顯示 Gemini 模型）
- `databases/`：自動存放各匯入檔案或批次合併產生的獨立 SQLite `.db` 資料庫檔案
- `backups/`：自動保留每次匯入的原始檔備份（`backups/uploads/`）與 SQLite `.db` 快照（`backups/db/`）
- `server.py`：Python 原生 `ThreadingHTTPServer` 後端 API，包含帳號註冊、管理員帳號管理與每帳號模型強制套用
- `static/`：前端登入／註冊頁、帳號管理、資料查詢、Excel 匯入與格式化 AI 結果介面（`index.html`、`style.css`、`app.js`）
- `sample_sales.xlsx`：隨附的測試用雙工作表 Excel 範例檔
- `tests/test_app.py`：自動化單元測試與 API 整合測試

## 快速啟動

1. 初始化或升級 SQLite 資料庫：

```bash
cd /path/to/SQLite
python3 init_db.py
```

2. 啟動網頁伺服器：

```bash
python3 server.py
```

啟動後在瀏覽器開啟：`http://127.0.0.1:8080`

## 預設登入帳號

| 帳號 | 密碼 | 角色權限 |
| --- | --- | --- |
| `admin` | `admin123` | 管理員（可查詢與匯入／刪除匯入資料表） |
| `importer` | `import123` | 資料匯入員（可查詢與匯入／刪除 Excel 資料表） |
| `viewer` | `viewer123` | 一般查詢員（僅唯讀查詢） |

## 使用者帳號與模型設定

- 登入頁點選「建立新帳號」即可提出註冊申請。申請帳號固定為**查詢員**，使用系統預設模型 `gemini-4-hydrogen-medium`；管理員審核開通前無法登入。
- 管理員登入後，從上方「使用者帳號」頁面查看待審核數量並開通申請；管理員也可直接建立已開通帳號，指定角色（查詢員、匯入員、管理員）及 Gemini 模型，或替現有帳號更換模型。
- 每位使用者在 AI 查詢及 Excel 匯入 AI 分析時，伺服器都會套用該帳號指定的模型。前端會顯示目前指定模型，無法透過請求參數改用其他模型。
- 新增的 `ai_model` 與 `account_status` 欄位會在啟動／初始化時自動遷移；舊帳號會沿用預設模型並維持已開通狀態。

## Excel / CSV 匯入流程

1. 使用 `importer`（`import123`）或 `admin`（`admin123`）登入。
2. 點擊上方導覽列的 **「Excel 資料匯入」**。
3. 可單選或**一次多選多個 `.xlsx`／`.csv` 檔案**進行批次匯入；同欄位格式的檔案會自動合併為同一個獨立 `.db` 資料庫。
4. 系統會自動辨識工作表、偵測檔案 SHA-256 指紋與同檔／跨檔重複列；若勾選「**使用本機 AGY AI 自動分析**」，會呼叫目前登入帳號指定的 Gemini 模型，自動產出**資料摘要、欄位用途說明、建議索引與獨立資料庫檔名（`.db`）**。
5. 重複資料預設採用「**自動略過重複資料（並顯示明細）**」，也可改選覆蓋或全部保留；每次寫入前後皆會自動將原始檔案備份至 `backups/uploads/`、將 SQLite 快照備份至 `backups/db/`，並可於畫面下方「自動備份紀錄」直接下載。

## 本機 AGY AI 智慧分析

登入後可點擊上方導覽列的 **「AI 智慧分析」**，選擇任意內建或已匯入的 SQLite 資料表並用中文提問，後端會以唯讀模式（`mode=ro`）擷取統計與資料明細，交由本機 `agy` CLI（`~/.local/bin/agy`）分析後將結果直接顯示於網頁上。回答會格式化標題、段落、清單、Markdown 表格、程式碼與安全連結；結果卡也會顯示問題、資料筆數、耗時和模型，並可複製回答。

AI 分析使用的模型由管理員在「使用者帳號」頁面設定。若系統顯示本機 `agy` 尚未登入，請先於終端機執行一次 `agy` 完成 Google 帳號登入即可。

## 以命令列新增或修改登入帳號

一般使用建議由管理員透過網頁「使用者帳號」頁面管理，這樣可同時指定模型。也可使用 CLI 建立或更新帳號；CLI 未指定模型時會使用系統預設模型：

```bash
python3 init_db.py --add-user alice MyStrongPass123 --name "Alice Wang" --role importer
```

## 執行測試

```bash
python3 -m unittest discover -s tests -v
```
