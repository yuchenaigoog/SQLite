import json
import os
import re
import shutil
import sqlite3
import subprocess
import tempfile
import threading
import time
from typing import Any, Dict, List, Optional, Tuple

from excel_importer import (
    ALLOWED_SQL_TYPES,
    LEADING_ZERO_INT_RE,
    SAFE_TABLE_RE,
    resolve_dataset_db_path,
    sanitize_db_filename,
)

DEFAULT_AGY_MODEL = (os.environ.get("AGY_MODEL", "gemini-4-hydrogen-medium").strip()
                     or "gemini-4-hydrogen-medium")
MODEL_LABELS: Dict[str, str] = {
    "gemini-4-hydrogen-high": "Gemini 4 Hydrogen (High)",
    "gemini-4-hydrogen-medium": "Gemini 4 Hydrogen (Medium)",
    "gemini-4-hydrogen-low": "Gemini 4 Hydrogen (Low)",
    "gemini-4-hydrogen-xhigh": "Gemini 4 Hydrogen (XHigh)",
}


SAFE_MODEL_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9._-]{1,79}$")
ANSI_RE = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")
MODEL_LINE_RE = re.compile(r"^([a-z0-9][a-z0-9._-]+)\s+(\S.*)$")
MODELS_CACHE_TTL_SEC = 300
_MODELS_LOCK = threading.Lock()
_MODELS_CACHE: Dict[str, Any] = {"ts": 0.0, "models": []}


def get_model_label(model: Optional[str] = None) -> str:
    key = (model or DEFAULT_AGY_MODEL)
    return MODEL_LABELS.get(key, key)


def resolve_model(model: Optional[str]) -> Tuple[str, str]:
    """Validate an optional caller-supplied Gemini model id; fall back to the default model."""
    clean = (model or "").strip()
    if not clean:
        return DEFAULT_AGY_MODEL, get_model_label(DEFAULT_AGY_MODEL)
    if not SAFE_MODEL_RE.match(clean):
        raise ValueError("無效的模型名稱。")
    if not clean.lower().startswith("gemini"):
        raise ValueError("目前僅開放選用 Gemini 系列模型。")
    label = MODEL_LABELS.get(clean)
    if label is None:
        for item in list_agy_models():
            if item["id"] == clean:
                label = item["label"]
                break
    return clean, label or clean


def list_agy_models(force_refresh: bool = False) -> List[Dict[str, str]]:
    """Return Gemini models reported by `agy models` (cached 5 min); fall back to known labels."""
    now = time.time()
    with _MODELS_LOCK:
        cached = _MODELS_CACHE["models"]
        if (not force_refresh) and cached and now - _MODELS_CACHE["ts"] < MODELS_CACHE_TTL_SEC:
            return [dict(m) for m in cached]

    models: List[Dict[str, str]] = []
    agy_bin = find_agy_binary()
    if agy_bin:
        try:
            proc = subprocess.run(
                [agy_bin, "models"],
                capture_output=True,
                text=True,
                timeout=8,
            )
            seen = set()
            for raw_seg in re.split(r"[\r\n]+", (proc.stdout or "")):
                seg = ANSI_RE.sub("", raw_seg).strip()
                match = MODEL_LINE_RE.match(seg)
                if match:
                    model_id = match.group(1)
                    model_label = match.group(2).strip()
                    if (
                        model_id not in seen
                        and model_id.lower().startswith("gemini")
                        and model_label.lower().startswith("gemini")
                    ):
                        seen.add(model_id)
                        models.append({"id": model_id, "label": model_label})
        except (OSError, subprocess.SubprocessError):
            models = []

    if not models:
        models = [{"id": k, "label": v} for k, v in MODEL_LABELS.items()]
    if not any(m["id"] == DEFAULT_AGY_MODEL for m in models):
        models.insert(0, {"id": DEFAULT_AGY_MODEL, "label": get_model_label(DEFAULT_AGY_MODEL)})

    with _MODELS_LOCK:
        _MODELS_CACHE["ts"] = now
        _MODELS_CACHE["models"] = [dict(m) for m in models]
    return models


class AgyUnavailableError(Exception):
    """Raised when the local agy CLI binary cannot be found."""


class AgyAuthRequiredError(Exception):
    """Raised when the local agy CLI is installed but not logged in."""


class AgyExecutionError(Exception):
    """Raised when the local agy CLI returns a non-zero exit status."""


BUILTIN_DATASET_SCHEMAS: Dict[str, Dict[str, Any]] = {
    "products": {
        "table": "products",
        "label": "商品庫存",
        "columns": [
            {"key": "sku", "label": "商品編號", "sql_type": "TEXT", "filterable": False},
            {"key": "name", "label": "商品名稱", "sql_type": "TEXT", "filterable": False},
            {"key": "category", "label": "分類", "sql_type": "TEXT", "filterable": True},
            {"key": "price", "label": "單價", "sql_type": "INTEGER", "filterable": False},
            {"key": "stock", "label": "庫存", "sql_type": "INTEGER", "filterable": False},
            {"key": "status", "label": "狀態", "sql_type": "TEXT", "filterable": True},
            {"key": "description", "label": "商品說明", "sql_type": "TEXT", "filterable": False},
            {"key": "updated_at", "label": "更新時間", "sql_type": "TEXT", "filterable": False},
        ],
    },
    "customers": {
        "table": "customers",
        "label": "客戶資料",
        "columns": [
            {"key": "code", "label": "客戶編號", "sql_type": "TEXT", "filterable": False},
            {"key": "name", "label": "聯絡人", "sql_type": "TEXT", "filterable": False},
            {"key": "company", "label": "公司名稱", "sql_type": "TEXT", "filterable": False},
            {"key": "email", "label": "電子郵件", "sql_type": "TEXT", "filterable": False},
            {"key": "phone", "label": "聯絡電話", "sql_type": "TEXT", "filterable": False},
            {"key": "tier", "label": "等級", "sql_type": "TEXT", "filterable": True},
            {"key": "city", "label": "城市", "sql_type": "TEXT", "filterable": True},
            {"key": "notes", "label": "備註", "sql_type": "TEXT", "filterable": False},
            {"key": "created_at", "label": "建檔日期", "sql_type": "TEXT", "filterable": False},
        ],
    },
}


def find_agy_binary() -> Optional[str]:
    """Locate the agy CLI executable from AGY_BIN, PATH, or common install locations."""
    env_bin = os.environ.get("AGY_BIN", "").strip()
    if env_bin and os.path.isfile(env_bin) and os.access(env_bin, os.X_OK):
        return env_bin

    which_bin = shutil.which("agy")
    if which_bin:
        return which_bin

    candidates = [
        os.path.expanduser("~/.local/bin/agy"),
        os.path.expanduser("~/.antigravity/bin/agy"),
        "/usr/local/bin/agy",
        "/opt/homebrew/bin/agy",
        os.path.expanduser("~/.gemini/antigravity/bin/agy"),
    ]
    for path in candidates:
        if os.path.isfile(path) and os.access(path, os.X_OK):
            return path
    return None


def get_agy_status() -> Dict[str, Any]:
    """Return local agy CLI availability and version info."""
    agy_bin = find_agy_binary()
    if not agy_bin:
        return {"available": False, "path": None, "version": ""}

    version = ""
    try:
        proc = subprocess.run(
            [agy_bin, "--version"],
            capture_output=True,
            text=True,
            timeout=8,
        )
        out_text = (proc.stdout or proc.stderr or "").strip()
        if proc.returncode == 0 and out_text:
            version = out_text.splitlines()[0]
    except (OSError, subprocess.SubprocessError):
        version = ""

    return {
        "available": True,
        "path": agy_bin,
        "version": version,
        "model": DEFAULT_AGY_MODEL,
        "model_label": get_model_label(),
        "default_model": DEFAULT_AGY_MODEL,
        "default_model_label": get_model_label(),
        "models": list_agy_models(),
    }


def _open_readonly_db(db_path: str) -> sqlite3.Connection:
    abs_path = os.path.abspath(db_path)
    if not os.path.exists(abs_path):
        raise ValueError("找不到 SQLite 資料庫檔案。")
    conn = sqlite3.connect(f"file:{abs_path}?mode=ro", uri=True)
    conn.row_factory = sqlite3.Row
    return conn


def build_dataset_context(db_path: str, dataset_key: str, max_rows: int = 100) -> Dict[str, Any]:
    """Read schema, exact aggregate stats, and up to max_rows rows in strict SQLite read-only mode."""
    clean_key = (dataset_key or "").strip()
    if not clean_key:
        raise ValueError("請選擇要分析的資料表。")

    with _open_readonly_db(db_path) as conn:
        target_db_path = os.path.abspath(db_path)
        if clean_key in BUILTIN_DATASET_SCHEMAS:
            meta = BUILTIN_DATASET_SCHEMAS[clean_key]
            table_name = meta["table"]
            dataset_label = meta["label"]
            columns = meta["columns"]
        elif clean_key.startswith("custom:"):
            id_part = clean_key[len("custom:"):]
            if not id_part.isdigit():
                raise ValueError("無效的自訂資料表代碼。")
            row = conn.execute(
                "SELECT id, table_name, display_name, columns_json, db_file FROM imported_datasets WHERE id = ?",
                (int(id_part),),
            ).fetchone()
            if row is None:
                raise ValueError("找不到指定的匯入資料表。")
            table_name = row["table_name"]
            if not SAFE_TABLE_RE.match(table_name):
                raise ValueError("資料表名稱不合法。")
            dataset_label = row["display_name"]
            columns = json.loads(row["columns_json"])
            target_db_path = resolve_dataset_db_path(db_path, row["db_file"] or "")
        else:
            raise ValueError("不支援的資料表代碼。")

    data_conn = _open_readonly_db(target_db_path)
    try:
        row_count = data_conn.execute(f'SELECT COUNT(*) FROM "{table_name}"').fetchone()[0]

        numeric_stats: List[Dict[str, Any]] = []
        category_stats: List[Dict[str, Any]] = []
        for col in columns:
            col_key = col["key"]
            col_label = col["label"]
            sql_type = col.get("sql_type", "TEXT")
            if sql_type in ("INTEGER", "REAL"):
                agg = data_conn.execute(
                    f'''
                    SELECT
                        COUNT("{col_key}") AS cnt,
                        MIN("{col_key}") AS min_v,
                        MAX("{col_key}") AS max_v,
                        AVG("{col_key}") AS avg_v,
                        SUM("{col_key}") AS sum_v
                    FROM "{table_name}"
                    '''
                ).fetchone()
                numeric_stats.append(
                    {
                        "column": col_label,
                        "count": agg["cnt"],
                        "min": agg["min_v"],
                        "max": agg["max_v"],
                        "avg": round(agg["avg_v"], 2) if agg["avg_v"] is not None else None,
                        "sum": round(agg["sum_v"], 2) if isinstance(agg["sum_v"], float) else agg["sum_v"],
                    }
                )
            elif col.get("filterable"):
                groups = data_conn.execute(
                    f'''
                    SELECT CAST("{col_key}" AS TEXT) AS val, COUNT(*) AS cnt
                    FROM "{table_name}"
                    WHERE "{col_key}" IS NOT NULL AND CAST("{col_key}" AS TEXT) != ''
                    GROUP BY CAST("{col_key}" AS TEXT)
                    ORDER BY cnt DESC, val ASC
                    LIMIT 15
                    '''
                ).fetchall()
                if groups:
                    category_stats.append(
                        {
                            "column": col_label,
                            "distribution": [
                                {"value": g["val"], "count": g["cnt"]} for g in groups
                            ],
                        }
                    )

        select_sql = ", ".join(f'"{c["key"]}"' for c in columns)
        raw_rows = data_conn.execute(
            f'SELECT {select_sql} FROM "{table_name}" ORDER BY id ASC LIMIT ?',
            (max_rows,),
        ).fetchall()

        labeled_rows: List[Dict[str, Any]] = []
        for r in raw_rows:
            item: Dict[str, Any] = {}
            for c in columns:
                item[c["label"]] = r[c["key"]]
            labeled_rows.append(item)
    finally:
        data_conn.close()

    return {
        "dataset_key": clean_key,
        "dataset_label": dataset_label,
        "row_count": row_count,
        "sampled_rows": len(labeled_rows),
        "columns": [
            {"label": c["label"], "type": c.get("sql_type", "TEXT")} for c in columns
        ],
        "numeric_stats": numeric_stats,
        "category_stats": category_stats,
        "rows": labeled_rows,
    }


def build_analysis_prompt(context: Dict[str, Any], question: str) -> str:
    """Construct a grounded Traditional Chinese prompt from read-only SQLite data."""
    payload_json = json.dumps(
        {
            "資料表": context["dataset_label"],
            "總筆數": context["row_count"],
            "提供明細筆數": context["sampled_rows"],
            "欄位定義": context["columns"],
            "數值欄位精確統計": context["numeric_stats"],
            "分類欄位分布統計": context["category_stats"],
            "資料明細": context["rows"],
        },
        ensure_ascii=False,
    )
    return (
        "你是一位精確且專業的資料分析師。請「完全依據」以下從本機 SQLite 資料庫讀取的真實資料，用繁體中文回答使用者的問題。\n"
        "規則：\n"
        "1. 只能使用下方提供的統計與資料明細作答，嚴禁編造或推測不存在的數字與紀錄；若資料不足請明確說明。\n"
        "2. 不要呼叫任何外部工具、不要讀寫檔案。\n"
        "3. 回覆請條理分明（可使用標題、條列重點與精確數字）。\n\n"
        f"使用者問題：{question}\n\n"
        f"資料庫內容（JSON）：\n{payload_json}"
    )


def run_agy_prompt(prompt: str, timeout_sec: int = 90, model: Optional[str] = None) -> Dict[str, Any]:
    """Execute local agy CLI in headless print mode and return the text response."""
    chosen_model, chosen_label = resolve_model(model)
    agy_bin = find_agy_binary()
    if not agy_bin:
        raise AgyUnavailableError(
            "找不到本機 agy CLI，請先安裝 Antigravity CLI（~/.local/bin/agy）後再試。"
        )

    started = time.time()
    proc = subprocess.run(
        [agy_bin, "--model", chosen_model, "-p", prompt, "--output-format", "json", "--disable-slash-commands"],
        cwd=tempfile.gettempdir(),
        capture_output=True,
        text=True,
        timeout=timeout_sec,
    )
    elapsed_ms = int((time.time() - started) * 1000)

    stdout = (proc.stdout or "").strip()
    stderr = (proc.stderr or "").strip()
    combined_lower = (stdout + "\n" + stderr).lower()

    if any(
        phrase in combined_lower
        for phrase in ("authentication required", "not authenticated", "please login", "run agy to authenticate")
    ):
        raise AgyAuthRequiredError(
            "本機 agy 尚未完成登入驗證，請先在終端機執行一次 `agy` 完成 Google 帳號登入後再試。"
        )

    if proc.returncode != 0:
        detail = stderr or stdout or f"exit code {proc.returncode}"
        raise AgyExecutionError(f"agy 執行失敗：{detail[:300]}")

    answer = stdout
    if stdout.startswith("{"):
        try:
            parsed = json.loads(stdout)
            if isinstance(parsed, dict) and parsed.get("response") is not None:
                answer = str(parsed["response"]).strip()
        except json.JSONDecodeError:
            pass

    if not answer:
        raise AgyExecutionError("agy 未回傳任何分析內容。")

    return {
        "answer": answer,
        "elapsed_ms": elapsed_ms,
        "model": chosen_model,
        "model_label": chosen_label,
    }


def ask_dataset(db_path: str, dataset_key: str, question: str, model: Optional[str] = None) -> Dict[str, Any]:
    """Analyze a SQLite dataset using local agy CLI for the given question."""
    clean_question = (question or "").strip()
    if not clean_question:
        raise ValueError("請輸入想要詢問 AI 的分析問題。")
    if len(clean_question) > 1000:
        raise ValueError("問題長度請控制在 1000 字以內。")

    chosen_model, chosen_label = resolve_model(model)
    context = build_dataset_context(db_path=db_path, dataset_key=dataset_key, max_rows=100)
    prompt = build_analysis_prompt(context=context, question=clean_question)
    result = run_agy_prompt(prompt=prompt, model=model)

    return {
        "answer": result["answer"],
        "elapsed_ms": result["elapsed_ms"],
        "dataset_label": context["dataset_label"],
        "row_count": context["row_count"],
        "sampled_rows": context["sampled_rows"],
        "engine": "agy",
        "model": result.get("model", chosen_model),
        "model_label": result.get("model_label", chosen_label),
    }


def _extract_json_object(raw_text: str) -> Dict[str, Any]:
    """Extract a JSON object from raw LLM text, stripping optional Markdown fences."""
    cleaned = (raw_text or "").strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        parsed = json.loads(cleaned)
        if isinstance(parsed, dict):
            return parsed
    except json.JSONDecodeError:
        pass

    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start >= 0 and end > start:
        try:
            parsed = json.loads(cleaned[start:end + 1])
            if isinstance(parsed, dict):
                return parsed
        except json.JSONDecodeError:
            pass
    raise AgyExecutionError("AGY AI 未回傳有效的 JSON 結構化分析結果。")


def analyze_import_sheet_with_ai(
    filename: str,
    sheet_analysis: Dict[str, Any],
    model: Optional[str] = None,
) -> Dict[str, Any]:
    """Use local agy CLI to analyze an uploaded sheet and recommend DB name, types, and indexes."""
    columns = sheet_analysis.get("columns") or []
    preview_rows = (sheet_analysis.get("preview_rows") or [])[:5]
    summary_payload = {
        "檔名": filename,
        "工作表": sheet_analysis.get("sheet_name", ""),
        "總筆數": sheet_analysis.get("row_count", 0),
        "欄位": [
            {
                "key": c["key"],
                "label": c["label"],
                "detected_type": c["sql_type"],
                "non_empty": c["non_empty"],
                "missing": c["missing"],
                "unique_count": c["unique_count"],
                "sample_values": c.get("sample_values", []),
                "min_value": c.get("min_value"),
                "max_value": c.get("max_value"),
            }
            for c in columns
        ],
        "前5筆預覽": preview_rows,
    }

    prompt = (
        "你是一位資深 SQLite 資料庫架構師。請分析以下即將匯入的 Excel/CSV 工作表結構與樣本資料，並回傳「純 JSON 物件」（不要包含任何解說文字或 Markdown 標記以外的內容）。\n"
        "JSON 格式規範：\n"
        "{\n"
        '  "suggested_db_name": "全小寫英文蛇形命名，例如 sales_2026（不含 .db 副檔名，長度 3~32 字元）",\n'
        '  "suggested_display_name": "適合使用者在網頁看到的繁體中文資料表名稱",\n'
        '  "domain_category": "簡短領域分類，例如 銷售訂單 / 客戶名錄 / 庫存清冊 / 財務帳務",\n'
        '  "summary": "2 至 3 句繁體中文摘要：說明這份資料的用途與欄位品質觀察",\n'
        '  "recommended_indexes": ["col_1"],\n'
        '  "columns": [\n'
        '    {"key": "col_1", "recommended_type": "TEXT 或 INTEGER 或 REAL", "description": "繁體中文欄位用途簡述", "warning": "若有空值或異常請提醒，無則留空字串"}\n'
        "  ]\n"
        "}\n\n"
        "重要規則：\n"
        "1. 像電話號碼（如 0912345678）、郵遞區號、有前導 0 的編號必須維持 TEXT。\n"
        "2. recommended_indexes 只能填寫輸入欄位中存在的 key（例如 col_1），最多選 3 個最適合查詢篩選的欄位。\n"
        "3. 只輸出合法 JSON。\n\n"
        f"待分析資料：\n{json.dumps(summary_payload, ensure_ascii=False)}"
    )

    raw_res = run_agy_prompt(prompt=prompt, timeout_sec=90, model=model)
    parsed = _extract_json_object(raw_res["answer"])

    col_lookup: Dict[str, Dict[str, Any]] = {c["key"]: c for c in columns}
    raw_db_name = str(parsed.get("suggested_db_name", "")).strip()
    fallback_stem = sheet_analysis.get("suggested_db_name") or "dataset"
    clean_db_stem = sanitize_db_filename(raw_db_name or fallback_stem, fallback_prefix="dataset")[:-3]

    display_name = str(parsed.get("suggested_display_name", "")).strip() or sheet_analysis.get("suggested_display_name", "")
    domain_category = str(parsed.get("domain_category", "")).strip() or "一般資料"
    summary = str(parsed.get("summary", "")).strip()

    raw_indexes = parsed.get("recommended_indexes") or []
    rec_indexes: List[str] = []
    if isinstance(raw_indexes, list):
        for k in raw_indexes:
            ks = str(k).strip()
            if ks in col_lookup and ks not in rec_indexes:
                rec_indexes.append(ks)
            if len(rec_indexes) >= 3:
                break

    ai_col_map: Dict[str, Dict[str, str]] = {}
    raw_cols = parsed.get("columns") or []
    if isinstance(raw_cols, list):
        for item in raw_cols:
            if not isinstance(item, dict):
                continue
            c_key = str(item.get("key", "")).strip()
            if c_key not in col_lookup:
                continue
            orig_col = col_lookup[c_key]
            rec_type = str(item.get("recommended_type", orig_col["sql_type"])).upper()
            if rec_type not in ALLOWED_SQL_TYPES:
                rec_type = orig_col["sql_type"]
            samples = orig_col.get("sample_values") or []
            if any(LEADING_ZERO_INT_RE.match(str(s)) for s in samples):
                rec_type = "TEXT"
            ai_col_map[c_key] = {
                "key": c_key,
                "recommended_type": rec_type,
                "description": str(item.get("description", "")).strip(),
                "warning": str(item.get("warning", "")).strip(),
            }

    normalized_cols: List[Dict[str, str]] = []
    for c in columns:
        c_key = c["key"]
        if c_key in ai_col_map:
            normalized_cols.append(ai_col_map[c_key])
        else:
            normalized_cols.append(
                {
                    "key": c_key,
                    "recommended_type": c["sql_type"],
                    "description": "",
                    "warning": "",
                }
            )

    return {
        "suggested_db_name": clean_db_stem,
        "suggested_display_name": display_name,
        "domain_category": domain_category,
        "summary": summary,
        "recommended_indexes": rec_indexes,
        "columns": normalized_cols,
        "elapsed_ms": raw_res["elapsed_ms"],
        "model": raw_res.get("model", DEFAULT_AGY_MODEL),
        "model_label": raw_res.get("model_label", get_model_label()),
    }
