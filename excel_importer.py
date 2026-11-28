import csv
import hashlib
import io
import json
import math
import os
import posixpath
import re
import secrets
import sqlite3
import time
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Set, Tuple

MAX_UPLOAD_BYTES = 10 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 50 * 1024 * 1024
ALLOWED_SQL_TYPES = ("TEXT", "INTEGER", "REAL")
SAFE_TABLE_RE = re.compile(r"^imp_[a-z0-9_]+$")
SAFE_DB_FILE_RE = re.compile(r"^[a-z0-9][a-z0-9_-]{0,48}\.db$")
CELL_REF_RE = re.compile(r"^([A-Za-z]+)")
LEADING_ZERO_INT_RE = re.compile(r"^0\d+$")
INT_RE = re.compile(r"^[+-]?\d+$")


def sanitize_db_filename(name: str, fallback_prefix: str = "dataset") -> str:
    """Normalize a desired database name into a safe lowercase ASCII .db filename."""
    raw = (name or "").strip().lower()
    if raw.endswith(".db"):
        raw = raw[:-3]
    slug = re.sub(r"[^a-z0-9_-]+", "_", raw).strip("_-")
    if len(slug) > 48:
        slug = slug[:48].rstrip("_-")
    if not slug or not slug[0].isalnum():
        slug = f"{fallback_prefix}_{time.strftime('%Y%m%d_%H%M%S')}"
    return f"{slug}.db"


def get_databases_dir(main_db_path: str) -> str:
    """Return the directory path where standalone imported SQLite files live."""
    return os.path.join(os.path.dirname(os.path.abspath(main_db_path)), "databases")


def get_backups_dir(main_db_path: str) -> str:
    """Return the root directory path where automatic backups live."""
    return os.path.join(os.path.dirname(os.path.abspath(main_db_path)), "backups")


def resolve_dataset_db_path(main_db_path: str, db_file: str) -> str:
    """Safely resolve the SQLite file path for an imported dataset."""
    if not db_file:
        return os.path.abspath(main_db_path)
    if not SAFE_DB_FILE_RE.match(db_file):
        raise ValueError("資料庫檔案名稱不合法。")
    db_dir = os.path.realpath(get_databases_dir(main_db_path))
    candidate = os.path.realpath(os.path.join(db_dir, db_file))
    if candidate != db_dir and not candidate.startswith(db_dir + os.sep):
        raise ValueError("資料庫檔案路徑不合法。")
    return candidate


def allocate_unique_db_filename(main_db_path: str, desired_name: str) -> str:
    """Allocate a non-colliding .db filename inside the databases/ directory."""
    base_file = sanitize_db_filename(desired_name)
    stem = base_file[:-3]
    db_dir = get_databases_dir(main_db_path)
    os.makedirs(db_dir, exist_ok=True)

    candidate = f"{stem}.db"
    counter = 2
    while os.path.exists(os.path.join(db_dir, candidate)):
        max_stem = 48 - len(f"_{counter}")
        candidate = f"{stem[:max_stem].rstrip('_-')}_{counter}.db"
        counter += 1
    return candidate


def _safe_backup_filename(filename: str, fallback: str = "upload.bin") -> str:
    base = os.path.basename((filename or "").strip())
    stem, ext = os.path.splitext(base)
    clean_ext = re.sub(r"[^a-zA-Z0-9.]", "", ext.lower())[:10]
    clean_stem = re.sub(r"[^a-zA-Z0-9_-]+", "_", stem).strip("_-")[:40]
    if not clean_stem:
        clean_stem = os.path.splitext(fallback)[0] or "file"
    if not clean_ext:
        clean_ext = os.path.splitext(fallback)[1] or ""
    return f"{clean_stem}{clean_ext}"


def save_raw_file_backup(
    main_db_path: str,
    filename: str,
    raw_bytes: bytes,
    file_sha256: str,
) -> str:
    """Save an immutable timestamped copy of the uploaded raw Excel/CSV file under backups/uploads/."""
    if not main_db_path:
        return ""
    uploads_dir = os.path.join(get_backups_dir(main_db_path), "uploads")
    os.makedirs(uploads_dir, exist_ok=True)
    ts = time.strftime("%Y%m%d_%H%M%S")
    sha_prefix = (file_sha256 or compute_file_sha256(raw_bytes))[:8]
    safe_name = _safe_backup_filename(filename, fallback="upload.xlsx")
    fname = f"{ts}_{sha_prefix}_{safe_name}"
    target = os.path.join(uploads_dir, fname)
    if os.path.exists(target):
        fname = f"{ts}_{sha_prefix}_{secrets.token_hex(2)}_{safe_name}"
        target = os.path.join(uploads_dir, fname)
    with open(target, "wb") as f:
        f.write(raw_bytes)
    return f"backups/uploads/{fname}"


def backup_sqlite_db(main_db_path: str, source_db_path: str, label: str = "") -> str:
    """Create a consistent SQLite snapshot under backups/db/ using sqlite3.Connection.backup()."""
    if not main_db_path or not source_db_path or not os.path.exists(source_db_path):
        return ""
    db_backup_dir = os.path.join(get_backups_dir(main_db_path), "db")
    os.makedirs(db_backup_dir, exist_ok=True)
    ts = time.strftime("%Y%m%d_%H%M%S")
    raw_label = label or os.path.basename(source_db_path)
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", os.path.splitext(raw_label)[0]).strip("_-")[:36] or "sqlite"
    fname = f"{ts}_{slug}.db"
    dst_path = os.path.join(db_backup_dir, fname)
    if os.path.exists(dst_path):
        fname = f"{ts}_{slug}_{secrets.token_hex(2)}.db"
        dst_path = os.path.join(db_backup_dir, fname)

    src_conn = sqlite3.connect(source_db_path)
    dst_conn = sqlite3.connect(dst_path)
    try:
        src_conn.backup(dst_conn)
    finally:
        dst_conn.close()
        src_conn.close()
    return f"backups/db/{fname}"


def resolve_backup_path(main_db_path: str, rel_path: str) -> str:
    """Resolve and validate a backup file path strictly inside backups/."""
    clean_rel = (rel_path or "").strip().lstrip("/")
    if not clean_rel or "\x00" in clean_rel or not clean_rel.startswith("backups/"):
        raise ValueError("無效的備份檔案路徑。")
    project_dir = os.path.dirname(os.path.abspath(main_db_path))
    backups_root = os.path.realpath(get_backups_dir(main_db_path))
    candidate = os.path.realpath(os.path.join(project_dir, clean_rel))
    if candidate != backups_root and not candidate.startswith(backups_root + os.sep):
        raise ValueError("禁止存取備份目錄以外的路徑。")
    if not os.path.isfile(candidate):
        raise FileNotFoundError("找不到指定的備份檔案。")
    return candidate


def compute_file_sha256(raw_bytes: bytes) -> str:
    """Compute SHA-256 hex digest for an uploaded file."""
    return hashlib.sha256(raw_bytes).hexdigest()


def compute_schema_signature(headers: List[str]) -> str:
    """Canonical signature for an ordered list of column header names."""
    return json.dumps([h.strip() for h in headers], ensure_ascii=False)


def compute_row_signature(
    values: List[Any],
    key_indices: Optional[List[int]] = None,
) -> str:
    """Canonical SHA-256 signature for a data row (full row or selected key columns)."""
    selected = [values[i] for i in key_indices] if key_indices is not None else values
    normalized = ["" if v is None else str(v).strip() for v in selected]
    return hashlib.sha256(json.dumps(normalized, ensure_ascii=False).encode("utf-8")).hexdigest()


def format_row_preview(headers: List[str], row: List[Any], limit_cols: int = 4) -> str:
    """Create a concise human-readable preview string for duplicate row reporting."""
    parts: List[str] = []
    for idx in range(min(limit_cols, len(headers), len(row))):
        val = "" if row[idx] is None else str(row[idx]).strip()
        parts.append(f"{headers[idx]}={val or '—'}")
    return ", ".join(parts)


def preview_in_sheet_duplicates(
    headers: List[str],
    rows: List[List[str]],
    source_filename: str,
    sheet_name: str,
    limit: int = 30,
) -> Tuple[int, List[Dict[str, Any]]]:
    """Count exact duplicate rows inside a single parsed sheet and collect sample details."""
    seen: Set[str] = set()
    dup_count = 0
    samples: List[Dict[str, Any]] = []
    for row_num, row in enumerate(rows, start=2):
        sig = compute_row_signature(row)
        if sig in seen:
            dup_count += 1
            if len(samples) < limit:
                samples.append(
                    {
                        "source_filename": source_filename,
                        "sheet_name": sheet_name,
                        "row_number": row_num,
                        "reason": "同檔重複列",
                        "preview": format_row_preview(headers, row),
                    }
                )
        else:
            seen.add(sig)
    return dup_count, samples


def find_matching_datasets(conn: sqlite3.Connection, schema_signature: str) -> List[Dict[str, Any]]:
    """Find existing custom imported datasets matching the exact header schema signature."""
    if not schema_signature:
        return []
    rows = conn.execute(
        """
        SELECT id, display_name, db_file, row_count
        FROM imported_datasets
        WHERE schema_signature = ?
        ORDER BY id DESC
        """,
        (schema_signature,),
    ).fetchall()
    return [dict(r) for r in rows]


def find_previous_file_imports(conn: sqlite3.Connection, file_sha256: str) -> List[Dict[str, Any]]:
    """Find prior import history entries with the exact same file SHA-256."""
    if not file_sha256:
        return []
    rows = conn.execute(
        """
        SELECT id, source_filename, sheet_name, target_display_name, db_file,
               inserted_rows, skipped_duplicates, created_at
        FROM import_history
        WHERE file_sha256 = ?
        ORDER BY id DESC
        LIMIT 5
        """,
        (file_sha256,),
    ).fetchall()
    return [dict(r) for r in rows]


BUILTIN_DATE_FORMAT_IDS: Set[int] = set(range(14, 23)) | set(range(45, 48))
EXCEL_EPOCH = datetime(1899, 12, 30)


def _local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _is_date_format_code(code: str) -> bool:
    if not code:
        return False
    cleaned = re.sub(r"\[[^\]]*\]", "", code)
    cleaned = re.sub(r'"[^"]*"', "", cleaned)
    lowered = cleaned.lower()
    if any(ch in lowered for ch in ("y", "d", "h", "s")):
        return True
    if "m" in lowered and any(sep in lowered for sep in ("/", "-", ":")):
        return True
    return False


def _excel_serial_to_str(value_str: str) -> str:
    try:
        serial = float(value_str)
    except ValueError:
        return value_str
    if not math.isfinite(serial) or serial < 0 or serial > 2958465:
        return value_str
    dt = EXCEL_EPOCH + timedelta(days=serial)
    if abs(serial - round(serial)) < 1e-6:
        return dt.strftime("%Y-%m-%d")
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def _parse_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    strings: List[str] = []
    for si in root:
        if _local_name(si.tag) != "si":
            continue
        parts: List[str] = []
        for elem in si.iter():
            if _local_name(elem.tag) == "t" and elem.text is not None:
                parts.append(elem.text)
        strings.append("".join(parts))
    return strings


def _parse_date_style_indices(zf: zipfile.ZipFile) -> Set[int]:
    if "xl/styles.xml" not in zf.namelist():
        return set()
    root = ET.fromstring(zf.read("xl/styles.xml"))
    custom_date_ids: Set[int] = set()
    date_xf_indices: Set[int] = set()

    for elem in root.iter():
        if _local_name(elem.tag) == "numFmt":
            fmt_id_str = elem.attrib.get("numFmtId", "")
            fmt_code = elem.attrib.get("formatCode", "")
            try:
                fmt_id = int(fmt_id_str)
            except ValueError:
                continue
            if _is_date_format_code(fmt_code):
                custom_date_ids.add(fmt_id)

    for elem in root:
        if _local_name(elem.tag) == "cellXfs":
            xf_idx = 0
            for child in elem:
                if _local_name(child.tag) != "xf":
                    continue
                fmt_id_str = child.attrib.get("numFmtId", "")
                try:
                    fmt_id = int(fmt_id_str)
                except ValueError:
                    fmt_id = -1
                if fmt_id in BUILTIN_DATE_FORMAT_IDS or fmt_id in custom_date_ids:
                    date_xf_indices.add(xf_idx)
                xf_idx += 1
    return date_xf_indices


def _resolve_workbook_sheets(zf: zipfile.ZipFile) -> List[Tuple[str, str]]:
    names_set = set(zf.namelist())
    rel_map: Dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in names_set:
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_root:
            if _local_name(rel.tag) != "Relationship":
                continue
            rid = rel.attrib.get("Id", "")
            target = rel.attrib.get("Target", "").lstrip("/")
            if not target.startswith("xl/"):
                target = posixpath.normpath(posixpath.join("xl", target))
            rel_map[rid] = target

    sheets: List[Tuple[str, str]] = []
    if "xl/workbook.xml" in names_set:
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        for elem in wb_root.iter():
            if _local_name(elem.tag) != "sheet":
                continue
            sheet_name = elem.attrib.get("name", "").strip() or "工作表"
            rid = ""
            for attr_key, attr_val in elem.attrib.items():
                if _local_name(attr_key) == "id":
                    rid = attr_val
                    break
            target = rel_map.get(rid, "")
            if target in names_set:
                sheets.append((sheet_name, target))

    if not sheets:
        fallback = sorted(
            n for n in names_set if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        )
        for idx, target in enumerate(fallback, start=1):
            sheets.append((f"工作表{idx}", target))

    return sheets


def _parse_worksheet_rows(
    xml_bytes: bytes,
    shared_strings: List[str],
    date_xf_indices: Set[int],
) -> List[List[str]]:
    root = ET.fromstring(xml_bytes)
    parsed_rows: List[List[str]] = []

    for elem in root.iter():
        if _local_name(elem.tag) != "sheetData":
            continue
        for row_el in elem:
            if _local_name(row_el.tag) != "row":
                continue
            row_cells: Dict[int, str] = {}
            seq_idx = 0
            max_idx = -1
            for c_el in row_el:
                if _local_name(c_el.tag) != "c":
                    continue
                ref = c_el.attrib.get("r", "")
                match = CELL_REF_RE.match(ref)
                if match:
                    col_idx = _col_letters_to_index(match.group(1))
                else:
                    col_idx = seq_idx
                seq_idx = col_idx + 1

                cell_type = c_el.attrib.get("t", "")
                style_str = c_el.attrib.get("s", "")
                v_text = ""
                is_parts: List[str] = []
                for child in c_el:
                    cname = _local_name(child.tag)
                    if cname == "v" and child.text is not None:
                        v_text = child.text
                    elif cname == "is":
                        for t_el in child.iter():
                            if _local_name(t_el.tag) == "t" and t_el.text is not None:
                                is_parts.append(t_el.text)

                val = ""
                if cell_type == "s":
                    try:
                        s_idx = int(v_text)
                        val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                    except ValueError:
                        val = ""
                elif cell_type == "inlineStr":
                    val = "".join(is_parts)
                elif cell_type == "b":
                    val = "TRUE" if v_text == "1" else "FALSE"
                elif cell_type in ("str", "e"):
                    val = v_text
                else:
                    val = v_text
                    if val and style_str:
                        try:
                            if int(style_str) in date_xf_indices:
                                val = _excel_serial_to_str(val)
                        except ValueError:
                            pass

                val = val.strip()
                row_cells[col_idx] = val
                if col_idx > max_idx:
                    max_idx = col_idx

            if max_idx >= 0:
                row_list = [row_cells.get(i, "") for i in range(max_idx + 1)]
                parsed_rows.append(row_list)
            else:
                parsed_rows.append([])
        break
    return parsed_rows


def parse_xlsx(raw_bytes: bytes) -> List[Tuple[str, List[List[str]]]]:
    """Parse an .xlsx file into a list of (sheet_name, rows) tuples."""
    buf = io.BytesIO(raw_bytes)
    if not zipfile.is_zipfile(buf):
        raise ValueError("檔案不是有效的 .xlsx（Excel 活頁簿）格式。")

    try:
        with zipfile.ZipFile(buf, "r") as zf:
            total_uncompressed = sum(info.file_size for info in zf.infolist())
            if total_uncompressed > MAX_UNCOMPRESSED_BYTES:
                raise ValueError("Excel 檔案解壓縮後容量過大，請縮減檔案後再上傳。")

            shared_strings = _parse_shared_strings(zf)
            date_xf_indices = _parse_date_style_indices(zf)
            sheet_defs = _resolve_workbook_sheets(zf)
            if not sheet_defs:
                raise ValueError("在 Excel 檔案中找不到任何工作表。")

            results: List[Tuple[str, List[List[str]]]] = []
            for sheet_name, target_path in sheet_defs:
                rows = _parse_worksheet_rows(
                    zf.read(target_path),
                    shared_strings,
                    date_xf_indices,
                )
                results.append((sheet_name, rows))
            return results
    except zipfile.BadZipFile as exc:
        raise ValueError("Excel 檔案損毀或格式不正確。") from exc
    except ET.ParseError as exc:
        raise ValueError("無法解析 Excel XML 內容。") from exc


def parse_csv(raw_bytes: bytes) -> List[Tuple[str, List[List[str]]]]:
    """Parse a .csv file into a single-sheet list of (sheet_name, rows)."""
    decoded: Optional[str] = None
    for encoding in ("utf-8-sig", "cp950", "big5", "latin-1"):
        try:
            decoded = raw_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise ValueError("無法辨識 CSV 檔案編碼。")

    reader = csv.reader(io.StringIO(decoded))
    rows = [[cell.strip() for cell in row] for row in reader]
    return [("CSV資料", rows)]


def parse_upload(filename: str, raw_bytes: bytes) -> List[Tuple[str, List[List[str]]]]:
    """Dispatch uploaded .xlsx or .csv file parsing."""
    if not raw_bytes:
        raise ValueError("上傳的檔案為空。")
    if len(raw_bytes) > MAX_UPLOAD_BYTES:
        raise ValueError("檔案大小超過 10 MB 上限。")

    _, ext = os.path.splitext(filename.strip().lower())
    if ext == ".xlsx":
        return parse_xlsx(raw_bytes)
    if ext == ".csv":
        return parse_csv(raw_bytes)
    if ext == ".xls":
        raise ValueError("不支援舊版 .xls 格式，請先用 Excel 另存為 .xlsx 或 .csv 後再上傳。")
    raise ValueError("僅支援 .xlsx（Excel）或 .csv 檔案格式。")


def extract_headers_and_rows(raw_rows: List[List[str]]) -> Tuple[List[str], List[List[str]]]:
    """Extract clean header names and normalized non-empty data rows."""
    non_empty_rows = [r for r in raw_rows if any(cell.strip() != "" for cell in r)]
    if not non_empty_rows:
        return [], []

    header_raw = non_empty_rows[0]
    data_raw = non_empty_rows[1:]

    max_cols = max([len(header_raw)] + [len(r) for r in data_raw])
    last_used_col = -1
    for col_idx in range(max_cols):
        h_val = header_raw[col_idx].strip() if col_idx < len(header_raw) else ""
        has_data = any(
            col_idx < len(r) and r[col_idx].strip() != "" for r in data_raw
        )
        if h_val or has_data:
            last_used_col = col_idx

    if last_used_col < 0:
        return [], []

    col_count = last_used_col + 1
    seen_names: Dict[str, int] = {}
    headers: List[str] = []
    for idx in range(col_count):
        base = header_raw[idx].strip() if idx < len(header_raw) else ""
        if not base:
            base = f"欄位_{idx + 1}"
        count = seen_names.get(base, 0) + 1
        seen_names[base] = count
        headers.append(base if count == 1 else f"{base}_{count}")

    normalized_rows: List[List[str]] = []
    for row in data_raw:
        padded = [(row[i].strip() if i < len(row) else "") for i in range(col_count)]
        if any(cell != "" for cell in padded):
            normalized_rows.append(padded)

    return headers, normalized_rows


def _try_parse_int_value(val: str) -> Optional[int]:
    if not val or LEADING_ZERO_INT_RE.match(val):
        return None
    if INT_RE.match(val):
        try:
            return int(val)
        except ValueError:
            return None
    try:
        num = float(val)
    except ValueError:
        return None
    if not math.isfinite(num):
        return None
    if num.is_integer():
        return int(num)
    return None


def _try_parse_float_value(val: str) -> Optional[float]:
    if not val or LEADING_ZERO_INT_RE.match(val):
        return None
    try:
        num = float(val)
    except ValueError:
        return None
    if not math.isfinite(num):
        return None
    return num


def infer_column_profile(col_key: str, label: str, values: List[str]) -> Dict[str, Any]:
    """Automatically infer SQLite column type and statistical summary from cell strings."""
    non_empty = [v for v in values if v != ""]
    missing = len(values) - len(non_empty)
    unique_count = len(set(non_empty))

    sample_values: List[str] = []
    seen_samples: Set[str] = set()
    for v in non_empty:
        if v not in seen_samples:
            seen_samples.add(v)
            sample_values.append(v)
            if len(sample_values) >= 3:
                break

    sql_type = "TEXT"
    min_value: Optional[float] = None
    max_value: Optional[float] = None
    avg_value: Optional[float] = None

    if non_empty:
        parsed_ints = [_try_parse_int_value(v) for v in non_empty]
        if all(x is not None for x in parsed_ints):
            sql_type = "INTEGER"
            nums = [int(x) for x in parsed_ints if x is not None]
            min_value = min(nums)
            max_value = max(nums)
            avg_value = round(sum(nums) / len(nums), 2)
        else:
            parsed_floats = [_try_parse_float_value(v) for v in non_empty]
            if all(x is not None for x in parsed_floats):
                sql_type = "REAL"
                nums_f = [float(x) for x in parsed_floats if x is not None]
                min_value = round(min(nums_f), 4)
                max_value = round(max(nums_f), 4)
                avg_value = round(sum(nums_f) / len(nums_f), 2)

    filterable = sql_type == "TEXT" and 1 < unique_count <= 20

    return {
        "key": col_key,
        "label": label,
        "sql_type": sql_type,
        "non_empty": len(non_empty),
        "missing": missing,
        "unique_count": unique_count,
        "sample_values": sample_values,
        "min_value": min_value,
        "max_value": max_value,
        "avg_value": avg_value,
        "filterable": filterable,
    }


def detect_builtin_match(headers: List[str]) -> Optional[str]:
    """Detect whether uploaded headers match built-in products or customers tables."""
    norm = {h.strip().lower() for h in headers}
    if ({"sku", "商品編號"} & norm) and ({"name", "商品名稱"} & norm):
        return "products"
    if ({"code", "客戶編號"} & norm) and ({"name", "聯絡人", "客戶姓名"} & norm):
        return "customers"
    return None


def analyze_upload(filename: str, raw_bytes: bytes) -> Dict[str, Any]:
    """Parse and profile all non-empty sheets in an uploaded Excel or CSV file."""
    parsed_sheets = parse_upload(filename, raw_bytes)
    clean_filename = os.path.basename(filename)
    base_name = os.path.splitext(clean_filename)[0].strip() or "匯入資料"
    file_sha256 = compute_file_sha256(raw_bytes)

    analyzed_sheets: List[Dict[str, Any]] = []
    for sheet_name, raw_rows in parsed_sheets:
        headers, rows = extract_headers_and_rows(raw_rows)
        if not headers:
            continue

        columns: List[Dict[str, Any]] = []
        for idx, header_label in enumerate(headers):
            col_key = f"col_{idx + 1}"
            col_values = [row[idx] for row in rows]
            columns.append(infer_column_profile(col_key, header_label, col_values))

        preview_rows: List[Dict[str, str]] = []
        for row in rows[:8]:
            preview_rows.append({f"col_{i + 1}": row[i] for i in range(len(headers))})

        dup_count, dup_samples = preview_in_sheet_duplicates(
            headers=headers,
            rows=rows,
            source_filename=clean_filename,
            sheet_name=sheet_name,
        )

        suggested = base_name if len(parsed_sheets) == 1 else f"{base_name} - {sheet_name}"
        suggested_db_stem = sanitize_db_filename(
            base_name if len(parsed_sheets) == 1 else f"{base_name}_{sheet_name}"
        )[:-3]
        analyzed_sheets.append(
            {
                "sheet_name": sheet_name,
                "row_count": len(rows),
                "col_count": len(headers),
                "schema_signature": compute_schema_signature(headers),
                "in_file_duplicates": dup_count,
                "duplicate_samples": dup_samples,
                "columns": columns,
                "preview_rows": preview_rows,
                "matched_builtin": detect_builtin_match(headers),
                "suggested_display_name": suggested,
                "suggested_db_name": suggested_db_stem,
            }
        )

    if not analyzed_sheets:
        raise ValueError("檔案中沒有可解析的欄位與資料列。")

    return {
        "filename": clean_filename,
        "file_sha256": file_sha256,
        "sheets": analyzed_sheets,
    }


def _convert_cell(value: str, sql_type: str, col_label: str) -> Any:
    if sql_type == "INTEGER":
        if value == "":
            return None
        parsed = _try_parse_int_value(value)
        if parsed is None:
            raise ValueError(f"欄位「{col_label}」的值「{value}」無法轉換為整數 (INTEGER)。")
        return parsed
    if sql_type == "REAL":
        if value == "":
            return None
        parsed_f = _try_parse_float_value(value)
        if parsed_f is None:
            raise ValueError(f"欄位「{col_label}」的值「{value}」無法轉換為浮點數 (REAL)。")
        return parsed_f
    return value


def _map_row_dict(headers: List[str], row: List[str], alias_map: Dict[str, str]) -> Dict[str, str]:
    mapped: Dict[str, str] = {}
    for idx, header in enumerate(headers):
        norm = header.strip().lower()
        target = alias_map.get(norm)
        if target:
            mapped[target] = row[idx] if idx < len(row) else ""
    return mapped


def _record_import_history(
    conn: sqlite3.Connection,
    file_sha256: str,
    source_filename: str,
    sheet_name: str,
    target_dataset_id: Optional[int],
    target_display_name: str,
    db_file: str,
    inserted_rows: int,
    skipped_duplicates: int,
    updated_rows: int,
    raw_backup_path: str,
    db_backup_path: str,
    imported_by: str,
) -> None:
    conn.execute(
        """
        INSERT INTO import_history (
            file_sha256, source_filename, sheet_name, target_dataset_id,
            target_display_name, db_file, inserted_rows, skipped_duplicates,
            updated_rows, raw_backup_path, db_backup_path, imported_by
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            file_sha256,
            os.path.basename(source_filename),
            sheet_name,
            target_dataset_id,
            target_display_name,
            db_file,
            inserted_rows,
            skipped_duplicates,
            updated_rows,
            raw_backup_path,
            db_backup_path,
            imported_by,
        ),
    )


def _select_sheet_headers_rows(
    filename: str,
    raw_bytes: bytes,
    sheet_name: str,
) -> Tuple[str, List[str], List[List[str]]]:
    parsed_sheets = parse_upload(filename, raw_bytes)
    chosen_sheet: Optional[Tuple[str, List[List[str]]]] = None
    for s_name, s_rows in parsed_sheets:
        if not sheet_name or s_name == sheet_name:
            chosen_sheet = (s_name, s_rows)
            break
    if chosen_sheet is None:
        raise ValueError(f"找不到工作表「{sheet_name}」。")

    actual_sheet_name, raw_rows = chosen_sheet
    headers, rows = extract_headers_and_rows(raw_rows)
    if not headers:
        raise ValueError("選取的工作表沒有欄位標題。")
    if not rows:
        raise ValueError("選取的工作表沒有資料列可匯入。")
    return actual_sheet_name, headers, rows


def commit_import(
    conn: sqlite3.Connection,
    filename: str,
    raw_bytes: bytes,
    sheet_name: str,
    target_mode: str,
    display_name: str,
    column_types: Dict[str, str],
    imported_by: str,
    main_db_path: str = "",
    db_mode: str = "separate_db",
    db_name: str = "",
    ai_summary: str = "",
    column_descriptions: Optional[Dict[str, str]] = None,
    recommended_indexes: Optional[List[str]] = None,
    dedupe_mode: str = "skip",
    target_dataset_id: Optional[int] = None,
    file_sha256: str = "",
) -> Dict[str, Any]:
    """Validate and persist an analyzed sheet into SQLite with backup and deduplication."""
    clean_dedupe = (dedupe_mode or "skip").strip().lower()
    if clean_dedupe not in ("skip", "overwrite", "keep_all"):
        clean_dedupe = "skip"

    actual_sheet_name, headers, rows = _select_sheet_headers_rows(filename, raw_bytes, sheet_name)
    schema_sig = compute_schema_signature(headers)
    actual_sha256 = file_sha256 or compute_file_sha256(raw_bytes)
    clean_filename = os.path.basename(filename)
    raw_backup_path = (
        save_raw_file_backup(main_db_path, clean_filename, raw_bytes, actual_sha256)
        if main_db_path
        else ""
    )

    if target_mode == "new_table":
        clean_display = display_name.strip() or os.path.splitext(clean_filename)[0] or "匯入資料表"
        table_name = "imp_%d_%s" % (int(time.time() * 1000), secrets.token_hex(2))
        if not SAFE_TABLE_RE.match(table_name):
            raise ValueError("無法產生有效的資料表名稱。")

        desc_map = column_descriptions or {}
        columns_meta: List[Dict[str, Any]] = []
        col_defs: List[str] = ["id INTEGER PRIMARY KEY AUTOINCREMENT"]
        chosen_types: List[str] = []

        for idx, label in enumerate(headers):
            col_key = f"col_{idx + 1}"
            col_values = [r[idx] for r in rows]
            profile = infer_column_profile(col_key, label, col_values)
            req_type = str(column_types.get(col_key, profile["sql_type"])).upper()
            sql_type = req_type if req_type in ALLOWED_SQL_TYPES else profile["sql_type"]
            chosen_types.append(sql_type)

            profile["sql_type"] = sql_type
            profile["filterable"] = sql_type == "TEXT" and 1 < profile["unique_count"] <= 20
            profile["description"] = str(desc_map.get(col_key, "")).strip()
            columns_meta.append(profile)
            col_defs.append(f'"{col_key}" {sql_type}')

        seen_sigs: Set[str] = set()
        kept_rows: List[Tuple[Any, ...]] = []
        duplicates: List[Dict[str, Any]] = []
        skipped_duplicates = 0

        for row_num, row in enumerate(rows, start=2):
            sig = compute_row_signature(row)
            if clean_dedupe != "keep_all" and sig in seen_sigs:
                skipped_duplicates += 1
                if len(duplicates) < 100:
                    duplicates.append(
                        {
                            "source_filename": clean_filename,
                            "sheet_name": actual_sheet_name,
                            "row_number": row_num,
                            "reason": "同檔重複列",
                            "preview": format_row_preview(headers, row),
                        }
                    )
                continue
            seen_sigs.add(sig)
            kept_rows.append(
                tuple(
                    _convert_cell(row[idx], chosen_types[idx], headers[idx])
                    for idx in range(len(headers))
                )
            )

        valid_col_keys = {c["key"] for c in columns_meta}
        index_cols: List[str] = []
        for k in (recommended_indexes or []):
            if k in valid_col_keys and k not in index_cols:
                index_cols.append(k)
        for c in columns_meta:
            if c.get("filterable") and c["key"] not in index_cols and len(index_cols) < 3:
                index_cols.append(c["key"])

        col_list_sql = ", ".join(f'"{c["key"]}"' for c in columns_meta)
        placeholders = ", ".join("?" for _ in columns_meta)

        use_separate = (db_mode != "main_db") and bool(main_db_path)
        db_file = ""
        target_db_path = ""
        if use_separate:
            db_file = allocate_unique_db_filename(
                main_db_path,
                db_name or clean_display or filename,
            )
            target_db_path = resolve_dataset_db_path(main_db_path, db_file)

        if use_separate:
            target_conn: Optional[sqlite3.Connection] = None
            try:
                target_conn = sqlite3.connect(target_db_path)
                target_conn.execute(f'CREATE TABLE "{table_name}" ({", ".join(col_defs)})')
                for idx_col in index_cols:
                    target_conn.execute(
                        f'CREATE INDEX IF NOT EXISTS "idx_{table_name}_{idx_col}" ON "{table_name}" ("{idx_col}")'
                    )
                target_conn.executemany(
                    f'INSERT INTO "{table_name}" ({col_list_sql}) VALUES ({placeholders})',
                    kept_rows,
                )
                target_conn.commit()
            except Exception:
                if target_conn is not None:
                    target_conn.close()
                    target_conn = None
                if target_db_path and os.path.exists(target_db_path):
                    os.remove(target_db_path)
                raise
            finally:
                if target_conn is not None:
                    target_conn.close()
        else:
            conn.execute(f'CREATE TABLE "{table_name}" ({", ".join(col_defs)})')
            for idx_col in index_cols:
                conn.execute(
                    f'CREATE INDEX IF NOT EXISTS "idx_{table_name}_{idx_col}" ON "{table_name}" ("{idx_col}")'
                )
            conn.executemany(
                f'INSERT INTO "{table_name}" ({col_list_sql}) VALUES ({placeholders})',
                kept_rows,
            )

        cur = conn.execute(
            """
            INSERT INTO imported_datasets (
                table_name, display_name, source_filename, sheet_name,
                columns_json, row_count, imported_by, db_file, ai_summary, schema_signature
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                table_name,
                clean_display,
                clean_filename,
                actual_sheet_name,
                json.dumps(columns_meta, ensure_ascii=False),
                len(kept_rows),
                imported_by,
                db_file,
                (ai_summary or "").strip(),
                schema_sig,
            ),
        )
        dataset_id = cur.lastrowid
        conn.commit()

        db_backup_path = ""
        if main_db_path:
            snap_src = target_db_path if use_separate else main_db_path
            db_backup_path = backup_sqlite_db(main_db_path, snap_src, db_file or "data")

        _record_import_history(
            conn=conn,
            file_sha256=actual_sha256,
            source_filename=clean_filename,
            sheet_name=actual_sheet_name,
            target_dataset_id=dataset_id,
            target_display_name=clean_display,
            db_file=db_file,
            inserted_rows=len(kept_rows),
            skipped_duplicates=skipped_duplicates,
            updated_rows=0,
            raw_backup_path=raw_backup_path,
            db_backup_path=db_backup_path,
            imported_by=imported_by,
        )
        conn.commit()

        db_rel_path = (
            f"databases/{db_file}"
            if db_file
            else (os.path.basename(main_db_path) if main_db_path else "data.db")
        )
        return {
            "target_mode": "new_table",
            "dataset_id": dataset_id,
            "table_name": table_name,
            "db_file": db_file,
            "db_rel_path": db_rel_path,
            "display_name": clean_display,
            "row_count": len(kept_rows),
            "inserted_rows": len(kept_rows),
            "skipped_duplicates": skipped_duplicates,
            "updated_rows": 0,
            "duplicates": duplicates,
            "raw_backup_path": raw_backup_path,
            "db_backup_path": db_backup_path,
            "indexes_created": index_cols,
        }

    if target_mode == "append_custom":
        if not target_dataset_id:
            raise ValueError("請指定要追加寫入的目標資料表。")
        meta_row = conn.execute(
            """
            SELECT id, table_name, display_name, columns_json, db_file, schema_signature
            FROM imported_datasets
            WHERE id = ?
            """,
            (int(target_dataset_id),),
        ).fetchone()
        if meta_row is None:
            raise ValueError("找不到指定的既有資料表。")
        table_name = meta_row["table_name"]
        if not SAFE_TABLE_RE.match(table_name):
            raise ValueError("目標資料表名稱不合法。")

        existing_cols = json.loads(meta_row["columns_json"])
        existing_sig = meta_row["schema_signature"] or compute_schema_signature(
            [str(c.get("label", "")) for c in existing_cols]
        )
        if existing_sig != schema_sig:
            raise ValueError("上傳檔案的欄位標題與目標資料表不相符，無法追加寫入。")

        db_file = meta_row["db_file"] or ""
        target_db_path = (
            resolve_dataset_db_path(main_db_path, db_file) if main_db_path else ""
        )
        db_backup_path = (
            backup_sqlite_db(main_db_path, target_db_path, db_file or "data")
            if main_db_path and target_db_path
            else ""
        )

        col_list_sql = ", ".join(f'"{c["key"]}"' for c in existing_cols)
        placeholders = ", ".join("?" for _ in existing_cols)
        chosen_types = [str(c.get("sql_type", "TEXT")).upper() for c in existing_cols]

        use_external = bool(db_file and target_db_path)
        target_conn = sqlite3.connect(target_db_path) if use_external else conn
        try:
            existing_rows = target_conn.execute(
                f'SELECT {col_list_sql} FROM "{table_name}"'
            ).fetchall()
            existing_sigs = {compute_row_signature(list(r)) for r in existing_rows}

            batch_seen: Set[str] = set()
            to_insert: List[Tuple[Any, ...]] = []
            duplicates = []
            skipped_duplicates = 0

            for row_num, row in enumerate(rows, start=2):
                sig = compute_row_signature(row)
                if clean_dedupe != "keep_all":
                    reason = ""
                    if sig in existing_sigs:
                        reason = "資料庫已存在"
                    elif sig in batch_seen:
                        reason = "同檔重複列"
                    if reason:
                        skipped_duplicates += 1
                        if len(duplicates) < 100:
                            duplicates.append(
                                {
                                    "source_filename": clean_filename,
                                    "sheet_name": actual_sheet_name,
                                    "row_number": row_num,
                                    "reason": reason,
                                    "preview": format_row_preview(headers, row),
                                }
                            )
                        continue
                batch_seen.add(sig)
                to_insert.append(
                    tuple(
                        _convert_cell(row[idx], chosen_types[idx], headers[idx])
                        for idx in range(len(existing_cols))
                    )
                )

            if to_insert:
                target_conn.executemany(
                    f'INSERT INTO "{table_name}" ({col_list_sql}) VALUES ({placeholders})',
                    to_insert,
                )
                if use_external:
                    target_conn.commit()
            total_now = target_conn.execute(f'SELECT COUNT(*) FROM "{table_name}"').fetchone()[0]
        finally:
            if use_external:
                target_conn.close()

        conn.execute(
            """
            UPDATE imported_datasets
            SET row_count = ?, updated_at = datetime('now', 'localtime')
            WHERE id = ?
            """,
            (total_now, meta_row["id"]),
        )
        _record_import_history(
            conn=conn,
            file_sha256=actual_sha256,
            source_filename=clean_filename,
            sheet_name=actual_sheet_name,
            target_dataset_id=meta_row["id"],
            target_display_name=meta_row["display_name"],
            db_file=db_file,
            inserted_rows=len(to_insert),
            skipped_duplicates=skipped_duplicates,
            updated_rows=0,
            raw_backup_path=raw_backup_path,
            db_backup_path=db_backup_path,
            imported_by=imported_by,
        )
        conn.commit()
        db_rel_path = (
            f"databases/{db_file}"
            if db_file
            else (os.path.basename(main_db_path) if main_db_path else "data.db")
        )
        return {
            "target_mode": "append_custom",
            "dataset_id": meta_row["id"],
            "table_name": table_name,
            "db_file": db_file,
            "db_rel_path": db_rel_path,
            "display_name": meta_row["display_name"],
            "row_count": len(to_insert),
            "total_rows_after": total_now,
            "inserted_rows": len(to_insert),
            "skipped_duplicates": skipped_duplicates,
            "updated_rows": 0,
            "duplicates": duplicates,
            "raw_backup_path": raw_backup_path,
            "db_backup_path": db_backup_path,
        }

    if target_mode == "append_products":
        alias_map = {
            "sku": "sku",
            "商品編號": "sku",
            "name": "name",
            "商品名稱": "name",
            "category": "category",
            "分類": "category",
            "price": "price",
            "單價": "price",
            "stock": "stock",
            "庫存": "stock",
            "庫存數量": "stock",
            "status": "status",
            "狀態": "status",
            "description": "description",
            "商品說明": "description",
            "說明": "description",
            "updated_at": "updated_at",
            "更新時間": "updated_at",
        }
        db_backup_path = (
            backup_sqlite_db(main_db_path, main_db_path, "data")
            if main_db_path
            else ""
        )
        existing_skus = {r[0] for r in conn.execute("SELECT sku FROM products").fetchall()}
        batch_skus: Set[str] = set()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        records: List[Tuple[Any, ...]] = []
        duplicates = []
        skipped_duplicates = 0
        inserted_rows = 0
        updated_rows = 0

        for row_num, row in enumerate(rows, start=2):
            m = _map_row_dict(headers, row, alias_map)
            sku = m.get("sku", "").strip()
            name = m.get("name", "").strip()
            if not sku or not name:
                raise ValueError(f"第 {row_num} 列缺少必填欄位「商品編號 (sku)」或「商品名稱 (name)」。")

            if clean_dedupe == "skip":
                reason = ""
                if sku in existing_skus:
                    reason = f"商品編號 {sku} 資料庫已存在"
                elif sku in batch_skus:
                    reason = f"商品編號 {sku} 檔內重複"
                if reason:
                    skipped_duplicates += 1
                    if len(duplicates) < 100:
                        duplicates.append(
                            {
                                "source_filename": clean_filename,
                                "sheet_name": actual_sheet_name,
                                "row_number": row_num,
                                "reason": reason,
                                "preview": format_row_preview(headers, row),
                            }
                        )
                    continue
                inserted_rows += 1
            else:
                if sku in existing_skus or sku in batch_skus:
                    updated_rows += 1
                else:
                    inserted_rows += 1

            batch_skus.add(sku)
            price = _convert_cell(m.get("price", "0") or "0", "INTEGER", "單價")
            stock = _convert_cell(m.get("stock", "0") or "0", "INTEGER", "庫存")
            records.append(
                (
                    sku,
                    name,
                    m.get("category", "未分類") or "未分類",
                    price if price is not None else 0,
                    stock if stock is not None else 0,
                    m.get("status", "上架中") or "上架中",
                    m.get("description", ""),
                    m.get("updated_at", now_str) or now_str,
                )
            )
        if records:
            conn.executemany(
                """
                INSERT OR REPLACE INTO products (
                    sku, name, category, price, stock, status, description, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                records,
            )
        _record_import_history(
            conn=conn,
            file_sha256=actual_sha256,
            source_filename=clean_filename,
            sheet_name=actual_sheet_name,
            target_dataset_id=None,
            target_display_name="商品庫存",
            db_file="",
            inserted_rows=inserted_rows,
            skipped_duplicates=skipped_duplicates,
            updated_rows=updated_rows,
            raw_backup_path=raw_backup_path,
            db_backup_path=db_backup_path,
            imported_by=imported_by,
        )
        conn.commit()
        return {
            "target_mode": "append_products",
            "display_name": "商品庫存",
            "row_count": len(records),
            "inserted_rows": inserted_rows,
            "updated_rows": updated_rows,
            "skipped_duplicates": skipped_duplicates,
            "duplicates": duplicates,
            "raw_backup_path": raw_backup_path,
            "db_backup_path": db_backup_path,
        }

    if target_mode == "append_customers":
        alias_map = {
            "code": "code",
            "客戶編號": "code",
            "name": "name",
            "聯絡人": "name",
            "客戶姓名": "name",
            "company": "company",
            "公司名稱": "company",
            "公司": "company",
            "email": "email",
            "電子郵件": "email",
            "phone": "phone",
            "電話": "phone",
            "聯絡電話": "phone",
            "tier": "tier",
            "等級": "tier",
            "客戶等級": "tier",
            "city": "city",
            "城市": "city",
            "所在城市": "city",
            "notes": "notes",
            "備註": "notes",
            "created_at": "created_at",
            "建檔日期": "created_at",
        }
        db_backup_path = (
            backup_sqlite_db(main_db_path, main_db_path, "data")
            if main_db_path
            else ""
        )
        existing_codes = {r[0] for r in conn.execute("SELECT code FROM customers").fetchall()}
        batch_codes: Set[str] = set()
        today_str = datetime.now().strftime("%Y-%m-%d")
        records = []
        duplicates = []
        skipped_duplicates = 0
        inserted_rows = 0
        updated_rows = 0

        for row_num, row in enumerate(rows, start=2):
            m = _map_row_dict(headers, row, alias_map)
            code = m.get("code", "").strip()
            name = m.get("name", "").strip()
            if not code or not name:
                raise ValueError(f"第 {row_num} 列缺少必填欄位「客戶編號 (code)」或「聯絡人 (name)」。")

            if clean_dedupe == "skip":
                reason = ""
                if code in existing_codes:
                    reason = f"客戶編號 {code} 資料庫已存在"
                elif code in batch_codes:
                    reason = f"客戶編號 {code} 檔內重複"
                if reason:
                    skipped_duplicates += 1
                    if len(duplicates) < 100:
                        duplicates.append(
                            {
                                "source_filename": clean_filename,
                                "sheet_name": actual_sheet_name,
                                "row_number": row_num,
                                "reason": reason,
                                "preview": format_row_preview(headers, row),
                            }
                        )
                    continue
                inserted_rows += 1
            else:
                if code in existing_codes or code in batch_codes:
                    updated_rows += 1
                else:
                    inserted_rows += 1

            batch_codes.add(code)
            records.append(
                (
                    code,
                    name,
                    m.get("company", ""),
                    m.get("email", ""),
                    m.get("phone", ""),
                    m.get("tier", "一般") or "一般",
                    m.get("city", ""),
                    m.get("notes", ""),
                    m.get("created_at", today_str) or today_str,
                )
            )
        if records:
            conn.executemany(
                """
                INSERT OR REPLACE INTO customers (
                    code, name, company, email, phone, tier, city, notes, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                records,
            )
        _record_import_history(
            conn=conn,
            file_sha256=actual_sha256,
            source_filename=clean_filename,
            sheet_name=actual_sheet_name,
            target_dataset_id=None,
            target_display_name="客戶資料",
            db_file="",
            inserted_rows=inserted_rows,
            skipped_duplicates=skipped_duplicates,
            updated_rows=updated_rows,
            raw_backup_path=raw_backup_path,
            db_backup_path=db_backup_path,
            imported_by=imported_by,
        )
        conn.commit()
        return {
            "target_mode": "append_customers",
            "display_name": "客戶資料",
            "row_count": len(records),
            "inserted_rows": inserted_rows,
            "updated_rows": updated_rows,
            "skipped_duplicates": skipped_duplicates,
            "duplicates": duplicates,
            "raw_backup_path": raw_backup_path,
            "db_backup_path": db_backup_path,
        }

    raise ValueError("不支援的匯入目標模式。")


def plan_batch_import(
    conn: sqlite3.Connection,
    staged_items: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Group multiple staged Excel/CSV uploads by matching column schema and detect duplicates."""
    if not staged_items:
        raise ValueError("沒有可規劃批次匯入的檔案。")

    groups_order: List[str] = []
    groups_map: Dict[str, Dict[str, Any]] = {}

    for item in staged_items:
        upload_id = item["upload_id"]
        filename = os.path.basename(item["filename"])
        raw_bytes = item["raw_bytes"]
        req_sheet = (item.get("sheet_name") or "").strip()

        actual_sheet, headers, rows = _select_sheet_headers_rows(filename, raw_bytes, req_sheet)
        sig = compute_schema_signature(headers)
        file_sha = compute_file_sha256(raw_bytes)
        prev_imports = find_previous_file_imports(conn, file_sha)

        if sig not in groups_map:
            groups_order.append(sig)
            groups_map[sig] = {
                "schema_signature": sig,
                "headers": headers,
                "files": [],
                "rows_entries": [],
            }

        groups_map[sig]["files"].append(
            {
                "upload_id": upload_id,
                "filename": filename,
                "sheet_name": actual_sheet,
                "row_count": len(rows),
                "file_sha256": file_sha,
                "previously_imported": prev_imports,
            }
        )
        for row_num, row in enumerate(rows, start=2):
            groups_map[sig]["rows_entries"].append((filename, actual_sheet, row_num, row))

    result_groups: List[Dict[str, Any]] = []
    for idx, sig in enumerate(groups_order, start=1):
        g = groups_map[sig]
        headers = g["headers"]
        files = g["files"]
        all_entries = g["rows_entries"]

        seen_sigs: Dict[str, str] = {}
        unique_rows: List[List[str]] = []
        dup_samples: List[Dict[str, Any]] = []
        dup_count = 0

        for fname, sname, row_num, row in all_entries:
            rsig = compute_row_signature(row)
            if rsig in seen_sigs:
                dup_count += 1
                first_src = seen_sigs[rsig]
                reason = "同檔重複列" if first_src == fname else f"跨檔重複（與 {first_src} 相同）"
                if len(dup_samples) < 40:
                    dup_samples.append(
                        {
                            "source_filename": fname,
                            "sheet_name": sname,
                            "row_number": row_num,
                            "reason": reason,
                            "preview": format_row_preview(headers, row),
                        }
                    )
            else:
                seen_sigs[rsig] = fname
                unique_rows.append(row)

        all_raw_rows = [e[3] for e in all_entries]
        columns: List[Dict[str, Any]] = []
        for col_idx, header_label in enumerate(headers):
            col_key = f"col_{col_idx + 1}"
            col_values = [r[col_idx] for r in all_raw_rows]
            columns.append(infer_column_profile(col_key, header_label, col_values))

        first_stem = os.path.splitext(files[0]["filename"])[0].strip() or "batch_data"
        if len(files) == 1:
            suggested_display = (
                first_stem
                if files[0]["sheet_name"] == "CSV資料"
                else f"{first_stem} - {files[0]['sheet_name']}"
            )
            suggested_db = sanitize_db_filename(first_stem)[:-3]
        else:
            suggested_display = f"{first_stem} 等 {len(files)} 檔合併"
            suggested_db = sanitize_db_filename(f"{first_stem}_merged")[:-3]

        matching_existing = find_matching_datasets(conn, sig)
        result_groups.append(
            {
                "group_id": f"group_{idx}",
                "schema_signature": sig,
                "headers": headers,
                "files": files,
                "total_rows": len(all_entries),
                "unique_rows": len(unique_rows),
                "duplicate_rows": dup_count,
                "duplicate_samples": dup_samples,
                "columns": columns,
                "preview_rows": [
                    {f"col_{i + 1}": r[i] for i in range(len(headers))}
                    for r in all_raw_rows[:6]
                ],
                "matching_existing_datasets": matching_existing,
                "suggested_display_name": suggested_display,
                "suggested_db_name": suggested_db,
            }
        )

    return {"groups": result_groups}


def commit_batch_import(
    conn: sqlite3.Connection,
    main_db_path: str,
    staged_lookup: Dict[str, Dict[str, Any]],
    group_specs: List[Dict[str, Any]],
    imported_by: str,
) -> Dict[str, Any]:
    """Commit one or more same-schema file groups into SQLite with backups and deduplication."""
    if not group_specs:
        raise ValueError("沒有可寫入的批次群組。")

    group_results: List[Dict[str, Any]] = []
    all_duplicates: List[Dict[str, Any]] = []
    total_inserted = 0
    total_skipped = 0
    total_files = 0

    for spec in group_specs:
        items = spec.get("items") or []
        if not items:
            raise ValueError("批次群組缺少檔案清單。")

        target_mode = str(spec.get("target_mode", "new_table")).strip() or "new_table"
        if target_mode not in ("new_table", "append_custom"):
            raise ValueError("批次匯入僅支援建立新資料表或追加至同格式既有資料表。")

        dedupe_mode = str(spec.get("dedupe_mode", "skip")).strip().lower()
        if dedupe_mode not in ("skip", "keep_all"):
            dedupe_mode = "skip"

        db_mode = str(spec.get("db_mode", "separate_db")).strip() or "separate_db"
        display_name = str(spec.get("display_name", "")).strip()
        db_name = str(spec.get("db_name", "")).strip()
        ai_summary = str(spec.get("ai_summary", "")).strip()
        target_dataset_id = spec.get("target_dataset_id")
        col_types_req = spec.get("column_types") or {}
        col_desc_req = spec.get("column_descriptions") or {}
        rec_idx_req = spec.get("recommended_indexes") or []

        parsed_files: List[Dict[str, Any]] = []
        group_sig = ""
        headers: List[str] = []
        for item in items:
            uid = str(item.get("upload_id", "")).strip()
            req_sheet = str(item.get("sheet_name", "")).strip()
            staged = staged_lookup.get(uid)
            if staged is None:
                raise ValueError("部分上傳檔案暫存已過期，請重新選擇檔案上傳。")
            fname = os.path.basename(staged["filename"])
            raw_bytes = staged["raw_bytes"]
            actual_sheet, f_headers, f_rows = _select_sheet_headers_rows(fname, raw_bytes, req_sheet)
            sig = compute_schema_signature(f_headers)
            if not group_sig:
                group_sig = sig
                headers = f_headers
            elif sig != group_sig:
                raise ValueError(f"檔案「{fname}」的欄位結構與同群組其他檔案不一致，無法合併。")
            sha = compute_file_sha256(raw_bytes)
            raw_backup_path = (
                save_raw_file_backup(main_db_path, fname, raw_bytes, sha)
                if main_db_path
                else ""
            )
            parsed_files.append(
                {
                    "upload_id": uid,
                    "filename": fname,
                    "sheet_name": actual_sheet,
                    "rows": f_rows,
                    "sha256": sha,
                    "raw_backup_path": raw_backup_path,
                }
            )

        total_files += len(parsed_files)

        if target_mode == "new_table":
            clean_display = display_name or (
                os.path.splitext(parsed_files[0]["filename"])[0]
                if len(parsed_files) == 1
                else f"{os.path.splitext(parsed_files[0]['filename'])[0]} 等 {len(parsed_files)} 檔合併"
            )
            table_name = "imp_%d_%s" % (int(time.time() * 1000), secrets.token_hex(2))
            if not SAFE_TABLE_RE.match(table_name):
                raise ValueError("無法產生有效的資料表名稱。")

            all_rows_flat = [r for pf in parsed_files for r in pf["rows"]]
            columns_meta: List[Dict[str, Any]] = []
            col_defs: List[str] = ["id INTEGER PRIMARY KEY AUTOINCREMENT"]
            chosen_types: List[str] = []

            for idx, label in enumerate(headers):
                col_key = f"col_{idx + 1}"
                col_values = [r[idx] for r in all_rows_flat]
                profile = infer_column_profile(col_key, label, col_values)
                req_type = str(col_types_req.get(col_key, profile["sql_type"])).upper()
                sql_type = req_type if req_type in ALLOWED_SQL_TYPES else profile["sql_type"]
                chosen_types.append(sql_type)

                profile["sql_type"] = sql_type
                profile["filterable"] = sql_type == "TEXT" and 1 < profile["unique_count"] <= 20
                profile["description"] = str(col_desc_req.get(col_key, "")).strip()
                columns_meta.append(profile)
                col_defs.append(f'"{col_key}" {sql_type}')

            seen_sigs: Dict[str, str] = {}
            kept_rows: List[Tuple[Any, ...]] = []
            group_duplicates: List[Dict[str, Any]] = []
            file_stats: List[Dict[str, Any]] = []
            group_skipped = 0

            for pf in parsed_files:
                fname = pf["filename"]
                sname = pf["sheet_name"]
                f_inserted = 0
                f_skipped = 0
                for row_num, row in enumerate(pf["rows"], start=2):
                    rsig = compute_row_signature(row)
                    if dedupe_mode != "keep_all" and rsig in seen_sigs:
                        f_skipped += 1
                        group_skipped += 1
                        first_src = seen_sigs[rsig]
                        reason = "同檔重複列" if first_src == fname else f"跨檔重複（與 {first_src} 相同）"
                        dup_entry = {
                            "source_filename": fname,
                            "sheet_name": sname,
                            "row_number": row_num,
                            "reason": reason,
                            "preview": format_row_preview(headers, row),
                        }
                        if len(group_duplicates) < 100:
                            group_duplicates.append(dup_entry)
                        if len(all_duplicates) < 100:
                            all_duplicates.append(dup_entry)
                        continue
                    seen_sigs[rsig] = fname
                    f_inserted += 1
                    kept_rows.append(
                        tuple(
                            _convert_cell(row[idx], chosen_types[idx], headers[idx])
                            for idx in range(len(headers))
                        )
                    )
                file_stats.append(
                    {
                        "pf": pf,
                        "inserted": f_inserted,
                        "skipped": f_skipped,
                    }
                )

            valid_col_keys = {c["key"] for c in columns_meta}
            index_cols: List[str] = []
            for k in rec_idx_req:
                if str(k) in valid_col_keys and str(k) not in index_cols:
                    index_cols.append(str(k))
            for c in columns_meta:
                if c.get("filterable") and c["key"] not in index_cols and len(index_cols) < 3:
                    index_cols.append(c["key"])

            col_list_sql = ", ".join(f'"{c["key"]}"' for c in columns_meta)
            placeholders = ", ".join("?" for _ in columns_meta)

            use_separate = (db_mode != "main_db") and bool(main_db_path)
            db_file = ""
            target_db_path = ""
            if use_separate:
                db_file = allocate_unique_db_filename(
                    main_db_path,
                    db_name or clean_display or parsed_files[0]["filename"],
                )
                target_db_path = resolve_dataset_db_path(main_db_path, db_file)

            if use_separate:
                target_conn: Optional[sqlite3.Connection] = None
                try:
                    target_conn = sqlite3.connect(target_db_path)
                    target_conn.execute(f'CREATE TABLE "{table_name}" ({", ".join(col_defs)})')
                    for idx_col in index_cols:
                        target_conn.execute(
                            f'CREATE INDEX IF NOT EXISTS "idx_{table_name}_{idx_col}" ON "{table_name}" ("{idx_col}")'
                        )
                    target_conn.executemany(
                        f'INSERT INTO "{table_name}" ({col_list_sql}) VALUES ({placeholders})',
                        kept_rows,
                    )
                    target_conn.commit()
                except Exception:
                    if target_conn is not None:
                        target_conn.close()
                        target_conn = None
                    if target_db_path and os.path.exists(target_db_path):
                        os.remove(target_db_path)
                    raise
                finally:
                    if target_conn is not None:
                        target_conn.close()
            else:
                conn.execute(f'CREATE TABLE "{table_name}" ({", ".join(col_defs)})')
                for idx_col in index_cols:
                    conn.execute(
                        f'CREATE INDEX IF NOT EXISTS "idx_{table_name}_{idx_col}" ON "{table_name}" ("{idx_col}")'
                    )
                conn.executemany(
                    f'INSERT INTO "{table_name}" ({col_list_sql}) VALUES ({placeholders})',
                    kept_rows,
                )

            source_label = (
                parsed_files[0]["filename"]
                if len(parsed_files) == 1
                else f"{parsed_files[0]['filename']} 等 {len(parsed_files)} 檔"
            )
            cur = conn.execute(
                """
                INSERT INTO imported_datasets (
                    table_name, display_name, source_filename, sheet_name,
                    columns_json, row_count, imported_by, db_file, ai_summary, schema_signature
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    table_name,
                    clean_display,
                    source_label,
                    parsed_files[0]["sheet_name"],
                    json.dumps(columns_meta, ensure_ascii=False),
                    len(kept_rows),
                    imported_by,
                    db_file,
                    ai_summary,
                    group_sig,
                ),
            )
            dataset_id = cur.lastrowid
            conn.commit()

            db_backup_path = ""
            if main_db_path:
                snap_src = target_db_path if use_separate else main_db_path
                db_backup_path = backup_sqlite_db(main_db_path, snap_src, db_file or "data")

            for fs in file_stats:
                pf = fs["pf"]
                _record_import_history(
                    conn=conn,
                    file_sha256=pf["sha256"],
                    source_filename=pf["filename"],
                    sheet_name=pf["sheet_name"],
                    target_dataset_id=dataset_id,
                    target_display_name=clean_display,
                    db_file=db_file,
                    inserted_rows=fs["inserted"],
                    skipped_duplicates=fs["skipped"],
                    updated_rows=0,
                    raw_backup_path=pf["raw_backup_path"],
                    db_backup_path=db_backup_path,
                    imported_by=imported_by,
                )
            conn.commit()

            db_rel_path = (
                f"databases/{db_file}"
                if db_file
                else (os.path.basename(main_db_path) if main_db_path else "data.db")
            )
            total_inserted += len(kept_rows)
            total_skipped += group_skipped
            group_results.append(
                {
                    "target_mode": "new_table",
                    "dataset_id": dataset_id,
                    "display_name": clean_display,
                    "db_file": db_file,
                    "db_rel_path": db_rel_path,
                    "file_count": len(parsed_files),
                    "inserted_rows": len(kept_rows),
                    "skipped_duplicates": group_skipped,
                    "raw_backups": [pf["raw_backup_path"] for pf in parsed_files],
                    "db_backup_path": db_backup_path,
                    "duplicates": group_duplicates,
                }
            )
        else:
            if not target_dataset_id:
                raise ValueError("請指定要追加寫入的既有資料表。")
            meta_row = conn.execute(
                """
                SELECT id, table_name, display_name, columns_json, db_file, schema_signature
                FROM imported_datasets
                WHERE id = ?
                """,
                (int(target_dataset_id),),
            ).fetchone()
            if meta_row is None:
                raise ValueError("找不到指定的既有資料表。")
            table_name = meta_row["table_name"]
            if not SAFE_TABLE_RE.match(table_name):
                raise ValueError("目標資料表名稱不合法。")

            existing_cols = json.loads(meta_row["columns_json"])
            existing_sig = meta_row["schema_signature"] or compute_schema_signature(
                [str(c.get("label", "")) for c in existing_cols]
            )
            if existing_sig != group_sig:
                raise ValueError("群組檔案的欄位結構與目標資料表不相符，無法追加寫入。")

            db_file = meta_row["db_file"] or ""
            target_db_path = resolve_dataset_db_path(main_db_path, db_file) if main_db_path else ""
            db_backup_path = (
                backup_sqlite_db(main_db_path, target_db_path, db_file or "data")
                if main_db_path and target_db_path
                else ""
            )

            col_list_sql = ", ".join(f'"{c["key"]}"' for c in existing_cols)
            placeholders = ", ".join("?" for _ in existing_cols)
            chosen_types = [str(c.get("sql_type", "TEXT")).upper() for c in existing_cols]

            use_external = bool(db_file and target_db_path)
            target_conn = sqlite3.connect(target_db_path) if use_external else conn
            try:
                existing_rows = target_conn.execute(
                    f'SELECT {col_list_sql} FROM "{table_name}"'
                ).fetchall()
                existing_sigs = {compute_row_signature(list(r)) for r in existing_rows}

                batch_seen: Dict[str, str] = {}
                to_insert: List[Tuple[Any, ...]] = []
                group_duplicates = []
                file_stats = []
                group_skipped = 0

                for pf in parsed_files:
                    fname = pf["filename"]
                    sname = pf["sheet_name"]
                    f_inserted = 0
                    f_skipped = 0
                    for row_num, row in enumerate(pf["rows"], start=2):
                        rsig = compute_row_signature(row)
                        if dedupe_mode != "keep_all":
                            reason = ""
                            if rsig in existing_sigs:
                                reason = "資料庫已存在"
                            elif rsig in batch_seen:
                                first_src = batch_seen[rsig]
                                reason = "同檔重複列" if first_src == fname else f"跨檔重複（與 {first_src} 相同）"
                            if reason:
                                f_skipped += 1
                                group_skipped += 1
                                dup_entry = {
                                    "source_filename": fname,
                                    "sheet_name": sname,
                                    "row_number": row_num,
                                    "reason": reason,
                                    "preview": format_row_preview(headers, row),
                                }
                                if len(group_duplicates) < 100:
                                    group_duplicates.append(dup_entry)
                                if len(all_duplicates) < 100:
                                    all_duplicates.append(dup_entry)
                                continue
                        batch_seen[rsig] = fname
                        f_inserted += 1
                        to_insert.append(
                            tuple(
                                _convert_cell(row[idx], chosen_types[idx], headers[idx])
                                for idx in range(len(existing_cols))
                            )
                        )
                    file_stats.append({"pf": pf, "inserted": f_inserted, "skipped": f_skipped})

                if to_insert:
                    target_conn.executemany(
                        f'INSERT INTO "{table_name}" ({col_list_sql}) VALUES ({placeholders})',
                        to_insert,
                    )
                    if use_external:
                        target_conn.commit()
                total_now = target_conn.execute(f'SELECT COUNT(*) FROM "{table_name}"').fetchone()[0]
            finally:
                if use_external:
                    target_conn.close()

            conn.execute(
                """
                UPDATE imported_datasets
                SET row_count = ?, updated_at = datetime('now', 'localtime')
                WHERE id = ?
                """,
                (total_now, meta_row["id"]),
            )
            for fs in file_stats:
                pf = fs["pf"]
                _record_import_history(
                    conn=conn,
                    file_sha256=pf["sha256"],
                    source_filename=pf["filename"],
                    sheet_name=pf["sheet_name"],
                    target_dataset_id=meta_row["id"],
                    target_display_name=meta_row["display_name"],
                    db_file=db_file,
                    inserted_rows=fs["inserted"],
                    skipped_duplicates=fs["skipped"],
                    updated_rows=0,
                    raw_backup_path=pf["raw_backup_path"],
                    db_backup_path=db_backup_path,
                    imported_by=imported_by,
                )
            conn.commit()

            db_rel_path = (
                f"databases/{db_file}"
                if db_file
                else (os.path.basename(main_db_path) if main_db_path else "data.db")
            )
            total_inserted += len(to_insert)
            total_skipped += group_skipped
            group_results.append(
                {
                    "target_mode": "append_custom",
                    "dataset_id": meta_row["id"],
                    "display_name": meta_row["display_name"],
                    "db_file": db_file,
                    "db_rel_path": db_rel_path,
                    "file_count": len(parsed_files),
                    "inserted_rows": len(to_insert),
                    "skipped_duplicates": group_skipped,
                    "total_rows_after": total_now,
                    "raw_backups": [pf["raw_backup_path"] for pf in parsed_files],
                    "db_backup_path": db_backup_path,
                    "duplicates": group_duplicates,
                }
            )

    return {
        "groups": group_results,
        "total_inserted": total_inserted,
        "total_skipped_duplicates": total_skipped,
        "total_files": total_files,
        "duplicates": all_duplicates[:100],
    }
