import argparse
import json
import os
import sqlite3
from typing import List, Tuple

from auth import hash_password

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DB_PATH = os.environ.get("DB_PATH", os.path.join(BASE_DIR, "data.db"))
SCHEMA_PATH = os.path.join(BASE_DIR, "schema.sql")

SEED_USERS: List[Tuple[str, str, str, str]] = [
    ("admin", "系統管理員", "admin123", "admin"),
    ("importer", "資料匯入員", "import123", "importer"),
    ("viewer", "一般查詢員", "viewer123", "viewer"),
]

SEED_PRODUCTS: List[Tuple[str, str, str, int, int, str, str, str]] = [
    ("NB-1001", "AeroBook Pro 14 商務筆電", "筆記型電腦", 42900, 18, "上架中", "14 吋 2.8K OLED、16GB RAM、512GB SSD，適合行動辦公與開發工作。", "2026-11-20 10:15:00"),
    ("NB-1002", "AeroBook Air 13 輕薄筆電", "筆記型電腦", 32900, 24, "上架中", "重量僅 1.05 kg，全天候續航力，支援 USB-C PD 快充。", "2026-11-19 16:40:00"),
    ("NB-1003", "WorkStation X16 行動工作站", "筆記型電腦", 68500, 4, "低庫存", "搭載高效能多核心處理器與 32GB ECC 記憶體，專為 3D 建模設計。", "2026-11-22 09:05:00"),
    ("NB-1004", "EduBook 15 入門文書筆電", "筆記型電腦", 19800, 0, "已停售", "經典 15.6 吋霧面防眩光螢幕版本，已由新一代機型取代。", "2026-10-12 14:20:00"),
    ("NB-1005", "FlexPad 14 翻轉觸控筆電", "筆記型電腦", 38500, 11, "上架中", "360 度翻轉軸承設計，隨附 4096 階感壓觸控筆。", "2026-11-21 11:30:00"),
    ("AC-2001", "KeyCraft K87 機械式無線鍵盤", "周邊配件", 3490, 42, "上架中", "熱插拔靜音紅軸，支援藍牙 5.3 與 2.4GHz 雙模連線。", "2026-11-23 13:10:00"),
    ("AC-2002", "ErgoGlide 垂直人體工學滑鼠", "周邊配件", 1890, 5, "低庫存", "57 度自然握姿減輕手腕壓力，6 段 DPI 可調。", "2026-11-24 08:45:00"),
    ("AC-2003", "ThunderDock 11合1 擴充底座", "周邊配件", 4290, 29, "上架中", "支援雙 4K 螢幕輸出、RJ45 Gigabit 網路與 100W 供電。", "2026-11-18 17:00:00"),
    ("AC-2004", "ClearSound ANC 降噪耳麥", "周邊配件", 5200, 15, "上架中", "混合式主動降噪與指向性通話麥克風，適合遠距會議。", "2026-11-17 15:25:00"),
    ("AC-2005", "MagStand 鋁合金筆電立架", "周邊配件", 1290, 3, "低庫存", "六段高度調整，CNC 一體成型陽極氧化鋁合金材質。", "2026-11-25 10:00:00"),
    ("MN-3001", "UltraView 27 4K IPS 專業螢幕", "螢幕顯示器", 15900, 12, "上架中", "99% DCI-P3 色域覆蓋，出廠校色 Delta E < 2，內建 90W Type-C。", "2026-11-22 14:15:00"),
    ("MN-3002", "WideCurve 34 曲面超寬螢幕", "螢幕顯示器", 21900, 6, "上架中", "21:9 UWQHD 解析度與 144Hz 更新率，多視窗對照效率翻倍。", "2026-11-20 18:30:00"),
    ("MN-3003", "FieldMonitor 15 攜帶式觸控螢幕", "螢幕顯示器", 7900, 2, "低庫存", "僅 680 克，單條 USB-C 即可供電與傳輸影像，附磁吸保護套。", "2026-11-26 09:50:00"),
    ("MN-3004", "OfficeView 24 FHD 護眼螢幕", "螢幕顯示器", 4990, 0, "已停售", "基本款 Full HD 低藍光螢幕，庫存已全數出清。", "2026-09-30 12:00:00"),
    ("NW-4001", "MeshLink Wi-Fi 7 三頻路由器", "網路設備", 8900, 19, "上架中", "支援 MLO 多重連接模式與雙 2.5G 網路埠，適用大型辦公空間。", "2026-11-23 11:20:00"),
    ("NW-4002", "CoreSwitch 16埠 PoE+ 交換器", "網路設備", 6400, 8, "上架中", "無風扇靜音設計，總供電預算 180W，支援 VLAN 與 QoS 管理。", "2026-11-21 16:05:00"),
    ("NW-4003", "SafeGate VPN 企業防火牆閘道", "網路設備", 12800, 4, "低庫存", "雙 WAN 負載平衡與 WireGuard VPN 硬體加速。", "2026-11-24 14:40:00"),
    ("NW-4004", "PocketRouter 4G LTE 行動分享器", "網路設備", 2990, 0, "已停售", "舊款 4G 行動熱點設備，目前僅保留售後查詢。", "2026-10-05 09:10:00"),
]

SEED_CUSTOMERS: List[Tuple[str, str, str, str, str, str, str, str, str]] = [
    ("C-001", "陳志明", "鴻海雲端科技股份有限公司", "zm.chen@honcloud.example.tw", "02-2712-8801", "VIP", "台北市", "年度採購合約客戶，固定於每季初評估筆記型電腦汰換需求。", "2026-01-15"),
    ("C-002", "林怡君", "晨曦數位設計工作室", "yijun@sunrise-design.example.tw", "02-8951-3340", "企業", "新北市", "重視 4K 螢幕色彩準確度，主要聯絡窗口為設計總監。", "2026-02-08"),
    ("C-003", "張家豪", "矽谷半導體系統整合", "jh.chang@silicon-sys.example.tw", "03-578-9021", "VIP", "新竹市", "竹科園區總部，偏好行動工作站與 PoE 網路交換器。", "2026-03-11"),
    ("C-004", "黃雅婷", "中台灣智慧製造有限公司", "yt.huang@smartmfg.example.tw", "04-2359-7712", "企業", "台中市", "廠區擴建中，對 Wi-Fi 7 路由器與防火牆設備有長期需求。", "2026-03-27"),
    ("C-005", "王建宏", "港都物流資訊部", "jh.wang@harborlog.example.tw", "07-331-6420", "一般", "高雄市", "首次合作客戶，已完成基礎周邊配件詢價。", "2026-04-09"),
    ("C-006", "李佩珊", "藍海金融科技顧問", "ps.lee@bluefin.example.tw", "02-2345-9180", "VIP", "台北市", "高資安要求單位，採購需檢附原廠保固與型號規格書。", "2026-05-14"),
    ("C-007", "吳宗憲", "新北文創園區營運中心", "zx.wu@ntpc-creative.example.tw", "02-2960-4522", "一般", "新北市", "活動展演用攜帶式螢幕與無線簡報配件主要採購單位。", "2026-06-02"),
    ("C-008", "蔡依琳", "新竹生醫研發中心", "yl.tsai@hsinchubio.example.tw", "03-668-1190", "企業", "新竹市", "實驗室工作站與抗噪耳麥採購窗口，每週二、四方便電話聯繫。", "2026-06-19"),
    ("C-009", "鄭博文", "大肚山軟體園區協會", "bw.cheng@dadusoft.example.tw", "04-2462-8833", "一般", "台中市", "協助園區新創團隊團購輕薄文書筆電與擴充底座。", "2026-07-04"),
    ("C-010", "許淑芬", "南台灣綠能科技", "sf.hsu@southgreen.example.tw", "07-558-2091", "企業", "高雄市", "太陽能監控站網路設備維運夥伴，重視低庫存預警通知。", "2026-07-23"),
    ("C-011", "郭俊傑", "台北智慧教育基金會", "jj.kuo@tpeedu.example.tw", "02-2391-5504", "企業", "台北市", "採購教學用翻轉觸控筆電，享有教育專案報價紀錄。", "2026-08-12"),
    ("C-012", "楊佳穎", "板橋影像製作有限公司", "jy.yang@bqmedia.example.tw", "02-2258-7741", "VIP", "新北市", "後期剪輯室指定使用 34 吋超寬曲面螢幕與高速擴充座。", "2026-09-01"),
    ("C-013", "劉冠宇", "清交新創加速器", "ky.liu@ncth-accel.example.tw", "03-513-8402", "一般", "新竹市", "不定期轉介進駐團隊採購基礎辦公設備。", "2026-09-18"),
    ("C-014", "謝欣樺", "逢甲商業數據顧問", "xh.hsieh@fcdata.example.tw", "04-2701-6690", "企業", "台中市", "分析師團隊配置雙螢幕與人體工學鍵鼠組合。", "2026-10-03"),
    ("C-015", "周明哲", "亞灣海洋工程資訊", "mz.chou@asiabay.example.tw", "07-269-4108", "VIP", "高雄市", "高雄軟體園區重點客戶，已簽署三年設備查詢與保固支援協議。", "2026-10-28"),
]


def _connect(db_path: str) -> sqlite3.Connection:
    parent = os.path.dirname(os.path.abspath(db_path))
    if parent and not os.path.exists(parent):
        os.makedirs(parent, exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db(db_path: str = DEFAULT_DB_PATH, reset: bool = False) -> None:
    """Create SQLite tables, ensure seed users exist, and populate sample data if empty."""
    if reset and os.path.exists(db_path):
        os.remove(db_path)

    with open(SCHEMA_PATH, "r", encoding="utf-8") as f:
        schema_sql = f.read()

    with _connect(db_path) as conn:
        conn.executescript(schema_sql)

        user_cols = {
            row["name"] for row in conn.execute("PRAGMA table_info(users)").fetchall()
        }
        if "ai_model" not in user_cols:
            conn.execute(
                "ALTER TABLE users ADD COLUMN ai_model TEXT NOT NULL DEFAULT 'gemini-4-hydrogen-medium'"
            )
        if "account_status" not in user_cols:
            conn.execute(
                "ALTER TABLE users ADD COLUMN account_status TEXT NOT NULL DEFAULT 'active'"
            )

        existing_cols = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(imported_datasets)").fetchall()
        }
        if "db_file" not in existing_cols:
            conn.execute(
                "ALTER TABLE imported_datasets ADD COLUMN db_file TEXT NOT NULL DEFAULT ''"
            )
        if "ai_summary" not in existing_cols:
            conn.execute(
                "ALTER TABLE imported_datasets ADD COLUMN ai_summary TEXT NOT NULL DEFAULT ''"
            )
        if "schema_signature" not in existing_cols:
            conn.execute(
                "ALTER TABLE imported_datasets ADD COLUMN schema_signature TEXT NOT NULL DEFAULT ''"
            )

        missing_sig_rows = conn.execute(
            "SELECT id, columns_json FROM imported_datasets WHERE schema_signature = ''"
        ).fetchall()
        for row in missing_sig_rows:
            try:
                cols = json.loads(row["columns_json"])
                sig = json.dumps([str(c.get("label", "")).strip() for c in cols], ensure_ascii=False)
                conn.execute(
                    "UPDATE imported_datasets SET schema_signature = ? WHERE id = ?",
                    (sig, row["id"]),
                )
            except (TypeError, ValueError):
                pass

        for username, display_name, password, role in SEED_USERS:
            exists = conn.execute(
                "SELECT 1 FROM users WHERE username = ?",
                (username,),
            ).fetchone()
            if exists is None:
                conn.execute(
                    "INSERT INTO users (username, display_name, password_hash, role) VALUES (?, ?, ?, ?)",
                    (username, display_name, hash_password(password), role),
                )

        product_count = conn.execute("SELECT COUNT(*) FROM products").fetchone()[0]
        if product_count == 0:
            conn.executemany(
                """
                INSERT INTO products (sku, name, category, price, stock, status, description, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                SEED_PRODUCTS,
            )

        customer_count = conn.execute("SELECT COUNT(*) FROM customers").fetchone()[0]
        if customer_count == 0:
            conn.executemany(
                """
                INSERT INTO customers (code, name, company, email, phone, tier, city, notes, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                SEED_CUSTOMERS,
            )

        conn.commit()


def upsert_user(
    db_path: str,
    username: str,
    password: str,
    display_name: str,
    role: str = "viewer",
) -> None:
    """Insert a new user or update password/display_name/role for an existing username."""
    clean_username = username.strip()
    if not clean_username:
        raise ValueError("Username must not be empty.")
    if role not in ("viewer", "importer", "admin"):
        raise ValueError("Role must be 'viewer', 'importer', or 'admin'.")

    init_db(db_path, reset=False)
    pw_hash = hash_password(password)
    with _connect(db_path) as conn:
        existing = conn.execute(
            "SELECT id FROM users WHERE username = ?",
            (clean_username,),
        ).fetchone()
        if existing is None:
            conn.execute(
                "INSERT INTO users (username, display_name, password_hash, role) VALUES (?, ?, ?, ?)",
                (clean_username, display_name.strip() or clean_username, pw_hash, role),
            )
        else:
            conn.execute(
                "UPDATE users SET display_name = ?, password_hash = ?, role = ? WHERE id = ?",
                (display_name.strip() or clean_username, pw_hash, role, existing["id"]),
            )
        conn.commit()


def main() -> None:
    parser = argparse.ArgumentParser(description="Initialize SQLite database and manage portal users.")
    parser.add_argument("--db", default=DEFAULT_DB_PATH, help="Path to SQLite database file.")
    parser.add_argument("--reset", action="store_true", help="Delete existing database and re-seed sample data.")
    parser.add_argument(
        "--add-user",
        nargs=2,
        metavar=("USERNAME", "PASSWORD"),
        help="Create or update a login account.",
    )
    parser.add_argument("--name", default="", help="Display name for --add-user.")
    parser.add_argument(
        "--role",
        default="viewer",
        choices=["viewer", "importer", "admin"],
        help="Role for --add-user.",
    )
    args = parser.parse_args()

    init_db(db_path=args.db, reset=args.reset)
    if args.add_user:
        username, password = args.add_user
        upsert_user(
            db_path=args.db,
            username=username,
            password=password,
            display_name=args.name or username,
            role=args.role,
        )
        print("User saved: %s (role=%s) in %s" % (username, args.role, args.db))
    else:
        print("Database initialized at %s" % args.db)


if __name__ == "__main__":
    main()
