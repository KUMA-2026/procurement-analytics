# -*- coding: utf-8 -*-
"""
采购数据分析平台 - 单文件版
运行：streamlit run app.py
依赖：streamlit pandas numpy plotly openpyxl
"""

import sqlite3
from contextlib import contextmanager
from pathlib import Path
from datetime import datetime, timedelta
import random
import io

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st

# ============================================================
# 1. 全局配置
# ============================================================
BASE_DIR = Path(__file__).resolve().parent
DB_DIR = BASE_DIR / "db"
DATA_DIR = BASE_DIR / "data"
EXPORT_DIR = BASE_DIR / "exports"
for _d in (DB_DIR, DATA_DIR, EXPORT_DIR):
    _d.mkdir(parents=True, exist_ok=True)

DB_FILE = DB_DIR / "procurement.db"

MAX_UPLOAD_MB = 50
ALLOWED_EXT = {".xlsx", ".csv"}
PREVIEW_ROWS = 10
CONTRACT_ALERT_DAYS = 60
TOP_N_SUPPLIER = 5
COST_OF_CAPITAL = 0.06
KPI_CACHE_TTL = 900

PO_STATUS = {0: "草稿", 1: "已提交", 2: "已审批", 3: "已到货", 4: "已关闭", 9: "已取消"}
CONTRACT_STATUS = {0: "草稿", 1: "生效", 2: "到期", 3: "终止"}
SUPPLIER_STATUS = {0: "停用", 1: "活跃", 2: "黑名单"}

PALETTE = ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728",
           "#9467bd", "#8c564b", "#e377c2", "#7f7f7f"]

st.set_page_config(page_title="采购数据分析平台", page_icon="📊", layout="wide")


# ============================================================
# 2. 数据库层（原生 sqlite3）
# ============================================================
@contextmanager
def get_conn():
    conn = sqlite3.connect(DB_FILE, check_same_thread=False, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def query_df(sql, params=()):
    with get_conn() as conn:
        return pd.read_sql_query(sql, conn, params=params)


def query_one(sql, params=()):
    with get_conn() as conn:
        row = conn.execute(sql, params).fetchone()
        return dict(row) if row else None


def query_scalar(sql, params=()):
    with get_conn() as conn:
        row = conn.execute(sql, params).fetchone()
        return row[0] if row else None


def execute_sql(sql, params=()):
    with get_conn() as conn:
        conn.execute(sql, params)


def execute_many(sql, rows):
    with get_conn() as conn:
        conn.executemany(sql, rows)


def table_exists(name):
    return query_scalar(
        "SELECT name FROM sqlite_master WHERE type='table' AND name=?", (name,)
    ) is not None


def table_count(name):
    if not table_exists(name):
        return 0
    return query_scalar(f"SELECT COUNT(*) FROM {name}") or 0


DDL = [
    """CREATE TABLE IF NOT EXISTS category (
        category_id INTEGER PRIMARY KEY AUTOINCREMENT,
        parent_id INTEGER, category_name TEXT NOT NULL, kraljic_quadrant TEXT)""",

    """CREATE TABLE IF NOT EXISTS supplier_master (
        supplier_id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_code TEXT NOT NULL UNIQUE, legal_name TEXT NOT NULL,
        tax_id TEXT, bank_account TEXT, category_id INTEGER,
        country_code TEXT DEFAULT 'CN', status INTEGER DEFAULT 1,
        financial_score REAL, esg_status INTEGER,
        created_at TEXT DEFAULT (datetime('now','localtime')))""",

    """CREATE TABLE IF NOT EXISTS material_master (
        material_id INTEGER PRIMARY KEY AUTOINCREMENT,
        material_code TEXT NOT NULL UNIQUE, material_name TEXT NOT NULL,
        category_id INTEGER, uom TEXT DEFAULT 'PCS',
        std_price REAL, is_active INTEGER DEFAULT 1)""",

    """CREATE TABLE IF NOT EXISTS purchase_contract (
        contract_id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_no TEXT NOT NULL UNIQUE, contract_name TEXT,
        supplier_id INTEGER NOT NULL, start_date TEXT NOT NULL,
        end_date TEXT NOT NULL, payment_days INTEGER DEFAULT 30,
        total_value REAL DEFAULT 0, currency TEXT DEFAULT 'CNY',
        status INTEGER DEFAULT 0,
        created_at TEXT DEFAULT (datetime('now','localtime')))""",

    """CREATE TABLE IF NOT EXISTS contract_price_list (
        price_list_id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_id INTEGER NOT NULL, material_id INTEGER NOT NULL,
        unit_price REAL NOT NULL, currency TEXT DEFAULT 'CNY',
        tier_from REAL DEFAULT 0, tier_to REAL,
        valid_from TEXT, valid_to TEXT)""",

    """CREATE TABLE IF NOT EXISTS purchase_order (
        po_id INTEGER PRIMARY KEY AUTOINCREMENT,
        po_no TEXT NOT NULL UNIQUE, supplier_id INTEGER NOT NULL,
        contract_id INTEGER, order_date TEXT NOT NULL,
        total_amount REAL DEFAULT 0, currency TEXT DEFAULT 'CNY',
        status INTEGER DEFAULT 0, is_electronic INTEGER DEFAULT 0,
        requester_dept TEXT, created_by TEXT,
        created_at TEXT DEFAULT (datetime('now','localtime')))""",

    """CREATE TABLE IF NOT EXISTS po_line_item (
        po_line_id INTEGER PRIMARY KEY AUTOINCREMENT,
        po_id INTEGER NOT NULL, line_no INTEGER DEFAULT 1,
        material_id INTEGER NOT NULL, quantity REAL NOT NULL,
        unit_price REAL NOT NULL, baseline_price REAL, market_price REAL,
        tax_rate REAL DEFAULT 0.13, promised_date TEXT, line_amount REAL)""",

    """CREATE TABLE IF NOT EXISTS goods_receipt (
        gr_id INTEGER PRIMARY KEY AUTOINCREMENT, gr_no TEXT UNIQUE,
        po_id INTEGER NOT NULL, po_line_id INTEGER NOT NULL,
        received_qty REAL NOT NULL, receipt_date TEXT NOT NULL,
        warehouse TEXT, diff_flag TEXT)""",

    """CREATE TABLE IF NOT EXISTS quality_inspection (
        inspection_id INTEGER PRIMARY KEY AUTOINCREMENT,
        gr_id INTEGER NOT NULL, sample_qty REAL, rejected_qty REAL DEFAULT 0,
        result INTEGER, defect_type TEXT,
        inspection_date TEXT DEFAULT (datetime('now','localtime')))""",

    """CREATE TABLE IF NOT EXISTS invoice (
        invoice_id INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_no TEXT NOT NULL UNIQUE, po_id INTEGER NOT NULL,
        supplier_id INTEGER NOT NULL, invoice_amount REAL NOT NULL,
        tax_amount REAL DEFAULT 0, invoice_date TEXT,
        payment_due_date TEXT, match_status TEXT,
        touchless_flag INTEGER DEFAULT 0, exception_reason TEXT,
        created_at TEXT DEFAULT (datetime('now','localtime')))""",

    """CREATE TABLE IF NOT EXISTS payment (
        payment_id INTEGER PRIMARY KEY AUTOINCREMENT,
        payment_no TEXT UNIQUE, invoice_id INTEGER NOT NULL,
        payment_date TEXT, paid_amount REAL, discount_taken REAL DEFAULT 0,
        discount_available REAL DEFAULT 0, payment_method TEXT)""",

    """CREATE TABLE IF NOT EXISTS sourcing_event (
        event_id INTEGER PRIMARY KEY AUTOINCREMENT,
        event_no TEXT NOT NULL UNIQUE, event_name TEXT, category_id INTEGER,
        start_date TEXT, award_date TEXT, target_saving REAL DEFAULT 0,
        realized_saving REAL DEFAULT 0, identified_saving REAL DEFAULT 0,
        status INTEGER DEFAULT 0, sourcing_type TEXT)""",

    """CREATE TABLE IF NOT EXISTS supplier_scorecard (
        scorecard_id INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_id INTEGER NOT NULL, period TEXT NOT NULL,
        otd_score REAL, quality_score REAL, cost_score REAL,
        service_score REAL, esg_score REAL, total_score REAL, grade TEXT,
        UNIQUE(supplier_id, period))""",
]

INDEXES = [
    "CREATE INDEX IF NOT EXISTS idx_po_supplier ON purchase_order(supplier_id)",
    "CREATE INDEX IF NOT EXISTS idx_po_date ON purchase_order(order_date)",
    "CREATE INDEX IF NOT EXISTS idx_po_status ON purchase_order(status)",
    "CREATE INDEX IF NOT EXISTS idx_po_dept ON purchase_order(requester_dept)",
    "CREATE INDEX IF NOT EXISTS idx_line_po ON po_line_item(po_id)",
    "CREATE INDEX IF NOT EXISTS idx_line_material ON po_line_item(material_id)",
    "CREATE INDEX IF NOT EXISTS idx_gr_line ON goods_receipt(po_line_id)",
    "CREATE INDEX IF NOT EXISTS idx_contract_end ON purchase_contract(end_date)",
    "CREATE INDEX IF NOT EXISTS idx_invoice_po ON invoice(po_id)",
]


def init_db():
    with get_conn() as conn:
        for ddl in DDL:
            conn.execute(ddl)
        for idx in INDEXES:
            conn.execute(idx)


def reset_db():
    tables = ["supplier_scorecard", "payment", "invoice", "quality_inspection",
              "goods_receipt", "po_line_item", "purchase_order",
              "contract_price_list", "purchase_contract", "material_master",
              "supplier_master", "sourcing_event", "category"]
    with get_conn() as conn:
        for t in tables:
            conn.execute(f"DROP TABLE IF EXISTS {t}")
    init_db()


# ============================================================
# 3. 模拟数据生成
# ============================================================
CATEGORIES = [
    (None, "原材料", "杠杆"), (None, "包装材料", "杠杆"),
    (None, "MRO 物料", "常规"), (None, "IT 服务", "瓶颈"),
    (None, "专业服务", "非关键"),
]

SUPPLIER_NAMES = [
    "华东钢铁集团", "南方包装科技", "精密机械股份", "绿叶化工", "云端信息技术",
    "环球物流", "恒信电子", "新源能源", "宏达五金", "盛世咨询",
    "金桥材料", "天工制造", "海纳贸易", "中联设备", "创新软件",
]

MATERIALS = [
    ("冷轧钢板", "原材料", "吨", 4500), ("镀锌卷板", "原材料", "吨", 5200),
    ("瓦楞纸箱", "包装材料", "个", 8.5), ("缠绕膜", "包装材料", "卷", 45),
    ("轴承 6204", "MRO 物料", "个", 35), ("液压油", "MRO 物料", "桶", 380),
    ("云服务器", "IT 服务", "台/月", 1200), ("数据库许可", "IT 服务", "套", 25000),
    ("审计服务", "专业服务", "人天", 3500), ("法律顾问", "专业服务", "人天", 4000),
]

DEPTS = ["生产部", "研发部", "行政部", "市场部", "IT部", "质量部"]
WAREHOUSES = ["主仓", "原料仓", "成品仓", "备件仓"]
DEFECT_TYPES = ["尺寸偏差", "表面瑕疵", "功能失效", "包装破损", "材质不符"]


def generate_mock_data(n_suppliers=15, n_materials=10, n_pos=300):
    random.seed(42)
    np.random.seed(42)
    reset_db()

    # 品类
    cat_rows = []
    for parent, name, quad in CATEGORIES:
        execute_sql(
            "INSERT INTO category (parent_id, category_name, kraljic_quadrant) VALUES (?,?,?)",
            (parent, name, quad))
    cat_ids = query_df("SELECT category_id, category_name FROM category")
    cat_map = dict(zip(cat_ids["category_name"], cat_ids["category_id"]))

    # 供应商
    for i, name in enumerate(SUPPLIER_NAMES[:n_suppliers]):
        execute_sql(
            """INSERT INTO supplier_master
               (supplier_code, legal_name, tax_id, category_id, status, financial_score, esg_status)
               VALUES (?,?,?,?,?,?,?)""",
            (f"SUP{i+1:04d}", name, f"9131000{random.randint(100000, 999999)}",
             random.choice(list(cat_map.values())),
             random.choices([1, 0, 2], weights=[85, 10, 5])[0],
             round(random.uniform(50, 95), 1),
             random.choice([0, 1, 1, 1])))

    # 物料
    for i, (name, cat, uom, price) in enumerate(MATERIALS[:n_materials]):
        execute_sql(
            """INSERT INTO material_master
               (material_code, material_name, category_id, uom, std_price)
               VALUES (?,?,?,?,?)""",
            (f"MAT{i+1:04d}", name, cat_map.get(cat, 1), uom, price))

    # 合同
    sup_ids = query_df("SELECT supplier_id FROM supplier_master")["supplier_id"].tolist()
    mat_ids = query_df("SELECT material_id, std_price FROM material_master")
    today = datetime.now()
    for i in range(20):
        start = today - timedelta(days=random.randint(0, 365))
        end = start + timedelta(days=random.choice([365, 730, 1095]))
        execute_sql(
            """INSERT INTO purchase_contract
               (contract_no, contract_name, supplier_id, start_date, end_date,
                payment_days, total_value, status)
               VALUES (?,?,?,?,?,?,?,?)""",
            (f"CT{i+1:04d}", f"年度框架协议{i+1}", random.choice(sup_ids),
             start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d"),
             random.choice([30, 45, 60, 90]),
             round(random.uniform(100000, 5000000), 2),
             random.choices([1, 2, 3], weights=[70, 20, 10])[0]))

    # 合同价格清单
    contracts = query_df("SELECT contract_id FROM purchase_contract")["contract_id"].tolist()
    for cid in contracts:
        for _, row in mat_ids.sample(random.randint(2, 5)).iterrows():
            execute_sql(
                """INSERT INTO contract_price_list
                   (contract_id, material_id, unit_price, valid_from, valid_to)
                   VALUES (?,?,?,?,?)""",
                (cid, row["material_id"], round(row["std_price"] * random.uniform(0.9, 1.1), 2),
                 (today - timedelta(days=180)).strftime("%Y-%m-%d"),
                 (today + timedelta(days=180)).strftime("%Y-%m-%d")))

    # 采购订单 + 订单行
    for i in range(n_pos):
        order_date = today - timedelta(days=random.randint(0, 365))
        supplier = random.choice(sup_ids)
        contract = random.choice(contracts) if random.random() > 0.3 else None
        dept = random.choice(DEPTS)
        status = random.choices([0, 1, 2, 3, 4, 9], weights=[5, 10, 15, 20, 45, 5])[0]
        execute_sql(
            """INSERT INTO purchase_order
               (po_no, supplier_id, contract_id, order_date, total_amount,
                status, is_electronic, requester_dept, created_by)
               VALUES (?,?,?,?,?,?,?,?,?)""",
            (f"PO{i+1:05d}", supplier, contract, order_date.strftime("%Y-%m-%d"),
             0, status, random.choice([0, 1, 1, 1]), dept,
             random.choice(["张三", "李四", "王五", "赵六"])))

        po_id = query_scalar("SELECT last_insert_rowid()")
        n_lines = random.randint(1, 4)
        total = 0
        for ln in range(n_lines):
            mat = mat_ids.sample(1).iloc[0]
            qty = round(random.uniform(10, 500), 2)
            price = round(mat["std_price"] * random.uniform(0.85, 1.25), 2)
            amount = round(qty * price, 2)
            total += amount
            promised = order_date + timedelta(days=random.randint(7, 60))
            execute_sql(
                """INSERT INTO po_line_item
                   (po_id, line_no, material_id, quantity, unit_price,
                    baseline_price, market_price, promised_date, line_amount)
                   VALUES (?,?,?,?,?,?,?,?,?)""",
                (po_id, ln + 1, mat["material_id"], qty, price,
                 mat["std_price"], round(mat["std_price"] * random.uniform(0.9, 1.1), 2),
                 promised.strftime("%Y-%m-%d"), amount))
        execute_sql("UPDATE purchase_order SET total_amount=? WHERE po_id=?", (round(total, 2), po_id))

    # 收货 + 质检
    lines = query_df("""SELECT po_line_id, po_id, quantity, promised_date
                        FROM po_line_item WHERE po_id IN
                        (SELECT po_id FROM purchase_order WHERE status IN (3,4))""")
    for _, ln in lines.iterrows():
        if random.random() > 0.85:
            continue
        recv_qty = round(ln["quantity"] * random.uniform(0.95, 1.0), 2)
        promised = datetime.strptime(ln["promised_date"], "%Y-%m-%d")
        recv_date = promised + timedelta(days=random.randint(-5, 15))
        diff = "正常" if abs(recv_qty - ln["quantity"]) < 0.01 else "差异"
        execute_sql(
            """INSERT INTO goods_receipt
               (gr_no, po_id, po_line_id, received_qty, receipt_date, warehouse, diff_flag)
               VALUES (?,?,?,?,?,?,?)""",
            (f"GR{random.randint(10000, 99999)}", ln["po_id"], ln["po_line_id"],
             recv_qty, recv_date.strftime("%Y-%m-%d"), random.choice(WAREHOUSES), diff))
        gr_id = query_scalar("SELECT last_insert_rowid()")

        if random.random() > 0.2:
            rejected = round(recv_qty * random.uniform(0, 0.05), 2)
            execute_sql(
                """INSERT INTO quality_inspection
                   (gr_id, sample_qty, rejected_qty, result, defect_type)
                   VALUES (?,?,?,?,?)""",
                (gr_id, recv_qty, rejected,
                 1 if rejected == 0 else 0,
                 random.choice(DEFECT_TYPES) if rejected > 0 else None))

    # 发票 + 付款
    pos = query_df("""SELECT po_id, supplier_id, total_amount, order_date
                      FROM purchase_order WHERE status IN (3,4)""")
    for _, po in pos.iterrows():
        if random.random() > 0.9:
            continue
        inv_date = datetime.strptime(po["order_date"], "%Y-%m-%d") + timedelta(days=random.randint(30, 90))
        due_date = inv_date + timedelta(days=30)
        match = random.choices(["匹配", "价格差异", "数量差异", "未匹配"], weights=[70, 10, 10, 10])[0]
        touchless = 1 if match == "匹配" and random.random() > 0.3 else 0
        execute_sql(
            """INSERT INTO invoice
               (invoice_no, po_id, supplier_id, invoice_amount, tax_amount,
                invoice_date, payment_due_date, match_status, touchless_flag, exception_reason)
               VALUES (?,?,?,?,?,?,?,?,?,?)""",
            (f"INV{random.randint(100000, 999999)}", po["po_id"], po["supplier_id"],
             po["total_amount"], round(po["total_amount"] * 0.13, 2),
             inv_date.strftime("%Y-%m-%d"), due_date.strftime("%Y-%m-%d"),
             match, touchless, None if match == "匹配" else match))
        inv_id = query_scalar("SELECT last_insert_rowid()")

        if random.random() > 0.25:
            pay_date = due_date + timedelta(days=random.randint(-10, 20))
            disc_avail = round(po["total_amount"] * 0.02, 2)
            disc_taken = disc_avail if random.random() > 0.6 else 0
            execute_sql(
                """INSERT INTO payment
                   (payment_no, invoice_id, payment_date, paid_amount,
                    discount_taken, discount_available, payment_method)
                   VALUES (?,?,?,?,?,?,?)""",
                (f"PAY{random.randint(100000, 999999)}", inv_id,
                 pay_date.strftime("%Y-%m-%d"),
                 round(po["total_amount"] - disc_taken, 2),
                 disc_taken, disc_avail,
                 random.choice(["银行转账", "银行承兑", "商业承兑", "信用证"])))
    # 寻源事件
    for i in range(15):
        start = today - timedelta(days=random.randint(30, 300))
        award = start + timedelta(days=random.randint(15, 90))
        target = round(random.uniform(50000, 800000), 2)
        identified = round(target * random.uniform(0.8, 1.3), 2)
        realized = round(identified * random.uniform(0.5, 0.95), 2)
        execute_sql(
            """INSERT INTO sourcing_event
               (event_no, event_name, category_id, start_date, award_date,
                target_saving, realized_saving, identified_saving, status, sourcing_type)
               VALUES (?,?,?,?,?,?,?,?,?,?)""",
            (f"SE{i+1:04d}", f"{random.choice(list(cat_map.keys()))}年度寻源",
             random.choice(list(cat_map.values())),
             start.strftime("%Y-%m-%d"), award.strftime("%Y-%m-%d"),
             target, realized, identified,
             random.choice([1, 1, 1, 0]),
             random.choice(["RFQ", "Tender", "Direct"])))

    # 供应商记分卡（近 6 个月）
    for sid in sup_ids:
        for m in range(6):
            period = (today - timedelta(days=30 * m)).strftime("%Y-%m")
            otd = round(random.uniform(60, 100), 1)
            quality = round(random.uniform(70, 100), 1)
            cost = round(random.uniform(60, 95), 1)
            service = round(random.uniform(65, 100), 1)
            esg = round(random.uniform(50, 100), 1)
            total = round(otd * 0.3 + quality * 0.3 + cost * 0.2 + service * 0.1 + esg * 0.1, 1)
            grade = "A" if total >= 90 else "B" if total >= 80 else "C" if total >= 70 else "D"
            execute_sql(
                """INSERT OR IGNORE INTO supplier_scorecard
                   (supplier_id, period, otd_score, quality_score, cost_score,
                    service_score, esg_score, total_score, grade)
                   VALUES (?,?,?,?,?,?,?,?,?)""",
                (sid, period, otd, quality, cost, service, esg, total, grade))

    st.cache_data.clear()
    st.cache_resource.clear()


# ============================================================
# 4. 数据校验层
# ============================================================
TABLE_SCHEMA = {
    "category": {"required": ["category_name"], "unique": ["category_name"],
                 "types": {"parent_id": "int", "category_name": "str"}},
    "supplier_master": {"required": ["supplier_code", "legal_name"],
                        "unique": ["supplier_code"],
                        "types": {"supplier_code": "str", "legal_name": "str",
                                  "category_id": "int", "status": "int"},
                        "fk": {"category_id": ("category", "category_id")}},
    "material_master": {"required": ["material_code", "material_name", "uom"],
                        "unique": ["material_code"],
                        "types": {"material_code": "str", "category_id": "int",
                                  "std_price": "float"},
                        "fk": {"category_id": ("category", "category_id")}},
    "purchase_contract": {"required": ["contract_no", "supplier_id", "start_date", "end_date"],
                          "unique": ["contract_no"],
                          "types": {"contract_no": "str", "supplier_id": "int",
                                    "start_date": "date", "end_date": "date"},
                          "fk": {"supplier_id": ("supplier_master", "supplier_id")},
                          "rules": ["end_after_start"]},
    "purchase_order": {"required": ["po_no", "supplier_id", "order_date", "total_amount"],
                       "unique": ["po_no"],
                       "types": {"po_no": "str", "supplier_id": "int",
                                 "contract_id": "int", "order_date": "date",
                                 "total_amount": "float", "status": "int"},
                       "fk": {"supplier_id": ("supplier_master", "supplier_id"),
                              "contract_id": ("purchase_contract", "contract_id")},
                       "nullable_fk": ["contract_id"]},
    "po_line_item": {"required": ["po_id", "material_id", "quantity", "unit_price"],
                     "types": {"po_id": "int", "material_id": "int",
                               "quantity": "float", "unit_price": "float"},
                     "fk": {"po_id": ("purchase_order", "po_id"),
                            "material_id": ("material_master", "material_id")},
                     "rules": ["positive_qty", "positive_price"]},
    "goods_receipt": {"required": ["po_id", "po_line_id", "received_qty", "receipt_date"],
                      "types": {"po_id": "int", "po_line_id": "int",
                                "received_qty": "float", "receipt_date": "datetime"},
                      "fk": {"po_id": ("purchase_order", "po_id"),
                             "po_line_id": ("po_line_item", "po_line_id")},
                      "rules": ["positive_qty"]},
    "quality_inspection": {"required": ["gr_id"],
                           "types": {"gr_id": "int", "sample_qty": "float",
                                     "rejected_qty": "float", "result": "int"},
                           "fk": {"gr_id": ("goods_receipt", "gr_id")}},
    "invoice": {"required": ["invoice_no", "po_id", "supplier_id", "invoice_amount"],
                "unique": ["invoice_no"],
                "types": {"invoice_no": "str", "po_id": "int",
                          "supplier_id": "int", "invoice_amount": "float"},
                "fk": {"po_id": ("purchase_order", "po_id"),
                       "supplier_id": ("supplier_master", "supplier_id")}},
    "payment": {"required": ["invoice_id", "paid_amount"],
                "types": {"invoice_id": "int", "paid_amount": "float",
                          "payment_date": "date"},
                "fk": {"invoice_id": ("invoice", "invoice_id")}},
    "sourcing_event": {"required": ["event_no"], "unique": ["event_no"],
                       "types": {"event_no": "str", "category_id": "int",
                                 "target_saving": "float"},
                       "fk": {"category_id": ("category", "category_id")}},
}


@st.cache_data(ttl=KPI_CACHE_TTL, show_spinner=False)
def get_pk_set(table, column):
    """获取引用表主键集合（带缓存）"""
    if not table_exists(table):
        return set()
    df = query_df(f"SELECT {column} FROM {table}")
    return set(df[column].dropna().astype(int).tolist())


def validate_upload(df, table_name):
    """
    五类校验：必填 / 类型 / 唯一 / 外键 / 业务规则
    返回 (errors_df, warnings_list, clean_df)
    """
    errors = []
    warnings = []

    if table_name not in TABLE_SCHEMA:
        warnings.append(f"表 [{table_name}] 未定义校验规则，跳过校验")
        return pd.DataFrame(errors), warnings, df

    schema = TABLE_SCHEMA[table_name]
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # 1. 必填
    for col in schema.get("required", []):
        if col not in df.columns:
            errors.append({"行号": "-", "字段": col, "值": "-",
                           "类型": "缺少字段", "说明": f"必填字段 [{col}] 不存在"})
            continue
        mask = df[col].isna() | (df[col].astype(str).str.strip() == "")
        for idx in df.index[mask]:
            errors.append({"行号": int(idx) + 2, "字段": col,
                           "值": str(df.at[idx, col])[:30],
                           "类型": "必填为空", "说明": f"必填字段 [{col}] 不能为空"})

    # 2. 类型
    for col, expected in schema.get("types", {}).items():
        if col not in df.columns:
            continue
        series = df[col].dropna()
        if series.empty:
            continue
        if expected in ("int", "float"):
            conv = pd.to_numeric(series, errors="coerce")
            for idx in series.index[(conv.isna()) & series.notna()]:
                errors.append({"行号": int(idx) + 2, "字段": col,
                               "值": str(df.at[idx, col])[:30],
                               "类型": "类型错误",
                               "说明": f"[{col}] 应为{'整数' if expected == 'int' else '数值'}"})
            if expected == "int":
                valid = conv.dropna()
                for idx in valid.index[(valid % 1) != 0]:
                    errors.append({"行号": int(idx) + 2, "字段": col,
                                   "值": str(df.at[idx, col])[:30],
                                   "类型": "类型错误", "说明": f"[{col}] 应为整数"})
        elif expected in ("date", "datetime"):
            conv = pd.to_datetime(series, errors="coerce", format="mixed")
            for idx in series.index[(conv.isna()) & series.notna()]:
                errors.append({"行号": int(idx) + 2, "字段": col,
                               "值": str(df.at[idx, col])[:30],
                               "类型": "日期格式错误",
                               "说明": f"[{col}] 日期无法解析，建议 YYYY-MM-DD"})

    # 3. 唯一
    for col in schema.get("unique", []):
        if col not in df.columns:
            continue
        series = df[col].dropna()
        dup = series[series.duplicated(keep=False)]
        for idx in dup.index:
            errors.append({"行号": int(idx) + 2, "字段": col,
                           "值": str(df.at[idx, col])[:30],
                           "类型": "重复值", "说明": f"[{col}] 存在重复，必须唯一"})

    # 4. 外键
    nullable = set(schema.get("nullable_fk", []))
    for col, (ref_table, ref_col) in schema.get("fk", {}).items():
        if col not in df.columns:
            continue
        pk_set = get_pk_set(ref_table, ref_col)
        if not pk_set:
            warnings.append(f"引用表 {ref_table} 无数据，跳过外键校验")
            continue
        check = df[col].dropna() if col in nullable else df[col].dropna()
        for idx in check.index:
            try:
                val = int(float(check.at[idx]))
            except (ValueError, TypeError):
                continue
            if val not in pk_set:
                errors.append({"行号": int(idx) + 2, "字段": col, "值": val,
                               "类型": "外键不存在",
                               "说明": f"{col}={val} 在 {ref_table}.{ref_col} 中不存在"})

    # 5. 业务规则
    for rule in schema.get("rules", []):
        if rule == "end_after_start" and {"start_date", "end_date"} <= set(df.columns):
            s = pd.to_datetime(df["start_date"], errors="coerce")
            e = pd.to_datetime(df["end_date"], errors="coerce")
            for idx in df.index[s.notna() & e.notna() & (e <= s)]:
                errors.append({"行号": int(idx) + 2, "字段": "end_date",
                               "值": f"{df.at[idx, 'start_date']}~{df.at[idx, 'end_date']}",
                               "类型": "业务逻辑错误", "说明": "结束日期须晚于开始日期"})
        elif rule == "positive_qty" and "quantity" in df.columns:
            q = pd.to_numeric(df["quantity"], errors="coerce")
            for idx in df.index[q.notna() & (q <= 0)]:
                errors.append({"行号": int(idx) + 2, "字段": "quantity",
                               "值": df.at[idx, "quantity"],
                               "类型": "业务逻辑错误", "说明": "数量必须大于 0"})
        elif rule == "positive_price" and "unit_price" in df.columns:
            p = pd.to_numeric(df["unit_price"], errors="coerce")
            for idx in df.index[p.notna() & (p <= 0)]:
                errors.append({"行号": int(idx) + 2, "字段": "unit_price",
                               "值": df.at[idx, "unit_price"],
                               "类型": "业务逻辑错误", "说明": "单价必须大于 0"})

    errors_df = pd.DataFrame(errors, columns=["行号", "字段", "值", "类型", "说明"])
    return errors_df, warnings, df


def clean_dataframe(df, table_name):
    """类型转换 + 空值规范化"""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    for col in df.select_dtypes(include=["object"]).columns:
        df[col] = df[col].astype(str).str.strip()
        df[col] = df[col].replace(["nan", "None", "NaT", ""], np.nan)

    if table_name in TABLE_SCHEMA:
        for col, expected in TABLE_SCHEMA[table_name].get("types", {}).items():
            if col not in df.columns:
                continue
            if expected == "int":
                df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
            elif expected == "float":
                df[col] = pd.to_numeric(df[col], errors="coerce")
            elif expected == "date":
                df[col] = pd.to_datetime(df[col], errors="coerce", format="mixed").dt.date
            elif expected == "datetime":
                df[col] = pd.to_datetime(df[col], errors="coerce", format="mixed")
    return df.dropna(how="all")


# ============================================================
# 5. KPI 计算引擎
# ============================================================
@st.cache_data(ttl=KPI_CACHE_TTL, show_spinner=False)
def get_base_data():
    """多表 Join 宽表，所有 KPI 计算的数据源"""
    sql = """
    SELECT
        po.po_id, po.po_no, po.order_date, po.total_amount, po.status,
        po.is_electronic, po.requester_dept, po.contract_id,
        po.supplier_id, sm.legal_name AS supplier_name, sm.supplier_code,
        sm.country_code, sm.status AS supplier_status,
        c.contract_no, c.end_date AS contract_end_date, c.payment_days,
        c.status AS contract_status,
        li.po_line_id, li.quantity, li.unit_price, li.baseline_price,
        li.market_price, li.promised_date, li.line_amount,
        mm.material_id, mm.material_code, mm.material_name, mm.uom, mm.std_price,
        cat.category_id, cat.category_name, cat.kraljic_quadrant,
        gr.received_qty, gr.receipt_date, gr.warehouse, gr.diff_flag,
        qi.rejected_qty, qi.result AS qc_result, qi.defect_type
    FROM purchase_order po
    JOIN supplier_master sm ON po.supplier_id = sm.supplier_id
    LEFT JOIN purchase_contract c ON po.contract_id = c.contract_id
    LEFT JOIN po_line_item li ON po.po_id = li.po_id
    LEFT JOIN material_master mm ON li.material_id = mm.material_id
    LEFT JOIN category cat ON mm.category_id = cat.category_id
    LEFT JOIN goods_receipt gr ON li.po_line_id = gr.po_line_id
    LEFT JOIN quality_inspection qi ON gr.gr_id = qi.gr_id
    WHERE po.status != 9
    """
    df = query_df(sql)
    if df.empty:
        return df

    df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce")
    df["receipt_date"] = pd.to_datetime(df["receipt_date"], errors="coerce")
    df["promised_date"] = pd.to_datetime(df["promised_date"], errors="coerce")
    df["contract_end_date"] = pd.to_datetime(df["contract_end_date"], errors="coerce")
    df["month"] = df["order_date"].dt.to_period("M").astype(str)
    df["year"] = df["order_date"].dt.year

    # 节约额
    df["hard_saving"] = (df["baseline_price"] - df["unit_price"]) * df["quantity"]
    df["cost_avoidance"] = (df["market_price"] - df["unit_price"]) * df["quantity"]
    df["ppv"] = (df["std_price"] - df["unit_price"]) * df["quantity"]

    # 交付
    df["is_on_time"] = df["receipt_date"] <= df["promised_date"]
    df["is_full_qty"] = abs(df["received_qty"] - df["quantity"]) < 0.01
    df["is_otif"] = df["is_on_time"] & df["is_full_qty"]
    df["lead_time"] = (df["receipt_date"] - df["order_date"]).dt.days
    return df


def safe_div(a, b):
    return None if (b is None or b == 0 or pd.isna(b)) else a / b


def fmt_num(v, unit=""):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "N/A"
    if abs(v) >= 1e8:
        return f"{v/1e8:.2f} 亿{unit}"
    if abs(v) >= 1e4:
        return f"{v/1e4:.2f} 万{unit}"
    return f"{v:,.0f}{unit}"


def fmt_pct(v):
    return "N/A" if v is None or pd.isna(v) else f"{v*100:.1f}%"


# ---------- 成本类 ----------
def kpi_cost(df):
    if df.empty:
        return {}
    total_spend = df["line_amount"].sum()
    hard = df["hard_saving"].sum()
    avoid = df["cost_avoidance"].sum()
    ppv = df["ppv"].sum()
    return {
        "总采购支出": total_spend,
        "硬节约额": hard,
        "成本规避额": avoid,
        "PPV 采购价格差异": ppv,
        "节约率": safe_div(hard, total_spend + hard),
        "降本总额": hard + avoid,
    }


# ---------- 支出类 ----------
def kpi_spend(df):
    if df.empty:
        return {}
    total = df["total_amount"].sum()
    managed = df.loc[df["contract_id"].notna(), "total_amount"].sum()
    top5 = df.groupby("supplier_name")["total_amount"].sum() \
             .nlargest(TOP_N_SUPPLIER).sum()
    return {
        "受管支出": managed,
        "非受管支出": total - managed,
        "受管支出占比": safe_div(managed, total),
        "合同合规率": safe_div(managed, total),
        "违规采购率": safe_div(total - managed, total),
        f"Top{TOP_N_SUPPLIER}供应商集中度": safe_div(top5, total),
    }


# ---------- 交付类 ----------
def kpi_delivery(df):
    d = df.dropna(subset=["promised_date", "receipt_date"])
    if d.empty:
        return {}
    on_time = d["is_on_time"].sum()
    otif = d["is_otif"].sum()
    total = len(d)
    return {
        "准时交付率 OTD": safe_div(on_time, total),
        "准时足量率 OTIF": safe_div(otif, total),
        "平均交付周期(天)": d["lead_time"].mean(),
        "交付周期标准差": d["lead_time"].std(),
        "收货行数": total,
    }


# ---------- 质量类 ----------
def kpi_quality(df):
    q = df.dropna(subset=["received_qty", "rejected_qty"])
    if q.empty:
        return {}
    recv = q["received_qty"].sum()
    rej = q["rejected_qty"].sum()
    qc = df.dropna(subset=["qc_result"])
    return {
        "来料不良 PPM": safe_div(rej, recv) * 1e6 if safe_div(rej, recv) is not None else None,
        "来料合格率": safe_div((qc["qc_result"] == 1).sum(), len(qc)),
        "不良总量": rej,
        "检验批次": len(qc),
    }


# ---------- 效率类 ----------
def kpi_efficiency(df):
    if df.empty:
        return {}
    total_po = df["po_id"].nunique()
    elec = df.loc[df["is_electronic"] == 1, "po_id"].nunique()
    return {
        "PO 总数": total_po,
        "电子订单率": safe_div(elec, total_po),
        "平均单 PO 行数": safe_div(len(df.drop_duplicates("po_line_id")), total_po),
    }


def kpi_invoice_efficiency():
    inv = query_df("SELECT * FROM invoice")
    if inv.empty:
        return {}
    total = len(inv)
    auto = (inv["match_status"] == "匹配").sum()
    touchless = (inv["touchless_flag"] == 1).sum()
    return {
        "发票总数": total,
        "三单匹配率": safe_div(auto, total),
        "免触碰率": safe_div(touchless, total),
        "异常发票数": total - auto,
    }


# ---------- 风险类 ----------
def kpi_risk(df):
    if df.empty:
        return {}
    today = pd.Timestamp.now()
    alert = df[(df["contract_end_date"].notna()) &
               (df["contract_end_date"] <= today + timedelta(days=CONTRACT_ALERT_DAYS)) &
               (df["contract_end_date"] >= today)]
    single_source = df.groupby("material_id")["supplier_id"].nunique()
    single_cnt = (single_source == 1).sum()
    return {
        f"{CONTRACT_ALERT_DAYS}天内到期合同数": alert["contract_id"].nunique(),
        "涉及金额": alert["total_amount"].sum(),
        "单一来源物料数": single_cnt,
        "单一来源依赖度": safe_div(single_cnt, df["material_id"].nunique()),
        "活跃供应商数": df.loc[df["supplier_status"] == 1, "supplier_id"].nunique(),
        "黑名单供应商数": df.loc[df["supplier_status"] == 2, "supplier_id"].nunique(),
    }


# ---------- 节约瀑布图数据 ----------
def build_saving_waterfall(df):
    if df.empty:
        return None
    baseline = (df["baseline_price"] * df["quantity"]).sum()
    hard = df["hard_saving"].sum()
    avoid = df["cost_avoidance"].sum()
    final = (df["unit_price"] * df["quantity"]).sum()
    return {
        "labels": ["基准价总额", "谈判节约", "替代料/规格优化", "最终采购额"],
        "values": [baseline, -hard, -avoid, final],
        "measures": ["absolute", "relative", "relative", "total"],
    }


# ---------- 桑基图数据 ----------
def build_sankey(df):
    if df.empty:
        return None
    flow = df.groupby(["requester_dept", "category_name", "supplier_name"]) \
             ["line_amount"].sum().reset_index()
    flow = flow[flow["line_amount"] > 0].nlargest(40, "line_amount")

    nodes, links = [], []
    node_idx = {}

    def add_node(name):
        if name not in node_idx:
            node_idx[name] = len(nodes)
            nodes.append(name)
        return node_idx[name]

    for _, r in flow.iterrows():
        s = add_node(r["requester_dept"])
        m = add_node(r["category_name"])
        t = add_node(r["supplier_name"])
        links.append({"source": s, "target": m, "value": r["line_amount"]})
        links.append({"source": m, "target": t, "value": r["line_amount"]})

    # 合并同向链接
    merged = {}
    for l in links:
        key = (l["source"], l["target"])
        merged[key] = merged.get(key, 0) + l["value"]

    return {
        "nodes": nodes,
        "links": [{"source": k[0], "target": k[1], "value": v} for k, v in merged.items()]
    }


# ---------- 供应商散点 ----------
def build_supplier_scatter(df):
    if df.empty:
        return None
    g = df.groupby("supplier_name").agg(
        spend=("line_amount", "sum"),
        otd=("is_on_time", "mean"),
        po_count=("po_id", "nunique"),
        quality=("qc_result", "mean"),
    ).reset_index()
    g["otd"] = g["otd"] * 100
    g["quality"] = g["quality"] * 100
    return g.dropna(subset=["spend", "otd"])


# ---------- 合同到期热力 ----------
def build_contract_heatmap(df):
    if df.empty:
        return None
    c = df[df["contract_end_date"].notna()].drop_duplicates("contract_id")[
        ["contract_id", "contract_no", "supplier_name", "contract_end_date", "total_amount"]
    ].copy()
    if c.empty:
        return None
    today = pd.Timestamp.now()
    c["days_left"] = (c["contract_end_date"] - today).dt.days
    c["risk"] = np.where(c["days_left"] < 0, "已到期",
                np.where(c["days_left"] <= 30, "30天内",
                np.where(c["days_left"] <= 60, "60天内",
                np.where(c["days_left"] <= 90, "90天内", "正常"))))
    return c.sort_values("days_left")


# ---------- 供应商记分卡 ----------
def build_scorecard():
    if not table_exists("supplier_scorecard"):
        return None
    df = query_df("""
        SELECT sc.*, sm.legal_name AS supplier_name
        FROM supplier_scorecard sc
        JOIN supplier_master sm ON sc.supplier_id = sm.supplier_id
        ORDER BY sc.period DESC, sc.total_score DESC
    """)
    return df if not df.empty else None


# ============================================================
# 6. 图表工厂
# ============================================================
CHART_CFG = dict(template="plotly_white", height=380,
                 margin=dict(l=40, r=20, t=50, b=40))


def chart_kpi_cards(metrics):
    cols = st.columns(min(len(metrics), 4))
    for i, (k, v) in enumerate(metrics.items()):
        with cols[i % len(cols)]:
            if isinstance(v, float) and 0 < abs(v) < 1:
                txt = fmt_pct(v)
            elif isinstance(v, (int, float)):
                txt = fmt_num(v)
            else:
                txt = str(v)
            st.metric(k, txt)


def chart_waterfall(wf):
    if not wf:
        return None
    fig = go.Figure(go.Waterfall(
        x=wf["labels"], y=wf["values"], measure=wf["measures"],
        connector={"line": {"color": "#c7d7e5"}},
        increasing={"marker": {"color": PALETTE[2]}},
        decreasing={"marker": {"color": PALETTE[3]}},
        totals={"marker": {"color": PALETTE[0]}},
        texttemplate="%{y:,.0f}",
    ))
    fig.update_layout(title="节约额来源拆解（瀑布图）", **CHART_CFG)
    return fig


def chart_sankey(sk):
    if not sk:
        return None
    fig = go.Figure(go.Sankey(
        node=dict(label=sk["nodes"], pad=15, thickness=20,
                  color=PALETTE * 5),
        link=dict(source=[l["source"] for l in sk["links"]],
                  target=[l["target"] for l in sk["links"]],
                  value=[l["value"] for l in sk["links"]],
                  color="rgba(31,119,180,0.35)"),
    ))
    fig.update_layout(title="资金流向：部门 → 品类 → 供应商（桑基图）", **CHART_CFG)
    return fig


def chart_treemap(df):
    if df.empty:
        return None
    fig = px.treemap(
        df.dropna(subset=["category_name"]),
        path=["category_name", "material_name"],
        values="line_amount", color="category_name",
        color_discrete_sequence=PALETTE,
    )
    fig.update_layout(title="品类支出构成（树状图）", **CHART_CFG)
    fig.update_traces(textinfo="label+percent parent")
    return fig


def chart_scatter(g):
    if g is None or g.empty:
        return None
    fig = px.scatter(
        g, x="spend", y="otd", size="po_count", color="supplier_name",
        hover_data=["quality"], size_max=40,
        color_discrete_sequence=PALETTE,
    )
    avg_otd = g["otd"].mean()
    fig.add_hline(y=avg_otd, line_dash="dash", line_color=PALETTE[3],
                  annotation_text=f"平均 OTD {avg_otd:.1f}%")
    fig.update_layout(
        title="供应商风险矩阵：支出 vs 交付准时率",
        xaxis_title="采购支出（元）", yaxis_title="OTD（%）",
        **CHART_CFG)
    return fig


def chart_box(df):
    d = df.dropna(subset=["lead_time", "supplier_name"])
    if d.empty:
        return None
    fig = px.box(d, x="supplier_name", y="lead_time", color="category_name",
                 color_discrete_sequence=PALETTE, points="outliers")
    fig.update_layout(title="供应商交付周期波动（箱线图）",
                      xaxis_title="", yaxis_title="交付天数", **CHART_CFG)
    return fig


def chart_radar(sc):
    if sc is None:
        return None
    latest = sc[sc["period"] == sc["period"].max()].nlargest(5, "total_score")
    dims = ["otd_score", "quality_score", "cost_score", "service_score", "esg_score"]
    labels = ["交付", "质量", "成本", "服务", "ESG"]
    fig = go.Figure()
    for _, r in latest.iterrows():
        vals = [r[d] for d in dims] + [r[dims[0]]]
        fig.add_trace(go.Scatterpolar(r=vals, theta=labels + [labels[0]],
                                      fill="toself", name=r["supplier_name"]))
    fig.update_layout(title="供应商能力画像（雷达图）",
                      polar=dict(radialaxis=dict(range=[0, 100])), **CHART_CFG)
    return fig


def chart_heatmap(c):
    if c is None or c.empty:
        return None
    order = ["已到期", "30天内", "60天内", "90天内", "正常"]
    c = c.copy()
    c["risk"] = pd.Categorical(c["risk"], categories=order, ordered=True)
    pivot = c.pivot_table(index="supplier_name", columns="risk",
                          values="contract_id", aggfunc="count", fill_value=0)
    for col in order:
        if col not in pivot.columns:
            pivot[col] = 0
    pivot = pivot[order]
    fig = go.Figure(go.Heatmap(
        z=pivot.values, x=pivot.columns, y=pivot.index,
        colorscale=[[0, "#2ca02c"], [0.5, "#ff7f0e"], [1, "#d62728"]],
        text=pivot.values, texttemplate="%{text}", showscale=False,
    ))
    fig.update_layout(title="合同到期风险矩阵（热力图）", **CHART_CFG)
    return fig


def chart_trend(df):
    if df.empty:
        return None
    g = df.groupby("month").agg(
        spend=("line_amount", "sum"),
        saving=("hard_saving", "sum"),
    ).reset_index().sort_values("month")
    fig = go.Figure()
    fig.add_bar(x=g["month"], y=g["spend"], name="采购支出", marker_color=PALETTE[0])
    fig.add_scatter(x=g["month"], y=g["saving"], name="节约额",
                    yaxis="y2", mode="lines+markers", line_color=PALETTE[2], line_width=3)
    fig.update_layout(
        title="月度支出与节约趋势",
        yaxis=dict(title="支出（元）"),
        yaxis2=dict(title="节约（元）", overlaying="y", side="right"),
        **CHART_CFG)
    return fig


def chart_bullet(metrics, targets=None):
    """子弹图：KPI 目标达成"""
    if not metrics:
        return None
    targets = targets or {}
    items = list(metrics.items())[:5]
    fig = go.Figure()
    for i, (k, v) in enumerate(items):
        if v is None or pd.isna(v):
            continue
        pct = v * 100 if 0 < abs(v) <= 1 else v
        tgt = targets.get(k, pct * 1.1)
        if 0 < abs(v) <= 1:
            tgt = tgt * 100
        fig.add_trace(go.Bar(x=[pct], y=[k], orientation="h",
                             marker_color=PALETTE[0], name="实际"))
        fig.add_trace(go.Scatter(x=[tgt], y=[k], mode="markers",
                                 marker=dict(symbol="line-ns", size=28,
                                             color=PALETTE[3]),
                                 name="目标", showlegend=False))
    fig.update_layout(title="KPI 目标达成（子弹图）", barmode="overlay",
                      xaxis=dict(showgrid=True), **CHART_CFG)
    return fig


def chart_ppv(df):
    if df.empty:
        return None
    g = df.dropna(subset=["ppv", "material_name"]).groupby("material_name")["ppv"].sum() \
          .sort_values().tail(15).reset_index()
    if g.empty:
        return None
    fig = px.bar(g, x="ppv", y="material_name", orientation="h",
                 color=g["ppv"] > 0, color_discrete_sequence=[PALETTE[3], PALETTE[2]],
                 labels={"ppv": "PPV（元）", "material_name": ""})
    fig.update_layout(title="物料 PPV 分析（正=低于标准价）", showlegend=False, **CHART_CFG)
    return fig


# ============================================================
# 7. 通用工具
# ============================================================
# ---------- 字段中文映射（全局唯一维护点） ----------
COLUMN_LABELS = {
    "po_no": "PO单号", "order_date": "下单日期",
    "supplier_id": "供应商ID", "supplier_name": "供应商", "supplier_code": "供应商编码",
    "category_id": "品类ID", "category_name": "品类",
    "material_id": "物料ID", "material_name": "物料名称", "material_code": "物料编码",
    "quantity": "数量", "unit_price": "单价(元)", "line_amount": "行金额(元)",
    "requester_dept": "需求部门", "po_status": "订单状态", "status": "状态",
    "total_amount": "订单金额(元)", "is_electronic": "是否电子订单", "created_by": "创建人",
    "po_id": "订单头ID", "line_no": "行号", "uom": "计量单位", "std_price": "标准价(元)",
    "is_active": "是否启用",
    "baseline_price": "基准价(元)", "baseline": "基准价", "actual": "实际采购额",
    "market_price": "市场价(元)", "tax_rate": "税率",
    "hard_saving": "硬节约(元)", "cost_avoidance": "成本规避(元)",
    "ppv": "PPV采购价格差异", "saving": "节约额", "spend": "金额(元)",
    "saving_rate": "节约率",
    "period": "考核期间", "otd_rate": "准时交付率", "otd_score": "准时交付分",
    "quality_score": "质量分", "cost_score": "成本分", "service_score": "服务分",
    "esg_score": "ESG分", "total_score": "综合得分", "grade": "等级",
    "po_count": "PO数量", "quality": "质量分", "otd": "准时交付率",
    "parent_id": "上级品类ID", "kraljic_quadrant": "Kraljic象限",
    "annual_spend": "年度支出(元)", "spend_ratio": "支出占比",
    "supplier_count": "供应商数量", "category": "品类", "risk_level": "风险等级",
    "contract_id": "合同ID", "contract_no": "合同编号", "contract_name": "合同名称",
    "contract_amount": "合同金额(元)", "contract_status": "合同状态",
    "start_date": "开始日期", "end_date": "结束日期",
    "contract_end_date": "到期日期", "days_to_expiry": "距到期天数", "days_left": "距到期天数",
    "payment_days": "账期天数", "total_value": "合同总金额(元)", "currency": "币种",
    "risk": "风险", "valid_from": "生效日期", "valid_to": "失效日期",
    "tier_from": "阶梯起始数量", "tier_to": "阶梯截止数量", "price_list_id": "价格清单ID",
    "gr_id": "收货单ID", "gr_no": "收货单号", "po_line_id": "订单行ID",
    "received_qty": "实收数量", "receipt_date": "收货时间", "warehouse": "入库仓库",
    "diff_flag": "差异标记", "inspection_id": "检验ID", "sample_qty": "送检数量",
    "rejected_qty": "不良数量", "result": "判定", "defect_type": "不良类型",
    "inspection_date": "检验时间", "invoice_id": "发票ID", "invoice_no": "发票号",
    "invoice_amount": "发票金额(元)", "tax_amount": "税额", "invoice_date": "开票日期",
    "payment_due_date": "到期付款日", "match_status": "匹配状态",
    "touchless_flag": "是否免触碰", "exception_reason": "异常原因",
    "payment_id": "付款ID", "payment_no": "付款单号", "payment_date": "付款日期",
    "paid_amount": "实付金额", "discount_taken": "已享折扣",
    "discount_available": "可用折扣", "payment_method": "付款方式",
    "event_id": "寻源项目ID", "event_no": "寻源项目编号", "event_name": "项目名称",
    "award_date": "定标日期", "target_saving": "目标节约额",
    "realized_saving": "已实现节约额", "identified_saving": "已识别节约额",
    "sourcing_type": "寻源方式", "scorecard_id": "记分卡ID",
    "tax_id": "纳税人识别号", "bank_account": "银行账号", "country_code": "国家代码",
    "financial_score": "财务健康分", "esg_status": "ESG认证",
    "legal_name": "供应商法定名称", "supplier_status": "供应商状态",
    "qc_result": "质检结果", "lead_time": "交付周期(天)",
    "created_at": "创建时间", "is_on_time": "是否准时", "is_full_qty": "是否足量",
    "is_otif": "是否准时足量", "month": "月份", "year": "年份",
}


def zh(df):
    """把 DataFrame 的英文列名映射为中文；未命中的保持原样。仅在渲染/导出前调用，
    不影响 DataFrame 内部英文列名的计算逻辑。"""
    if df is None:
        return df
    return df.rename(columns=lambda c: COLUMN_LABELS.get(str(c), str(c)))


def style_map(df, func, **kwargs):
    """兼容 Pandas 2.1+（Styler.map）与旧版（Styler.applymap）的元素级着色。"""
    styler = df.style
    if hasattr(styler, "map"):
        return styler.map(func, **kwargs)
    return styler.applymap(func, **kwargs)


def apply_filters(df):
    """侧边栏全局筛选"""
    if df.empty:
        return df
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        dates = df["order_date"].dropna()
        if not dates.empty:
            rng = st.date_input("时间范围",
                                [dates.min().date(), dates.max().date()],
                                min_value=dates.min().date(),
                                max_value=dates.max().date())
            if isinstance(rng, (list, tuple)) and len(rng) == 2:
                df = df[(df["order_date"].dt.date >= rng[0]) &
                        (df["order_date"].dt.date <= rng[1])]
    with c2:
        cats = ["全部"] + sorted(df["category_name"].dropna().unique().tolist())
        cat = st.selectbox("品类", cats)
        if cat != "全部":
            df = df[df["category_name"] == cat]
    with c3:
        sups = ["全部"] + sorted(df["supplier_name"].dropna().unique().tolist())
        sup = st.selectbox("供应商", sups)
        if sup != "全部":
            df = df[df["supplier_name"] == sup]
    with c4:
        depts = ["全部"] + sorted(df["requester_dept"].dropna().unique().tolist())
        dept = st.selectbox("需求部门", depts)
        if dept != "全部":
            df = df[df["requester_dept"] == dept]
    return df


def empty_state(msg="暂无数据，请先在【数据管理】页上传或生成模拟数据"):
    st.warning(f"⚠️ {msg}")


def render_fig(fig):
    if fig is None:
        empty_state()
        return
    st.plotly_chart(fig, use_container_width=True)


def export_table(df, filename="export"):
    df = zh(df)  # 导出表头同步中文化
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="data")
    buf.seek(0)
    st.download_button("⬇️ 导出 Excel", buf.getvalue(),
                       f"{filename}_{datetime.now():%Y%m%d}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ============================================================
# 8. 页面：总览
# ============================================================
def page_overview(df):
    st.title("📊 总览看板")
    if df.empty:
        empty_state()
        return

    cost = kpi_cost(df)
    spend = kpi_spend(df)
    deliv = kpi_delivery(df)
    risk = kpi_risk(df)

    st.subheader("核心指标")
    chart_kpi_cards({
        "总采购支出": cost.get("总采购支出"),
        "降本总额": cost.get("降本总额"),
        "节约率": cost.get("节约率"),
        "合同合规率": spend.get("合同合规率"),
    })
    st.markdown("---")
    chart_kpi_cards({
        "OTD 准时交付率": deliv.get("准时交付率 OTD"),
        "平均交付周期": deliv.get("平均交付周期(天)"),
        "到期合同预警": risk.get(f"{CONTRACT_ALERT_DAYS}天内到期合同数"),
        "活跃供应商": risk.get("活跃供应商数"),
    })

    st.markdown("---")
    c1, c2 = st.columns([3, 2])
    with c1:
        render_fig(chart_trend(df))
    with c2:
        render_fig(chart_treemap(df))

    c3, c4 = st.columns(2)
    with c3:
        render_fig(chart_waterfall(build_saving_waterfall(df)))
    with c4:
        render_fig(chart_bullet(
            {"合同合规率": spend.get("合同合规率"),
             "受管支出占比": spend.get("受管支出占比"),
             "OTD 准时交付率": deliv.get("准时交付率 OTD")},
            targets={"合同合规率": 0.95, "受管支出占比": 0.90,
                     "OTD 准时交付率": 0.95}))

    st.subheader("明细数据")
    show = df[["po_no", "order_date", "supplier_name", "category_name",
               "material_name", "quantity", "unit_price", "line_amount",
               "requester_dept"]].drop_duplicates()
    st.dataframe(zh(show), use_container_width=True, height=320)
    export_table(show, "总览明细")


# ============================================================
# 9. 页面：成本分析
# ============================================================
def page_cost(df):
    st.title("💰 成本分析")
    if df.empty:
        empty_state()
        return

    cost = kpi_cost(df)
    chart_kpi_cards({
        "硬节约额": cost.get("硬节约额"),
        "成本规避额": cost.get("成本规避额"),
        "PPV": cost.get("PPV 采购价格差异"),
        "节约率": cost.get("节约率"),
    })
    st.markdown("---")

    c1, c2 = st.columns([3, 2])
    with c1:
        render_fig(chart_waterfall(build_saving_waterfall(df)))
    with c2:
        render_fig(chart_ppv(df))

    st.subheader("品类节约对比")
    g = df.groupby("category_name").agg(
        baseline=("baseline_price", lambda x: (x * df.loc[x.index, "quantity"]).sum()),
        actual=("line_amount", "sum"),
        hard_saving=("hard_saving", "sum"),
    ).reset_index()
    if not g.empty:
        fig = px.bar(g, x="category_name", y=["baseline", "actual"],
                     title="基准价 vs 实际采购额", barmode="group",
                     labels={"value": "金额（元）", "category_name": "",
                             "baseline": "基准价", "actual": "实际"},
                     color_discrete_sequence=[PALETTE[0], PALETTE[2]])
        render_fig(fig)

    st.subheader("节约明细")
    detail = df[["po_no", "material_name", "supplier_name", "quantity",
                 "baseline_price", "unit_price", "hard_saving", "cost_avoidance"]] \
        .dropna(subset=["hard_saving"]).drop_duplicates()
    st.dataframe(zh(detail), use_container_width=True, height=300)
    export_table(detail, "成本明细")


# ============================================================
# 10. 页面：支出分析
# ============================================================
def page_spend(df):
    st.title("💸 支出分析")
    if df.empty:
        empty_state()
        return

    spend = kpi_spend(df)
    chart_kpi_cards({
        "总采购支出": df["line_amount"].sum(),
        "受管支出占比": spend.get("受管支出占比"),
        "违规采购率": spend.get("违规采购率"),
        f"Top{TOP_N_SUPPLIER}集中度": spend.get(f"Top{TOP_N_SUPPLIER}供应商集中度"),
    })
    st.markdown("---")

    render_fig(chart_sankey(build_sankey(df)))

    c1, c2 = st.columns(2)
    with c1:
        render_fig(chart_treemap(df))
    with c2:
        g = df.groupby("supplier_name")["line_amount"].sum() \
              .sort_values(ascending=False).head(15).reset_index()
        fig = px.bar(g, x="line_amount", y="supplier_name", orientation="h",
                     title="Top 15 供应商支出",
                     labels={"line_amount": "金额（元）", "supplier_name": ""},
                     color_discrete_sequence=[PALETTE[0]])
        render_fig(fig)

    st.subheader("部门 × 品类支出矩阵")
    pv = df.pivot_table(index="requester_dept", columns="category_name",
                        values="line_amount", aggfunc="sum", fill_value=0)
    if not pv.empty:
        fig = go.Figure(go.Heatmap(z=pv.values, x=pv.columns, y=pv.index,
                                   colorscale="Blues", texttemplate="%{z:,.0f}"))
        fig.update_layout(title="部门品类支出热力图", **CHART_CFG)
        render_fig(fig)


# ============================================================
# 11. 页面：供应商绩效
# ============================================================
def page_supplier(df):
    st.title("🏭 供应商绩效")
    if df.empty:
        empty_state()
        return

    deliv = kpi_delivery(df)
    qual = kpi_quality(df)
    chart_kpi_cards({
        "OTD 准时交付率": deliv.get("准时交付率 OTD"),
        "OTIF 准时足量率": deliv.get("准时足量率 OTIF"),
        "来料不良 PPM": qual.get("来料不良 PPM"),
        "来料合格率": qual.get("来料合格率"),
    })
    st.markdown("---")

    c1, c2 = st.columns([3, 2])
    with c1:
        render_fig(chart_scatter(build_supplier_scatter(df)))
    with c2:
        render_fig(chart_radar(build_scorecard()))

    render_fig(chart_box(df))

    st.subheader("供应商记分卡")
    sc = build_scorecard()
    if sc is None:
        empty_state("暂无记分卡数据")
    else:
        latest = sc[sc["period"] == sc["period"].max()]
        st.dataframe(zh(latest[["supplier_name", "period", "otd_score", "quality_score",
                               "cost_score", "service_score", "esg_score",
                               "total_score", "grade"]]),
                     use_container_width=True, height=320)
        export_table(latest, "供应商记分卡")


# ============================================================
# 12. 页面：风险预警
# ============================================================
def page_risk(df):
    st.title("⚠️ 风险预警")
    if df.empty:
        empty_state()
        return

    risk = kpi_risk(df)
    chart_kpi_cards({
        f"{CONTRACT_ALERT_DAYS}天内到期合同": risk.get(f"{CONTRACT_ALERT_DAYS}天内到期合同数"),
        "涉及金额": risk.get("涉及金额"),
        "单一来源依赖度": risk.get("单一来源依赖度"),
        "黑名单供应商": risk.get("黑名单供应商数"),
    })
    st.markdown("---")

    c1, c2 = st.columns([2, 3])
    with c1:
        render_fig(chart_heatmap(build_contract_heatmap(df)))
    with c2:
        st.subheader("合同到期清单")
        c = build_contract_heatmap(df)
        if c is None or c.empty:
            empty_state("暂无合同数据")
        else:
            c = c[["contract_no", "supplier_name", "contract_end_date",
                   "days_left", "risk", "total_amount"]].copy()
            c["contract_end_date"] = c["contract_end_date"].dt.date

            def color_risk(v):
                return {"已到期": "color:#d62728;font-weight:bold",
                        "30天内": "color:#d62728",
                        "60天内": "color:#ff7f0e",
                        "90天内": "color:#b8860b",
                        "正常": "color:#2ca02c"}.get(v, "")
            c_disp = zh(c)
            st.dataframe(style_map(c_disp, color_risk, subset=["风险"]),
                         use_container_width=True, height=300)
            export_table(c, "合同到期清单")

    st.subheader("单一来源物料（供应中断风险）")
    ss = df.groupby("material_name").agg(
        supplier_count=("supplier_id", "nunique"),
        spend=("line_amount", "sum"),
        category=("category_name", "first"),
    ).reset_index()
    ss = ss[(ss["supplier_count"] == 1) & ss["material_name"].notna()] \
        .sort_values("spend", ascending=False)
    if ss.empty:
        st.success("✅ 无单一来源物料")
    else:
        st.dataframe(zh(ss), use_container_width=True, height=280)
        export_table(ss, "单一来源物料")


# ============================================================
# 13. 页面：数据管理
# ============================================================
TABLE_OPTIONS = {
    "category": "品类主数据",
    "supplier_master": "供应商主数据",
    "material_master": "物料主数据",
    "purchase_contract": "采购合同",
    "contract_price_list": "合同价格清单",
    "purchase_order": "采购订单头",
    "po_line_item": "采购订单行",
    "goods_receipt": "收货单",
    "quality_inspection": "质量检验",
    "invoice": "发票",
    "payment": "付款记录",
    "sourcing_event": "寻源事件",
    "supplier_scorecard": "供应商记分卡",
}

INSERT_SQL = {
    "category": "INSERT INTO category (parent_id, category_name, kraljic_quadrant) VALUES (?,?,?)",
    "supplier_master": "INSERT INTO supplier_master (supplier_code, legal_name, tax_id, bank_account, category_id, country_code, status, financial_score, esg_status) VALUES (?,?,?,?,?,?,?,?,?)",
    "material_master": "INSERT INTO material_master (material_code, material_name, category_id, uom, std_price, is_active) VALUES (?,?,?,?,?,?)",
    "purchase_contract": "INSERT INTO purchase_contract (contract_no, contract_name, supplier_id, start_date, end_date, payment_days, total_value, currency, status) VALUES (?,?,?,?,?,?,?,?,?)",
    "contract_price_list": "INSERT INTO contract_price_list (contract_id, material_id, unit_price, currency, tier_from, tier_to, valid_from, valid_to) VALUES (?,?,?,?,?,?,?,?)",
    "purchase_order": "INSERT INTO purchase_order (po_no, supplier_id, contract_id, order_date, total_amount, currency, status, is_electronic, requester_dept, created_by) VALUES (?,?,?,?,?,?,?,?,?,?)",
    "po_line_item": "INSERT INTO po_line_item (po_id, line_no, material_id, quantity, unit_price, baseline_price, market_price, tax_rate, promised_date, line_amount) VALUES (?,?,?,?,?,?,?,?,?,?)",
    "goods_receipt": "INSERT INTO goods_receipt (gr_no, po_id, po_line_id, received_qty, receipt_date, warehouse, diff_flag) VALUES (?,?,?,?,?,?,?)",
    "quality_inspection": "INSERT INTO quality_inspection (gr_id, sample_qty, rejected_qty, result, defect_type, inspection_date) VALUES (?,?,?,?,?,?)",
    "invoice": "INSERT INTO invoice (invoice_no, po_id, supplier_id, invoice_amount, tax_amount, invoice_date, payment_due_date, match_status, touchless_flag, exception_reason) VALUES (?,?,?,?,?,?,?,?,?,?)",
    "payment": "INSERT INTO payment (payment_no, invoice_id, payment_date, paid_amount, discount_taken, discount_available, payment_method) VALUES (?,?,?,?,?,?,?)",
    "sourcing_event": "INSERT INTO sourcing_event (event_no, event_name, category_id, start_date, award_date, target_saving, realized_saving, identified_saving, status, sourcing_type) VALUES (?,?,?,?,?,?,?,?,?,?)",
    "supplier_scorecard": "INSERT OR IGNORE INTO supplier_scorecard (supplier_id, period, otd_score, quality_score, cost_score, service_score, esg_score, total_score, grade) VALUES (?,?,?,?,?,?,?,?,?)",
}
# ============================================================
# 上传模板定义：字段顺序 / 必填标记 / 类型 / 说明 / 示例
# 顺序即 Excel 列顺序，与 INSERT_SQL 严格一致
# ============================================================
TEMPLATE_DEF = {
    "category": {
        "file_name": "模板_品类主数据",
        "fields": [
            ("parent_id",        "选填", "整数",   "上级品类ID，顶级品类留空", ""),
            ("category_name",    "必填", "文本",   "品类名称，不可重复", "原材料"),
            ("kraljic_quadrant", "选填", "文本",   "Kraljic象限：杠杆/常规/瓶颈/非关键", "杠杆"),
        ],
    },
    "supplier_master": {
        "file_name": "模板_供应商主数据",
        "fields": [
            ("supplier_code",   "必填", "文本", "供应商编码，全局唯一", "SUP0001"),
            ("legal_name",      "必填", "文本", "供应商法定全称", "华东钢铁集团"),
            ("tax_id",          "选填", "文本", "纳税人识别号", "91310000123456789X"),
            ("bank_account",    "选填", "文本", "银行账号", "6222021234567890"),
            ("category_id",     "选填", "整数", "主品类ID，须存在于 category 表", "1"),
            ("country_code",    "选填", "文本", "国家代码，默认 CN", "CN"),
            ("status",          "选填", "整数", "状态：0=停用 1=活跃 2=黑名单", "1"),
            ("financial_score", "选填", "小数", "财务健康分 0-100", "85.5"),
            ("esg_status",      "选填", "整数", "ESG认证：0=无 1=有", "1"),
        ],
    },
    "material_master": {
        "file_name": "模板_物料主数据",
        "fields": [
            ("material_code", "必填", "文本", "物料编码，全局唯一", "MAT0001"),
            ("material_name", "必填", "文本", "物料名称", "冷轧钢板"),
            ("category_id",   "必填", "整数", "所属品类ID，须存在于 category 表", "1"),
            ("uom",           "必填", "文本", "计量单位", "吨"),
            ("std_price",     "选填", "小数", "标准价/基准价", "4500"),
            ("is_active",     "选填", "整数", "是否启用：0=否 1=是", "1"),
        ],
    },
    "purchase_contract": {
        "file_name": "模板_采购合同",
        "fields": [
            ("contract_no",   "必填", "文本", "合同编号，全局唯一", "CT0001"),
            ("contract_name", "选填", "文本", "合同名称", "2026年度钢材框架协议"),
            ("supplier_id",   "必填", "整数", "供应商ID，须存在于 supplier_master 表", "1"),
            ("start_date",    "必填", "日期", "开始日期，格式 YYYY-MM-DD", "2026-01-01"),
            ("end_date",      "必填", "日期", "结束日期，须晚于开始日期", "2026-12-31"),
            ("payment_days",  "选填", "整数", "账期天数", "30"),
            ("total_value",   "选填", "小数", "合同总金额", "1000000"),
            ("currency",      "选填", "文本", "币种，默认 CNY", "CNY"),
            ("status",        "选填", "整数", "状态：0=草稿 1=生效 2=到期 3=终止", "1"),
        ],
    },
    "contract_price_list": {
        "file_name": "模板_合同价格清单",
        "fields": [
            ("contract_id", "必填", "整数", "合同ID，须存在于 purchase_contract 表", "1"),
            ("material_id", "必填", "整数", "物料ID，须存在于 material_master 表", "1"),
            ("unit_price",  "必填", "小数", "合同单价", "4400"),
            ("currency",    "选填", "文本", "币种，默认 CNY", "CNY"),
            ("tier_from",   "选填", "小数", "阶梯起始数量", "0"),
            ("tier_to",     "选填", "小数", "阶梯截止数量，无上限留空", "100"),
            ("valid_from",  "选填", "日期", "价格生效日 YYYY-MM-DD", "2026-01-01"),
            ("valid_to",    "选填", "日期", "价格失效日 YYYY-MM-DD", "2026-12-31"),
        ],
    },
    "purchase_order": {
        "file_name": "模板_采购订单头",
        "fields": [
            ("po_no",          "必填", "文本", "订单号，全局唯一", "PO00001"),
            ("supplier_id",    "必填", "整数", "供应商ID，须存在于 supplier_master 表", "1"),
            ("contract_id",    "选填", "整数", "关联合同ID，留空视为非受管支出", "1"),
            ("order_date",     "必填", "日期", "下单日期 YYYY-MM-DD", "2026-03-01"),
            ("total_amount",   "必填", "小数", "订单总额（不含税）", "44000"),
            ("currency",       "必填", "文本", "币种，默认 CNY", "CNY"),
            ("status",         "必填", "整数", "状态：0草稿 1已提交 2已审批 3已到货 4已关闭 9已取消", "4"),
            ("is_electronic",  "选填", "整数", "是否电子订单：0=否 1=是", "1"),
            ("requester_dept", "选填", "文本", "需求部门", "生产部"),
            ("created_by",     "选填", "文本", "创建人", "张三"),
        ],
    },
    "po_line_item": {
        "file_name": "模板_采购订单行",
        "fields": [
            ("po_id",          "必填", "整数", "订单头ID，须存在于 purchase_order 表", "1"),
            ("line_no",        "选填", "整数", "行号，默认1", "1"),
            ("material_id",    "必填", "整数", "物料ID，须存在于 material_master 表", "1"),
            ("quantity",       "必填", "小数", "采购数量，必须大于0", "10"),
            ("unit_price",     "必填", "小数", "采购单价，必须大于0", "4400"),
            ("baseline_price", "选填", "小数", "基准价（用于计算节约额）", "4500"),
            ("market_price",   "选填", "小数", "市场价（用于计算成本规避）", "4600"),
            ("tax_rate",       "选填", "小数", "税率，如 0.13", "0.13"),
            ("promised_date",  "选填", "日期", "承诺到货日 YYYY-MM-DD", "2026-03-15"),
            ("line_amount",    "选填", "小数", "行金额，留空则=数量×单价", "44000"),
        ],
    },
    "goods_receipt": {
        "file_name": "模板_收货单",
        "fields": [
            ("gr_no",        "选填", "文本", "收货单号，留空自动生成", "GR00001"),
            ("po_id",        "必填", "整数", "订单头ID，须存在于 purchase_order 表", "1"),
            ("po_line_id",   "必填", "整数", "订单行ID，须存在于 po_line_item 表", "1"),
            ("received_qty", "必填", "小数", "实收数量", "10"),
            ("receipt_date", "必填", "日期时间", "收货时间 YYYY-MM-DD HH:MM:SS", "2026-03-15 09:30:00"),
            ("warehouse",    "选填", "文本", "入库仓库", "主仓"),
            ("diff_flag",    "选填", "文本", "差异标记：正常/差异", "正常"),
        ],
    },
    "quality_inspection": {
        "file_name": "模板_质量检验",
        "fields": [
            ("gr_id",           "必填", "整数", "收货单ID，须存在于 goods_receipt 表", "1"),
            ("sample_qty",      "选填", "小数", "送检数量", "10"),
            ("rejected_qty",    "选填", "小数", "拒收/不良数量", "0"),
            ("result",          "选填", "整数", "判定：0=不合格 1=合格", "1"),
            ("defect_type",     "选填", "文本", "不良类型", "尺寸偏差"),
            ("inspection_date", "选填", "日期时间", "检验时间，留空取当前时间", "2026-03-16 10:00:00"),
        ],
    },
    "invoice": {
        "file_name": "模板_发票",
        "fields": [
            ("invoice_no",       "必填", "文本", "发票号，全局唯一", "INV000001"),
            ("po_id",            "必填", "整数", "订单头ID，须存在于 purchase_order 表", "1"),
            ("supplier_id",      "必填", "整数", "供应商ID，须存在于 supplier_master 表", "1"),
            ("invoice_amount",   "必填", "小数", "发票金额（不含税）", "44000"),
            ("tax_amount",       "选填", "小数", "税额", "5720"),
            ("invoice_date",     "选填", "日期", "开票日期 YYYY-MM-DD", "2026-03-20"),
            ("payment_due_date", "选填", "日期", "到期付款日 YYYY-MM-DD", "2026-04-19"),
            ("match_status",     "选填", "文本", "匹配状态：匹配/价格差异/数量差异/未匹配", "匹配"),
            ("touchless_flag",   "选填", "整数", "是否免触碰：0=否 1=是", "1"),
            ("exception_reason", "选填", "文本", "异常原因", ""),
        ],
    },
    "payment": {
        "file_name": "模板_付款记录",
        "fields": [
            ("payment_no",        "选填", "文本", "付款单号，留空自动生成", "PAY000001"),
            ("invoice_id",        "必填", "整数", "发票ID，须存在于 invoice 表", "1"),
            ("payment_date",      "选填", "日期", "付款日期 YYYY-MM-DD", "2026-04-18"),
            ("paid_amount",       "必填", "小数", "实付金额", "43120"),
            ("discount_taken",    "选填", "小数", "已享现金折扣", "880"),
            ("discount_available","选填", "小数", "可用现金折扣", "880"),
            ("payment_method",    "选填", "文本", "付款方式：银行转账/银行承兑/商业承兑/信用证", "银行转账"),
        ],
    },
    "sourcing_event": {
        "file_name": "模板_寻源事件",
        "fields": [
            ("event_no",          "必填", "文本", "寻源项目编号，全局唯一", "SE0001"),
            ("event_name",        "选填", "文本", "项目名称", "2026年钢材年度寻源"),
            ("category_id",       "选填", "整数", "品类ID，须存在于 category 表", "1"),
            ("start_date",        "选填", "日期", "启动日期 YYYY-MM-DD", "2026-01-10"),
            ("award_date",        "选填", "日期", "定标日期 YYYY-MM-DD", "2026-02-10"),
            ("target_saving",     "选填", "小数", "目标节约额", "100000"),
            ("realized_saving",   "选填", "小数", "已实现节约额", "85000"),
            ("identified_saving", "选填", "小数", "已识别节约额", "90000"),
            ("status",            "选填", "整数", "状态：0=进行中 1=已完成", "1"),
            ("sourcing_type",     "选填", "文本", "寻源方式：RFQ/Tender/Direct", "Tender"),
        ],
    },
    "supplier_scorecard": {
        "file_name": "模板_供应商记分卡",
        "fields": [
            ("supplier_id",   "必填", "整数", "供应商ID，须存在于 supplier_master 表", "1"),
            ("period",        "必填", "文本", "考核期间，格式 YYYY-MM，同一供应商同期间不可重复", "2026-03"),
            ("otd_score",     "选填", "小数", "交付得分 0-100", "92"),
            ("quality_score", "选填", "小数", "质量得分 0-100", "95"),
            ("cost_score",    "选填", "小数", "成本得分 0-100", "80"),
            ("service_score", "选填", "小数", "服务得分 0-100", "88"),
            ("esg_score",     "选填", "小数", "ESG得分 0-100", "75"),
            ("total_score",   "选填", "小数", "综合得分（加权）", "88.6"),
            ("grade",         "选填", "文本", "等级：A/B/C/D", "B"),
        ],
    },
}


def build_template_bytes(table_name):
    """
    生成带说明的标准上传模板（Excel）
    含 3 个 Sheet：① 数据填写区 ② 字段说明 ③ 填写须知
    """
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    conf = TEMPLATE_DEF[table_name]
    fields = conf["fields"]

    # ---------- Sheet1：数据填写区 ----------
    df_data = pd.DataFrame(columns=[f[0] for f in fields])
    # 放一行示例值，方便用户理解格式
    example_row = {f[0]: f[4] for f in fields}
    df_data = pd.concat([df_data, pd.DataFrame([example_row])], ignore_index=True)

    # ---------- Sheet2：字段说明 ----------
    df_doc = pd.DataFrame([
        {
            "序号": i + 1,
            "字段名": f[0],
            "必填/选填": f[1],
            "数据类型": f[2],
            "填写说明": f[3],
            "示例值": f[4],
        }
        for i, f in enumerate(fields)
    ])

    # ---------- Sheet3：填写须知 ----------
    required_cnt = sum(1 for f in fields if f[1] == "必填")
    notes = [
        ["采购数据分析平台 - 数据上传模板"],
        [f"目标表：{table_name}（{TABLE_OPTIONS[table_name]}）"],
        [f"生成时间：{datetime.now():%Y-%m-%d %H:%M}"],
        [""],
        ["【填写规则】"],
        [f"1. 请勿修改、删除或调整「数据填写区」的列顺序，共 {len(fields)} 列，其中必填 {required_cnt} 列"],
        ["2. 必填字段留空将被校验拦截，无法入库"],
        ["3. 日期统一使用 YYYY-MM-DD 格式，日期时间使用 YYYY-MM-DD HH:MM:SS"],
        ["4. 数值字段请勿填写千分位逗号、货币符号或文字单位"],
        ["5. 标注为「唯一」的字段（如编码、单号）在系统内不可重复"],
        ["6. 外键字段（如 supplier_id / po_id）必须是系统中已存在的主键值"],
        ["7. 第 2 行为示例数据，正式上传前请删除或替换为真实数据"],
        [""],
        ["【导入流程】"],
        ["选择目标表 → 上传本文件 → 系统自动校验 → 查看错误报告 → 确认入库"],
        [""],
        ["【常见打回原因】"],
        ["· 必填字段为空"],
        ["· 日期格式错误（如 2026/3/1、2026年3月1日 均不识别）"],
        ["· 唯一字段重复（含文件内部重复与系统已有数据重复）"],
        ["· 外键 ID 在引用表中不存在（需先导入主数据表）"],
        ["· 数量/单价填写为 0 或负数"],
    ]
    df_note = pd.DataFrame(notes, columns=["说明"])

    # ---------- 写入 Excel 并设置样式 ----------
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_data.to_excel(writer, index=False, sheet_name="数据填写区")
        df_doc.to_excel(writer, index=False, sheet_name="字段说明")
        df_note.to_excel(writer, index=False, sheet_name="填写须知")

        wb = writer.book

        # --- 样式定义 ---
        thin = Side(style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        head_fill_req = PatternFill("solid", fgColor="FFC7CE")   # 必填：浅红
        head_fill_opt = PatternFill("solid", fgColor="DDEBF7")   # 选填：浅蓝
        head_font = Font(bold=True, size=11)
        center = Alignment(horizontal="center", vertical="center")

        # --- Sheet1 表头着色 ---
        ws1 = writer.sheets["数据填写区"]
        for col_idx, f in enumerate(fields, start=1):
            cell = ws1.cell(row=1, column=col_idx)
            cell.font = head_font
            cell.alignment = center
            cell.border = border
            cell.fill = head_fill_req if f[1] == "必填" else head_fill_opt
            # 表头追加必填标记
            cell.value = f"{f[0]}（{'必填' if f[1] == '必填' else '选填'}）"
            # 列宽自适应
            ws1.column_dimensions[get_column_letter(col_idx)].width = \
                max(14, len(str(f[0])) + 10)
        # 示例行灰字
        for col_idx in range(1, len(fields) + 1):
            c = ws1.cell(row=2, column=col_idx)
            c.font = Font(color="808080", italic=True)
            c.border = border
        ws1.freeze_panes = "A2"

        # --- Sheet2 字段说明 ---
        ws2 = writer.sheets["字段说明"]
        for col_idx in range(1, 7):
            cell = ws2.cell(row=1, column=col_idx)
            cell.font = head_font
            cell.fill = PatternFill("solid", fgColor="4472C4")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = center
            cell.border = border
        widths2 = [6, 20, 12, 12, 50, 22]
        for i, w in enumerate(widths2, start=1):
            ws2.column_dimensions[get_column_letter(i)].width = w
        for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row, max_col=6):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            # 必填行标红
            if ws2.cell(row=row[0].row, column=3).value == "必填":
                ws2.cell(row=row[0].row, column=3).font = Font(color="C00000", bold=True)
        ws2.freeze_panes = "A2"

        # --- Sheet3 填写须知 ---
        ws3 = writer.sheets["填写须知"]
        ws3.column_dimensions["A"].width = 90
        ws3["A1"].font = Font(bold=True, size=14, color="1F4E79")
        for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row, max_col=1):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if cell.value and str(cell.value).startswith("【"):
                    cell.font = Font(bold=True, size=11, color="C00000")

    buf.seek(0)
    return buf.getvalue()

def page_data():
    st.title("🗂️ 数据管理")

    st.subheader("📥 下载标准模板")
    st.caption("上传前请先下载对应表的模板，按模板格式填写后再上传，可避免校验打回")

    dl_cols = st.columns(4)
    for i, (tbl, label) in enumerate(TABLE_OPTIONS.items()):
        with dl_cols[i % 4]:
            if tbl in TEMPLATE_DEF:
                tpl_bytes = build_template_bytes(tbl)
                st.download_button(
                    label=f"⬇️ {label}",
                    data=tpl_bytes,
                    file_name=f"{TEMPLATE_DEF[tbl]['file_name']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

    st.markdown("---")
    st.subheader("📤 数据上传")
    c1, c2 = st.columns([2, 3])
    with c1:
        target_table = st.selectbox(
            "选择目标表", list(TABLE_OPTIONS.keys()),
            format_func=lambda x: f"{TABLE_OPTIONS[x]} ({x})")
        mode = st.radio("导入模式", ["追加", "覆盖"], horizontal=True)
        uploaded = st.file_uploader(
            "上传 Excel / CSV", type=["xlsx", "csv"],
            help=f"单文件不超过 {MAX_UPLOAD_MB}MB，请使用上方下载的模板填写")
    with c2:
        st.markdown("**导入流程**")
        st.markdown("1. 下载对应表的模板 → 2. 按模板填写 → 3. 上传文件 → 4. 自动校验 → 5. 确认入库")
        st.markdown("**校验项**：必填 / 类型 / 唯一 / 外键 / 业务规则")
        if target_table in TEMPLATE_DEF:
            req = [f[0] for f in TEMPLATE_DEF[target_table]["fields"] if f[1] == "必填"]
            st.info(f"**{TABLE_OPTIONS[target_table]}** 必填字段：`{'`、`'.join(req)}`")

    if uploaded is not None:
        try:
            if uploaded.name.endswith(".csv"):
                raw = pd.read_csv(uploaded)
            else:
                raw = pd.read_excel(uploaded)
        except Exception as e:
            st.error(f"❌ 文件解析失败：{e}")
            return

        st.markdown(f"**文件行数**：{len(raw)}  **列数**：{len(raw.columns)}")
        with st.expander("👀 数据预览（前 10 行）", expanded=True):
            st.dataframe(raw.head(PREVIEW_ROWS), use_container_width=True)

        errors_df, warnings, cleaned = validate_upload(raw, target_table)

        for w in warnings:
            st.warning(f"⚠️ {w}")

        if not errors_df.empty:
            st.error(f"❌ 发现 {len(errors_df)} 处错误，已阻止入库")
            st.dataframe(errors_df, use_container_width=True, height=280)
            export_table(errors_df, "校验错误")
            return

        st.success("✅ 校验通过，无异常")

        if st.button("✅ 确认入库", type="primary"):
            try:
                if mode == "覆盖":
                    execute_sql(f"DELETE FROM {target_table}")
                cols = list(cleaned.columns)
                sql = INSERT_SQL[target_table]
                rows = [tuple(None if pd.isna(v) else v for v in rec)
                        for rec in cleaned.values.tolist()]
                execute_many(sql, rows)
                st.cache_data.clear()
                st.success(f"✅ 成功导入 {len(rows)} 行到 {target_table}")
                st.rerun()
            except Exception as e:
                st.error(f"❌ 入库失败：{e}")

    st.markdown("---")
    st.subheader("📋 当前数据状态")
    cols = st.columns(4)
    for i, (tbl, label) in enumerate(TABLE_OPTIONS.items()):
        with cols[i % 4]:
            cnt = table_count(tbl)
            st.metric(label, f"{cnt:,}" if cnt else "空",
                      delta=None if cnt else "待导入")

    st.markdown("---")
    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("🎲 生成模拟数据", use_container_width=True):
            with st.spinner("正在生成模拟数据..."):
                generate_mock_data()
            st.success("✅ 模拟数据生成完成")
            st.rerun()
    with c2:
        if st.button("🔄 重建表结构", use_container_width=True):
            init_db()
            st.success("✅ 表结构已重建")
    with c3:
        if st.button("🗑️ 清空所有数据", type="secondary", use_container_width=True):
            reset_db()
            st.cache_data.clear()
            st.warning("⚠️ 所有数据已清空")
            st.rerun()

    st.markdown("---")
    st.subheader("🔍 数据浏览")
    view_tbl = st.selectbox("选择要查看的表", list(TABLE_OPTIONS.keys()), key="view_tbl")
    df_view = query_df(f"SELECT * FROM {view_tbl} LIMIT 500")
    st.dataframe(zh(df_view), use_container_width=True, height=300)
    st.caption(f"仅显示前 500 行，共 {table_count(view_tbl):,} 行")


# ============================================================
# 14. 主程序
# ============================================================
def main():
    init_db()

    with st.sidebar:
        st.title("📊 采购分析平台")
        st.caption(f"数据更新时间：{datetime.now():%Y-%m-%d %H:%M}")
        st.markdown("---")
        page = st.radio("导航", [
            "总览看板", "成本分析", "支出分析",
            "供应商绩效", "风险预警", "数据管理"], label_visibility="collapsed")
        st.markdown("---")
        st.caption(f"数据库：`{DB_FILE.name}`")
        st.caption(f"总 PO 数：{table_count('purchase_order'):,}")

    df = get_base_data()

    if page != "数据管理" and not df.empty:
        with st.sidebar:
            st.markdown("#### 🔎 全局筛选")
        df = apply_filters(df)

    if page == "总览看板":
        page_overview(df)
    elif page == "成本分析":
        page_cost(df)
    elif page == "支出分析":
        page_spend(df)
    elif page == "供应商绩效":
        page_supplier(df)
    elif page == "风险预警":
        page_risk(df)
    else:
        page_data()


if __name__ == "__main__":
    main()