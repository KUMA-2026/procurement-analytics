"""
原生 sqlite3 封装
提供：连接上下文管理器 / 建表 / DataFrame 查询 / 批量写入
"""

import sqlite3
from contextlib import contextmanager
from typing import List, Dict, Any, Optional

import pandas as pd

from config import DB_FILE


# ============================================================
# 连接管理
# ============================================================
@contextmanager
def get_conn():
    """
    数据库连接上下文管理器
    - 自动 commit / rollback / close
    - 开启外键约束
    - 返回行工厂为 Row（可按列名取值）
    """
    conn = sqlite3.connect(DB_FILE, check_same_thread=False, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA synchronous = NORMAL")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ============================================================
# 查询工具
# ============================================================
def query_df(sql: str, params: Optional[tuple] = None) -> pd.DataFrame:
    """执行查询，直接返回 DataFrame（KPI 计算的主力入口）"""
    with get_conn() as conn:
        return pd.read_sql_query(sql, conn, params=params or ())


def query_one(sql: str, params: Optional[tuple] = None) -> Optional[Dict[str, Any]]:
    """查询单行，返回 dict 或 None"""
    with get_conn() as conn:
        cur = conn.execute(sql, params or ())
        row = cur.fetchone()
        return dict(row) if row else None


def query_scalar(sql: str, params: Optional[tuple] = None) -> Any:
    """查询单个值（如 COUNT / SUM）"""
    with get_conn() as conn:
        cur = conn.execute(sql, params or ())
        row = cur.fetchone()
        return row[0] if row else None


def execute_sql(sql: str, params: Optional[tuple] = None):
    """执行单条写操作"""
    with get_conn() as conn:
        conn.execute(sql, params or ())


def execute_many(sql: str, rows: List[tuple]):
    """批量写操作"""
    with get_conn() as conn:
        conn.executemany(sql, rows)


def table_exists(table_name: str) -> bool:
    """判断表是否存在"""
    sql = "SELECT name FROM sqlite_master WHERE type='table' AND name=?"
    return query_scalar(sql, (table_name,)) is not None


def get_table_row_count(table_name: str) -> int:
    """获取表行数（表不存在返回 0）"""
    if not table_exists(table_name):
        return 0
    return query_scalar(f"SELECT COUNT(*) FROM {table_name}") or 0


# ============================================================
# 建表 DDL
# ============================================================
DDL_STATEMENTS = [
    # ---------- T01 品类 ----------
    """
    CREATE TABLE IF NOT EXISTS category (
        category_id      INTEGER PRIMARY KEY AUTOINCREMENT,
        parent_id        INTEGER,
        category_name    TEXT NOT NULL,
        kraljic_quadrant TEXT,
        FOREIGN KEY (parent_id) REFERENCES category(category_id)
    )
    """,

    # ---------- T02 供应商 ----------
    """
    CREATE TABLE IF NOT EXISTS supplier_master (
        supplier_id     INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_code   TEXT NOT NULL UNIQUE,
        legal_name      TEXT NOT NULL,
        tax_id          TEXT,
        bank_account    TEXT,
        category_id     INTEGER,
        country_code    TEXT DEFAULT 'CN',
        status          INTEGER NOT NULL DEFAULT 1,
        financial_score REAL,
        esg_status      INTEGER,
        created_at      TEXT DEFAULT (datetime('now','localtime')),
        FOREIGN KEY (category_id) REFERENCES category(category_id)
    )
    """,

    # ---------- T03 物料 ----------
    """
    CREATE TABLE IF NOT EXISTS material_master (
        material_id   INTEGER PRIMARY KEY AUTOINCREMENT,
        material_code TEXT NOT NULL UNIQUE,
        material_name TEXT NOT NULL,
        category_id   INTEGER,
        uom           TEXT NOT NULL DEFAULT 'PCS',
        std_price     REAL,
        is_active     INTEGER DEFAULT 1,
        FOREIGN KEY (category_id) REFERENCES category(category_id)
    )
    """,

    # ---------- T04 合同 ----------
    """
    CREATE TABLE IF NOT EXISTS purchase_contract (
        contract_id   INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_no   TEXT NOT NULL UNIQUE,
        contract_name TEXT,
        supplier_id   INTEGER NOT NULL,
        start_date    TEXT NOT NULL,
        end_date      TEXT NOT NULL,
        payment_days  INTEGER DEFAULT 30,
        total_value   REAL DEFAULT 0,
        currency      TEXT DEFAULT 'CNY',
        status        INTEGER DEFAULT 0,
        created_at    TEXT DEFAULT (datetime('now','localtime')),
        FOREIGN KEY (supplier_id) REFERENCES supplier_master(supplier_id)
    )
    """,

    # ---------- T05 合同价格清单 ----------
    """
    CREATE TABLE IF NOT EXISTS contract_price_list (
        price_list_id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_id   INTEGER NOT NULL,
        material_id   INTEGER NOT NULL,
        unit_price    REAL NOT NULL,
        currency      TEXT DEFAULT 'CNY',
        tier_from     REAL DEFAULT 0,
        tier_to       REAL,
        valid_from    TEXT,
        valid_to      TEXT,
        FOREIGN KEY (contract_id) REFERENCES purchase_contract(contract_id),
        FOREIGN KEY (material_id) REFERENCES material_master(material_id)
    )
    """,

    # ---------- T06 采购订单头 ----------
    """
    CREATE TABLE IF NOT EXISTS purchase_order (
        po_id          INTEGER PRIMARY KEY AUTOINCREMENT,
        po_no          TEXT NOT NULL UNIQUE,
        supplier_id    INTEGER NOT NULL,
        contract_id    INTEGER,
        order_date     TEXT NOT NULL,
        total_amount   REAL NOT NULL DEFAULT 0,
        currency       TEXT NOT NULL DEFAULT 'CNY',
        status         INTEGER NOT NULL DEFAULT 0,
        is_electronic  INTEGER DEFAULT 0,
        requester_dept TEXT,
        created_by     TEXT,
        created_at     TEXT DEFAULT (datetime('now','localtime')),
        FOREIGN KEY (supplier_id) REFERENCES supplier_master(supplier_id),
        FOREIGN KEY (contract_id) REFERENCES purchase_contract(contract_id)
    )
    """,

    # ---------- T07 采购订单行 ----------
    """
    CREATE TABLE IF NOT EXISTS po_line_item (
        po_line_id     INTEGER PRIMARY KEY AUTOINCREMENT,
        po_id          INTEGER NOT NULL,
        line_no        INTEGER DEFAULT 1,
        material_id    INTEGER NOT NULL,
        quantity       REAL NOT NULL,
        unit_price     REAL NOT NULL,
        baseline_price REAL,
        market_price   REAL,
        tax_rate       REAL DEFAULT 0.13,
        promised_date  TEXT,
        line_amount    REAL,
        FOREIGN KEY (po_id) REFERENCES purchase_order(po_id),
        FOREIGN KEY (material_id) REFERENCES material_master(material_id)
    )
    """,

    # ---------- T08 收货单 ----------
    """
    CREATE TABLE IF NOT EXISTS goods_receipt (
        gr_id        INTEGER PRIMARY KEY AUTOINCREMENT,
        gr_no        TEXT UNIQUE,
        po_id        INTEGER NOT NULL,
        po_line_id   INTEGER NOT NULL,
        received_qty REAL NOT NULL,
        receipt_date TEXT NOT NULL,
        warehouse    TEXT,
        diff_flag    TEXT,
        FOREIGN KEY (po_id) REFERENCES purchase_order(po_id),
        FOREIGN KEY (po_line_id) REFERENCES po_line_item(po_line_id)
    )
    """,

    # ---------- T09 质量检验 ----------
    """
    CREATE TABLE IF NOT EXISTS quality_inspection (
        inspection_id   INTEGER PRIMARY KEY AUTOINCREMENT,
        gr_id           INTEGER NOT NULL,
        sample_qty      REAL,
        rejected_qty    REAL DEFAULT 0,
        result          INTEGER,
        defect_type     TEXT,
        inspection_date TEXT DEFAULT (datetime('now','localtime')),
        FOREIGN KEY (gr_id) REFERENCES goods_receipt(gr_id)
    )
    """,

    # ---------- T10 发票 ----------
    """
    CREATE TABLE IF NOT EXISTS invoice (
        invoice_id       INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_no       TEXT NOT NULL UNIQUE,
        po_id            INTEGER NOT NULL,
        supplier_id      INTEGER NOT NULL,
        invoice_amount   REAL NOT NULL,
        tax_amount       REAL DEFAULT 0,
        invoice_date     TEXT,
        payment_due_date TEXT,
        match_status     TEXT,
        touchless_flag   INTEGER DEFAULT 0,
        exception_reason TEXT,
        created_at       TEXT DEFAULT (datetime('now','localtime')),
        FOREIGN KEY (po_id) REFERENCES purchase_order(po_id),
        FOREIGN KEY (supplier_id) REFERENCES supplier_master(supplier_id)
    )
    """,

    # ---------- T11 付款 ----------
    """
    CREATE TABLE IF NOT EXISTS payment (
        payment_id        INTEGER PRIMARY KEY AUTOINCREMENT,
        payment_no        TEXT UNIQUE,
        invoice_id        INTEGER NOT NULL,
        payment_date      TEXT,
        paid_amount       REAL,
        discount_taken    REAL DEFAULT 0,
        discount_available REAL DEFAULT 0,
        payment_method    TEXT,
        FOREIGN KEY (invoice_id) REFERENCES invoice(invoice_id)
    )
    """,

    # ---------- T12 寻源事件 ----------
    """
    CREATE TABLE IF NOT EXISTS sourcing_event (
        event_id          INTEGER PRIMARY KEY AUTOINCREMENT,
        event_no          TEXT NOT NULL UNIQUE,
        event_name        TEXT,
        category_id       INTEGER,
        start_date        TEXT,
        award_date        TEXT,
        target_saving     REAL DEFAULT 0,
        realized_saving   REAL DEFAULT 0,
        identified_saving REAL DEFAULT 0,
        status            INTEGER DEFAULT 0,
        sourcing_type     TEXT,
        FOREIGN KEY (category_id) REFERENCES category(category_id)
    )
    """,

    # ---------- T13 供应商记分卡 ----------
    """
    CREATE TABLE IF NOT EXISTS supplier_scorecard (
        scorecard_id  INTEGER PRIMARY KEY AUTOINCREMENT,
        supplier_id   INTEGER NOT NULL,
        period        TEXT NOT NULL,
        otd_score     REAL,
        quality_score REAL,
        cost_score    REAL,
        service_score REAL,
        esg_score     REAL,
        total_score   REAL,
        grade         TEXT,
        UNIQUE (supplier_id, period),
        FOREIGN KEY (supplier_id) REFERENCES supplier_master(supplier_id)
    )
    """,
]

# 索引（提升 KPI 聚合查询性能）
INDEX_STATEMENTS = [
    "CREATE INDEX IF NOT EXISTS idx_po_supplier   ON purchase_order(supplier_id)",
    "CREATE INDEX IF NOT EXISTS idx_po_date       ON purchase_order(order_date)",
    "CREATE INDEX IF NOT EXISTS idx_po_status     ON purchase_order(status)",
    "CREATE INDEX IF NOT EXISTS idx_po_dept       ON purchase_order(requester_dept)",
    "CREATE INDEX IF NOT EXISTS idx_line_po       ON po_line_item(po_id)",
    "CREATE INDEX IF NOT EXISTS idx_line_material ON po_line_item(material_id)",
    "CREATE INDEX IF NOT EXISTS idx_gr_po_line    ON goods_receipt(po_line_id)",
    "CREATE INDEX IF NOT EXISTS idx_gr_date       ON goods_receipt(receipt_date)",
    "CREATE INDEX IF NOT EXISTS idx_contract_end  ON purchase_contract(end_date)",
    "CREATE INDEX IF NOT EXISTS idx_invoice_po    ON invoice(po_id)",
    "CREATE INDEX IF NOT EXISTS idx_inspection_gr ON quality_inspection(gr_id)",
]


def init_db():
    """初始化数据库：建表 + 建索引（幂等，可重复执行）"""
    with get_conn() as conn:
        for ddl in DDL_STATEMENTS:
            conn.execute(ddl)
        for idx in INDEX_STATEMENTS:
            conn.execute(idx)
    print(f"✅ 数据库初始化完成 → {DB_FILE}")


def reset_db():
    """清空所有业务数据并重建表结构（危险操作，仅开发/演示用）"""
    tables = [
        "supplier_scorecard", "payment", "invoice", "quality_inspection",
        "goods_receipt", "po_line_item", "purchase_order", "contract_price_list",
        "purchase_contract", "material_master", "supplier_master",
        "sourcing_event", "category",
    ]
    with get_conn() as conn:
        for t in tables:
            conn.execute(f"DROP TABLE IF EXISTS {t}")
    init_db()
    print("⚠️  数据库已重置")


if __name__ == "__main__":
    init_db()