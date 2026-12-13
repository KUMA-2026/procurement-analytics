"""
全局配置 —— 所有固定参数集中于此
路径使用 pathlib 动态计算，换机器无需修改
"""

from pathlib import Path

# ===================== 基础路径 =====================
BASE_DIR = Path(__file__).resolve().parent

DB_DIR = BASE_DIR / "db"
DATA_DIR = BASE_DIR / "data"
TEMPLATE_DIR = BASE_DIR / "templates"
EXPORT_DIR = BASE_DIR / "exports"

# 自动建目录
for _d in (DB_DIR, DATA_DIR, TEMPLATE_DIR, EXPORT_DIR):
    _d.mkdir(parents=True, exist_ok=True)

# ===================== 数据库 =====================
DB_FILE = DB_DIR / "procurement.db"

# ===================== 上传限制 =====================
MAX_UPLOAD_MB = 50
ALLOWED_EXT = {".xlsx", ".csv"}
PREVIEW_ROWS = 10

# ===================== 业务参数 =====================
CONTRACT_ALERT_DAYS = 60      # 合同到期预警天数
TOP_N_SUPPLIER = 5            # 供应商集中度 TopN
COST_OF_CAPITAL = 0.06        # 资金成本率
BASE_CURRENCY = "CNY"
KPI_CACHE_TTL = 900           # 缓存 15 分钟

# ===================== 状态映射 =====================
PO_STATUS = {0: "草稿", 1: "已提交", 2: "已审批", 3: "已到货", 4: "已关闭", 9: "已取消"}
CONTRACT_STATUS = {0: "草稿", 1: "生效", 2: "到期", 3: "终止"}
SUPPLIER_STATUS = {0: "停用", 1: "活跃", 2: "黑名单"}

# ===================== 配色 =====================
COLOR = {
    "primary": "#1f77b4",
    "success": "#2ca02c",
    "warning": "#ff7f0e",
    "danger": "#d62728",
    "gray": "#7f7f7f",
}
PALETTE = ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728",
           "#9467bd", "#8c564b", "#e377c2", "#7f7f7f"]