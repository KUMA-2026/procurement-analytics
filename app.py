# -*- coding: utf-8 -*-
"""
销售分析看板 - 完整版
模块：销售漏斗 / 归因模型 / 成本支出 / 风险分析 / 维度贡献
数据输入：Excel 上传（含 9 个 Sheet），未上传时使用内置模拟数据
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
import io
import random
import numpy as np

# ==================== 页面配置 ====================
st.set_page_config(
    page_title="销售分析看板",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .main-header {
        font-size: 2.2rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        padding: 0.8rem;
        background: linear-gradient(90deg, #f0f2f6 0%, #e6e9ef 100%);
        border-radius: 10px;
        margin-bottom: 1.5rem;
    }
    div[data-testid="stSidebar"] { background-color: #f8f9fa; }
    .stMetric { background: #f8f9fa; padding: 0.8rem; border-radius: 8px;
                border-left: 4px solid #1f77b4; }
</style>
""", unsafe_allow_html=True)

# ==================== 9 张表结构定义（字段顺序即模板列顺序） ====================
SCHEMA = {
    "dim_stage": {
        "stage_key": "int", "stage_name": "str", "stage_order": "int",
        "is_final_stage": "bool", "bench_conv_rate": "float", "std_cycle_days": "int"
    },
    "dim_channel": {
        "channel_key": "int", "channel_name": "str",
        "channel_category": "str", "is_digital": "bool"
    },
    "dim_attribution_model": {
        "model_key": "int", "model_name": "str", "model_type": "str",
        "first_weight": "float", "last_weight": "float",
        "decay_halflife": "int", "is_active": "bool"
    },
    "dim_salesperson": {
        "salesperson_key": "int", "salesperson_name": "str", "team_name": "str",
        "region_name": "str", "hire_date": "date", "is_active": "bool"
    },
    "fact_opportunity": {
        "opp_id": "str", "opp_name": "str", "customer_name": "str",
        "owner_name": "str", "region_name": "str", "product_line": "str",
        "opp_amount": "float", "current_stage_key": "int",
        "is_won": "bool", "is_lost": "bool", "lost_reason": "str",
        "create_date": "date", "close_date": "date", "cycle_days": "int"
    },
    "fact_stage_history": {
        "history_id": "int", "opp_id": "str", "from_stage_key": "int",
        "to_stage_key": "int", "enter_time": "datetime", "exit_time": "datetime",
        "stay_days": "float", "is_rollback": "bool", "amount_at_stage": "float"
    },
    "fact_touchpoint": {
        "touchpoint_id": "int", "customer_id": "str", "opp_id": "str",
        "channel_key": "int", "touch_type": "str", "touch_time": "datetime",
        "touch_seq": "int", "campaign_name": "str", "utm_source": "str",
        "is_converted": "bool", "conversion_amount": "float"
    },
    "fact_marketing_spend": {
        "spend_id": "int", "stat_date": "date", "channel_key": "int",
        "channel_name": "str", "campaign_name": "str", "spend_amount": "float",
        "impression_count": "int", "click_count": "int", "lead_count": "int"
    },
    "fact_risk_event": {
        "risk_id": "int", "opp_id": "str", "risk_type": "str", "risk_level": "str",
        "risk_date": "date", "risk_description": "str", "is_resolved": "bool",
        "resolve_date": "date", "amount_at_risk": "float"
    }
}

# ==================== 维度表静态数据 ====================
DIM_STAGE = pd.DataFrame([
    {"stage_key": 1, "stage_name": "初步接触", "stage_order": 1, "is_final_stage": False, "bench_conv_rate": 0.80, "std_cycle_days": 7},
    {"stage_key": 2, "stage_name": "需求确认", "stage_order": 2, "is_final_stage": False, "bench_conv_rate": 0.70, "std_cycle_days": 14},
    {"stage_key": 3, "stage_name": "方案报价", "stage_order": 3, "is_final_stage": False, "bench_conv_rate": 0.60, "std_cycle_days": 21},
    {"stage_key": 4, "stage_name": "商务谈判", "stage_order": 4, "is_final_stage": False, "bench_conv_rate": 0.50, "std_cycle_days": 14},
    {"stage_key": 5, "stage_name": "赢单",     "stage_order": 5, "is_final_stage": True,  "bench_conv_rate": None, "std_cycle_days": None},
    {"stage_key": 6, "stage_name": "输单",     "stage_order": 6, "is_final_stage": True,  "bench_conv_rate": None, "std_cycle_days": None},
])

DIM_CHANNEL = pd.DataFrame([
    {"channel_key": 1, "channel_name": "百度推广",   "channel_category": "付费广告", "is_digital": True},
    {"channel_key": 2, "channel_name": "行业展会",   "channel_category": "线下活动", "is_digital": False},
    {"channel_key": 3, "channel_name": "客户转介绍", "channel_category": "老客户",   "is_digital": False},
    {"channel_key": 4, "channel_name": "邮件营销",   "channel_category": "数字营销", "is_digital": True},
    {"channel_key": 5, "channel_name": "社交媒体",   "channel_category": "数字营销", "is_digital": True},
])

DIM_ATTR_MODEL = pd.DataFrame([
    {"model_key": 1, "model_name": "首次触点", "model_type": "single_touch", "first_weight": 1.0, "last_weight": 0.0,  "decay_halflife": None, "is_active": True},
    {"model_key": 2, "model_name": "末次触点", "model_type": "single_touch", "first_weight": 0.0, "last_weight": 1.0,  "decay_halflife": None, "is_active": True},
    {"model_key": 3, "model_name": "线性归因", "model_type": "multi_touch",  "first_weight": None, "last_weight": None, "decay_halflife": None, "is_active": True},
    {"model_key": 4, "model_name": "时间衰减", "model_type": "multi_touch",  "first_weight": None, "last_weight": None, "decay_halflife": 7,    "is_active": True},
    {"model_key": 5, "model_name": "U型位置",  "model_type": "multi_touch",  "first_weight": 0.4, "last_weight": 0.4,  "decay_halflife": None, "is_active": True},
])

DIM_SALESPERSON = pd.DataFrame([
    {"salesperson_key": 1, "salesperson_name": "张伟", "team_name": "华东组", "region_name": "华东", "hire_date": "2020-03-15", "is_active": True},
    {"salesperson_key": 2, "salesperson_name": "李娜", "team_name": "华北组", "region_name": "华北", "hire_date": "2019-07-22", "is_active": True},
    {"salesperson_key": 3, "salesperson_name": "王强", "team_name": "华南组", "region_name": "华南", "hire_date": "2021-01-10", "is_active": True},
    {"salesperson_key": 4, "salesperson_name": "赵敏", "team_name": "华东组", "region_name": "华东", "hire_date": "2018-11-05", "is_active": True},
    {"salesperson_key": 5, "salesperson_name": "刘洋", "team_name": "华北组", "region_name": "华北", "hire_date": "2022-04-18", "is_active": True},
])

# ==================== 模拟数据生成 ====================
def generate_mock_data(n_opp=150):
    """生成符合业务逻辑的模拟数据，返回 9 张表的字典"""
    random.seed(42)
    np.random.seed(42)

    customers = ["华为技术", "腾讯科技", "阿里巴巴", "字节跳动", "京东集团",
                 "美团点评", "小米科技", "百度在线", "网易公司", "拼多多"]
    products = ["企业版SaaS", "专业版SaaS", "标准版SaaS", "定制开发", "咨询服务"]
    regions = ["华东", "华北", "华南", "西南", "华中"]
    owners = DIM_SALESPERSON["salesperson_name"].tolist()
    lost_reasons = ["价格因素", "竞品胜出", "预算取消", "无限期搁置", "需求变更"]
    touch_types = ["曝光", "点击", "表单提交", "电话沟通", "线下拜访", "邮件打开"]

    # ---- fact_opportunity ----
    opps = []
    for i in range(1, n_opp + 1):
        is_won = random.random() > 0.4
        create_date = datetime(2024, 1, 1) + timedelta(days=random.randint(0, 300))
        cycle_days = random.randint(15, 90)
        close_date = create_date + timedelta(days=cycle_days)
        amount = round(random.uniform(50000, 2000000), 2)
        opps.append({
            "opp_id": f"OPP{2024000 + i}",
            "opp_name": f"{random.choice(customers)}_{random.choice(products)}项目",
            "customer_name": random.choice(customers),
            "owner_name": random.choice(owners),
            "region_name": random.choice(regions),
            "product_line": random.choice(products),
            "opp_amount": amount,
            "current_stage_key": 5 if is_won else 6,
            "is_won": is_won,
            "is_lost": not is_won,
            "lost_reason": None if is_won else random.choice(lost_reasons),
            "create_date": create_date.strftime("%Y-%m-%d"),
            "close_date": close_date.strftime("%Y-%m-%d"),
            "cycle_days": cycle_days,
        })
    df_opp = pd.DataFrame(opps)

    # ---- fact_stage_history ----
    hist = []
    hid = 1
    for _, opp in df_opp.iterrows():
        create_date = datetime.strptime(opp["create_date"], "%Y-%m-%d")
        cursor = create_date
        # 顺序走完 1→2→3→4，再进入终态
        for stage_order in range(1, 5):
            enter = cursor
            stay = random.randint(5, 25)
            exit_ = enter + timedelta(days=stay)
            hist.append({
                "history_id": hid,
                "opp_id": opp["opp_id"],
                "from_stage_key": stage_order - 1 if stage_order > 1 else None,
                "to_stage_key": stage_order,
                "enter_time": enter.strftime("%Y-%m-%d %H:%M:%S"),
                "exit_time": exit_.strftime("%Y-%m-%d %H:%M:%S"),
                "stay_days": round(stay + random.random(), 1),
                "is_rollback": False,
                "amount_at_stage": opp["opp_amount"],
            })
            hid += 1
            cursor = exit_
        # 终态记录
        hist.append({
            "history_id": hid,
            "opp_id": opp["opp_id"],
            "from_stage_key": 4,
            "to_stage_key": opp["current_stage_key"],
            "enter_time": cursor.strftime("%Y-%m-%d %H:%M:%S"),
            "exit_time": None,
            "stay_days": None,
            "is_rollback": False,
            "amount_at_stage": opp["opp_amount"],
        })
        hid += 1
    df_hist = pd.DataFrame(hist)

    # ---- fact_touchpoint ----
    tps = []
    tid = 1
    for _, opp in df_opp.iterrows():
        n_touch = random.randint(3, 8)
        create_date = datetime.strptime(opp["create_date"], "%Y-%m-%d")
        base = create_date - timedelta(days=random.randint(30, 90))
        for seq in range(1, n_touch + 1):
            t_time = base + timedelta(days=seq * random.randint(2, 8))
            is_conv = bool(opp["is_won"]) and seq == n_touch
            tps.append({
                "touchpoint_id": tid,
                "customer_id": f"CUST{random.randint(1000, 9999)}",
                "opp_id": opp["opp_id"],
                "channel_key": random.randint(1, 5),
                "touch_type": random.choice(touch_types),
                "touch_time": t_time.strftime("%Y-%m-%d %H:%M:%S"),
                "touch_seq": seq,
                "campaign_name": f"活动_{random.randint(2024001, 2024010)}",
                "utm_source": random.choice(["baidu", "google", "wechat", "email", "offline"]),
                "is_converted": is_conv,
                "conversion_amount": opp["opp_amount"] if is_conv else 0.0,
            })
            tid += 1
    df_touch = pd.DataFrame(tps)

    # ---- fact_marketing_spend ----
    spends = []
    sid = 1
    for month in range(1, 13):
        for ck in range(1, 6):
            cname = DIM_CHANNEL[DIM_CHANNEL["channel_key"] == ck]["channel_name"].values[0]
            base = random.uniform(10000, 100000)
            spends.append({
                "spend_id": sid,
                "stat_date": f"2024-{month:02d}-01",
                "channel_key": ck,
                "channel_name": cname,
                "campaign_name": f"月度推广_{month}月",
                "spend_amount": round(base, 2),
                "impression_count": int(base * random.uniform(50, 200)),
                "click_count": int(base * random.uniform(2, 10)),
                "lead_count": int(base * random.uniform(0.1, 0.5)),
            })
            sid += 1
    df_spend = pd.DataFrame(spends)

    # ---- fact_risk_event ----
    risks = []
    rid = 1
    risk_types = ["超时未跟进", "竞品介入", "预算削减", "决策人变更", "无限期搁置"]
    risk_levels = ["高", "中", "低"]
    for _, opp in df_opp.iterrows():
        if random.random() > 0.6:
            for _ in range(random.randint(1, 3)):
                r_date = datetime.strptime(opp["create_date"], "%Y-%m-%d") + timedelta(days=random.randint(10, 60))
                resolved = random.random() > 0.3
                risks.append({
                    "risk_id": rid,
                    "opp_id": opp["opp_id"],
                    "risk_type": random.choice(risk_types),
                    "risk_level": random.choice(risk_levels),
                    "risk_date": r_date.strftime("%Y-%m-%d"),
                    "risk_description": f"{random.choice(risk_types)}导致项目推进受阻",
                    "is_resolved": resolved,
                    "resolve_date": (r_date + timedelta(days=random.randint(3, 15))).strftime("%Y-%m-%d") if resolved else None,
                    "amount_at_risk": round(opp["opp_amount"] * random.uniform(0.3, 1.0), 2),
                })
                rid += 1
    df_risk = pd.DataFrame(risks)

    return {
        "dim_stage": DIM_STAGE.copy(),
        "dim_channel": DIM_CHANNEL.copy(),
        "dim_attribution_model": DIM_ATTR_MODEL.copy(),
        "dim_salesperson": DIM_SALESPERSON.copy(),
        "fact_opportunity": df_opp,
        "fact_stage_history": df_hist,
        "fact_touchpoint": df_touch,
        "fact_marketing_spend": df_spend,
        "fact_risk_event": df_risk,
    }
# ==================== 数据加载（带缓存） ====================
@st.cache_data(show_spinner=False)
def get_mock_data():
    return generate_mock_data(n_opp=150)


def build_template_bytes():
    """生成含 9 个 Sheet 的 Excel 模板（每 Sheet 带 1 行示例）"""
    mock = generate_mock_data(n_opp=2)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for table_name in SCHEMA.keys():
            df = mock[table_name].head(2) if table_name.startswith("fact") else mock[table_name]
            df.to_excel(writer, sheet_name=table_name, index=False)
    output.seek(0)
    return output


# ==================== 侧边栏（唯一渲染入口） ====================
def render_sidebar():
    with st.sidebar:
        st.title("🎛️ 控制面板")

        # ---- 页面导航 ----
        st.header("📄 页面导航")
        page = st.radio(
            "选择分析模块",
            ["📊 销售漏斗分析", "🔍 归因模型分析", "💰 成本支出分析",
             "⚠️ 风险分析", "👥 维度贡献分析"],
            label_visibility="collapsed",
            key="nav_page"
        )
        st.divider()

        # ---- 数据管理 ----
        st.header("📁 数据管理")
        st.caption("上传含 9 个 Sheet 的 Excel；不上传则用内置模拟数据")
        uploaded = st.file_uploader("选择 Excel 文件", type=["xlsx", "xls"], key="uploader")

        data_source = "内置模拟数据"
        if uploaded is not None:
            try:
                xls = pd.ExcelFile(uploaded)
                uploaded_data = {}
                missing = []
                for sheet in SCHEMA.keys():
                    if sheet in xls.sheet_names:
                        uploaded_data[sheet] = pd.read_excel(xls, sheet_name=sheet)
                    else:
                        missing.append(sheet)
                # 缺失的表用模拟数据兜底
                mock = get_mock_data()
                for sheet in SCHEMA.keys():
                    if sheet not in uploaded_data:
                        uploaded_data[sheet] = mock[sheet]
                st.session_state["uploaded_data"] = uploaded_data
                data_source = "上传文件"
                if missing:
                    st.warning(f"⚠️ 缺少 Sheet，已用模拟数据填充：{', '.join(missing)}")
                else:
                    st.success(f"✅ 成功加载 {len(uploaded_data)} 张表")
            except Exception as e:
                st.error(f"❌ 解析失败：{e}")
                st.session_state.pop("uploaded_data", None)

        st.download_button(
            label="📥 下载数据模板",
            data=build_template_bytes(),
            file_name="sales_analysis_template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        st.divider()

        # ---- 全局筛选 ----
        st.header("🔧 全局筛选")
        raw = st.session_state.get("uploaded_data") or get_mock_data()
        df_opp_all = raw["fact_opportunity"].copy()
        df_opp_all["create_date"] = pd.to_datetime(df_opp_all["create_date"])

        dmin = df_opp_all["create_date"].min().date()
        dmax = df_opp_all["create_date"].max().date()
        date_range = st.date_input("创建日期范围", value=(dmin, dmax),
                                   min_value=dmin, max_value=dmax, key="f_date")

        regions = st.multiselect("区域", df_opp_all["region_name"].dropna().unique().tolist(),
                                 default=df_opp_all["region_name"].dropna().unique().tolist(), key="f_region")
        products = st.multiselect("产品线", df_opp_all["product_line"].dropna().unique().tolist(),
                                  default=df_opp_all["product_line"].dropna().unique().tolist(), key="f_product")
        owners = st.multiselect("负责人", df_opp_all["owner_name"].dropna().unique().tolist(),
                                default=df_opp_all["owner_name"].dropna().unique().tolist(), key="f_owner")
        st.divider()

        # ---- 应用筛选 ----
        mask = (
            (df_opp_all["create_date"].dt.date >= date_range[0]) &
            (df_opp_all["create_date"].dt.date <= date_range[1]) &
            (df_opp_all["region_name"].isin(regions)) &
            (df_opp_all["product_line"].isin(products)) &
            (df_opp_all["owner_name"].isin(owners))
        )
        df_opp = df_opp_all[mask].copy()
        st.caption(f"数据源：{data_source} ｜ 当前筛选：{len(df_opp)} 条商机")

        return page, df_opp, raw
    # ==================== 页面 1：销售漏斗分析 ====================
def render_funnel_page(df_opp, data):
    st.markdown('<h1 class="main-header">📊 销售漏斗分析</h1>', unsafe_allow_html=True)

    df_stage = data["dim_stage"].copy()
    df_hist = data["fact_stage_history"].copy()
    opp_ids = df_opp["opp_id"].tolist()
    f_hist = df_hist[df_hist["opp_id"].isin(opp_ids)]

    # ---- KPI ----
    c1, c2, c3, c4 = st.columns(4)
    total = len(df_opp)
    won = int(df_opp["is_won"].sum())
    with c1:
        st.metric("商机总数", f"{total}")
    with c2:
        st.metric("赢单率", f"{won/total*100:.1f}%" if total else "0%", f"{won} 个赢单")
    with c3:
        st.metric("商机总金额", f"¥{df_opp['opp_amount'].sum():,.0f}")
    with c4:
        st.metric("平均销售周期", f"{df_opp['cycle_days'].mean():.1f} 天")
    st.divider()

    # ---- 漏斗图 ----
    st.subheader("🔽 销售阶段漏斗")
    rows = []
    for _, s in df_stage.iterrows():
        if s["stage_order"] <= 4:
            cnt = f_hist[f_hist["to_stage_key"] == s["stage_key"]]["opp_id"].nunique()
        elif s["stage_key"] == 5:
            cnt = int(df_opp["is_won"].sum())
        else:
            cnt = int(df_opp["is_lost"].sum())
        rows.append({"stage": s["stage_name"], "count": int(cnt), "order": s["stage_order"]})
    df_funnel = pd.DataFrame(rows).sort_values("order")

    fig = go.Figure(go.Funnel(
        y=df_funnel["stage"], x=df_funnel["count"],
        textinfo="value+percent initial",
        marker={"color": ["#3498db", "#2ecc71", "#f1c40f", "#e67e22", "#27ae60", "#e74c3c"]},
        connector={"line": {"color": "#bdc3c7", "dash": "dot", "width": 2}}
    ))
    fig.update_layout(height=480, showlegend=False)
    st.plotly_chart(fig, use_container_width=True)

    # ---- 转化率 & 停留时长 ----
    st.subheader("📈 阶段转化率与停留时长")
    c1, c2 = st.columns(2)

    with c1:
        st.markdown("**实际转化率 vs 基准转化率**")
        conv = []
        for i in range(len(df_funnel) - 2):  # 不含终态
            cur, nxt = df_funnel.iloc[i], df_funnel.iloc[i + 1]
            actual = (nxt["count"] / cur["count"] * 100) if cur["count"] else 0
            bench = df_stage[df_stage["stage_order"] == cur["order"]]["bench_conv_rate"].values[0]
            conv.append({"阶段转换": f"{cur['stage']}→{nxt['stage']}",
                         "实际转化率": round(actual, 1),
                         "基准转化率": round(bench * 100, 1) if pd.notna(bench) else 0})
        if conv:
            dfc = pd.DataFrame(conv)
            fg = go.Figure()
            fg.add_trace(go.Bar(x=dfc["阶段转换"], y=dfc["实际转化率"], name="实际", marker_color="#3498db"))
            fg.add_trace(go.Scatter(x=dfc["阶段转换"], y=dfc["基准转化率"], name="基准",
                                    mode="lines+markers", marker_color="#e74c3c", line=dict(dash="dash")))
            fg.update_layout(height=380, yaxis_title="转化率 (%)")
            st.plotly_chart(fg, use_container_width=True)

    with c2:
        st.markdown("**平均停留天数 vs 标准周期**")
        days = []
        for _, s in df_stage.iterrows():
            if s["stage_order"] <= 4:
                avg = f_hist[f_hist["to_stage_key"] == s["stage_key"]]["stay_days"].mean()
                if pd.notna(avg):
                    days.append({"阶段": s["stage_name"], "实际平均": round(avg, 1),
                                 "标准周期": s["std_cycle_days"]})
        if days:
            dfd = pd.DataFrame(days)
            fg = go.Figure()
            fg.add_trace(go.Bar(x=dfd["阶段"], y=dfd["实际平均"], name="实际平均", marker_color="#2ecc71"))
            fg.add_trace(go.Scatter(x=dfd["阶段"], y=dfd["标准周期"], name="标准周期",
                                    mode="lines+markers", marker_color="#95a5a6", line=dict(dash="dash")))
            fg.update_layout(height=380, yaxis_title="天数")
            st.plotly_chart(fg, use_container_width=True)

    # ---- 漏斗流速趋势 ----
    st.subheader("🚀 漏斗流速趋势")
    tmp = df_opp.copy()
    tmp["month"] = pd.to_datetime(tmp["create_date"]).dt.to_period("M").astype(str)
    flow = tmp.groupby("month").agg(
        opp_count=("opp_id", "count"),
        amount=("opp_amount", "sum"),
        win_rate=("is_won", "mean")
    ).reset_index()
    flow["velocity"] = flow["opp_count"] * flow["amount"] * flow["win_rate"] / 1e6
    fg = go.Figure()
    fg.add_trace(go.Bar(x=flow["month"], y=flow["amount"] / 1e4, name="商机金额(万元)", marker_color="#3498db"))
    fg.add_trace(go.Scatter(x=flow["month"], y=flow["velocity"] * 10, name="流速指数",
                            mode="lines+markers", yaxis="y2", line=dict(color="#e74c3c", width=3)))
    fg.update_layout(height=380, yaxis=dict(title="金额(万元)"),
                     yaxis2=dict(title="流速指数", overlaying="y", side="right"))
    st.plotly_chart(fg, use_container_width=True)

    # ---- 输单原因 ----
    st.subheader("📉 输单原因分析（桑基图）")
    lost = df_opp[df_opp["is_lost"] == True]
    if len(lost) > 0:
        lr = lost["lost_reason"].value_counts().reset_index()
        lr.columns = ["原因", "数量"]
        c1, c2 = st.columns(2)
        with c1:
            fp = px.pie(lr, values="数量", names="原因", hole=0.4, title="输单原因分布")
            fp.update_layout(height=380)
            st.plotly_chart(fp, use_container_width=True)
        with c2:
            # 桑基图：阶段 → 输单原因
            src, tgt, val = [], [], []
            for _, r in lr.iterrows():
                src.append("商务谈判")
                tgt.append(r["原因"])
                val.append(int(r["数量"]))
            nodes = list(dict.fromkeys(src + tgt))
            idx = {n: i for i, n in enumerate(nodes)}
            fs = go.Figure(go.Sankey(
                node=dict(label=nodes, pad=15, thickness=20, color="#e74c3c"),
                link=dict(source=[idx[s] for s in src], target=[idx[t] for t in tgt],
                          value=val, color="rgba(231,76,60,0.4)")
            ))
            fs.update_layout(height=380, title_text="输单流向")
            st.plotly_chart(fs, use_container_width=True)
    else:
        st.success("✅ 当前无输单记录")


# ==================== 页面 2：归因模型分析 ====================
def compute_attribution(f_touch, df_channel, model_name, model_cfg):
    """按指定归因模型计算各渠道权重，返回 DataFrame"""
    result = {}
    for ch in df_channel["channel_name"]:
        result[ch] = 0.0

    for opp_id, grp in f_touch.groupby("opp_id"):
        grp = grp.sort_values("touch_seq")
        n = len(grp)
        if n == 0:
            continue
        for _, t in grp.iterrows():
            ch = df_channel[df_channel["channel_key"] == t["channel_key"]]["channel_name"].values[0]
            if model_name == "首次触点":
                w = 1.0 if t["touch_seq"] == 1 else 0.0
            elif model_name == "末次触点":
                w = 1.0 if t["touch_seq"] == n else 0.0
            elif model_name == "线性归因":
                w = 1.0 / n
            elif model_name == "时间衰减":
                halflife = model_cfg["decay_halflife"] if pd.notna(model_cfg["decay_halflife"]) else 7
                days_ago = (pd.to_datetime(f_touch["touch_time"]).max() - pd.to_datetime(t["touch_time"])).days
                w = 0.5 ** (days_ago / halflife)
            else:  # U型位置
                if t["touch_seq"] == 1 or t["touch_seq"] == n:
                    w = 0.4
                elif n > 2:
                    w = 0.2 / (n - 2)
                else:
                    w = 1.0 / n
            result[ch] += w

    df = pd.DataFrame([{"渠道": k, "归因权重": round(v, 3)} for k, v in result.items()])
    total = df["归因权重"].sum()
    df["贡献率"] = (df["归因权重"] / total * 100).round(1) if total else 0
    return df.sort_values("归因权重", ascending=False).reset_index(drop=True)


def render_attribution_page(df_opp, data):
    st.markdown('<h1 class="main-header">🔍 归因模型分析</h1>', unsafe_allow_html=True)

    df_touch = data["fact_touchpoint"].copy()
    df_channel = data["dim_channel"].copy()
    df_model = data["dim_attribution_model"].copy()
    df_spend = data["fact_marketing_spend"].copy()

    opp_ids = df_opp["opp_id"].tolist()
    f_touch = df_touch[df_touch["opp_id"].isin(opp_ids)].copy()

    if len(f_touch) == 0:
        st.warning("⚠️ 当前筛选条件下无触点数据")
        return

    # ---- 模型选择 ----
    c1, c2 = st.columns([2, 3])
    with c1:
        model_name = st.selectbox("选择归因模型", df_model["model_name"].tolist(), index=2)
    with c2:
        st.caption(f"模型说明：{df_model[df_model['model_name']==model_name]['model_type'].values[0]}")

    cfg = df_model[df_model["model_name"] == model_name].iloc[0]
    df_attr = compute_attribution(f_touch, df_channel, model_name, cfg)

    # ---- KPI ----
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.metric("触点总数", f"{len(f_touch)}")
    with c2:
        st.metric("覆盖渠道", f"{f_touch['channel_key'].nunique()}")
    with c3:
        st.metric("转化触点", f"{int(f_touch['is_converted'].sum())}")
    with c4:
        st.metric("归因收入", f"¥{f_touch['conversion_amount'].sum():,.0f}")
    st.divider()

    # ---- 贡献分布 ----
    st.subheader(f"📊 {model_name} - 渠道贡献分布")
    c1, c2 = st.columns(2)
    with c1:
        fd = px.pie(df_attr, values="归因权重", names="渠道", hole=0.45,
                    title="渠道贡献占比", color_discrete_sequence=px.colors.qualitative.Set2)
        fd.update_layout(height=400)
        st.plotly_chart(fd, use_container_width=True)
    with c2:
        fb = px.bar(df_attr, x="渠道", y="归因权重", color="归因权重",
                    color_continuous_scale="Blues", title="渠道归因权重排序")
        fb.update_layout(height=400)
        st.plotly_chart(fb, use_container_width=True)

    # ---- 多模型对比 ----
    st.subheader("⚖️ 多模型归因对比")
    compare = []
    for mn in df_model["model_name"].tolist():
        mcfg = df_model[df_model["model_name"] == mn].iloc[0]
        d = compute_attribution(f_touch, df_channel, mn, mcfg)
        d["模型"] = mn
        compare.append(d)
    df_cmp = pd.concat(compare, ignore_index=True)

    fc = px.bar(df_cmp, x="渠道", y="贡献率", color="模型", barmode="group",
                title="各模型下渠道贡献率对比 (%)", color_discrete_sequence=px.colors.qualitative.Pastel)
    fc.update_layout(height=420)
    st.plotly_chart(fc, use_container_width=True)

    st.info("💡 **洞见提示**：若某渠道在「首次触点」下贡献高、在「末次触点」下贡献低，"
            "说明它是**引流型渠道**（负责开源），不应以成交考核；反之则是**收口型渠道**。")

    # ---- 渠道 ROI ----
    st.subheader("💰 渠道 ROI 对比")
    ch_spend = df_spend.groupby("channel_name")["spend_amount"].sum().reset_index()
    roi_rows = []
    for _, r in df_attr.iterrows():
        sp = ch_spend[ch_spend["channel_name"] == r["渠道"]]["spend_amount"].sum()
        if sp > 0:
            roi_rows.append({"渠道": r["渠道"], "支出": sp,
                             "归因权重": r["归因权重"],
                             "ROI(每万元)": round(r["归因权重"] / sp * 10000, 2)})
    if roi_rows:
        df_roi = pd.DataFrame(roi_rows).sort_values("ROI(每万元)", ascending=False)
        fr = go.Figure()
        fr.add_trace(go.Bar(x=df_roi["渠道"], y=df_roi["ROI(每万元)"], name="ROI",
                            marker_color="#2ecc71"))
        fr.add_trace(go.Scatter(x=df_roi["渠道"], y=df_roi["支出"] / 10000, name="支出(万元)",
                                mode="lines+markers", yaxis="y2",
                                line=dict(color="#e67e22", width=3, dash="dash")))
        fr.update_layout(height=400, yaxis=dict(title="ROI（每万元）"),
                         yaxis2=dict(title="支出(万元)", overlaying="y", side="right"))
        st.plotly_chart(fr, use_container_width=True)

    # ---- 触点路径桑基图 ----
    st.subheader("🔀 客户触点流转路径")
    src, tgt, val = [], [], []
    for _, grp in f_touch.groupby("opp_id"):
        grp = grp.sort_values("touch_seq")
        chs = grp["channel_key"].tolist()
        for i in range(len(chs) - 1):
            s = df_channel[df_channel["channel_key"] == chs[i]]["channel_name"].values[0]
            t = df_channel[df_channel["channel_key"] == chs[i + 1]]["channel_name"].values[0]
            src.append(s); tgt.append(t); val.append(1)
    if src:
        pdf = pd.DataFrame({"s": src, "t": tgt, "v": val}).groupby(["s", "t"])["v"].sum().reset_index()
        nodes = list(dict.fromkeys(src + tgt))
        idx = {n: i for i, n in enumerate(nodes)}
        fs = go.Figure(go.Sankey(
            node=dict(label=nodes, pad=15, thickness=20, color="#3498db"),
            link=dict(source=[idx[s] for s in pdf["s"]], target=[idx[t] for t in pdf["t"]],
                      value=pdf["v"], color="rgba(52,152,219,0.45)")
        ))
        fs.update_layout(height=500, title_text="触点流转路径（渠道→渠道）")
        st.plotly_chart(fs, use_container_width=True)

    # ---- 触点权重时序 ----
    st.subheader("📈 触点权重时序分布")
    ft = f_touch.copy()
    ft["month"] = pd.to_datetime(ft["touch_time"]).dt.to_period("M").astype(str)
    ft["渠道"] = ft["channel_key"].map(
        lambda k: df_channel[df_channel["channel_key"] == k]["channel_name"].values[0])
    ts = ft.groupby(["month", "渠道"]).size().reset_index(name="触点数")
    fa = px.area(ts, x="month", y="触点数", color="渠道",
                 title="各渠道触点数量月度趋势", color_discrete_sequence=px.colors.qualitative.Set3)
    fa.update_layout(height=400)
    st.plotly_chart(fa, use_container_width=True)
    # ==================== 页面 3：成本支出分析 ====================
def render_cost_page(df_opp, data):
    st.markdown('<h1 class="main-header">💰 成本支出分析</h1>', unsafe_allow_html=True)

    df_spend = data["fact_marketing_spend"].copy()
    df_channel = data["dim_channel"].copy()
    df_spend["stat_date"] = pd.to_datetime(df_spend["stat_date"])

    # ---- KPI ----
    c1, c2, c3, c4 = st.columns(4)
    ts = df_spend["spend_amount"].sum()
    ti = df_spend["impression_count"].sum()
    tc = df_spend["click_count"].sum()
    tl = df_spend["lead_count"].sum()
    with c1:
        st.metric("总支出", f"¥{ts:,.0f}")
    with c2:
        st.metric("CPM 千次曝光成本", f"¥{ts/ti*1000:.2f}" if ti else "—")
    with c3:
        st.metric("CPC 单次点击成本", f"¥{ts/tc:.2f}" if tc else "—")
    with c4:
        st.metric("CPL 单线索成本", f"¥{ts/tl:.2f}" if tl else "—")
    st.divider()

    # ---- 月度趋势 ----
    st.subheader("📈 月度支出与线索趋势")
    m = df_spend.groupby(df_spend["stat_date"].dt.to_period("M").astype(str)).agg(
        spend=("spend_amount", "sum"), leads=("lead_count", "sum"),
        clicks=("click_count", "sum")).reset_index()
    m.columns = ["月份", "支出", "线索数", "点击数"]
    m["CPL"] = m["支出"] / m["线索数"]

    fg = go.Figure()
    fg.add_trace(go.Bar(x=m["月份"], y=m["支出"] / 1e4, name="支出(万元)", marker_color="#3498db"))
    fg.add_trace(go.Scatter(x=m["月份"], y=m["线索数"], name="线索数", mode="lines+markers",
                            yaxis="y2", line=dict(color="#2ecc71", width=3)))
    fg.add_trace(go.Scatter(x=m["月份"], y=m["CPL"], name="CPL(¥)", mode="lines+markers",
                            yaxis="y2", line=dict(color="#e74c3c", width=3, dash="dot")))
    fg.update_layout(height=420, yaxis=dict(title="支出(万元)"),
                     yaxis2=dict(title="线索数 / CPL", overlaying="y", side="right"))
    st.plotly_chart(fg, use_container_width=True)

    # ---- 渠道对比 ----
    st.subheader("📊 渠道效率对比")
    cs = df_spend.groupby("channel_name").agg(
        spend=("spend_amount", "sum"), imp=("impression_count", "sum"),
        clk=("click_count", "sum"), lead=("lead_count", "sum")).reset_index()
    cs["CTR(%)"] = (cs["clk"] / cs["imp"] * 100).round(2)
    cs["CVR(%)"] = (cs["lead"] / cs["clk"] * 100).round(2)
    cs["CPL(¥)"] = (cs["spend"] / cs["lead"]).round(2)

    c1, c2 = st.columns(2)
    with c1:
        f1 = px.bar(cs, x="channel_name", y="spend", color="channel_name",
                    title="各渠道支出金额(¥)", color_discrete_sequence=px.colors.qualitative.Set2)
        f1.update_layout(height=380, showlegend=False)
        st.plotly_chart(f1, use_container_width=True)
    with c2:
        f2 = go.Figure()
        f2.add_trace(go.Bar(x=cs["channel_name"], y=cs["CTR(%)"], name="CTR(%)", marker_color="#3498db"))
        f2.add_trace(go.Bar(x=cs["channel_name"], y=cs["CVR(%)"], name="CVR(%)", marker_color="#2ecc71"))
        f2.update_layout(height=380, barmode="group", title="渠道 CTR / CVR 对比")
        st.plotly_chart(f2, use_container_width=True)

    # ---- 边际响应曲线 ----
    st.subheader("📉 边际响应曲线（支出 vs 线索）")
    pts = df_spend.groupby("channel_name").agg(
        x=("spend_amount", "sum"), y=("lead_count", "sum")).reset_index()
    fm = px.scatter(pts, x="x", y="y", color="channel_name", size="y",
                    title="渠道支出-线索响应散点（含拟合趋势）",
                    trendline="lowess", color_discrete_sequence=px.colors.qualitative.Set1)
    fm.update_layout(height=420)
    fm.update_xaxes(title="累计支出(¥)")
    fm.update_yaxes(title="累计线索数")
    st.plotly_chart(fm, use_container_width=True)

    st.info("💡 **洞见提示**：曲线趋于平缓的拐点即为**边际盈亏平衡点**，"
            "超过该点继续追加投入的边际回报递减，应将预算转移至响应更陡的渠道。")

    # ---- 明细表 ----
    st.subheader("📋 支出明细")
    st.dataframe(df_spend.sort_values("stat_date", ascending=False),
                 use_container_width=True, height=300)


# ==================== 页面 4：风险分析 ====================
RISK_SUGGESTIONS = {
    "超时未跟进": "① 建立 72 小时跟进 SLA；② 设置自动提醒；③ 主管介入陪访",
    "竞品介入": "① 输出差异化对比矩阵；② 强化客户高层关系；③ 提供 POC 验证",
    "预算削减": "① 拆分交付分期报价；② 强调 ROI 与降本价值；③ 提供轻量版方案",
    "决策人变更": "① 快速重建决策链地图；② 重新进行价值宣讲；③ 拉通内部高层对接",
    "无限期搁置": "① 创造紧迫感（价格有效期）；② 挖掘新的业务触发点；③ 降级为培育池",
}


def render_risk_page(df_opp, data):
    st.markdown('<h1 class="main-header">⚠️ 风险分析</h1>', unsafe_allow_html=True)

    df_risk = data["fact_risk_event"].copy()
    opp_ids = df_opp["opp_id"].tolist()
    fr = df_risk[df_risk["opp_id"].isin(opp_ids)].copy()

    if len(fr) == 0:
        st.success("✅ 当前筛选条件下无风险事件")
        return

    # ---- KPI ----
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.metric("风险事件总数", f"{len(fr)}")
    with c2:
        high = int((fr["risk_level"] == "高").sum())
        st.metric("高风险事件", f"{high}", delta_color="inverse")
    with c3:
        st.metric("风险敞口金额", f"¥{fr['amount_at_risk'].sum():,.0f}")
    with c4:
        st.metric("风险解决率", f"{fr['is_resolved'].mean()*100:.1f}%")
    st.divider()

    # ---- 分布 ----
    st.subheader("📊 风险分布")
    c1, c2 = st.columns(2)
    with c1:
        rt = fr["risk_type"].value_counts().reset_index()
        rt.columns = ["风险类型", "数量"]
        f1 = px.pie(rt, values="数量", names="风险类型", hole=0.4, title="风险类型分布")
        f1.update_layout(height=380)
        st.plotly_chart(f1, use_container_width=True)
    with c2:
        rl = fr["risk_level"].value_counts().reindex(["高", "中", "低"]).fillna(0).reset_index()
        rl.columns = ["风险等级", "数量"]
        f2 = px.bar(rl, x="风险等级", y="数量", color="风险等级",
                    color_discrete_sequence=["#e74c3c", "#f1c40f", "#2ecc71"],
                    title="风险等级分布")
        f2.update_layout(height=380, showlegend=False)
        st.plotly_chart(f2, use_container_width=True)

    # ---- 风险矩阵（类型 × 等级）----
    st.subheader("🎯 风险矩阵（类型 × 等级 × 金额）")
    mtx = fr.pivot_table(index="risk_type", columns="risk_level",
                         values="amount_at_risk", aggfunc="sum", fill_value=0)
    mtx = mtx.reindex(columns=["高", "中", "低"], fill_value=0)
    fm = px.imshow(mtx, labels=dict(x="等级", y="类型", color="涉及金额"),
                   color_continuous_scale="Reds", title="风险敞口热力图(¥)")
    fm.update_layout(height=400)
    st.plotly_chart(fm, use_container_width=True)

    # ---- 趋势 ----
    st.subheader("📈 风险发现趋势")
    fr["month"] = pd.to_datetime(fr["risk_date"]).dt.to_period("M").astype(str)
    mt = fr.groupby("month").agg(cnt=("risk_id", "count"),
                                 amt=("amount_at_risk", "sum"),
                                 resolved=("is_resolved", "mean")).reset_index()
    fg = go.Figure()
    fg.add_trace(go.Bar(x=mt["month"], y=mt["cnt"], name="风险数量", marker_color="#e74c3c"))
    fg.add_trace(go.Scatter(x=mt["month"], y=mt["amt"] / 1e4, name="风险金额(万元)",
                            mode="lines+markers", yaxis="y2", line=dict(color="#3498db", width=3)))
    fg.add_trace(go.Scatter(x=mt["month"], y=mt["resolved"] * 100, name="解决率(%)",
                            mode="lines+markers", yaxis="y2",
                            line=dict(color="#2ecc71", width=3, dash="dash")))
    fg.update_layout(height=400, yaxis=dict(title="风险数量"),
                     yaxis2=dict(title="金额(万元) / 解决率(%)", overlaying="y", side="right"))
    st.plotly_chart(fg, use_container_width=True)

    # ---- 高风险预警清单 ----
    st.subheader("🚨 高风险商机预警")
    hi = fr[fr["risk_level"] == "高"].merge(
        df_opp[["opp_id", "opp_name", "customer_name", "opp_amount", "owner_name", "region_name"]],
        on="opp_id", how="left")
    if len(hi) > 0:
        show = hi[["opp_id", "opp_name", "customer_name", "risk_type",
                   "risk_date", "amount_at_risk", "is_resolved", "owner_name", "region_name"]]
        st.dataframe(show.sort_values("amount_at_risk", ascending=False),
                     use_container_width=True, height=320)
        st.caption(f"高风险商机合计敞口：¥{hi['amount_at_risk'].sum():,.0f}")
    else:
        st.success("✅ 当前无高风险商机")

    # ---- 处置建议 ----
    st.subheader("💡 风险处置建议")
    for rt_, sug in RISK_SUGGESTIONS.items():
        cnt = int((fr["risk_type"] == rt_).sum())
        with st.expander(f"📌 {rt_}（当前 {cnt} 起）"):
            st.write(sug)


# ==================== 页面 5：维度贡献分析 ====================
def render_dimension_page(df_opp, data):
    st.markdown('<h1 class="main-header">👥 维度贡献分析</h1>', unsafe_allow_html=True)

    df_sp = data["dim_salesperson"].copy()
    df = df_opp.copy()
    df = df.merge(df_sp[["salesperson_name", "team_name"]].rename(
        columns={"salesperson_name": "owner_name"}), on="owner_name", how="left")
    df["team_name"] = df["team_name"].fillna("未分配")

    dim_map = {
        "产品线": "product_line",
        "区域": "region_name",
        "销售团队": "team_name",
        "负责人": "owner_name",
        "客户": "customer_name",
    }

    st.subheader("🔍 选择分析维度")
    c1, c2 = st.columns([1, 2])
    with c1:
        dim_name = st.selectbox("主分析维度", list(dim_map.keys()), index=0)
    with c2:
        metric_choice = st.selectbox("度量指标", ["商机金额", "商机数量", "赢单率"], index=0)
    dim_col = dim_map[dim_name]

    # ---- 聚合 ----
    agg = df.groupby(dim_col).agg(
        金额=("opp_amount", "sum"),
        数量=("opp_id", "count"),
        赢单数=("is_won", "sum"),
        平均周期=("cycle_days", "mean"),
    ).reset_index()
    agg["赢单率"] = (agg["赢单数"] / agg["数量"] * 100).round(1)
    agg["平均周期"] = agg["平均周期"].round(1)

    metric_col = {"商机金额": "金额", "商机数量": "数量", "赢单率": "赢单率"}[metric_choice]
    plot_df = agg.sort_values(metric_col, ascending=False)

    # ---- 主图 + 帕累托 ----
    st.subheader(f"📊 各{dim_name}{metric_choice}排名（含帕累托累计占比）")
    total_val = plot_df[metric_col].sum()
    plot_df["累计占比"] = (plot_df[metric_col].cumsum() / total_val * 100).round(1) if total_val else 0

    fg = go.Figure()
    fg.add_trace(go.Bar(x=plot_df[dim_col], y=plot_df[metric_col], name=metric_choice,
                        marker_color="#3498db"))
    fg.add_trace(go.Scatter(x=plot_df[dim_col], y=plot_df["累计占比"], name="累计占比(%)",
                            mode="lines+markers", yaxis="y2",
                            line=dict(color="#e74c3c", width=3)))
    fg.add_hline(y=80, line_dash="dash", line_color="#2ecc71",
                 annotation_text="80% 线", yref="y2")
    fg.update_layout(height=420, yaxis=dict(title=metric_choice),
                     yaxis2=dict(title="累计占比(%)", overlaying="y", side="right", range=[0, 105]))
    st.plotly_chart(fg, use_container_width=True)

    # ABC 分类
    plot_df["ABC"] = np.where(plot_df["累计占比"] <= 80, "A类(核心)",
                      np.where(plot_df["累计占比"] <= 95, "B类(潜力)", "C类(长尾)"))
    st.info("💡 **洞见提示**：**A 类**对象贡献了 80% 的价值，其任何波动都会造成断崖式影响，"
            "需重点监控；**C 类**应评估是否值得继续投入销售资源。")

    # ---- 双维度对比 ----
    st.subheader("📈 赢单率与平均周期对比")
    c1, c2 = st.columns(2)
    with c1:
        f1 = px.bar(agg, x=dim_col, y="赢单率", color="赢单率",
                    color_continuous_scale="RdYlGn", title=f"各{dim_name}赢单率(%)")
        f1.update_layout(height=380)
        st.plotly_chart(f1, use_container_width=True)
    with c2:
        f2 = px.bar(agg, x=dim_col, y="平均周期", color="平均周期",
                    color_continuous_scale="YlOrRd_r", title=f"各{dim_name}平均销售周期(天)")
        f2.update_layout(height=380)
        st.plotly_chart(f2, use_container_width=True)

    # ---- 交叉热力图 ----
    st.subheader("🔀 交叉分析热力图")
    c1, c2 = st.columns(2)
    with c1:
        d1 = st.selectbox("维度 1", list(dim_map.keys()), index=1, key="cx1")
    with c2:
        d2 = st.selectbox("维度 2", list(dim_map.keys()), index=0, key="cx2")

    if dim_map[d1] != dim_map[d2]:
        pv = df.pivot_table(values="opp_amount", index=dim_map[d1],
                            columns=dim_map[d2], aggfunc="sum", fill_value=0)
        fh = px.imshow(pv, labels=dict(x=d2, y=d1, color="金额"),
                       color_continuous_scale="YlOrRd", title=f"{d1} × {d2} 金额热力图(¥)")
        fh.update_layout(height=460)
        st.plotly_chart(fh, use_container_width=True)

        # 气泡图：三维对比
        st.subheader("🫧 三维气泡分析（金额 × 赢单率 × 数量）")
        bub = df.groupby([dim_map[d1], dim_map[d2]]).agg(
            金额=("opp_amount", "sum"), 数量=("opp_id", "count"),
            赢单率=("is_won", "mean")).reset_index()
        bub["赢单率"] = (bub["赢单率"] * 100).round(1)
        fb = px.scatter(bub, x="金额", y="赢单率", size="数量", color=dim_map[d2],
                        hover_name=dim_map[d1], title="气泡大小=商机数量",
                        color_discrete_sequence=px.colors.qualitative.Set2)
        fb.update_layout(height=460)
        fb.update_xaxes(title="商机金额(¥)")
        fb.update_yaxes(title="赢单率(%)")
        st.plotly_chart(fb, use_container_width=True)
    else:
        st.warning("⚠️ 请选择两个不同的维度")

    # ---- 明细表 ----
    st.subheader("📋 明细数据")
    st.dataframe(plot_df, use_container_width=True, height=320)
    st.download_button("📥 导出当前维度汇总 CSV",
                       data=plot_df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"dim_{dim_name}.csv", mime="text/csv")


# ==================== 主程序 ====================
def main():
    page, df_opp, data = render_sidebar()

    if len(df_opp) == 0:
        st.warning("⚠️ 当前筛选条件下无商机数据，请调整筛选范围")
        return

    if "销售漏斗" in page:
        render_funnel_page(df_opp, data)
    elif "归因模型" in page:
        render_attribution_page(df_opp, data)
    elif "成本支出" in page:
        render_cost_page(df_opp, data)
    elif "风险分析" in page:
        render_risk_page(df_opp, data)
    else:
        render_dimension_page(df_opp, data)

    st.divider()
    st.caption("📊 销售分析看板 Demo ｜ 数据仅用于演示 ｜ 支持 Excel 上传替换")


if __name__ == "__main__":
    main()