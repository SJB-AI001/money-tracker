import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, date, timedelta
import io
import os
import matplotlib.pyplot as plt
import matplotlib

# ========== 中文字体配置 ==========
matplotlib.rcParams['font.family'] = 'WenQuanYi Micro Hei'
matplotlib.rcParams['axes.unicode_minus'] = False

# ========== 配置 ==========
DATA_FILE = "收款跟踪数据.xlsx"

SUBSIDIARIES = [
    "北京分公司",
    "上海分公司",
    "广州分公司",
    "深圳分公司",
    "成都分公司",
    "武汉分公司",
]

STATUS_OPTIONS = ["待收款", "部分收款", "已结清", "逾期"]

# ========== 数据初始化 ==========
def init_data():
    """初始化示例数据"""
    np.random.seed(42)
    data = []
    projects_per_company = {
        "北京分公司": ["CBD核心区商业项目", "朝阳公园住宅项目", "中关村科技园项目", "大兴机场配套项目", "通州副中心项目"],
        "上海分公司": ["陆家嘴金融中心项目", "虹桥商务区项目", "张江科学城项目", "外滩改造项目", "临港新区项目"],
        "广州分公司": ["珠江新城项目", "南沙新区项目", "琶洲互联网项目", "白云新城项目"],
        "深圳分公司": ["前海金融项目", "南山科技园项目", "福田CBD项目", "宝安机场配套项目", "光明科学城项目"],
        "成都分公司": ["天府新区项目", "高新区南区项目", "锦江区商业项目", "双流机场配套项目"],
        "武汉分公司": ["光谷科技项目", "武昌滨江项目", "汉口商业项目", "武汉新城项目", "长江新区项目"],
    }

    today = date.today()
    month_start = today.replace(day=1)

    managers_pool = {
        "北京分公司": ["张伟", "李强", "王芳", "赵敏"],
        "上海分公司": ["陈刚", "刘洋", "孙婷", "周磊"],
        "广州分公司": ["吴杰", "郑华", "黄丽", "林峰"],
        "深圳分公司": ["何涛", "罗静", "谢明", "韩雪"],
        "成都分公司": ["杨帆", "唐鑫", "许晴", "邓超"],
        "武汉分公司": ["冯刚", "曹颖", "彭亮", "曾婷"],
    }

    for company, projects in projects_per_company.items():
        mgrs = managers_pool[company]
        for i, project in enumerate(projects):
            plan_amount = round(np.random.uniform(80, 900), 2)
            received_ratio = np.random.choice(
                [0, 0.2, 0.4, 0.5, 0.6, 0.7, 0.8, 1.0],
                p=[0.1, 0.1, 0.1, 0.15, 0.1, 0.15, 0.1, 0.2]
            )
            received_amount = round(plan_amount * received_ratio, 2)

            if received_ratio == 1.0:
                expected_date = month_start + timedelta(days=np.random.randint(1, max(today.day, 2)))
            else:
                expected_date = month_start + timedelta(days=np.random.randint(max(today.day, 1), 28))

            manager = mgrs[i % len(mgrs)]

            if received_ratio == 0:
                status = "待收款"
            elif received_ratio == 1.0:
                status = "已结清"
            elif expected_date < today:
                status = "逾期"
            else:
                status = "部分收款"

            data.append({
                "分公司": company,
                "项目名称": project,
                "当月计划收款(万元)": plan_amount,
                "截止今日已收款(万元)": received_amount,
                "预计收款日期": expected_date,
                "收款责任人": manager,
                "状态": status,
                "备注": "",
            })

    return pd.DataFrame(data)


def load_data():
    if os.path.exists(DATA_FILE):
        df = pd.read_excel(DATA_FILE)
        df["预计收款日期"] = pd.to_datetime(df["预计收款日期"]).dt.date
        return df
    else:
        return init_data()


def save_data(df):
    df_to_save = df.copy()
    df_to_save["预计收款日期"] = pd.to_datetime(df_to_save["预计收款日期"])
    df_to_save.to_excel(DATA_FILE, index=False)


# ========== 页面配置 ==========
st.set_page_config(
    page_title="分公司收款跟踪管理",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)

# 自定义CSS
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #0f2b5e 0%, #1a5276 50%, #2471a3 100%);
        padding: 1.8rem 2rem;
        border-radius: 12px;
        color: white;
        margin-bottom: 1.5rem;
        text-align: center;
        box-shadow: 0 4px 15px rgba(15, 43, 94, 0.3);
    }
    .main-header h1 { margin: 0; font-size: 1.8rem; letter-spacing: 2px; }
    .main-header p { margin: 0.4rem 0 0 0; opacity: 0.85; font-size: 0.9rem; }

    .kpi-card {
        background: white;
        padding: 1.2rem 1rem;
        border-radius: 12px;
        box-shadow: 0 2px 12px rgba(0,0,0,0.06);
        text-align: center;
        border-top: 3px solid #2471a3;
        transition: transform 0.2s;
    }
    .kpi-card:hover { transform: translateY(-2px); box-shadow: 0 4px 20px rgba(0,0,0,0.1); }
    .kpi-card .label { color: #777; font-size: 0.8rem; margin-bottom: 0.4rem; }
    .kpi-card .value { font-size: 1.5rem; font-weight: 700; color: #0f2b5e; }
    .kpi-card .sub { font-size: 0.72rem; color: #aaa; margin-top: 0.3rem; }

    .section-title {
        font-size: 1.1rem;
        font-weight: 600;
        color: #0f2b5e;
        margin-bottom: 0.8rem;
        padding-bottom: 0.4rem;
        border-bottom: 2px solid #eaf2f8;
    }

    .stDataFrame { font-size: 0.85rem; }

    .progress-bar-bg {
        background: #e8eef5;
        border-radius: 6px;
        height: 10px;
        width: 100%;
        overflow: hidden;
    }
    .progress-bar-fill {
        height: 100%;
        border-radius: 6px;
        transition: width 0.3s ease;
    }

    /* Tab样式 */
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 8px 16px;
        font-size: 0.9rem;
    }
</style>
""", unsafe_allow_html=True)

# ========== 密码验证 ==========
ACCESS_CODE = "2025money"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.markdown("""
    <div style="max-width: 420px; margin: 120px auto 0 auto; text-align: center;">
        <div style="font-size: 3rem; margin-bottom: 1rem;">💰</div>
        <h2 style="color: #0f2b5e; margin-bottom: 0.3rem;">分公司收款跟踪管理</h2>
        <p style="color: #999; font-size: 0.85rem; margin-bottom: 2rem;">请输入访问密码进入系统</p>
    </div>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        pwd = st.text_input("访问密码", type="password", placeholder="请输入密码", label_visibility="collapsed")
        if st.button("🚀 进入系统", type="primary", use_container_width=True):
            if pwd == ACCESS_CODE:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("❌ 密码错误，请重新输入")
    st.stop()

# ========== 主标题 ==========
today_str = date.today().strftime("%Y年%m月%d日")
days_in_month = (date(today.year + (today.month == 12), (today.month % 12) + 1, 1) - timedelta(days=1)).day
month_str = date.today().strftime("%Y年%m月")

st.markdown(f"""
<div class="main-header">
    <h1>💰 分公司项目收款跟踪管理看板</h1>
    <p>{month_str} · 数据更新至 {today_str} · 共 6 家分公司 · {len(load_data())} 个项目</p>
</div>
""", unsafe_allow_html=True)

# ========== 加载数据 ==========
df = load_data()

# ========== 侧边栏筛选 ==========
st.sidebar.markdown("### 🔍 筛选条件")

selected_companies = st.sidebar.multiselect(
    "**选择分公司**",
    options=SUBSIDIARIES,
    default=SUBSIDIARIES,
)

selected_status = st.sidebar.multiselect(
    "**收款状态**",
    options=STATUS_OPTIONS,
    default=STATUS_OPTIONS,
)

search_keyword = st.sidebar.text_input("**🔎 搜索项目/责任人**", "", placeholder="输入关键词...")

date_range = st.sidebar.date_input(
    "**预计收款日期范围**",
    value=(date.today().replace(day=1), date.today() + timedelta(days=60)),
    format="YYYY-MM-DD",
)

# 快捷筛选
st.sidebar.markdown("---")
st.sidebar.markdown("**⚡ 快捷筛选**")
if st.sidebar.button("🔴 只看逾期项目"):
    selected_status = ["逾期"]
    st.rerun()
if st.sidebar.button("🟢 只看已结清"):
    selected_status = ["已结清"]
    st.rerun()
if st.sidebar.button("🔄 重置所有筛选"):
    selected_companies = SUBSIDIARIES
    selected_status = STATUS_OPTIONS
    search_keyword = ""
    st.rerun()

# ========== 数据筛选 ==========
filtered_df = df[
    (df["分公司"].isin(selected_companies)) &
    (df["状态"].isin(selected_status))
].copy()

if search_keyword:
    mask = filtered_df["项目名称"].str.contains(search_keyword, na=False) | \
           filtered_df["收款责任人"].str.contains(search_keyword, na=False)
    filtered_df = filtered_df[mask]

if len(date_range) == 2:
    start_date, end_date = date_range
    filtered_df = filtered_df[
        (filtered_df["预计收款日期"] >= pd.Timestamp(start_date)) &
        (filtered_df["预计收款日期"] <= pd.Timestamp(end_date))
    ]

# ========== 计算进度 ==========
filtered_df["收款进度(%)"] = (filtered_df["截止今日已收款(万元)"] / filtered_df["当月计划收款(万元)"] * 100).round(1)
filtered_df["待收金额(万元)"] = (filtered_df["当月计划收款(万元)"] - filtered_df["截止今日已收款(万元)"]).round(2)

# ========== KPI 指标卡 ==========
total_plan = filtered_df["当月计划收款(万元)"].sum()
total_received = filtered_df["截止今日已收款(万元)"].sum()
total_pending = filtered_df["待收金额(万元)"].sum()
overall_progress = (total_received / total_plan * 100) if total_plan > 0 else 0
overdue_count = len(filtered_df[filtered_df["状态"] == "逾期"])
project_count = len(filtered_df)

# 本月已过天数比例
day_of_month = date.today().day
month_progress = (day_of_month / days_in_month * 100)

col1, col2, col3, col4, col5 = st.columns(5)

cards = [
    ("📁", "跟踪项目数", f"{project_count}", "个", "#0f2b5e"),
    ("🎯", "当月计划收款", f"{total_plan:,.0f}", "万元", "#1565c0"),
    ("✅", "截止今日已收款", f"{total_received:,.0f}", "万元", "#2e7d32"),
    ("⏳", "待收金额", f"{total_pending:,.0f}", "万元", "#e65100"),
    ("📊", "整体收款进度", f"{overall_progress:.1f}%", "", "#6a1b9a"),
]

for i, (icon, label, value, unit, color) in enumerate(cards):
    with [col1, col2, col3, col4, col5][i]:
        st.markdown(f"""
        <div class="kpi-card" style="border-top-color: {color};">
            <div style="font-size: 1.5rem; margin-bottom: 0.3rem;">{icon}</div>
            <div class="label">{label}</div>
            <div class="value" style="color: {color};">{value} <span style="font-size: 0.7rem; color: #999;">{unit}</span></div>
        </div>
        """, unsafe_allow_html=True)

# 时间进度 vs 收款进度对比
st.markdown(f"""
<div style="margin: 1rem 0 1.5rem 0; display: flex; gap: 2rem; align-items: center; flex-wrap: wrap;">
    <div style="flex: 1; min-width: 250px;">
        <div style="display: flex; justify-content: space-between; font-size: 0.78rem; color: #666; margin-bottom: 3px;">
            <span>📅 本月时间进度 ({day_of_month}/{days_in_month}天)</span>
            <span>{month_progress:.1f}%</span>
        </div>
        <div class="progress-bar-bg" style="height: 8px;">
            <div class="progress-bar-fill" style="width: {month_progress}%; background: #90a4ae;"></div>
        </div>
    </div>
    <div style="flex: 1; min-width: 250px;">
        <div style="display: flex; justify-content: space-between; font-size: 0.78rem; color: #666; margin-bottom: 3px;">
            <span>💰 收款进度 vs 时间进度</span>
            <span style="color: {'#2e7d32' if overall_progress >= month_progress else '#e65100'};">
                {'▲ 超前' if overall_progress >= month_progress else '▼ 滞后'} {abs(overall_progress - month_progress):.1f}%
            </span>
        </div>
        <div class="progress-bar-bg" style="height: 8px;">
            <div class="progress-bar-fill" style="width: {overall_progress}%; background: {'#2e7d32' if overall_progress >= month_progress else '#e65100'};"></div>
        </div>
    </div>
    <div style="font-size: 0.78rem; color: #999;">
        逾期项目: <span style="color: #e53935; font-weight: bold;">{overdue_count}</span> 个
    </div>
</div>
""", unsafe_allow_html=True)

# ========== 图表 + 状态分布 ==========
st.markdown('<div class="section-title">📊 数据看板</div>', unsafe_allow_html=True)

col_chart1, col_chart2 = st.columns([3, 2])

with col_chart1:
    # 各分公司收款对比柱状图
    company_summary = filtered_df.groupby("分公司").agg(
        计划收款=("当月计划收款(万元)", "sum"),
        已收款=("截止今日已收款(万元)", "sum"),
    ).reindex(SUBSIDIARIES)

    fig, ax = plt.subplots(figsize=(10, 4.5))
    x = np.arange(len(SUBSIDIARIES))
    width = 0.35

    colors_plan = '#b3d9ff'
    colors_received = ['#2e7d32' if company_summary.loc[c, "已收款"] / company_summary.loc[c, "计划收款"] >= 0.7
                       else '#ff9800' if company_summary.loc[c, "已收款"] / company_summary.loc[c, "计划收款"] >= 0.4
                       else '#e53935' for c in SUBSIDIARIES]

    bars1 = ax.bar(x - width/2, company_summary["计划收款"], width, label='计划收款', color=colors_plan, edgecolor='white', linewidth=0.5)
    bars2 = ax.bar(x + width/2, company_summary["已收款"], width, label='已收款', color=colors_received, edgecolor='white', linewidth=0.5)

    ax.set_xticks(x)
    ax.set_xticklabels([c.replace("分公司", "") for c in SUBSIDIARIES], fontsize=9)
    ax.set_ylabel("金额（万元）", fontsize=9)
    ax.set_title("各分公司 · 计划收款 vs 已收款", fontsize=11, fontweight='bold', pad=12)
    ax.legend(fontsize=8, loc='upper right')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.grid(axis='y', alpha=0.3, linestyle='--')

    # 在柱子上标注金额
    for bar in bars1:
        height = bar.get_height()
        ax.annotate(f'{height:,.0f}', xy=(bar.get_x() + bar.get_width()/2, height),
                    xytext=(0, 3), textcoords="offset points", ha='center', fontsize=7, color='#666')
    for bar in bars2:
        height = bar.get_height()
        ax.annotate(f'{height:,.0f}', xy=(bar.get_x() + bar.get_width()/2, height),
                    xytext=(0, 3), textcoords="offset points", ha='center', fontsize=7, color='#333', fontweight='bold')

    plt.tight_layout()
    st.pyplot(fig)

with col_chart2:
    # 状态分布饼图
    status_counts = filtered_df["状态"].value_counts()
    color_map = {
        "已结清": "#43a047",
        "部分收款": "#1e88e5",
        "待收款": "#fb8c00",
        "逾期": "#e53935",
    }
    colors_pie = [color_map.get(s, "#999") for s in status_counts.index]
    labels = [f"{s}\n({status_counts[s]}个)" for s in status_counts.index]

    fig2, ax2 = plt.subplots(figsize=(6, 4.5))
    wedges, texts, autotexts = ax2.pie(
        status_counts.values,
        labels=labels,
        colors=colors_pie,
        autopct='%1.1f%%',
        startangle=90,
        textprops={'fontsize': 8},
        pctdistance=0.75,
    )
    for t in autotexts:
        t.set_fontsize(8)
        t.set_fontweight('bold')
        t.set_color('white')

    ax2.set_title("项目收款状态分布", fontsize=11, fontweight='bold', pad=12)
    plt.tight_layout()
    st.pyplot(fig2)

st.divider()

# ========== 分公司进度列表 ==========
st.markdown('<div class="section-title">🏢 各分公司收款进度</div>', unsafe_allow_html=True)

company_detail = filtered_df.groupby("分公司").agg(
    项目数=("当月计划收款(万元)", "count"),
    计划收款=("当月计划收款(万元)", "sum"),
    已收款=("截止今日已收款(万元)", "sum"),
    逾期数=("状态", lambda x: (x == "逾期").sum()),
).reset_index()
company_detail["进度(%)"] = (company_detail["已收款"] / company_detail["计划收款"] * 100).round(1)

for _, row in company_detail.iterrows():
    progress = row["进度(%)"]
    color = "#2e7d32" if progress >= 80 else "#ff9800" if progress >= 50 else "#e53935"
    bg_color = "#e8f5e9" if progress >= 80 else "#fff3e0" if progress >= 50 else "#fce4ec"

    col_a, col_b, col_c, col_d, col_e, col_f = st.columns([1.8, 1.2, 1.5, 1.5, 3, 1])
    with col_a:
        st.markdown(f"**{row['分公司']}**")
    with col_b:
        st.markdown(f"<span style='font-size: 0.8rem; color: #666;'>{int(row['项目数'])}个项目</span>", unsafe_allow_html=True)
    with col_c:
        st.markdown(f"<span style='font-size: 0.85rem;'>{row['已收款']:,.0f} / {row['计划收款']:,.0f} 万</span>", unsafe_allow_html=True)
    with col_d:
        if row["逾期数"] > 0:
            st.markdown(f"<span style='color: #e53935; font-size: 0.8rem;'>⚠️ 逾期 {int(row['逾期数'])} 个</span>", unsafe_allow_html=True)
        else:
            st.markdown(f"<span style='color: #2e7d32; font-size: 0.8rem;'>✅ 无逾期</span>", unsafe_allow_html=True)
    with col_e:
        st.markdown(f"""
        <div style="display: flex; align-items: center; gap: 8px; margin-top: 2px;">
            <div class="progress-bar-bg" style="flex: 1; background: {bg_color};">
                <div class="progress-bar-fill" style="width: {progress}%; background: {color};"></div>
            </div>
            <span style="color: {color}; font-weight: bold; font-size: 0.85rem; min-width: 48px;">{progress}%</span>
        </div>
        """, unsafe_allow_html=True)
    with col_f:
        if st.button("查看", key=f"view_{row['分公司']}", help="筛选该分公司项目"):
            st.session_state["quick_filter_company"] = row['分公司']
            st.rerun()

st.divider()

# ========== 详细数据表格 ==========
st.markdown('<div class="section-title">📋 项目收款明细</div>', unsafe_allow_html=True)

# 状态标签函数
def render_status_badge(s):
    color_map = {
        "待收款": ("#fff3e0", "#e65100"),
        "部分收款": ("#e3f2fd", "#1565c0"),
        "已结清": ("#e8f5e9", "#2e7d32"),
        "逾期": ("#fce4ec", "#c62828"),
    }
    bg, tc = color_map.get(s, ("#f5f5f5", "#333"))
    return f'<span style="background: {bg}; color: {tc}; padding: 2px 10px; border-radius: 12px; font-size: 0.75rem; font-weight: 600;">{s}</span>'

# 构建显示DataFrame
display_df = filtered_df[["分公司", "项目名称", "当月计划收款(万元)", "截止今日已收款(万元)",
                           "待收金额(万元)", "收款进度(%)", "预计收款日期", "收款责任人", "状态", "备注"]].copy()
display_df.columns = ["分公司", "项目名称", "计划收款(万)", "已收款(万)", "待收(万)", "进度(%)", "预计收款日期", "责任人", "状态", "备注"]

# 日期格式化
display_df["预计收款日期"] = display_df["预计收款日期"].apply(lambda x: x.strftime("%Y-%m-%d") if pd.notna(x) else "")

# 使用 st.dataframe 显示
st.dataframe(
    display_df,
    use_container_width=True,
    hide_index=True,
    column_config={
        "进度(%)": st.column_config.ProgressColumn(
            "收款进度",
            help="已收款占计划收款的百分比",
            format="%.1f%%",
            min_value=0,
            max_value=100,
        ),
        "状态": st.column_config.TextColumn("状态", width="small"),
        "计划收款(万)": st.column_config.NumberColumn("计划收款(万)", format="%.2f"),
        "已收款(万)": st.column_config.NumberColumn("已收款(万)", format="%.2f"),
        "待收(万)": st.column_config.NumberColumn("待收(万)", format="%.2f"),
    },
    height=380,
)

st.caption(f"共筛选出 {len(display_df)} 条记录 · 可在左侧筛选条件中调整查看范围")

st.divider()

# ========== 操作区域 ==========
st.markdown('<div class="section-title">⚙️ 数据管理</div>', unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs(["✏️ 编辑收款信息", "➕ 新增项目", "📥 导入/导出"])

with tab1:
    col_e0, col_e1 = st.columns([1, 3])
    with col_e0:
        edit_company = st.selectbox("选择分公司", options=SUBSIDIARIES, key="edit_company")
        company_projects = df[df["分公司"] == edit_company]["项目名称"].tolist()
        edit_project = st.selectbox("选择项目", options=company_projects, key="edit_project")

    if edit_project:
        proj_row = df[df["项目名称"] == edit_project].iloc[0]
        col_e1, col_e2, col_e3, col_e4 = st.columns(4)
        with col_e1:
            new_received = st.number_input(
                "已收款(万元)",
                value=float(proj_row["截止今日已收款(万元)"]),
                min_value=0.0,
                step=1.0,
                key="new_received",
            )
        with col_e2:
            new_expected = st.date_input(
                "预计收款日期",
                value=proj_row["预计收款日期"],
                key="new_expected",
            )
        with col_e3:
            new_manager = st.text_input(
                "收款责任人",
                value=proj_row["收款责任人"],
                key="new_manager",
            )
        with col_e4:
            new_status = st.selectbox(
                "状态",
                options=STATUS_OPTIONS,
                index=STATUS_OPTIONS.index(proj_row["状态"]) if proj_row["状态"] in STATUS_OPTIONS else 0,
                key="new_status",
            )

        new_note = st.text_input("备注", value=proj_row.get("备注", ""), key="new_note")

        col_btn1, col_btn2 = st.columns([1, 4])
        with col_btn1:
            if st.button("💾 保存修改", type="primary", key="save_edit"):
                idx = df[df["项目名称"] == edit_project].index[0]
                df.loc[idx, "截止今日已收款(万元)"] = new_received
                df.loc[idx, "预计收款日期"] = new_expected
                df.loc[idx, "收款责任人"] = new_manager
                df.loc[idx, "状态"] = new_status
                df.loc[idx, "备注"] = new_note
                save_data(df)
                st.success("✅ 修改已保存！")
                st.rerun()

with tab2:
    st.markdown("**填写新项目信息**")
    col_n1, col_n2 = st.columns(2)
    with col_n1:
        new_company = st.selectbox("分公司", options=SUBSIDIARIES, key="new_company")
        new_project_name = st.text_input("项目名称 *", key="new_project_name", placeholder="请输入项目名称")
        new_plan = st.number_input("当月计划收款(万元) *", min_value=0.0, step=1.0, key="new_plan")
    with col_n2:
        new_received_add = st.number_input("已收款(万元)", min_value=0.0, step=1.0, key="new_received_add", value=0.0)
        new_date_add = st.date_input("预计收款日期", key="new_date_add", value=date.today())
        new_manager_add = st.text_input("收款责任人 *", key="new_manager_add", placeholder="请输入责任人姓名")

    new_note_add = st.text_input("备注", key="new_note_add")

    if st.button("➕ 添加项目", type="primary", key="add_project"):
        if new_project_name and new_plan > 0 and new_manager_add:
            ratio = new_received_add / new_plan if new_plan > 0 else 0
            status = "已结清" if ratio >= 1 else "部分收款" if ratio > 0 else "待收款"

            new_row = pd.DataFrame([{
                "分公司": new_company,
                "项目名称": new_project_name,
                "当月计划收款(万元)": new_plan,
                "截止今日已收款(万元)": new_received_add,
                "预计收款日期": new_date_add,
                "收款责任人": new_manager_add,
                "状态": status,
                "备注": new_note_add,
            }])
            df = pd.concat([df, new_row], ignore_index=True)
            save_data(df)
            st.success(f"✅ 项目「{new_project_name}」已添加！")
            st.rerun()
        else:
            st.warning("⚠️ 请填写带 * 的必填项！")

with tab3:
    col_i1, col_i2 = st.columns(2)

    with col_i1:
        st.markdown("**📥 导出数据**")
        st.caption("导出为 Excel 文件，包含明细和汇总两个工作表")

        export_df = df.copy()
        export_df["预计收款日期"] = export_df["预计收款日期"].apply(lambda x: x.strftime("%Y-%m-%d"))
        export_df["收款进度(%)"] = (export_df["截止今日已收款(万元)"] / export_df["当月计划收款(万元)"] * 100).round(1)
        export_df["待收金额(万元)"] = (export_df["当月计划收款(万元)"] - export_df["截止今日已收款(万元)"]).round(2)

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            export_df.to_excel(writer, sheet_name="收款跟踪明细", index=False)
            summary_export = export_df.groupby("分公司").agg(
                项目数=("当月计划收款(万元)", "count"),
                计划收款总额=("当月计划收款(万元)", "sum"),
                已收款总额=("截止今日已收款(万元)", "sum"),
                待收金额总额=("待收金额(万元)", "sum"),
                收款进度平均=("收款进度(%)", "mean"),
            ).round(2)
            summary_export.to_excel(writer, sheet_name="分公司汇总")
        excel_buffer.seek(0)

        st.download_button(
            label="📊 下载 Excel 文件",
            data=excel_buffer,
            file_name=f"收款跟踪数据_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    with col_i2:
        st.markdown("**📤 导入数据**")
        st.caption("上传 Excel 文件，将替换当前数据")
        uploaded_file = st.file_uploader("选择文件", type=["xlsx"], key="upload")
        if uploaded_file is not None:
            try:
                imported_df = pd.read_excel(uploaded_file)
                required_cols = ["分公司", "项目名称", "当月计划收款(万元)", "截止今日已收款(万元)", "预计收款日期", "收款责任人"]
                if all(col in imported_df.columns for col in required_cols):
                    imported_df["预计收款日期"] = pd.to_datetime(imported_df["预计收款日期"]).dt.date
                    if "状态" not in imported_df.columns:
                        imported_df["状态"] = "待收款"
                    if "备注" not in imported_df.columns:
                        imported_df["备注"] = ""
                    save_data(imported_df)
                    st.success("✅ 数据导入成功！页面将刷新。")
                    st.rerun()
                else:
                    missing = [c for c in required_cols if c not in imported_df.columns]
                    st.error(f"⚠️ 缺少必要列: {missing}")
            except Exception as e:
                st.error(f"导入失败: {e}")

# ========== 底部 ==========
st.divider()
st.markdown(f"""
<div style="text-align: center; color: #aaa; font-size: 0.75rem; padding: 0.8rem 0;">
    💰 分公司收款跟踪管理系统 · 数据文件: {DATA_FILE} · 最后更新: {today_str}
</div>
""", unsafe_allow_html=True)
