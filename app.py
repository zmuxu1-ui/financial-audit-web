import gc
import importlib.util
import io
import os
import re
import tempfile
from typing import Dict, List, Optional, Tuple

# 强制使用非交互式 Agg 后端，防止 Web 多线程环境绘图报错
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# =============================================================================
# 1. 动态导入原始核心模块（不修改原脚本，绕过 Tkinter GUI）
# =============================================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SOURCE_SCRIPT_PATH = os.path.join(BASE_DIR, "年报数据处理.py")


def load_financial_audit_class():
    """通过 importlib 从当前目录加载 年报数据处理.py 中的 FinancialAuditApp 类。"""
    if not os.path.exists(SOURCE_SCRIPT_PATH):
        raise FileNotFoundError(f"未找到核心脚本文件: {SOURCE_SCRIPT_PATH}")
    spec = importlib.util.spec_from_file_location("annual_report_core", SOURCE_SCRIPT_PATH)
    if spec is None or spec.loader is None:
        raise ImportError(f"无法加载模块规范: {SOURCE_SCRIPT_PATH}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    # 再次确保 Agg 后端与中文字体配置生效（同时兼容 Windows 与 Streamlit Cloud Linux）
    plt.rcParams["font.sans-serif"] = [
        "SimHei",
        "Microsoft YaHei",
        "WenQuanYi Zen Hei",
        "WenQuanYi Micro Hei",
        "Noto Sans CJK SC",
        "Arial Unicode MS",
        "DejaVu Sans",
        "sans-serif",
    ]
    plt.rcParams["axes.unicode_minus"] = False
    return module.FinancialAuditApp


FinancialAuditApp = load_financial_audit_class()

METRICS_ORDER = [
    "总资产",
    "净利润",
    "毛利率",
    "净利率",
    "净资产收益率(ROE)",
    "总资产收益率(ROA)",
    "资产负债率",
    "流动比率",
    "速动比率",
    "净利润现金含量",
]

CURRENCY_METRICS = {"总资产", "净利润"}
PERCENT_METRICS = {"毛利率", "净利率", "净资产收益率(ROE)", "总资产收益率(ROA)", "资产负债率"}

# =============================================================================
# 2. 业务逻辑辅助函数（数据解析、格式化、内存导出）
# =============================================================================
def create_audit_engine() -> FinancialAuditApp:
    """绕过 Tkinter __init__ 创建 FinancialAuditApp 实例。"""
    engine = FinancialAuditApp.__new__(FinancialAuditApp)
    engine.file_paths = []
    engine.results = {}
    engine.current_fig = None
    return engine


def extract_year_key(filename: str) -> str:
    """按原脚本规则从文件名中提取 4 位年份。"""
    match = re.search(r"(\d{4})", filename)
    return f"{match.group(1)}年" if match else filename


def sort_year_keys(keys: List[str]) -> List[str]:
    """按年份数字升序排列，无年份数字的项排在后面。"""
    def _sort_key(k: str) -> Tuple[int, str]:
        digits = re.sub(r"\D", "", k)
        return (int(digits), k) if digits else (999999, k)

    return sorted(keys, key=_sort_key)


def format_metric_value(metric: str, val: float) -> str:
    """与原脚本 export_excel 保持完全一致的指标格式化口径。"""
    if metric in CURRENCY_METRICS:
        return f"¥{val:,.2f}"
    if metric in PERCENT_METRICS:
        return f"{val:.2%}"
    return f"{val:.2f}"


def format_compact_currency(val: float) -> str:
    """用于 KPI 卡片的大额货币友好展示（亿元/万元）。"""
    abs_v = abs(val)
    if abs_v >= 1e8:
        return f"¥{val / 1e8:,.2f} 亿"
    if abs_v >= 1e4:
        return f"¥{val / 1e4:,.2f} 万"
    return f"¥{val:,.2f}"


def process_uploaded_files(uploaded_files) -> Tuple[Dict[str, dict], List[Tuple[str, str]], List[str]]:
    """
    将上传的 Excel 文件写入临时目录，调用原类 process_file 解析并返回结果。
    返回: (results_dict, loaded_records[(year_key, filename)], errors)
    """
    engine = create_audit_engine()
    results: Dict[str, dict] = {}
    loaded_records: List[Tuple[str, str]] = []
    errors: List[str] = []

    for uf in uploaded_files:
        fname = uf.name
        ext = os.path.splitext(fname)[1].lower() or ".xlsx"
        year_key = extract_year_key(fname)

        tmp_path = None
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
                tmp.write(uf.getvalue())
                tmp_path = tmp.name

            results[year_key] = engine.process_file(tmp_path)
            loaded_records.append((year_key, fname))
        except Exception as exc:
            errors.append(f"解析文件 `{fname}` 失败：{exc}")
        finally:
            if tmp_path and os.path.exists(tmp_path):
                gc.collect()
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    return results, loaded_records, errors


def build_comparison_dataframe(results: Dict[str, dict], years: List[str]) -> pd.DataFrame:
    """构建多年期审计复核比较表 DataFrame（含指标值、计算过程/公式、一级数据出处）。"""
    rows = []
    for metric in METRICS_ORDER:
        row = {"财务指标项目": metric}
        for y in years:
            val, calc, src = results[y].get(metric, (0.0, "N/A", "N/A"))
            row[f"{y}-指标值"] = format_metric_value(metric, val)
            row[f"{y}-计算过程/公式"] = calc
            row[f"{y}-一级数据出处"] = src
        rows.append(row)
    return pd.DataFrame(rows)


def build_single_year_dataframe(results: Dict[str, dict], year: str) -> pd.DataFrame:
    """构建单年度审计复核明细表，便于清晰查看公式与单元格坐标出处。"""
    rows = []
    for metric in METRICS_ORDER:
        val, calc, src = results[year].get(metric, (0.0, "N/A", "N/A"))
        rows.append(
            {
                "财务指标项目": metric,
                "指标值": format_metric_value(metric, val),
                "计算过程 / 公式": calc,
                "一级数据出处（Sheet 与单元格坐标）": src,
            }
        )
    return pd.DataFrame(rows)


def generate_excel_bytes(results: Dict[str, dict], years: List[str]) -> bytes:
    """在内存中按原脚本 export_excel 的深海蓝表头样式生成 .xlsx 审计复核比较表。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "审计指标复核比较表"

    font_header = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    font_metric = Font(name="Microsoft YaHei", size=10, bold=True, color="1F4E79")
    font_data = Font(name="Microsoft YaHei", size=9)

    fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    fill_zebra = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    thin_border = Border(
        left=Side(style="thin", color="E0E0E0"),
        right=Side(style="thin", color="E0E0E0"),
        top=Side(style="thin", color="E0E0E0"),
        bottom=Side(style="thin", color="E0E0E0"),
    )

    headers = ["财务指标项目"]
    for y in years:
        headers.extend([f"{y}-指标值", f"{y}-计算过程/公式", f"{y}-一级数据出处"])

    ws.append(headers)
    ws.row_dimensions[1].height = 28

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx, metric in enumerate(METRICS_ORDER, start=2):
        row_data = [metric]
        for y in years:
            val, calc, src = results[y].get(metric, (0.0, "N/A", "N/A"))
            val_str = format_metric_value(metric, val)
            row_data.extend([val_str, calc, src])

        ws.append(row_data)
        row_fill = fill_zebra if row_idx % 2 == 0 else fill_white
        for col_idx in range(1, len(row_data) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.fill = row_fill
            c.border = thin_border
            c.font = font_metric if col_idx == 1 else font_data
            if col_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif (col_idx - 1) % 3 == 1:
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 50)

    ws.freeze_panes = "B2"

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def generate_hd_chart_png(results: Dict[str, dict], dpi: int = 300) -> bytes:
    """调用原类 generate_chart_figure 在内存中导出 300 DPI 高清 PNG。"""
    engine = create_audit_engine()
    engine.results = results
    fig = engine.generate_chart_figure(dpi=dpi)
    buf = io.BytesIO()
    try:
        fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight", facecolor="white")
    finally:
        plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


# =============================================================================
# 3. 页面配置与明亮商务风 CSS 样式
# =============================================================================
st.set_page_config(
    page_title="年报财务数据审计与风控分析系统",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def inject_custom_css():
    st.markdown(
        """
        <style>
        /* 全局背景与字体：浅灰蓝底 + 深海蓝主色 */
        .stApp {
            background-color: #F3F6FA;
            font-family: "Microsoft YaHei", "PingFang SC", "Segoe UI", sans-serif;
            color: #1E293B;
        }

        /* 主容器间距优化 */
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2.5rem;
            max-width: 1440px;
        }

        /* 侧边栏样式 */
        section[data-testid="stSidebar"] {
            background-color: #FFFFFF;
            border-right: 1px solid #E2E8F0;
        }
        .sidebar-brand {
            background: linear-gradient(135deg, #1B365D 0%, #274C7E 100%);
            color: #FFFFFF;
            padding: 1.15rem 1rem;
            border-radius: 12px;
            margin-bottom: 1.2rem;
            box-shadow: 0 4px 12px rgba(27, 54, 93, 0.15);
        }
        .sidebar-brand-title {
            font-size: 1.05rem;
            font-weight: 700;
            letter-spacing: 0.5px;
            margin: 0;
            line-height: 1.4;
        }
        .sidebar-brand-sub {
            font-size: 0.78rem;
            color: #CBD5E1;
            margin-top: 0.3rem;
        }

        /* 顶部页眉卡片 */
        .hero-header {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 5px solid #1B365D;
            border-radius: 12px;
            padding: 1.25rem 1.6rem;
            margin-bottom: 1.2rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 0.8rem;
        }
        .hero-title {
            font-size: 1.5rem;
            font-weight: 700;
            color: #1B365D;
            margin: 0;
        }
        .hero-subtitle {
            font-size: 0.9rem;
            color: #64748B;
            margin-top: 0.25rem;
        }
        .status-pill-ready {
            display: inline-block;
            background-color: #EBF4FF;
            color: #1B365D;
            border: 1px solid #BFDBFE;
            font-size: 0.78rem;
            font-weight: 600;
            padding: 0.25rem 0.7rem;
            border-radius: 999px;
        }
        .status-pill-dev {
            display: inline-block;
            background-color: #FEF3C7;
            color: #92400E;
            border: 1px solid #FDE68A;
            font-size: 0.78rem;
            font-weight: 600;
            padding: 0.25rem 0.7rem;
            border-radius: 999px;
        }

        /* 通用纯白内容卡片 */
        .white-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 1.25rem 1.4rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            margin-bottom: 1rem;
        }

        /* KPI 卡片 */
        .kpi-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 4px solid #1B365D;
            border-radius: 12px;
            padding: 1.1rem 1.2rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            height: 100%;
        }
        .kpi-card-risk {
            border-top: 4px solid #DC2626 !important;
            background: linear-gradient(180deg, #FFFBFB 0%, #FFFFFF 45%);
        }
        .kpi-label {
            font-size: 0.85rem;
            font-weight: 600;
            color: #475569;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .kpi-year-tag {
            font-size: 0.72rem;
            color: #64748B;
            background: #F1F5F9;
            padding: 0.1rem 0.45rem;
            border-radius: 6px;
        }
        .kpi-value {
            font-size: 1.65rem;
            font-weight: 700;
            color: #0F172A;
            margin: 0.45rem 0 0.25rem 0;
            line-height: 1.2;
        }
        .kpi-sub {
            font-size: 0.78rem;
            color: #64748B;
            margin-bottom: 0.45rem;
        }
        .kpi-delta-up {
            font-size: 0.8rem;
            font-weight: 600;
            color: #0F766E;
        }
        .kpi-delta-down {
            font-size: 0.8rem;
            font-weight: 600;
            color: #B45309;
        }
        .kpi-delta-flat {
            font-size: 0.8rem;
            color: #64748B;
        }
        .risk-badge-danger {
            display: inline-block;
            margin-top: 0.45rem;
            background-color: #FEF2F2;
            color: #B91C1C;
            border: 1px solid #FECACA;
            font-size: 0.76rem;
            font-weight: 700;
            padding: 0.2rem 0.55rem;
            border-radius: 6px;
        }
        .risk-badge-safe {
            display: inline-block;
            margin-top: 0.45rem;
            background-color: #ECFDF5;
            color: #047857;
            border: 1px solid #A7F3D0;
            font-size: 0.76rem;
            font-weight: 600;
            padding: 0.2rem 0.55rem;
            border-radius: 6px;
        }

        /* 按钮深海蓝主色 */
        .stDownloadButton > button, .stButton > button {
            background-color: #1B365D;
            color: #FFFFFF;
            border: none;
            border-radius: 8px;
            font-weight: 600;
            padding: 0.45rem 1.1rem;
            transition: background-color 0.2s ease;
        }
        .stDownloadButton > button:hover, .stButton > button:hover {
            background-color: #274C7E;
            color: #FFFFFF;
        }

        /* Tabs 美化 */
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.5rem;
            background-color: #FFFFFF;
            padding: 0.4rem 0.6rem;
            border-radius: 10px;
            border: 1px solid #E2E8F0;
        }
        .stTabs [data-baseweb="tab"] {
            border-radius: 8px;
            padding: 0.45rem 1.1rem;
            font-weight: 600;
            color: #475569;
        }
        .stTabs [aria-selected="true"] {
            background-color: #1B365D !important;
            color: #FFFFFF !important;
        }

        /* 已加载文件标签 */
        .file-chip {
            display: inline-block;
            background: #F1F5F9;
            border: 1px solid #CBD5E1;
            color: #1B365D;
            border-radius: 8px;
            padding: 0.25rem 0.65rem;
            margin: 0.2rem 0.35rem 0.2rem 0;
            font-size: 0.82rem;
            font-weight: 500;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


inject_custom_css()

# =============================================================================
# 4. 左侧导航栏（Sidebar）
# =============================================================================
MENU_ANNUAL = "📊 年报财务审计分析  [已成型]"
MENU_CONTRACT = "📄 合同智能检索"
MENU_OCR = "🔄 OCR 协议对账"
MENU_PDF = "📑 PDF 证据归档"

with st.sidebar:
    st.markdown(
        """
        <div class="sidebar-brand">
            <div class="sidebar-brand-title">🏛️ 审计与财务自动化工作台</div>
            <div class="sidebar-brand-sub">Financial Audit & Risk Control Suite</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    selected_module = st.radio(
        "功能模块导航",
        options=[MENU_ANNUAL, MENU_CONTRACT, MENU_OCR, MENU_PDF],
        index=0,
        label_visibility="collapsed",
    )

    st.markdown("---")
    st.markdown(
        """
        <div style="font-size: 0.8rem; color: #64748B; line-height: 1.7;">
            <strong style="color:#1B365D;">模块状态说明</strong><br/>
            • <span style="color:#047857; font-weight:600;">已成型</span>：年报财务审计分析<br/>
            • <span style="color:#B45309; font-weight:600;">持续迭代中</span>：合同检索 / OCR 对账 / PDF 归档<br/><br/>
            <strong style="color:#1B365D;">计算内核</strong><br/>
            复用 <code>年报数据处理.py</code> 原始解析与指标口径，确保 Web 端与桌面端 100% 一致。
        </div>
        """,
        unsafe_allow_html=True,
    )

# =============================================================================
# 5. 未成型模块状态卡片渲染函数
# =============================================================================
def render_placeholder_module(icon: str, title: str, purpose: str, planned_items: List[str]):
    st.markdown(
        f"""
        <div class="hero-header">
            <div>
                <div class="hero-title">{icon} {title}</div>
                <div class="hero-subtitle">审计与财务自动化工作台 · 扩展业务模块</div>
            </div>
            <div><span class="status-pill-dev">⏳ 持续迭代中</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    items_html = "".join(
        f"<li style='margin-bottom:0.45rem; color:#334155;'>{item}</li>" for item in planned_items
    )
    st.markdown(
        f"""
        <div class="white-card" style="max-width: 820px;">
            <div style="display:flex; align-items:center; justify-content:space-between; margin-bottom:0.8rem;">
                <span style="font-size:1.1rem; font-weight:700; color:#1B365D;">模块开发用途说明</span>
                <span class="status-pill-dev">持续迭代中</span>
            </div>
            <p style="color:#475569; line-height:1.75; margin-bottom:1rem;">{purpose}</p>
            <div style="background:#F8FAFC; border:1px solid #E2E8F0; border-radius:8px; padding:0.9rem 1.1rem;">
                <div style="font-size:0.88rem; font-weight:700; color:#1B365D; margin-bottom:0.5rem;">规划能力方向</div>
                <ul style="margin:0; padding-left:1.2rem; font-size:0.88rem;">
                    {items_html}
                </ul>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# =============================================================================
# 6. KPI 概览卡渲染
# =============================================================================
def compute_yoy_text(
    curr: float,
    prev: Optional[float],
    mode: str = "pct",
) -> Tuple[str, str]:
    """
    计算同比展示文案及 CSS 类名。
    mode:
      - 'pct': 相对增长率 (如总资产、净利润)
      - 'pp': 百分点变动 (如资产负债率)
      - 'diff': 绝对值变动 (如净利润现金含量)
    """
    if prev is None:
        return "— 仅单年数据，无同比基数", "kpi-delta-flat"

    diff = curr - prev
    if abs(diff) < 1e-9:
        return "▬ 同比持平", "kpi-delta-flat"

    arrow = "▲" if diff > 0 else "▼"
    css_class = "kpi-delta-up" if diff > 0 else "kpi-delta-down"

    if mode == "pct":
        if abs(prev) < 1e-9:
            return f"{arrow} 上年基数为 0", "kpi-delta-flat"
        rate = diff / abs(prev)
        return f"{arrow} 同比 {rate:+.2%}", css_class
    if mode == "pp":
        # 资产负债率上升偏风险、下降偏利好
        css_class = "kpi-delta-down" if diff > 0 else "kpi-delta-up"
        return f"{arrow} 同比 {diff * 100:+.2f} 个百分点", css_class
    return f"{arrow} 同比 {diff:+.2f}", css_class


def render_kpi_cards(results: Dict[str, dict], years: List[str]):
    latest_year = years[-1]
    prev_year = years[-2] if len(years) >= 2 else None

    latest_data = results[latest_year]
    prev_data = results[prev_year] if prev_year else None

    ta_curr = latest_data["总资产"][0]
    ta_prev = prev_data["总资产"][0] if prev_data else None
    ta_delta, ta_cls = compute_yoy_text(ta_curr, ta_prev, mode="pct")

    np_curr = latest_data["净利润"][0]
    np_prev = prev_data["净利润"][0] if prev_data else None
    np_delta, np_cls = compute_yoy_text(np_curr, np_prev, mode="pct")

    al_curr = latest_data["资产负债率"][0]
    al_prev = prev_data["资产负债率"][0] if prev_data else None
    al_delta, al_cls = compute_yoy_text(al_curr, al_prev, mode="pp")
    al_is_risk = al_curr > 0.60

    ocf_curr = latest_data["净利润现金含量"][0]
    ocf_prev = prev_data["净利润现金含量"][0] if prev_data else None
    ocf_delta, ocf_cls = compute_yoy_text(ocf_curr, ocf_prev, mode="diff")
    ocf_is_risk = ocf_curr < 1.0

    c1, c2, c3, c4 = st.columns(4, gap="medium")

    with c1:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">
                    <span>总资产</span>
                    <span class="kpi-year-tag">{latest_year}</span>
                </div>
                <div class="kpi-value">{format_compact_currency(ta_curr)}</div>
                <div class="kpi-sub">精确值：¥{ta_curr:,.2f}</div>
                <div class="{ta_cls}">{ta_delta}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c2:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">
                    <span>净利润</span>
                    <span class="kpi-year-tag">{latest_year}</span>
                </div>
                <div class="kpi-value">{format_compact_currency(np_curr)}</div>
                <div class="kpi-sub">精确值：¥{np_curr:,.2f}</div>
                <div class="{np_cls}">{np_delta}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c3:
        risk_card_cls = "kpi-card kpi-card-risk" if al_is_risk else "kpi-card"
        badge_html = (
            '<div class="risk-badge-danger">⚠️ 高杠杆风险（> 60% 警戒线）</div>'
            if al_is_risk
            else '<div class="risk-badge-safe">✓ 处于安全区间（≤ 60%）</div>'
        )
        st.markdown(
            f"""
            <div class="{risk_card_cls}">
                <div class="kpi-label">
                    <span>资产负债率</span>
                    <span class="kpi-year-tag">{latest_year}</span>
                </div>
                <div class="kpi-value">{al_curr:.2%}</div>
                <div class="{al_cls}">{al_delta}</div>
                {badge_html}
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c4:
        risk_card_cls = "kpi-card kpi-card-risk" if ocf_is_risk else "kpi-card"
        badge_html = (
            '<div class="risk-badge-danger">⚠️ 现金保障不足（< 1.0 红线）</div>'
            if ocf_is_risk
            else '<div class="risk-badge-safe">✓ 现金流保障良好（≥ 1.0）</div>'
        )
        st.markdown(
            f"""
            <div class="{risk_card_cls}">
                <div class="kpi-label">
                    <span>净利润现金含量</span>
                    <span class="kpi-year-tag">{latest_year}</span>
                </div>
                <div class="kpi-value">{ocf_curr:.2f}</div>
                <div class="{ocf_cls}">{ocf_delta}</div>
                {badge_html}
            </div>
            """,
            unsafe_allow_html=True,
        )


# =============================================================================
# 7. 年报财务审计分析主工作区
# =============================================================================
def render_annual_report_module():
    st.markdown(
        """
        <div class="hero-header">
            <div>
                <div class="hero-title">📊 年报财务数据审计与风控分析系统</div>
                <div class="hero-subtitle">自动识别多年度三张主表 · 10 项核心指标溯源计算 · 风控红线预警与一键底稿导出</div>
            </div>
            <div><span class="status-pill-ready">● 已成型模块</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 上传区
    with st.container():
        st.markdown("##### 📂 年报数据上传区")
        uploaded_files = st.file_uploader(
            "拖拽或点击选择多个年度财务报表（支持 .xlsx / .xls，系统将按文件名自动识别 4 位年份，如 2021年报.xlsx ~ 2025年报.xlsx）",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="annual_report_uploader",
        )

    if not uploaded_files:
        st.markdown(
            """
            <div class="white-card" style="margin-top: 0.8rem;">
                <div style="font-size:1.05rem; font-weight:700; color:#1B365D; margin-bottom:0.6rem;">
                    快速开始使用指南
                </div>
                <div style="color:#475569; font-size:0.9rem; line-height:1.8;">
                    1. 请在上方上传 <strong>1 个或多个</strong> 企业年报 Excel 文件（<code>.xlsx</code> 或 <code>.xls</code>），建议文件名包含 4 位年份（例如 <code>2021年报.xlsx</code>、<code>2022年报.xlsx</code>）。<br/>
                    2. 系统将自动识别 <strong>资产负债表 / 利润表 / 现金流量表</strong>，精确记录每个一级数据的 Sheet 名称与单元格坐标。<br/>
                    3. 上传完成后自动生成：<strong>最新年度 KPI 与风控预警卡</strong>、<strong>2×3 核心指标风控趋势看板</strong>、<strong>多年期审计复核比较表</strong>，并支持 <strong>300 DPI 高清趋势图</strong> 与 <strong>深海蓝标准格式 Excel 复核表</strong> 一键下载。
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        return

    with st.spinner("正在解析年报三张主表并执行审计风控计算..."):
        results, loaded_records, errors = process_uploaded_files(uploaded_files)

    for err in errors:
        st.error(err)

    if not results:
        st.warning("未能成功解析任何年报文件，请检查上传的 Excel 文件格式是否正确。")
        return

    sorted_years = sort_year_keys(list(results.keys()))

    # 已识别文件概览 + 一键导出 Excel 按钮
    info_col, export_col = st.columns([3.2, 1.2], vertical_alignment="center")
    with info_col:
        chips_html = "".join(
            f'<span class="file-chip">📄 {y} · {fname}</span>'
            for y, fname in sorted(loaded_records, key=lambda x: sort_year_keys([x[0]])[0])
        )
        st.markdown(
            f'<div style="margin: 0.25rem 0 0.75rem 0;">{chips_html}</div>',
            unsafe_allow_html=True,
        )
    with export_col:
        excel_bytes = generate_excel_bytes(results, sorted_years)
        excel_filename = (
            f"审计指标复核比较表_{sorted_years[0]}-{sorted_years[-1]}.xlsx"
            if len(sorted_years) > 1
            else f"审计指标复核比较表_{sorted_years[0]}.xlsx"
        )
        st.download_button(
            label="📥 一键导出 Excel 复核表",
            data=excel_bytes,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # 顶部 KPI 概览卡
    st.markdown("##### 🎯 最新年度核心指标与风控预警")
    render_kpi_cards(results, sorted_years)
    st.markdown("<div style='height: 1rem;'></div>", unsafe_allow_html=True)

    # 主分析 Tabs
    tab1, tab2 = st.tabs(["📈 核心指标风控趋势看板", "📋 多年期审计复核比较表"])

    # Tab 1: 2x3 趋势图 + 300 DPI PNG 下载
    with tab1:
        st.markdown(
            """
            <div style="font-size:0.88rem; color:#64748B; margin: 0.4rem 0 0.8rem 0;">
                以下 2×3 风控趋势看板直接调用原脚本 <code>generate_chart_figure</code> 生成，内置资产负债率 60% 警戒线、短期偿债安全线（1.0）及净利润现金含量红线（1.0）。
            </div>
            """,
            unsafe_allow_html=True,
        )
        try:
            engine = create_audit_engine()
            engine.results = results
            fig = engine.generate_chart_figure(dpi=120)
            st.pyplot(fig, use_container_width=True)
            plt.close(fig)

            png_bytes = generate_hd_chart_png(results, dpi=300)
            btn_col, _ = st.columns([1.4, 3.6])
            with btn_col:
                st.download_button(
                    label="🖼️ 下载 300 DPI 高清趋势图 (PNG)",
                    data=png_bytes,
                    file_name="年报核心财务指标趋势分析图.png",
                    mime="image/png",
                    use_container_width=True,
                )
        except Exception as exc:
            st.error(f"趋势图渲染失败（请确认上传文件名包含规范的 4 位年份）：{exc}")

    # Tab 2: 多年期审计复核比较表
    with tab2:
        view_col1, view_col2 = st.columns([2, 2], vertical_alignment="center")
        with view_col1:
            view_mode = st.radio(
                "表格展示模式",
                options=["多年期全量横向对比", "按单年度明细核查"],
                horizontal=True,
            )
        with view_col2:
            selected_year = None
            if view_mode == "按单年度明细核查":
                selected_year = st.selectbox(
                    "选择核查年度",
                    options=list(reversed(sorted_years)),
                    index=0,
                )

        if view_mode == "多年期全量横向对比":
            df_compare = build_comparison_dataframe(results, sorted_years)
            st.dataframe(
                df_compare,
                use_container_width=True,
                hide_index=True,
                height=410,
            )
        else:
            df_single = build_single_year_dataframe(results, selected_year)
            st.dataframe(
                df_single,
                use_container_width=True,
                hide_index=True,
                height=410,
            )


# =============================================================================
# 8. 路由分发
# =============================================================================
if selected_module == MENU_ANNUAL:
    render_annual_report_module()
elif selected_module == MENU_CONTRACT:
    render_placeholder_module(
        icon="📄",
        title="合同智能检索",
        purpose="面向批量 Word/文本合同档案，提供按签订日期区间、合同编号及关键主体词的快速穿透检索能力，辅助审计人员高效定位标的合同。",
        planned_items=[
            "支持多目录合同文件批量索引与合同编号/签署日期自动抽取",
            "按日期区间、合同编号与关键字组合条件实时过滤",
            "检索结果清单汇总展示与一键导出台账",
        ],
    )
elif selected_module == MENU_OCR:
    render_placeholder_module(
        icon="🔄",
        title="OCR 协议对账",
        purpose="面向扫描件协议、回单与财务台账之间的交叉核验场景，自动比对协议关键金额、日期与账面记录差异，定位异常勾稽项。",
        planned_items=[
            "协议与明细表字段自动匹配及差异项高亮标记",
            "支持对账规则配置与核对底稿自动生成",
            "异常差异条目复核跟踪与归档",
        ],
    )
elif selected_module == MENU_PDF:
    render_placeholder_module(
        icon="📑",
        title="PDF 证据归档",
        purpose="面向审计证据清单整理与合规归档需求，提供多份 PDF 证据材料按序合并、页码编排及统一审计水印加注能力。",
        planned_items=[
            "按证据清单顺序自动排序并合并多份 PDF 附件",
            "支持自定义透明水印文字、角度与密度批量加注",
            "一键输出带目录索引的标准归档 PDF 文件",
        ],
    )
