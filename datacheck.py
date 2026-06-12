import streamlit as st
import pandas as pd
import numpy as np
import io
import unicodedata
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ===================== 页面配置 =====================
st.set_page_config(page_title="效能指标自动化平台", layout="wide", page_icon="📊")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
.main .block-container { padding-top: 1.2rem; padding-bottom: 2rem; max-width: 1400px; }
section[data-testid="stSidebar"] {
    background: linear-gradient(160deg, #ffffff 0%, #f0f4ff 100%);
    border-right: 1px solid #dde3f0;
}
section[data-testid="stSidebar"] * { color: #2d3a5a !important; }
section[data-testid="stSidebar"] .stMarkdown h3 {
    color: #4f6ef7 !important; font-size: 0.78rem;
    text-transform: uppercase; letter-spacing: 0.12em; margin-bottom: 0.3rem;
}
section[data-testid="stSidebar"] hr { border-color: #dde3f0 !important; }
section[data-testid="stSidebar"] label { color: #4a5680 !important; font-size: 0.82rem !important; }
div.stButton > button {
    background: linear-gradient(135deg, #4f6ef7 0%, #7c4ff7 100%);
    color: white !important; height: 3rem; font-size: 15px; font-weight: 700;
    width: 100%; border: none; border-radius: 8px;
    box-shadow: 0 4px 14px rgba(79,110,247,0.4); transition: all 0.2s ease;
}
div.stButton > button:hover {
    background: linear-gradient(135deg, #6a83f8 0%, #9066f8 100%);
    box-shadow: 0 6px 20px rgba(79,110,247,0.55); transform: translateY(-1px);
}
div.stDownloadButton > button {
    background: linear-gradient(135deg, #00c07f 0%, #00967f 100%);
    color: white !important; height: 2.8rem; font-size: 14px; font-weight: 600;
    width: 100%; border: none; border-radius: 8px;
    box-shadow: 0 4px 12px rgba(0,192,127,0.35); transition: all 0.2s ease;
}
div.stDownloadButton > button:hover {
    background: linear-gradient(135deg, #00d48e 0%, #00aa8e 100%); transform: translateY(-1px);
}
div[data-testid="stDataFrame"] {
    border-radius: 10px; overflow: hidden;
    border: 1px solid #e2e8f4; box-shadow: 0 2px 16px rgba(0,0,0,0.06);
}
div[data-testid="stAlert"] { border-radius: 8px; }
.page-header {
    background: linear-gradient(135deg, #4f6ef7 0%, #7c4ff7 60%, #c84ff7 100%);
    border-radius: 14px; padding: 1.6rem 2rem; margin-bottom: 1.4rem;
    box-shadow: 0 4px 24px rgba(79,110,247,0.3);
}
.page-header h1 { color: #fff; font-size: 1.7rem; font-weight: 700; margin: 0 0 0.3rem 0; }
.page-header p  { color: #e0e8ff; font-size: 0.92rem; margin: 0; }
.section-title {
    font-size: 0.85rem; font-weight: 700; color: #4f6ef7;
    text-transform: uppercase; letter-spacing: 0.1em;
    border-left: 3px solid #7c4ff7; padding-left: 0.6rem; margin: 1rem 0 0.6rem 0;
}
section[data-testid="stSidebar"] .stMarkdown p { color: #4a5680 !important; font-size: 0.85rem !important; }
span[data-baseweb="tag"] {
    background-color: #ede9fe !important; border: 1px solid #7c4ff7 !important;
    border-radius: 6px !important; padding: 2px 8px !important;
}
span[data-baseweb="tag"] span { color: #5b21b6 !important; font-size: 0.82rem !important; font-weight: 600 !important; }
span[data-baseweb="tag"] button { color: #7c4ff7 !important; }
div[data-baseweb="select"] { background: #ffffff !important; border-radius: 8px !important; }
div[data-baseweb="select"] > div { border-color: #c4b5fd !important; border-radius: 8px !important; background: #ffffff !important; }
</style>
""", unsafe_allow_html=True)

# ===================== session_state 初始化（只在首次运行时） =====================
if "show_incon_page" not in st.session_state:
    st.session_state["show_incon_page"] = False
if "df_incon" not in st.session_state:
    st.session_state["df_incon"] = pd.DataFrame()
if "df_compare" not in st.session_state:
    st.session_state["df_compare"] = pd.DataFrame()

# ===================== 不一致详情页优先渲染（必须在主体内容之前） =====================
# ===================== 不一致详情页优先渲染 =====================
if st.session_state.get("show_incon_page", False):
    df_incon_ss = st.session_state.get("df_incon", pd.DataFrame())

    st.markdown("""
<div class='page-header'>
  <h1>🔍 不一致数据详情透视面板</h1>
  <p>以下为我方计算结果与开发方计算结果存在差异的全量明细</p>
</div>
""", unsafe_allow_html=True)

    if not df_incon_ss.empty:
        level_col = "组织层级" if "组织层级" in df_incon_ss.columns else df_incon_ss.columns[1]
        available_levels = sorted(df_incon_ss[level_col].dropna().unique().tolist())
        col_filter, col_reset = st.columns([4, 1])
        with col_filter:
            sel_levels = st.multiselect(
                "🌿 按组织层级筛选",
                options=available_levels,
                default=available_levels
            )
        with col_reset:
            st.write("")
            if st.button("← 返回主页面"):
                st.session_state["show_incon_page"] = False
                st.rerun()

        df_filtered = df_incon_ss[df_incon_ss[level_col].isin(sel_levels)]
        st.markdown(f"💡 当前共 **{len(df_filtered)}** 条差异明细")
        st.dataframe(df_filtered, use_container_width=True, height=500, hide_index=True)

        out_diff = io.BytesIO()
        with pd.ExcelWriter(out_diff, engine="openpyxl") as w_diff:
            df_filtered.to_excel(w_diff, sheet_name="不一致数据核查明细", index=False)
        st.download_button(
            label="📥 下载不一致数据明细.xlsx",
            data=out_diff.getvalue(),
            file_name="不一致数据核查明细.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.warning("⚠️ 未找到不一致数据，请先执行计算。")
        if st.button("← 返回主页面"):
            st.session_state["show_incon_page"] = False
            st.rerun()
    st.stop()

# ===================== 主页面 header =====================
st.markdown("""
<div class="page-header">
  <h1>📊 效能多维指标自动化平台</h1>
  <p>支持四级组织维度 · 精益 / 敏捷双模式 · 自动汇总 & 比对核查 · 一键导出</p>
</div>
""", unsafe_allow_html=True)

# ===================== 侧边栏 =====================
st.sidebar.markdown("### 🗓 统计区间")
current_time  = pd.Timestamp.now()
default_start = pd.Timestamp(current_time.year, 1, 1)
default_end   = pd.Timestamp(current_time.year, current_time.month, 1)
start_date_input = st.sidebar.date_input("统计起点", default_start)
end_date_input   = st.sidebar.date_input("统计终点", default_end)
start_timestamp  = pd.to_datetime(start_date_input)
end_timestamp    = pd.to_datetime(end_date_input)
start_year_month = start_timestamp.strftime("%Y-%m")
end_year_month   = end_timestamp.strftime("%Y-%m")
months_diff = (end_date_input.year - start_date_input.year) * 12 + (end_date_input.month - start_date_input.month)
months_diff = max(1, months_diff)
st.sidebar.markdown(f"📆 **统计月份数：** `{months_diff}` 个月")
st.sidebar.markdown("---")

st.sidebar.markdown("### 📂 组织层级筛选")
selected_levels = st.sidebar.multiselect(
    "选择展示层级（可多选）",
    options=["一级部", "二级部", "小组", "分队"],
    default=["一级部", "二级部", "小组", "分队"]
)
st.sidebar.markdown("---")

st.sidebar.markdown("### 📁 基础数据文件")
file_main     = st.sidebar.file_uploader("① 主表_用户故事度量明细表", type=["xlsx"])
file_users    = st.sidebar.file_uploader("② 附表1_人数统计表",       type=["xlsx"])
file_incident = st.sidebar.file_uploader("③ 附表2_生产事件报表",     type=["xlsx"])
st.sidebar.markdown("---")

st.sidebar.markdown("### 📋 开发计算结果文件")
file_dev1 = st.sidebar.file_uploader("④ 附件3_关键结果指标报表", type=["xlsx"])
file_dev2 = st.sidebar.file_uploader("⑤ 附件4_分队小组结果指标报表", type=["xlsx"])

upload_status = sum([file_main is not None, file_users is not None, file_incident is not None])
status_color  = ["#e74c3c", "#f39c12", "#f39c12", "#00c07f"][upload_status]
status_label  = ["未上传", "已上传 1/3", "已上传 2/3", "全部就绪 ✓"][upload_status]
st.sidebar.markdown(
    f'<div style="text-align:center;padding:6px 10px;border-radius:6px;'
    f'background:{status_color}22;border:1px solid {status_color}55;'
    f'color:{status_color};font-size:0.82rem;font-weight:600;margin-bottom:10px">'
    f'{status_label}</div>', unsafe_allow_html=True
)
st.sidebar.markdown("---")


# ===================== 工具函数 =====================
def find_fuzzy_column(df, keyword):
    if df is None or len(df) == 0:
        return None
    keyword_clean = unicodedata.normalize('NFKC', keyword).strip().replace(" ", "")
    for col in df.columns:
        col_clean = unicodedata.normalize('NFKC', str(col)).strip().replace(" ", "")
        if keyword_clean in col_clean:
            return col
    return None


def style_table(df):
    styles = []
    for i, row in df.iterrows():
        row_styles = []
        is_even  = i % 2 == 0
        base_bg  = "#ffffff" if is_even else "#f9f8ff"
        is_total = row["实施模式"] == "合计"
        for col in df.columns:
            base = f"background-color: {base_bg};"
            if col == "序号":
                row_styles.append(base + "color: #c4c4d4; font-size: 12px; text-align: center;")
            elif col in ["归属一级部", "归属二级部", "归属小组"]:
                row_styles.append(base + "color: #9ca3af; font-size: 12px; text-align: center;")
            elif col == "组织名称":
                w = "700" if is_total else "400"
                row_styles.append(base + f"color: #1a202c; font-weight: {w};")
            elif col == "组织层级":
                row_styles.append(base + "color: #6d28d9; font-weight: 600; text-align: center;")
            elif col == "实施模式":
                fg = "#1a202c" if is_total else "#6b7280"
                w  = "600" if is_total else "400"
                row_styles.append(base + f"color: {fg}; font-weight: {w}; text-align: center;")
            elif col in ["生产缺陷个数（个/月）", "生产缺陷密度（%）"]:
                w = "600" if is_total else "400"
                row_styles.append(base + f"color: #374151; font-weight: {w}; text-align: right;")
            else:
                w = "600" if is_total else "400"
                row_styles.append(base + f"color: #374151; font-weight: {w}; text-align: right;")
        styles.append(row_styles)
    return pd.DataFrame(styles, index=df.index, columns=df.columns)


def safe_float(val):
    try:
        v = str(val).replace("%", "").replace("/", "").strip()
        if v in ("", "nan", "None"):
            return None
        return float(v)
    except:
        return None


def _base_parse(our_val, dev_val):
    """公共解析：返回 (o, d, early_status_or_None)"""
    o = safe_float(our_val)
    d = safe_float(dev_val)
    if o is None and d is None:
        return None, None, "✅ 一致"
    if o is None and d == 0:
        return None, None, "✅ 一致"
    if d is None and o == 0:
        return None, None, "✅ 一致"
    if o is None or d is None:
        return None, None, "❌ 显著"
    return o, d, None


def compare_exact(our_val, dev_val):
    """完全一致才算一致，否则直接显著（用于：吞吐量总数、吞吐量/月、缺陷个数）"""
    o, d, early = _base_parse(our_val, dev_val)
    if early is not None:
        return None, early
    diff = round(o - d, 4)
    status = "✅ 一致" if diff == 0 else "❌ 显著"
    return abs(diff), status


def compare_abs_range(our_val, dev_val, lo=0.01, hi=0.05):
    """绝对差值区间判断（用于：人均、交付周期、缺陷密度）
    diff==0 → 一致；lo<=|diff|<=hi → 轻微；其余 → 显著
    """
    o, d, early = _base_parse(our_val, dev_val)
    if early is not None:
        return None, early
    diff = round(o - d, 4)
    abs_diff = abs(diff)
    if abs_diff == 0:
        status = "✅ 一致"
    elif lo <= abs_diff <= hi:
        status = "⚠️ 轻微"
    else:
        status = "❌ 显著"
    return abs_diff, status


def compare_value(our_val, dev_val, threshold=0.01):
    """保留兼容接口"""
    o, d, early = _base_parse(our_val, dev_val)
    if early is not None:
        return None, None, early
    diff = round(o - d, 4)
    rate = abs(diff / d) if d != 0 else (0 if diff == 0 else 1.0)
    status = "✅ 一致" if rate == 0 else ("⚠️ 轻微" if rate < threshold else "❌ 显著")
    return diff, round(rate * 100, 2), status


def _make_styled_wb(df, sheet_name, fill_color="4F6EF7", df_compare_ref=None):
    """
    把 df 写入带格式的单 Sheet Workbook，返回字节流。
    · 归属三列表头：淡紫背景 + 紫色粗体
    · 其余表头：fill_color 蓝/紫背景 + 白色粗体
    · 如传入 df_compare_ref，则对不一致指标单元格涂黄色
    · 归属列数据行：淡紫底色（#F5F3FF）
    """
    ATTR_HEAD   = PatternFill("solid", fgColor="EDE9FE")
    ATTR_DATA   = PatternFill("solid", fgColor="F5F3FF")
    HEADER_FILL = PatternFill("solid", fgColor=fill_color)
    YELLOW      = PatternFill("solid", fgColor="FFFF00")
    white_bold  = Font(bold=True, color="FFFFFF")
    purple_bold = Font(bold=True, color="5B21B6")
    center      = Alignment(horizontal="center", vertical="center")
    thin        = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )

    wb  = Workbook()
    ws  = wb.active
    ws.title = sheet_name
    cols     = list(df.columns)
    attr_set = {"归属一级部", "归属二级部", "归属小组"}
    metrics  = ["需求吞吐量总数（个）","需求交付周期（天）","生产缺陷个数（个/月）",
                "生产缺陷密度（%）","人均需求吞吐量（个/人月）"]

    def _cs(v):
        s = str(v).strip()
        return "" if s in ("nan", "None", "NaN") else s

    def _org_key(row_obj, col_list):
        return (
            _cs(row_obj["组织名称"])   if "组织名称"   in col_list else "",
            _cs(row_obj["实施模式"])   if "实施模式"   in col_list else "",
            _cs(row_obj["归属一级部"]) if "归属一级部" in col_list else "",
            _cs(row_obj["归属二级部"]) if "归属二级部" in col_list else "",
            _cs(row_obj["归属小组"])   if "归属小组"   in col_list else "",
        )

    # 构建不一致 key 集合
    mismatch_keys = set()
    if df_compare_ref is not None:
        cmp_c = df_compare_ref.columns.tolist()
        for _, cr in df_compare_ref.iterrows():
            k = _org_key(cr, cmp_c)
            for m in metrics:
                sc = f"{m}_状态"
                if _cs(cr[sc]) != "✅ 一致" if sc in cmp_c else False:
                    mismatch_keys.add((k, m))

    # 写表头
    ws.append(cols)
    for cell in ws[1]:
        cn = cols[cell.column - 1]
        if cn in attr_set:
            cell.fill = ATTR_HEAD
            cell.font = purple_bold
        else:
            cell.fill = HEADER_FILL
            cell.font = white_bold
        cell.alignment = center
        cell.border = thin

    # 写数据行
    col_idx = {c: i + 1 for i, c in enumerate(cols)}
    for _, row in df.iterrows():
        ws.append(list(row))
        rn = ws.max_row
        for cell in ws[rn]:
            cell.border = thin
            cell.alignment = center
        for ac in attr_set:
            if ac in col_idx:
                ws.cell(row=rn, column=col_idx[ac]).fill = ATTR_DATA
        if mismatch_keys:
            k = _org_key(row, cols)
            for m in metrics:
                if (k, m) in mismatch_keys and m in col_idx:
                    ws.cell(row=rn, column=col_idx[m]).fill = YELLOW

    # 自动列宽
    for col in ws.columns:
        ml = max((len(str(c.value)) if c.value else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(ml + 4, 30)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_excel_report(df_final, df_compare, df_u_raw, df_i_raw, df_dev1, df_dev2, df_main_raw=None):
    output = io.BytesIO()
    wb = Workbook()
    for s in wb.sheetnames:
        del wb[s]

    YELLOW     = PatternFill("solid", fgColor="FFFF00")
    GREEN      = PatternFill("solid", fgColor="C6EFCE")
    RED        = PatternFill("solid", fgColor="FFC7CE")
    HEADER     = PatternFill("solid", fgColor="4F6EF7")
    HEADER2    = PatternFill("solid", fgColor="7C4FF7")
    white_bold = Font(bold=True, color="FFFFFF")
    center     = Alignment(horizontal="center", vertical="center")
    thin       = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )

    def write_header(ws, headers, fill=HEADER):
        ws.append(headers)
        for cell in ws[1]:
            cell.fill = fill
            cell.font = white_bold
            cell.alignment = center
            cell.border = thin

    def auto_width(ws):
        for col in ws.columns:
            max_len = max((len(str(c.value)) if c.value else 0) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 30)

    def write_df(ws, df, fill=HEADER):
        write_header(ws, list(df.columns), fill)
        for _, row in df.iterrows():
            ws.append(list(row))
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border = thin
                cell.alignment = Alignment(horizontal="center", vertical="center")
        auto_width(ws)

    # Sheet1：比对差异表
    ws1 = wb.create_sheet("比对差异表")
    attr_set_cmp = {"归属一级部", "归属二级部", "归属小组"}
    cmp_cols_list = list(df_compare.columns)
    # 写表头，归属列单独配色
    ws1.append(cmp_cols_list)
    for cell in ws1[1]:
        cn = cmp_cols_list[cell.column - 1]
        if cn in attr_set_cmp:
            cell.fill = PatternFill("solid", fgColor="EDE9FE")
            cell.font = Font(bold=True, color="5B21B6")
        else:
            cell.fill = HEADER
            cell.font = white_bold
        cell.alignment = center
        cell.border = thin
    status_cols = [i+1 for i, c in enumerate(cmp_cols_list) if "_状态" in c]
    attr_col_idx = {c: i+1 for i, c in enumerate(cmp_cols_list) if c in attr_set_cmp}
    for _, row in df_compare.iterrows():
        ws1.append(list(row))
        rn = ws1.max_row
        for cell in ws1[rn]:
            cell.border = thin
            cell.alignment = center
        # 归属列数据行淡紫底色
        for ac_idx in attr_col_idx.values():
            ws1.cell(row=rn, column=ac_idx).fill = PatternFill("solid", fgColor="F5F3FF")
        # 状态列绿/红/黄
        for sc in status_cols:
            cell = ws1.cell(row=rn, column=sc)
            if "✅" in str(cell.value):
                cell.fill = GREEN
            elif "❌" in str(cell.value):
                cell.fill = RED
            elif "⚠️" in str(cell.value):
                cell.fill = YELLOW
    auto_width(ws1)

    # Sheet2：核查计算结果（黄色标记不一致）
    ws2 = wb.create_sheet("核查计算结果")

    def _safe_str(val):
        """将值规范化为干净字符串，nan/None 统一为空串"""
        s = str(val).strip()
        return "" if s in ("nan", "None", "NaN") else s

    def _row_org_key(row, cols):
        """从 DataFrame row 构建归属全路径 key（含归属三列+组织名称+实施模式）"""
        return (
            _safe_str(row["组织名称"]) if "组织名称" in cols else "",
            _safe_str(row["实施模式"]) if "实施模式" in cols else "",
            _safe_str(row["归属一级部"]) if "归属一级部" in cols else "",
            _safe_str(row["归属二级部"]) if "归属二级部" in cols else "",
            _safe_str(row["归属小组"])   if "归属小组"   in cols else "",
        )

    # 从比对表建立不一致 key 集合
    cmp_cols = df_compare.columns.tolist()
    mismatch_keys = set()
    for _, row in df_compare.iterrows():
        key = _row_org_key(row, cmp_cols)
        for metric in ["需求吞吐量总数（个）","需求交付周期（天）","生产缺陷个数（个/月）","生产缺陷密度（%）","人均需求吞吐量（个/人月）"]:
            sta_col = f"{metric}_状态"
            status = _safe_str(row[sta_col]) if sta_col in cmp_cols else "✅ 一致"
            if status != "✅ 一致":
                mismatch_keys.add((key, metric))

    write_header(ws2, list(df_final.columns), HEADER2)
    col_idx_map = {col: i+1 for i, col in enumerate(df_final.columns)}
    fin_cols = df_final.columns.tolist()
    for _, row in df_final.iterrows():
        ws2.append(list(row))
        r_num = ws2.max_row
        key = _row_org_key(row, fin_cols)
        for metric in ["需求吞吐量总数（个）","需求交付周期（天）","生产缺陷个数（个/月）","生产缺陷密度（%）","人均需求吞吐量（个/人月）"]:
            if (key, metric) in mismatch_keys and metric in col_idx_map:
                ws2.cell(row=r_num, column=col_idx_map[metric]).fill = YELLOW
    for row in ws2.iter_rows(min_row=2):
        for cell in row:
            cell.border = thin
            cell.alignment = center
    auto_width(ws2)

    # Sheet3+：附件原表（主表在最前面）
    raw_sheets = []
    if df_main_raw is not None and not df_main_raw.empty:
        raw_sheets.append(("主表-用户故事度量明细", df_main_raw))
    raw_sheets += [
        ("附件1-人数统计表", df_u_raw),
        ("附件2-生产事件报表", df_i_raw),
        ("附件3-关键结果指标报表", df_dev1),
        ("附件4-分队小组结果指标报表", df_dev2),
    ]
    for ws_name, df_src in raw_sheets:
        ws = wb.create_sheet(ws_name)
        write_df(ws, df_src.head(2000))

    wb.save(output)
    return output.getvalue()


# ===================== 计算入口 =====================
if st.sidebar.button("⚡ 自动一键计算四级汇总报表"):
    if file_main and file_users and file_incident:
        try:
            with st.spinner("🚀 算法引擎正在执行矩阵计算，请稍候…"):

                M_DEPT     = "主/辅办归属部门"
                N_DEPT2    = "主/辅办归属二级部"
                O_GROUP    = "主/辅办归属小组"
                P_TEAM     = "主/辅办归属分队"
                D_STATUS   = "状态"
                BE_MODE    = "实施模式"
                BW_TYPE    = "排期模式"
                CC_PHASE   = "排期阶段"
                CH_DUR     = "创建到回归测试时长"
                CJ_DELIVER = "需求（用户故事）交付周期"

                df_m_raw = pd.read_excel(file_main, engine="openpyxl").dropna(how='all')
                AZ_TIME  = "基层明细展示时间" if "基层明细展示时间" in df_m_raw.columns else "实际上线时间"
                core_cols = [M_DEPT, N_DEPT2, O_GROUP, P_TEAM, D_STATUS,
                             AZ_TIME, BE_MODE, BW_TYPE, CC_PHASE, CH_DUR, CJ_DELIVER]
                df_m_raw = df_m_raw[core_cols].copy()
                df_m_raw = df_m_raw[df_m_raw[M_DEPT].notna()]
                allowed_depts = ["软件研发中心", "数据信息部", "金融科技部"]
                df_m_raw = df_m_raw[df_m_raw[M_DEPT].isin(allowed_depts)]
                df_m_raw[AZ_TIME] = pd.to_datetime(df_m_raw[AZ_TIME], errors='coerce')
                for c in [CC_PHASE, D_STATUS, BE_MODE]:
                    df_m_raw[c] = df_m_raw[c].astype(str).str.strip()
                df_m_raw[CJ_DELIVER] = pd.to_numeric(df_m_raw[CJ_DELIVER], errors='coerce').fillna(0)
                df_m_raw[CH_DUR]     = pd.to_numeric(df_m_raw[CH_DUR],     errors='coerce').fillna(0)

                df_u_raw = pd.read_excel(file_users,    engine="openpyxl").dropna(how='all')
                df_i_raw = pd.read_excel(file_incident, engine="openpyxl").dropna(how='all')

                # ── 辅助函数：规范化字符串，nan/None 统一为空串 ──
                def _cs(v):
                    s = str(v).strip()
                    return "" if s in ("nan", "None", "NaN") else s

                # ── 层级定义：path_cols = 完整归属路径列 ──
                # 核心修复：groupby 必须用完整路径，而非仅组织名称。
                # 否则同名但归属不同的分队/小组会被错误合并，用 .first() 取归属也只取到一条。
                # 正确做法：一级部 groupby [L1]，二级部 groupby [L1,L2]，
                #           小组 groupby [L1,L2,L3]，分队 groupby [L1,L2,L3,L4]。
                # 每个唯一完整路径 = 独立一行 = 对应合计/精益/敏捷 3 条结果。
                org_levels = [
                    {"path_cols": [M_DEPT],                           "label": "一级部"},
                    {"path_cols": [M_DEPT, N_DEPT2],                  "label": "二级部"},
                    {"path_cols": [M_DEPT, N_DEPT2, O_GROUP],         "label": "小组"},
                    {"path_cols": [M_DEPT, N_DEPT2, O_GROUP, P_TEAM], "label": "分队"},
                ]
                modes = ["合计", "精益", "敏捷"]
                all_blocks = []

                for lvl_def in org_levels:
                    path_cols = lvl_def["path_cols"]
                    label     = lvl_def["label"]
                    name_col  = path_cols[-1]   # 最末一级列 = 组织名称来源

                    # 过滤：完整路径上每一列都不为空
                    df_valid = df_m_raw.copy()
                    for pc in path_cols:
                        df_valid = df_valid[df_valid[pc].notna()].copy()
                        df_valid[pc] = df_valid[pc].astype(str).str.strip()
                        df_valid = df_valid[df_valid[pc].map(_cs) != ""]

                    if df_valid.empty:
                        continue

                    # 构造唯一路径 key（各级名称用 ||| 拼接）
                    df_valid["_path"] = df_valid[path_cols].apply(
                        lambda r: "|||".join(_cs(r[c]) for c in path_cols), axis=1
                    )
                    # 组织名称 = 路径最末一级
                    df_valid["组织名称"] = df_valid[name_col].apply(_cs)
                    df_valid = df_valid[df_valid["组织名称"] != ""]

                    for mode in modes:
                        cond_t = (
                            df_valid[CC_PHASE].str.startswith("投产", na=False)
                            & (df_valid[D_STATUS] != "终止")
                            & (df_valid[AZ_TIME] >= start_timestamp)
                            & (df_valid[AZ_TIME] < end_timestamp)
                        )
                        cond_c = (
                            (df_valid[CJ_DELIVER] > 0)
                            & (df_valid[AZ_TIME] >= start_timestamp)
                            & (df_valid[AZ_TIME] < end_timestamp)
                            & (df_valid[D_STATUS] != "终止")
                            & (df_valid[BW_TYPE] != "救护车")
                            & (df_valid[CC_PHASE].str.startswith("投产", na=False))
                            & (df_valid[CH_DUR] > 1)
                        )
                        if mode != "合计":
                            cond_t = cond_t & (df_valid[BE_MODE] == mode)
                            cond_c = cond_c & (df_valid[BE_MODE] == mode)
                        if df_valid[cond_t].empty and df_valid[cond_c].empty:
                            continue

                        # 按完整路径 key 聚合 —— 每条唯一路径独立统计
                        tp = df_valid[cond_t].groupby("_path").size().reset_index(name="需求吞吐量")
                        cy = (df_valid[cond_c]
                              .groupby("_path")[CJ_DELIVER]
                              .mean().round(2)
                              .reset_index(name="需求交付周期"))

                        block = pd.merge(tp, cy, on="_path", how="outer")
                        block["需求吞吐量"]   = block["需求吞吐量"].fillna(0)
                        block["需求交付周期"] = block["需求交付周期"].fillna(0)

                        # 从路径 key 还原各层级名称
                        n = len(path_cols)
                        block["组织名称"]       = block["_path"].apply(lambda k: k.split("|||")[n-1])
                        block["归属一级部_raw"] = block["_path"].apply(lambda k: k.split("|||")[0])
                        block["归属二级部_raw"] = block["_path"].apply(
                            lambda k: k.split("|||")[1] if n >= 2 else "")
                        block["归属小组_raw"]   = block["_path"].apply(
                            lambda k: k.split("|||")[2] if n >= 3 else "")

                        # 按层级规则设置展示用归属列
                        # 一级部：三列均空；二级部：填归属一级部；小组：填一+二；分队：三列全填
                        if label == "一级部":
                            block["归属一级部"] = ""
                            block["归属二级部"] = ""
                            block["归属小组"]   = ""
                            block["_sort_l1"]   = block["归属一级部_raw"]
                        elif label == "二级部":
                            block["归属一级部"] = block["归属一级部_raw"]
                            block["归属二级部"] = ""
                            block["归属小组"]   = ""
                            block["_sort_l1"]   = block["归属一级部_raw"]
                        elif label == "小组":
                            block["归属一级部"] = block["归属一级部_raw"]
                            block["归属二级部"] = block["归属二级部_raw"]
                            block["归属小组"]   = ""
                            block["_sort_l1"]   = block["归属一级部_raw"]
                        else:  # 分队
                            block["归属一级部"] = block["归属一级部_raw"]
                            block["归属二级部"] = block["归属二级部_raw"]
                            block["归属小组"]   = block["归属小组_raw"]
                            block["_sort_l1"]   = block["归属一级部_raw"]

                        block["组织层级"] = label
                        block["实施模式"] = mode
                        all_blocks.append(block)

                df = pd.concat(all_blocks, ignore_index=True)
                for _c in ["组织名称","归属一级部","归属二级部","归属小组","_sort_l1"]:
                    df[_c] = df[_c].apply(_cs)

                u_org  = find_fuzzy_column(df_u_raw, "ORG_NAME")
                u_time = find_fuzzy_column(df_u_raw, "TIME_TITLE")
                u_num  = find_fuzzy_column(df_u_raw, "USER_NUM")
                u_dim  = find_fuzzy_column(df_u_raw, "ORG_DIMENSION")

                # ORG_DIMENSION 值 → 组织层级 label 的映射
                _dim_to_label = {
                    "dept":     "一级部",
                    "dept2":    "二级部",
                    "group":    "小组",
                    "subgroup": "分队",
                }
                # user_dict_by_level[(层级label, 组织名称)] = 人数合计
                # 同时保留 user_dict（仅按名称）作为无 ORG_DIMENSION 列时的降级方案
                user_dict          = {}   # {组织名称: 人数}（降级用）
                user_dict_by_level = {}   # {(层级, 组织名称): 人数}（优先用）
                if all([u_org, u_time, u_num]):
                    df_u_raw[u_time] = df_u_raw[u_time].astype(str).str.strip()
                    u_df = df_u_raw[
                        (df_u_raw[u_time] >= start_year_month) &
                        (df_u_raw[u_time] <= end_year_month)
                    ].copy()
                    u_df["清洗组织"] = u_df[u_org].astype(str).str.strip()
                    # 降级字典（不区分层级，仅在无 ORG_DIMENSION 时使用）
                    user_dict = u_df.groupby("清洗组织")[u_num].sum().to_dict()

                    if u_dim is not None:
                        # 优先：按 (层级label, 组织名称) 精确匹配
                        u_df["_dim_label"] = (
                            u_df[u_dim].astype(str).str.strip()
                            .map(_dim_to_label)
                            .fillna("")
                        )
                        grp = u_df.groupby(["_dim_label", "清洗组织"])[u_num].sum()
                        for (lbl, org_name), cnt in grp.items():
                            user_dict_by_level[(lbl, org_name)] = cnt

                def _get_user_count(level_label, org_name):
                    """按层级+名称精确查人数，找不到再降级到仅名称匹配"""
                    if user_dict_by_level:
                        cnt = user_dict_by_level.get((level_label, org_name), None)
                        if cnt is not None:
                            return cnt
                    return user_dict.get(org_name, 0)

                # 用 Decimal 实现标准四舍五入（pandas .round() 采用银行家舍入，.5 舍入到偶数不符合预期）
                import decimal
                def _round_half_up(x):
                    try:
                        return int(decimal.Decimal(str(x)).quantize(
                            decimal.Decimal("1"), rounding=decimal.ROUND_HALF_UP))
                    except:
                        return 0
                df["需求吞吐量(个/月)"] = (df["需求吞吐量"] / months_diff).apply(_round_half_up)
                # 人均：合计模式正常计算，精益/敏捷显示 "/"
                def _calc_per_capita(row):
                    if row["实施模式"] != "合计":
                        return "/"
                    cnt = _get_user_count(row["组织层级"], row["组织名称"])
                    if cnt and cnt > 0:
                        return f"{round(row['需求吞吐量'] / cnt, 2):.2f}"
                    return "0.00"

                df["人均需求吞吐量"] = df.apply(_calc_per_capita, axis=1)
                # 需求交付周期：保留2位小数数值，0显示空
                df["需求交付周期"] = df["需求交付周期"].apply(
                    lambda x: "" if (pd.isna(x) or x == 0) else f"{round(float(x), 2):.2f}"
                )

                col_defect = find_fuzzy_column(df_i_raw, "缺陷认定")
                col_dept1  = find_fuzzy_column(df_i_raw, "所属一级部")
                col_dept2  = find_fuzzy_column(df_i_raw, "所属二级部")
                defect_df  = pd.DataFrame()
                if col_defect and col_dept1 and col_dept2:
                    df_i_raw["_def"] = df_i_raw[col_defect].astype(str).str.strip()
                    defect_df = df_i_raw[df_i_raw["_def"] == "缺陷"].copy()
                d1 = defect_df.groupby(col_dept1).size().reset_index(name="cnt") if col_dept1 else pd.DataFrame()
                d1_dict = dict(zip(d1[col_dept1].astype(str).str.strip(), d1["cnt"])) if not d1.empty else {}
                d2 = defect_df.groupby(col_dept2).size().reset_index(name="cnt") if col_dept2 else pd.DataFrame()
                d2_dict = dict(zip(d2[col_dept2].astype(str).str.strip(), d2["cnt"])) if not d2.empty else {}

                df["总缺陷数"] = 0
                df.loc[df["组织层级"] == "一级部", "总缺陷数"] = df.loc[df["组织层级"] == "一级部", "组织名称"].map(d1_dict).fillna(0)
                df.loc[df["组织层级"] == "二级部", "总缺陷数"] = df.loc[df["组织层级"] == "二级部", "组织名称"].map(d2_dict).fillna(0)
                df["生产缺陷个数(个/月)"] = (df["总缺陷数"] / months_diff).round(2)
                df["生产缺陷密度(%)"] = np.where(
                    df["需求吞吐量"] > 0,
                    (df["总缺陷数"] / df["需求吞吐量"] * 100).round(2), np.nan
                )
                # 仅一级部/二级部合计行显示，其余一律显示"/"
                valid_mask = (df["组织层级"].isin(["一级部", "二级部"])) & (df["实施模式"] == "合计")
                df["生产缺陷个数(个/月)"] = df.apply(
                    lambda r: f"{r['生产缺陷个数(个/月)']:.2f}" if valid_mask[r.name] else "/", axis=1
                )
                df["生产缺陷密度(%)"] = df.apply(
                    lambda r: f"{r['生产缺陷密度(%)']:.2f}%" if (valid_mask[r.name] and not pd.isna(r["生产缺陷密度(%)"])) else "/", axis=1
                )

                final_cols_map = {
                    "需求吞吐量":        "需求吞吐量总数（个）",
                    "需求吞吐量(个/月)": "需求吞吐量（个/月）",
                    "人均需求吞吐量":    "人均需求吞吐量（个/人月）",
                    "需求交付周期":      "需求交付周期（天）",
                    "生产缺陷个数(个/月)":"生产缺陷个数（个/月）",
                    "生产缺陷密度(%)":   "生产缺陷密度（%）",
                }
                final_cols = ["组织名称", "组织层级", "实施模式", "需求吞吐量", "需求吞吐量(个/月)",
                              "人均需求吞吐量", "需求交付周期", "生产缺陷个数(个/月)", "生产缺陷密度(%)"]
                df_final = df[final_cols + ["_sort_l1", "归属一级部", "归属二级部", "归属小组"]].copy()
                level_map = {"一级部": 1, "二级部": 2, "小组": 3, "分队": 4}
                dept_map  = {"软件研发中心": 1, "数据信息部": 2, "金融科技部": 3}
                mode_map  = {"合计": 1, "精益": 2, "敏捷": 3}
                df_final["_level"] = df_final["组织层级"].map(level_map).fillna(99)
                df_final["_dept"]  = df_final["_sort_l1"].map(dept_map).fillna(99)
                df_final["_mode"]  = df_final["实施模式"].map(mode_map).fillna(99)
                df_final = df_final.sort_values(["_level","_dept","归属二级部","归属小组","组织名称","_mode"]).reset_index(drop=True)
                df_final = df_final.drop(columns=["_sort_l1","_level","_dept","_mode"])
                df_final.insert(0, "序号", range(1, len(df_final)+1))
                if selected_levels:
                    df_final = df_final[df_final["组织层级"].isin(selected_levels)].reset_index(drop=True)
                    df_final["序号"] = range(1, len(df_final)+1)
                # 重命名列，带单位
                df_final = df_final.rename(columns=final_cols_map)
                # 调整列顺序：序号、归属三列、组织名称、组织层级、实施模式、指标...
                metric_cols = ["需求吞吐量总数（个）","需求吞吐量（个/月）","人均需求吞吐量（个/人月）",
                               "需求交付周期（天）","生产缺陷个数（个/月）","生产缺陷密度（%）"]
                df_final = df_final[["序号","归属一级部","归属二级部","归属小组","组织名称","组织层级","实施模式"] + metric_cols]


                # ── 保存 df_final 到 session_state ──
                st.session_state["df_m_raw"]        = df_m_raw
                st.session_state["df_final"]       = df_final
                st.session_state["months_diff"]    = months_diff
                st.session_state["start_ym"]       = start_year_month
                st.session_state["end_ym"]         = end_year_month
                st.session_state["df_u_raw"]       = df_u_raw
                st.session_state["df_i_raw"]       = df_i_raw
                st.session_state["result_ready"]   = True
                has_dev = file_dev1 is not None and file_dev2 is not None
                st.session_state["has_dev"]        = has_dev

                # 比对计算（如已上传附件3/4）
                if has_dev:
                    with st.spinner("正在加载开发方数据并执行比对…"):
                        df_dev1 = pd.read_excel(file_dev1, engine="openpyxl").dropna(how='all')
                        df_dev2 = pd.read_excel(file_dev2, engine="openpyxl").dropna(how='all')

                        def _clean_str(v):
                            """规范化字符串：去空格，nan/None 统一为空串"""
                            s = str(v).strip()
                            return "" if s in ("nan", "None", "NaN") else s

                        def _pick(r, *keys):
                            """从 row 中按优先级取第一个非空值，返回 _clean_str"""
                            for k in keys:
                                v = _clean_str(r.get(k, ""))
                                if v:
                                    return v
                            return ""

                        dev1_rows = []
                        for _, r in df_dev1.iterrows():
                            dim  = _clean_str(r.get("维度", ""))
                            mode = _clean_str(r.get("实施模式", ""))
                            if dim == "一级部":
                                org   = _pick(r, "所属部门", "归属一级部", "部门")
                                level = "一级部"
                                attr_l1, attr_l2, attr_grp = "", "", ""
                            elif dim == "二级部":
                                org   = _pick(r, "所属二级部", "归属二级部", "二级部")
                                level = "二级部"
                                attr_l1  = _pick(r, "所属部门", "归属一级部", "部门")
                                attr_l2, attr_grp = "", ""
                            else:
                                continue
                            if not org:
                                continue
                            dev1_rows.append({
                                "组织名称": org, "组织层级": level, "实施模式": mode,
                                "归属一级部": attr_l1, "归属二级部": attr_l2, "归属小组": attr_grp,
                                "dev_吞吐量":     r.get("合计需求吞吐量总数（个）"),
                                "dev_吞吐量/月":  r.get("合计需求吞吐量（个/月）"),
                                "dev_交付周期":   r.get("合计需求交付周期（天）"),
                                "dev_缺陷个数/月": r.get("生产缺陷个数（个/月）"),
                                "dev_缺陷密度":   r.get("生产缺陷密度（%）"),
                                "dev_人均吞吐量": r.get("人均需求吞吐量（个/人月）"),
                            })

                        dev2_rows = []
                        for _, r in df_dev2.iterrows():
                            dim  = _clean_str(r.get("维度", ""))
                            mode = _clean_str(r.get("实施模式", ""))
                            if dim == "小组":
                                org      = _pick(r, "所属小组", "归属小组", "小组")
                                level    = "小组"
                                attr_l1  = _pick(r, "所属部门",  "归属一级部", "部门")
                                attr_l2  = _pick(r, "所属二级部","归属二级部")
                                attr_grp = ""
                            elif dim == "分队":
                                org      = _pick(r, "所属分队", "归属分队", "分队")
                                level    = "分队"
                                attr_l1  = _pick(r, "所属部门",  "归属一级部", "部门")
                                attr_l2  = _pick(r, "所属二级部","归属二级部")
                                attr_grp = _pick(r, "所属小组",  "归属小组")
                            else:
                                continue
                            if not org:
                                continue
                            dev2_rows.append({
                                "组织名称": org, "组织层级": level, "实施模式": mode,
                                "归属一级部": attr_l1, "归属二级部": attr_l2, "归属小组": attr_grp,
                                "dev_吞吐量":     r.get("合计总需求吞吐量（个）"),
                                "dev_吞吐量/月":  r.get("合计需求吞吐量（个/月）"),
                                "dev_交付周期":   r.get("合计需求交付周期（天）"),
                                "dev_缺陷个数/月": None,
                                "dev_缺陷密度":   None,
                                "dev_人均吞吐量": r.get("人均需求吞吐量（个/人月）"),
                            })

                        df_dev_all = pd.concat(
                            [pd.DataFrame(dev1_rows), pd.DataFrame(dev2_rows)], ignore_index=True
                        )
                        # 统一规范化 dev 侧所有 key 列
                        for _c in ["组织名称","归属一级部","归属二级部","归属小组"]:
                            df_dev_all[_c] = df_dev_all[_c].apply(_clean_str)

                        df_our = df_final.copy()
                        # 统一规范化 our 侧所有 key 列（与 dev 侧保持完全一致的清洗逻辑）
                        for _c in ["组织名称","归属一级部","归属二级部","归属小组"]:
                            if _c not in df_our.columns:
                                df_our[_c] = ""
                            df_our[_c] = df_our[_c].apply(_clean_str)

                        df_our["需求交付周期_num"] = pd.to_numeric(df_our.get("需求交付周期（天）", pd.Series(dtype=float)), errors="coerce")
                        df_our["生产缺陷个数_num"] = pd.to_numeric(df_our.get("生产缺陷个数（个/月）", pd.Series(dtype=float)), errors="coerce")
                        df_our["生产缺陷密度_num"] = df_our.get("生产缺陷密度（%）", pd.Series(dtype=str)).astype(str).str.replace("%","").apply(
                            lambda x: pd.to_numeric(x, errors="coerce"))
                        df_our["人均吞吐量_num"] = df_our.get("人均需求吞吐量（个/人月）", pd.Series(dtype=str)).apply(
                            lambda x: pd.to_numeric(x, errors="coerce") if str(x) != "/" else np.nan)
                        df_our["吞吐量月_num"] = pd.to_numeric(df_our.get("需求吞吐量（个/月）", pd.Series(dtype=float)), errors="coerce").round(0)
                        tp_col = "需求吞吐量总数（个）" if "需求吞吐量总数（个）" in df_our.columns else "需求吞吐量"

                        merge_keys = ["组织名称","组织层级","实施模式","归属一级部","归属二级部","归属小组"]
                        merged = pd.merge(
                            df_our[[*merge_keys, tp_col, "吞吐量月_num",
                                    "需求交付周期_num","生产缺陷个数_num","生产缺陷密度_num","人均吞吐量_num"]],
                            df_dev_all, on=merge_keys, how="left"
                        )

                        def fmt_num(v, decimals=2):
                            if v is None: return ""
                            try:
                                f = float(v)
                                if np.isnan(f): return ""
                                return str(int(round(f,0))) if decimals == 0 else f"{f:.{decimals}f}"
                            except: return str(v) if v != "" else ""

                        def fmt_abs(diff_val):
                            """绝对差值：取 compare_value 返回的 diff 的绝对值，保留2位小数"""
                            if diff_val is None or (isinstance(diff_val, float) and np.isnan(diff_val)):
                                return ""
                            return f"{abs(float(diff_val)):.2f}"

                        metrics_chk = ["需求吞吐量总数（个）","需求吞吐量（个/月）","人均需求吞吐量（个/人月）","需求交付周期（天）","生产缺陷个数（个/月）","生产缺陷密度（%）"]
                        compare_rows = []
                        for _, row in merged.iterrows():
                            # 吞吐量总数、吞吐量/月、缺陷个数：完全一致规则
                            tp_abs,  tp_st  = compare_exact(row[tp_col],            row["dev_吞吐量"])
                            tm_abs,  tm_st  = compare_exact(row["吞吐量月_num"],    row["dev_吞吐量/月"])
                            d_abs,   d_st   = compare_exact(row["生产缺陷个数_num"],row["dev_缺陷个数/月"])
                            # 人均、交付周期、缺陷密度：绝对差值区间规则
                            pa_abs,  pa_st  = compare_abs_range(row["人均吞吐量_num"],    row["dev_人均吞吐量"])
                            cy_abs,  cy_st  = compare_abs_range(row["需求交付周期_num"],  row["dev_交付周期"])
                            dd_abs,  dd_st  = compare_abs_range(row["生产缺陷密度_num"],  row["dev_缺陷密度"])
                            compare_rows.append({
                                "归属一级部": row.get("归属一级部",""),
                                "归属二级部": row.get("归属二级部",""),
                                "归属小组":   row.get("归属小组",""),
                                "组织名称": row["组织名称"], "组织层级": row["组织层级"], "实施模式": row["实施模式"],
                                # 列顺序：吞吐量总数 → 吞吐量/月 → 人均吞吐量 → 交付周期 → 缺陷个数 → 缺陷密度
                                "需求吞吐量总数（个）_核查":       fmt_num(row[tp_col], 0),
                                "需求吞吐量总数（个）_洞察":       fmt_num(row["dev_吞吐量"], 0),
                                "需求吞吐量总数（个）_绝对差值":   fmt_abs(tp_abs),
                                "需求吞吐量总数（个）_状态":       tp_st,
                                "需求吞吐量（个/月）_核查":        fmt_num(row["吞吐量月_num"], 0),
                                "需求吞吐量（个/月）_洞察":        fmt_num(row["dev_吞吐量/月"], 0),
                                "需求吞吐量（个/月）_绝对差值":    fmt_abs(tm_abs),
                                "需求吞吐量（个/月）_状态":        tm_st,
                                "人均需求吞吐量（个/人月）_核查":  fmt_num(row["人均吞吐量_num"], 2),
                                "人均需求吞吐量（个/人月）_洞察":  fmt_num(row["dev_人均吞吐量"], 2),
                                "人均需求吞吐量（个/人月）_绝对差值": fmt_abs(pa_abs),
                                "人均需求吞吐量（个/人月）_状态":  pa_st,
                                "需求交付周期（天）_核查":         fmt_num(row["需求交付周期_num"], 2),
                                "需求交付周期（天）_洞察":         fmt_num(row["dev_交付周期"], 2),
                                "需求交付周期（天）_绝对差值":     fmt_abs(cy_abs),
                                "需求交付周期（天）_状态":         cy_st,
                                "生产缺陷个数（个/月）_核查":      fmt_num(row["生产缺陷个数_num"], 2),
                                "生产缺陷个数（个/月）_洞察":      fmt_num(row["dev_缺陷个数/月"], 2),
                                "生产缺陷个数（个/月）_绝对差值":  fmt_abs(d_abs),
                                "生产缺陷个数（个/月）_状态":      d_st,
                                "生产缺陷密度（%）_核查":          fmt_num(row["生产缺陷密度_num"], 2),
                                "生产缺陷密度（%）_洞察":          fmt_num(row["dev_缺陷密度"], 2),
                                "生产缺陷密度（%）_绝对差值":      fmt_abs(dd_abs),
                                "生产缺陷密度（%）_状态":          dd_st,
                            })
                        df_compare = pd.DataFrame(compare_rows)

                        status_cols_list = [c for c in df_compare.columns if "_状态" in c]
                        inconsistent_mask = df_compare[status_cols_list].apply(
                            lambda row: any(v != "✅ 一致" for v in row), axis=1)
                        consistent_count   = int((~inconsistent_mask).sum())
                        inconsistent_count = int(inconsistent_mask.sum())

                        display_cols = [c for c in df_compare.columns if "_状态" not in c]
                        df_display   = df_compare[display_cols].copy()
                        df_incon     = df_compare[inconsistent_mask][display_cols].copy()

                        st.session_state["df_incon"]           = df_incon
                        st.session_state["df_compare"]         = df_compare
                        st.session_state["df_display"]         = df_display
                        st.session_state["consistent_count"]   = consistent_count
                        st.session_state["inconsistent_count"] = inconsistent_count
                        st.session_state["metrics_chk"]        = metrics_chk
                        st.session_state["level_incon"]        = {lv: int((inconsistent_mask & (df_compare["组织层级"] == lv)).sum()) for lv in ["一级部","二级部","小组","分队"]}
                        st.session_state["df_dev1"]            = df_dev1
                        st.session_state["df_dev2"]            = df_dev2
                        st.session_state["df_final_export"]    = df_final
                        st.session_state["compare_ready"]      = True

        except Exception as e:
            st.error(f"❌ 运行异常：{str(e)}")
            st.exception(e)
    else:
        st.sidebar.warning("⚠️ 请先上传全部 3 个基础数据文件！")

# ===================== Tab 显示（顶层，任何 rerun 都能执行） =====================
if st.session_state.get("result_ready", False):
    _df_final     = st.session_state["df_final"]
    _months_diff  = st.session_state["months_diff"]
    _start_ym     = st.session_state["start_ym"]
    _end_ym       = st.session_state["end_ym"]
    _has_dev      = st.session_state.get("has_dev", False)

    if _has_dev:
        tab1, tab2 = st.tabs(["📋 四级汇总报表", "🔍 比对核查"])
    else:
        tab1 = st.tabs(["📋 四级汇总报表"])[0]

    with tab1:
        total_rows = len(_df_final)
        st.success(f"计算完成！共输出 {total_rows} 条数据，统计周期 {_months_diff} 个月。")
        styled = _df_final.style.apply(style_table, axis=None).set_properties(**{
            "font-size": "13px", "padding": "7px 14px",
            "border-bottom": "1px solid #f0eeff",
        })
        st.dataframe(styled, use_container_width=True, height=580, hide_index=True)
        st.markdown('<div class="section-title">导出我方计算结果</div>', unsafe_allow_html=True)
        _cmp_ref = st.session_state.get("df_compare", None) if st.session_state.get("compare_ready", False) else None
        out1_bytes = _make_styled_wb(_df_final, "指标结果", fill_color="4F6EF7", df_compare_ref=_cmp_ref)
        st.download_button(
            label="下载 Excel 报表",
            data=out1_bytes,
            file_name=f"效能指标结果_{_start_ym}_{_end_ym}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    if _has_dev:
        with tab2:
            if not st.session_state.get("compare_ready", False):
                st.info("请先点击左侧计算按钮并上传附件3/4，再查看比对结果。")
            else:
                _consistent_count   = st.session_state["consistent_count"]
                _inconsistent_count = st.session_state["inconsistent_count"]
                _metrics_chk        = st.session_state["metrics_chk"]
                _level_incon        = st.session_state["level_incon"]
                _df_compare         = st.session_state["df_compare"]
                _df_display         = st.session_state["df_display"]
                _df_final_e         = st.session_state["df_final_export"]
                _df_u               = st.session_state["df_u_raw"]
                _df_i               = st.session_state["df_i_raw"]
                _df_d1              = st.session_state["df_dev1"]
                _df_d2              = st.session_state["df_dev2"]

                # 摘要
                col1, col2 = st.columns(2)
                col1.metric("完全一致行数", f"{_consistent_count}")
                col2.metric("不一致行数", f"{_inconsistent_count}")

                level_order   = ["一级部", "二级部", "小组", "分队"]
                summary_parts = [f"**{lv}** 不一致 {_level_incon[lv]} 项" for lv in level_order]
                st.info("📊 " + "，".join(summary_parts))

                # 筛选器
                st.markdown('<div class="section-title">全量比对明细表</div>', unsafe_allow_html=True)
                fc1, fc2, fc3 = st.columns([2, 2, 2])
                with fc1:
                    sel_lvl = st.selectbox("按组织层级筛选", ["全部"] + level_order, key="cmp_lvl")
                with fc2:
                    sel_status = st.selectbox("按一致性筛选", ["全部", "仅看不一致"], key="cmp_status")
                with fc3:
                    sel_metric = st.selectbox("按指标筛选不一致", ["全部指标"] + _metrics_chk, key="cmp_metric")

                df_view = _df_display.copy()
                mask_view = pd.Series([True] * len(df_view), index=df_view.index)
                if sel_lvl != "全部":
                    mask_view = mask_view & (df_view["组织层级"] == sel_lvl)
                if sel_status == "仅看不一致":
                    incon_idx = _df_compare[
                        _df_compare[[c for c in _df_compare.columns if "_状态" in c]]
                        .apply(lambda r: any(v != "✅ 一致" for v in r), axis=1)
                    ].index
                    mask_view = mask_view & df_view.index.isin(incon_idx)
                if sel_metric != "全部指标":
                    sta_col_m = f"{sel_metric}_状态"
                    if sta_col_m in _df_compare.columns:
                        incon_metric_idx = _df_compare[_df_compare[sta_col_m] != "✅ 一致"].index
                        mask_view = mask_view & df_view.index.isin(incon_metric_idx)

                df_view = df_view[mask_view]
                st.caption(f"当前筛选结果：{len(df_view)} 条")

                def style_compare(df_s):
                    styles = pd.DataFrame("", index=df_s.index, columns=df_s.columns)
                    for metric in _metrics_chk:
                        chk_col = f"{metric}_核查"
                        sta_col = f"{metric}_状态"
                        if chk_col not in df_s.columns or sta_col not in _df_compare.columns:
                            continue
                        for i in df_s.index:
                            if i in _df_compare.index:
                                if str(_df_compare.loc[i, sta_col]) != "✅ 一致":
                                    styles.loc[i, chk_col] = "background-color: #ffff00; color: #7d6608; font-weight: 600;"
                    return styles

                st.dataframe(
                    df_view.style.apply(style_compare, axis=None),
                    use_container_width=True, height=520, hide_index=True
                )

                # 下载不一致数据明细
                if _inconsistent_count > 0:
                    _df_incon = st.session_state.get("df_incon", pd.DataFrame())
                    if not _df_incon.empty:
                        out_incon_bytes = _make_styled_wb(
                            _df_incon, "不一致明细", fill_color="7C4FF7", df_compare_ref=None
                        )
                        st.download_button(
                            label="📥 下载不一致数据明细.xlsx",
                            data=out_incon_bytes,
                            file_name="不一致数据明细.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

                st.markdown('<div class="section-title">导出完整比对报告</div>', unsafe_allow_html=True)
                _df_main_raw = st.session_state.get("df_m_raw", None)
                report_bytes = build_excel_report(_df_final_e, _df_compare, _df_u, _df_i, _df_d1, _df_d2, df_main_raw=_df_main_raw)
                st.download_button(
                    label="下载完整比对报告（6个Sheet）",
                    data=report_bytes,
                    file_name=f"效能指标比对报告_{_start_ym}_{_end_ym}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )