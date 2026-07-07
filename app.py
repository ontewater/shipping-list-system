import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.page import PageMargins
import io
import os
import json
from datetime import date, datetime

# ===== 常量 =====
DEFAULT_ADMIN_PASSWORD = "admin123"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOOKUP_FILE = os.path.join(BASE_DIR, "lookup_table.xlsx")
MAPPING_FILE = os.path.join(BASE_DIR, "column_mapping.xlsx")
PASSWORD_FILE = os.path.join(BASE_DIR, "admin_password.txt")
TEMPLATES_FILE = os.path.join(BASE_DIR, "templates.json")
ISSUES_FILE = os.path.join(BASE_DIR, "issues.json")

# 发货清单明细期望列顺序
DESIRED_COL_ORDER = [
    '发货时间', 'WMS入库时间', '整/拼', '型号', '产品型号', '晶体编号', '物料料号',
    '物料名称', '检验员', '扣减长度', '扣减原因', '合格长度', '计称重', '尺寸',
    '托盘号', '寿命A', '寿命B', 'A电阻大', 'B电阻小', '头氧含量', '尾氧含量',
    '头碳含量', '尾碳含量', '边宽大', '边宽小', '对角线大', '对角线小', '单位', '备注'
]


# ===== 页面配置 =====
st.set_page_config(
    page_title="发货清单自动生成",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded"
)


# ===== Session State =====
def init_state():
    defaults = {
        'tray_numbers': [],
        'group_records': None,
        'lookup_table': None,
        'column_mapping': None,
        'detail_data': None,
        'summary_data': None,
        'summary_title': '',
        'source_file_name': '',
        'role': None,
        'logged_in': False,
        'ship_date': date.today(),
        'product_type': '',
        'missing_info': [],
        'selected_template': '默认模板',
        'templates': [],
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()


# ===== 服务端数据存取 =====
def save_lookup_table(df):
    """保存识别码到服务器"""
    df.to_excel(LOOKUP_FILE, index=False)

def load_lookup_table():
    """从服务器加载识别码"""
    if os.path.exists(LOOKUP_FILE):
        return pd.read_excel(LOOKUP_FILE)
    return None

def save_mapping_table(df):
    """保存取值列到服务器"""
    df.to_excel(MAPPING_FILE, index=False)

def load_mapping_table():
    """从服务器加载取值列"""
    if os.path.exists(MAPPING_FILE):
        return pd.read_excel(MAPPING_FILE)
    return None

def server_data_ready():
    """检查服务端数据是否就绪"""
    return os.path.exists(LOOKUP_FILE) and os.path.exists(MAPPING_FILE)

def get_product_type_from_lookup(lookup_df):
    """从识别码表的「产品型号」列提取第一个有效值作为产品类型"""
    if lookup_df is None:
        return ''
    if '产品型号' not in lookup_df.columns:
        return ''
    col = lookup_df['产品型号'].dropna()
    if len(col) == 0:
        return ''
    return str(col.iloc[0]).strip()

def load_admin_password():
    """从文件加载管理员密码，不存在则使用默认密码"""
    if os.path.exists(PASSWORD_FILE):
        try:
            with open(PASSWORD_FILE, 'r', encoding='utf-8') as f:
                pwd = f.read().strip()
                if pwd:
                    return pwd
        except Exception:
            pass
    return DEFAULT_ADMIN_PASSWORD

def save_admin_password(new_password):
    """保存新的管理员密码到文件"""
    with open(PASSWORD_FILE, 'w', encoding='utf-8') as f:
        f.write(new_password)


# ===== 模板管理 =====
def get_default_template():
    """返回默认模板"""
    return {
        "name": "默认模板",
        "detail_columns": DESIRED_COL_ORDER,
        "summary_agg_columns": ['合格长度', '计称重', '扣减长度'],
        "created_at": datetime.now().strftime('%Y-%m-%d %H:%M')
    }

def load_templates():
    """加载所有模板"""
    if not os.path.exists(TEMPLATES_FILE):
        default = get_default_template()
        save_templates([default])
        return [default]
    try:
        with open(TEMPLATES_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
            if not data:
                default = get_default_template()
                return [default]
            return data
    except Exception:
        return [get_default_template()]

def save_templates(templates):
    """保存模板列表"""
    with open(TEMPLATES_FILE, 'w', encoding='utf-8') as f:
        json.dump(templates, f, ensure_ascii=False, indent=2)

def get_template_by_name(templates, name):
    """按名称查找模板"""
    for t in templates:
        if t["name"] == name:
            return t
    return templates[0] if templates else get_default_template()


# ===== 问题反馈管理 =====
def load_issues():
    """加载所有问题反馈"""
    if not os.path.exists(ISSUES_FILE):
        return []
    try:
        with open(ISSUES_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return []

def save_issues(issues):
    """保存问题反馈列表"""
    with open(ISSUES_FILE, 'w', encoding='utf-8') as f:
        json.dump(issues, f, ensure_ascii=False, indent=2)

def push_issue(issue_data):
    """推送一条问题反馈"""
    issues = load_issues()
    issues.append(issue_data)
    save_issues(issues)


# ===== 辅助函数 =====
def load_source_file(file_bytes, is_admin=False):
    """加载源文件并返回各子表数据"""
    try:
        xls = pd.ExcelFile(io.BytesIO(file_bytes))
    except Exception as e:
        return None, None, None, None, f"文件读取失败: {e}"

    try:
        tray_list = []
        if '参数页' in xls.sheet_names:
            df_param = pd.read_excel(xls, sheet_name='参数页', header=None)
            for _, row in df_param.iterrows():
                val = str(row[0]).strip()
                if val and '托盘' not in val and val != 'nan' and val != '':
                    tray_list.append(val)

        df_group = None
        if '组托记录' in xls.sheet_names:
            # dtype=str 防止物料料号等长数字被自动转为浮点数导致精度丢失
            df_group = pd.read_excel(xls, sheet_name='组托记录', header=0, dtype=str)

        df_lookup = None
        if is_admin and '识别码' in xls.sheet_names:
            df_lookup = pd.read_excel(xls, sheet_name='识别码', header=0)

        df_mapping = None
        mapping_sheet = None
        for name in ['取值列', '取值列 ']:
            if name in xls.sheet_names:
                mapping_sheet = name
                break
        if is_admin and mapping_sheet:
            df_mapping = pd.read_excel(xls, sheet_name=mapping_sheet, header=0)

        return tray_list, df_group, df_lookup, df_mapping, None
    except Exception as e:
        return None, None, None, None, f"解析失败: {e}"


def build_detail_data(tray_numbers, group_df, lookup_df, mapping_df, ship_date, template=None):
    """根据托盘号生成明细数据，返回 (DataFrame, 缺失信息列表)"""
    missing_info = []

    if group_df is None or mapping_df is None or not tray_numbers:
        return None, missing_info

    # 使用模板的列顺序（如果提供）
    detail_col_order = template["detail_columns"] if template else DESIRED_COL_ORDER

    col_map = dict(zip(mapping_df.iloc[:, 0].astype(str), mapping_df.iloc[:, 1].astype(str)))
    tray_col = col_map.get('托盘号', '托号')

    if tray_col not in group_df.columns:
        st.error(f"组托记录中未找到托盘号列「{tray_col}」")
        return None, missing_info

    # 检查映射列是否存在于组托记录
    for detail_col, group_col in col_map.items():
        if group_col is None or pd.isna(group_col):
            continue
        if str(group_col) not in group_df.columns:
            missing_info.append(f"组托记录缺少列「{group_col}」(映射→发货清单列「{detail_col}」)")

    filtered = group_df[group_df[tray_col].astype(str).isin(tray_numbers)].copy()
    if len(filtered) == 0:
        return None, missing_info

    detail_rows = []
    for _, row in filtered.iterrows():
        new_row = {}
        for detail_col, group_col in col_map.items():
            new_row[detail_col] = row.get(str(group_col), None) if group_col is not None and not pd.isna(group_col) else None
        detail_rows.append(new_row)

    detail_df = pd.DataFrame(detail_rows)

    # 关联识别码
    if lookup_df is not None and '物料名称' in detail_df.columns:
        lookup_cols = [c for c in lookup_df.columns if c != '物料名称']
        for idx in detail_df.index:
            mat_name = str(detail_df.at[idx, '物料名称']).strip()
            match = lookup_df[lookup_df['物料名称'].astype(str).str.strip() == mat_name]
            if len(match) > 0:
                for lc in lookup_cols:
                    if lc not in detail_df.columns:
                        detail_df[lc] = None
                    if pd.isna(detail_df.at[idx, lc]):
                        detail_df.at[idx, lc] = match.iloc[0][lc]
            else:
                # 该物料名称在识别码表中未匹配
                if mat_name and mat_name != 'nan':
                    missing_info.append(f"物料「{mat_name}」(第{idx+1}行) 在识别码表中未找到匹配记录")

    # 设置发货时间
    detail_df['发货时间'] = ship_date.strftime('%Y-%m-%d')

    # 检查数据缺失
    for col in detail_df.columns:
        null_count = detail_df[col].isna().sum()
        if null_count > 0:
            missing_info.append(f"列「{col}」有 {null_count}/{len(detail_df)} 行数据缺失")

    return detail_df, missing_info


def build_summary_data(detail_df, product_type, ship_date, template=None):
    """从明细生成汇总，返回 (DataFrame, 表头标题)"""
    if detail_df is None or '托盘号' not in detail_df.columns:
        return None, ""

    # 使用模板的汇总聚合列（如果提供）
    agg_cols = template["summary_agg_columns"] if template else ['合格长度', '计称重', '扣减长度']
    existing = [c for c in agg_cols if c in detail_df.columns]

    if not existing:
        return None, ""

    summary = detail_df.groupby('托盘号')[existing].agg(lambda x: pd.to_numeric(x, errors='coerce').sum())
    summary = summary.reset_index()
    summary.columns = ['托盘号'] + [f'求和项:{c}' for c in existing]

    # 生成表头: 产品类型 + 表名称 + 发货时间
    ptype = product_type.strip() if product_type else ""
    title = f"{ptype}产品发货清单汇总（{ship_date}）" if ptype else f"产品发货清单汇总（{ship_date}）"

    return summary, title


def export_to_excel(detail_df, summary_df, summary_title, template=None,
                    ship_date='', product_type=''):
    """导出Excel文件，内含「发货清单明细」和「发货清单汇总」两个独立子表（Sheet）"""
    output = io.BytesIO()
    wb = openpyxl.Workbook()

    # 使用模板列顺序
    detail_col_order = template["detail_columns"] if template else DESIRED_COL_ORDER

    # ------- 样式定义 -------
    # 主标题（每个 Sheet 顶部）
    main_title_font = Font(bold=True, size=16, name='Microsoft YaHei', color='1F3864')
    main_title_fill = PatternFill('solid', fgColor='D6E4F0')

    # 列头行
    header_font = Font(bold=True, size=10, name='Microsoft YaHei', color='FFFFFF')
    header_fill_detail = PatternFill('solid', fgColor='2F5496')
    header_fill_summary = PatternFill('solid', fgColor='4472C4')

    # 数据行
    data_font = Font(size=10, name='Microsoft YaHei', color='333333')
    row_fill_even = PatternFill('solid', fgColor='F2F7FB')
    row_fill_odd = PatternFill('solid', fgColor='FFFFFF')

    # 总计行
    total_fill = PatternFill('solid', fgColor='E2EFDA')
    total_font = Font(bold=True, size=11, name='Microsoft YaHei', color='375623')

    # 边框
    thin_border = Border(
        left=Side(style='thin', color='B0B0B0'),
        right=Side(style='thin', color='B0B0B0'),
        top=Side(style='thin', color='B0B0B0'),
        bottom=Side(style='thin', color='B0B0B0')
    )
    outer_border = Border(
        left=Side(style='medium', color='1F3864'),
        right=Side(style='medium', color='1F3864'),
        top=Side(style='medium', color='1F3864'),
        bottom=Side(style='medium', color='1F3864')
    )

    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)

    # ------- 辅助函数：写一个 Sheet 的数据表格 -------
    def write_data_sheet(ws, df, header_fill, title_text=None):
        """写入数据到工作表中，含标题行、列头、数据行、交替色"""
        max_cols = len(df.columns) if df is not None and len(df.columns) > 0 else 4
        row = 1

        # --- 主标题行 ---
        if title_text:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_cols)
            tc = ws.cell(row=row, column=1, value=title_text)
            tc.font = main_title_font
            tc.fill = main_title_fill
            tc.alignment = center_align
            tc.border = outer_border
            ws.row_dimensions[row].height = 40
            for c in range(2, max_cols + 1):
                bc = ws.cell(row=row, column=c)
                bc.fill = main_title_fill
                bc.border = outer_border
            row += 1
            # 标题和数据表之间的间距
            ws.row_dimensions[row].height = 8
            row += 1

        if df is None or len(df) == 0:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_cols)
            ec = ws.cell(row=row, column=1, value="（暂无数据）")
            ec.font = Font(size=11, name='Microsoft YaHei', color='999999', italic=True)
            ec.alignment = center_align
            return

        # --- 列头行 ---
        ws.row_dimensions[row].height = 26
        for col_idx, col_name in enumerate(df.columns, 1):
            cell = ws.cell(row=row, column=col_idx, value=col_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
        row += 1

        # --- 标识出需要以文本格式存储的列（防止长数字被科学计数法或截断） ---
        text_format_cols = {c for c in df.columns if any(
            keyword in str(c) for keyword in ['料号', '编号', '号码', '代码', '编码', '类型号']
        )}

        # --- 数据行 ---
        for i, (_, data_row) in enumerate(df.iterrows()):
            ws.row_dimensions[row].height = 22
            rfill = row_fill_even if i % 2 == 0 else row_fill_odd
            for col_idx, col_name in enumerate(df.columns, 1):
                val = data_row[col_name]
                if pd.isna(val):
                    val = ''
                # 编码类列强制转为字符串写入单元格，从根本上防止科学计数法
                if col_name in text_format_cols and val != '':
                    val = str(val).strip()
                    # 去除 pandas 浮点数遗留的 ".0" 后缀
                    if val.endswith('.0'):
                        try:
                            float(val)
                            val = val[:-2]
                        except ValueError:
                            pass
                cell = ws.cell(row=row, column=col_idx, value=val)
                cell.font = data_font
                cell.alignment = center_align
                cell.border = thin_border
                cell.fill = rfill
                # 编码类列单元格格式设为文本
                if col_name in text_format_cols:
                    cell.number_format = '@'
            row += 1
        data_end_row = row - 1

        return row  # 返回下一可用行号，用于做总计行

    def auto_col_width(ws, max_cols, max_row):
        """根据内容自动调整列宽"""
        for col_idx in range(1, max_cols + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 10
            for r in range(1, max_row + 1):
                cell_val = str(ws.cell(row=r, column=col_idx).value or '')
                cn = sum(1 for ch in cell_val if '\u4e00' <= ch <= '\u9fff')
                max_len = max(max_len, cn * 2.2 + len(cell_val) - cn)
            ws.column_dimensions[col_letter].width = min(max_len + 4, 36)

    def set_print_settings(ws):
        """设置打印属性"""
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins = PageMargins(
            left=0.5, right=0.5, top=0.6, bottom=0.6,
            header=0.3, footer=0.3
        )
        ws.sheet_view.zoomScale = 100

    # ------- 生成主标题文本 -------
    ptype = f"{product_type}" if product_type else ""
    sdate = f"（{ship_date}）" if ship_date else ""
    main_suffix = f"{sdate}" if sdate else ""
    main_label = f"{ptype}产品发货清单{main_suffix}" if ptype else f"发货清单{main_suffix}"

    # ------- Sheet 1：发货清单明细 -------
    ws_detail = wb.active
    ws_detail.title = "发货清单明细"

    if detail_df is not None and len(detail_df) > 0:
        ordered_cols = [c for c in detail_col_order if c in detail_df.columns]
        ordered_cols += [c for c in detail_df.columns if c not in detail_col_order]
        detail_ordered = detail_df[ordered_cols]
    else:
        detail_ordered = detail_df

    end_row = write_data_sheet(ws_detail, detail_ordered, header_fill_detail,
                               title_text=f"{main_label} — 明细" if main_label else "发货清单明细")

    if detail_ordered is not None and len(detail_ordered) > 0:
        max_cols_d = len(detail_ordered.columns)
        auto_col_width(ws_detail, max_cols_d, end_row)
    set_print_settings(ws_detail)
    ws_detail.freeze_panes = 'A3'  # 冻结标题+列头

    # ------- Sheet 2：发货清单汇总 -------
    ws_summary = wb.create_sheet("发货清单汇总")

    if summary_df is not None and len(summary_df) > 0:
        end_row = write_data_sheet(ws_summary, summary_df, header_fill_summary,
                                   title_text=f"{summary_title or main_label} — 汇总" if main_label else
                                   (summary_title or "发货清单汇总"))

        # --- 总计行 ---
        ws_summary.row_dimensions[end_row].height = 26
        tl = ws_summary.cell(row=end_row, column=1, value="总计")
        tl.font = total_font
        tl.fill = total_fill
        tl.alignment = center_align
        tl.border = thin_border

        summary_data_start = end_row - len(summary_df)
        for col_idx in range(2, len(summary_df.columns) + 1):
            col_letter = get_column_letter(col_idx)
            cell = ws_summary.cell(row=end_row, column=col_idx)
            cell.value = f'=SUM({col_letter}{summary_data_start}:{col_letter}{end_row - 1})'
            cell.font = total_font
            cell.fill = total_fill
            cell.alignment = center_align
            cell.border = thin_border
        end_row += 1

        max_cols_s = len(summary_df.columns)
        auto_col_width(ws_summary, max_cols_s, end_row)
    else:
        write_data_sheet(ws_summary, None, header_fill_summary,
                         title_text=f"{summary_title or main_label} — 汇总")
        auto_col_width(ws_summary, 4, 3)

    set_print_settings(ws_summary)
    ws_summary.freeze_panes = 'A3'

    wb.save(output)
    output.seek(0)
    return output


# ==============================
# 自动加载服务端数据
# ==============================
if st.session_state.lookup_table is None:
    st.session_state.lookup_table = load_lookup_table()
if st.session_state.column_mapping is None:
    st.session_state.column_mapping = load_mapping_table()

# 自动从识别码提取产品类型（产品型号第一个值）
if not st.session_state.product_type:
    st.session_state.product_type = get_product_type_from_lookup(st.session_state.lookup_table)

# 加载模板列表
if not st.session_state.templates:
    st.session_state.templates = load_templates()


# ==============================
# UI: 侧边栏
# ==============================
with st.sidebar:
    st.header("🔐 用户身份")
    role = st.radio(
        "选择角色",
        ["普通用户", "管理员"],
        index=0 if st.session_state.role != 'admin' else 1,
        horizontal=True,
        key="role_radio"
    )

    if role == "管理员":
        pwd = st.text_input("管理员密码", type="password", key="admin_pwd")
        if st.button("🔑 登录", use_container_width=True):
            current_pwd = load_admin_password()
            if pwd == current_pwd:
                st.session_state.role = 'admin'
                st.session_state.logged_in = True
                st.success("✅ 管理员模式")
                st.rerun()
            else:
                st.error("❌ 密码错误")
        else:
            # 如果已登录但还没输入密码
            if st.session_state.role != 'admin':
                st.warning("请输入管理员密码后点击登录")

        # 管理员已登录后显示修改密码入口
        if st.session_state.role == 'admin':
            st.divider()
            with st.expander("🔒 修改管理员密码", expanded=False):
                new_pwd = st.text_input("新密码", type="password", key="new_pwd")
                confirm_pwd = st.text_input("确认新密码", type="password", key="confirm_pwd")
                if st.button("💾 保存新密码", use_container_width=True, key="save_pwd"):
                    if not new_pwd:
                        st.error("密码不能为空")
                    elif new_pwd != confirm_pwd:
                        st.error("两次输入的密码不一致")
                    else:
                        save_admin_password(new_pwd)
                        st.success("✅ 密码已更新，下次登录生效")
    else:
        st.session_state.role = 'user'
        st.session_state.logged_in = True
        st.info("👤 当前：普通用户模式")

    st.divider()

    # ---- 服务端数据状态 ----
    srv_ready = server_data_ready()
    st.subheader("🖥️ 服务端数据")
    if srv_ready:
        st.success(f"识别码 & 取值列已就绪")
    else:
        st.error("⚠️ 识别码或取值列未在服务器保存")
        if st.session_state.role != 'admin':
            st.caption("请联系管理员上传完整数据源初始化")
        else:
            st.caption("请上传完整源文件进行初始化")

    st.divider()

    # ---- 数据上传 ----
    if st.session_state.role == 'admin':
        st.header("📂 管理员数据上传")
        uploaded_file = st.file_uploader(
            "上传完整源文件（.xls / .xlsx）",
            type=['xls', 'xlsx'],
            help="需包含：参数页、组托记录、识别码、取值列四个子表",
            key="admin_upload"
        )

        if uploaded_file is not None:
            if st.button("🚀 导入全部数据并保存到服务器", use_container_width=True, type="primary"):
                with st.spinner("正在解析..."):
                    file_bytes = uploaded_file.read()
                    trays, group, lookup, mapping, err = load_source_file(file_bytes, is_admin=True)

                    if err:
                        st.error(err)
                    else:
                        if group is not None:
                            st.session_state.group_records = group
                            st.caption(f"✅ 组托记录: {len(group)} 条")
                        else:
                            st.warning("⚠️ 源文件中未找到「组托记录」子表")
                        if lookup is not None:
                            st.session_state.lookup_table = lookup
                            save_lookup_table(lookup)
                            # 自动更新产品类型
                            st.session_state.product_type = get_product_type_from_lookup(lookup)
                            st.caption(f"✅ 识别码已保存: {len(lookup)} 条")
                        else:
                            st.warning("⚠️ 源文件中未找到「识别码」子表")
                        if mapping is not None:
                            st.session_state.column_mapping = mapping
                            save_mapping_table(mapping)
                            st.caption(f"✅ 取值列已保存: {len(mapping)} 条")
                        else:
                            st.warning("⚠️ 源文件中未找到「取值列」子表")
                        if trays:
                            st.session_state.tray_numbers = trays
                            st.caption(f"📋 托盘号: {len(trays)} 个")
                        if group is not None:
                            st.session_state.source_file_name = uploaded_file.name
                            st.success("🎉 数据导入完成")

        # 管理员也可以单独更新组托记录
        st.divider()
        st.caption("或：仅更新组托记录（使用服务器中已保存的识别码和取值列）：")
        group_file = st.file_uploader(
            "上传组托记录文件",
            type=['xls', 'xlsx'],
            key="group_admin_upload"
        )
        if group_file is not None:
            if st.button("📥 导入组托记录", use_container_width=True, key="import_group_admin"):
                try:
                    xls = pd.ExcelFile(io.BytesIO(group_file.read()))
                    # dtype=str 防止物料料号等长数字被自动转为浮点数导致精度丢失
                    df_group = pd.read_excel(xls, sheet_name='组托记录', header=0, dtype=str)
                    st.session_state.group_records = df_group
                    st.session_state.source_file_name = group_file.name

                    if '参数页' in xls.sheet_names:
                        df_param = pd.read_excel(xls, sheet_name='参数页', header=None)
                        trays = [str(row[0]).strip() for _, row in df_param.iterrows()
                                 if str(row[0]).strip() and '托盘' not in str(row[0]).strip()]
                        st.session_state.tray_numbers = trays

                    st.success(f"✅ 导入组托记录 {len(df_group)} 条")
                except Exception as e:
                    st.error(f"导入失败: {e}")

    else:
        # 普通用户
        st.header("📂 组托记录上传")
        uploaded_file = st.file_uploader(
            "上传组托记录文件（.xls / .xlsx）",
            type=['xls', 'xlsx'],
            help="上传包含「组托记录」和「参数页」子表的Excel文件",
            key="user_upload"
        )

        if uploaded_file is not None:
            if st.button("🚀 导入组托记录", use_container_width=True, type="primary"):
                with st.spinner("正在解析..."):
                    try:
                        file_bytes = uploaded_file.read()
                        xls = pd.ExcelFile(io.BytesIO(file_bytes))

                        # dtype=str 防止物料料号等长数字被自动转为浮点数导致精度丢失
                        df_group = pd.read_excel(xls, sheet_name='组托记录', header=0, dtype=str)
                        st.session_state.group_records = df_group

                        if '参数页' in xls.sheet_names:
                            df_param = pd.read_excel(xls, sheet_name='参数页', header=None)
                            trays = [str(row[0]).strip() for _, row in df_param.iterrows()
                                     if str(row[0]).strip() and '托盘' not in str(row[0]).strip()]
                            st.session_state.tray_numbers = trays

                        st.session_state.source_file_name = uploaded_file.name
                        st.success(f"✅ 导入成功")
                        st.caption(f"组托记录: {len(df_group)} 条 | 托盘号: {len(st.session_state.tray_numbers)} 个")

                        if not srv_ready:
                            st.warning("⚠️ 服务器识别码/取值列未就绪，请联系管理员初始化")
                    except Exception as e:
                        st.error(f"解析失败: {e}")

    st.divider()

    # ---- 托盘号管理 ----
    st.subheader("📋 托盘号管理")
    tray_text = st.text_area(
        "批量输入（每行一个）",
        value='\n'.join(st.session_state.tray_numbers) if st.session_state.tray_numbers else '',
        height=140,
        key="tray_input",
        help="可直接从Excel中复制粘贴整列托盘号"
    )

    c1, c2 = st.columns(2)
    with c1:
        if st.button("✅ 更新", use_container_width=True, key="update_trays"):
            new_trays = [t.strip() for t in tray_text.strip().split('\n') if t.strip()]
            st.session_state.tray_numbers = new_trays
            st.success(f"已更新 {len(new_trays)} 个")
    with c2:
        if st.button("🗑️ 清空", use_container_width=True, key="clear_trays"):
            st.session_state.tray_numbers = []
            st.rerun()

    st.divider()

    # ---- 模板选择 ----
    st.subheader("📄 报表模板")
    template_names = [t["name"] for t in st.session_state.templates]
    selected_template_name = st.selectbox(
        "选择模板",
        template_names,
        index=template_names.index(st.session_state.selected_template) if st.session_state.selected_template in template_names else 0,
        key="template_selector"
    )
    st.session_state.selected_template = selected_template_name
    current_template = get_template_by_name(st.session_state.templates, selected_template_name)
    if st.session_state.role == 'admin':
        st.caption(f"明细列: {len(current_template['detail_columns'])} | 汇总列: {current_template['summary_agg_columns']}")

    st.divider()

    # ---- 发货时间 & 产品类型 ----
    st.subheader("📅 发货时间")
    ship_date = st.date_input(
        "选择发货日期",
        value=st.session_state.ship_date,
        key="ship_date_picker"
    )
    st.session_state.ship_date = ship_date
    st.caption(f"当前：{ship_date.strftime('%Y-%m-%d')}")

    st.subheader("🏷️ 产品类型")
    # 自动从识别码「产品型号」提取第一个值
    auto_product = get_product_type_from_lookup(st.session_state.lookup_table)
    if auto_product and not st.session_state.product_type:
        st.session_state.product_type = auto_product

    product_type = st.text_input(
        "产品类型（自动取自识别码产品型号）",
        value=st.session_state.product_type,
        key="product_type_input",
        placeholder="自动从识别码提取"
    )
    st.session_state.product_type = product_type
    if auto_product:
        st.caption(f"自动提取自识别码: **{auto_product}**")


# ==============================
# UI: 主内容区
# ==============================
st.title("📦 发货清单自动生成系统")
st.caption("基于托盘号自动匹配组托记录，一键生成发货清单明细与汇总")

# 根据角色构建 Tab
if st.session_state.role == 'admin':
    tab_names = ["📊 数据预览与生成", "🔗 识别码编辑", "📐 取值列映射", "📄 模板管理", "🐛 问题反馈", "📥 导出"]
else:
    tab_names = ["📊 数据预览与生成", "📥 导出"]

tabs = st.tabs(tab_names)


# ===================================
# Tab: 数据预览与生成
# ===================================
with tabs[0]:
    # 状态概览
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.metric("托盘号", len(st.session_state.tray_numbers))
    with m2:
        n_group = len(st.session_state.group_records) if st.session_state.group_records is not None else 0
        st.metric("组托记录", n_group)
    with m3:
        n_detail = len(st.session_state.detail_data) if st.session_state.detail_data is not None else 0
        st.metric("明细记录", n_detail)
    with m4:
        n_summary = len(st.session_state.summary_data) if st.session_state.summary_data is not None else 0
        st.metric("汇总托盘", n_summary)

    # 服务端数据状态（普通用户可见）
    if st.session_state.role != 'admin':
        status_parts = []
        if st.session_state.lookup_table is not None:
            status_parts.append(f"🟢 识别码: {len(st.session_state.lookup_table)} 条")
        else:
            status_parts.append("🔴 识别码: 未加载")
        if st.session_state.column_mapping is not None:
            status_parts.append(f"🟢 取值列: {len(st.session_state.column_mapping)} 条")
        else:
            status_parts.append("🔴 取值列: 未加载")
        st.caption("  |  ".join(status_parts))

    st.divider()

    # 托盘号列表
    if st.session_state.tray_numbers:
        with st.expander(f"查看托盘号（共 {len(st.session_state.tray_numbers)} 个）", expanded=False):
            cols = st.columns(5)
            for i, t in enumerate(st.session_state.tray_numbers):
                cols[i % 5].code(t)

    # 操作按钮
    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("🔍 生成发货清单明细", use_container_width=True, type="primary"):
            if not st.session_state.tray_numbers:
                st.error("请先在左侧输入托盘号")
            elif st.session_state.group_records is None:
                st.error("请先上传组托记录")
            elif st.session_state.column_mapping is None:
                st.error("取值列映射未加载，请联系管理员上传完整源文件初始化")
            else:
                with st.spinner("正在匹配数据..."):
                    detail_df, missing = build_detail_data(
                        st.session_state.tray_numbers,
                        st.session_state.group_records,
                        st.session_state.lookup_table,
                        st.session_state.column_mapping,
                        st.session_state.ship_date,
                        current_template
                    )
                    if detail_df is not None:
                        st.session_state.detail_data = detail_df
                        st.session_state.missing_info = missing

                        # 自动生成汇总
                        summary_df, title = build_summary_data(
                            detail_df,
                            st.session_state.product_type,
                            st.session_state.ship_date.strftime('%Y-%m-%d'),
                            current_template
                        )
                        st.session_state.summary_data = summary_df
                        st.session_state.summary_title = title

                        msg = f"✅ 生成 {len(detail_df)} 条明细"
                        if summary_df is not None:
                            msg += f"，汇总 {len(summary_df)} 个托盘"
                        st.success(msg)

                        if missing:
                            with st.expander(f"⚠️ 数据异常提示（{len(missing)} 项）", expanded=True):
                                for m in missing:
                                    st.warning(f"• {m}")
                    else:
                        if missing:
                            st.info("📋 问题汇总：")
                            for m in missing:
                                st.warning(f"• {m}")
                        st.error("未找到匹配数据，请检查托盘号")

    with b2:
        if st.button("📊 生成汇总", use_container_width=True):
            if st.session_state.detail_data is not None:
                summary_df, title = build_summary_data(
                    st.session_state.detail_data,
                    st.session_state.product_type,
                    st.session_state.ship_date.strftime('%Y-%m-%d'),
                    current_template
                )
                st.session_state.summary_data = summary_df
                st.session_state.summary_title = title
                st.success(f"✅ 汇总完成")
                if title:
                    st.info(f"📌 汇总表头：**{title}**")
            else:
                st.warning("请先生成明细")

    with b3:
        if st.button("🔄 全部重新生成", use_container_width=True):
            if st.session_state.tray_numbers and st.session_state.group_records is not None:
                if st.session_state.column_mapping is None:
                    st.error("取值列未加载，请先初始化服务端数据")
                else:
                    with st.spinner("重新生成中..."):
                        detail_df, missing = build_detail_data(
                            st.session_state.tray_numbers,
                            st.session_state.group_records,
                            st.session_state.lookup_table,
                            st.session_state.column_mapping,
                            st.session_state.ship_date,
                            current_template
                        )
                        if detail_df is not None:
                            st.session_state.detail_data = detail_df
                            st.session_state.missing_info = missing
                            summary_df, title = build_summary_data(
                                detail_df,
                                st.session_state.product_type,
                                st.session_state.ship_date.strftime('%Y-%m-%d'),
                                current_template
                            )
                            st.session_state.summary_data = summary_df
                            st.session_state.summary_title = title
                            msg = f"✅ 明细 {len(detail_df)} 条"
                            if summary_df is not None:
                                msg += f"，汇总 {len(summary_df)} 个托盘"
                            st.success(msg)
                            if missing:
                                with st.expander(f"⚠️ 数据异常提示（{len(missing)} 项）", expanded=True):
                                    for m in missing:
                                        st.warning(f"• {m}")
                        else:
                            st.error("未找到匹配数据")

    st.divider()

    # 明细展示
    if st.session_state.detail_data is not None:
        st.subheader(f"📋 发货清单明细")
        all_cols = list(st.session_state.detail_data.columns)
        display_order = current_template["detail_columns"] if current_template else DESIRED_COL_ORDER
        default_cols = [c for c in display_order if c in all_cols]
        selected_cols = st.multiselect("选择显示列", all_cols, default=default_cols, key="col_selector")
        display_df = st.session_state.detail_data[selected_cols] if selected_cols else st.session_state.detail_data
        st.dataframe(display_df, use_container_width=True, height=400)

        # 数据缺失汇总
        if st.session_state.missing_info:
            with st.expander(f"📋 数据异常汇总详情（{len(st.session_state.missing_info)} 项）", expanded=False):
                for info in st.session_state.missing_info:
                    st.warning(info)

            # 普通用户可推送问题给管理员
            if st.session_state.role != 'admin':
                c_fb1, c_fb2 = st.columns([3, 2])
                with c_fb1:
                    feedback_note = st.text_area("补充说明（可选）", placeholder="描述遇到的问题...", key="feedback_note", height=60)
                with c_fb2:
                    st.caption("")
                    st.caption("")
                    if st.button("📤 推送问题给管理员", use_container_width=True, key="push_issue"):
                        issue_data = {
                            "timestamp": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                            "issues": st.session_state.missing_info,
                            "note": feedback_note,
                            "tray_count": len(st.session_state.tray_numbers),
                            "detail_count": len(st.session_state.detail_data) if st.session_state.detail_data is not None else 0,
                            "template": st.session_state.selected_template,
                            "ship_date": st.session_state.ship_date.strftime('%Y-%m-%d'),
                            "status": "待处理"
                        }
                        push_issue(issue_data)
                        st.success("✅ 问题已推送给管理员")
    else:
        st.info("👆 点击「生成发货清单明细」开始")

    # 汇总展示
    if st.session_state.summary_data is not None:
        st.divider()
        st.subheader("📊 发货清单汇总")
        if st.session_state.summary_title:
            st.caption(f"**{st.session_state.summary_title}**")
        st.dataframe(st.session_state.summary_data, use_container_width=True)

    # ---- 快捷一键导出（生成数据后直接在当前Tab下载）----
    if st.session_state.detail_data is not None:
        st.divider()
        st.subheader("📥 快捷一键导出")

        # 自动补全汇总（如果尚未生成）
        if st.session_state.summary_data is None:
            summary_df, title = build_summary_data(
                st.session_state.detail_data,
                st.session_state.product_type,
                st.session_state.ship_date.strftime('%Y-%m-%d'),
                current_template
            )
            st.session_state.summary_data = summary_df
            st.session_state.summary_title = title

        summary_title = st.session_state.summary_title or '产品发货清单汇总'

        # 构建导出文件名：模板名称 + 产品型号 + 发货时间
        template_name = st.session_state.selected_template or '默认模板'
        product_type = st.session_state.product_type or ''
        ship_date_str = st.session_state.ship_date.strftime('%Y-%m-%d') if st.session_state.ship_date else ''
        file_parts = [p for p in [template_name, product_type, ship_date_str] if p]
        default_filename = '_'.join(file_parts) + '.xlsx' if file_parts else '发货清单.xlsx'

        quick_excel = export_to_excel(
            st.session_state.detail_data,
            st.session_state.summary_data,
            summary_title,
            current_template,
            ship_date=st.session_state.ship_date.strftime('%Y-%m-%d') if st.session_state.ship_date else '',
            product_type=st.session_state.product_type or ''
        )

        # 让用户可自行修改文件名
        user_filename = st.text_input(
            "📝 文件名（可自行修改）",
            value=default_filename,
            key="quick_export_filename",
            help="点击下载后，浏览器将弹出保存对话框，您可在其中选择存放位置"
        ).strip()
        if not user_filename:
            user_filename = default_filename
        if not user_filename.endswith('.xlsx'):
            user_filename += '.xlsx'

        col_q1, col_q2 = st.columns([2, 1])
        with col_q1:
            st.download_button(
                label=f"📥 一键导出 {user_filename}",
                data=quick_excel,
                file_name=user_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary"
            )
        with col_q2:
            st.caption("💡 一个文件含两个子表\nexport Tab 也可重复下载")
        st.caption("⚠️ 实际保存位置由浏览器下载设置决定，如需每次选择位置，请在浏览器设置中开启「下载前询问每个文件的保存位置」")


# ===================================
# Tab: 识别码编辑（仅管理员）
# ===================================
if st.session_state.role == 'admin':
    with tabs[1]:
        st.subheader("🔗 识别码表（服务端存储）")
        st.caption(f"存储路径: `{LOOKUP_FILE}`")

        col_left, col_right = st.columns([3, 1])
        with col_left:
            if st.session_state.lookup_table is not None:
                edited = st.data_editor(
                    st.session_state.lookup_table,
                    use_container_width=True,
                    num_rows="dynamic",
                    key="lookup_editor",
                    height=400
                )
                cb1, cb2, cb3 = st.columns(3)
                with cb1:
                    if st.button("💾 保存到服务器", use_container_width=True, type="primary", key="save_lookup"):
                        st.session_state.lookup_table = edited
                        save_lookup_table(edited)
                        st.session_state.product_type = get_product_type_from_lookup(edited)
                        st.success("✅ 已保存")
                with cb2:
                    if st.button("🔄 重新加载", use_container_width=True, key="reload_lookup"):
                        st.session_state.lookup_table = load_lookup_table()
                        st.rerun()
                with cb3:
                    if st.button("🗑️ 清空识别码", use_container_width=True, key="clear_lookup"):
                        if os.path.exists(LOOKUP_FILE):
                            os.remove(LOOKUP_FILE)
                        st.session_state.lookup_table = None
                        st.success("已清空")
                        st.rerun()
            else:
                st.warning("⚠️ 识别码表为空，请上传完整源文件初始化")
                if st.button("📥 从服务器加载", key="load_lookup_btn"):
                    st.session_state.lookup_table = load_lookup_table()
                    st.rerun()
        with col_right:
            if st.session_state.lookup_table is not None:
                st.metric("记录数", len(st.session_state.lookup_table))
                st.caption("识别码列：")
                for c in st.session_state.lookup_table.columns:
                    st.caption(f"  • {c}")


# ===================================
# Tab: 取值列映射编辑（仅管理员）
# ===================================
if st.session_state.role == 'admin':
    with tabs[2]:
        st.subheader("📐 取值列映射（服务端存储）")
        st.caption(f"存储路径: `{MAPPING_FILE}`")

        col_left, col_right = st.columns([3, 1])
        with col_left:
            if st.session_state.column_mapping is not None:
                edited = st.data_editor(
                    st.session_state.column_mapping,
                    use_container_width=True,
                    num_rows="dynamic",
                    key="mapping_editor",
                    height=400
                )
                cb1, cb2 = st.columns(2)
                with cb1:
                    if st.button("💾 保存到服务器", use_container_width=True, type="primary", key="save_mapping"):
                        st.session_state.column_mapping = edited
                        save_mapping_table(edited)
                        st.success("✅ 已保存")
                with cb2:
                    if st.button("🔄 重新加载", use_container_width=True, key="reload_mapping"):
                        st.session_state.column_mapping = load_mapping_table()
                        st.rerun()
            else:
                st.warning("⚠️ 取值列表为空，请上传完整源文件初始化")
                if st.button("📥 从服务器加载", key="load_mapping_btn"):
                    st.session_state.column_mapping = load_mapping_table()
                    st.rerun()
        with col_right:
            if st.session_state.column_mapping is not None:
                st.metric("映射数", len(st.session_state.column_mapping))


# ===================================
# Tab: 模板管理（仅管理员）
# ===================================
if st.session_state.role == 'admin':
    with tabs[3]:
        st.subheader("📄 报表模板管理")
        st.caption("创建自定义模板，定义明细列顺序和汇总聚合列")

        # ---- 一键导入区域 ----
        with st.expander("📥 一键导入模板（从Excel文件）", expanded=False):
            st.caption("上传包含「明细列」和「汇总列」两个子表的Excel文件，\n系统自动提取列名并填充表单")
            st.caption("文件格式：Sheet「明细列」第一列为发货清单明细的列名（按顺序），\nSheet「汇总列」第一列为汇总聚合的列名")
            tmpl_file = st.file_uploader(
                "上传模板Excel文件",
                type=['xlsx', 'xls'],
                key="tmpl_import_file",
                label_visibility="collapsed"
            )
            if tmpl_file is not None:
                c_imp1, c_imp2 = st.columns([2, 1])
                with c_imp1:
                    if st.button("📥 一键导入并填充表单", use_container_width=True, type="primary", key="do_import_tmpl"):
                        try:
                            file_bytes = tmpl_file.read()
                            xls = pd.ExcelFile(io.BytesIO(file_bytes))
                            detail_cols = []
                            agg_cols = []
                            imported_name = os.path.splitext(tmpl_file.name)[0]

                            # 读取明细列
                            if '明细列' in xls.sheet_names:
                                df_d = pd.read_excel(xls, sheet_name='明细列', header=None)
                                detail_cols = [str(v).strip() for v in df_d.iloc[:, 0].dropna()
                                               if str(v).strip() and str(v).strip() != 'nan']
                            else:
                                # 兜底：读取第一个sheet的列名
                                df_first = pd.read_excel(xls, sheet_name=0, header=0)
                                detail_cols = [str(c).strip() for c in df_first.columns
                                               if str(c).strip() and 'Unnamed' not in str(c)]

                            if not detail_cols:
                                st.error("❌ 未找到有效的明细列定义，请检查Excel格式")
                            else:
                                # 读取汇总列
                                if '汇总列' in xls.sheet_names:
                                    df_a = pd.read_excel(xls, sheet_name='汇总列', header=None)
                                    agg_cols = [str(v).strip() for v in df_a.iloc[:, 0].dropna()
                                                if str(v).strip() and str(v).strip() != 'nan']

                                # 存入session_state
                                st.session_state.tmpl_imported_detail = detail_cols
                                st.session_state.tmpl_imported_agg = agg_cols
                                st.session_state.tmpl_imported_name = imported_name
                                st.session_state.tmpl_import_flag = True

                                st.success(f"✅ 导入成功：明细 {len(detail_cols)} 列，汇总 {len(agg_cols)} 列")
                                st.rerun()
                        except Exception as e:
                            st.error(f"❌ 导入失败: {e}")
                with c_imp2:
                    if st.button("🗑️ 清除导入", use_container_width=True, key="clear_import_tmpl"):
                        st.session_state.tmpl_import_flag = False
                        st.session_state.tmpl_imported_detail = []
                        st.session_state.tmpl_imported_agg = []
                        st.session_state.tmpl_imported_name = ""
                        st.rerun()

        # 清除导入标记（当选择不同模板时自动清除）
        prev_selected = st.session_state.get('_prev_tmpl_selection', '')
        cur_selected = st.session_state.get('tmpl_list_selector', '')

        col_tmpl, col_info = st.columns([2, 1])
        with col_tmpl:
            # 模板列表
            template_names_list = [t["name"] for t in st.session_state.templates]
            selected_tmpl = st.selectbox(
                "已有模板",
                template_names_list,
                key="tmpl_list_selector"
            )

            # 切换模板时清除导入标记
            if prev_selected and prev_selected != selected_tmpl:
                st.session_state.tmpl_import_flag = False
            st.session_state['_prev_tmpl_selection'] = selected_tmpl

            tmpl_data = get_template_by_name(st.session_state.templates, selected_tmpl)

            # 根据导入标记决定表单默认值
            if st.session_state.get('tmpl_import_flag'):
                default_name = st.session_state.get('tmpl_imported_name', tmpl_data['name'])
                default_detail = '\n'.join(st.session_state.get('tmpl_imported_detail', tmpl_data['detail_columns']))
                default_agg = '\n'.join(st.session_state.get('tmpl_imported_agg', tmpl_data['summary_agg_columns']))
            else:
                default_name = tmpl_data['name']
                default_detail = '\n'.join(tmpl_data['detail_columns'])
                default_agg = '\n'.join(tmpl_data['summary_agg_columns'])

            # 模板名称
            new_tmpl_name = st.text_input("模板名称", value=default_name, key="tmpl_name_input")

            # 明细列编辑
            st.caption("**明细列顺序**（一行一列名）")
            detail_cols_text = st.text_area(
                "明细列",
                value=default_detail,
                height=200,
                key="tmpl_detail_cols",
                help="每行一个列名，按输出顺序排列"
            )

            # 汇总聚合列编辑
            st.caption("**汇总聚合列**（一行一列名）")
            agg_cols_text = st.text_area(
                "汇总聚合列",
                value=default_agg,
                height=80,
                key="tmpl_agg_cols",
                help="每行一个列名，这些列将按托盘号分组求和"
            )

            # 按钮
            cb1, cb2, cb3, cb4 = st.columns(4)
            with cb1:
                if st.button("💾 创建/更新模板", use_container_width=True, type="primary", key="save_template"):
                    name = new_tmpl_name.strip()
                    if not name:
                        st.error("模板名称不能为空")
                    else:
                        detail_cols = [c.strip() for c in detail_cols_text.strip().split('\n') if c.strip()]
                        agg_cols = [c.strip() for c in agg_cols_text.strip().split('\n') if c.strip()]
                        if not detail_cols:
                            st.error("明细列不能为空")
                        else:
                            new_tmpl = {
                                "name": name,
                                "detail_columns": detail_cols,
                                "summary_agg_columns": agg_cols,
                                "created_at": datetime.now().strftime('%Y-%m-%d %H:%M')
                            }

                            templates = st.session_state.templates
                            found = False
                            for i, t in enumerate(templates):
                                if t["name"] == name:
                                    templates[i] = new_tmpl
                                    found = True
                                    break
                            if not found:
                                templates.append(new_tmpl)

                            save_templates(templates)
                            st.session_state.templates = templates
                            st.session_state.selected_template = name
                            # 清除导入标记
                            st.session_state.tmpl_import_flag = False
                            st.success(f"✅ 模板「{name}」已保存")
                            st.rerun()
            with cb2:
                if st.button("➕ 新建空白", use_container_width=True, key="new_template"):
                    st.session_state.tmpl_creating = True
                    st.rerun()
            with cb3:
                if st.button("🔄 重置为默认", use_container_width=True, key="reset_template"):
                    default = get_default_template()
                    templates = st.session_state.templates
                    # 更新或添加默认模板
                    found = False
                    for i, t in enumerate(templates):
                        if t["name"] == "默认模板":
                            templates[i] = default
                            found = True
                            break
                    if not found:
                        templates.append(default)
                    save_templates(templates)
                    st.session_state.templates = templates
                    st.success("✅ 已重置默认模板")
                    st.rerun()
            with cb4:
                if st.button("🗑️ 删除此模板", use_container_width=True, key="delete_template"):
                    name = selected_tmpl
                    templates = [t for t in st.session_state.templates if t["name"] != name]
                    if not templates:
                        templates = [get_default_template()]
                    save_templates(templates)
                    st.session_state.templates = templates
                    st.session_state.selected_template = templates[0]["name"]
                    st.success(f"✅ 模板「{name}」已删除")
                    st.rerun()

        with col_info:
            st.metric("模板数量", len(st.session_state.templates))
            st.caption("**已有模板：**")
            for t in st.session_state.templates:
                st.caption(f"  • {t['name']}")

    # ===================================
    # Tab: 问题反馈（仅管理员）
    # ===================================
    with tabs[4]:
        st.subheader("🐛 用户问题反馈")
        st.caption("查看普通用户推送的数据异常问题")

        issues = load_issues()
        if issues:
            # 筛选按钮
            col_f1, col_f2, col_f3 = st.columns(3)
            with col_f1:
                status_filter = st.selectbox("状态筛选", ["全部", "待处理", "已处理"], key="issue_filter")
            with col_f2:
                if st.button("🔄 刷新", use_container_width=True, key="refresh_issues"):
                    st.rerun()
            with col_f3:
                if st.button("🗑️ 清空全部反馈", use_container_width=True, key="clear_issues"):
                    save_issues([])
                    st.success("已清空")
                    st.rerun()

            # 按时间倒序显示
            filtered = issues
            if status_filter != "全部":
                filtered = [i for i in issues if i.get("status", "待处理") == status_filter]

            for idx, issue in enumerate(reversed(filtered)):
                status_icon = "✅" if issue.get("status") == "已处理" else "🆕"
                with st.expander(
                    f"{status_icon} [{issue.get('timestamp', '未知')}] 模板: {issue.get('template', '默认')} | "
                    f"{issue.get('detail_count', 0)}条明细 | {issue.get('tray_count', 0)}个托盘",
                    expanded=(issue.get("status") != "已处理")
                ):
                    st.caption(f"**时间**: {issue.get('timestamp', '未知')}")
                    st.caption(f"**发货日期**: {issue.get('ship_date', '未知')}")
                    st.caption(f"**模板**: {issue.get('template', '默认')}")
                    st.caption(f"**明细数**: {issue.get('detail_count', 0)}条 | **托盘数**: {issue.get('tray_count', 0)}个")
                    if issue.get('note'):
                        st.warning(f"📝 补充说明: {issue.get('note')}")

                    st.write("**异常详情：**")
                    for isu in issue.get("issues", []):
                        st.warning(f"• {isu}")

                    # 标记已处理
                    full_idx = len(issues) - 1 - idx
                    if issue.get("status") != "已处理":
                        if st.button(f"✅ 标记为已处理", key=f"resolve_{full_idx}"):
                            issues[full_idx]["status"] = "已处理"
                            save_issues(issues)
                            st.success("已标记")
                            st.rerun()
        else:
            st.info("🎉 暂无用户反馈问题")


# ===================================
# Tab: 导出（管理员和普通用户均可使用）
# ===================================
export_tab_idx = 1 if st.session_state.role != 'admin' else 5
with tabs[export_tab_idx]:
    st.subheader("📥 一键导出")
    st.caption("一键导出为 Excel 文件，内含「发货清单明细」和「发货清单汇总」两个子表")

    if st.session_state.detail_data is not None:
        # 自动补全汇总（如果尚未生成）
        if st.session_state.summary_data is None:
            summary_df, title = build_summary_data(
                st.session_state.detail_data,
                st.session_state.product_type,
                st.session_state.ship_date.strftime('%Y-%m-%d'),
                current_template
            )
            st.session_state.summary_data = summary_df
            st.session_state.summary_title = title

        ec1, ec2 = st.columns(2)
        with ec1:
            st.metric("📋 明细记录数", len(st.session_state.detail_data))
        with ec2:
            n_s = len(st.session_state.summary_data) if st.session_state.summary_data is not None else 0
            st.metric("📊 汇总托盘数", n_s)

        st.divider()

        # 提前生成 Excel 数据，点击按钮即可直接下载（真正的一键导出）

        # 构建导出文件名：模板名称 + 产品型号 + 发货时间
        template_name = st.session_state.selected_template or '默认模板'
        product_type = st.session_state.product_type or ''
        ship_date_str = st.session_state.ship_date.strftime('%Y-%m-%d') if st.session_state.ship_date else ''
        file_parts = [p for p in [template_name, product_type, ship_date_str] if p]
        default_filename = '_'.join(file_parts) + '.xlsx' if file_parts else '发货清单.xlsx'

        summary_title = st.session_state.summary_title or '产品发货清单汇总'
        excel_data = export_to_excel(
            st.session_state.detail_data,
            st.session_state.summary_data,
            summary_title,
            current_template,
            ship_date=st.session_state.ship_date.strftime('%Y-%m-%d') if st.session_state.ship_date else '',
            product_type=st.session_state.product_type or ''
        )

        # 让用户可自行修改文件名
        user_filename = st.text_input(
            "📝 文件名（可自行修改）",
            value=default_filename,
            key="export_tab_filename",
            help="点击下载后，浏览器将弹出保存对话框，您可在其中选择存放位置"
        ).strip()
        if not user_filename:
            user_filename = default_filename
        if not user_filename.endswith('.xlsx'):
            user_filename += '.xlsx'

        st.download_button(
            label=f"📥 一键导出 {user_filename}",
            data=excel_data,
            file_name=user_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary"
        )
        st.caption("⚠️ 实际保存位置由浏览器下载设置决定，如需每次选择位置，请在浏览器设置中开启「下载前询问每个文件的保存位置」")
    else:
        st.info("👆 请先在「数据预览与生成」页签中生成明细数据")


# ===================================
# 底部状态栏
# ===================================
st.divider()
with st.container():
    cols = st.columns(6)
    with cols[0]:
        fname = st.session_state.source_file_name or "未加载"
        st.caption(f"📂 {fname}")
    with cols[1]:
        role_label = "👑 管理员" if st.session_state.role == 'admin' else "👤 普通用户"
        st.caption(role_label)
    with cols[2]:
        st.caption(f"📋 托盘: {len(st.session_state.tray_numbers)} 个")
    with cols[3]:
        s = "✅" if st.session_state.group_records is not None else "❌"
        st.caption(f"组托: {s}")
    with cols[4]:
        s = "✅" if st.session_state.detail_data is not None else "❌"
        st.caption(f"明细: {s}")
    with cols[5]:
        s = "✅" if st.session_state.summary_data is not None else "❌"
        st.caption(f"汇总: {s}")
