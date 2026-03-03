import streamlit as st
import pandas as pd
import json
import os
import copy
import requests
from pathlib import Path
from datetime import date, datetime

# ---------- 初始化配置 ----------
st.set_page_config(
    page_title="SHEIN 自动化提效工具 - 模板映射",
    page_icon="⚙️",
    layout="wide"
)

# 常量定义
CONFIG_DIR = Path("templates")
CONFIG_DIR.mkdir(exist_ok=True)

# 选项常量
OP_IGNORE = "无需处理/忽略"
OP_FIXED_SINGLE = "固定单选"
OP_FIXED_MULTI = "固定多选"
OP_FIXED_TEXT = "固定文本填写"
OP_FEISHU = "飞书动态匹配"
OP_IMAGE = "本地图片转直链"
OP_MANUAL = "运行态手动填写"
PROCESSING_OPTIONS = [OP_FIXED_SINGLE, OP_FIXED_MULTI, OP_FIXED_TEXT, OP_FEISHU, OP_IMAGE, OP_MANUAL, OP_IGNORE]

# 核心动态列关键词：运行态由操作员手动录入，配置态仅做标记
MANUAL_KEYWORDS = ["货号", "卖家SKU", "商品名称", "商品描述", "商品卖点", "默认商品"]

# ---------- 内部术语别名映射（UI 显示用，底层 Key 保持原 Excel 列名）----------
ALIAS_MAP = {
    "货号": "供方货号",
    "默认商品名称": "标题",
    "默认商品描述": "五点描述",
}

def _display_name(col_name):
    """返回 UI 展示名：如果有别名则显示 '别名 (原名)'，否则原样返回。"""
    for orig, alias in ALIAS_MAP.items():
        if orig in col_name:
            return f"{col_name} ({alias})"
    return col_name

# ---------- 初始化 Session State ----------
if 'excel_columns' not in st.session_state:
    st.session_state.excel_columns = []
if 'config_mapping' not in st.session_state:
    st.session_state.config_mapping = {}
if 'loaded_template_name' not in st.session_state:
    st.session_state.loaded_template_name = ""
if 'feishu_fields' not in st.session_state:
    st.session_state.feishu_fields = []  # 保存从飞书拉取到的真实字段列表

# 获取已保存的本地模板列表
def get_saved_templates():
    return [f.name for f in CONFIG_DIR.glob("*.json")]

# 读取本地模板文件
def load_template(filename):
    filepath = CONFIG_DIR / filename
    if filepath.exists():
        with open(filepath, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def _parse_excel_columns_from_bytes(excel_bytes):
    """从 Excel 字节解析表头、必填、规则，与第一步逻辑一致。返回 (clean_columns, excel_required_dict, excel_rules_dict)。"""
    from io import BytesIO
    try:
        xlsx = pd.ExcelFile(BytesIO(excel_bytes), engine='openpyxl')
        target_sheet = xlsx.sheet_names[1] if len(xlsx.sheet_names) > 1 else xlsx.sheet_names[0]
        df_meta = pd.read_excel(BytesIO(excel_bytes), sheet_name=target_sheet, header=None, nrows=10, engine='openpyxl')
        raw_columns_row = df_meta.iloc[1]
        raw_required_row = df_meta.iloc[3]
        raw_rules_row = df_meta.iloc[5]
        clean_columns = []
        excel_rules_dict = {}
        excel_required_dict = {}
        for col_name, req_val, rule_val in zip(raw_columns_row, raw_required_row, raw_rules_row):
            col_str = str(col_name).strip()
            if col_str and not col_str.startswith('Unnamed') and col_str != 'nan' \
               and not col_str.startswith('请先选择') and not col_str.startswith('请选择'):
                clean_columns.append(col_str)
                excel_rules_dict[col_str] = str(rule_val).strip()
                excel_required_dict[col_str] = str(req_val).strip() if pd.notna(req_val) else ""
        return clean_columns, excel_required_dict, excel_rules_dict
    except Exception:
        return [], {}, {}


def load_template_with_excel(filename):
    """加载 JSON 模板；若存在同名的 .xlsx 则一并加载并返回 (data, excel_bytes 或 None)。"""
    data = load_template(filename)
    base = Path(filename).stem
    xlsx_path = CONFIG_DIR / f"{base}.xlsx"
    excel_bytes = None
    if xlsx_path.exists():
        try:
            with open(xlsx_path, 'rb') as f:
                excel_bytes = f.read()
        except Exception:
            pass
    return data, excel_bytes

# 飞书 API: 获取 Tenant Access Token
def get_feishu_tenant_token(app_id: str, app_secret: str) -> str:
    url = "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal"
    headers = {"Content-Type": "application/json; charset=utf-8"}
    payload = {
        "app_id": app_id,
        "app_secret": app_secret
    }
    
    response = requests.post(url, headers=headers, json=payload, timeout=10)
    response.raise_for_status()
    res_json = response.json()
    
    if res_json.get("code") != 0:
        raise Exception(f"获取 Token 失败 (Code {res_json.get('code')}): {res_json.get('msg')}")
        
    return res_json.get("tenant_access_token")

# 飞书 API: 获取多维表格的所有字段
def fetch_feishu_bitable_fields(token: str, app_token: str, table_id: str):
    url = f"https://open.feishu.cn/open-apis/bitable/v1/apps/{app_token}/tables/{table_id}/fields"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json; charset=utf-8"
    }
    
    # 支持分页，单次最多100个字段
    all_fields = []
    page_token = ""
    has_more = True
    
    while has_more:
        params = {"page_size": 100}
        if page_token:
            params["page_token"] = page_token
            
        response = requests.get(url, headers=headers, params=params, timeout=15)
        response.raise_for_status()
        res_json = response.json()
        
        if res_json.get("code") != 0:
            raise Exception(f"获取表格字段失败 (Code {res_json.get('code')}): {res_json.get('msg')}")
            
        data = res_json.get("data", {})
        items = data.get("items", [])
        
        for item in items:
            all_fields.append(item.get("field_name"))
            
        has_more = data.get("has_more", False)
        page_token = data.get("page_token", "")
        
    return all_fields

# 飞书 API: 搜索多维表格记录（按字段精确匹配）
def search_feishu_record(token: str, app_token: str, table_id: str,
                         field_name: str, search_value: str):
    """
    在飞书多维表格中搜索 field_name == search_value 的记录。
    返回第一条匹配记录的 fields 字典；找不到返回 None。
    """
    # 检索值必须非空，否则飞书会返回 InvalidFilter
    _val = (search_value or "").strip()
    if not _val:
        raise ValueError("检索值不能为空，请填写卖家SKU（或复色时的每个SKU）后再生成。")

    if not (field_name or "").strip():
        raise ValueError("飞书检索列不能为空，请在第二步选择「飞书中对应的检索列」。")

    # 使用「列出记录」接口 + filter 查询参数（飞书文档支持）；避免 POST /records/search 的请求体格式导致 400
    url = f"https://open.feishu.cn/open-apis/bitable/v1/apps/{app_token}/tables/{table_id}/records"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json; charset=utf-8"
    }
    _fname = (field_name or "").strip()
    # 公式：CurrentValue.[字段名]="值"（值内双引号已转义）
    _val_esc = _val.replace("\\", "\\\\").replace('"', '\\"')
    filter_formula = f'CurrentValue.[{_fname}]="{_val_esc}"'
    params = {"page_size": 20, "filter": filter_formula}

    response = requests.get(url, headers=headers, params=params, timeout=15)
    response.raise_for_status()
    res_json = response.json()

    if res_json.get("code") != 0:
        _code = res_json.get("code")
        _msg = res_json.get("msg", "")
        if _code == 1254018 or _code == 1254818 or "InvalidFilter" in (_msg or ""):
            raise Exception(
                f"搜索记录失败 (Code {_code}): {_msg}\n"
                "请检查：①「飞书中对应的检索列」与多维表格中的字段名完全一致（区分中英文）；② 检索列对应的是「文本」类型。"
            )
        raise Exception(f"搜索记录失败 (Code {_code}): {_msg}")

    items = res_json.get("data", {}).get("items", [])
    if not items:
        return None

    # 返回第一条匹配记录的 fields
    record = items[0]
    fields = record.get("fields", {})

    # 飞书返回的字段值可能是复杂对象（如链接、人员等），统一提取为字符串
    clean_fields = {}
    for k, v in fields.items():
        if isinstance(v, list):
            # 多选/多值：取文本拼接
            parts = []
            for item in v:
                if isinstance(item, dict):
                    parts.append(item.get("text", item.get("name", str(item))))
                else:
                    parts.append(str(item))
            clean_fields[k] = ", ".join(parts)
        elif isinstance(v, dict):
            # 单个对象（如人员、链接）
            clean_fields[k] = v.get("text", v.get("name", str(v)))
        else:
            clean_fields[k] = str(v) if v is not None else ""

    return clean_fields

# ---------- 侧边栏：飞书环境配置区 ----------
FEISHU_CACHE_FILE = CONFIG_DIR / "feishu_auth.json"

def _is_deployed():
    """是否处于「已部署」环境：部署时在后台设 DEPLOYED=1，则不再读写飞书凭证文件，每人仅用自己当次填的 API，互不看到。"""
    v = os.environ.get("DEPLOYED", "").strip().lower()
    return v in ("1", "true", "yes")

def _load_feishu_cache():
    """从独立缓存文件加载飞书凭据；部署环境下不读文件，实现环境隔离（每人只看自己的）。"""
    if _is_deployed():
        return {}
    if FEISHU_CACHE_FILE.exists():
        try:
            with open(FEISHU_CACHE_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def _save_feishu_cache(data):
    """保存飞书凭据到独立缓存文件；部署环境下不写文件，避免同事的 API 被其他人看到。"""
    if _is_deployed():
        return
    try:
        with open(FEISHU_CACHE_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def _get_feishu_from_secrets():
    """若部署时在后台配置了 Secrets 或环境变量，则返回飞书凭据且不在页面展示，避免同事看到。"""
    # 1) Streamlit Cloud：st.secrets
    try:
        s = getattr(st, "secrets", None)
        if s and hasattr(s, "get"):
            feishu = s.get("feishu")
            if isinstance(feishu, dict) and all(k in feishu for k in ("app_id", "app_secret", "app_token", "table_id")):
                return feishu
            if all(s.get(k) for k in ("feishu_app_id", "feishu_app_secret", "feishu_app_token", "feishu_table_id")):
                return {
                    "app_id": s["feishu_app_id"],
                    "app_secret": s["feishu_app_secret"],
                    "app_token": s["feishu_app_token"],
                    "table_id": s["feishu_table_id"],
                }
    except Exception:
        pass
    # 2) 环境变量（Glitch / Railway / 自建等）
    try:
        a = os.environ.get("FEISHU_APP_ID") or os.environ.get("feishu_app_id")
        b = os.environ.get("FEISHU_APP_SECRET") or os.environ.get("feishu_app_secret")
        c = os.environ.get("FEISHU_APP_TOKEN") or os.environ.get("feishu_app_token")
        d = os.environ.get("FEISHU_TABLE_ID") or os.environ.get("feishu_table_id")
        if a and b and c and d:
            return {"app_id": a, "app_secret": b, "app_token": c, "table_id": d}
    except Exception:
        pass
    return None

# 优先使用部署后台配置的 Secrets（仅管理员可见，同事页面不展示）
_feishu_from_secrets = _get_feishu_from_secrets()

with st.sidebar:
    st.header("🔗 飞书多维表格配置")
    if _feishu_from_secrets:
        st.caption("飞书凭证已由管理员在后台配置，可直接使用，不会在页面上显示。")
        saved_fs = _feishu_from_secrets
        fs_app_id = saved_fs["app_id"]
        fs_app_secret = saved_fs["app_secret"]
        fs_app_token = saved_fs["app_token"]
        fs_table_id = saved_fs["table_id"]
    else:
        st.caption("填入凭证以动态获取最新字段（输入一次自动记住）")
        _fs_cache = _load_feishu_cache()
        saved_fs = _fs_cache or st.session_state.config_mapping.get("_feishu_auth", {})
        fs_app_id = st.text_input("App ID (自建应用)", value=saved_fs.get("app_id", ""))
        fs_app_secret = st.text_input("App Secret", type="password", value=saved_fs.get("app_secret", ""))
        fs_app_token = st.text_input("App Token (多维表格)", value=saved_fs.get("app_token", ""))
        fs_table_id = st.text_input("Table ID (数据表)", value=saved_fs.get("table_id", ""))

    if st.button("🔌 测试连接并获取飞书字段", use_container_width=True):
        if not all([fs_app_id, fs_app_secret, fs_app_token, fs_table_id]):
            st.error("请完整填写上方 4 个飞书凭证字段")
        else:
            with st.spinner("正在安全连接飞书开放平台..."):
                try:
                    token = get_feishu_tenant_token(fs_app_id, fs_app_secret)
                    fields = fetch_feishu_bitable_fields(token, fs_app_token, fs_table_id)
                    if not fields:
                        st.warning("请求成功，但该表格中似乎没有任何字段/列！")
                        st.session_state.feishu_fields = []
                    else:
                        st.session_state.feishu_fields = fields
                        if not _feishu_from_secrets:
                            _auth_data = {
                                "app_id": fs_app_id,
                                "app_secret": fs_app_secret,
                                "app_token": fs_app_token,
                                "table_id": fs_table_id
                            }
                            st.session_state.config_mapping["_feishu_auth"] = _auth_data
                            _save_feishu_cache(_auth_data)
                        st.success(f"✅ 成功连接！已拉取到 {len(fields)} 个字段。" + ("" if _feishu_from_secrets else "凭据已自动保存。"))
                except requests.exceptions.HTTPError as he:
                    st.error(f"网络异常 (HTTP {he.response.status_code}): 请检查 ID 是否存在或格式正确。")
                except Exception as e:
                    st.error(f"错误: {str(e)}")

    if st.session_state.feishu_fields:
        with st.expander(f"查看已缓存的 {len(st.session_state.feishu_fields)} 个字段"):
            st.write(st.session_state.feishu_fields)

# ---------- 主面板：页面切换（侧边栏底部） ----------
with st.sidebar:
    st.markdown("---")
    if 'current_step' not in st.session_state:
        st.session_state.current_step = "step1"
    _step_labels = {"step1": "📝 第一步：模板配置与保存", "step2": "🚀 第二步：生成上传文件"}
    _step_sel = st.radio("选择操作步骤", list(_step_labels.keys()),
                         format_func=lambda x: _step_labels[x], label_visibility="collapsed")
    st.session_state.current_step = _step_sel

# ================================================================
# ██ 第一步：模板配置与保存 ██
# ================================================================
if st.session_state.current_step == "step1":
    st.title("📝 第一步：模板配置与保存")
    st.markdown("上传官方模板，配置固定属性与飞书绑定关系，保存为模板文件。")
    st.subheader("📦 1. 快速加载已有模板 (可选)")
    saved_templates = get_saved_templates()
    
    col_sel, col_btn = st.columns([3, 1])
    with col_sel:
        selected_template = st.selectbox(
            "选择已保存的配置模板反填", 
            options=["-- 未选择 --"] + saved_templates,
            help="选择一个历史保存的 JSON 模板，将直接反填下方所有映射规则。"
        )
    with col_btn:
        st.write("") # 占位对齐
        st.write("")
        if st.button("🔄 一键加载模板"):
            if selected_template != "-- 未选择 --":
                try:
                    loaded_data = load_template(selected_template)
                    if not loaded_data:
                        st.warning("⚠️ 模板文件为空或不存在。")
                    else:
                        st.session_state.config_mapping = loaded_data
                        st.session_state.loaded_template_name = selected_template
                        # ── 清除所有 widget key 缓存（解决 Streamlit Widget Key 不随 index 更新的问题）──
                        _widget_prefixes = (
                            "type_", "val_", "disabled_val_",
                            "zone_attr_", "zone_qty_", "zone_currency_", "zone_date_",
                            "feishu_bind_",
                            "attr_req_", "attr_opt_",
                        )
                        _keys_to_del = [
                            k for k in list(st.session_state.keys())
                            if any(k.startswith(p) for p in _widget_prefixes)
                        ]
                        for _k in _keys_to_del:
                            del st.session_state[_k]
                        st.success(f"✅ 模板 [{selected_template}] 加载成功！规格属性、飞书绑定、件数、货币、日期等已选配置将直接反填到下方。")
                        if "_feishu_auth" in loaded_data:
                            st.info("检测到该模板内含飞书凭证缓存，正在左侧侧边栏自动填充。请手动点击『测试连接并获取飞书字段』以激活字段列表！")
                        st.rerun()  # 强制刷新页面，使已加载配置立即显示在下方选项区域
                except Exception as e:
                    st.error(f"❌ 加载模板失败: {str(e)}")
            else:
                st.warning("请先从左侧选择一个有效模板。")

    st.markdown("---")

    # ---------- 上传区与解析逻辑 ----------
    st.subheader("📤 2. 上传 SHEIN 官方商品模板")
    uploaded_file = st.file_uploader("拖拽或选择 .xlsx 文件，程序将自动读取表头进行映射配置", type=['xlsx'])

    if uploaded_file:
        # 保存原始 Excel 字节供第二步复用
        uploaded_file.seek(0)
        st.session_state['uploaded_excel_bytes'] = uploaded_file.read()
        uploaded_file.seek(0)
        try:
            # 读取指定 Sheet 和 表头
            # 注意: 业务要求为第2个 sheet (索引1), 第2行是列名，第6行是规则
            xlsx = pd.ExcelFile(uploaded_file, engine='openpyxl')
            target_sheet = xlsx.sheet_names[1] if len(xlsx.sheet_names) > 1 else xlsx.sheet_names[0]
        
            # 提取表头和规则 (前10行足矣)
            df_meta = pd.read_excel(uploaded_file, sheet_name=target_sheet, header=None, nrows=10, engine='openpyxl')
        
            raw_columns_row = df_meta.iloc[1]
            raw_required_row = df_meta.iloc[3]  # 第4行："必填" / "非必填"
            raw_rules_row = df_meta.iloc[5]
        
            clean_columns = []
            excel_rules_dict = {}
            excel_required_dict = {}  # {col_name: "必填" / "选填" / ...}
        
            for col_name, req_val, rule_val in zip(raw_columns_row, raw_required_row, raw_rules_row):
                col_str = str(col_name).strip()
                if col_str and not col_str.startswith('Unnamed') and col_str != 'nan' \
                   and not col_str.startswith('请先选择') and not col_str.startswith('请选择'):
                    clean_columns.append(col_str)
                    excel_rules_dict[col_str] = str(rule_val).strip()
                    excel_required_dict[col_str] = str(req_val).strip() if pd.notna(req_val) else ""
        
            if not clean_columns:
                st.error("❌ 未能在目标 Sheet 的第 2 行找到有效的表头列名，请检查 Excel 格式！")
                st.stop()
            
            st.session_state.excel_columns = clean_columns
            st.session_state.excel_rules_dict = excel_rules_dict
            st.session_state.excel_required_dict = excel_required_dict
        
            # 提取选项字典 (有效属性值 & 有效品牌列表)
            options_dict = {}
        
            # 1. 尝试解析【有效品牌列表】
            brand_sheet_name = next((s for s in xlsx.sheet_names if "有效品牌" in s), None)
            if brand_sheet_name:
                try:
                    df_brands = pd.read_excel(uploaded_file, sheet_name=brand_sheet_name, engine='openpyxl')
                    # 寻找包含品牌的列名
                    brand_col = next((col for col in df_brands.columns if col and ("品牌" in str(col) or "Brand" in str(col))), None)
                    if brand_col:
                        brand_list = df_brands[brand_col].dropna().astype(str).str.strip().tolist()
                        brand_list = [b for b in brand_list if b and b.lower() != 'nan']
                        if brand_list:
                            options_dict["品牌"] = brand_list
                except Exception as e:
                    st.warning(f"解析【有效品牌列表】出现警告 (可忽略): {e}")

            # 2. 尝试解析【有效属性值】—— 横向(Row-based)数据结构
            #    前2行废话，第3行表头，每行一个属性：Key在"属性"列，选项从第6列横向展开
            attr_sheet_name = next((s for s in xlsx.sheet_names if "有效属性" in s), None)
            _attr_debug = {}  # 诊断信息
            if attr_sheet_name:
                try:
                    # 先用 header=None 读取前几行，看看真实结构
                    df_raw_peek = pd.read_excel(
                        uploaded_file, sheet_name=attr_sheet_name,
                        header=None, nrows=8, engine='openpyxl'
                    )
                    _attr_debug['raw_peek_shape'] = str(df_raw_peek.shape)
                    _attr_debug['row0'] = [str(x) for x in df_raw_peek.iloc[0].tolist()[:10]]
                    _attr_debug['row1'] = [str(x) for x in df_raw_peek.iloc[1].tolist()[:10]]
                    _attr_debug['row2'] = [str(x) for x in df_raw_peek.iloc[2].tolist()[:10]]
                    if len(df_raw_peek) > 3:
                        _attr_debug['row3'] = [str(x) for x in df_raw_peek.iloc[3].tolist()[:10]]
                    if len(df_raw_peek) > 4:
                        _attr_debug['row4'] = [str(x) for x in df_raw_peek.iloc[4].tolist()[:10]]

                    df_attr = pd.read_excel(
                        uploaded_file, sheet_name=attr_sheet_name,
                        header=1, engine='openpyxl'  # row0=废话, row1=真正表头
                    )

                    _attr_debug['columns'] = [str(c) for c in df_attr.columns.tolist()[:15]]
                    _attr_debug['shape'] = str(df_attr.shape)

                    # 定位"属性"列：优先精确匹配，避免"属性类型"误命中
                    key_col_idx = None
                    for ci, c in enumerate(df_attr.columns):
                        if str(c).strip() == "属性" or str(c).strip() == "属性名" or str(c).strip() == "属性名称":
                            key_col_idx = ci
                            break
                    if key_col_idx is None:
                        # fallback: 包含"属性"但排除"属性类型"/"属性值"
                        for ci, c in enumerate(df_attr.columns):
                            cs = str(c).strip()
                            if "属性" in cs and "类型" not in cs and "值" not in cs and "必填" not in cs and "重要" not in cs:
                                key_col_idx = ci
                                break
                    if key_col_idx is None:
                        key_col_idx = 2  # 最终默认第3列
                    _attr_debug['key_col_idx'] = key_col_idx
                    _attr_debug['key_col_name'] = str(df_attr.columns[key_col_idx])

                    # 逐行横向提取选项
                    for _, row in df_attr.iterrows():
                        key_val = row.iloc[key_col_idx]
                        if pd.isna(key_val) or not str(key_val).strip():
                            continue
                        key_str = str(key_val).strip()

                        raw_opts = row.iloc[5:]
                        clean_opts = []
                        for v in raw_opts:
                            if pd.notna(v):
                                vs = str(v).strip()
                                if vs and vs.lower() != 'nan':
                                    clean_opts.append(vs)
                        if clean_opts:
                            options_dict[key_str] = clean_opts

                except Exception as e:
                    st.warning(f"解析【有效属性值】出现警告 (可忽略): {e}")
                    _attr_debug['error'] = str(e)

            # 【诊断面板】有效属性值解析结果
            with st.expander("🔬 有效属性值字典诊断（调试用）", expanded=True):
                if _attr_debug:
                    for dk, dv in _attr_debug.items():
                        st.write(f"**{dk}**: {dv}")
                st.markdown("---")
                attr_keys = [k for k in options_dict.keys() if k != "品牌"]
                st.write(f"**attr_dict 共 {len(attr_keys)} 个 Key**：{attr_keys[:20]}")
                if attr_keys:
                    first_k = attr_keys[0]
                    st.write(f"**示例 '{first_k}'**: {options_dict[first_k][:5]}...")


            st.session_state.dv_options_dict = {}

            # 3. 深度扫描主表原生下拉菜单 (Data Validation) —— 完整重构版
            def _extract_range_values(ws_ref, range_str):
                """从指定 Sheet 的指定范围提取所有非空字符串值。"""
                collected = []
                try:
                    # ✅ Bug Fix 1: 去掉 $ 符号，openpyxl 不支持 $F$6:$G$6 这种写法
                    clean_range = range_str.replace('$', '')
                    cells = ws_ref[clean_range]
                    if isinstance(cells, tuple):
                        for row_or_col in cells:
                            if isinstance(row_or_col, tuple):
                                for cell in row_or_col:
                                    if cell.value is not None:
                                        v = str(cell.value).strip()
                                        if v and v.lower() != 'nan':
                                            collected.append(v)
                            else:
                                if row_or_col.value is not None:
                                    v = str(row_or_col.value).strip()
                                    if v and v.lower() != 'nan':
                                        collected.append(v)
                    else:
                        if cells.value is not None:
                            v = str(cells.value).strip()
                            if v and v.lower() != 'nan':
                                collected.append(v)
                except Exception:
                    pass
                return collected

            def _parse_sheet_ref(ref_str, wb, target_sheet):
                """解析 'SheetName'!Range 或 SheetName!Range 格式，返回 (sheet_name, range_str)。"""
                if '!' not in ref_str:
                    return target_sheet, ref_str
                bang_idx = ref_str.index('!')
                sheet_name = ref_str[:bang_idx]
                rng = ref_str[bang_idx + 1:]
                # 去掉 Sheet 名两侧的引号
                if len(sheet_name) >= 2 and sheet_name[0] in ("'", '"') and sheet_name[-1] == sheet_name[0]:
                    sheet_name = sheet_name[1:-1]
                return sheet_name, rng

            def _resolve_sqref_to_colnames(dv, raw_columns_row):
                """根据 dv.sqref 解析出所有关联的列名列表。"""
                from openpyxl.utils.cell import coordinate_to_tuple
                names = []
                if not dv.sqref:
                    return names
                for rng in str(dv.sqref).split():
                    start_cell = rng.split(':')[0]
                    col_letter = ''.join(c for c in start_cell if c.isalpha())
                    if not col_letter:
                        continue
                    try:
                        _, start_col = coordinate_to_tuple(col_letter + '1')
                    except Exception:
                        continue
                    col_idx = start_col - 1
                    if 0 <= col_idx < len(raw_columns_row):
                        n = str(raw_columns_row.iloc[col_idx]).strip()
                        if n and not n.startswith('Unnamed') and n != 'nan':
                            names.append(n)
                return names

            def _map_dv_cols(dv, raw_columns_row, clean_vals, dv_dict, opt_dict):
                """根据 dv.sqref 将 clean_vals 写入对应列名字典（情况A和B共用）。"""
                if not clean_vals or not dv.sqref:
                    return
                for col_name_mapped in _resolve_sqref_to_colnames(dv, raw_columns_row):
                    dv_dict[col_name_mapped] = clean_vals
                    opt_dict[col_name_mapped] = clean_vals

            def _sanitize_for_named_range(val):
                """复现 Excel SUBSTITUTE 链：把特殊字符全部替换为下划线。"""
                special = ' -.()\'[]{}*+?？^$|\\/:;,<>!@#%&="~`'
                result = str(val)
                for ch in special:
                    result = result.replace(ch, '_')
                return result

            def _parse_indirect_cascade(f1_str, dv, raw_columns_row, wb, dv_local, options_dict):
                """解析 INDIRECT 级联公式，返回 cascade_config 或 None。"""
                import re
                from openpyxl.utils.cell import coordinate_to_tuple

                # 1. 提取父列字母（如 $CC7 → CC）
                parent_ref = re.search(r'\$([A-Z]+)\$?\d+', f1_str)
                if not parent_ref:
                    return None
                parent_letter = parent_ref.group(1)
                try:
                    _, p_col_num = coordinate_to_tuple(parent_letter + '1')
                except Exception:
                    return None
                p_idx = p_col_num - 1
                if p_idx < 0 or p_idx >= len(raw_columns_row):
                    return None
                parent_col = str(raw_columns_row.iloc[p_idx]).strip()
                if not parent_col or parent_col.startswith('Unnamed') or parent_col == 'nan':
                    return None

                # 2. 提取命名范围前缀（如 "CAT_15604_"）
                prefix_match = re.search(r'"([A-Za-z0-9_]+_)"\s*&', f1_str)
                if not prefix_match:
                    return None
                prefix = prefix_match.group(1)

                # 3. 获取父列已解析的选项
                parent_options = dv_local.get(parent_col, options_dict.get(parent_col, []))
                if not parent_options:
                    return None

                # 4. 获取子列列名
                child_cols = _resolve_sqref_to_colnames(dv, raw_columns_row)
                if not child_cols:
                    return None

                # 5. 对每个父选项，计算命名范围名并查找
                cascade_mapping = {}  # {parent_val: [child_vals]}
                for pv in parent_options:
                    sanitized = _sanitize_for_named_range(pv)
                    nr_name = prefix + sanitized
                    # wb.defined_names 支持按名查找
                    defn = wb.defined_names.get(nr_name)
                    if defn is None:
                        continue
                    try:
                        for dest_sheet, cell_range in defn.destinations:
                            if dest_sheet in wb.sheetnames:
                                vals = _extract_range_values(wb[dest_sheet], cell_range)
                                if vals:
                                    cascade_mapping[pv] = vals
                                    break
                    except Exception:
                        pass

                if not cascade_mapping:
                    return None

                return {
                    'parent_col': parent_col,
                    'child_cols': child_cols,
                    'mapping': cascade_mapping
                }

            try:
                import openpyxl
                uploaded_file.seek(0)
                wb = openpyxl.load_workbook(uploaded_file, data_only=False)

                if target_sheet in wb.sheetnames:
                    ws = wb[target_sheet]
                    dv_local = {}
                    dv_fallback_cols = []
                    cascade_configs = []  # 级联关系列表

                    dvs = ws.data_validations.dataValidation if hasattr(ws, 'data_validations') else []
                    for dv in dvs:
                        if dv.type != 'list' or not dv.formula1:
                            continue

                        f1_str = str(dv.formula1).strip()
                        clean_vals = []

                        # ── 情况 A：带引号的字面量字符串 "选项1,选项2" ─────────────────
                        if (f1_str.startswith('"') and f1_str.endswith('"')) or \
                           (f1_str.startswith("'") and f1_str.endswith("'") and '!' not in f1_str):
                            inner = f1_str[1:-1]
                            clean_vals = [v.strip() for v in inner.replace('，', ',').split(',') if v.strip()]

                        # ── 情况 A2：无引号但含逗号的字面量 选项1,选项2 ────────────────
                        elif not f1_str.startswith('=') and '!' not in f1_str and (',' in f1_str or '，' in f1_str):
                            clean_vals = [v.strip() for v in f1_str.replace('，', ',').split(',') if v.strip()]

                        # ── INDIRECT 动态公式 → 优先级联解析，fallback 模糊匹配 ───
                        elif 'INDIRECT(' in f1_str.upper():
                            cascade_info = _parse_indirect_cascade(
                                f1_str, dv, raw_columns_row, wb, dv_local, options_dict
                            )
                            if cascade_info:
                                cascade_configs.append(cascade_info)
                                # 把所有子选项合并写入 dv_local，确保推断引擎识别为固定单选
                                all_child_vals = []
                                for vals in cascade_info['mapping'].values():
                                    for v in vals:
                                        if v not in all_child_vals:
                                            all_child_vals.append(v)
                                for cc in cascade_info['child_cols']:
                                    dv_local[cc] = all_child_vals
                                    options_dict[cc] = all_child_vals
                            else:
                                # 级联解析失败 → 降级到辅助 Sheet 模糊匹配
                                affected_cols = _resolve_sqref_to_colnames(dv, raw_columns_row)
                                for ac in affected_cols:
                                    matched_vals = []
                                    for dict_key, dict_vals in options_dict.items():
                                        if dict_key in ac or ac in dict_key:
                                            matched_vals = dict_vals
                                            break
                                    if matched_vals:
                                        dv_local[ac] = matched_vals
                                        options_dict[ac] = matched_vals
                                    else:
                                        dv_fallback_cols.append(ac)

                        # ── 情况 B：= 开头的公式引用 =Sheet!Range ────────────────────
                        elif f1_str.startswith('='):
                            ref_str = f1_str[1:]
                            sheet_name, ref_range = _parse_sheet_ref(ref_str, wb, target_sheet)
                            if sheet_name in wb.sheetnames:
                                clean_vals = _extract_range_values(wb[sheet_name], ref_range)
                                # 品牌 Sheet 兜底：若范围读不到值，直接取第一列
                                if '品牌' in sheet_name and not clean_vals:
                                    for row in wb[sheet_name].iter_rows(min_col=1, max_col=1, values_only=True):
                                        v = str(row[0]).strip() if row[0] is not None else ''
                                        if v and v.lower() != 'nan':
                                            clean_vals.append(v)

                        # ── ✅ Bug Fix 2：无 = 前缀的裸 Sheet 引用 Sheet!Range ─────────
                        elif '!' in f1_str:
                            sheet_name, ref_range = _parse_sheet_ref(f1_str, wb, target_sheet)
                            if sheet_name in wb.sheetnames:
                                clean_vals = _extract_range_values(wb[sheet_name], ref_range)

                        # ── 共用：clean_vals → 列名字典 ──────────────────────────────
                        _map_dv_cols(dv, raw_columns_row, clean_vals, dv_local, options_dict)

                    st.session_state.dv_options_dict = dv_local
                    st.session_state.dv_fallback_cols = dv_fallback_cols
                    st.session_state.cascade_configs = cascade_configs

            except Exception as e:
                st.warning(f"解析主表原生下拉菜单 (Data Validation) 出现警告：{e}")



            st.session_state.options_dict = options_dict

            # 【诊断面板】供调试用，可随时折叠
            with st.expander("🔬 DV 规则诊断（调试用）", expanded=False):
                dv_debug = st.session_state.get('dv_options_dict', {})
                st.write(f"**成功解析的 DV 列数**: {len(dv_debug)}")
                if dv_debug:
                    for k, v in dv_debug.items():
                        st.write(f"- **{k}**: {len(v)} 个选项 → {v[:5]}{'...' if len(v)>5 else ''}")
                st.markdown("---")
                st.write("**所有原始 DV 规则（formula1 原文）**：")
                try:
                    uploaded_file.seek(0)
                    import openpyxl as _ox
                    _wb = _ox.load_workbook(uploaded_file, data_only=False)
                    if target_sheet in _wb.sheetnames:
                        _ws = _wb[target_sheet]
                        dvs_raw = _ws.data_validations.dataValidation if hasattr(_ws, 'data_validations') else []
                        for i, _dv in enumerate(dvs_raw):
                            st.code(f"[{i}] type={_dv.type}  sqref={_dv.sqref}\n     formula1={_dv.formula1}")
                except Exception as diag_e:
                    st.warning(f"诊断读取失败: {diag_e}")

            st.success(f"✅ 成功从 `{target_sheet}` 提取到 {len(clean_columns)} 个有效列名，并抓取了填写规则！")

        
        except Exception as e:
            st.error(f"❌ 解析 Excel 文件失败，错误详情: {str(e)}")
            st.stop()

    # ---------- 动态映射配置区（左右双列布局）---------- 
    if st.session_state.excel_columns:
        if 'config_mapping' not in st.session_state:
            st.session_state.config_mapping = {}
        
        options_dict = st.session_state.get('options_dict', {})
        excel_rules_dict = st.session_state.get('excel_rules_dict', {})

        # ── 分组：集合 A（核心）vs 集合 B（辅助） ──────────────────────────
        AUX_KEYWORDS = ["视频", "法语", "德语", "西班牙语", "葡萄牙语", "意大利语",
                        "泰语", "阿拉伯语", "日语", "韩语", "越南语", "马来语",
                        "商品名称-", "商品卖点-", "商品描述-", "多语言"]
    
        group_a_cols = []  # 核心
        group_b_cols = []  # 辅助
        for col_name in st.session_state.excel_columns:
            col_upper = str(col_name).upper()
            if any(kw in col_name for kw in AUX_KEYWORDS):
                group_b_cols.append(col_name)
            else:
                group_a_cols.append(col_name)

        # ── 共用渲染函数 ──────────────────────────────────────────────
        def _render_col_config(col_name, idx, new_mapping_ref):
            """渲染单列的类型选择 + 值输入组件，返回 col_config dict。"""
            rule_str = excel_rules_dict.get(col_name, "")
            prev_config = st.session_state.config_mapping.get(col_name, None)
        
            # --- 智能推断引擎（六重优先级） ---
            guessed_type = OP_IGNORE
            rule_upper = str(rule_str).upper()
            dv_options_dict = st.session_state.get('dv_options_dict', {})
            dv_fallback_cols = st.session_state.get('dv_fallback_cols', [])
        
            # 获取当前列在全局列表中的索引
            _all_cols = st.session_state.excel_columns
            _col_idx = _all_cols.index(col_name) if col_name in _all_cols else -1
        
            # 找"细节图"和"规格1"的位置，用于区间推断
            _zone_start = -1  # 细节图
            _zone_end = len(_all_cols)  # 规格1
            for _zi, _zc in enumerate(_all_cols):
                if "细节图" in _zc and _zone_start < 0:
                    _zone_start = _zi
                if ("规格1" in _zc or "主规格" in _zc) and _zi > _zone_start >= 0:
                    _zone_end = _zi
                    break
        
            # 【P0：核心动态列 → 运行态手动填写（多语言商品名称除外）】
            if "多语言" not in col_name and any(kw in col_name for kw in MANUAL_KEYWORDS):
                guessed_type = OP_MANUAL
            # 【P1：品牌列 → 默认固定单选，运营可手动切飞书】
            elif "品牌" in col_name:
                guessed_type = OP_FIXED_SINGLE
            # 【P2：DV 选项存在 → 固定单选】
            elif col_name in dv_options_dict:
                guessed_type = OP_FIXED_SINGLE
            # 【P2.5：INDIRECT 降级失败 → 飞书兜底】
            elif col_name in dv_fallback_cols:
                guessed_type = OP_FEISHU
            # 【P3：第六行文字规则关键词】
            elif any(kw in rule_upper for kw in ["图片", "JPG", "像素", "尺寸"]) or col_name.rstrip(')').rstrip('0123456789').endswith("图"):
                guessed_type = OP_IMAGE
            elif "多选" in rule_upper:
                guessed_type = OP_FIXED_MULTI
            elif "单选" in rule_upper:
                guessed_type = OP_FIXED_SINGLE
            # 【P4：辅助信息列 → 忽略】
            elif any(kw in col_name for kw in AUX_KEYWORDS):
                guessed_type = OP_IGNORE
            # 【P5 兜底：细节图~规格1 区间 → 飞书；其它 → 飞书】
            else:
                guessed_type = OP_FEISHU
        
            # 强行映射覆盖
            type_str_map = {
                "ignore": OP_IGNORE, "fixed_single": OP_FIXED_SINGLE,
                "fixed_multi": OP_FIXED_MULTI, "fixed_text": OP_FIXED_TEXT,
                "feishu": OP_FEISHU, "image": OP_IMAGE, "manual": OP_MANUAL
            }
            reverse_type_map = {
                OP_IGNORE: "ignore", OP_FIXED_SINGLE: "fixed_single",
                OP_FIXED_MULTI: "fixed_multi", OP_FIXED_TEXT: "fixed_text",
                OP_FEISHU: "feishu", OP_IMAGE: "image", OP_MANUAL: "manual"
            }
            if prev_config:
                if prev_config.get("type") == "fixed":
                    default_op_str = guessed_type
                else:
                    default_op_str = type_str_map.get(prev_config.get("type"), guessed_type)
            else:
                default_op_str = guessed_type
        
            default_index = PROCESSING_OPTIONS.index(default_op_str)
        
            # 拼接必填标记
            req_dict = st.session_state.get('excel_required_dict', {})
            req_text = req_dict.get(col_name, '')
            req_badge = ' 🔴必填' if ('必填' in req_text and '非必填' not in req_text) else ' ⚪选填'
        
            # 初始化该列在 mapping 中的结构 (如果尚未存在)
            if col_name not in st.session_state.config_mapping:
                st.session_state.config_mapping[col_name] = {"type": reverse_type_map[default_op_str]}

            # 统一同步回调：将当前 widget 的值立刻刷新到 persistent mapping 中
            def _sync_val(key_name, field_name):
                st.session_state.config_mapping[col_name][field_name] = st.session_state[key_name]
                if field_name == "value" and st.session_state[key_name] in ("-- 请选择 --", "-- 不填 --"):
                    st.session_state.config_mapping[col_name][field_name] = ""
                # 如果是多选组件，将列表转为 * 拼接的字符串
                if isinstance(st.session_state[key_name], list):
                    st.session_state.config_mapping[col_name][field_name] = "*".join(st.session_state[key_name])
            
            def _sync_type(key_name):
                t_val = st.session_state[key_name]
                st.session_state.config_mapping[col_name]["type"] = reverse_type_map[t_val]

            with st.expander(f"📌 {idx+1}. {_display_name(col_name)}{req_badge}  |  🤖[{guessed_type}]", expanded=False):
                st.caption(f"**规则**: {rule_str if rule_str and str(rule_str) != 'nan' else '—'}")
            
                col_type, col_val = st.columns([1, 2])
            
                type_wk = f"type_{idx}_{col_name}"
                with col_type:
                    selected_type = st.selectbox(
                        "处理类型", options=PROCESSING_OPTIONS,
                        index=default_index, key=type_wk,
                        on_change=_sync_type, args=(type_wk,)
                    )
            
                # 同步回 new_mapping_ref (保持原来引用有效)
                new_mapping_ref[col_name] = st.session_state.config_mapping[col_name]
            
                with col_val:
                    if selected_type == OP_FIXED_SINGLE:
                        dv_d = st.session_state.get('dv_options_dict', {})
                        prev_val = st.session_state.config_mapping[col_name].get("value", "")
                        is_required = '必填' in req_text and '非必填' not in req_text
                        EMPTY_PLACEHOLDER = "-- 不填 --"
                        SELECT_PLACEHOLDER = "-- 请选择 --"
                        def _inject_empty(opts):
                            """在选项前插入空值占位符"""
                            if is_required:
                                return [SELECT_PLACEHOLDER] + list(opts)
                            return [EMPTY_PLACEHOLDER] + list(opts)
                        
                        # 级联检测
                        _cascade_hit = None
                        for _cc in st.session_state.get('cascade_configs', []):
                            if col_name in _cc['child_cols']:
                                _cascade_hit = _cc
                                break

                        if _cascade_hit:
                            parent_col = _cascade_hit['parent_col']
                            cascade_map = _cascade_hit['mapping']
                            parent_current = st.session_state.config_mapping.get(parent_col, {}).get('value', '')
                            if parent_current and parent_current in cascade_map:
                                child_opts = _inject_empty(cascade_map[parent_current])
                                sel_idx = child_opts.index(prev_val) if prev_val in child_opts else 0
                                _wk = f"val_{idx}_{col_name}"
                                st.selectbox(
                                    f"🔗 级联（{parent_col}={parent_current}）",
                                    options=child_opts, index=sel_idx,
                                    key=_wk, on_change=_sync_val, args=(_wk, "value")
                                )
                            elif parent_current:
                                st.warning(f"⚠️ '{parent_current}' 无子选项")
                                _wk = f"val_{idx}_{col_name}"
                                st.text_input(
                                    f"手动输入", value=prev_val, key=_wk,
                                    on_change=_sync_val, args=(_wk, "value")
                                )
                            else:
                                st.info(f"⬆️ 请先选择【{parent_col}】")
                                st.text_input("等待父列选择", value=prev_val, disabled=True, key=f"val_{idx}_{col_name}")

                        elif col_name in dv_d:
                            val_options = dv_d[col_name]
                            if val_options:
                                display_opts = _inject_empty(val_options)
                                sel_idx = display_opts.index(prev_val) if prev_val in display_opts else 0
                                _wk = f"val_{idx}_{col_name}"
                                st.selectbox(
                                    f"🥇 内置下拉选项", options=display_opts, index=sel_idx,
                                    key=_wk, on_change=_sync_val, args=(_wk, "value")
                                )
                            else:
                                _wk = f"val_{idx}_{col_name}"
                                st.text_input(
                                    f"⚠️ 未抓取到选项", value=prev_val, key=_wk,
                                    on_change=_sync_val, args=(_wk, "value")
                                )
                        else:
                            val_options = []
                            matched_key = ""
                            for dict_key, dict_vals in options_dict.items():
                                if dict_key in col_name or col_name in dict_key:
                                    val_options = dict_vals
                                    matched_key = dict_key
                                    break
                            if val_options:
                                display_opts = _inject_empty(val_options)
                                sel_idx = display_opts.index(prev_val) if prev_val in display_opts else 0
                                _wk = f"val_{idx}_{col_name}"
                                st.selectbox(
                                    f"从【{matched_key}】属性池", options=display_opts, index=sel_idx,
                                    key=_wk, on_change=_sync_val, args=(_wk, "value")
                                )
                            else:
                                _wk = f"val_{idx}_{col_name}"
                                st.text_input(
                                    f"手动输入", value=prev_val, key=_wk,
                                    on_change=_sync_val, args=(_wk, "value")
                                )

                    elif selected_type == OP_FIXED_MULTI:
                        val_options = []
                        matched_key = ""
                        for dict_key, dict_vals in options_dict.items():
                            if dict_key in col_name or col_name in dict_key:
                                val_options = dict_vals
                                matched_key = dict_key
                                break
                        prev_val_str = st.session_state.config_mapping[col_name].get("value", "")
                        prev_val_list = [v.strip() for v in prev_val_str.split("*")] if prev_val_str else []
                        if val_options:
                            valid_prev = [v for v in prev_val_list if v in val_options]
                            _wk = f"val_{idx}_{col_name}"
                            st.multiselect(
                                f"从【{matched_key}】多选", options=val_options, default=valid_prev,
                                key=_wk, on_change=_sync_val, args=(_wk, "value")
                            )
                        else:
                            st.caption(f"⚠️ 未匹配到 [{col_name}] 的选项")
                            _wk = f"val_{idx}_{col_name}"
                            st.text_input(
                                f"手动输入 (多值用 * 隔开)", value=prev_val_str,
                                key=_wk, on_change=_sync_val, args=(_wk, "value")
                            )
                        
                    elif selected_type == OP_FIXED_TEXT:
                        prev_val = st.session_state.config_mapping[col_name].get("value", "")
                        _wk = f"val_{idx}_{col_name}"
                        st.text_input(f"固定文本", value=prev_val, key=_wk, on_change=_sync_val, args=(_wk, "value"))
                
                    elif selected_type == OP_FEISHU:
                        is_feishu_ready = len(st.session_state.feishu_fields) > 0
                        if is_feishu_ready:
                            feishu_options = st.session_state.feishu_fields
                            prev_feishu_key = st.session_state.config_mapping[col_name].get("feishu_key", "")
                            feishu_index = feishu_options.index(prev_feishu_key) if prev_feishu_key in feishu_options else 0
                            _wk = f"val_{idx}_{col_name}"
                            st.selectbox(
                                "飞书字段", options=feishu_options, index=feishu_index,
                                key=_wk, on_change=_sync_val, args=(_wk, "feishu_key")
                            )
                        else:
                            st.selectbox(
                                "未检测到飞书连接",
                                options=["🚫 请先在侧边栏连接飞书"],
                                disabled=True, key=f"disabled_val_{idx}_{col_name}"
                            )
                    
                    elif selected_type == OP_IMAGE:
                        st.info("🖼️ 运行态将自动接收图片直链")
                    
                    elif selected_type == OP_MANUAL:
                        st.caption("✍️ 该列将在运行态由操作员手动填写（货号/标题/描述等）")
                    
                    else:  # OP_IGNORE
                        st.caption("🙈 该列跳过")

        # 预填充 config_mapping：对所有列运行推断，但如果不渲染 UI 也要有默认值
        for col_name in st.session_state.excel_columns:
            if col_name.startswith('_'):
                continue
            if col_name not in st.session_state.config_mapping:
                # 运行推断引擎取默认值
                rule_str = excel_rules_dict.get(col_name, "")
                rule_upper = str(rule_str).upper()
                dv_opts = st.session_state.get('dv_options_dict', {})
                dv_fb = st.session_state.get('dv_fallback_cols', [])
                gt = OP_IGNORE
                if "多语言" not in col_name and any(kw in col_name for kw in MANUAL_KEYWORDS):
                    gt = OP_MANUAL
                elif "品牌" in col_name:
                    gt = OP_FIXED_SINGLE
                elif col_name in dv_opts:
                    gt = OP_FIXED_SINGLE
                elif col_name in dv_fb:
                    gt = OP_FEISHU
                elif any(kw in rule_upper for kw in ["图片", "JPG", "像素", "尺寸"]) or col_name.rstrip(')').rstrip('0123456789').endswith("图"):
                    gt = OP_IMAGE
                elif "多选" in rule_upper:
                    gt = OP_FIXED_MULTI
                elif "单选" in rule_upper:
                    gt = OP_FIXED_SINGLE
                elif any(kw in col_name for kw in AUX_KEYWORDS):
                    gt = OP_IGNORE
                else:
                    gt = OP_FEISHU
                r_map = {OP_IGNORE: "ignore", OP_FIXED_SINGLE: "fixed_single",
                         OP_FIXED_MULTI: "fixed_multi", OP_FIXED_TEXT: "fixed_text",
                         OP_FEISHU: "feishu", OP_IMAGE: "image", OP_MANUAL: "manual"}
                st.session_state.config_mapping[col_name] = {"type": r_map.get(gt, "ignore")}


        # ================================================================
        # ██ 规格与固定属性速览模块 ██
        # 映射规则（通用，适配不同模板）：
        # - 区间：Excel 中「规格3内容」之后 到 「视频」（含视频[shein-www] 等）之前的列
        # - 必填/选填：以 Excel 第 4 行（excel_required_dict）为准，必填展示在「必填属性」，选填折叠在「展开查看选填属性」
        # ================================================================
        st.markdown("---")
        st.header("📋 3. 规格与固定属性速览")
        st.caption("区间：规格3内容 → 视频（如 视频[shein-www]）之间的列；必填/选填以 Excel 第 4 行判断，必填直接展示，选填折叠。")

        mapping = st.session_state.get('config_mapping', {})
        req_dict = st.session_state.get('excel_required_dict', {})  # 来自 Excel 第 4 行
        opts_dict = st.session_state.get('options_dict', {})

        dv_d = st.session_state.get('dv_options_dict', {})
        EMPTY_PH = "-- 不填 --"

        # ── 区间：规格3内容 之后 ~ 视频 之前（含 视频[shein-www] 等，关键词「视频」）────
        all_cols = st.session_state.excel_columns
        range_start = 0
        range_end = len(all_cols)
        for i, c in enumerate(all_cols):
            if "规格3内容" in c:
                range_start = i + 1
        for i, c in enumerate(all_cols):
            if "视频" in c and i > range_start:
                range_end = i
                break

        attr_required = []
        attr_optional = []
        image_cols = []

        for i in range(range_start, range_end):
            col_name = all_cols[i]
            cfg = mapping.get(col_name, {})
            cfg_type = cfg.get("type", "ignore")
            if cfg_type == "ignore":
                continue
            if cfg_type == "image":
                image_cols.append(col_name)
                continue
            # 必填/选填：以 Excel 第 4 行对应单元格为准
            r = req_dict.get(col_name, '')
            is_req = '必填' in r and '非必填' not in r
            if is_req:
                attr_required.append(col_name)
            else:
                attr_optional.append(col_name)

        def _render_attr_widget(col_name, key_prefix):
            """根据配置类型渲染对应输入组件"""
            cfg = mapping.get(col_name, {})
            cfg_type = cfg.get("type", "ignore")
            label = _display_name(col_name)
            preset = cfg.get("value", "")
            r = req_dict.get(col_name, '')
            is_req = '必填' in r and '非必填' not in r

            SELECT_PH = "-- 请选择 --"

            if cfg_type == "fixed_single":
                opts = []
                if col_name in dv_d and dv_d[col_name]:
                    opts = list(dv_d[col_name])
                else:
                    for dk, dv_vals in opts_dict.items():
                        if dk in col_name or col_name in dk:
                            opts = list(dv_vals)
                            break
                if opts:
                    # 规格X内容：支持单选或自己填写（运营常用自定义文案）
                    is_spec_content = "规格1内容" in col_name or "规格2内容" in col_name or "规格3内容" in col_name
                    MANUAL_FILL = "-- 自己填写 --"
                    display_opts = ([SELECT_PH, MANUAL_FILL] + opts) if is_req else ([EMPTY_PH, MANUAL_FILL] + opts)
                    if not is_spec_content:
                        display_opts = [SELECT_PH] + opts if is_req else [EMPTY_PH] + opts
                    widget_key = f"{key_prefix}_{col_name}"
                    custom_key = f"{widget_key}_custom"
                    # 若已保存的是自定义文案（不在选项里），默认选「自己填写」并带出文案
                    custom_default = preset if (preset and preset not in display_opts) else ""
                    if widget_key not in st.session_state and preset and preset in display_opts:
                        st.session_state[widget_key] = preset
                    elif widget_key not in st.session_state and custom_default:
                        st.session_state[widget_key] = MANUAL_FILL
                    sel_idx = display_opts.index(preset) if preset in display_opts else (display_opts.index(MANUAL_FILL) if custom_default else 0)
                    val = st.selectbox(f"{label}  🔘单选", options=display_opts, index=sel_idx, key=widget_key)
                    if is_spec_content:
                        custom_val = st.text_input("或直接填写（留空则用上方选择）", value=custom_default, key=custom_key, placeholder="选「自己填写」或在此输入")
                        if custom_val and str(custom_val).strip():
                            return str(custom_val).strip()
                        if val == SELECT_PH or val == EMPTY_PH or val == MANUAL_FILL:
                            return ""
                        return val
                    if val == SELECT_PH or val == EMPTY_PH:
                        return ""
                    return val
                else:
                    return st.text_input(f"{label}  🔘单选", value=preset, key=f"{key_prefix}_{col_name}")

            elif cfg_type == "fixed_multi":
                opts = []
                for dk, dv_vals in opts_dict.items():
                    if dk in col_name or col_name in dk:
                        opts = list(dv_vals)
                        break
                prev_list = [v.strip() for v in str(preset).split("*") if v.strip()] if preset else []
                if opts:
                    # 选填时多选与单选一致：默认不填，不沿用 preset，不写入 Excel
                    valid_prev = [v for v in prev_list if v in opts] if is_req else []
                    widget_key = f"{key_prefix}_{col_name}"
                    if widget_key not in st.session_state and valid_prev:
                        st.session_state[widget_key] = valid_prev
                    selected = st.multiselect(f"{label}  ☑️多选", options=opts, default=valid_prev, key=widget_key)
                    if not is_req:
                        st.caption("未选则不填，不写入 Excel")
                    return "*".join(selected)
                else:
                    return st.text_input(f"{label} (多值用*隔开)", value=preset, key=f"{key_prefix}_{col_name}")

            elif cfg_type == "fixed_text":
                return st.text_input(label, value=preset, key=f"{key_prefix}_{col_name}")

            elif cfg_type == "feishu":
                feishu_key = cfg.get("feishu_key", "")
                st.caption(f"🔗 飞书字段: `{feishu_key}`（运行态自动拉取）")
                return f"__FEISHU__{feishu_key}"

            elif cfg_type == "manual":
                st.caption(f"✍️ {label} — 运行态手动填写")
                return ""

            return ""

        # ── 必填属性直接展示（并持久化到 mapping 以便保存模板）──────
        if attr_required:
            st.caption(f"🔴 必填属性 ({len(attr_required)} 项)")
            for col_name in attr_required:
                val = _render_attr_widget(col_name, "attr_req")
                if val is not None and not str(val).startswith("__FEISHU__"):
                    mapping.setdefault(col_name, {})["value"] = str(val)

        # ── 选填属性折叠（并持久化到 mapping 以便保存模板）──────────
        if attr_optional:
            with st.expander(f"⚪ 展开查看选填属性 ({len(attr_optional)} 项)", expanded=False):
                for col_name in attr_optional:
                    val = _render_attr_widget(col_name, "attr_opt")
                    if val is not None and not str(val).startswith("__FEISHU__"):
                        mapping.setdefault(col_name, {})["value"] = str(val)


        # ================================================================
        # ██ 飞书字段绑定模块（细节图～规格1 之间的列，适配不同模板） ██
        # 映射规则：区间 = 最后一个细节图（如细节图10）之后 到 规格1（主规格）之前
        # 有单选/多选的保持原有选项；件数-数量、建议零售价货币、首次期望上架日期 特殊处理；其余可绑飞书或选「自己填写」
        # ================================================================
        st.markdown("---")
        st.header("🔗 4. 飞书字段绑定配置")
        st.caption("区间：最后一个细节图（如 细节图10）之后 → 规格1（主规格）之前。有单选/多选保持原样；其余可绑定飞书或选择自己填写。")

        # ── 确定范围：最后一个细节图（细节图10 等）~ 规格1（主规格）────
        feishu_start = 0
        feishu_end = len(all_cols)
        for i, c in enumerate(all_cols):
            if "细节图" in c:
                feishu_start = i + 1
        for i, c in enumerate(all_cols):
            if ("规格1" in c or "主规格" in c) and i > feishu_start:
                feishu_end = i
                break

        feishu_zone_cols = []
        for i in range(feishu_start, feishu_end):
            col_name = all_cols[i]
            cfg = mapping.get(col_name, {})
            cfg_type = cfg.get("type", "ignore")
            if cfg_type == "ignore":
                continue
            # 跳过图片类列（按类型或列名）
            if cfg_type == "image" or col_name.rstrip(')').rstrip('0123456789').endswith("图"):
                continue
            feishu_zone_cols.append(col_name)

        feishu_fields_list = st.session_state.get('feishu_fields', [])
        is_feishu_ready = len(feishu_fields_list) > 0

        if not feishu_zone_cols:
            st.info("ℹ️ 当前范围内没有需要绑定的列。")
        else:
            feishu_bind_cols = []
            other_cols = []
            for col_name in feishu_zone_cols:
                cfg = mapping.get(col_name, {})
                ct = cfg.get("type", "")
                # 件数-数量、建议零售价货币、首次期望上架日期：强制走固定属性，不参与飞书绑定
                if "件数" in col_name and "数量" in col_name:
                    other_cols.append(col_name)
                    if ct not in ("fixed_single", "fixed_multi", "fixed_text"):
                        mapping.setdefault(col_name, {})["type"] = "fixed_text"
                elif "建议零售价货币" in col_name:
                    other_cols.append(col_name)
                    if ct not in ("fixed_single", "fixed_multi", "fixed_text"):
                        mapping.setdefault(col_name, {})["type"] = "fixed_text"
                elif "首次期望上架日期" in col_name:
                    other_cols.append(col_name)
                    if ct not in ("fixed_single", "fixed_multi", "fixed_text"):
                        mapping.setdefault(col_name, {})["type"] = "fixed_text"
                elif ct in ("fixed_single", "fixed_multi", "fixed_text"):
                    other_cols.append(col_name)
                else:
                    feishu_bind_cols.append(col_name)

            # ── 单选/多选/固定文本列：保持原有组件 ────────────────
            if other_cols:
                st.caption(f"📦 固定属性 ({len(other_cols)} 项) — 保持原有单选/多选形式")
                for col_name in other_cols:
                    # 上架方式：渲染并保存到 mapping，供「首次期望上架日期」判断
                    if "上架方式" in col_name and "首次" not in col_name:
                        val = _render_attr_widget(col_name, "zone_attr")
                        if val is not None and not str(val).startswith("__FEISHU__"):
                            mapping.setdefault(col_name, {})["value"] = str(val)
                    elif "件数" in col_name and "数量" in col_name:
                        # 件数-数量：数量下拉（1-100），并持久化到 mapping
                        QTY_OPTIONS = [str(i) for i in range(1, 101)]
                        cfg = mapping.get(col_name, {})
                        prev_val = cfg.get("value", "") or cfg.get("feishu_key", "")
                        sel_idx = QTY_OPTIONS.index(prev_val) if prev_val in QTY_OPTIONS else 0
                        qty_val = st.selectbox(
                            _display_name(col_name),
                            options=QTY_OPTIONS,
                            index=sel_idx,
                            key=f"zone_qty_{col_name}"
                        )
                        mapping[col_name]["value"] = qty_val
                        mapping[col_name]["type"] = "fixed_text"
                        mapping[col_name]["feishu_key"] = ""
                    elif "建议零售价货币" in col_name:
                        # 建议零售价货币：货币下拉，默认 CNY，并持久化到 mapping
                        CURRENCY_OPTIONS = ["USD", "CNY", "EUR", "SAR", "AED", "CAD", "MXN", "HKD", "VND", "THB", "GBP", "INR", "BRL", "TRY", "NZD"]
                        cfg = mapping.get(col_name, {})
                        prev_val = cfg.get("value", "") or cfg.get("feishu_key", "")
                        sel_idx = CURRENCY_OPTIONS.index(prev_val) if prev_val in CURRENCY_OPTIONS else CURRENCY_OPTIONS.index("CNY")
                        currency_val = st.selectbox(
                            _display_name(col_name),
                            options=CURRENCY_OPTIONS,
                            index=sel_idx,
                            key=f"zone_currency_{col_name}"
                        )
                        mapping[col_name]["value"] = currency_val
                        mapping[col_name]["type"] = "fixed_text"
                        mapping[col_name]["feishu_key"] = ""
                    elif "首次期望上架日期" in col_name:
                        # 首次期望上架日期：日期选择器，若上架方式=自动上架则留空
                        shangjia_val = mapping.get("上架方式", {}).get("value", "") or st.session_state.get("zone_attr_上架方式", "")
                        if shangjia_val and "自动上架" in str(shangjia_val):
                            st.caption("ℹ️ 上架方式为「自动上架」，无需选择日期")
                            mapping[col_name]["value"] = ""
                            mapping[col_name]["type"] = "fixed_text"
                            mapping[col_name]["feishu_key"] = ""
                        else:
                            cfg = mapping.get(col_name, {})
                            prev_val = cfg.get("value", "") or cfg.get("feishu_key", "")
                            default_date = None
                            if prev_val:
                                try:
                                    default_date = datetime.strptime(prev_val[:10], "%Y-%m-%d").date()
                                except (ValueError, TypeError):
                                    pass
                            date_val = st.date_input(
                                _display_name(col_name),
                                value=default_date,
                                key=f"zone_date_{col_name}"
                            )
                            mapping[col_name]["value"] = date_val.strftime("%Y-%m-%d") if date_val else ""
                            mapping[col_name]["type"] = "fixed_text"
                            mapping[col_name]["feishu_key"] = ""
                    else:
                        val = _render_attr_widget(col_name, "zone_attr")
                        if val is not None and not str(val).startswith("__FEISHU__"):
                            mapping.setdefault(col_name, {})["value"] = str(val)

            # ── 飞书绑定列（可绑飞书字段，或选「自己填写」不强制绑定）────
            if feishu_bind_cols:
                st.caption(f"🔗 飞书绑定 ({len(feishu_bind_cols)} 项) — 可选飞书字段或「自己填写」")
                if not is_feishu_ready:
                    st.warning("⚠️ 请先在顶部「飞书环境配置」区连接飞书并拉取字段列表。")
                else:
                    st.success(f"✅ 已获取 {len(feishu_fields_list)} 个飞书字段")
                    for col_name in feishu_bind_cols:
                        cfg = mapping.get(col_name, {})
                        prev_feishu_key = cfg.get("feishu_key", "")
                        prev_type = cfg.get("type", "")
                        label = _display_name(col_name)
                        # 不强制绑定：可选飞书字段，或「不绑定」/「自己填写」（第二步手填）
                        feishu_options_with_empty = ["-- 不绑定 --", "-- 自己填写 --"] + feishu_fields_list
                        if prev_type == "manual" and not prev_feishu_key:
                            _display_val = "-- 自己填写 --"
                        else:
                            _display_val = prev_feishu_key if prev_feishu_key in feishu_options_with_empty else "-- 不绑定 --"
                        sel_idx = feishu_options_with_empty.index(_display_val) if _display_val in feishu_options_with_empty else 0
                        _wk = f"feishu_bind_{col_name}"
                        if _wk not in st.session_state:
                            st.session_state[_wk] = feishu_options_with_empty[sel_idx]

                        col_label, col_select = st.columns([1, 1])
                        with col_label:
                            r = req_dict.get(col_name, '')
                            badge = "🔴" if ('必填' in r and '非必填' not in r) else "⚪"
                            st.markdown(f"{badge} **{label}**")
                        with col_select:
                            selected_field = st.selectbox(
                                "飞书字段", options=feishu_options_with_empty,
                                index=sel_idx, key=_wk,
                                label_visibility="collapsed"
                            )
                            if selected_field not in ("-- 不绑定 --", "-- 自己填写 --"):
                                mapping[col_name]["feishu_key"] = selected_field
                                mapping[col_name]["type"] = "feishu"
                            else:
                                mapping[col_name]["feishu_key"] = ""
                                mapping[col_name]["type"] = "manual"

        # ================================================================
        # ██ 其他可选固定信息（去重后沉底） ██
        # ================================================================
        # 收集规格区和飞书区已出现的列名
        _shown_cols = set()
        # 规格区范围
        for i in range(range_start, range_end):
            _shown_cols.add(all_cols[i])
        # 飞书区范围
        for i in range(feishu_start, feishu_end):
            _shown_cols.add(all_cols[i])

        _other_cols = [c for c in st.session_state.excel_columns
                       if c not in _shown_cols and not c.startswith('_')]

        _configured_cols = []
        _unconfigured_cols = []
        _ACTIVE_TYPES = {"feishu", "fixed_single", "fixed_multi", "fixed_text", "manual"}
        for c in _other_cols:
            cfg = st.session_state.config_mapping.get(c, {})
            cfg_type = cfg.get("type", "ignore")
            # 飞书绑定 / 固定值 / 手动填写 → 归入已配置（多语言列除外）
            if cfg_type in _ACTIVE_TYPES and "多语言" not in c:
                _configured_cols.append(c)
            else:
                _unconfigured_cols.append(c)

        st.markdown("---")

        # ── ✅ 可能也需要的固定配置（直接显示） ─────────────────────
        if _configured_cols:
            with st.expander(f"📌 可能也需要的固定配置 — 共 {len(_configured_cols)} 列", expanded=True):
                st.caption("这些列可能需要设定固定值或飞书绑定，请根据实际需求配置。")
                for idx, col_name in enumerate(_configured_cols):
                    _render_col_config(col_name, idx + 9000, st.session_state.config_mapping)

        # ── 🛠️ 未配置的列（折叠） ──────────────────────────────────
        with st.expander(f"🛠️ 其他信息（如果不固定则无需选择）— 共 {len(_unconfigured_cols)} 列", expanded=False):
            st.caption('这些列默认为"无需处理/忽略"，如果某列需要固定填写，请手动切换类型并填入值。')
            for idx, col_name in enumerate(_unconfigured_cols):
                _render_col_config(col_name, idx + 19000, st.session_state.config_mapping)

        # ================================================================
        # ██ 保存模板（收集全量配置） ██
        # ================================================================
        st.markdown("---")
        st.header("💾 5. 保存模板")
        st.caption("保存以上所有区域的配置（规格属性 + 飞书绑定 + 其他固定信息），供第二步填写时使用")

        col_save_name, col_save_btn = st.columns([3, 1])
        with col_save_name:
            default_save_name = st.session_state.loaded_template_name or "shein_template_config.json"
            save_filename = st.text_input("模板文件名称 (需以 .json 结尾)", value=default_save_name)
            if not save_filename.endswith('.json'):
                save_filename += '.json'

        with col_save_btn:
            st.write("")
            st.write("")
            if st.button("💾 保存配置为模板", type="primary", use_container_width=True):
                # 收集所有非 ignore 的列配置 + 飞书凭证
                template_data = {}
                full_mapping = st.session_state.config_mapping

                # 飞书凭证
                if "_feishu_auth" in full_mapping:
                    template_data["_feishu_auth"] = full_mapping["_feishu_auth"]

                # 遍历所有列，收集非 ignore 的配置（含 value、feishu_key 等，下次加载可直接反填）
                for col_name, col_cfg in full_mapping.items():
                    if col_name.startswith('_'):
                        continue
                    if col_cfg.get("type", "ignore") != "ignore":
                        template_data[col_name] = dict(col_cfg)

                # 保存内部选项字典给第二步使用
                if "options_dict" in st.session_state:
                    template_data["_options_dict"] = st.session_state.options_dict
                if "dv_options_dict" in st.session_state:
                    template_data["_dv_options_dict"] = st.session_state.dv_options_dict

                if not template_data:
                    st.warning("⚠️ 没有检测到有效配置，无法保存。")
                else:
                    try:
                        save_path = CONFIG_DIR / save_filename
                        with open(save_path, 'w', encoding='utf-8') as f:
                            json.dump(template_data, f, ensure_ascii=False, indent=2)
                        # 同时保存当前上传的 Excel，第二步加载该模板时可自动带出，无需再上传
                        excel_bytes = st.session_state.get('uploaded_excel_bytes')
                        if excel_bytes:
                            xlsx_path = CONFIG_DIR / f"{save_path.stem}.xlsx"
                            with open(xlsx_path, 'wb') as f:
                                f.write(excel_bytes)
                        saved_count = len([k for k in template_data if not k.startswith('_')])
                        msg = f"✅ 模板已保存！共 {saved_count} 个字段配置 → `{save_path}`。"
                        if excel_bytes:
                            msg += " 已同时保存 Excel 模板，第二步加载后可直接生成，无需再上传。"
                        else:
                            msg += " 下次加载此模板将直接反填已选配置。"
                        st.success(msg)
                        st.session_state.loaded_template_name = save_filename
                    except Exception as e:
                        st.error(f"❌ 保存失败: {str(e)}")

    else:
        if not uploaded_file:
            st.info("👈 还没有上传模板文件，请先上传您的 Excel 模板！")



# ================================================================
# ██ 第二步：根据货号拉取飞书数据并生成 Excel ██
# ================================================================
elif st.session_state.current_step == "step2":
    st.title("🚀 第二步：生成上传文件")
    st.markdown("加载第一步保存的模板，输入货号，从飞书拉取数据，生成最终 Excel 上传文件。")

    # ── 1. 加载模板 ──────────────────────────────────────────────
    st.subheader("📦 1. 选择模板")
    _s2_templates = get_saved_templates()
    if not _s2_templates:
        st.warning("⚠️ 还没有保存任何模板，请先完成第一步。")
        st.stop()

    _s2_col1, _s2_col2 = st.columns([3, 1])
    with _s2_col1:
        # 如果第一步选择了模板，则作为默认选中项，甚至可以自动加载
        default_tpl = st.session_state.get('loaded_template_name', "")
        
        # 尝试自动加载（如果进入第二步尚未加载任何模板，且第一步有指定模板）
        if default_tpl and default_tpl in _s2_templates and not st.session_state.get('s2_template_name'):
            try:
                _auto_s2_data, _auto_excel_bytes = load_template_with_excel(default_tpl)
                if _auto_s2_data:
                    st.session_state.s2_template = _auto_s2_data
                    st.session_state.s2_template_name = default_tpl
                    if _auto_excel_bytes:
                        st.session_state['uploaded_excel_bytes'] = _auto_excel_bytes
                        _cols, _req, _rules = _parse_excel_columns_from_bytes(_auto_excel_bytes)
                        if _cols:
                            st.session_state.excel_columns = _cols
                            st.session_state.excel_required_dict = _req
                            st.session_state.excel_rules_dict = _rules
            except Exception:
                pass

        current_sel = st.session_state.get('s2_template_name', "")
        try:
            sel_idx = _s2_templates.index(current_sel) if current_sel in _s2_templates else 0
        except ValueError:
            sel_idx = 0

        _s2_sel = st.selectbox("选择配置模板", options=_s2_templates, index=sel_idx, key="s2_template_sel")
    with _s2_col2:
        st.write("")
        st.write("")
        _s2_load_btn = st.button("📂 加载模板", type="primary", use_container_width=True)

    if _s2_load_btn:
        try:
            _s2_data, _s2_excel_bytes = load_template_with_excel(_s2_sel)
            if _s2_data:
                st.session_state.s2_template = _s2_data
                st.session_state.s2_template_name = _s2_sel
                # 若该模板曾保存过 Excel，自动恢复，无需第一步再上传
                if _s2_excel_bytes:
                    st.session_state['uploaded_excel_bytes'] = _s2_excel_bytes
                    _cols, _req, _rules = _parse_excel_columns_from_bytes(_s2_excel_bytes)
                    if _cols:
                        st.session_state.excel_columns = _cols
                        st.session_state.excel_required_dict = _req
                        st.session_state.excel_rules_dict = _rules
                    st.success(f"✅ 模板 [{_s2_sel}] 加载成功！已恢复绑定的 Excel 模板，可直接生成文件。")
                else:
                    st.success(f"✅ 模板 [{_s2_sel}] 加载成功！")
                st.rerun()
            else:
                st.error("模板为空或不存在")
        except Exception as e:
            st.error(f"加载失败: {e}")

    if 's2_template' not in st.session_state or not st.session_state.s2_template:
        st.info("👆 请先选择并加载模板。")
        st.stop()

    _tpl = st.session_state.s2_template
    _tpl_name = st.session_state.get('s2_template_name', '')
    st.caption(f"当前模板: **{_tpl_name}** — 共 {len([k for k in _tpl if not k.startswith('_')])} 个字段配置")

    # ── 2. 飞书凭证：优先用后台 Secrets，其次用模板内保存的 ─────────────────────────────
    _fs_auth = _get_feishu_from_secrets() or _tpl.get("_feishu_auth") or {}
    _has_auth = all(_fs_auth.get(k) for k in ["app_id", "app_secret", "app_token", "table_id"])

    if not _has_auth:
        st.error("⚠️ 未配置飞书凭证：请在侧栏填写并测试连接，或由管理员在部署后台配置 Secrets。")
        st.stop()

    if _get_feishu_from_secrets():
        st.caption("🔗 飞书凭证已由管理员在后台配置，页面不展示。")
    else:
        with st.expander("🔗 飞书凭证（自动读取自模板）", expanded=False):
            st.json(_fs_auth)

    # --- 状态缓存初始化 ---
    if 's2_persisted_values' not in st.session_state:
        st.session_state.s2_persisted_values = {}

    def _sync_s2_val(key_name, field_name):
        val = st.session_state[key_name]
        if isinstance(val, list):
            val = "*".join(val)
        if val in ("-- 请选择 --", "-- 不填 --"):
            val = ""
        st.session_state.s2_persisted_values[field_name] = val

    def _add_extra_variant_sku():
        c = st.session_state.get("s2_extra_sku_count", 0)
        st.session_state["s2_extra_sku_count"] = min(29, c + 1)
        if "s2_persisted_values" in st.session_state:
            st.session_state.s2_persisted_values["s2_extra_sku_count"] = st.session_state["s2_extra_sku_count"]

    # ── 上传模式切换 ────────────────────────────────────────────────────
    st.markdown("---")
    _upload_mode = st.radio(
        "请选择上传模式",
        ["单品上传", "复色上传 (多SKU同款)"],
        horizontal=True,
        key="s2_upload_mode"
    )
    _is_multi_variant = _upload_mode == "复色上传 (多SKU同款)"

    # ── 3. 核心输入：检索与货号 ──────────────────────────────────────
    st.subheader("🔑 2. 输入核心检索信息")

    # 获取飞书字段列表（用于选择匹配字段）
    _s2_feishu_fields = st.session_state.get('feishu_fields', [])

    st.markdown("**(1) 飞书检索凭证**")
    _col_sku1, _col_sku2 = st.columns([1, 2])
    with _col_sku1:
        _field_options = ["卖家SKU"] + [f for f in _s2_feishu_fields if f != "卖家SKU"]
        prev_match = st.session_state.s2_persisted_values.get("s2_match_field", "卖家SKU")
        sel_idx = _field_options.index(prev_match) if prev_match in _field_options else 0
        _wk_match = "s2_match_field"
        _match_field = st.selectbox(
            "飞书中对应的检索列",
            options=_field_options, index=sel_idx,
            help="飞书多维表格中用于精确匹配的列名（默认为 卖家SKU）",
            key=_wk_match, on_change=_sync_s2_val, args=(_wk_match, "s2_match_field")
        )
    with _col_sku2:
        prev_sku = st.session_state.s2_persisted_values.get("s2_sku_input", "")
        _wk_sku = "s2_sku_input"
        _input_sku = st.text_input(
            "📝 请输入 卖家SKU (必填，将作为飞书检索的唯一凭证)", value=prev_sku,
            placeholder="输入卖家SKU后将从飞书中检索该行数据",
            key=_wk_sku, on_change=_sync_s2_val, args=(_wk_sku, "s2_sku_input")
        )
        # 复色模式：在此处点击添加复色卖家SKU，不再在下方「第 N 个变体」填写
        if _is_multi_variant:
            if "s2_extra_sku_count" not in st.session_state and "s2_persisted_values" in st.session_state:
                st.session_state["s2_extra_sku_count"] = st.session_state.s2_persisted_values.get("s2_extra_sku_count", 0)
            _extra_count = st.session_state.get("s2_extra_sku_count", 0)
            st.button("➕ 添加复色卖家SKU", key="s2_btn_add_extra_sku", on_click=_add_extra_variant_sku, help="每点击一次增加一个复色变体（该 SKU 与上方主 SKU 同款不同色/规格）")
            _extra_skus_ui = []
            for i in range(_extra_count):
                _prev_extra = st.session_state.s2_persisted_values.get(f"s2_extra_sku_{i}", "")
                _ve = st.text_input(
                    f"复色卖家SKU #{i+2}",
                    value=st.session_state.get(f"s2_extra_sku_{i}", _prev_extra),
                    placeholder=f"第 {i+2} 个变体的卖家SKU",
                    key=f"s2_extra_sku_{i}",
                    on_change=_sync_s2_val,
                    args=(f"s2_extra_sku_{i}", f"s2_extra_sku_{i}")
                )
                _extra_skus_ui.append(_ve)

    st.markdown("**(2) 供方货号（复色时所有行共用同一个供方货号）**")
    prev_huohao = st.session_state.s2_persisted_values.get("s2_huohao_input", "")
    _wk_huohao = "s2_huohao_input"
    _input_huohao = st.text_input(
        "📝 请输入 供方货号 (纯手填，直接写入表格；复色时每行都填此同一货号)", value=prev_huohao,
        placeholder="例如: 456（复色时 321、123 两个 SKU 都填供方货号 456）",
        key=_wk_huohao, on_change=_sync_s2_val, args=(_wk_huohao, "s2_huohao_input")
    )

    # ── 复色模式：变体数量与 SKU 列表（规格2内容改在「核心动态录入区」内按货号填写）────
    _excel_cols_early = st.session_state.get("excel_columns", [])
    _opts_early = st.session_state.get("options_dict", _tpl.get("_options_dict", {}))
    _dv_opts_early = st.session_state.get("dv_options_dict", _tpl.get("_dv_options_dict", {}))
    _spec2_opts = []
    for _c in _excel_cols_early:
        if _c and "规格2内容" in _c and _c in _dv_opts_early and _dv_opts_early[_c]:
            _spec2_opts = list(_dv_opts_early[_c])
            break
    if not _spec2_opts:
        for _dk, _vals in _opts_early.items():
            if "规格2内容" in _dk or (_dk in _opts_early and hasattr(_vals, "__iter__") and not isinstance(_vals, str)):
                _spec2_opts = list(_vals) if hasattr(_vals, "__iter__") else []
                break

    if _is_multi_variant:
        _variant_count = 1 + st.session_state.get("s2_extra_sku_count", 0)
        _variant_skus = [_input_sku] + [st.session_state.get(f"s2_extra_sku_{i}", st.session_state.s2_persisted_values.get(f"s2_extra_sku_{i}", "")) for i in range(st.session_state.get("s2_extra_sku_count", 0))]
    else:
        _variant_count = 1
        _variant_skus = [_input_sku]

    # ── 4. 手动填写与补充配置区 ─────────────────────────────────────────────
    st.markdown("---")

    _excel_cols = st.session_state.get("excel_columns", [])
    _col_order = {c: i for i, c in enumerate(_excel_cols)}

    # 核心动态录入区：仅包含两段（按 Excel 结构映射，便于不同模板复用同一逻辑）
    # ① 卖家SKU 到 首图 之间的列，排除多语言商品名称、多语言商品描述
    _sku_idx = None
    for _i, _c in enumerate(_excel_cols):
        if "卖家SKU" in _c or "供方货号" in _c:
            _sku_idx = _i
            break
    _img_idx = None
    for _i, _c in enumerate(_excel_cols):
        if "首图" in _c or "主图" in _c:
            _img_idx = _i
            break
    _zone_a = []
    if _sku_idx is not None and _img_idx is not None and _img_idx > _sku_idx:
        for _i in range(_sku_idx + 1, _img_idx):
            _c = _excel_cols[_i]
            if "多语言商品名称" in _c or "多语言商品描述" in _c:
                continue
            if not _c.startswith("_"):
                _zone_a.append(_c)

    # ② 规格1（主规格）到 规格3内容 的列
    _spec_keywords = ["规格1", "规格1内容", "主规格", "规格2", "规格2内容", "规格3", "规格3内容"]
    _zone_b = [_c for _c in _excel_cols if not _c.startswith("_") and any(_kw in _c for _kw in _spec_keywords)]

    # 合并为核心动态录入区，按 Excel 列顺序去重排列
    _required_fill_cols = []
    _dynamic_set = set()
    for _c in _zone_a + _zone_b:
        if _c not in _dynamic_set:
            _dynamic_set.add(_c)
            _required_fill_cols.append(_c)
    _required_fill_cols.sort(key=lambda c: _col_order.get(c, 9999))

    # 确保这些列在模板中有配置（便于渲染、带出第一步默认值）
    for _col in _required_fill_cols:
        if _col not in _tpl:
            _tpl[_col] = {"type": "fixed_text", "value": ""}
        elif _tpl[_col].get("type") == "ignore":
            _tpl[_col] = {**_tpl[_col], "type": "fixed_text"}

    # 模板已固定的规格与属性：来自模板的固定/飞书列，且不在核心动态录入区
    _prefilled_fixed_cols = []
    for col_name, col_cfg in _tpl.items():
        if col_name.startswith("_"):
            continue
        if col_name in _dynamic_set:
            continue
        if "货号" in col_name or "卖家SKU" in col_name or "SKU" in col_name.upper() or "多语言" in col_name:
            continue
        cfg_type = col_cfg.get("type", "ignore")
        tpl_val = col_cfg.get("value", "")
        if tpl_val in ("-- 请选择 --", "-- 不填 --"):
            tpl_val = ""
        if cfg_type in ("fixed_single", "fixed_multi", "fixed_text") and tpl_val:
            _prefilled_fixed_cols.append(col_name)
        elif cfg_type == "feishu":
            _prefilled_fixed_cols.append(col_name)
    _prefilled_fixed_cols.sort(key=lambda c: _col_order.get(c, 9999))

    _s2_manual_values = {}
    # 尝试从当前会话拿，拿不到就尝试从模板里恢复
    _dv_opts = st.session_state.get('dv_options_dict', _tpl.get('_dv_options_dict', {}))
    _opts_dict = st.session_state.get('options_dict', _tpl.get('_options_dict', {}))

    def _render_s2_field(ec, is_prefilled=False, is_required=False):
        """共有函数：在第二步界面基于模板渲染并同步指定的列输入形式。is_required 为 True 时在标签旁标注必填。"""
        cfg_type = _tpl.get(ec, {}).get("type", "ignore")
        tpl_val = _tpl.get(ec, {}).get("value", "")

        _req_badge = " 🔴必填" if is_required else ""
        _wk = f"s2_edit_{ec}"
        # 对于有默认值的固定列，第一次加载时也应展示配置里的初始值
        prev_val = st.session_state.s2_persisted_values.get(ec, tpl_val if is_prefilled else "")
        if prev_val in ("-- 请选择 --", "-- 不填 --"):
            prev_val = ""

        # 获取该列的下拉选项
        opts = []
        if ec in _dv_opts and _dv_opts[ec]:
            opts = list(_dv_opts[ec])
        else:
            for dk, dv_vals in _opts_dict.items():
                if dk in ec or ec in dk:
                    opts = list(dv_vals)
                    break

        if cfg_type == "fixed_single" and opts:
            # 规格X内容：支持单选或自己填写
            _spec_content = "规格1内容" in ec or "规格2内容" in ec or "规格3内容" in ec
            _manual_fill = "-- 自己填写 --"
            full_opts = ["-- 请选择 --", "-- 不填 --", _manual_fill] + opts if _spec_content else ["-- 请选择 --", "-- 不填 --"] + opts
            _custom_default = (prev_val or tpl_val) if ((prev_val or tpl_val) and (prev_val or tpl_val) not in full_opts) else ""
            sel_idx = full_opts.index(prev_val) if prev_val in full_opts else (full_opts.index(tpl_val) if tpl_val in full_opts else (full_opts.index(_manual_fill) if _custom_default else 0))
            val = st.selectbox(
                _display_name(ec) + _req_badge + " 🔘单选",
                options=full_opts, index=sel_idx,
                key=_wk, on_change=_sync_s2_val, args=(_wk, ec)
            )
            if _spec_content:
                _custom_val = st.text_input("或直接填写（留空则用上方选择）", value=_custom_default, key=_wk + "_custom", placeholder="选「自己填写」或在此输入", on_change=_sync_s2_val, args=(_wk + "_custom", ec))
                if _custom_val and str(_custom_val).strip():
                    _s2_manual_values[ec] = str(_custom_val).strip()
                elif val not in ("-- 请选择 --", "-- 不填 --", _manual_fill):
                    _s2_manual_values[ec] = val
                else:
                    _s2_manual_values[ec] = ""
            else:
                _s2_manual_values[ec] = val if val not in ("-- 请选择 --", "-- 不填 --") else ""
        elif cfg_type == "fixed_multi" and opts:
            # 多选：直接使用下拉
            prev_list = [v.strip() for v in str(prev_val).split("*")] if prev_val else ([v.strip() for v in str(tpl_val).split("*")] if tpl_val else [])
            valid_prev = [v for v in prev_list if v in opts]
            selected = st.multiselect(
                _display_name(ec) + _req_badge + " ☑️多选",
                options=opts, default=valid_prev,
                key=_wk, on_change=_sync_s2_val, args=(_wk, ec)
            )
            _s2_manual_values[ec] = "*".join(selected)
        elif cfg_type == "feishu":
            feishu_key = _tpl.get(ec, {}).get("feishu_key", "")
            _s2_manual_values[ec] = st.text_input(
                _display_name(ec) + _req_badge + " 🔗飞书动态匹配", value=f"[自动拉取]: {feishu_key}",
                disabled=True, key=_wk
            )
        else:
            # 获取不到选项，或普通文本、manual时降级为输入框
            label_suffix = " ✍️手填" if cfg_type == "manual" else (" 📌固定文本" if cfg_type == "fixed_text" else "")
            _s2_manual_values[ec] = st.text_input(
                _display_name(ec) + _req_badge + label_suffix, value=prev_val,
                key=_wk, on_change=_sync_s2_val, args=(_wk, ec)
            )

    if _required_fill_cols:
        st.subheader(f"✏️ 3. 核心动态录入区 ({len(_required_fill_cols)} 项)")
        st.caption("① 默认商品名称/描述、品牌、商品IP 等（卖家SKU→首图之间，已排除多语言列） ② 规格1～规格3内容。🔴必填 表示 Excel 中该列为必填。复色时「规格2内容」在此按每个卖家SKU 分别填写，无需重复。")
        _s2_req_dict = st.session_state.get("excel_required_dict", {})
        with st.expander("📌 展开填写", expanded=True):
            for ec in _required_fill_cols:
                _r = _s2_req_dict.get(ec, "")
                _is_req = "必填" in _r and "非必填" not in _r
                if _is_multi_variant and "规格2内容" in ec:
                    st.markdown(f"**{_display_name(ec)}**（复色：每个卖家SKU 对应一行，可单选或自己填写）" + (" 🔴必填" if _is_req else ""))
                    _manual_fill = "-- 自己填写 --"
                    for i in range(_variant_count):
                        _lab = _variant_skus[i] if (i < len(_variant_skus) and _variant_skus[i]) else f"第{i+1}个SKU"
                        _c1, _c2 = st.columns([1, 1])
                        with _c1:
                            st.caption(f"卖家SKU: **{_lab}**")
                        with _c2:
                            _prev_spec = st.session_state.s2_persisted_values.get(f"s2_multi_spec2_{i}", "")
                            _prev_custom = (st.session_state.s2_persisted_values.get(f"s2_multi_spec2_{i}_custom", "") or "").strip()
                            if _spec2_opts:
                                full_opts = ["-- 请选择 --", "-- 不填 --", _manual_fill] + list(_spec2_opts)
                                _effective = _prev_custom if _prev_custom else (_prev_spec if _prev_spec not in ("-- 请选择 --", "-- 不填 --", _manual_fill) else "")
                                _custom_default = _effective if (_effective and _effective not in _spec2_opts) else ""
                                _sel_val = _prev_spec if _prev_spec in full_opts else (_manual_fill if _custom_default or _effective else "-- 请选择 --")
                                _idx = full_opts.index(_sel_val) if _sel_val in full_opts else 0
                                st.selectbox(
                                    "规格2内容",
                                    options=full_opts,
                                    index=_idx,
                                    key=f"s2_multi_spec2_{i}",
                                    label_visibility="collapsed",
                                    on_change=_sync_s2_val,
                                    args=(f"s2_multi_spec2_{i}", f"s2_multi_spec2_{i}")
                                )
                                _custom_val = st.text_input("或直接填写（留空则用上方选择）", value=st.session_state.get(f"s2_multi_spec2_{i}_custom", _custom_default), key=f"s2_multi_spec2_{i}_custom", placeholder="选「自己填写」或在此输入", label_visibility="collapsed", on_change=_sync_s2_val, args=(f"s2_multi_spec2_{i}_custom", f"s2_multi_spec2_{i}_custom"))
                            else:
                                st.text_input("规格2内容（手填）", value=_prev_spec, key=f"s2_multi_spec2_{i}", label_visibility="collapsed", on_change=_sync_s2_val, args=(f"s2_multi_spec2_{i}", f"s2_multi_spec2_{i}"))
                else:
                    _render_s2_field(ec, is_prefilled=True, is_required=_is_req)
    else:
        st.info("🎉 当前模板内暂无需要临时手填的必填项。")

    st.markdown("---")
    st.subheader(f"📝 4. 模板已固定的规格与属性 ({len(_prefilled_fixed_cols)} 项)")
    st.caption("以下为第一步中已配置的其它固定信息（规格1/规格1内容等已放在上方「核心动态录入区」）。可直接在此核对与修改，生成 Excel 时以此处最新值为准。")
    if _prefilled_fixed_cols:
        with st.expander("📌 展开核对或修改", expanded=True):
            for ec in _prefilled_fixed_cols:
                _render_s2_field(ec, is_prefilled=True)
    else:
        st.info("📂 当前模板没有任何固定的规格或属性。")

    # ── 5. 生成按钮 ──────────────────────────────────────────────
    st.markdown("---")
    st.subheader("📥 5. 拉取飞书数据并生成 Excel")

    # 检查是否有原始 Excel 模板（第一步上传的，或加载模板时自动恢复的）
    _has_excel = bool(st.session_state.get('uploaded_excel_bytes'))

    if not _has_excel:
        st.warning("⚠️ 未检测到 Excel 模板。请先在「1. 选择模板」中加载一个曾在第一步保存过 Excel 的配置模板，或返回第一步上传 Excel 并保存模板。")

    if st.button("🚀 拉取飞书并生成 Excel", type="primary", use_container_width=True,
                 disabled=not _has_excel):
        if not _input_sku:
            st.error("❌ 请先输入卖家SKU作为检索凭证！")
            st.stop()
        if _is_multi_variant:
            _extra_cnt = st.session_state.get("s2_extra_sku_count", 0)
            _n_check = 1 + _extra_cnt
            _skus_check = [(_input_sku or "").strip()] + [(st.session_state.get(f"s2_extra_sku_{i}", "") or "").strip() for i in range(_extra_cnt)]
            def _effective_spec2(i):
                _c = (st.session_state.get(f"s2_multi_spec2_{i}_custom", "") or "").strip()
                _s = st.session_state.get(f"s2_multi_spec2_{i}", "")
                if _c:
                    return _c
                if _s and _s not in ("-- 请选择 --", "-- 不填 --", "-- 自己填写 --"):
                    return _s
                return ""
            _spec2_check = [_effective_spec2(i) for i in range(_n_check)]
            if _n_check < 2 or not _input_huohao:
                st.error("❌ 复色模式下请填写供方货号（所有行共用），并至少点击一次「添加复色卖家SKU」填写至少一个复色 SKU。")
                st.stop()
            if not all(_skus_check):
                st.error("❌ 复色模式下请填写每一个变体的卖家SKU（主 SKU + 上方添加的复色 SKU 均需填写）。")
                st.stop()
            if not all(_spec2_check):
                st.error("❌ 复色模式下请为每个变体填写规格2内容。")
                st.stop()

        with st.spinner("正在从飞书拉取数据..."):
            try:
                # Step 1: 获取 Token
                _token = get_feishu_tenant_token(_fs_auth["app_id"], _fs_auth["app_secret"])

                # Step 2: 搜索记录（检索值会在函数内 strip，空值会抛 ValueError）
                try:
                    _record = search_feishu_record(
                        _token,
                        _fs_auth["app_token"],
                        _fs_auth["table_id"],
                        _match_field,
                        (_input_sku or "").strip()
                    )
                except ValueError as ve:
                    st.error(f"❌ {ve}")
                    st.stop()

                if _record is None:
                    st.error(f"❌ 未在飞书中找到匹配「{_match_field} = {_input_sku}」的数据！请检查卖家SKU是否正确。")
                    st.stop()

                st.success(f"✅ 成功找到匹配记录！飞书返回了 {len(_record)} 个字段。")

                # 显示飞书返回数据预览
                with st.expander("🔍 飞书返回数据预览", expanded=False):
                    st.json(_record)

                # Step 3: 三方数据合并
                import openpyxl
                from io import BytesIO

                # 读取原始 Excel 模板
                _original_bytes = st.session_state.get('uploaded_excel_bytes')
                if not _original_bytes:
                    st.error("原始 Excel 文件数据丢失，请返回第一步重新上传。")
                    st.stop()

                wb = openpyxl.load_workbook(BytesIO(_original_bytes))
                ws = wb.worksheets[1]  # 第二个 sheet

                # 读取第二行列名
                _excel_cols = []
                for cell in ws[2]:
                    _excel_cols.append(str(cell.value) if cell.value else "")

                # 构建第 1 行数据（列名 → 值）
                _merge_log = []
                row_1_data = {}
                for col_idx, col_name in enumerate(_excel_cols):
                    if not col_name:
                        row_1_data[col_name] = ""
                        continue
                    cfg = _tpl.get(col_name, {})
                    cfg_type = cfg.get("type", "ignore")
                    final_value = ""
                    if cfg_type in ("fixed_single", "fixed_multi", "fixed_text"):
                        if col_name in _s2_manual_values:
                            final_value = _s2_manual_values[col_name]
                        else:
                            template_val = cfg.get("value", "")
                            if template_val in ("-- 请选择 --", "-- 不填 --"):
                                template_val = ""
                            final_value = template_val
                        _merge_log.append(f"✅ {col_name}: 固定值 → \'{final_value}\'")
                    elif cfg_type == "feishu":
                        feishu_key = cfg.get("feishu_key", "")
                        if feishu_key and feishu_key in _record:
                            final_value = _record[feishu_key]
                            _merge_log.append(f"🔗 {col_name}: 飞书[{feishu_key}] → \'{final_value}\'")
                        else:
                            _merge_log.append(f"⚠️ {col_name}: 飞书字段[{feishu_key}]未找到")
                    elif cfg_type == "manual":
                        if "卖家SKU" in col_name or "SKU" in col_name.upper():
                            final_value = _input_sku
                        elif "货号" in col_name:
                            final_value = _input_huohao
                        else:
                            final_value = _s2_manual_values.get(col_name, "")
                        _merge_log.append(f"✏️ {col_name}: 手填 → \'{final_value}\'")
                    elif cfg_type == "image":
                        final_value = ""
                        _merge_log.append(f"🖼️ {col_name}: 图片(暂留空)")
                    else:
                        _merge_log.append(f"⬜ {col_name}: 忽略")
                    row_1_data[col_name] = final_value

                # 复色模式：N 行，供方货号全部相同，每行卖家SKU + 规格2内容不同，飞书字段按每行 SKU 拉取
                _huohao_col = next((c for c in _excel_cols if c and ("供方货号" in c or "货号" in c)), None)
                _sku_col = next((c for c in _excel_cols if c and ("卖家SKU" in c or "SKU" in c.upper())), None)
                _spec2_col = next((c for c in _excel_cols if c and "规格2内容" in c), None)

                rows_to_write = []
                if _is_multi_variant:
                    _extra_final = st.session_state.get("s2_extra_sku_count", 0)
                    _n_final = 1 + _extra_final
                    _skus_final = [_input_sku] + [st.session_state.get(f"s2_extra_sku_{i}", "") for i in range(_extra_final)]
                    def _effective_spec2_final(i):
                        _c = (st.session_state.get(f"s2_multi_spec2_{i}_custom", "") or "").strip()
                        _s = st.session_state.get(f"s2_multi_spec2_{i}", "")
                        if _c:
                            return _c
                        if _s and _s not in ("-- 请选择 --", "-- 不填 --", "-- 自己填写 --"):
                            return _s
                        return ""
                    _spec2_final = [_effective_spec2_final(i) for i in range(_n_final)]
                    _merge_log.append(f"[复色] 共 {_n_final} 行，供方货号统一为: {_input_huohao}")
                    for i in range(_n_final):
                        if i == 0:
                            _row = dict(row_1_data)
                            if _huohao_col:
                                _row[_huohao_col] = _input_huohao
                            if _sku_col:
                                _row[_sku_col] = _skus_final[0]
                            if _spec2_col and _n_final > 0:
                                _row[_spec2_col] = _spec2_final[0]
                            rows_to_write.append(_row)
                            _merge_log.append(f"[复色] 第1行: 供方货号={_input_huohao}, 卖家SKU={_skus_final[0]}, 规格2内容={_spec2_final[0] if _spec2_final else ''}")
                        else:
                            _row = copy.deepcopy(row_1_data)
                            if _huohao_col:
                                _row[_huohao_col] = _input_huohao
                            if _sku_col:
                                _row[_sku_col] = _skus_final[i]
                            if _spec2_col and i < len(_spec2_final):
                                _row[_spec2_col] = _spec2_final[i]
                            try:
                                _rec_i = search_feishu_record(_token, _fs_auth["app_token"], _fs_auth["table_id"], _match_field, (_skus_final[i] or "").strip())
                            except ValueError:
                                _rec_i = None
                            if _rec_i:
                                for _col_name in _excel_cols:
                                    if not _col_name:
                                        continue
                                    _cfg = _tpl.get(_col_name, {})
                                    if _cfg.get("type") == "feishu":
                                        _fk = _cfg.get("feishu_key", "")
                                        if _fk and _fk in _rec_i:
                                            _row[_col_name] = _rec_i[_fk]
                            rows_to_write.append(_row)
                            _merge_log.append(f"[复色] 第{i+1}行: 供方货号={_input_huohao}, 卖家SKU={_skus_final[i]}, 规格2内容={_spec2_final[i] if i < len(_spec2_final) else ''}")
                else:
                    if _huohao_col:
                        row_1_data[_huohao_col] = _input_huohao
                    rows_to_write = [row_1_data]

                # 按列顺序写入多行（第 7 行起）
                for row_index, row_dict in enumerate(rows_to_write):
                    excel_row = 7 + row_index
                    for col_idx, col_name in enumerate(_excel_cols):
                        val = row_dict.get(col_name, "")
                        ws.cell(row=excel_row, column=col_idx + 1, value=val)

                # 导出为 BytesIO
                output = BytesIO()
                wb.save(output)
                output.seek(0)

                # 数据合并日志
                with st.expander("📋 数据合并详情", expanded=False):
                    for log_entry in _merge_log:
                        st.text(log_entry)

                _download_name = f"SHEIN_上传_{_input_sku}" + ("_复色" if _is_multi_variant else "") + ".xlsx"
                st.download_button(
                    label="📥 下载生成的 Excel 文件",
                    data=output.getvalue(),
                    file_name=_download_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.document",
                    type="primary",
                    use_container_width=True
                )

                st.balloons()

            except requests.exceptions.HTTPError as he:
                st.error(f"网络异常 (HTTP {he.response.status_code}): {str(he)}")
            except Exception as e:
                st.error(f"❌ 生成失败: {str(e)}")
                import traceback
                st.code(traceback.format_exc())

