import streamlit as st
import json
import os
from datetime import datetime
from io import BytesIO

import pandas as pd

# Supabase 是可选的（本地开发时可能未安装）
try:
    from supabase import create_client, Client
    HAS_SUPABASE = True
except ImportError:
    HAS_SUPABASE = False

# ==================== Page Config ====================
st.set_page_config(
    page_title="实习生座位表",
    page_icon="🪑",
    layout="wide",
)

# ==================== Zone Configs ====================
ZONES = {
    "tree": {
        "label": "📸 国信区",
        "title": "🏢 实习生座位表 — 国信区",
        "rows": 12,
        "cols": 6,
        "info": "",
        "supabase_url_key": "SUPABASE_URL_TREE",
        "supabase_key_key": "SUPABASE_KEY_TREE",
        "local_file": "data/tree_seats.json",
        "state_prefix": "tree",
        "sub_regions": [
            {"name": "国信一区", "start": 0, "end": 9, "cols": 6, "note": "紧贴着合照树的为第 1 行，贴着窗户的那一列为第 1 列。请填写前注意自己所属行的人数，根据本行实际人数填写自己所在的列数，如：人数为五则按五列填写"},
            {"name": "国信二区", "start": 9, "end": 12, "cols": 5, "note": "请根据老师的引导填写座位表"},
        ],
    },
    "partner": {
        "label": "🤝 华为区",
        "title": "🏢 实习生座位表 — 华为区",
        "rows": 12,
        "cols": 5,
        "info": "",
        "supabase_url_key": "SUPABASE_URL_PARTNER",
        "supabase_key_key": "SUPABASE_KEY_PARTNER",
        "local_file": "data/partner_seats.json",
        "state_prefix": "partner",
        "sub_regions": [
            {"name": "华为北区", "start": 0, "end": 8, "note": "紧贴着合作伙伴图片的为第 1 行，靠近电梯的为第 1 列"},
            {"name": "华为南区", "start": 8, "end": 12, "note": "请根据老师的引导填写座位表"},
        ],
    },
}

ADMIN_PASSWORD = "8888"


# ==================== Data Functions ====================
def get_supabase(zone: dict) -> "Client | None":
    """初始化 Supabase 客户端。"""
    if not HAS_SUPABASE:
        return None
    try:
        url = st.secrets.get(zone["supabase_url_key"], "")
        key = st.secrets.get(zone["supabase_key_key"], "")
        if url and key:
            return create_client(url, key)
    except Exception:
        pass
    return None


def get_expected_cols(zone: dict) -> list[int]:
    """返回每行期望的列数。"""
    sub_regions = zone.get("sub_regions")
    if sub_regions:
        expected: list[int] = []
        for region in sub_regions:
            for _ in range(region["start"], region["end"]):
                expected.append(region.get("cols", zone["cols"]))
        return expected
    else:
        return [zone["cols"]] * zone["rows"]


def get_default_seats(zone: dict) -> list[list[str]]:
    """生成空座位表。"""
    seats: list[list[str]] = []
    for expected_cols in get_expected_cols(zone):
        seats.append([""] * expected_cols)
    return seats


def load_seats(zone: dict) -> list[list[str]]:
    """加载座位表：Supabase → 本地 JSON → 默认空表。"""
    rows = zone["rows"]
    expected_cols = get_expected_cols(zone)

    def _valid(data: list) -> bool:
        return len(data) == rows and all(len(r) == expected_cols[i] for i, r in enumerate(data))

    # 1️⃣ Supabase
    supabase = get_supabase(zone)
    if supabase:
        try:
            result = supabase.table("seats").select("data").eq("id", 1).execute()
            if result.data:
                data = result.data[0].get("data")
                if data and _valid(data):
                    return data
        except Exception:
            pass

    # 2️⃣ 本地 JSON
    if os.path.exists(zone["local_file"]):
        try:
            with open(zone["local_file"], "r", encoding="utf-8") as f:
                data = json.load(f)
            if _valid(data):
                return data
        except (json.JSONDecodeError, Exception):
            pass

    # 3️⃣ 兜底
    return get_default_seats(zone)


def save_seats(zone: dict, seats: list[list[str]]) -> None:
    """保存座位表。"""
    os.makedirs("data", exist_ok=True)
    with open(zone["local_file"], "w", encoding="utf-8") as f:
        json.dump(seats, f, ensure_ascii=False, indent=2)

    supabase = get_supabase(zone)
    if supabase:
        try:
            supabase.table("seats").upsert({"id": 1, "data": seats}).execute()
        except Exception:
            pass


def build_excel_bytes(seats: list[list[str]], zone_name: str) -> bytes:
    """生成 Excel 文件。"""
    detail_rows: list[dict] = []
    for row_idx, row in enumerate(seats):
        for col_idx, name in enumerate(row):
            detail_rows.append({
                "行": row_idx + 1,
                "列": col_idx + 1,
                "姓名": name if name else "",
                "状态": "已占用" if name else "空位",
            })
    df_detail = pd.DataFrame(detail_rows)

    matrix_rows: list[dict] = []
    for row_idx, row in enumerate(seats):
        row_dict: dict = {"行": f"第{row_idx + 1}行"}
        for col_idx, name in enumerate(row):
            row_dict[f"第{col_idx + 1}列"] = name if name else "（空）"
        matrix_rows.append(row_dict)
    df_matrix = pd.DataFrame(matrix_rows)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_detail.to_excel(writer, index=False, sheet_name="座位明细")
        df_matrix.to_excel(writer, index=False, sheet_name="座位矩阵")
    output.seek(0)
    return output.getvalue()


# ==================== Helpers ====================
def total_seats(seats: list[list[str]]) -> int:
    return sum(len(row) for row in seats)


def filled_seats(seats: list[list[str]]) -> int:
    return sum(1 for row in seats for name in row if name)


# ==================== Session State ====================
for zone_key, zone in ZONES.items():
    prefix = zone["state_prefix"]
    if f"{prefix}_seats" not in st.session_state:
        st.session_state[f"{prefix}_seats"] = load_seats(zone)
    if f"{prefix}_editing_seat" not in st.session_state:
        st.session_state[f"{prefix}_editing_seat"] = None
    if f"{prefix}_clear_confirm" not in st.session_state:
        st.session_state[f"{prefix}_clear_confirm"] = False

if "admin_authenticated" not in st.session_state:
    st.session_state.admin_authenticated = False


def render_seat_grid(zone_key: str) -> None:
    """渲染座位网格和编辑逻辑。"""
    zone = ZONES[zone_key]
    prefix = zone["state_prefix"]
    seats_key = f"{prefix}_seats"
    editing_key = f"{prefix}_editing_seat"

    st.title(zone["title"])
    st.caption("点击任意座位按钮来填写或修改实习生姓名")
    if zone["info"]:
        st.info(zone["info"])

    # 刷新按钮
    col_title, col_refresh = st.columns([6, 1])
    with col_refresh:
        if st.button("🔄 刷新", key=f"{prefix}_refresh", use_container_width=True):
            st.session_state[seats_key] = load_seats(zone)
            st.rerun()

    seats = st.session_state[seats_key]

    # ----- 渲染座位网格 -----
    clicked_seat: tuple[int, int] | None = None

    sub_regions = zone.get("sub_regions")
    if sub_regions is None:
        sub_regions = [{"name": None, "start": 0, "end": zone["rows"]}]

    for region_idx, region in enumerate(sub_regions):
        if region["name"]:
            if region_idx > 0:
                st.divider()
            st.subheader(region["name"])
            if region.get("note"):
                st.markdown(
                    f"<p style='color:#1a73e8;font-size:14px;margin:0 0 8px 0;'>"
                    f"{region['note']}</p>",
                    unsafe_allow_html=True,
                )

        # 列标题行
        region_cols = region.get("cols", zone["cols"])
        header_col_ratios = [0.6] + [1] * region_cols
        header_cols = st.columns(header_col_ratios)
        with header_cols[0]:
            st.markdown("")
        for col_idx in range(region_cols):
            with header_cols[col_idx + 1]:
                st.markdown(
                    f"<div style='text-align:center;font-weight:700;"
                    f"color:#666;font-size:13px;'>第{col_idx + 1}列</div>",
                    unsafe_allow_html=True,
                )

        for row_idx in range(region["start"], region["end"]):
            row = seats[row_idx]
            num_cols = len(row)
            col_ratios = [0.6] + [1] * num_cols
            cols = st.columns(col_ratios)

            with cols[0]:
                st.markdown(
                    f"<div style='padding-top:10px;text-align:center;"
                    f"font-weight:700;color:#999;font-size:14px;'>"
                    f"第{row_idx + 1}行</div>",
                    unsafe_allow_html=True,
                )

            for col_idx, name in enumerate(row):
                with cols[col_idx + 1]:
                    if name:
                        label = f"🪑 {name}"
                        help_text = f"第{row_idx + 1}行 · 第{col_idx + 1}列 — 当前：{name}"
                    else:
                        label = "➕ 空位"
                        help_text = f"第{row_idx + 1}行 · 第{col_idx + 1}列 — 空位"

                    if st.button(
                        label,
                        key=f"{prefix}_seat_{row_idx}_{col_idx}",
                        use_container_width=True,
                        type="primary" if name else "secondary",
                        help=help_text,
                    ):
                        clicked_seat = (row_idx, col_idx)

    # ----- 处理座位点击 -----
    if clicked_seat is not None:
        r, c = clicked_seat
        st.session_state[seats_key] = load_seats(zone)
        st.session_state[editing_key] = (r, c)
        edit_key = f"{prefix}_edit_name_{r}_{c}"
        st.session_state[edit_key] = st.session_state[seats_key][r][c]
        st.rerun()

    # ----- 编辑区域 -----
    if st.session_state[editing_key] is not None:
        r, c = st.session_state[editing_key]
        edit_key = f"{prefix}_edit_name_{r}_{c}"

        st.divider()
        st.subheader(f"✏️ 编辑 — 第 {r + 1} 行 · 第 {c + 1} 列")

        col_input, col_save, col_clear, col_cancel = st.columns([3, 1, 1, 1])

        with col_input:
            st.text_input(
                "实习生姓名",
                key=edit_key,
                placeholder="请输入姓名…",
                label_visibility="collapsed",
            )

        with col_save:
            if st.button("✅ 保存", key=f"{prefix}_save", use_container_width=True, type="primary"):
                new_name = st.session_state.get(edit_key, "").strip()
                latest = load_seats(zone)
                latest[r][c] = new_name
                st.session_state[seats_key] = latest
                save_seats(zone, latest)
                st.session_state[editing_key] = None
                st.session_state.pop(edit_key, None)
                st.rerun()

        with col_clear:
            if st.button("🗑️ 清空", key=f"{prefix}_clear_one", use_container_width=True):
                latest = load_seats(zone)
                latest[r][c] = ""
                st.session_state[seats_key] = latest
                save_seats(zone, latest)
                st.session_state[editing_key] = None
                st.session_state.pop(edit_key, None)
                st.rerun()

        with col_cancel:
            if st.button("↩️ 取消", key=f"{prefix}_cancel", use_container_width=True):
                st.session_state[editing_key] = None
                st.session_state.pop(edit_key, None)
                st.rerun()

    # ----- 底部统计 -----
    st.divider()
    c1, c2, c3 = st.columns(3)
    c1.metric("总座位", total_seats(seats))
    c2.metric("已占用", filled_seats(seats))
    c3.metric("空位", total_seats(seats) - filled_seats(seats))


def render_admin_panel(zone_key: str) -> None:
    """渲染管理后台。"""
    zone = ZONES[zone_key]
    prefix = zone["state_prefix"]
    seats_key = f"{prefix}_seats"
    clear_key = f"{prefix}_clear_confirm"

    seats = st.session_state[seats_key]
    t_seats = total_seats(seats)
    f_seats = filled_seats(seats)

    st.subheader(zone["label"])

    c1, c2, c3 = st.columns(3)
    c1.metric("总座位数", t_seats)
    c2.metric("已占用", f_seats)
    c3.metric("空位", t_seats - f_seats)

    col_left, col_right = st.columns(2)

    with col_left:
        if not st.session_state[clear_key]:
            if st.button("🗑️ 一键清空所有座位", key=f"{prefix}_admin_clear", use_container_width=True, type="secondary"):
                st.session_state[clear_key] = True
                st.rerun()
        else:
            st.warning("⚠️ 确认清空 **所有** 座位？此操作不可撤销！")
            cc1, cc2 = st.columns(2)
            with cc1:
                if st.button("✅ 确认清空", key=f"{prefix}_admin_confirm", use_container_width=True, type="primary"):
                    empty = get_default_seats(zone)
                    st.session_state[seats_key] = empty
                    save_seats(zone, empty)
                    st.session_state[clear_key] = False
                    st.success("已清空所有座位！")
                    st.rerun()
            with cc2:
                if st.button("❌ 取消操作", key=f"{prefix}_admin_cancel", use_container_width=True):
                    st.session_state[clear_key] = False
                    st.rerun()

    with col_right:
        excel_data = build_excel_bytes(seats, zone_key)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        st.download_button(
            label="📥 导出 Excel",
            data=excel_data,
            file_name=f"实习生座位表_{zone_key}_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
            key=f"{prefix}_admin_export",
        )

    # 占用明细
    st.markdown("**📋 座位占用明细**")
    occupied = []
    for row_idx, row in enumerate(seats):
        for col_idx, name in enumerate(row):
            if name:
                occupied.append({"行": row_idx + 1, "列": col_idx + 1, "姓名": name})

    if occupied:
        df = pd.DataFrame(occupied)
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.info("当前没有任何座位被占用。")


# ==================== Sidebar ====================
st.sidebar.title("🪑 实习生座位表")

zone_options = [(k, z["label"]) for k, z in ZONES.items()]
zone_options.append(("admin", "⚙️ 管理后台"))

selected_key = st.sidebar.radio(
    "导航",
    [opt[0] for opt in zone_options],
    format_func=lambda k: dict(zone_options)[k],
    label_visibility="collapsed",
)

# 侧边栏统计数据
st.sidebar.divider()
for zone_key, zone in ZONES.items():
    seats = st.session_state[f"{zone['state_prefix']}_seats"]
    f = filled_seats(seats)
    t = total_seats(seats)
    st.sidebar.metric(zone["label"], f"{f} / {t}")

# ==================== Page Routing ====================
if selected_key == "admin":
    # ----- 管理后台 -----
    if not st.session_state.admin_authenticated:
        st.title("🔒 管理后台登录")
        st.markdown("请输入管理员密码以访问后台功能。")

        col1, col2 = st.columns([3, 1])
        with col1:
            pwd = st.text_input(
                "管理员密码",
                type="password",
                key="admin_pwd_input",
                placeholder="请输入密码…",
                label_visibility="collapsed",
            )
        with col2:
            if st.button("🔑 登录", use_container_width=True, type="primary"):
                if pwd == ADMIN_PASSWORD:
                    st.session_state.admin_authenticated = True
                    st.session_state.pop("admin_pwd_input", None)
                    st.rerun()
                else:
                    st.error("密码错误，请重试。")
    else:
        st.title("⚙️ 管理后台")

        if st.sidebar.button("🚪 退出后台", use_container_width=True):
            st.session_state.admin_authenticated = False
            st.rerun()

        for zone_key in ZONES:
            render_admin_panel(zone_key)
            st.divider()

else:
    # ----- 前台：按区域显示座位表 -----
    render_seat_grid(selected_key)
