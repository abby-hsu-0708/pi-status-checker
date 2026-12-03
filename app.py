"""SAP Backlog 人工 PI 狀態與 2027 調價／報價效期判斷 Streamlit 網頁應用。"""

from __future__ import annotations

from datetime import date
import importlib
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

import check_pi_status

# 防止 Streamlit Cloud 熱重載時 sys.modules 仍快取舊版 check_pi_status 模組導致 ImportError
if not hasattr(check_pi_status, "RELEASE_CAN_SEND"):
    check_pi_status = importlib.reload(check_pi_status)

ACTION_APPLIED_NEW = check_pi_status.ACTION_APPLIED_NEW
ACTION_EXTEND_OR_REPRICE = check_pi_status.ACTION_EXTEND_OR_REPRICE
ACTION_PENDING = check_pi_status.ACTION_PENDING
ACTION_REPRICE = check_pi_status.ACTION_REPRICE
RELEASE_CAN_SEND = check_pi_status.RELEASE_CAN_SEND
RELEASE_BLOCKED = check_pi_status.RELEASE_BLOCKED
RELEASE_ALREADY_SENT = check_pi_status.RELEASE_ALREADY_SENT
DEFAULT_AUTO_PI_STOP_DATE = check_pi_status.DEFAULT_AUTO_PI_STOP_DATE
DEFAULT_CUTOFF_SHIP_DATE = check_pi_status.DEFAULT_CUTOFF_SHIP_DATE
DEFAULT_DELIV_COL = check_pi_status.DEFAULT_DELIV_COL
DEFAULT_EFFECTIVE_DATE = check_pi_status.DEFAULT_EFFECTIVE_DATE
DEFAULT_FIX_COL = check_pi_status.DEFAULT_FIX_COL
DEFAULT_ITEM_COL = check_pi_status.DEFAULT_ITEM_COL
DEFAULT_NEW_PRICE_DATE = check_pi_status.DEFAULT_NEW_PRICE_DATE
DEFAULT_ORDER_COL = check_pi_status.DEFAULT_ORDER_COL
DEFAULT_QUOTE_SAFE_DATE = check_pi_status.DEFAULT_QUOTE_SAFE_DATE
DEFAULT_RESP_COL = check_pi_status.DEFAULT_RESP_COL
analyze_backlog = check_pi_status.analyze_backlog
export_report_bytes = check_pi_status.export_report_bytes

st.set_page_config(
    page_title="人工 PI 與 2027 調價判斷工具",
    layout="wide",
)


@st.cache_data(show_spinner=False)
def run_cached_analysis(
    file_bytes: bytes,
    file_name: str,
    sheet_name: str | None,
    order_col: str,
    deliv_col: str,
    resp_col: str,
    item_col: str,
    fix_col: str,
    auto_pi_stop_date: str | None,
    effective_date: str,
    new_price_date: str,
    cutoff_ship_date: str,
    quote_safe_date: str,
) -> tuple[dict, bytes]:
    """快取 Excel 分析結果與報表位元組，避免篩選操作重複解析檔案。"""
    result = analyze_backlog(
        excel_source=BytesIO(file_bytes),
        sheet_name=sheet_name or None,
        order_col=order_col,
        deliv_col=deliv_col,
        resp_col=resp_col,
        item_col=item_col,
        fix_col=fix_col,
        auto_pi_stop_date=auto_pi_stop_date,
        effective_date=effective_date,
        new_price_date=new_price_date,
        cutoff_ship_date=cutoff_ship_date,
        quote_safe_date=quote_safe_date,
        source_name=file_name,
    )
    report_bytes = export_report_bytes(result)
    return result, report_bytes


def filter_dataframe(df: pd.DataFrame, keyword: str, columns: list[str]) -> pd.DataFrame:
    """依關鍵字於指定欄位進行不分大小寫篩選。"""
    kw = keyword.strip().lower()
    if not kw or df.empty:
        return df
    existing_cols = [c for c in columns if c in df.columns]
    if not existing_cols:
        return df
    mask = pd.Series(False, index=df.index)
    for col in existing_cols:
        mask = mask | df[col].fillna("").astype(str).str.lower().str.contains(kw, regex=False)
    return df.loc[mask]


def format_date_columns(df: pd.DataFrame) -> pd.DataFrame:
    """將顯示用表格的日期欄位格式化為 YYYY-MM-DD 字串，提升表格可讀性。"""
    out = df.copy()
    for col in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[col]):
            out[col] = out[col].dt.strftime("%Y-%m-%d").fillna("")
    return out


st.title("人工 PI 與 2027 調價／報價效期判斷工具")

with st.sidebar:
    st.header("1. 停發自動 PI 規則")
    enable_stop_date = st.checkbox("啟用 Response Date 停發日判斷", value=True)
    stop_date_val = st.date_input(
        "停止自動發送 PI 起始日（含當日）",
        value=date.fromisoformat(DEFAULT_AUTO_PI_STOP_DATE),
        disabled=not enable_stop_date,
        help="凡訂單任一 Line item 的 Response Date 落在此日期（含當日）之後，即判定為「未發PI」。",
    )
    auto_pi_stop_date = stop_date_val.isoformat() if enable_stop_date else None

    st.divider()
    st.header("2. 2027 調價與報價效期規則")
    effective_date_val = st.date_input(
        "價格公告／規則生效日（MAT 與 MEU 統一）",
        value=date.fromisoformat(DEFAULT_EFFECTIVE_DATE),
        help="無論 MAT 或 MEU，早於此日期入單維持舊價；此日期（含當日）起入單適用 2027 調價規則。",
    )
    new_price_date_val = st.date_input(
        "新價格生效日（含當日）",
        value=date.fromisoformat(DEFAULT_NEW_PRICE_DATE),
        help="不符合舊價規則且 Pricing Date < 此日期須改新價；Pricing Date >= 此日期免改價。",
    )
    cutoff_ship_date_val = st.date_input(
        "舊價交期截止日（含當日）",
        value=date.fromisoformat(DEFAULT_CUTOFF_SHIP_DATE),
        help="Need by date 或 Con Deliv. dat 超過此日期視為交期超期。",
    )
    quote_safe_date_val = st.date_input(
        "報價單安全效期起日（含當日）",
        value=date.fromisoformat(DEFAULT_QUOTE_SAFE_DATE),
        help="有報價單且 Quotation Valid to >= 此日期不論交期維持報價價。",
    )

    st.divider()
    st.header("3. 欄位設定")
    st.caption("預設對應標準 SAP Backlog 報表，若欄位名稱不同可於此調整。")
    order_col = st.text_input("訂單編號欄位", value=DEFAULT_ORDER_COL).strip()
    deliv_col = st.text_input("確認交期欄位", value=DEFAULT_DELIV_COL).strip()
    resp_col = st.text_input("回覆日欄位", value=DEFAULT_RESP_COL).strip()
    item_col = st.text_input("項次欄位", value=DEFAULT_ITEM_COL).strip()
    fix_col = st.text_input("鎖定標記欄位", value=DEFAULT_FIX_COL).strip()
    sheet_name = st.text_input("指定工作表名稱（留空自動偵測）", value="").strip()

st.caption(
    f"人工 PI 規則：全項有交期且 Response Date < {auto_pi_stop_date or '未啟用'} → 已發PI，否則未發PI。｜ "
    f"2027 調價規則：價格公告日 {effective_date_val.isoformat()}（MAT / MEU 統一）、"
    f"新價生效日 {new_price_date_val.isoformat()}（Pricing Date >= 此日免改價）、"
    f"舊價交期 <= {cutoff_ship_date_val.isoformat()}、報價安全效期 >= {quote_safe_date_val.isoformat()}。"
)

uploaded_file = st.file_uploader(
    "上傳 SAP Backlog Excel 檔（.xlsx）",
    type=["xlsx"],
    help="檔案僅於記憶體中即時運算，不寫入伺服器硬碟。",
)

if uploaded_file is None:
    st.info("請上傳 .xlsx 格式的 Backlog 報表以開始判斷。")
    st.stop()

try:
    with st.spinner("正在解析 Excel 並計算人工 PI 狀態與 2027 調價規則..."):
        result, report_bytes = run_cached_analysis(
            file_bytes=uploaded_file.getvalue(),
            file_name=uploaded_file.name,
            sheet_name=sheet_name or None,
            order_col=order_col,
            deliv_col=deliv_col,
            resp_col=resp_col,
            item_col=item_col,
            fix_col=fix_col,
            auto_pi_stop_date=auto_pi_stop_date,
            effective_date=effective_date_val.isoformat(),
            new_price_date=new_price_date_val.isoformat(),
            cutoff_ship_date=cutoff_ship_date_val.isoformat(),
            quote_safe_date=quote_safe_date_val.isoformat(),
        )
except Exception as exc:
    st.error(f"檔案解析失敗：{exc}")
    st.stop()

stats = result["stats"]
order_summary: pd.DataFrame = result["order_summary"]
unissued_orders: pd.DataFrame = result["unissued_orders"]
unfixed_orders: pd.DataFrame = result["unfixed_orders"]
price_action_df: pd.DataFrame = result["price_action_df"]
detail_df: pd.DataFrame = result["detail_df"]

st.caption(
    f"來源檔案：{stats['source_file']} ｜ 工作表：{stats['sheet_name']} ｜ "
    f"已排除非訂單列（合計列/空白）：{stats['excluded_rows']} 筆"
)

st.subheader("人工 PI 放行結論總覽")
c1, c2, c3, c4 = st.columns(4)
c1.metric(
    "可發PI（立即放行）",
    f"{stats['can_send_pi_orders']:,} 張",
    "交期已齊且整張單皆免改價",
)
c2.metric(
    "不可發PI（攔截待處理）",
    f"{stats['blocked_pi_orders']:,} 張",
    "缺交期或含改價／延長效期項",
    delta_color="inverse",
)
c3.metric(
    "已發PI（無須再發）",
    f"{stats['issued_orders']:,} 張",
    f"共 {stats['issued_line_items']:,} 筆明細",
)
c4.metric(
    "有效訂單總數",
    f"{stats['total_orders']:,} 張",
    f"未發合計 {stats['unissued_orders']} 張（{stats['valid_line_items']:,} 筆明細）",
)

st.subheader("2027 調價與報價效期總覽")
p1, p2, p3, p4 = st.columns(4)
p1.metric(
    "需改新價（無報價單）",
    f"{stats['reprice_items']:,} 筆",
    f"涉及 {stats['reprice_orders']} 張訂單",
    delta_color="inverse",
)
p2.metric(
    "需延長效期 / 改新價（有報價單）",
    f"{stats['extend_quote_items']:,} 筆",
    f"涉及 {stats['extend_quote_orders']} 張訂單",
    delta_color="inverse",
)
p3.metric(
    "待回單 / 待查效期",
    f"{stats['pending_price_items']:,} 筆",
    f"涉及 {stats['pending_price_orders']} 張訂單",
    delta_color="off",
)
p4.metric(
    "已套用新價（免改）",
    f"{stats['applied_new_price_items']:,} 筆",
    f"Pricing Date >= {stats['new_price_date']}",
    delta_color="off",
)

action_col1, action_col2, action_col3 = st.columns([2, 2, 2])
with action_col1:
    output_filename = f"{Path(uploaded_file.name).stem}_PI判斷結果.xlsx"
    st.download_button(
        label="下載完整判斷報表（5 工作表 .xlsx）",
        data=report_bytes,
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

with action_col2:
    can_send_order_ids = (
        unissued_orders.loc[unissued_orders["是否可發PI"] == RELEASE_CAN_SEND, order_col]
        .astype(str)
        .tolist()
    )
    with st.expander(f"複製「可發PI」訂單號（共 {len(can_send_order_ids)} 張，直接貼 SAP）"):
        if not can_send_order_ids:
            st.write("目前無可立即放行發送之 PI 訂單。")
        else:
            st.code("\n".join(can_send_order_ids), language="text")

with action_col3:
    price_action_order_ids = sorted(
        order_summary.loc[
            (order_summary["需改新價項數"] > 0) | (order_summary["需延長效期項數"] > 0),
            order_col,
        ]
        .astype(str)
        .unique()
        .tolist()
    )
    with st.expander(f"複製「需改價／延長效期」訂單號（共 {len(price_action_order_ids)} 張）"):
        if not price_action_order_ids:
            st.write("目前無需改新價或延長效期之訂單。")
        else:
            st.code("\n".join(price_action_order_ids), language="text")

search_kw = st.text_input(
    "搜尋訂單號 / 客戶名稱 / PO No. / 型號 / 備註",
    placeholder="輸入關鍵字即時篩選下方表格...",
)

tab_unissued, tab_price, tab_all, tab_unfixed, tab_trigger = st.tabs(
    [
        f"未發PI 清單（可發 {stats['can_send_pi_orders']} / 不可發 {stats['blocked_pi_orders']}）",
        f"需改新價 / 延長效期 ({stats['reprice_items'] + stats['extend_quote_items']} 筆待辦 / {stats['pending_price_items']} 筆待確認)",
        f"全部訂單彙總 ({stats['total_orders']})",
        f"Fix 未鎖定複核 ({stats['unfixed_orders']})",
        f"未發PI 觸發明細 ({stats['missing_deliv_line_items'] + stats['after_stop_line_items']})",
    ]
)

with tab_unissued:
    release_filter = st.radio(
        "放行篩選（是否可發PI）",
        options=["全部未發PI", RELEASE_CAN_SEND, RELEASE_BLOCKED],
        horizontal=True,
    )
    df_view = unissued_orders.copy()
    if release_filter != "全部未發PI":
        df_view = df_view.loc[df_view["是否可發PI"] == release_filter]
    df_view = filter_dataframe(
        df_view,
        search_kw,
        [order_col, "是否可發PI", "不可發PI原因", "客戶名稱", "PO No.", "訂單調價處置", "風險備註"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_price:
    price_filter = st.radio(
        "2027 本項調價處置篩選",
        options=[
            "全部需處理與待確認",
            ACTION_REPRICE,
            ACTION_EXTEND_OR_REPRICE,
            ACTION_PENDING,
            ACTION_APPLIED_NEW,
        ],
        horizontal=True,
    )
    if price_filter == ACTION_APPLIED_NEW:
        applied_cols = [c for c in price_action_df.columns if c in detail_df.columns]
        df_view = detail_df.loc[detail_df["本項調價處置"] == ACTION_APPLIED_NEW, applied_cols].copy()
    elif price_filter == "全部需處理與待確認":
        df_view = price_action_df.copy()
    else:
        df_view = price_action_df.loc[price_action_df["本項調價處置"] == price_filter].copy()

    df_view = filter_dataframe(
        df_view,
        search_kw,
        [order_col, "是否可發PI", "Sold-to Name(F)", "PO No.", "Model", "CRM Quotation", "調價規則明細"],
    )
    if df_view.empty:
        st.info("目前無符合條件之明細。")
    else:
        st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_all:
    status_filter = st.radio(
        "是否可發PI 篩選",
        options=["全部", RELEASE_CAN_SEND, RELEASE_BLOCKED, RELEASE_ALREADY_SENT],
        horizontal=True,
    )
    df_view = order_summary.copy()
    if status_filter != "全部":
        df_view = df_view.loc[df_view["是否可發PI"] == status_filter]
    df_view = filter_dataframe(
        df_view,
        search_kw,
        [order_col, "是否可發PI", "不可發PI原因", "客戶名稱", "PO No.", "訂單調價處置", "風險備註"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_unfixed:
    if unfixed_orders.empty:
        st.success("所有已押交期的 Line item 皆已完成 Fix 鎖定。")
    else:
        st.warning("以下訂單已有確認交期但仍有 Line item 的 Fix 欄位空白，請留意其 PI 狀態與交期鎖定進度。")
        df_view = filter_dataframe(unfixed_orders, search_kw, [order_col, "客戶名稱", "PO No.", "風險備註"])
        st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_trigger:
    trigger_filter = st.radio(
        "明細類型篩選",
        options=["全部觸發項", "僅看缺交期項", "僅看停發日起回覆項"],
        horizontal=True,
    )
    if trigger_filter == "僅看缺交期項":
        trigger_df = detail_df.loc[detail_df["本項有無交期"] == "無交期"].copy()
    elif trigger_filter == "僅看停發日起回覆項":
        trigger_df = detail_df.loc[detail_df["本項是否停發日起回覆"] == "是"].copy()
    else:
        trigger_df = detail_df.loc[
            (detail_df["本項有無交期"] == "無交期") | (detail_df["本項是否停發日起回覆"] == "是")
        ].copy()

    preferred_cols = [
        c
        for c in [
            order_col,
            item_col,
            "是否可發PI",
            "不可發PI原因",
            "Sold-to Name(F)",
            "PO No.",
            "Model",
            "Order Quantity",
            "Net value",
            "Curr.",
            deliv_col,
            resp_col,
            "PI判斷分類",
            "本項調價處置",
        ]
        if c in trigger_df.columns
    ]
    df_view = filter_dataframe(
        trigger_df[preferred_cols],
        search_kw,
        [order_col, "是否可發PI", "Sold-to Name(F)", "PO No.", "Model", "本項調價處置"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)
