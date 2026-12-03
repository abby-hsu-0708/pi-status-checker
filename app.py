"""SAP Backlog 人工 PI 狀態與 2027 調價／報價效期判斷 Streamlit 網頁應用（支援雙檔核銷）。"""

from __future__ import annotations

from datetime import date
import importlib
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

import check_pi_status

# 防止 Streamlit Cloud 熱重載時 sys.modules 仍快取舊版 check_pi_status 模組導致 ImportError
if not hasattr(check_pi_status, "RELEASE_MANUAL_SENT"):
    check_pi_status = importlib.reload(check_pi_status)

ACTION_APPLIED_NEW = check_pi_status.ACTION_APPLIED_NEW
ACTION_EXTEND_OR_REPRICE = check_pi_status.ACTION_EXTEND_OR_REPRICE
ACTION_PENDING = check_pi_status.ACTION_PENDING
ACTION_REPRICE = check_pi_status.ACTION_REPRICE
RELEASE_CAN_SEND = check_pi_status.RELEASE_CAN_SEND
RELEASE_BLOCKED = check_pi_status.RELEASE_BLOCKED
RELEASE_MANUAL_SENT = check_pi_status.RELEASE_MANUAL_SENT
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
inspect_excel_sheets = check_pi_status.inspect_excel_sheets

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
    manual_log_bytes: bytes | None = None,
    manual_log_name: str | None = None,
    manual_log_sheet: str | None = None,
    manual_order_col: str | None = None,
    manual_item_col: str | None = None,
) -> tuple[dict, bytes]:
    """快取雙檔分析結果與報表位元組，避免篩選操作重複解析檔案。"""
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
        manual_log_source=BytesIO(manual_log_bytes) if manual_log_bytes else None,
        manual_log_sheet=manual_log_sheet or None,
        manual_order_col=manual_order_col or None,
        manual_item_col=manual_item_col or None,
        manual_log_name=manual_log_name,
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
        help="Response Date < 此日期視為系統 Auto PI；此日期（含當日）起視為人工發送並可與紀錄表核銷。",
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
    st.header("3. Backlog 欄位設定")
    order_col = st.text_input("訂單編號欄位", value=DEFAULT_ORDER_COL).strip()
    deliv_col = st.text_input("確認交期欄位", value=DEFAULT_DELIV_COL).strip()
    resp_col = st.text_input("回覆日欄位", value=DEFAULT_RESP_COL).strip()
    item_col = st.text_input("項次欄位", value=DEFAULT_ITEM_COL).strip()
    fix_col = st.text_input("鎖定標記欄位", value=DEFAULT_FIX_COL).strip()
    sheet_name = st.text_input("指定 Backlog 工作表（留空自動偵測）", value="").strip()

st.caption(
    f"人工 PI 規則：全項有交期且 Response Date < {auto_pi_stop_date or '未啟用'} → 已發Auto PI；"
    "上傳人工 PI 紀錄表可自動以 (SO, Item) 核銷已發送項次。｜ "
    f"2027 調價規則：公告日 {effective_date_val.isoformat()}（MAT / MEU 統一）、"
    f"新價生效日 {new_price_date_val.isoformat()}、舊價交期 <= {cutoff_ship_date_val.isoformat()}、報價安全效期 >= {quote_safe_date_val.isoformat()}。"
)

up_col1, up_col2 = st.columns(2)
with up_col1:
    uploaded_file = st.file_uploader(
        "1. 上傳 SAP Backlog Excel（必填，.xlsx）",
        type=["xlsx"],
        help="檔案僅於記憶體中即時運算，不寫入伺服器硬碟。",
    )
with up_col2:
    manual_log_file = st.file_uploader(
        "2. 上傳人工 PI 已發送紀錄表（選填，如 SharePoint 同步之 Backup .xlsx）",
        type=["xlsx"],
        help="自動偵測包含 SO / Item 欄位之工作表（例如 Backlog）並核銷已發送項次。",
    )

manual_log_sheet = None
manual_order_col = None
manual_item_col = None
if manual_log_file is not None:
    try:
        log_sheets_map = inspect_excel_sheets(BytesIO(manual_log_file.getvalue()))
        sheet_options = list(log_sheets_map.keys())
        default_sheet = check_pi_status._detect_manual_log_sheet(BytesIO(manual_log_file.getvalue()), None)
        with st.expander(f"人工 PI 紀錄表對應設定（已自動偵測工作表：{default_sheet}）", expanded=False):
            m1, m2, m3 = st.columns(3)
            manual_log_sheet = m1.selectbox(
                "紀錄表工作表",
                options=sheet_options,
                index=sheet_options.index(default_sheet) if default_sheet in sheet_options else 0,
            )
            cols_in_sheet = log_sheets_map.get(manual_log_sheet, [])
            auto_o = check_pi_status._auto_detect_column(cols_in_sheet, check_pi_status.MANUAL_ORDER_COL_CANDIDATES)
            auto_i = check_pi_status._auto_detect_column(cols_in_sheet, check_pi_status.MANUAL_ITEM_COL_CANDIDATES)
            manual_order_col = m2.selectbox(
                "訂單號欄位",
                options=cols_in_sheet,
                index=cols_in_sheet.index(auto_o) if auto_o in cols_in_sheet else 0,
            ) if cols_in_sheet else None
            item_choices = ["(整張訂單比對，不看項次)"] + cols_in_sheet
            selected_item = m3.selectbox(
                "項次欄位",
                options=item_choices,
                index=item_choices.index(auto_i) if auto_i in item_choices else 0,
            )
            manual_item_col = "__WHOLE_ORDER__" if selected_item == "(整張訂單比對，不看項次)" else selected_item
    except Exception as exc:
        st.error(f"讀取人工 PI 紀錄表結構失敗：{exc}")
        st.stop()

if uploaded_file is None:
    st.info("請上傳 .xlsx 格式的 Backlog 報表以開始判斷。")
    st.stop()

try:
    with st.spinner("正在解析 Excel 並計算人工 PI 放行狀態與 2027 調價規則..."):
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
            manual_log_bytes=manual_log_file.getvalue() if manual_log_file else None,
            manual_log_name=manual_log_file.name if manual_log_file else None,
            manual_log_sheet=manual_log_sheet,
            manual_order_col=manual_order_col,
            manual_item_col=manual_item_col,
        )
except Exception as exc:
    st.error(f"檔案解析失敗：{exc}")
    st.stop()

stats = result["stats"]
order_summary: pd.DataFrame = result["order_summary"]
unissued_orders: pd.DataFrame = result["unissued_orders"]
manual_sent_orders: pd.DataFrame = result["manual_sent_orders"]
unfixed_orders: pd.DataFrame = result["unfixed_orders"]
price_action_df: pd.DataFrame = result["price_action_df"]
detail_df: pd.DataFrame = result["detail_df"]

log_caption = (
    f" ｜ 紀錄表核銷：{stats['manual_log_file']}（{stats['manual_log_sheet']}，{stats['manual_log_entries']} 筆）"
    if stats["manual_log_file"]
    else " ｜ 人工PI紀錄表：未上傳"
)
st.caption(
    f"Backlog：{stats['source_file']}（{stats['sheet_name']}）{log_caption} ｜ "
    f"已排除非訂單列：{stats['excluded_rows']} 筆"
)

st.subheader("人工 PI 放行結論總覽")
c1, c2, c3, c4 = st.columns(4)
c1.metric(
    "可發PI（立即放行）",
    f"{stats['can_send_pi_orders']:,} 張",
    "未發項交期已齊且全免改價",
)
c2.metric(
    "不可發PI（攔截待處理）",
    f"{stats['blocked_pi_orders']:,} 張",
    f"含 {stats['partial_manual_sent_orders']} 張部分已發人工PI",
    delta_color="inverse",
)
c3.metric(
    "已發人工PI（已核銷）",
    f"{stats['manual_sent_orders']:,} 張",
    f"共 {stats['manual_sent_line_items']:,} 筆明細已核銷",
)
c4.metric(
    "已發Auto PI（無須再發）",
    f"{stats['issued_orders']:,} 張",
    f"有效總訂單 {stats['total_orders']:,} 張（{stats['valid_line_items']:,} 筆）",
)

st.subheader("2027 調價與報價效期總覽")
p1, p2, p3, p4 = st.columns(4)
p1.metric("需改新價（無報價單）", f"{stats['reprice_items']:,} 筆", f"涉及 {stats['reprice_orders']} 張訂單", delta_color="inverse")
p2.metric("需延長效期 / 改新價（有報價單）", f"{stats['extend_quote_items']:,} 筆", f"涉及 {stats['extend_quote_orders']} 張訂單", delta_color="inverse")
p3.metric("待回單 / 待查效期", f"{stats['pending_price_items']:,} 筆", f"涉及 {stats['pending_price_orders']} 張訂單", delta_color="off")
p4.metric("已套用新價（免改）", f"{stats['applied_new_price_items']:,} 筆", f"Pricing Date >= {stats['new_price_date']}", delta_color="off")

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
    with st.expander(f"複製「可發PI」訂單號（共 {len(can_send_order_ids)} 張）"):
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

tab_unissued, tab_manual_done, tab_price, tab_all, tab_trigger = st.tabs(
    [
        f"待處理清單（可發 {stats['can_send_pi_orders']} / 不可發 {stats['blocked_pi_orders']}）",
        f"已發人工PI 核銷清單 ({stats['manual_sent_orders']})",
        f"需改新價 / 延長效期 ({stats['reprice_items'] + stats['extend_quote_items']} 筆待辦 / {stats['pending_price_items']} 筆待確認)",
        f"全部訂單彙總 ({stats['total_orders']})",
        f"未發PI 觸發明細 ({stats['missing_deliv_line_items'] + stats['after_stop_line_items']})",
    ]
)

with tab_unissued:
    release_filter = st.radio(
        "放行篩選（是否可發PI）",
        options=["全部待處理", RELEASE_CAN_SEND, RELEASE_BLOCKED],
        horizontal=True,
    )
    df_view = unissued_orders.copy()
    if release_filter != "全部待處理":
        df_view = df_view.loc[df_view["是否可發PI"] == release_filter]
    df_view = filter_dataframe(
        df_view,
        search_kw,
        [order_col, "是否可發PI", "不可發PI原因", "人工PI紀錄比對", "客戶名稱", "PO No.", "訂單調價處置", "風險備註"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_manual_done:
    if manual_sent_orders.empty:
        st.info("目前無全項核銷之已發人工 PI 訂單（或尚未上傳紀錄表）。")
    else:
        df_view = filter_dataframe(
            manual_sent_orders,
            search_kw,
            [order_col, "客戶名稱", "PO No.", "最新人工PI發送日", "風險備註"],
        )
        st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_price:
    price_filter = st.radio(
        "2027 本項調價處置篩選",
        options=["全部需處理與待確認", ACTION_REPRICE, ACTION_EXTEND_OR_REPRICE, ACTION_PENDING, ACTION_APPLIED_NEW],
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
        [order_col, "是否可發PI", "本項人工PI核銷", "Sold-to Name(F)", "PO No.", "Model", "CRM Quotation", "調價規則明細"],
    )
    if df_view.empty:
        st.info("目前無符合條件之明細。")
    else:
        st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_all:
    status_filter = st.radio(
        "是否可發PI 篩選",
        options=["全部", RELEASE_CAN_SEND, RELEASE_BLOCKED, RELEASE_MANUAL_SENT, RELEASE_ALREADY_SENT],
        horizontal=True,
    )
    df_view = order_summary.copy()
    if status_filter != "全部":
        df_view = df_view.loc[df_view["是否可發PI"] == status_filter]
    df_view = filter_dataframe(
        df_view,
        search_kw,
        [order_col, "是否可發PI", "不可發PI原因", "人工PI紀錄比對", "客戶名稱", "PO No.", "訂單調價處置", "風險備註"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_trigger:
    trigger_filter = st.radio(
        "明細類型篩選",
        options=["僅看尚未發送項", "全部觸發項", "僅看缺交期項", "僅看停發日起回覆項"],
        horizontal=True,
    )
    if trigger_filter == "僅看尚未發送項":
        trigger_df = detail_df.loc[
            (detail_df["是否可發PI"].isin([RELEASE_CAN_SEND, RELEASE_BLOCKED]))
            & (detail_df["本項人工PI核銷"] != "已發人工PI")
        ].copy()
    elif trigger_filter == "僅看缺交期項":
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
            "本項人工PI核銷",
            "人工PI發送日期",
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
        [order_col, "是否可發PI", "本項人工PI核銷", "Sold-to Name(F)", "PO No.", "Model", "本項調價處置"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)
