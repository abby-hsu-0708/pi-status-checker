"""SAP Backlog 人工 PI 狀態判斷 Streamlit 網頁應用。"""

from __future__ import annotations

from datetime import date
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from check_pi_status import (
    DEFAULT_AUTO_PI_STOP_DATE,
    DEFAULT_DELIV_COL,
    DEFAULT_FIX_COL,
    DEFAULT_ITEM_COL,
    DEFAULT_ORDER_COL,
    DEFAULT_RESP_COL,
    analyze_backlog,
    export_report_bytes,
)

st.set_page_config(
    page_title="人工 PI 狀態判斷工具",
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


st.title("人工 PI 狀態判斷工具")

with st.sidebar:
    st.header("停發自動 PI 規則")
    enable_stop_date = st.checkbox("啟用 Response Date 停發日判斷", value=True)
    default_stop = date.fromisoformat(DEFAULT_AUTO_PI_STOP_DATE)
    stop_date_val = st.date_input(
        "停止自動發送 PI 起始日（含當日）",
        value=default_stop,
        disabled=not enable_stop_date,
        help="凡訂單任一 Line item 的 Response Date 落在此日期（含當日）之後，即自動判定為「未發PI」。",
    )
    auto_pi_stop_date = stop_date_val.isoformat() if enable_stop_date else None

    st.divider()
    st.header("欄位設定")
    st.caption("預設對應標準 SAP Backlog 報表，若欄位名稱不同可於此調整。")
    order_col = st.text_input("訂單編號欄位", value=DEFAULT_ORDER_COL).strip()
    deliv_col = st.text_input("確認交期欄位", value=DEFAULT_DELIV_COL).strip()
    resp_col = st.text_input("回覆日欄位", value=DEFAULT_RESP_COL).strip()
    item_col = st.text_input("項次欄位", value=DEFAULT_ITEM_COL).strip()
    fix_col = st.text_input("鎖定標記欄位", value=DEFAULT_FIX_COL).strip()
    sheet_name = st.text_input("指定工作表名稱（留空自動偵測）", value="").strip()

if auto_pi_stop_date:
    st.caption(
        f"判斷邏輯：同一張訂單（{order_col}）所有 Line item 皆有確認交期（{deliv_col}），"
        f"且所有 {resp_col} 早於 {auto_pi_stop_date} →「已發PI」；"
        f"任一項缺交期或 {resp_col} >= {auto_pi_stop_date}（含當日）→「未發PI」。自動排除合計列。"
    )
else:
    st.caption(
        f"判斷邏輯：同一張訂單（{order_col}）所有 Line item 皆有確認交期（{deliv_col}）→「已發PI」；"
        "任一項缺交期 →「未發PI」。自動排除合計列。"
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
    with st.spinner("正在解析 Excel 並計算各訂單 PI 狀態..."):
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
        )
except Exception as exc:
    st.error(f"檔案解析失敗：{exc}")
    st.stop()

stats = result["stats"]
order_summary: pd.DataFrame = result["order_summary"]
unissued_orders: pd.DataFrame = result["unissued_orders"]
unfixed_orders: pd.DataFrame = result["unfixed_orders"]
detail_df: pd.DataFrame = result["detail_df"]

st.caption(
    f"來源檔案：{stats['source_file']} ｜ 工作表：{stats['sheet_name']} ｜ "
    f"停止自動發PI起日：{stats['auto_pi_stop_date'] or '未啟用'} ｜ "
    f"已排除非訂單列（合計列/空白）：{stats['excluded_rows']} 筆"
)

col1, col2, col3, col4 = st.columns(4)
col1.metric("有效訂單總數", f"{stats['total_orders']:,}", f"{stats['valid_line_items']:,} 筆 Line item")
col2.metric("已發PI 訂單數", f"{stats['issued_orders']:,}", f"{stats['issued_line_items']:,} 筆明細")
col3.metric(
    "未發PI 訂單數（待處理）",
    f"{stats['unissued_orders']:,}",
    f"全無 {stats['all_missing_orders']} / 部分 {stats['partial_missing_orders']} / 停發日起 {stats['after_stop_date_orders']}",
    delta_color="inverse",
)
col4.metric(
    "Fix 未鎖定複核",
    f"{stats['unfixed_orders']:,}",
    f"{stats['unfixed_line_items']} 筆有交期但 Fix 空白",
    delta_color="off",
)

action_left, action_right = st.columns([2, 3])
with action_left:
    output_filename = f"{Path(uploaded_file.name).stem}_PI判斷結果.xlsx"
    st.download_button(
        label="下載完整判斷報表（4 工作表 .xlsx）",
        data=report_bytes,
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

with action_right:
    with st.expander(f"一鍵複製未發PI 訂單號（共 {stats['unissued_orders']} 張，可直接貼至 SAP）"):
        if unissued_orders.empty:
            st.write("目前無未發PI 訂單。")
        else:
            st.code("\n".join(unissued_orders[order_col].astype(str).tolist()), language="text")

search_kw = st.text_input(
    "搜尋訂單號 / 客戶名稱 / PO No. / 備註",
    placeholder="輸入關鍵字即時篩選下方表格...",
)

tab_unissued, tab_all, tab_unfixed, tab_trigger = st.tabs(
    [
        f"未發PI 清單 ({stats['unissued_orders']})",
        f"全部訂單彙總 ({stats['total_orders']})",
        f"Fix 未鎖定複核 ({stats['unfixed_orders']})",
        f"未發PI 觸發明細 ({stats['missing_deliv_line_items'] + stats['after_stop_line_items']})",
    ]
)

with tab_unissued:
    detail_filter = st.radio(
        "判斷分類篩選",
        options=["全部", "全部無交期", "部分有交期", "停發日起回覆(全有交期)"],
        horizontal=True,
    )
    df_view = unissued_orders.copy()
    if detail_filter != "全部":
        df_view = df_view.loc[df_view["判斷分類"] == detail_filter]
    df_view = filter_dataframe(df_view, search_kw, [order_col, "客戶名稱", "PO No.", "風險備註"])
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)

with tab_all:
    status_filter = st.radio(
        "PI 狀態篩選",
        options=["全部", "未發PI", "已發PI"],
        horizontal=True,
    )
    df_view = order_summary.copy()
    if status_filter != "全部":
        df_view = df_view.loc[df_view["整張訂單PI狀態"] == status_filter]
    df_view = filter_dataframe(df_view, search_kw, [order_col, "客戶名稱", "PO No.", "風險備註"])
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
            "Sold-to Name(F)",
            "PO No.",
            "Model",
            "Order Quantity",
            "Net value",
            "Curr.",
            deliv_col,
            resp_col,
            "Header create date",
            "Item create date",
            "判斷分類",
        ]
        if c in trigger_df.columns
    ]
    df_view = filter_dataframe(
        trigger_df[preferred_cols],
        search_kw,
        [order_col, "Sold-to Name(F)", "PO No.", "Model"],
    )
    st.dataframe(format_date_columns(df_view), width="stretch", hide_index=True)
