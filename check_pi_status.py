"""SAP Backlog 人工 PI 狀態判斷工具。

判斷規則：
- 以訂單編號（預設 `Sales Doc.`）分組，檢查整張訂單底下的每一個 Line item。
- 全部 Line item 皆有確認交期（預設 `Con Deliv. dat`），且（若啟用停發日規則）所有 Line item 的
  `Response Date` 均早於停止自動發送 PI 起始日（預設 `2026-12-01`，含當日視為已停發）→ 判定為「已發PI」。
- 任一 Line item 缺少確認交期，或任一 Line item 的 `Response Date >= 停發日` → 判定為「未發PI」。
- 自動排除 `Sales Doc.` 為空的 SAP 合計列或空白列。
"""

from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


DEFAULT_ORDER_COL = "Sales Doc."
DEFAULT_DELIV_COL = "Con Deliv. dat"
DEFAULT_RESP_COL = "Response Date"
DEFAULT_ITEM_COL = "Item"
DEFAULT_FIX_COL = "Fix"
DEFAULT_AUTO_PI_STOP_DATE = "2026-12-01"

# 樣式配色定義
FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_UNISSUED = PatternFill("solid", fgColor="FCE4D6")
FILL_ISSUED = PatternFill("solid", fgColor="E2EFDA")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
FONT_HEADER = Font(name="Microsoft JhengHei", size=10, bold=True, color="FFFFFF")
FONT_BODY = Font(name="Microsoft JhengHei", size=10, color="1F1F1F")
FONT_BOLD = Font(name="Microsoft JhengHei", size=10, bold=True, color="1F1F1F")
FONT_TITLE = Font(name="Microsoft JhengHei", size=13, bold=True, color="1F4E78")
THIN_SIDE = Side(style="thin", color="D9D9D9")
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _is_non_empty(value: Any) -> bool:
    """判斷儲存格值是否為有效非空值。"""
    if value is None or pd.isna(value):
        return False
    if isinstance(value, str) and value.strip() == "":
        return False
    return True


def _detect_data_sheet(excel_source: Path | BinaryIO, sheet_name: str | None) -> str:
    """自動偵測包含 Backlog 資料的工作表名稱（支援檔案路徑或記憶體串流）。"""
    if hasattr(excel_source, "seek"):
        excel_source.seek(0)
    wb = openpyxl.load_workbook(excel_source, read_only=True, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                raise ValueError(f"找不到指定工作表：{sheet_name}（可用：{wb.sheetnames}）")
            return sheet_name
        for name in wb.sheetnames:
            ws = wb[name]
            if ws.max_row and ws.max_row > 1:
                return name
        return wb.sheetnames[0]
    finally:
        wb.close()
        if hasattr(excel_source, "seek"):
            excel_source.seek(0)


def _normalize_id(series: pd.Series) -> pd.Series:
    """清理訂單編號或項次字串，移除前後空白並將空白字串轉為缺失值。"""
    cleaned = series.astype("string").str.strip()
    return cleaned.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})


def _join_unique_str(series: pd.Series) -> str:
    """合併同訂單內不重複的字串值（用於 PO No. 等欄位）。"""
    vals = sorted({str(v).strip() for v in series.dropna() if str(v).strip()})
    return ", ".join(vals)


def _join_item_ids(series: pd.Series) -> str:
    """整理並排序 Item 編號清單。"""
    items = [str(v).strip() for v in series.dropna() if str(v).strip()]
    items.sort(key=lambda x: (0, int(x)) if x.isdigit() else (1, x))
    return ", ".join(items)


def _parse_stop_date(stop_date: str | None) -> pd.Timestamp | None:
    """解析停止自動發送 PI 起始日期字串（含當日）。"""
    if not stop_date or not str(stop_date).strip():
        return None
    ts = pd.to_datetime(str(stop_date).strip(), errors="raise")
    return ts.normalize()


def analyze_backlog(
    excel_source: Path | BinaryIO,
    sheet_name: str | None = None,
    order_col: str = DEFAULT_ORDER_COL,
    deliv_col: str = DEFAULT_DELIV_COL,
    resp_col: str = DEFAULT_RESP_COL,
    item_col: str = DEFAULT_ITEM_COL,
    fix_col: str = DEFAULT_FIX_COL,
    auto_pi_stop_date: str | None = DEFAULT_AUTO_PI_STOP_DATE,
    source_name: str | None = None,
) -> dict[str, Any]:
    """讀取 Backlog Excel 並依訂單層級判斷人工 PI 發送狀態。"""
    stop_ts = _parse_stop_date(auto_pi_stop_date)
    stop_date_label = stop_ts.strftime("%Y-%m-%d") if stop_ts is not None else None

    target_sheet = _detect_data_sheet(excel_source, sheet_name)
    if hasattr(excel_source, "seek"):
        excel_source.seek(0)
    raw_df = pd.read_excel(
        excel_source,
        sheet_name=target_sheet,
        dtype={order_col: "string", item_col: "string", "PO No.": "string"},
    )
    resolved_name = (
        source_name
        if source_name
        else (excel_source.name if isinstance(excel_source, Path) else "uploaded.xlsx")
    )

    # 清理欄位名稱前後空白
    raw_df.columns = [str(c).strip() for c in raw_df.columns]

    required_cols = [order_col, deliv_col]
    if stop_ts is not None:
        required_cols.append(resp_col)
    missing_cols = [c for c in required_cols if c not in raw_df.columns]
    if missing_cols:
        raise ValueError(
            f"缺少必要欄位：{missing_cols}。檔案現有欄位：{list(raw_df.columns)}"
        )

    raw_df[order_col] = _normalize_id(raw_df[order_col])
    if item_col in raw_df.columns:
        raw_df[item_col] = _normalize_id(raw_df[item_col])

    # 排除 SAP 合計列或空白訂單列
    excluded_mask = raw_df[order_col].isna()
    excluded_count = int(excluded_mask.sum())
    df = raw_df.loc[~excluded_mask].copy()

    # 判斷每筆 Line item 是否有有效交期
    df["_has_deliv"] = df[deliv_col].apply(_is_non_empty)

    # 判斷每筆 Line item 的 Response Date 是否落於停發日（含當日）之後
    if resp_col in df.columns:
        df["_resp_dt"] = pd.to_datetime(df[resp_col], errors="coerce").dt.normalize()
    else:
        df["_resp_dt"] = pd.NaT

    if stop_ts is not None:
        df["_after_stop"] = df["_resp_dt"].notna() & (df["_resp_dt"] >= stop_ts)
    else:
        df["_after_stop"] = False

    # 檢查 Fix 未鎖定狀態（有交期但 Fix 空白）
    if fix_col in df.columns:
        df["_has_fix"] = df[fix_col].apply(
            lambda v: _is_non_empty(v) and str(v).strip().upper() == "X"
        )
        df["_unfixed_with_deliv"] = df["_has_deliv"] & (~df["_has_fix"])
    else:
        df["_has_fix"] = False
        df["_unfixed_with_deliv"] = False

    # 逐訂單彙總
    order_records: list[dict[str, Any]] = []
    for order_id, grp in df.groupby(order_col, sort=False):
        total_items = int(len(grp))
        with_deliv = int(grp["_has_deliv"].sum())
        without_deliv = total_items - with_deliv
        after_stop_cnt = int(grp["_after_stop"].sum())
        unfixed_cnt = int(grp["_unfixed_with_deliv"].sum())
        max_resp_dt = grp["_resp_dt"].max()
        min_resp_dt = grp["_resp_dt"].min()

        # 判定整張訂單 PI 狀態與細分原因
        if without_deliv > 0:
            pi_status = "未發PI"
            detail_status = "全部無交期" if with_deliv == 0 else "部分有交期"
        elif after_stop_cnt > 0:
            pi_status = "未發PI"
            detail_status = "停發日起回覆(全有交期)"
        else:
            pi_status = "已發PI"
            detail_status = "全部有交期"

        # 偵測實務邊界風險備註
        risk_notes: list[str] = []
        if detail_status == "部分有交期":
            if "Header create date" in grp.columns and "Item create date" in grp.columns:
                missing_grp = grp.loc[~grp["_has_deliv"]]
                later_added = (
                    pd.to_datetime(missing_grp["Item create date"], errors="coerce")
                    > pd.to_datetime(missing_grp["Header create date"], errors="coerce")
                ).any()
                if later_added:
                    risk_notes.append("含事後新增/拆單子項缺交期，建議確認原單是否曾發PI")
        elif detail_status == "停發日起回覆(全有交期)":
            if stop_ts is not None and pd.notna(min_resp_dt) and min_resp_dt < stop_ts:
                risk_notes.append(
                    f"部分項次早於 {stop_date_label} 已回覆、其餘於 {stop_date_label}(含)後才回覆，建議確認原單是否曾發PI"
                )
        if unfixed_cnt > 0:
            risk_notes.append(f"有 {unfixed_cnt} 項已押交期但 Fix 未鎖定")

        missing_items_str = (
            _join_item_ids(grp.loc[~grp["_has_deliv"], item_col]) if item_col in grp.columns else ""
        )
        after_stop_items_str = (
            _join_item_ids(grp.loc[grp["_after_stop"], item_col]) if item_col in grp.columns else ""
        )

        record: dict[str, Any] = {
            order_col: order_id,
            "整張訂單PI狀態": pi_status,
            "判斷分類": detail_status,
            "客戶名稱": grp["Sold-to Name(F)"].dropna().iloc[0]
            if "Sold-to Name(F)" in grp.columns and grp["Sold-to Name(F)"].notna().any()
            else "",
            "PO No.": _join_unique_str(grp["PO No."]) if "PO No." in grp.columns else "",
            "訂單建立日": grp["Header create date"].dropna().iloc[0]
            if "Header create date" in grp.columns and grp["Header create date"].notna().any()
            else pd.NaT,
            "最新回覆日": max_resp_dt,
            "訂單總項數": total_items,
            "有交期項數": with_deliv,
            "缺交期項數": without_deliv,
            "停發日起回覆項數": after_stop_cnt,
            "缺交期Item編號": missing_items_str,
            "停發日起回覆Item編號": after_stop_items_str,
            "訂單總金額": float(pd.to_numeric(grp["Net value"], errors="coerce").sum())
            if "Net value" in grp.columns
            else 0.0,
            "幣別": grp["Curr."].dropna().iloc[0]
            if "Curr." in grp.columns and grp["Curr."].notna().any()
            else "",
            "Fix未鎖定項數": unfixed_cnt,
            "風險備註": "；".join(risk_notes),
        }
        order_records.append(record)

    order_summary = pd.DataFrame(order_records)

    # 排序：未發PI（全部無交期 -> 部分有交期 -> 停發日起回覆）優先，其次已發PI
    sort_rank = {
        "全部無交期": 0,
        "部分有交期": 1,
        "停發日起回覆(全有交期)": 2,
        "全部有交期": 3,
    }
    order_summary["_sort_rank"] = order_summary["判斷分類"].map(sort_rank)
    order_summary = (
        order_summary.sort_values(["_sort_rank", order_col], ascending=[True, True])
        .drop(columns=["_sort_rank"])
        .reset_index(drop=True)
    )

    unissued_orders = order_summary.loc[order_summary["整張訂單PI狀態"] == "未發PI"].copy()
    unfixed_orders = order_summary.loc[order_summary["Fix未鎖定項數"] > 0].copy()

    # 將訂單層級判斷回填到明細表
    merge_cols = [
        order_col,
        "整張訂單PI狀態",
        "判斷分類",
        "訂單總項數",
        "缺交期項數",
        "停發日起回覆項數",
        "Fix未鎖定項數",
    ]
    detail_df = df.merge(order_summary[merge_cols], on=order_col, how="left")
    detail_df["本項有無交期"] = detail_df["_has_deliv"].map({True: "有交期", False: "無交期"})
    detail_df["本項是否停發日起回覆"] = detail_df["_after_stop"].map({True: "是", False: "否"})
    detail_df["Fix鎖定狀態"] = detail_df.apply(
        lambda r: "已鎖定(X)"
        if r["_has_fix"]
        else ("有交期但未鎖定" if r["_has_deliv"] else "無交期"),
        axis=1,
    )
    detail_df = detail_df.drop(columns=["_has_deliv", "_resp_dt", "_after_stop", "_has_fix", "_unfixed_with_deliv"])

    stats = {
        "source_file": resolved_name,
        "sheet_name": target_sheet,
        "auto_pi_stop_date": stop_date_label,
        "excluded_rows": excluded_count,
        "valid_line_items": int(len(detail_df)),
        "total_orders": int(len(order_summary)),
        "issued_orders": int((order_summary["整張訂單PI狀態"] == "已發PI").sum()),
        "unissued_orders": int((order_summary["整張訂單PI狀態"] == "未發PI").sum()),
        "all_missing_orders": int((order_summary["判斷分類"] == "全部無交期").sum()),
        "partial_missing_orders": int((order_summary["判斷分類"] == "部分有交期").sum()),
        "after_stop_date_orders": int((order_summary["判斷分類"] == "停發日起回覆(全有交期)").sum()),
        "issued_line_items": int((detail_df["整張訂單PI狀態"] == "已發PI").sum()),
        "unissued_line_items": int((detail_df["整張訂單PI狀態"] == "未發PI").sum()),
        "missing_deliv_line_items": int((detail_df["本項有無交期"] == "無交期").sum()),
        "after_stop_line_items": int((detail_df["本項是否停發日起回覆"] == "是").sum()),
        "unfixed_orders": int(len(unfixed_orders)),
        "unfixed_line_items": int((detail_df["Fix鎖定狀態"] == "有交期但未鎖定").sum()),
    }

    return {
        "stats": stats,
        "order_summary": order_summary,
        "unissued_orders": unissued_orders,
        "unfixed_orders": unfixed_orders,
        "detail_df": detail_df,
    }


def _write_df_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    df: pd.DataFrame,
    highlight_status_col: str | None = None,
) -> None:
    """將 DataFrame 寫入工作表並套用表頭樣式、自動篩選、日期與數字格式。"""
    headers = list(df.columns)
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL
    ws.row_dimensions[1].height = 24

    status_col_idx = headers.index(highlight_status_col) + 1 if highlight_status_col in headers else None

    for row_idx, row_vals in enumerate(df.itertuples(index=False, name=None), start=2):
        for col_idx, val in enumerate(row_vals, start=1):
            if pd.isna(val):
                cell_val = None
            elif isinstance(val, pd.Timestamp):
                cell_val = val.to_pydatetime()
            else:
                cell_val = val

            cell = ws.cell(row=row_idx, column=col_idx, value=cell_val)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL

            col_name = headers[col_idx - 1]
            if isinstance(cell_val, (int, float)) and col_name in ("Net price", "Net value", "訂單總金額"):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif isinstance(cell_val, int):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif hasattr(cell_val, "strftime"):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if status_col_idx and col_idx == status_col_idx:
                if cell_val == "未發PI":
                    cell.fill = FILL_UNISSUED
                    cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="9C0006")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell_val == "已發PI":
                    cell.fill = FILL_ISSUED
                    cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="274E13")
                    cell.alignment = Alignment(horizontal="center", vertical="center")

    if len(headers) > 0 and ws.max_row >= 1:
        last_col_letter = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A1:{last_col_letter}{ws.max_row}"
    ws.freeze_panes = "A2"

    for col_idx, col_name in enumerate(headers, start=1):
        max_len = len(str(col_name)) * 1.6
        sample_limit = min(ws.max_row, 200)
        for r in range(2, sample_limit + 1):
            v = ws.cell(row=r, column=col_idx).value
            if v is not None:
                s = v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v)
                max_len = max(max_len, len(s) * 1.15)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 10), 42)


def _build_summary_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    stats: dict[str, Any],
    unfixed_orders: pd.DataFrame,
) -> None:
    """建立「統計摘要」工作表。"""
    ws["A1"] = "人工 PI 狀態判斷摘要報告"
    ws["A1"].font = FONT_TITLE
    ws.merge_cells("A1:D1")

    stop_desc = (
        f"且所有 Line item 之 Response Date < {stats['auto_pi_stop_date']}（{stats['auto_pi_stop_date']} 起停止自動發PI）"
        if stats["auto_pi_stop_date"]
        else "（未啟用 Response Date 停發日規則）"
    )
    meta_rows = [
        ("來源檔案", stats["source_file"], "讀取工作表", stats["sheet_name"]),
        ("判斷邏輯", f"整張訂單所有 Line item 皆有 Con Deliv. dat {stop_desc} → 已發PI；否則 → 未發PI", "", ""),
        ("停止自動發PI起日", stats["auto_pi_stop_date"] or "未啟用", "排除非訂單列數", stats["excluded_rows"]),
    ]
    for idx, row in enumerate(meta_rows, start=3):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=idx, column=c_idx, value=val)
            cell.font = FONT_BOLD if c_idx in (1, 3) else FONT_BODY
    ws.merge_cells("B4:D4")

    start_row = 7
    kpi_headers = ["指標分類", "項目", "數量", "說明"]
    for c_idx, h in enumerate(kpi_headers, start=1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_CELL

    kpi_data = [
        ("訂單層級", "有效訂單總數", stats["total_orders"], "獨立 Sales Doc. 總張數"),
        ("訂單層級", "已發PI 訂單數", stats["issued_orders"], "全部有交期且回覆日早於停發日"),
        ("訂單層級", "未發PI 訂單數（合計）", stats["unissued_orders"], "缺交期或停發日(含)起回覆，詳見「未發PI清單」"),
        ("未發PI細分", "  └ 全部無交期", stats["all_missing_orders"], "整張訂單皆尚未回覆交期"),
        ("未發PI細分", "  └ 部分有交期", stats["partial_missing_orders"], "部分 Line item 已押交期、部分缺交期"),
        (
            "未發PI細分",
            "  └ 停發日起回覆(全有交期)",
            stats["after_stop_date_orders"],
            f"全部有交期但含 Response Date >= {stats['auto_pi_stop_date']}" if stats["auto_pi_stop_date"] else "未啟用停發日規則",
        ),
        ("明細層級", "有效 Line item 總筆數", stats["valid_line_items"], "已排除合計列"),
        ("明細層級", "已發PI 訂單明細筆數", stats["issued_line_items"], "所屬訂單判定為已發PI"),
        (
            "明細層級",
            "未發PI 訂單明細筆數",
            stats["unissued_line_items"],
            f"缺交期 {stats['missing_deliv_line_items']} 筆；停發日起回覆 {stats['after_stop_line_items']} 筆",
        ),
        ("風險複核", "Fix 未鎖定訂單數", stats["unfixed_orders"], f"共 {stats['unfixed_line_items']} 筆有交期但 Fix 空白"),
    ]
    for offset, row_data in enumerate(kpi_data, start=1):
        r = start_row + offset
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = FONT_BOLD if "未發PI 訂單數" in row_data[1] or "已發PI 訂單數" in row_data[1] else FONT_BODY
            cell.border = BORDER_CELL
            if c_idx == 3:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            if row_data[1] == "未發PI 訂單數（合計）":
                cell.fill = FILL_UNISSUED
            elif row_data[1] == "已發PI 訂單數":
                cell.fill = FILL_ISSUED
            elif row_data[1] == "Fix 未鎖定訂單數" and stats["unfixed_orders"] > 0:
                cell.fill = FILL_WARN

    if not unfixed_orders.empty:
        note_row = start_row + len(kpi_data) + 3
        ws.cell(row=note_row, column=1, value="複核提醒：有交期但 Fix 尚未勾選 X 的訂單").font = FONT_BOLD
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=4)

        sub_headers = ["Sales Doc.", "整張訂單PI狀態", "Fix未鎖定項數", "備註"]
        for c_idx, h in enumerate(sub_headers, start=1):
            cell = ws.cell(row=note_row + 1, column=c_idx, value=h)
            cell.fill = FILL_SUBHEADER
            cell.font = FONT_BOLD
            cell.border = BORDER_CELL

        for idx, rec in enumerate(unfixed_orders.itertuples(index=False), start=note_row + 2):
            vals = [rec[0], rec[1], rec[15], rec[16]]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row=idx, column=c_idx, value=v)
                cell.font = FONT_BODY
                cell.fill = FILL_WARN
                cell.border = BORDER_CELL

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 56


def build_report_workbook(result: dict[str, Any]) -> openpyxl.Workbook:
    """建立四工作表 Excel 報表物件。"""
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "統計摘要"
    _build_summary_sheet(ws_summary, result["stats"], result["unfixed_orders"])

    ws_unissued = wb.create_sheet("未發PI清單")
    _write_df_to_sheet(ws_unissued, result["unissued_orders"], highlight_status_col="整張訂單PI狀態")

    ws_orders = wb.create_sheet("全部訂單彙總")
    _write_df_to_sheet(ws_orders, result["order_summary"], highlight_status_col="整張訂單PI狀態")

    ws_detail = wb.create_sheet("原始明細_含PI狀態")
    _write_df_to_sheet(ws_detail, result["detail_df"], highlight_status_col="整張訂單PI狀態")
    return wb


def export_report(result: dict[str, Any], output_path: Path) -> None:
    """輸出四工作表 Excel 報表至指定路徑。"""
    wb = build_report_workbook(result)
    wb.save(output_path)


def export_report_bytes(result: dict[str, Any]) -> bytes:
    """輸出四工作表 Excel 報表並回傳位元組內容（供 Streamlit 下載使用）。"""
    wb = build_report_workbook(result)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def find_default_input(base_dir: Path) -> Path:
    """在指定資料夾中自動尋找 Backlog Excel 檔案（排除已產出的結果檔）。"""
    candidates = [
        p
        for p in sorted(base_dir.glob("*.xlsx"), key=lambda x: x.stat().st_mtime, reverse=True)
        if not p.name.startswith("~$") and "_PI判斷結果" not in p.stem
    ]
    if not candidates:
        raise FileNotFoundError(f"在 {base_dir} 找不到可處理的 .xlsx 檔案。")
    return candidates[0]


def main() -> None:
    parser = argparse.ArgumentParser(description="依據 SAP Backlog 報表判斷整張訂單是否已發人工 PI")
    parser.add_argument("input_file", nargs="?", help="Backlog Excel 檔案路徑（省略時自動讀取目前資料夾最新檔案）")
    parser.add_argument("-o", "--output", help="輸出 Excel 檔案路徑（預設為 <原檔名>_PI判斷結果.xlsx）")
    parser.add_argument("--sheet", help="指定工作表名稱（預設自動偵測第一個含資料工作表）")
    parser.add_argument("--order-col", default=DEFAULT_ORDER_COL, help=f"訂單編號欄位名稱（預設：{DEFAULT_ORDER_COL}）")
    parser.add_argument("--deliv-col", default=DEFAULT_DELIV_COL, help=f"交期欄位名稱（預設：{DEFAULT_DELIV_COL}）")
    parser.add_argument("--resp-col", default=DEFAULT_RESP_COL, help=f"回覆日欄位名稱（預設：{DEFAULT_RESP_COL}）")
    parser.add_argument(
        "--stop-date",
        default=DEFAULT_AUTO_PI_STOP_DATE,
        help=f"停止自動發送 PI 起始日（含當日，YYYY-MM-DD；傳入空字串停用，預設：{DEFAULT_AUTO_PI_STOP_DATE}）",
    )
    args = parser.parse_args()

    input_path = Path(args.input_file) if args.input_file else find_default_input(Path.cwd())
    if not input_path.exists():
        raise FileNotFoundError(f"找不到檔案：{input_path}")

    output_path = (
        Path(args.output)
        if args.output
        else input_path.with_name(f"{input_path.stem}_PI判斷結果.xlsx")
    )

    result = analyze_backlog(
        excel_source=input_path,
        sheet_name=args.sheet,
        order_col=args.order_col,
        deliv_col=args.deliv_col,
        resp_col=args.resp_col,
        auto_pi_stop_date=args.stop_date or None,
    )
    export_report(result, output_path)

    s = result["stats"]
    print(f"來源檔案：{s['source_file']}（工作表：{s['sheet_name']}）")
    print(f"停止自動發PI起日：{s['auto_pi_stop_date'] or '未啟用'} ｜ 排除非訂單列：{s['excluded_rows']} 筆")
    print(f"有效訂單總數：{s['total_orders']} 張（{s['valid_line_items']} 筆 Line item）")
    print(f"  - 已發PI：{s['issued_orders']} 張（{s['issued_line_items']} 筆明細）")
    print(
        f"  - 未發PI：{s['unissued_orders']} 張（{s['unissued_line_items']} 筆明細；"
        f"全部無交期 {s['all_missing_orders']} 張、部分有交期 {s['partial_missing_orders']} 張、"
        f"停發日起回覆 {s['after_stop_date_orders']} 張）"
    )
    print(f"  - 複核提醒（有交期但 Fix 未鎖定）：{s['unfixed_orders']} 張（{s['unfixed_line_items']} 筆明細）")
    print(f"結果已輸出：{output_path}")


if __name__ == "__main__":
    main()
