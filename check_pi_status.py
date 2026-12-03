"""SAP Backlog 人工 PI 狀態與 2027 調價／報價效期判斷工具。

一、 人工 PI 判斷規則（訂單層級）：
- 以訂單編號（預設 `Sales Doc.`）分組，檢查整張訂單底下的每一個 Line item。
- 全部 Line item 皆有確認交期（預設 `Con Deliv. dat`），且（若啟用停發日規則）所有 Line item 的
  `Response Date` 均早於停止自動發送 PI 起始日（預設 `2026-12-01`，含當日視為已停發）→ 判定為「已發PI」。
- 任一 Line item 缺少確認交期，或任一 Line item 的 `Response Date >= 停發日` → 判定為「未發PI」。

二、 2027 改新價與報價效期延長判斷規則（Line item 層級，並彙總至訂單層級）：
- 規則公告／生效日（無論 MAT 或 MEU 區域，一律統一自 `2026-12-01` 起執行）。
- 生效日前入單（`Header create date < 2026-12-01`）：無論有無報價單，一律維持舊價（免改價）。
- 生效日起入單且「有有效報價單」（`CRM Quotation` 開頭為 `20` 且長度 14 碼）：
  * `Quotation Valid to >= 2027-03-01`：維持報價價（免改價）。
  * `Quotation Valid to <= 2027-02-28` 且交期超期（`Need by date > 2027-06-30` 或 `Con Deliv. dat > 2027-06-30`）：
    - 若 `Pricing Date >= 2027-02-01`：免改價（已套用新價）。
    - 否則：需延長報價效期 / 改新價（延長至 >= 2027-03-01 或改新價）。
  * `Quotation Valid to <= 2027-02-28` 且尚未回單（`Con Deliv. dat` 空白且 `Need by date <= 2027-06-30`）：待回單 / 待查效期。
  * `Quotation Valid to <= 2027-02-28` 且雙交期皆 `<= 2027-06-30`：維持報價價（免改價）。
  * 查無 `Quotation Valid to`：交期超期或未回單 → 待回單 / 待查效期；否則維持報價價。
- 生效日起入單且「無報價單」：
  * 符合舊價規則（入單日 `< 2027-02-01` 且雙交期皆 `<= 2027-06-30`）：維持現價（免改價）。
  * 過渡期尚未回單（入單日 `< 2027-02-01`、`Need by date <= 2027-06-30` 且 `Con Deliv. dat` 空白）：待回單 / 待查效期。
  * 不符合舊價規則（入單日 `>= 2027-02-01` 或任一交期 `> 2027-06-30`）：
    - 若 `Pricing Date >= 2027-02-01`：免改價（已套用新價）。
    - 否則（`Pricing Date` 空白或 `< 2027-02-01`）：需改新價。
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
DEFAULT_DC_COL = "DC"
DEFAULT_ORDER_DATE_COL = "Header create date"
DEFAULT_PRICING_DATE_COL = "Pricing Date"
DEFAULT_NEED_DATE_COL = "Need by date"
DEFAULT_QUOTE_NO_COL = "CRM Quotation"
DEFAULT_QUOTE_VALID_COL = "Quotation Valid to"

DEFAULT_AUTO_PI_STOP_DATE = "2026-12-01"
DEFAULT_EFFECTIVE_DATE = "2026-12-01"
DEFAULT_NEW_PRICE_DATE = "2027-02-01"
DEFAULT_CUTOFF_SHIP_DATE = "2027-06-30"
DEFAULT_QUOTE_SAFE_DATE = "2027-03-01"

# 調價處置類別常數
ACTION_REPRICE = "需改新價"
ACTION_EXTEND_OR_REPRICE = "需延長報價效期 / 改新價"
ACTION_PENDING = "待回單 / 待查效期"
ACTION_APPLIED_NEW = "免改價（已套用新價）"
ACTION_KEEP_OLD = "免改價（維持舊價 / 報價價）"

# PI 放行狀態常數
RELEASE_CAN_SEND = "可發PI"
RELEASE_BLOCKED = "不可發PI"
RELEASE_ALREADY_SENT = "已發PI（無須再發）"

# 樣式配色定義
FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_UNISSUED = PatternFill("solid", fgColor="FCE4D6")
FILL_ISSUED = PatternFill("solid", fgColor="E2EFDA")
FILL_CAN_SEND = PatternFill("solid", fgColor="DDEBF7")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
FILL_EXTEND = PatternFill("solid", fgColor="EAD1DC")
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
    cleaned = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return cleaned.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "<NA>": pd.NA})


def _join_unique_str(series: pd.Series) -> str:
    """合併同訂單內不重複的字串值（用於 PO No. 等欄位）。"""
    vals = sorted({str(v).strip() for v in series.dropna() if str(v).strip()})
    return ", ".join(vals)


def _join_item_ids(series: pd.Series) -> str:
    """整理並排序 Item 編號清單。"""
    items = [str(v).strip() for v in series.dropna() if str(v).strip()]
    items.sort(key=lambda x: (0, int(x)) if x.isdigit() else (1, x))
    return ", ".join(items)


def _parse_optional_date(date_val: str | None) -> pd.Timestamp | None:
    """解析日期字串（YYYY-MM-DD）為正規化 Timestamp。"""
    if not date_val or not str(date_val).strip():
        return None
    return pd.to_datetime(str(date_val).strip(), errors="raise").normalize()


def _map_rbu(dc_val: Any) -> str:
    """將 SAP DC 代碼對映為區域代稱（11=MAT, 14=MEU, 12=MCN, 13=MUS）。"""
    if not _is_non_empty(dc_val):
        return "MAT"
    code = str(dc_val).strip().removesuffix(".0")
    return {"11": "MAT", "12": "MCN", "13": "MUS", "14": "MEU"}.get(code, code)


def _is_valid_quotation(quote_val: Any) -> bool:
    """判斷是否為有效 CRM 報價單號（開頭為 20 且長度為 14 碼）。"""
    if not _is_non_empty(quote_val):
        return False
    s = str(quote_val).strip().removesuffix(".0")
    return len(s) == 14 and s.startswith("20")


def _evaluate_line_price_rule(
    order_dt: pd.Timestamp | Any,
    pricing_dt: pd.Timestamp | Any,
    need_dt: pd.Timestamp | Any,
    confirm_dt: pd.Timestamp | Any,
    has_quotation: bool,
    quote_valid_dt: pd.Timestamp | Any,
    eff_ts: pd.Timestamp,
    new_price_ts: pd.Timestamp,
    cutoff_ship_ts: pd.Timestamp,
    quote_safe_ts: pd.Timestamp,
) -> tuple[str, str]:
    """依 2027 價格調整與報價效期規則判定單筆 Line item 的處置與規則說明。

    無論 MAT 或 MEU，規則公告／生效日一律統一使用 `eff_ts`（預設 2026-12-01）。
    回傳：(調價處置, 調價規則明細)
    """
    eff_str = eff_ts.strftime("%Y/%m/%d")
    new_price_str = new_price_ts.strftime("%Y/%m/%d")
    cutoff_str = cutoff_ship_ts.strftime("%Y/%m/%d")
    safe_str = quote_safe_ts.strftime("%Y/%m/%d")

    has_order_dt = pd.notna(order_dt)
    has_pricing_dt = pd.notna(pricing_dt)
    has_need_dt = pd.notna(need_dt)
    has_confirm_dt = pd.notna(confirm_dt)
    has_quote_valid = pd.notna(quote_valid_dt)

    has_applied_new_price = has_pricing_dt and pricing_dt >= new_price_ts
    is_ship_overdue = (has_need_dt and need_dt > cutoff_ship_ts) or (
        has_confirm_dt and confirm_dt > cutoff_ship_ts
    )
    is_pending_confirm = (not is_ship_overdue) and (not has_confirm_dt)

    # 0. 生效日前入單（無論 MAT / MEU，一律 < eff_ts）：維持舊價
    if has_order_dt and order_dt < eff_ts:
        return ACTION_KEEP_OLD, f"0. {eff_str} 前入單（維持舊價）"

    # B. 生效日起入單且「有有效報價單」
    if has_quotation:
        if has_quote_valid and quote_valid_dt >= quote_safe_ts:
            return ACTION_KEEP_OLD, f"B-1. 有報價單｜效期 >= {safe_str}（維持報價價）"
        if has_quote_valid and quote_valid_dt < quote_safe_ts:
            if is_ship_overdue:
                if has_applied_new_price:
                    return ACTION_APPLIED_NEW, f"B-2p. 有報價單｜已套用新價（Pricing Date >= {new_price_str}）"
                return (
                    ACTION_EXTEND_OR_REPRICE,
                    f"B-2. 有報價單｜效期 < {safe_str} 且交期 > {cutoff_str}（需延長效期至 >= {safe_str} 或改新價）",
                )
            if is_pending_confirm:
                return ACTION_PENDING, f"B-2w. 有報價單｜效期 < {safe_str} 尚未回單（待確認交期）"
            return ACTION_KEEP_OLD, f"B-1b. 有報價單｜效期 < {safe_str} 且交期 <= {cutoff_str}（維持報價價）"
        # 有報價單但查無效期
        if is_ship_overdue:
            if has_applied_new_price:
                return ACTION_APPLIED_NEW, f"B-3p. 有報價單｜已套用新價（Pricing Date >= {new_price_str}）"
            return ACTION_PENDING, f"B-3. 有報價單｜查無效期且交期 > {cutoff_str}（待確認效期）"
        if is_pending_confirm:
            return ACTION_PENDING, "B-3w. 有報價單｜查無效期且尚未回單（待確認交期與效期）"
        return ACTION_KEEP_OLD, f"B-1c. 有報價單｜交期 <= {cutoff_str}（維持報價價）"

    # A. 生效日起入單且「無報價單」
    is_new_price_order = has_order_dt and order_dt >= new_price_ts
    if is_new_price_order or is_ship_overdue:
        if has_applied_new_price:
            return ACTION_APPLIED_NEW, f"A-4. 無報價單｜已套用新價（Pricing Date >= {new_price_str}）"
        if is_new_price_order:
            return ACTION_REPRICE, f"A-3. 無報價單｜{new_price_str} 起入單且 Pricing Date < {new_price_str}（需改新價）"
        return ACTION_REPRICE, f"A-2. 無報價單｜過渡期交期 > {cutoff_str} 且 Pricing Date < {new_price_str}（需改新價）"

    if is_pending_confirm:
        return ACTION_PENDING, "A-2w. 無報價單｜過渡期尚未回單（待確認交期）"
    return ACTION_KEEP_OLD, f"A-1. 無報價單｜過渡期交期 <= {cutoff_str}（維持現價）"


def analyze_backlog(
    excel_source: Path | BinaryIO,
    sheet_name: str | None = None,
    order_col: str = DEFAULT_ORDER_COL,
    deliv_col: str = DEFAULT_DELIV_COL,
    resp_col: str = DEFAULT_RESP_COL,
    item_col: str = DEFAULT_ITEM_COL,
    fix_col: str = DEFAULT_FIX_COL,
    auto_pi_stop_date: str | None = DEFAULT_AUTO_PI_STOP_DATE,
    effective_date: str = DEFAULT_EFFECTIVE_DATE,
    new_price_date: str = DEFAULT_NEW_PRICE_DATE,
    cutoff_ship_date: str = DEFAULT_CUTOFF_SHIP_DATE,
    quote_safe_date: str = DEFAULT_QUOTE_SAFE_DATE,
    source_name: str | None = None,
) -> dict[str, Any]:
    """讀取 Backlog Excel 並同時計算人工 PI 狀態與 2027 調價／報價效期判斷。"""
    stop_ts = _parse_optional_date(auto_pi_stop_date)
    stop_date_label = stop_ts.strftime("%Y-%m-%d") if stop_ts is not None else None
    eff_ts = _parse_optional_date(effective_date) or pd.Timestamp(DEFAULT_EFFECTIVE_DATE)
    new_price_ts = _parse_optional_date(new_price_date) or pd.Timestamp(DEFAULT_NEW_PRICE_DATE)
    cutoff_ship_ts = _parse_optional_date(cutoff_ship_date) or pd.Timestamp(DEFAULT_CUTOFF_SHIP_DATE)
    quote_safe_ts = _parse_optional_date(quote_safe_date) or pd.Timestamp(DEFAULT_QUOTE_SAFE_DATE)

    target_sheet = _detect_data_sheet(excel_source, sheet_name)
    if hasattr(excel_source, "seek"):
        excel_source.seek(0)
    raw_df = pd.read_excel(
        excel_source,
        sheet_name=target_sheet,
        dtype={
            order_col: "string",
            item_col: "string",
            "PO No.": "string",
            DEFAULT_DC_COL: "string",
            DEFAULT_QUOTE_NO_COL: "string",
        },
    )
    resolved_name = (
        source_name
        if source_name
        else (excel_source.name if isinstance(excel_source, Path) else "uploaded.xlsx")
    )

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
    if DEFAULT_QUOTE_NO_COL in raw_df.columns:
        raw_df[DEFAULT_QUOTE_NO_COL] = _normalize_id(raw_df[DEFAULT_QUOTE_NO_COL])

    # 排除 SAP 合計列或空白訂單列
    excluded_mask = raw_df[order_col].isna()
    excluded_count = int(excluded_mask.sum())
    df = raw_df.loc[~excluded_mask].copy()

    # --- 1. 人工 PI 基礎欄位 ---
    df["_has_deliv"] = df[deliv_col].apply(_is_non_empty)
    df["_confirm_dt"] = pd.to_datetime(df[deliv_col], errors="coerce").dt.normalize()
    df["_resp_dt"] = (
        pd.to_datetime(df[resp_col], errors="coerce").dt.normalize()
        if resp_col in df.columns
        else pd.NaT
    )
    df["_after_stop"] = (
        df["_resp_dt"].notna() & (df["_resp_dt"] >= stop_ts) if stop_ts is not None else False
    )
    if fix_col in df.columns:
        df["_has_fix"] = df[fix_col].apply(
            lambda v: _is_non_empty(v) and str(v).strip().upper() == "X"
        )
        df["_unfixed_with_deliv"] = df["_has_deliv"] & (~df["_has_fix"])
    else:
        df["_has_fix"] = False
        df["_unfixed_with_deliv"] = False

    # --- 2. 2027 改價與報價效期欄位（Line item 層級）---
    df["_rbu"] = (
        df[DEFAULT_DC_COL].apply(_map_rbu) if DEFAULT_DC_COL in df.columns else "MAT"
    )
    df["_order_dt"] = (
        pd.to_datetime(df[DEFAULT_ORDER_DATE_COL], errors="coerce").dt.normalize()
        if DEFAULT_ORDER_DATE_COL in df.columns
        else pd.NaT
    )
    df["_pricing_dt"] = (
        pd.to_datetime(df[DEFAULT_PRICING_DATE_COL], errors="coerce").dt.normalize()
        if DEFAULT_PRICING_DATE_COL in df.columns
        else pd.NaT
    )
    df["_need_dt"] = (
        pd.to_datetime(df[DEFAULT_NEED_DATE_COL], errors="coerce").dt.normalize()
        if DEFAULT_NEED_DATE_COL in df.columns
        else pd.NaT
    )
    df["_has_quote"] = (
        df[DEFAULT_QUOTE_NO_COL].apply(_is_valid_quotation)
        if DEFAULT_QUOTE_NO_COL in df.columns
        else False
    )
    df["_quote_valid_dt"] = (
        pd.to_datetime(df[DEFAULT_QUOTE_VALID_COL], errors="coerce").dt.normalize()
        if DEFAULT_QUOTE_VALID_COL in df.columns
        else pd.NaT
    )

    price_results = [
        _evaluate_line_price_rule(
            order_dt=order_dt,
            pricing_dt=pricing_dt,
            need_dt=need_dt,
            confirm_dt=confirm_dt,
            has_quotation=bool(has_quote),
            quote_valid_dt=quote_valid_dt,
            eff_ts=eff_ts,
            new_price_ts=new_price_ts,
            cutoff_ship_ts=cutoff_ship_ts,
            quote_safe_ts=quote_safe_ts,
        )
        for order_dt, pricing_dt, need_dt, confirm_dt, has_quote, quote_valid_dt in df[
            ["_order_dt", "_pricing_dt", "_need_dt", "_confirm_dt", "_has_quote", "_quote_valid_dt"]
        ].itertuples(index=False, name=None)
    ]
    df["本項調價處置"] = [r[0] for r in price_results]
    df["調價規則明細"] = [r[1] for r in price_results]
    df["是否專案報價"] = df["_has_quote"].map({True: "有報價單", False: "無報價單"})
    df["區域(RBU)"] = df["_rbu"]

    # --- 3. 逐訂單彙總 ---
    order_records: list[dict[str, Any]] = []
    for order_id, grp in df.groupby(order_col, sort=False):
        total_items = int(len(grp))
        with_deliv = int(grp["_has_deliv"].sum())
        without_deliv = total_items - with_deliv
        after_stop_cnt = int(grp["_after_stop"].sum())
        unfixed_cnt = int(grp["_unfixed_with_deliv"].sum())
        max_resp_dt = grp["_resp_dt"].max()
        min_resp_dt = grp["_resp_dt"].min()

        # 訂單 PI 狀態
        if without_deliv > 0:
            pi_status = "未發PI"
            detail_status = "全部無交期" if with_deliv == 0 else "部分有交期"
        elif after_stop_cnt > 0:
            pi_status = "未發PI"
            detail_status = "停發日起回覆(全有交期)"
        else:
            pi_status = "已發PI"
            detail_status = "全部有交期"

        # 訂單 2027 調價處置彙總
        reprice_cnt = int((grp["本項調價處置"] == ACTION_REPRICE).sum())
        extend_cnt = int((grp["本項調價處置"] == ACTION_EXTEND_OR_REPRICE).sum())
        pending_price_cnt = int((grp["本項調價處置"] == ACTION_PENDING).sum())
        applied_new_cnt = int((grp["本項調價處置"] == ACTION_APPLIED_NEW).sum())

        if reprice_cnt > 0 and extend_cnt > 0:
            order_price_action = "需改新價 + 需延長效期"
        elif reprice_cnt > 0:
            order_price_action = ACTION_REPRICE
        elif extend_cnt > 0:
            order_price_action = ACTION_EXTEND_OR_REPRICE
        elif pending_price_cnt > 0:
            order_price_action = ACTION_PENDING
        elif applied_new_cnt > 0:
            order_price_action = ACTION_APPLIED_NEW
        else:
            order_price_action = ACTION_KEEP_OLD

        # 是否可發PI 放行判斷（明確區分：可發PI / 不可發PI / 已發PI（無須再發））
        block_reasons: list[str] = []
        if pi_status == "已發PI":
            can_send_pi = RELEASE_ALREADY_SENT
            block_reason_str = ""
        else:
            if without_deliv > 0:
                block_reasons.append(f"缺交期 {without_deliv} 項")
            if reprice_cnt > 0:
                block_reasons.append(f"需改新價 {reprice_cnt} 項")
            if extend_cnt > 0:
                block_reasons.append(f"需延長報價效期 {extend_cnt} 項")
            if pending_price_cnt > 0 and without_deliv == 0:
                block_reasons.append(f"待查報價效期 {pending_price_cnt} 項")
            if block_reasons:
                can_send_pi = RELEASE_BLOCKED
                block_reason_str = "；".join(block_reasons)
            else:
                can_send_pi = RELEASE_CAN_SEND
                block_reason_str = ""

        # 風險備註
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
        if reprice_cnt > 0 or extend_cnt > 0:
            risk_notes.append(f"含改價/延長效期項目（改新價 {reprice_cnt}、延長效期 {extend_cnt}）")

        missing_items_str = (
            _join_item_ids(grp.loc[~grp["_has_deliv"], item_col]) if item_col in grp.columns else ""
        )
        after_stop_items_str = (
            _join_item_ids(grp.loc[grp["_after_stop"], item_col]) if item_col in grp.columns else ""
        )
        price_action_items_str = (
            _join_item_ids(
                grp.loc[grp["本項調價處置"].isin([ACTION_REPRICE, ACTION_EXTEND_OR_REPRICE]), item_col]
            )
            if item_col in grp.columns
            else ""
        )

        record: dict[str, Any] = {
            order_col: order_id,
            "是否可發PI": can_send_pi,
            "不可發PI原因": block_reason_str,
            "整張訂單PI狀態": pi_status,
            "PI判斷分類": detail_status,
            "訂單調價處置": order_price_action,
            "區域(RBU)": grp["_rbu"].iloc[0],
            "客戶名稱": grp["Sold-to Name(F)"].dropna().iloc[0]
            if "Sold-to Name(F)" in grp.columns and grp["Sold-to Name(F)"].notna().any()
            else "",
            "PO No.": _join_unique_str(grp["PO No."]) if "PO No." in grp.columns else "",
            "訂單建立日": grp["_order_dt"].dropna().iloc[0] if grp["_order_dt"].notna().any() else pd.NaT,
            "最新回覆日": max_resp_dt,
            "訂單總項數": total_items,
            "有交期項數": with_deliv,
            "缺交期項數": without_deliv,
            "停發日起回覆項數": after_stop_cnt,
            "需改新價項數": reprice_cnt,
            "需延長效期項數": extend_cnt,
            "待回單/查效期項數": pending_price_cnt,
            "已套用新價項數": applied_new_cnt,
            "缺交期Item編號": missing_items_str,
            "停發日起回覆Item編號": after_stop_items_str,
            "需改價/延長效期Item": price_action_items_str,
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

    # 排序：可發PI（立即放行）最優先 -> 不可發PI（先交期已齊需改價，再缺交期）-> 已發PI（無須再發）
    release_rank = {
        RELEASE_CAN_SEND: 0,
        RELEASE_BLOCKED: 1,
        RELEASE_ALREADY_SENT: 2,
    }
    detail_rank = {
        "停發日起回覆(全有交期)": 0,
        "部分有交期": 1,
        "全部無交期": 2,
        "全部有交期": 3,
    }
    order_summary["_rrank"] = order_summary["是否可發PI"].map(release_rank)
    order_summary["_drank"] = order_summary["PI判斷分類"].map(detail_rank)
    order_summary = (
        order_summary.sort_values(["_rrank", "_drank", order_col], ascending=[True, True, True])
        .drop(columns=["_rrank", "_drank"])
        .reset_index(drop=True)
    )

    unissued_orders = order_summary.loc[order_summary["整張訂單PI狀態"] == "未發PI"].copy()
    unfixed_orders = order_summary.loc[order_summary["Fix未鎖定項數"] > 0].copy()

    # 將訂單層級判斷回填到明細表
    merge_cols = [
        order_col,
        "是否可發PI",
        "不可發PI原因",
        "整張訂單PI狀態",
        "PI判斷分類",
        "訂單調價處置",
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
    helper_cols = [
        "_has_deliv", "_confirm_dt", "_resp_dt", "_after_stop", "_has_fix",
        "_unfixed_with_deliv", "_rbu", "_order_dt", "_pricing_dt", "_need_dt",
        "_has_quote", "_quote_valid_dt",
    ]
    detail_df = detail_df.drop(columns=helper_cols)

    # 需改新價 / 延長效期 / 待回單查效期明細清單（專表）
    action_rank = {
        ACTION_REPRICE: 0,
        ACTION_EXTEND_OR_REPRICE: 1,
        ACTION_PENDING: 2,
        ACTION_APPLIED_NEW: 3,
        ACTION_KEEP_OLD: 4,
    }
    price_action_cols = [
        c
        for c in [
            "是否可發PI",
            "不可發PI原因",
            "本項調價處置",
            "調價規則明細",
            "整張訂單PI狀態",
            "區域(RBU)",
            order_col,
            item_col,
            "Sold-to Name(F)",
            "PO No.",
            "Model",
            "Order Quantity",
            "Net value",
            "Curr.",
            "是否專案報價",
            DEFAULT_QUOTE_NO_COL,
            DEFAULT_QUOTE_VALID_COL,
            DEFAULT_ORDER_DATE_COL,
            DEFAULT_PRICING_DATE_COL,
            DEFAULT_NEED_DATE_COL,
            deliv_col,
            resp_col,
        ]
        if c in detail_df.columns
    ]
    price_action_df = detail_df.loc[
        detail_df["本項調價處置"].isin([ACTION_REPRICE, ACTION_EXTEND_OR_REPRICE, ACTION_PENDING])
    ][price_action_cols].copy()
    price_action_df["_arank"] = price_action_df["本項調價處置"].map(action_rank)
    price_action_df = (
        price_action_df.sort_values(["_arank", order_col], ascending=[True, True])
        .drop(columns=["_arank"])
        .reset_index(drop=True)
    )

    stats = {
        "source_file": resolved_name,
        "sheet_name": target_sheet,
        "auto_pi_stop_date": stop_date_label,
        "effective_date": eff_ts.strftime("%Y-%m-%d"),
        "new_price_date": new_price_ts.strftime("%Y-%m-%d"),
        "cutoff_ship_date": cutoff_ship_ts.strftime("%Y-%m-%d"),
        "quote_safe_date": quote_safe_ts.strftime("%Y-%m-%d"),
        "excluded_rows": excluded_count,
        "valid_line_items": int(len(detail_df)),
        "total_orders": int(len(order_summary)),
        "can_send_pi_orders": int((order_summary["是否可發PI"] == RELEASE_CAN_SEND).sum()),
        "blocked_pi_orders": int((order_summary["是否可發PI"] == RELEASE_BLOCKED).sum()),
        "issued_orders": int((order_summary["整張訂單PI狀態"] == "已發PI").sum()),
        "unissued_orders": int((order_summary["整張訂單PI狀態"] == "未發PI").sum()),
        "all_missing_orders": int((order_summary["PI判斷分類"] == "全部無交期").sum()),
        "partial_missing_orders": int((order_summary["PI判斷分類"] == "部分有交期").sum()),
        "after_stop_date_orders": int((order_summary["PI判斷分類"] == "停發日起回覆(全有交期)").sum()),
        "issued_line_items": int((detail_df["整張訂單PI狀態"] == "已發PI").sum()),
        "unissued_line_items": int((detail_df["整張訂單PI狀態"] == "未發PI").sum()),
        "missing_deliv_line_items": int((detail_df["本項有無交期"] == "無交期").sum()),
        "after_stop_line_items": int((detail_df["本項是否停發日起回覆"] == "是").sum()),
        "unfixed_orders": int(len(unfixed_orders)),
        "unfixed_line_items": int((detail_df["Fix鎖定狀態"] == "有交期但未鎖定").sum()),
        # 2027 調價與效期統計（Line item & 訂單層級）
        "reprice_items": int((detail_df["本項調價處置"] == ACTION_REPRICE).sum()),
        "extend_quote_items": int((detail_df["本項調價處置"] == ACTION_EXTEND_OR_REPRICE).sum()),
        "pending_price_items": int((detail_df["本項調價處置"] == ACTION_PENDING).sum()),
        "applied_new_price_items": int((detail_df["本項調價處置"] == ACTION_APPLIED_NEW).sum()),
        "keep_old_price_items": int((detail_df["本項調價處置"] == ACTION_KEEP_OLD).sum()),
        "reprice_orders": int((order_summary["需改新價項數"] > 0).sum()),
        "extend_quote_orders": int((order_summary["需延長效期項數"] > 0).sum()),
        "action_needed_orders": int(
            ((order_summary["需改新價項數"] > 0) | (order_summary["需延長效期項數"] > 0)).sum()
        ),
        "pending_price_orders": int((order_summary["待回單/查效期項數"] > 0).sum()),
    }

    return {
        "stats": stats,
        "order_summary": order_summary,
        "unissued_orders": unissued_orders,
        "unfixed_orders": unfixed_orders,
        "price_action_df": price_action_df,
        "detail_df": detail_df,
    }


def _write_df_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    df: pd.DataFrame,
    highlight_cols: list[str] | None = None,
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

    hl_indices = {
        headers.index(col) + 1 for col in (highlight_cols or []) if col in headers
    }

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

            if col_idx in hl_indices and isinstance(cell_val, str):
                if cell_val == RELEASE_CAN_SEND:
                    cell.fill = FILL_CAN_SEND
                    cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="1F4E78")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell_val in ("未發PI", RELEASE_BLOCKED, ACTION_REPRICE, "需改新價 + 需延長效期"):
                    cell.fill = FILL_UNISSUED
                    cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="9C0006")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell_val == ACTION_EXTEND_OR_REPRICE:
                    cell.fill = FILL_EXTEND
                    cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="741B47")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell_val == ACTION_PENDING:
                    cell.fill = FILL_WARN
                    cell.font = Font(name="Microsoft JhengHei", size=10, bold=True, color="7F6000")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell_val in ("已發PI", RELEASE_ALREADY_SENT, ACTION_APPLIED_NEW, ACTION_KEEP_OLD):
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
    ws["A1"] = "人工 PI 與 2027 調價／報價效期判斷摘要報告"
    ws["A1"].font = FONT_TITLE
    ws.merge_cells("A1:D1")

    meta_rows = [
        ("來源檔案", stats["source_file"], "讀取工作表", stats["sheet_name"]),
        (
            "停止自動發PI起日",
            stats["auto_pi_stop_date"] or "未啟用",
            "排除非訂單列數",
            stats["excluded_rows"],
        ),
        (
            "2027 新價生效日",
            stats["new_price_date"],
            "舊價交期截止日",
            stats["cutoff_ship_date"],
        ),
        (
            "報價安全效期日",
            f">= {stats['quote_safe_date']}",
            "價格公告日（全區統一）",
            stats["effective_date"],
        ),
    ]
    for idx, row in enumerate(meta_rows, start=3):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=idx, column=c_idx, value=val)
            cell.font = FONT_BOLD if c_idx in (1, 3) else FONT_BODY

    start_row = 8
    kpi_headers = ["指標分類", "項目", "數量", "說明"]
    for c_idx, h in enumerate(kpi_headers, start=1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_CELL

    kpi_data = [
        ("PI放行結論", "可發PI（立即放行）", stats["can_send_pi_orders"], "未發PI、全部有交期且整張單皆免改價"),
        ("PI放行結論", "不可發PI（攔截待處理）", stats["blocked_pi_orders"], "尚有缺交期，或含需改新價／延長報價效期項次"),
        ("PI放行結論", "已發PI（無須再發）", stats["issued_orders"], "全有交期且回覆日早於停發日"),
        ("人工PI｜訂單", "有效訂單總數", stats["total_orders"], f"共 {stats['valid_line_items']} 筆 Line item"),
        ("人工PI｜訂單", "未發PI 訂單數（合計）", stats["unissued_orders"], "可發PI + 不可發PI，詳見「未發PI清單」"),
        ("未發PI細分", "  └ 全部無交期", stats["all_missing_orders"], "整張訂單皆尚未回覆交期"),
        ("未發PI細分", "  └ 部分有交期", stats["partial_missing_orders"], "部分 Line item 已押交期、部分缺交期"),
        (
            "未發PI細分",
            "  └ 停發日起回覆(全有交期)",
            stats["after_stop_date_orders"],
            f"全部有交期但含 Response Date >= {stats['auto_pi_stop_date']}" if stats["auto_pi_stop_date"] else "未啟用",
        ),
        (
            "2027調價｜明細",
            "需改新價（無報價單）",
            stats["reprice_items"],
            f"涉及 {stats['reprice_orders']} 張訂單｜不符合舊價規則且 Pricing Date < {stats['new_price_date']}",
        ),
        (
            "2027調價｜明細",
            "需延長報價效期 / 改新價（有報價單）",
            stats["extend_quote_items"],
            f"涉及 {stats['extend_quote_orders']} 張訂單｜效期 < {stats['quote_safe_date']} 且交期 > {stats['cutoff_ship_date']}",
        ),
        (
            "2027調價｜明細",
            "待回單 / 待查效期",
            stats["pending_price_items"],
            f"涉及 {stats['pending_price_orders']} 張訂單｜過渡期尚未回單或查無報價效期",
        ),
        (
            "2027調價｜明細",
            "免改價（已套用 2027 新價）",
            stats["applied_new_price_items"],
            f"Pricing Date >= {stats['new_price_date']}（已改新價免重改）",
        ),
        (
            "2027調價｜明細",
            "免改價（維持舊價 / 報價價）",
            stats["keep_old_price_items"],
            "符合舊價規則或報價單效期 >= 安全效期日",
        ),
        ("風險複核", "Fix 未鎖定訂單數", stats["unfixed_orders"], f"共 {stats['unfixed_line_items']} 筆有交期但 Fix 空白"),
    ]
    for offset, row_data in enumerate(kpi_data, start=1):
        r = start_row + offset
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = (
                FONT_BOLD
                if row_data[1]
                in (
                    "可發PI（立即放行）",
                    "不可發PI（攔截待處理）",
                    "已發PI（無須再發）",
                    "未發PI 訂單數（合計）",
                    "需改新價（無報價單）",
                    "需延長報價效期 / 改新價（有報價單）",
                )
                else FONT_BODY
            )
            cell.border = BORDER_CELL
            if c_idx == 3:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            if row_data[1] == "可發PI（立即放行）":
                cell.fill = FILL_CAN_SEND
            elif row_data[1] in ("不可發PI（攔截待處理）", "未發PI 訂單數（合計）", "需改新價（無報價單）"):
                cell.fill = FILL_UNISSUED
            elif row_data[1] == "需延長報價效期 / 改新價（有報價單）":
                cell.fill = FILL_EXTEND
            elif row_data[1] == "已發PI（無須再發）":
                cell.fill = FILL_ISSUED
            elif row_data[1] in ("待回單 / 待查效期", "Fix 未鎖定訂單數") and row_data[2] > 0:
                cell.fill = FILL_WARN

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 62


def build_report_workbook(result: dict[str, Any]) -> openpyxl.Workbook:
    """建立五工作表 Excel 報表物件。"""
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "統計摘要"
    _build_summary_sheet(ws_summary, result["stats"], result["unfixed_orders"])

    ws_unissued = wb.create_sheet("未發PI清單")
    _write_df_to_sheet(
        ws_unissued,
        result["unissued_orders"],
        highlight_cols=["是否可發PI", "整張訂單PI狀態", "訂單調價處置"],
    )

    ws_price = wb.create_sheet("需改新價與效期延長清單")
    _write_df_to_sheet(
        ws_price,
        result["price_action_df"],
        highlight_cols=["是否可發PI", "本項調價處置", "整張訂單PI狀態"],
    )

    ws_orders = wb.create_sheet("全部訂單彙總")
    _write_df_to_sheet(
        ws_orders,
        result["order_summary"],
        highlight_cols=["是否可發PI", "整張訂單PI狀態", "訂單調價處置"],
    )

    ws_detail = wb.create_sheet("原始明細_含PI與調價狀態")
    _write_df_to_sheet(
        ws_detail,
        result["detail_df"],
        highlight_cols=["是否可發PI", "整張訂單PI狀態", "訂單調價處置", "本項調價處置"],
    )
    return wb


def export_report(result: dict[str, Any], output_path: Path) -> None:
    """輸出五工作表 Excel 報表至指定路徑。"""
    wb = build_report_workbook(result)
    wb.save(output_path)


def export_report_bytes(result: dict[str, Any]) -> bytes:
    """輸出五工作表 Excel 報表並回傳位元組內容（供 Streamlit 下載使用）。"""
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
    parser = argparse.ArgumentParser(description="依據 SAP Backlog 報表判斷人工 PI 狀態與 2027 調價／效期延長需求")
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
    parser.add_argument("--effective-date", default=DEFAULT_EFFECTIVE_DATE, help=f"價格公告／規則生效日（MAT 與 MEU 統一，預設：{DEFAULT_EFFECTIVE_DATE}）")
    parser.add_argument("--new-price-date", default=DEFAULT_NEW_PRICE_DATE, help=f"新價格生效日（預設：{DEFAULT_NEW_PRICE_DATE}）")
    parser.add_argument("--cutoff-ship-date", default=DEFAULT_CUTOFF_SHIP_DATE, help=f"舊價交期截止日（預設：{DEFAULT_CUTOFF_SHIP_DATE}）")
    parser.add_argument("--quote-safe-date", default=DEFAULT_QUOTE_SAFE_DATE, help=f"報價安全效期日（預設：{DEFAULT_QUOTE_SAFE_DATE}）")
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
        effective_date=args.effective_date,
        new_price_date=args.new_price_date,
        cutoff_ship_date=args.cutoff_ship_date,
        quote_safe_date=args.quote_safe_date,
    )
    export_report(result, output_path)

    s = result["stats"]
    print(f"來源檔案：{s['source_file']}（工作表：{s['sheet_name']}）")
    print(f"停止自動發PI起日：{s['auto_pi_stop_date'] or '未啟用'} ｜ 排除非訂單列：{s['excluded_rows']} 筆")
    print(f"有效訂單總數：{s['total_orders']} 張（{s['valid_line_items']} 筆 Line item）")
    print(f"  [PI放行結論] 可發PI：{s['can_send_pi_orders']} 張 ｜ 不可發PI：{s['blocked_pi_orders']} 張 ｜ 已發PI（無須再發）：{s['issued_orders']} 張")
    print(f"  [人工PI細分] 未發PI合計：{s['unissued_orders']} 張（全無 {s['all_missing_orders']} / 部分 {s['partial_missing_orders']} / 停發日起 {s['after_stop_date_orders']}）")
    print(
        f"  [2027調價] 需改新價：{s['reprice_items']} 筆（{s['reprice_orders']} 張單） ｜ "
        f"需延長效期/改新價：{s['extend_quote_items']} 筆（{s['extend_quote_orders']} 張單） ｜ "
        f"待回單/查效期：{s['pending_price_items']} 筆（{s['pending_price_orders']} 張單） ｜ "
        f"已套用新價免改：{s['applied_new_price_items']} 筆"
    )
    print(f"結果已輸出：{output_path}")


if __name__ == "__main__":
    main()
