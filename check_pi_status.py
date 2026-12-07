"""SAP Backlog 人工 PI 狀態（雙放行邏輯）與 2027 調價／報價效期判斷工具。

一、 雙軌人工 PI 放行邏輯：
- 系統 Auto PI 認定（兩套邏輯共用）：
  整張訂單所有 Line item 皆有確認交期（`Con Deliv. dat`），且所有項次 `Response Date < 停止自動發PI起日`
  （預設 `2026-12-01`，含當日視為系統已停發）→ 判定為「已發Auto PI（無須再發）」。
- 邏輯一｜逐項放行（By Line Item，一般客戶／經銷商適用）：
  以「單一項次（Line item）」為單位判斷，不受同張訂單其他項次是否缺交期或需改價影響。
  * 整張單為 Auto PI → 「已發Auto PI（無須再發）」
  * 本項已登錄於人工 PI 已發送紀錄表 → 「已發人工PI（無須再發）」
  * 否則僅檢查本項自身條件：本項有交期且本項免改價 → 「可發PI」；本項缺交期、需改新價、需延長報價效期或有交期但查無報價效期 → 「不可發PI」。
- 邏輯二｜整單齊發（直客全項齊發適用）：
  以「整張訂單（Sales Doc.）」為單位判斷，直客須等整張單所有未發項次交期齊全且免改價方可發 PI。
  * 整張單為 Auto PI → 「已發Auto PI（無須再發）」
  * 整張單全數項次皆已於人工 PI 紀錄表核銷 → 「已發人工PI（無須再發）」
  * 否則檢查同張單所有尚未核銷項次：全部未發項有交期且全免改價 → 「可發PI」；任一未發項缺交期或需改價／延長效期 → 「不可發PI」。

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

# PI 放行狀態常數與雙邏輯欄名常數
DUAL_LOGIC_VERSION = "2.1"
RELEASE_CAN_SEND = "可發PI"
RELEASE_BLOCKED = "不可發PI"
RELEASE_ALREADY_SENT = "已發Auto PI（無須再發）"
RELEASE_MANUAL_SENT = "已發人工PI（無須再發）"

COL_ITEM_RELEASE = "可否發PI_逐項(By Line Item)"
COL_ITEM_BLOCK_REASON = "不可發PI原因_逐項"
COL_ORDER_RELEASE = "可否發PI_整單(直客全項齊發)"
COL_ORDER_BLOCK_REASON = "不可發PI原因_整單"

# 雙邏輯與核心欄位說明（供 Excel 統計摘要與 Web 介面共用）
FIELD_GUIDE_ROWS = [
    (
        COL_ITEM_RELEASE,
        "邏輯一｜逐項放行（By Line Item）",
        "一般客戶／經銷商適用。完全以單筆 Line item 獨立判斷：本項有交期且 Response Date < 停發日（預設 12/1）直接判定「已發Auto PI（無須再發）」；12/1 起已登錄紀錄表判定「已發人工PI（無須再發）」；其餘未發項只要本項有交期且免改價即判定「可發PI」，不受同單其他項影響。",
    ),
    (
        COL_ITEM_BLOCK_REASON,
        "邏輯一｜逐項放行（By Line Item）",
        "列出本筆 Line item 無法發 PI 的具體原因（本項缺交期／本項需改新價／本項需延長報價效期／本項待查報價效期）。",
    ),
    (
        COL_ORDER_RELEASE,
        "邏輯二｜整單齊發（直客全項齊發）",
        "直客適用。須整張單全項有交期且全數 Response Date < 停發日才判「已發Auto PI（無須再發）」；其餘須待整張單所有尚未發送項次全有交期且全免改價才判「可發PI」，任一未發項缺交期或需改價即判「不可發PI」。",
    ),
    (
        COL_ORDER_BLOCK_REASON,
        "邏輯二｜整單齊發（直客全項齊發）",
        "彙總整張訂單中尚未發送項次的阻擋原因與項數（例如：整單缺交期 1 項；整單需改新價 1 項）。",
    ),
    (
        "逐項可發PI項數 / 逐項可發PI_Item",
        "訂單彙總輔助欄",
        "顯示該張訂單目前符合「邏輯一（逐項）」可發 PI 的項數與對應 Item 編號。即使整單為「不可發PI」，一般客戶仍可依此欄位先發該些項次。",
    ),
    (
        "本項人工PI核銷 / 人工PI發送日期",
        "紀錄表核銷欄",
        "比對人工 PI 已發送紀錄表（以 SO + Item No. 比對）之結果：Auto PI、已發人工PI、尚未發送；已發者自動排除，避免重複發送。",
    ),
    (
        "本項調價處置 / 訂單調價處置",
        "2027 價格調漲判斷",
        "前者為單一 Line item 之調價處置，後者為整張訂單最優先之調價處置（需改新價／需延長報價效期 / 改新價／待回單 / 待查效期／免改價）。",
    ),
    (
        "整張訂單PI狀態",
        "訂單進度總覽",
        "區分：已發Auto PI（停發日前全有交期）、已發人工PI（紀錄表全項核銷）、未發PI（部分已發人工PI）、未發PI。",
    ),
]

# 人工 PI 紀錄表常見欄位候選（不分大小寫）
MANUAL_ORDER_COL_CANDIDATES = [
    "sales doc.",
    "sales doc",
    "sales order",
    "sales order no.",
    "sales order no",
    "so",
    "so no.",
    "so no",
    "order no.",
    "order no",
    "訂單編號",
    "訂單號",
]
MANUAL_ITEM_COL_CANDIDATES = [
    "item",
    "line item",
    "item no.",
    "item no",
    "line",
    "line no.",
    "line no",
    "項次",
]
MANUAL_SENT_DATE_COL_CANDIDATES = [
    "發送日期",
    "sent date",
    "send date",
    "pi sent date",
    "pi date",
    "日期",
]

# 樣式配色定義
FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_UNISSUED = PatternFill("solid", fgColor="FCE4D6")
FILL_ISSUED = PatternFill("solid", fgColor="E2EFDA")
FILL_MANUAL_SENT = PatternFill("solid", fgColor="D9EAD3")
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


def _normalize_item_key(value: Any) -> str:
    """將 Line item 編號正規化供雙表比對（移除前後空白、尾端 .0 與純數字前導零）。"""
    if not _is_non_empty(value):
        return ""
    s = str(value).strip().removesuffix(".0")
    if s.isdigit():
        return str(int(s))
    return s


def _auto_detect_column(columns: list[str], candidates: list[str]) -> str | None:
    """依候選清單（不分大小寫）自動尋找對應欄位名稱。"""
    lower_map = {str(c).strip().lower(): str(c).strip() for c in columns}
    for cand in candidates:
        if cand in lower_map:
            return lower_map[cand]
    return None


def inspect_excel_sheets(excel_source: Path | BinaryIO) -> dict[str, list[str]]:
    """讀取 Excel 所有工作表名稱與各表表頭欄位清單（供下拉選單使用）。"""
    if hasattr(excel_source, "seek"):
        excel_source.seek(0)
    wb = openpyxl.load_workbook(excel_source, read_only=True, data_only=True)
    result: dict[str, list[str]] = {}
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            headers: list[str] = []
            for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
                headers = [str(v).strip() for v in row if _is_non_empty(v)]
            result[name] = headers
    finally:
        wb.close()
        if hasattr(excel_source, "seek"):
            excel_source.seek(0)
    return result


def _detect_manual_log_sheet(log_source: Path | BinaryIO, sheet_name: str | None) -> str:
    """自動尋找包含訂單編號欄位的人工 PI 紀錄表工作表（例如 人工PI紀錄表.xlsx 的 Backlog 表）。"""
    sheets_map = inspect_excel_sheets(log_source)
    if sheet_name:
        if sheet_name not in sheets_map:
            raise ValueError(f"人工 PI 紀錄表找不到指定工作表：{sheet_name}（可用：{list(sheets_map.keys())}）")
        return sheet_name
    # 優先選擇同時包含訂單號候選與項次候選的工作表
    for name, cols in sheets_map.items():
        if _auto_detect_column(cols, MANUAL_ORDER_COL_CANDIDATES) and _auto_detect_column(cols, MANUAL_ITEM_COL_CANDIDATES):
            return name
    # 次選包含訂單號候選的工作表
    for name, cols in sheets_map.items():
        if _auto_detect_column(cols, MANUAL_ORDER_COL_CANDIDATES):
            return name
    return _detect_data_sheet(log_source, None)


def load_manual_pi_log(
    log_source: Path | BinaryIO,
    sheet_name: str | None = None,
    order_col: str | None = None,
    item_col: str | None = None,
    source_name: str | None = None,
) -> dict[str, Any]:
    """讀取 SharePoint／OneDrive 維護的人工 PI 已發送紀錄表。

    支援：
    - 自動掃描所有工作表，鎖定含訂單號／項次欄位的工作表（如 人工PI紀錄表.xlsx 的 Backlog 表）。
    - 精準比對模式（指定 item_col）：紀錄表若填了 Item，加入 `(order_id, item_key)` 映射；
      若同列僅填訂單號而 Item 空白，視為整張訂單已發送（加入 whole_orders 映射）。
    - 整張訂單比對模式（item_col == "__WHOLE_ORDER__" 或找不到項次欄）：以訂單號整單核銷。
    """
    target_sheet = _detect_manual_log_sheet(log_source, sheet_name)
    if hasattr(log_source, "seek"):
        log_source.seek(0)
    log_df = pd.read_excel(log_source, sheet_name=target_sheet, dtype="string")
    log_df.columns = [str(c).strip() for c in log_df.columns]
    cols = list(log_df.columns)

    resolved_order_col = (
        order_col
        if (order_col and order_col in cols)
        else _auto_detect_column(cols, MANUAL_ORDER_COL_CANDIDATES)
    )
    if not resolved_order_col:
        raise ValueError(
            f"人工 PI 紀錄表工作表「{target_sheet}」找不到訂單編號欄位（預期如 SO / Sales Doc. / 訂單編號）。現有欄位：{cols}"
        )

    if item_col == "__WHOLE_ORDER__":
        resolved_item_col = None
    elif item_col and item_col in cols:
        resolved_item_col = item_col
    elif item_col is None:
        resolved_item_col = _auto_detect_column(cols, MANUAL_ITEM_COL_CANDIDATES)
    else:
        resolved_item_col = None

    sent_date_col = _auto_detect_column(cols, MANUAL_SENT_DATE_COL_CANDIDATES)

    order_series = _normalize_id(log_df[resolved_order_col])
    item_series = (
        _normalize_id(log_df[resolved_item_col])
        if resolved_item_col
        else pd.Series([pd.NA] * len(log_df))
    )
    date_series = (
        pd.to_datetime(log_df[sent_date_col], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
        if sent_date_col
        else pd.Series([""] * len(log_df))
    )

    pair_dates: dict[tuple[str, str], str] = {}
    whole_order_dates: dict[str, str] = {}
    valid_entries = 0

    for oid, item_val, sent_dt in zip(order_series, item_series, date_series):
        if pd.isna(oid):
            continue
        oid_str = str(oid).strip()
        if not oid_str:
            continue
        valid_entries += 1
        dt_str = str(sent_dt or "").strip()
        if resolved_item_col and not pd.isna(item_val):
            item_key = _normalize_item_key(item_val)
            if item_key:
                key = (oid_str, item_key)
                if key not in pair_dates or dt_str > pair_dates[key]:
                    pair_dates[key] = dt_str
            else:
                if oid_str not in whole_order_dates or dt_str > whole_order_dates[oid_str]:
                    whole_order_dates[oid_str] = dt_str
        else:
            if oid_str not in whole_order_dates or dt_str > whole_order_dates[oid_str]:
                whole_order_dates[oid_str] = dt_str

    resolved_name = (
        source_name
        if source_name
        else (log_source.name if isinstance(log_source, Path) else "manual_pi_log.xlsx")
    )
    return {
        "file_name": resolved_name,
        "sheet_name": target_sheet,
        "order_col": resolved_order_col,
        "item_col": resolved_item_col,
        "sent_date_col": sent_date_col,
        "valid_entries": valid_entries,
        "pair_set": set(pair_dates.keys()),
        "pair_dates": pair_dates,
        "whole_orders": set(whole_order_dates.keys()),
        "whole_order_dates": whole_order_dates,
    }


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
    manual_log_source: Path | BinaryIO | None = None,
    manual_log_sheet: str | None = None,
    manual_order_col: str | None = None,
    manual_item_col: str | None = None,
    manual_log_name: str | None = None,
) -> dict[str, Any]:
    """讀取 Backlog Excel（並可選配比對人工 PI 已發送紀錄表）計算放行與 2027 調價狀態。"""
    manual_log = (
        load_manual_pi_log(
            log_source=manual_log_source,
            sheet_name=manual_log_sheet,
            order_col=manual_order_col,
            item_col=manual_item_col,
            source_name=manual_log_name,
        )
        if manual_log_source is not None
        else None
    )
    has_manual_log = manual_log is not None
    manual_pairs: set[tuple[str, str]] = manual_log["pair_set"] if manual_log else set()
    manual_pair_dates: dict[tuple[str, str], str] = manual_log["pair_dates"] if manual_log else {}
    manual_whole_orders: set[str] = manual_log["whole_orders"] if manual_log else set()
    manual_whole_dates: dict[str, str] = manual_log["whole_order_dates"] if manual_log else {}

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
    df["_item_is_auto_pi"] = (
        df["_has_deliv"] & df["_resp_dt"].notna() & (df["_resp_dt"] < stop_ts)
        if stop_ts is not None
        else df["_has_deliv"]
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

    # --- 2b. 人工 PI 已發送紀錄表比對（Line item 層級）---
    if has_manual_log:
        manual_flags: list[bool] = []
        manual_dates: list[str] = []
        item_series_raw = df[item_col] if item_col in df.columns else pd.Series([""] * len(df))
        for oid, it_val in zip(df[order_col], item_series_raw):
            oid_str = str(oid).strip()
            it_key = _normalize_item_key(it_val)
            if (oid_str, it_key) in manual_pairs:
                manual_flags.append(True)
                manual_dates.append(manual_pair_dates.get((oid_str, it_key), ""))
            elif oid_str in manual_whole_orders:
                manual_flags.append(True)
                manual_dates.append(manual_whole_dates.get(oid_str, ""))
            else:
                manual_flags.append(False)
                manual_dates.append("")
        df["_manual_logged"] = manual_flags
        df["_manual_sent_date"] = manual_dates
    else:
        df["_manual_logged"] = False
        df["_manual_sent_date"] = ""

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

        manual_logged_cnt = int(grp["_manual_logged"].sum()) if has_manual_log else 0
        manual_unlogged_cnt = total_items - manual_logged_cnt if has_manual_log else total_items
        sent_dates_list = [d for d in grp["_manual_sent_date"].tolist() if d]
        latest_manual_sent_date = max(sent_dates_list) if sent_dates_list else ""

        # 原始系統 Auto PI 狀態（11/30 前全有交期一律視為系統 Auto PI）
        is_auto_pi = (without_deliv == 0) and (after_stop_cnt == 0)

        # 訂單 2027 調價處置彙總（全單）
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

        # 逐項放行判斷（By Line Item：一般客戶適用，完全以本項獨立判斷，包含 Auto PI 認定）
        item_can_send_list: list[str] = []
        item_block_reason_list: list[str] = []
        for idx_row, item_row in grp.iterrows():
            if bool(item_row["_item_is_auto_pi"]):
                item_can_send_list.append(RELEASE_ALREADY_SENT)
                item_block_reason_list.append("")
            elif has_manual_log and bool(item_row["_manual_logged"]):
                item_can_send_list.append(RELEASE_MANUAL_SENT)
                item_block_reason_list.append("")
            else:
                it_reasons: list[str] = []
                if not bool(item_row["_has_deliv"]):
                    it_reasons.append("本項缺交期")
                p_act = item_row["本項調價處置"]
                if p_act == ACTION_REPRICE:
                    it_reasons.append("本項需改新價")
                elif p_act == ACTION_EXTEND_OR_REPRICE:
                    it_reasons.append("本項需延長報價效期")
                elif p_act == ACTION_PENDING and bool(item_row["_has_deliv"]):
                    it_reasons.append("本項待查報價效期")

                if it_reasons:
                    item_can_send_list.append(RELEASE_BLOCKED)
                    item_block_reason_list.append("；".join(it_reasons))
                else:
                    item_can_send_list.append(RELEASE_CAN_SEND)
                    item_block_reason_list.append("")

        df.loc[grp.index, "可否發PI_逐項(By Line Item)"] = item_can_send_list
        df.loc[grp.index, "不可發PI原因_逐項"] = item_block_reason_list

        item_can_send_cnt = sum(1 for x in item_can_send_list if x == RELEASE_CAN_SEND)
        item_blocked_cnt = sum(1 for x in item_can_send_list if x == RELEASE_BLOCKED)
        item_can_send_ids = (
            _join_item_ids(
                grp.loc[[x == RELEASE_CAN_SEND for x in item_can_send_list], item_col]
            )
            if item_col in grp.columns
            else ""
        )

        # 整合人工 PI 紀錄表之整單放行判斷（直客適用：須整張單所有未發項次均齊交期且免改價）
        block_reasons: list[str] = []
        if is_auto_pi:
            pi_status = "已發Auto PI"
            detail_status = "全部有交期(Auto PI)"
            manual_match_status = "Auto PI（無須比對）" if has_manual_log else "未比對"
            can_send_pi = RELEASE_ALREADY_SENT
            block_reason_str = ""
        elif has_manual_log and manual_unlogged_cnt == 0:
            pi_status = "已發人工PI"
            detail_status = "已發人工PI（紀錄表全項核銷）"
            manual_match_status = f"全項已發（{manual_logged_cnt}/{total_items}）"
            can_send_pi = RELEASE_MANUAL_SENT
            block_reason_str = ""
        else:
            target_grp = grp.loc[~grp["_manual_logged"]] if has_manual_log else grp
            t_without_deliv = int((~target_grp["_has_deliv"]).sum())
            t_reprice = int((target_grp["本項調價處置"] == ACTION_REPRICE).sum())
            t_extend = int((target_grp["本項調價處置"] == ACTION_EXTEND_OR_REPRICE).sum())
            t_pending = int((target_grp["本項調價處置"] == ACTION_PENDING).sum())

            if has_manual_log and manual_logged_cnt > 0:
                pi_status = "未發PI（部分已發人工PI）"
                manual_match_status = f"部分已發（已發 {manual_logged_cnt} / 未發 {manual_unlogged_cnt}）"
            else:
                pi_status = "未發PI"
                manual_match_status = "未登錄" if has_manual_log else "未比對"

            if without_deliv > 0:
                detail_status = "全部無交期" if with_deliv == 0 else "部分有交期"
            else:
                detail_status = "停發日起回覆(全有交期)"

            if t_without_deliv > 0:
                block_reasons.append(f"整單缺交期 {t_without_deliv} 項")
            if t_reprice > 0:
                block_reasons.append(f"整單需改新價 {t_reprice} 項")
            if t_extend > 0:
                block_reasons.append(f"整單需延長報價效期 {t_extend} 項")
            if t_pending > 0 and t_without_deliv == 0:
                block_reasons.append(f"整單待查報價效期 {t_pending} 項")

            if block_reasons:
                can_send_pi = RELEASE_BLOCKED
                block_reason_str = "；".join(block_reasons)
            else:
                can_send_pi = RELEASE_CAN_SEND
                block_reason_str = ""

        # 風險備註
        risk_notes: list[str] = []
        if has_manual_log and not is_auto_pi and manual_logged_cnt > 0 and manual_unlogged_cnt > 0:
            risk_notes.append(f"紀錄表已發 {manual_logged_cnt} 項，尚餘 {manual_unlogged_cnt} 項未發")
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
        manual_unlogged_items_str = (
            _join_item_ids(grp.loc[~grp["_manual_logged"], item_col])
            if (has_manual_log and not is_auto_pi and item_col in grp.columns)
            else ""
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
            COL_ORDER_RELEASE: can_send_pi,
            COL_ORDER_BLOCK_REASON: block_reason_str,
            "逐項可發PI項數": item_can_send_cnt,
            "逐項不可發PI項數": item_blocked_cnt,
            "逐項可發PI_Item": item_can_send_ids,
            "整張訂單PI狀態": pi_status,
            "人工PI紀錄比對": manual_match_status,
            "最新人工PI發送日": latest_manual_sent_date,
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
            "人工PI已發項數": manual_logged_cnt if (has_manual_log and not is_auto_pi) else 0,
            "人工PI未發項數": manual_unlogged_cnt if (has_manual_log and not is_auto_pi) else (0 if is_auto_pi else total_items),
            "需改新價項數": reprice_cnt,
            "需延長效期項數": extend_cnt,
            "待回單/查效期項數": pending_price_cnt,
            "已套用新價項數": applied_new_cnt,
            "缺交期Item編號": missing_items_str,
            "人工PI未發Item": manual_unlogged_items_str,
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

    # 排序：可發PI（整單可立即放行）-> 不可發PI（其中有逐項可發項目優先）-> 已發人工PI -> 已發Auto PI
    release_rank = {
        RELEASE_CAN_SEND: 0,
        RELEASE_BLOCKED: 1,
        RELEASE_MANUAL_SENT: 2,
        RELEASE_ALREADY_SENT: 3,
    }
    detail_rank = {
        "停發日起回覆(全有交期)": 0,
        "部分有交期": 1,
        "全部無交期": 2,
        "已發人工PI（紀錄表全項核銷）": 3,
        "全部有交期(Auto PI)": 4,
    }
    order_summary["_rrank"] = order_summary[COL_ORDER_RELEASE].map(release_rank)
    order_summary["_has_item_send"] = (order_summary["逐項可發PI項數"] == 0).astype(int)
    order_summary["_drank"] = order_summary["PI判斷分類"].map(detail_rank)
    order_summary = (
        order_summary.sort_values(
            ["_rrank", "_has_item_send", "_drank", order_col],
            ascending=[True, True, True, True],
        )
        .drop(columns=["_rrank", "_has_item_send", "_drank"])
        .reset_index(drop=True)
    )

    unissued_orders = order_summary.loc[
        order_summary[COL_ORDER_RELEASE].isin([RELEASE_CAN_SEND, RELEASE_BLOCKED])
    ].copy()
    manual_sent_orders = order_summary.loc[
        order_summary[COL_ORDER_RELEASE] == RELEASE_MANUAL_SENT
    ].copy()
    unfixed_orders = order_summary.loc[order_summary["Fix未鎖定項數"] > 0].copy()

    # 將訂單層級判斷回填到明細表
    merge_cols = [
        order_col,
        COL_ORDER_RELEASE,
        COL_ORDER_BLOCK_REASON,
        "整張訂單PI狀態",
        "人工PI紀錄比對",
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
    if has_manual_log:
        detail_df["本項人工PI核銷"] = detail_df.apply(
            lambda r: "Auto PI"
            if r[COL_ORDER_RELEASE] == RELEASE_ALREADY_SENT
            else ("已發人工PI" if r["_manual_logged"] else ("Auto PI" if r["_item_is_auto_pi"] else "尚未發送")),
            axis=1,
        )
        detail_df["人工PI發送日期"] = detail_df["_manual_sent_date"]
    else:
        detail_df["本項人工PI核銷"] = "未比對"
        detail_df["人工PI發送日期"] = ""
    detail_df["Fix鎖定狀態"] = detail_df.apply(
        lambda r: "已鎖定(X)"
        if r["_has_fix"]
        else ("有交期但未鎖定" if r["_has_deliv"] else "無交期"),
        axis=1,
    )
    helper_cols = [
        "_has_deliv", "_confirm_dt", "_resp_dt", "_after_stop", "_item_is_auto_pi", "_has_fix",
        "_unfixed_with_deliv", "_rbu", "_order_dt", "_pricing_dt", "_need_dt",
        "_has_quote", "_quote_valid_dt", "_manual_logged", "_manual_sent_date",
    ]
    detail_df = detail_df.drop(columns=helper_cols)

    # 邏輯一專表：逐項待發PI明細(By Line Item)（一般客戶作業主表，僅留未發項目，可發PI 排最前）
    line_item_todo_cols = [
        c
        for c in [
            COL_ITEM_RELEASE,
            COL_ITEM_BLOCK_REASON,
            COL_ORDER_RELEASE,
            COL_ORDER_BLOCK_REASON,
            "本項人工PI核銷",
            "人工PI發送日期",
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
            "本項有無交期",
            deliv_col,
            resp_col,
            "Fix鎖定狀態",
            "是否專案報價",
            DEFAULT_QUOTE_NO_COL,
            DEFAULT_QUOTE_VALID_COL,
            DEFAULT_ORDER_DATE_COL,
            DEFAULT_PRICING_DATE_COL,
            DEFAULT_NEED_DATE_COL,
        ]
        if c in detail_df.columns
    ]
    line_item_todo_df = detail_df.loc[
        detail_df[COL_ITEM_RELEASE].isin([RELEASE_CAN_SEND, RELEASE_BLOCKED])
    ][line_item_todo_cols].copy()
    line_item_todo_df["_irank"] = line_item_todo_df[COL_ITEM_RELEASE].map(
        {RELEASE_CAN_SEND: 0, RELEASE_BLOCKED: 1}
    )
    if item_col in line_item_todo_df.columns:
        line_item_todo_df["_item_num"] = pd.to_numeric(
            line_item_todo_df[item_col], errors="coerce"
        ).fillna(10**9)
        line_item_todo_df["_item_str"] = line_item_todo_df[item_col].astype(str)
        line_item_todo_df = (
            line_item_todo_df.sort_values(
                ["_irank", order_col, "_item_num", "_item_str"],
                ascending=[True, True, True, True],
            )
            .drop(columns=["_irank", "_item_num", "_item_str"])
            .reset_index(drop=True)
        )
    else:
        line_item_todo_df = (
            line_item_todo_df.sort_values(["_irank", order_col], ascending=[True, True])
            .drop(columns=["_irank"])
            .reset_index(drop=True)
        )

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
            COL_ITEM_RELEASE,
            COL_ITEM_BLOCK_REASON,
            COL_ORDER_RELEASE,
            COL_ORDER_BLOCK_REASON,
            "本項人工PI核銷",
            "人工PI發送日期",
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

    # 雙邏輯差異統計：逐項可發PI、但整單邏輯被擋（直客需等整單齊）
    diff_mask = (detail_df[COL_ITEM_RELEASE] == RELEASE_CAN_SEND) & (
        detail_df[COL_ORDER_RELEASE] == RELEASE_BLOCKED
    )

    stats = {
        "source_file": resolved_name,
        "sheet_name": target_sheet,
        "manual_log_file": manual_log["file_name"] if manual_log else None,
        "manual_log_sheet": manual_log["sheet_name"] if manual_log else None,
        "manual_log_order_col": manual_log["order_col"] if manual_log else None,
        "manual_log_item_col": manual_log["item_col"] if manual_log else None,
        "manual_log_entries": manual_log["valid_entries"] if manual_log else 0,
        "auto_pi_stop_date": stop_date_label,
        "effective_date": eff_ts.strftime("%Y-%m-%d"),
        "new_price_date": new_price_ts.strftime("%Y-%m-%d"),
        "cutoff_ship_date": cutoff_ship_ts.strftime("%Y-%m-%d"),
        "quote_safe_date": quote_safe_ts.strftime("%Y-%m-%d"),
        "excluded_rows": excluded_count,
        "valid_line_items": int(len(detail_df)),
        "total_orders": int(len(order_summary)),
        # 邏輯一｜逐項放行（By Line Item）統計
        "item_can_send_count": int((detail_df[COL_ITEM_RELEASE] == RELEASE_CAN_SEND).sum()),
        "item_can_send_orders": int((order_summary["逐項可發PI項數"] > 0).sum()),
        "item_blocked_count": int((detail_df[COL_ITEM_RELEASE] == RELEASE_BLOCKED).sum()),
        "item_blocked_orders": int((order_summary["逐項不可發PI項數"] > 0).sum()),
        "item_todo_count": int(len(line_item_todo_df)),
        "item_manual_sent_count": int((detail_df[COL_ITEM_RELEASE] == RELEASE_MANUAL_SENT).sum()),
        "item_auto_sent_count": int((detail_df[COL_ITEM_RELEASE] == RELEASE_ALREADY_SENT).sum()),
        "diff_can_send_items": int(diff_mask.sum()),
        "diff_can_send_orders": int(detail_df.loc[diff_mask, order_col].nunique()),
        # 邏輯二｜整單齊發（直客全項齊發）統計
        "can_send_pi_orders": int((order_summary[COL_ORDER_RELEASE] == RELEASE_CAN_SEND).sum()),
        "blocked_pi_orders": int((order_summary[COL_ORDER_RELEASE] == RELEASE_BLOCKED).sum()),
        "manual_sent_orders": int((order_summary[COL_ORDER_RELEASE] == RELEASE_MANUAL_SENT).sum()),
        "partial_manual_sent_orders": int((order_summary["整張訂單PI狀態"] == "未發PI（部分已發人工PI）").sum()),
        "issued_orders": int((order_summary[COL_ORDER_RELEASE] == RELEASE_ALREADY_SENT).sum()),
        "unissued_orders": int(len(unissued_orders)),
        "all_missing_orders": int((unissued_orders["PI判斷分類"] == "全部無交期").sum()),
        "partial_missing_orders": int((unissued_orders["PI判斷分類"] == "部分有交期").sum()),
        "after_stop_date_orders": int((unissued_orders["PI判斷分類"] == "停發日起回覆(全有交期)").sum()),
        "issued_line_items": int((detail_df[COL_ORDER_RELEASE] == RELEASE_ALREADY_SENT).sum()),
        "manual_sent_line_items": int((detail_df["本項人工PI核銷"] == "已發人工PI").sum()),
        "unissued_line_items": int(detail_df[COL_ORDER_RELEASE].isin([RELEASE_CAN_SEND, RELEASE_BLOCKED]).sum()),
        "missing_deliv_line_items": int((detail_df["本項有無交期"] == "無交期").sum()),
        "after_stop_line_items": int((detail_df["本項是否停發日起回覆"] == "是").sum()),
        "unfixed_orders": int(len(unfixed_orders)),
        "unfixed_line_items": int((detail_df["Fix鎖定狀態"] == "有交期但未鎖定").sum()),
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
        "line_item_todo_df": line_item_todo_df,
        "unissued_orders": unissued_orders,
        "manual_sent_orders": manual_sent_orders,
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
                elif cell_val in ("未發PI", "未發PI（部分已發人工PI）", RELEASE_BLOCKED, ACTION_REPRICE, "需改新價 + 需延長效期"):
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
                elif cell_val in ("已發Auto PI", "已發人工PI", RELEASE_ALREADY_SENT, RELEASE_MANUAL_SENT, ACTION_APPLIED_NEW, ACTION_KEEP_OLD):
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
    """建立「統計摘要」工作表（含雙邏輯 KPI 與欄位說明表）。"""
    ws["A1"] = "人工 PI（雙軌放行邏輯）與 2027 調價／報價效期判斷摘要報告"
    ws["A1"].font = FONT_TITLE
    ws.merge_cells("A1:D1")

    manual_log_desc = (
        f"{stats['manual_log_file']}（工作表：{stats['manual_log_sheet']}，{stats['manual_log_entries']} 筆）"
        if stats["manual_log_file"]
        else "未提供（僅依停發日規則判斷）"
    )
    meta_rows = [
        ("來源 Backlog 檔", stats["source_file"], "讀取工作表", stats["sheet_name"]),
        ("人工PI 紀錄表", manual_log_desc, "排除非訂單列數", stats["excluded_rows"]),
        (
            "停止自動發PI起日",
            stats["auto_pi_stop_date"] or "未啟用",
            "價格公告日（全區統一）",
            stats["effective_date"],
        ),
        (
            "2027 新價生效日",
            stats["new_price_date"],
            "舊價交期 / 報價安全效期",
            f"<= {stats['cutoff_ship_date']} / >= {stats['quote_safe_date']}",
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
        (
            "邏輯一｜逐項放行(一般客戶)",
            "逐項可發PI（Line item 數）",
            stats["item_can_send_count"],
            f"涉及 {stats['item_can_send_orders']} 張訂單｜本項未發、有交期且免改價（不受同單其他項缺交期影響）",
        ),
        (
            "邏輯一｜逐項放行(一般客戶)",
            "逐項不可發PI（Line item 數）",
            stats["item_blocked_count"],
            f"涉及 {stats['item_blocked_orders']} 張訂單｜本項缺交期，或本項需改新價／延長效期／待查效期",
        ),
        (
            "邏輯一｜逐項放行(一般客戶)",
            "逐項可發但整單被擋（差異筆數）",
            stats["diff_can_send_items"],
            f"涉及 {stats['diff_can_send_orders']} 張訂單｜一般客戶可先發這些項次；直客須等整單其餘項次齊發",
        ),
        (
            "邏輯一｜逐項放行(一般客戶)",
            "已發人工PI（Line item 數）",
            stats["item_manual_sent_count"],
            "紀錄表已核銷項次（無須再發）",
        ),
        (
            "邏輯一｜逐項放行(一般客戶)",
            "已發Auto PI（Line item 數）",
            stats["item_auto_sent_count"],
            "本項有交期且 Response Date < 停發日（系統自動發送，無須再發）",
        ),
        (
            "邏輯二｜整單齊發(直客)",
            "整單可發PI（訂單張數）",
            stats["can_send_pi_orders"],
            "尚有未發項次、且整張單所有未發項次皆有交期並全免改價",
        ),
        (
            "邏輯二｜整單齊發(直客)",
            "整單不可發PI（訂單張數）",
            stats["blocked_pi_orders"],
            "整張單任一未發項次缺交期，或含需改新價／延長報價效期",
        ),
        (
            "邏輯二｜整單齊發(直客)",
            "整單已發人工PI（訂單張數）",
            stats["manual_sent_orders"],
            f"紀錄表全項核銷（另 {stats['partial_manual_sent_orders']} 張為部分已發人工PI）",
        ),
        (
            "邏輯二｜整單齊發(直客)",
            "整單已發Auto PI（訂單張數）",
            stats["issued_orders"],
            "停發日前全部有交期（系統自動發送）",
        ),
        (
            "整體規模",
            "有效訂單總數 / 明細筆數",
            stats["total_orders"],
            f"共 {stats['valid_line_items']} 筆 Line item（逐項待處理 {stats['item_todo_count']} 筆 / 整單待處理 {stats['unissued_orders']} 張）",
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
        (
            "風險複核",
            "Fix 未鎖定訂單數",
            stats["unfixed_orders"],
            f"共 {stats['unfixed_line_items']} 筆有交期但 Fix 空白",
        ),
    ]
    for offset, row_data in enumerate(kpi_data, start=1):
        r = start_row + offset
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = (
                FONT_BOLD
                if row_data[1]
                in (
                    "逐項可發PI（Line item 數）",
                    "逐項不可發PI（Line item 數）",
                    "整單可發PI（訂單張數）",
                    "整單不可發PI（訂單張數）",
                    "整單已發人工PI（訂單張數）",
                    "整單已發Auto PI（訂單張數）",
                    "需改新價（無報價單）",
                    "需延長報價效期 / 改新價（有報價單）",
                )
                else FONT_BODY
            )
            cell.border = BORDER_CELL
            if c_idx == 3:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            if row_data[1] in ("逐項可發PI（Line item 數）", "整單可發PI（訂單張數）"):
                cell.fill = FILL_CAN_SEND
            elif row_data[1] in ("逐項不可發PI（Line item 數）", "整單不可發PI（訂單張數）", "需改新價（無報價單）"):
                cell.fill = FILL_UNISSUED
            elif row_data[1] == "需延長報價效期 / 改新價（有報價單）":
                cell.fill = FILL_EXTEND
            elif row_data[1] in (
                "已發人工PI（Line item 數）",
                "已發Auto PI（Line item 數）",
                "整單已發人工PI（訂單張數）",
                "整單已發Auto PI（訂單張數）",
            ):
                cell.fill = FILL_ISSUED
            elif row_data[1] in ("逐項可發但整單被擋（差異筆數）", "待回單 / 待查效期", "Fix 未鎖定訂單數") and row_data[2] > 0:
                cell.fill = FILL_WARN

    # 雙放行邏輯與核心欄位說明表
    guide_title_row = start_row + len(kpi_data) + 2
    ws.cell(row=guide_title_row, column=1, value="雙放行邏輯與報表核心欄位說明").font = FONT_TITLE
    ws.merge_cells(start_row=guide_title_row, start_column=1, end_row=guide_title_row, end_column=4)

    guide_header_row = guide_title_row + 1
    guide_headers = ["欄位名稱", "所屬邏輯 / 分類", "適用情境與判斷說明"]
    ws.cell(row=guide_header_row, column=1, value=guide_headers[0])
    ws.cell(row=guide_header_row, column=2, value=guide_headers[1])
    ws.cell(row=guide_header_row, column=3, value=guide_headers[2])
    ws.merge_cells(start_row=guide_header_row, start_column=3, end_row=guide_header_row, end_column=4)
    for c_idx in range(1, 5):
        cell = ws.cell(row=guide_header_row, column=c_idx)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_CELL

    for g_offset, (col_name, category, desc) in enumerate(FIELD_GUIDE_ROWS, start=1):
        r = guide_header_row + g_offset
        ws.cell(row=r, column=1, value=col_name).font = FONT_BOLD
        ws.cell(row=r, column=2, value=category).font = FONT_BODY
        ws.cell(row=r, column=3, value=desc).font = FONT_BODY
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        for c_idx in range(1, 5):
            cell = ws.cell(row=r, column=c_idx)
            cell.border = BORDER_CELL
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 30

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 62


def build_report_workbook(result: dict[str, Any]) -> openpyxl.Workbook:
    """建立六工作表 Excel 報表物件（同時涵蓋逐項與整單雙軌邏輯）。"""
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "統計摘要"
    _build_summary_sheet(ws_summary, result["stats"], result["unfixed_orders"])

    ws_item_todo = wb.create_sheet("逐項待發PI明細(By Line Item)")
    _write_df_to_sheet(
        ws_item_todo,
        result["line_item_todo_df"],
        highlight_cols=[COL_ITEM_RELEASE, COL_ORDER_RELEASE, "本項調價處置", "整張訂單PI狀態"],
    )

    ws_unissued = wb.create_sheet("整單待發PI清單(直客整單)")
    _write_df_to_sheet(
        ws_unissued,
        result["unissued_orders"],
        highlight_cols=[COL_ORDER_RELEASE, "整張訂單PI狀態", "訂單調價處置"],
    )

    ws_price = wb.create_sheet("需改新價與效期延長清單")
    _write_df_to_sheet(
        ws_price,
        result["price_action_df"],
        highlight_cols=[COL_ITEM_RELEASE, COL_ORDER_RELEASE, "本項調價處置", "整張訂單PI狀態"],
    )

    ws_orders = wb.create_sheet("全部訂單彙總")
    _write_df_to_sheet(
        ws_orders,
        result["order_summary"],
        highlight_cols=[COL_ORDER_RELEASE, "整張訂單PI狀態", "訂單調價處置"],
    )

    ws_detail = wb.create_sheet("原始明細_含PI與調價狀態")
    _write_df_to_sheet(
        ws_detail,
        result["detail_df"],
        highlight_cols=[COL_ITEM_RELEASE, COL_ORDER_RELEASE, "整張訂單PI狀態", "訂單調價處置", "本項調價處置"],
    )
    return wb


def export_report(result: dict[str, Any], output_path: Path) -> None:
    """輸出六工作表 Excel 報表至指定路徑。"""
    wb = build_report_workbook(result)
    wb.save(output_path)


def export_report_bytes(result: dict[str, Any]) -> bytes:
    """輸出六工作表 Excel 報表並回傳位元組內容（供 Streamlit 下載使用）。"""
    wb = build_report_workbook(result)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def find_default_input(base_dir: Path) -> Path:
    """在指定資料夾中自動尋找 Backlog Excel 檔案（排除結果檔、設定表、回寫清單與紀錄表）。"""
    excluded_keywords = ("_pi判斷結果", "pi產出與回寫清單", "pi自動產檔設定表")

    def _is_valid_candidate(p: Path) -> bool:
        if p.name.startswith("~$"):
            return False
        low = p.stem.lower()
        return not any(k in low for k in excluded_keywords)

    candidates = [
        p
        for p in sorted(base_dir.glob("*.xlsx"), key=lambda x: x.stat().st_mtime, reverse=True)
        if _is_valid_candidate(p) and "backlog" in p.stem.lower()
    ]
    if not candidates:
        candidates = [
            p
            for p in sorted(base_dir.glob("*.xlsx"), key=lambda x: x.stat().st_mtime, reverse=True)
            if _is_valid_candidate(p)
        ]
    if not candidates:
        raise FileNotFoundError(f"在 {base_dir} 找不到可處理的 .xlsx 檔案。")
    return candidates[0]


def main() -> None:
    parser = argparse.ArgumentParser(description="依據 SAP Backlog 報表判斷人工 PI 狀態與 2027 調價／效期延長需求")
    parser.add_argument("input_file", nargs="?", help="Backlog Excel 檔案路徑（省略時自動讀取目前資料夾最新 Backlog 檔案）")
    parser.add_argument("-o", "--output", help="輸出 Excel 檔案路徑（預設為 <原檔名>_PI判斷結果.xlsx）")
    parser.add_argument("--sheet", help="指定 Backlog 工作表名稱（預設自動偵測第一個含資料工作表）")
    parser.add_argument("--manual-log", help="人工 PI 已發送紀錄表 Excel 路徑（例如 SharePoint 同步之 人工PI紀錄表.xlsx）")
    parser.add_argument("--manual-sheet", help="指定人工 PI 紀錄表工作表名稱（預設自動偵測含 SO / Item 欄位之工作表）")
    parser.add_argument("--manual-order-col", help="人工 PI 紀錄表之訂單號欄位名稱（省略時自動偵測）")
    parser.add_argument("--manual-item-col", help="人工 PI 紀錄表之項次欄位名稱（省略時自動偵測；傳入 __WHOLE_ORDER__ 整單比對）")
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

    manual_log_path = Path(args.manual_log) if args.manual_log else None
    if manual_log_path and not manual_log_path.exists():
        raise FileNotFoundError(f"找不到人工 PI 紀錄表：{manual_log_path}")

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
        manual_log_source=manual_log_path,
        manual_log_sheet=args.manual_sheet,
        manual_order_col=args.manual_order_col,
        manual_item_col=args.manual_item_col,
    )
    export_report(result, output_path)

    s = result["stats"]
    print(f"來源檔案：{s['source_file']}（工作表：{s['sheet_name']}）")
    if s["manual_log_file"]:
        print(
            f"人工PI紀錄表：{s['manual_log_file']}（工作表：{s['manual_log_sheet']}，"
            f"欄位：{s['manual_log_order_col']} + {s['manual_log_item_col'] or '整張訂單'}，共 {s['manual_log_entries']} 筆）"
        )
    print(f"停止自動發PI起日：{s['auto_pi_stop_date'] or '未啟用'} ｜ 排除非訂單列：{s['excluded_rows']} 筆")
    print(f"有效訂單總數：{s['total_orders']} 張（{s['valid_line_items']} 筆 Line item）")
    print(
        f"  [邏輯一｜逐項 By Line Item] 可發PI：{s['item_can_send_count']} 筆（涉及 {s['item_can_send_orders']} 張單） ｜ "
        f"不可發PI：{s['item_blocked_count']} 筆（涉及 {s['item_blocked_orders']} 張單） ｜ "
        f"已發人工PI：{s['item_manual_sent_count']} 筆 ｜ 已發Auto PI：{s['item_auto_sent_count']} 筆"
    )
    print(
        f"  [邏輯二｜整單 直客全項齊發] 可發PI：{s['can_send_pi_orders']} 張 ｜ 不可發PI：{s['blocked_pi_orders']} 張 ｜ "
        f"已發人工PI：{s['manual_sent_orders']} 張（另有 {s['partial_manual_sent_orders']} 張部分已發） ｜ "
        f"已發Auto PI：{s['issued_orders']} 張"
    )
    print(
        f"  [雙邏輯差異] 逐項可發PI但整單被擋：{s['diff_can_send_items']} 筆（涉及 {s['diff_can_send_orders']} 張單）"
    )
    print(
        f"  [2027調價] 需改新價：{s['reprice_items']} 筆（{s['reprice_orders']} 張單） ｜ "
        f"需延長效期/改新價：{s['extend_quote_items']} 筆（{s['extend_quote_orders']} 張單） ｜ "
        f"待回單/查效期：{s['pending_price_items']} 筆（{s['pending_price_orders']} 張單） ｜ "
        f"已套用新價免改：{s['applied_new_price_items']} 筆"
    )
    print(f"結果已輸出：{output_path}")


if __name__ == "__main__":
    main()
