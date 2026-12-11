"""自動製作客戶別人工 PI（Excel COM 套表 + PDF 匯出）並建立 Classic Outlook 草稿工具。

設計原則：
1. 完全承接 `check_pi_status.py` 之逐項放行邏輯（By Line Item：`可否發PI_逐項(By Line Item) == "可發PI"`），
   已自動排除 11/30 前 Auto PI、人工 PI 紀錄表已核銷項次、缺交期項次，以及 2027 需改新價／需延長效期項次。
2. 每個客戶自動掃描 `PI weekly\\<客戶資料夾>` 內檔名日期（YYYYMMDD）最新之 `.xls` / `.xlsx` 範本，
   僅唯讀複製並替換明細區，保留原表頭、Logo、條款頁、格式與頁尾圖片位置，另存新版 `.xls` 並匯出 `.pdf`。
3. 透過本機 Classic Outlook COM 建立「草稿（Drafts）」（夾帶 PDF 附件、自動帶入 To / CC / 主旨 / 公版英文內文，
   並保留使用者 Outlook 預設簽名檔）；本程式預設絕不自動寄出，避免誤寄風險。
4. 同步產出「待回寫人工 PI 紀錄表」清單（對齊 `for vlookup / 發送日期 / SO / Item No.` 格式），方便寄信後回貼核銷。
"""

from __future__ import annotations

import argparse
from datetime import date, datetime, timedelta
import json
from pathlib import Path
import re
import subprocess
import tempfile
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

import check_pi_status as cps


DEFAULT_CONFIG_JSON = "pi_local_config.json"
DEFAULT_CONFIG_XLSX = "PI自動產檔設定表.xlsx"
DEFAULT_BLOCKED_HISTORY_JSON = "pi_blocked_history.json"

DEFAULT_EMAIL_BODY_LINES = [
    "Dear all,",
    "",
    "Please find the attached Order Confirmation for your reference.",
    "In the meantime, you can check the delivery date via E-order.",
    'For any orders still marked as "To Be Confirmed," the delivery date will be updated daily.',
    "Thank you.",
]

FILL_HEADER = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
FILL_OK = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
FILL_WARN = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
FILL_ERR = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
FONT_HEADER = Font(name="Microsoft JhengHei", size=10, bold=True, color="FFFFFF")
FONT_BODY = Font(name="Microsoft JhengHei", size=10)
FONT_BOLD = Font(name="Microsoft JhengHei", size=10, bold=True)
THIN_SIDE = Side(border_style="thin", color="D9D9D9")
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _run_powershell_script(ps_code: str, payload: dict[str, Any] | None = None) -> dict[str, Any]:
    """以暫存檔執行 PowerShell COM 腳本並以 UTF-8 JSON 交換資料，避免命令列跳脫與編碼問題。"""
    with tempfile.TemporaryDirectory(prefix="pi_auto_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        ps_file = tmp_path / "run.ps1"
        in_file = tmp_path / "input.json"
        out_file = tmp_path / "output.json"

        if payload is not None:
            in_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

        wrapped = (
            "$ErrorActionPreference = 'Stop'\n"
            "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\n"
            f"$InputJsonPath = '{str(in_file)}'\n"
            f"$OutputJsonPath = '{str(out_file)}'\n"
            + ps_code
        )
        # 以 UTF-8 BOM 寫入 .ps1，確保 Windows PowerShell 5.1 正確解析中文路徑與字元
        ps_file.write_bytes(b"\xef\xbb\xbf" + wrapped.encode("utf-8"))

        proc = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File", str(ps_file)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if proc.returncode != 0:
            err_msg = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(f"PowerShell COM 執行失敗（exit={proc.returncode}）：{err_msg}")

        if out_file.exists():
            raw = out_file.read_text(encoding="utf-8-sig").strip()
            return json.loads(raw) if raw else {}
        return {"stdout": proc.stdout}


def _extract_date_token(stem: str) -> str:
    """從檔名擷取最後一組 YYYYMMDD 日期，無則回傳空字串。"""
    matches = re.findall(r"(20\d{6})", stem)
    return matches[-1] if matches else ""


def find_latest_client_template(client_dir: Path) -> Path | None:
    """在客戶資料夾中尋找日期最新（優先檔名 YYYYMMDD，其次修改時間）的 .xls / .xlsx 範本。"""
    if not client_dir.exists() or not client_dir.is_dir():
        return None
    candidates = [
        f
        for f in client_dir.iterdir()
        if f.is_file()
        and f.suffix.lower() in (".xls", ".xlsx")
        and not f.name.startswith("~$")
    ]
    if not candidates:
        return None
    candidates.sort(
        key=lambda p: (_extract_date_token(p.stem) or "00000000", p.stat().st_mtime),
        reverse=True,
    )
    return candidates[0]


def build_target_stem(template_stem: str, target_yyyymmdd: str) -> str:
    """繼承舊範本檔名前綴並替換為目標日期（YYYYMMDD），同時剝除前版殘留之 _v2 等流水尾碼。"""
    cleaned = re.sub(r"_v\d+$", "", template_stem, flags=re.IGNORECASE)
    if re.search(r"20\d{6}", cleaned):
        # 替換最後一組 8 碼日期
        parts = list(re.finditer(r"20\d{6}", cleaned))
        last = parts[-1]
        return cleaned[: last.start()] + target_yyyymmdd + cleaned[last.end() :]
    return f"{cleaned}_{target_yyyymmdd}"


def resolve_non_conflicting_paths(
    output_dir: Path, stem: str, ext: str, overwrite: bool = False
) -> tuple[Path, Path, str]:
    """避免覆蓋既有檔案；若同名已存在且未啟用 overwrite，自動加上 _v2、_v3 流水號。"""
    output_dir.mkdir(parents=True, exist_ok=True)
    xls_path = output_dir / f"{stem}{ext}"
    pdf_path = output_dir / f"{stem}.pdf"
    if overwrite or (not xls_path.exists() and not pdf_path.exists()):
        return xls_path, pdf_path, stem

    ver = 2
    while True:
        v_stem = f"{stem}_v{ver}"
        v_xls = output_dir / f"{v_stem}{ext}"
        v_pdf = output_dir / f"{v_stem}.pdf"
        if not v_xls.exists() and not v_pdf.exists():
            return v_xls, v_pdf, v_stem
        ver += 1


def scan_outlook_sent_pi_recipients(max_scan: int = 800) -> dict[str, dict[str, Any]]:
    """唯讀掃描本機 Classic Outlook 已寄件備份中最近寄出的 PI 信件，擷取各客戶 To / CC。"""
    ps_code = r"""
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace("MAPI")
$sent = $ns.GetDefaultFolder(5)
$items = $sent.Items
$items.Sort("[SentOn]", $true)

$found = @{}
$scanned = 0
foreach ($item in $items) {
    $scanned++
    if ($scanned -gt $MAX_SCAN) { break }
    if ($item.Class -ne 43) { continue }
    $subj = [string]$item.Subject
    if ($subj -match "^PI[-_ ]+(.+?)_(20\d{6})") {
        $custKey = $matches[1].Trim()
        $normKey = ($custKey -replace "[^A-Za-z0-9]", "").ToLower()
        if (-not $found.ContainsKey($normKey)) {
            $toList = @()
            $ccList = @()
            $toSeen = @{}
            $ccSeen = @{}
            $PR_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
            foreach ($r in $item.Recipients) {
                $addr = [string]$r.Address
                if ($addr -like "/O=*" -or $addr -like "/o=*") {
                    $resolved = $null
                    try {
                        if ($r.AddressEntry) {
                            $resolved = $r.AddressEntry.PropertyAccessor.GetProperty($PR_SMTP)
                        }
                    } catch {}
                    if (-not $resolved) {
                        try {
                            $ex = $r.AddressEntry.GetExchangeUser()
                            if ($ex -and $ex.PrimarySmtpAddress) { $resolved = [string]$ex.PrimarySmtpAddress }
                        } catch {}
                    }
                    if (-not $resolved) {
                        try {
                            $dl = $r.AddressEntry.GetExchangeDistributionList()
                            if ($dl -and $dl.PrimarySmtpAddress) { $resolved = [string]$dl.PrimarySmtpAddress }
                        } catch {}
                    }
                    if ($resolved) { $addr = [string]$resolved }
                }
                $addr = $addr.Trim()
                $key = $addr.ToLower()
                if (-not $addr) { continue }
                if ($r.Type -eq 1 -and -not $toSeen.ContainsKey($key)) {
                    $toSeen[$key] = $true
                    $toList += $addr
                } elseif ($r.Type -eq 2 -and -not $ccSeen.ContainsKey($key)) {
                    $ccSeen[$key] = $true
                    $ccList += $addr
                }
            }
            $found[$normKey] = @{
                raw_key   = $custKey
                subject   = $subj
                sent_on   = $item.SentOn.ToString("yyyy-MM-dd HH:mm")
                to_email  = ($toList -join "; ")
                cc_email  = ($ccList -join "; ")
            }
        }
    }
}
$found | ConvertTo-Json -Depth 5 | Set-Content -Path $OutputJsonPath -Encoding UTF8
""".replace("$MAX_SCAN", str(int(max_scan)))
    return _run_powershell_script(ps_code)


def _norm_key(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def _extract_pi_prefix_from_stem(stem: str) -> str:
    """從範本檔名（例如 PI-ClientA_20261204）擷取客戶前綴字串。"""
    m = re.match(r"^PI[-_ ]+(.+?)_20\d{6}", stem, flags=re.IGNORECASE)
    return m.group(1).strip() if m else ""


def _match_folder_and_outlook(
    customer_name: str,
    sold_to_name: str,
    folder_names: list[str],
    outlook_map: dict[str, dict[str, Any]],
    pi_weekly_dir: Path | None = None,
) -> tuple[str, dict[str, Any] | None]:
    """依正規化客戶簡稱、範本檔名前綴與前綴相似度比對 PI weekly 子資料夾與 Outlook 歷史寄信紀錄。"""
    candidates = [customer_name, sold_to_name]
    folder_norm = {f: _norm_key(f) for f in folder_names}

    matched_folder = ""
    for cand in candidates:
        cn = _norm_key(cand)
        if not cn:
            continue
        for fname, fn in folder_norm.items():
            if fn == cn:
                matched_folder = fname
                break
        if matched_folder:
            break
    if not matched_folder:
        for cand in candidates:
            cn = _norm_key(cand)
            if len(cn) < 3:
                continue
            for fname, fn in folder_norm.items():
                if len(fn) >= 3 and (fn in cn or cn in fn):
                    matched_folder = fname
                    break
            if matched_folder:
                break

    # 若已找到資料夾，先擷取其最新範本檔名前綴（與 Outlook 主旨一致度最高）
    tpl_prefix = ""
    if matched_folder and pi_weekly_dir is not None:
        latest_tpl = find_latest_client_template(pi_weekly_dir / matched_folder)
        if latest_tpl:
            tpl_prefix = _extract_pi_prefix_from_stem(latest_tpl.stem)

    # 比對 Outlook 紀錄
    matched_mail = None
    search_keys = [
        _norm_key(tpl_prefix),
        _norm_key(matched_folder),
        _norm_key(customer_name),
        _norm_key(sold_to_name),
    ]
    for sk in search_keys:
        if not sk:
            continue
        if sk in outlook_map:
            matched_mail = outlook_map[sk]
            break
    if not matched_mail:
        for sk in search_keys:
            if len(sk) < 4:
                continue
            for ok, ov in outlook_map.items():
                if sk in ok or ok in sk or (len(sk) >= 5 and len(ok) >= 5 and sk[:4] == ok[:4] and sk[-3:] == ok[-3:]):
                    matched_mail = ov
                    break
            if matched_mail:
                break

    return matched_folder, matched_mail


def init_local_config(
    pi_weekly_dir: Path,
    manual_log_path: Path | None,
    backlog_path: Path | None,
    config_xlsx_path: Path,
    config_json_path: Path,
    op_filter: str | None = None,
    scan_outlook: bool = True,
) -> dict[str, Any]:
    """初始化本機設定檔（pi_local_config.json 與 PI自動產檔設定表.xlsx）。"""
    if not pi_weekly_dir.exists():
        raise FileNotFoundError(f"找不到 PI weekly 資料夾：{pi_weekly_dir}")

    # 列出含 .xls / .xlsx 範本的客戶資料夾（排除純清單夾）
    client_folders: list[str] = []
    for p in sorted(pi_weekly_dir.iterdir()):
        if not p.is_dir():
            continue
        if re.match(r"^\d{4}", p.name):
            continue
        if find_latest_client_template(p) is not None:
            client_folders.append(p.name)

    outlook_map = scan_outlook_sent_pi_recipients() if scan_outlook else {}

    # 從 Backlog 取得實際 Sold-to pt -> Sold-to Name(F) 對照
    backlog_cust_map: dict[str, str] = {}
    if backlog_path and backlog_path.exists():
        df_b = pd.read_excel(backlog_path).dropna(subset=[cps.DEFAULT_ORDER_COL])
        if "Sold-to pt" in df_b.columns and "Sold-to Name(F)" in df_b.columns:
            for code, cname in df_b[["Sold-to pt", "Sold-to Name(F)"]].drop_duplicates().itertuples(index=False, name=None):
                c_str = str(code).strip()
                if c_str and c_str.lower() != "nan":
                    backlog_cust_map[c_str] = str(cname).strip()

    # 從紀錄表的 Master 工作表讀取 PDF 客戶（若存在）
    master_pdf_rows: dict[str, dict[str, str]] = {}
    if manual_log_path and manual_log_path.exists():
        wb_m = openpyxl.load_workbook(manual_log_path, read_only=True, data_only=True)
        has_master = "Master" in wb_m.sheetnames
        wb_m.close()
        if has_master:
            # 自動找含 Customer Code 的表頭列
            raw_m = pd.read_excel(manual_log_path, sheet_name="Master", header=None)
            hdr_idx = 0
            for idx_r in range(min(5, len(raw_m))):
                row_txt = " ".join(str(v or "").lower() for v in raw_m.iloc[idx_r].tolist())
                if "customer code" in row_txt:
                    hdr_idx = idx_r
                    break
            df_m = pd.read_excel(manual_log_path, sheet_name="Master", header=hdr_idx)
            if "Customer Code" in df_m.columns and "發送方式" in df_m.columns:
                for _, r in df_m.iterrows():
                    code = str(r.get("Customer Code", "")).strip()
                    method = str(r.get("發送方式", "")).strip().upper()
                    op = str(r.get("OP", "")).strip()
                    cname = str(r.get("Customer", "")).strip()
                    if not code or code.lower() == "nan" or method != "PDF":
                        continue
                    if op_filter and op.lower() != op_filter.lower():
                        continue
                    master_pdf_rows[code] = {"customer": cname, "op": op, "method": method}

    # 合併 Backlog 中的客戶與 Master PDF 客戶：
    # 1. 所有在 Master 篩出的 PDF 客戶
    # 2. Backlog 中存在且在 PI weekly 有專屬範本資料夾的客戶（例如未列於 Master 的 PDF 客戶）
    all_codes: dict[str, dict[str, str]] = {}
    for code, info in master_pdf_rows.items():
        all_codes[code] = {
            "customer": info["customer"],
            "sold_to": backlog_cust_map.get(code, ""),
            "op": info["op"],
            "source": "Master(PDF)",
        }
    for code, sold_to in backlog_cust_map.items():
        if code in all_codes:
            continue
        folder, mail_info = _match_folder_and_outlook(
            sold_to, sold_to, client_folders, outlook_map, pi_weekly_dir=pi_weekly_dir
        )
        if folder and mail_info:
            all_codes[code] = {
                "customer": folder,
                "sold_to": sold_to,
                "op": op_filter or "",
                "source": "Backlog+PI資料夾+Outlook",
            }

    records: list[dict[str, Any]] = []
    for code in sorted(all_codes.keys()):
        info = all_codes[code]
        folder, mail_info = _match_folder_and_outlook(
            info["customer"], info["sold_to"], client_folders, outlook_map, pi_weekly_dir=pi_weekly_dir
        )
        latest_tpl = find_latest_client_template(pi_weekly_dir / folder) if folder else None
        to_email = mail_info["to_email"] if mail_info else ""
        cc_email = mail_info["cc_email"] if mail_info else ""
        last_sent = mail_info["sent_on"] if mail_info else ""
        last_subj = mail_info["subject"] if mail_info else ""

        enabled = "Y" if (folder and latest_tpl and to_email) else "N"
        note_parts = []
        if not folder:
            note_parts.append("找不到對應 PI weekly 資料夾")
        elif not latest_tpl:
            note_parts.append("資料夾內無 .xls/.xlsx 範本")
        if not to_email:
            note_parts.append("請補填 To_Email")
        if last_sent:
            note_parts.append(f"自動同步自 Outlook ({last_sent} {last_subj})")

        records.append(
            {
                "啟用自動產檔(Y/N)": enabled,
                "客戶類型": "一般(逐項)",
                "Customer Code": code,
                "客戶簡稱": info["customer"],
                "Sold-to Name(F)": info["sold_to"],
                "PI資料夾名稱": folder,
                "最新範本參考": latest_tpl.name if latest_tpl else "",
                "To_Email": to_email,
                "CC_Email": cc_email,
                "OP": info["op"],
                "來源標記": info["source"],
                "備註": "；".join(note_parts),
            }
        )

    # 寫出 PI自動產檔設定表.xlsx（含使用說明頁）
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "客戶設定"
    headers = list(records[0].keys()) if records else [
        "啟用自動產檔(Y/N)", "客戶類型", "Customer Code", "客戶簡稱", "Sold-to Name(F)",
        "PI資料夾名稱", "最新範本參考", "To_Email", "CC_Email", "OP", "來源標記", "備註",
    ]
    ws.append(headers)
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_CELL
    for r_idx, rec in enumerate(records, start=2):
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(r_idx, c_idx, rec[h])
            cell.font = FONT_BOLD if h in ("啟用自動產檔(Y/N)", "Customer Code") else FONT_BODY
            cell.border = BORDER_CELL
            if h == "啟用自動產檔(Y/N)":
                cell.fill = FILL_OK if rec[h] == "Y" else FILL_WARN
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h == "客戶類型":
                cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(len(records) + 1, 1)}"
    widths = [18, 18, 15, 16, 30, 18, 28, 44, 34, 10, 22, 42]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws_guide = wb.create_sheet("設定說明")
    guide_rows = [
        ("欄位名稱", "說明"),
        ("啟用自動產檔(Y/N)", "填入 Y 才會自動製作 PI 與建立 Outlook 草稿；填入 N 則不自動產檔。"),
        ("客戶類型", "「一般(逐項)」搭配啟用=Y 會自動產出 PI 與草稿；「直客(整單提醒)」不自動產檔，但每次執行皆會依整單齊發邏輯檢查並提醒可發 PI 之訂單。"),
        ("Customer Code", "對應 SAP Backlog 的 Sold-to pt 客戶代號（必填，不可重複）。"),
        ("PI資料夾名稱", "對應 PI weekly 資料夾內的子資料夾名稱，程式會自動抓取該夾內最新日期 .xls 範本。"),
        ("To_Email / CC_Email", "多組 Email 請使用半形分號「;」分隔。可隨時手動修改，無須改程式碼。"),
        ("安全機制", "本工具僅建立 Outlook 草稿（Drafts），絕不會自動寄出；請於 Outlook 草稿匣確認無誤後再寄送。"),
    ]
    for r_idx, (k, v) in enumerate(guide_rows, start=1):
        ws_guide.cell(r_idx, 1, k).font = FONT_HEADER if r_idx == 1 else FONT_BOLD
        ws_guide.cell(r_idx, 2, v).font = FONT_HEADER if r_idx == 1 else FONT_BODY
        if r_idx == 1:
            ws_guide.cell(r_idx, 1).fill = FILL_HEADER
            ws_guide.cell(r_idx, 2).fill = FILL_HEADER
        ws_guide.cell(r_idx, 1).border = BORDER_CELL
        ws_guide.cell(r_idx, 2).border = BORDER_CELL
    ws_guide.column_dimensions["A"].width = 24
    ws_guide.column_dimensions["B"].width = 86

    wb.save(config_xlsx_path)

    local_cfg = {
        "pi_weekly_dir": str(pi_weekly_dir),
        "manual_log_path": str(manual_log_path) if manual_log_path else "",
        "config_xlsx_path": str(config_xlsx_path),
        "save_into_client_folder": True,
        "create_outlook_drafts": True,
        "email_body_lines": DEFAULT_EMAIL_BODY_LINES,
    }
    config_json_path.write_text(json.dumps(local_cfg, ensure_ascii=False, indent=2), encoding="utf-8")

    return {
        "config_xlsx": str(config_xlsx_path),
        "config_json": str(config_json_path),
        "total_clients": len(records),
        "enabled_clients": sum(1 for r in records if r["啟用自動產檔(Y/N)"] == "Y"),
    }


def load_client_directory(config_xlsx_path: Path) -> dict[str, dict[str, Any]]:
    """讀取本機 PI自動產檔設定表.xlsx，回傳 Customer Code -> 設定字典。"""
    if not config_xlsx_path.exists():
        raise FileNotFoundError(
            f"找不到客戶設定表：{config_xlsx_path}。請先執行 --init-config 建立設定表。"
        )
    df = pd.read_excel(config_xlsx_path, sheet_name="客戶設定")
    directory: dict[str, dict[str, Any]] = {}
    for _, r in df.iterrows():
        code = str(r.get("Customer Code", "")).strip()
        if not code or code.lower() == "nan":
            continue
        raw_type = "" if pd.isna(r.get("客戶類型")) else str(r.get("客戶類型")).strip()
        client_type = raw_type or "一般(逐項)"
        is_direct = ("直客" in client_type) or ("整單" in client_type)
        directory[code] = {
            "enabled": str(r.get("啟用自動產檔(Y/N)", "")).strip().upper(),
            "client_type": client_type,
            "is_direct": is_direct,
            "customer_short": "" if pd.isna(r.get("客戶簡稱")) else str(r.get("客戶簡稱")).strip(),
            "sold_to_name": "" if pd.isna(r.get("Sold-to Name(F)")) else str(r.get("Sold-to Name(F)")).strip(),
            "folder_name": "" if pd.isna(r.get("PI資料夾名稱")) else str(r.get("PI資料夾名稱")).strip(),
            "to_email": "" if pd.isna(r.get("To_Email")) else str(r.get("To_Email")).strip(),
            "cc_email": "" if pd.isna(r.get("CC_Email")) else str(r.get("CC_Email")).strip(),
        }
    return directory


def _batch_generate_pi_files_via_excel_com(jobs: list[dict[str, Any]]) -> dict[str, Any]:
    """啟動單一 Excel COM 執行個體，批次套表產出 .xls 與 .pdf（自動永久內嵌連結簽名圖並鎖定簽名位置）。"""
    ps_code = r"""
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$payload = Get-Content -Path $InputJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
$results = @()

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    foreach ($job in $payload.jobs) {
        $entry = @{
            customer_code = $job.customer_code
            status        = "OK"
            message       = ""
            xls_path      = $job.target_xls
            pdf_path      = $job.target_pdf
        }
        try {
            $outDir = Split-Path -Path $job.target_xls -Parent
            if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
            Copy-Item -Path $job.template_path -Destination $job.target_xls -Force

            $wb = $excel.Workbooks.Open($job.target_xls, $null, $false)
            try {
                $ws = $wb.Worksheets.Item(1)
                $used = $ws.UsedRange
                $maxR = [Math]::Min($used.Rows.Count + $used.Row - 1, 250)

                # 1. 動態偵測明細表頭列（A 欄含 Conf. delivery date 且 C 欄含 Sales documents）
                $headerRow = -1
                for ($r = 1; $r -le [Math]::Min($maxR, 50); $r++) {
                    $aTxt = ([string]$ws.Cells.Item($r, 1).Text).Trim().ToLower()
                    $cTxt = ([string]$ws.Cells.Item($r, 3).Text).Trim().ToLower()
                    if ($aTxt -like "*delivery date*" -and $cTxt -like "*sales*") {
                        $headerRow = $r
                        break
                    }
                }
                if ($headerRow -lt 0) {
                    throw "範本找不到明細標題列（預期 A 欄含 delivery date、C 欄含 Sales）"
                }

                # 2. 動態偵測簽名區（含 Authorized 與 Signature 的列）
                $sigAuthRow = -1
                for ($r = $headerRow + 1; $r -le $maxR; $r++) {
                    for ($c = 1; $c -le 12; $c++) {
                        $t = ([string]$ws.Cells.Item($r, $c).Text).Trim().ToLower()
                        if ($t -like "*authorized*signature*") {
                            $sigAuthRow = $r
                            break
                        }
                    }
                    if ($sigAuthRow -gt 0) { break }
                }
                if ($sigAuthRow -lt 0) {
                    throw "範本找不到表尾簽名列（Authorized Signature）"
                }

                # 簽名公司名稱列在 Authorized Signature 上方 3 列，其上方保留 2 列空白列
                $sigCompanyRow = $sigAuthRow - 3
                $dataStart = $headerRow + 1
                $dataEnd = $sigCompanyRow - 3
                if ($dataEnd -lt $dataStart) { $dataEnd = $dataStart }

                $oldCount = $dataEnd - $dataStart + 1
                $items = @($job.items)
                $newCount = $items.Count
                if ($newCount -le 0) { throw "明細筆數為 0" }

                # 3. 將外部連結簽名圖（Type=11 msoLinkedPicture）自動轉為永久內嵌圖片（Type=13 msoPicture），
                #    避免開啟 .xls 或預覽時出現灰色破圖佔位框；同時記錄簽名圖相對列高偏移以防增刪列後跑位。
                $sigAnchorBaseTop = [double]$ws.Rows.Item($sigCompanyRow + 1).Top
                $sigShapeList = @()
                $linkedShapes = @()
                foreach ($shp in $ws.Shapes) {
                    try {
                        if ($shp.Type -eq 11) { $linkedShapes += $shp }
                    } catch {}
                }
                foreach ($lshp in $linkedShapes) {
                    try {
                        $sLeft = [double]$lshp.Left
                        $sTop = [double]$lshp.Top
                        $sWidth = [double]$lshp.Width
                        $sHeight = [double]$lshp.Height
                        $sRow = [int]$lshp.TopLeftCell.Row
                        [System.Windows.Forms.Clipboard]::Clear()
                        $lshp.CopyPicture(1, 2) | Out-Null # xlScreen=1, xlBitmap=2
                        Start-Sleep -Milliseconds 150
                        $clipImg = [System.Windows.Forms.Clipboard]::GetImage()
                        if ($null -ne $clipImg) {
                            $tmpPng = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "pi_sig_$([guid]::NewGuid().ToString('N')).png")
                            $clipImg.Save($tmpPng, [System.Drawing.Imaging.ImageFormat]::Png)
                            $clipImg.Dispose()
                            $lshp.Delete()
                            $embShp = $ws.Shapes.AddPicture($tmpPng, 0, -1, $sLeft, $sTop, $sWidth, $sHeight)
                            $embShp.Placement = 2
                            Remove-Item $tmpPng -Force -ErrorAction SilentlyContinue
                            if ($sRow -ge ($sigCompanyRow - 1) -and $sRow -le ($sigAuthRow + 1)) {
                                $sigShapeList += @{ shape = $embShp; offset = ($sTop - $sigAnchorBaseTop); left = $sLeft }
                            }
                        }
                    } catch {}
                }

                # 保護明細區下方所有圖片（如第二頁 Logo 與已內嵌簽名圖）：設為 xlMove (2)，避免變形
                foreach ($shp in $ws.Shapes) {
                    try {
                        $rIdx = [int]$shp.TopLeftCell.Row
                        if ($rIdx -gt $dataStart) {
                            $shp.Placement = 2
                        }
                        if ($rIdx -ge ($sigCompanyRow - 1) -and $rIdx -le ($sigAuthRow + 1)) {
                            $alreadyTracked = $false
                            foreach ($itemTracked in $sigShapeList) {
                                if ($itemTracked.shape.Name -eq $shp.Name) { $alreadyTracked = $true; break }
                            }
                            if (-not $alreadyTracked) {
                                $sigShapeList += @{ shape = $shp; offset = ([double]$shp.Top - $sigAnchorBaseTop); left = [double]$shp.Left }
                            }
                        }
                    } catch {}
                }

                # 4. 動態增刪明細列數，保留第 1 筆明細列之字體、邊框與數字格式
                if ($newCount -gt $oldCount) {
                    $diff = $newCount - $oldCount
                    $ws.Rows.Item($dataStart).Copy() | Out-Null
                    $ws.Range("$($dataStart + 1):$($dataStart + $diff)").Insert(-4121) | Out-Null
                } elseif ($newCount -lt $oldCount) {
                    $delStart = $dataStart + $newCount
                    $ws.Range("$($delStart):$($dataEnd)").EntireRow.Delete(-4162) | Out-Null
                }

                # 4b. 精準校準簽名圖位置至新簽名欄正中，避免增刪多列後簽名跑位
                $newSigCompanyRow = $sigCompanyRow + ($newCount - $oldCount)
                $newSigBaseTop = [double]$ws.Rows.Item($newSigCompanyRow + 1).Top
                foreach ($tracked in $sigShapeList) {
                    try {
                        $tracked.shape.Top = $newSigBaseTop + [double]$tracked.offset
                        $tracked.shape.Left = [double]$tracked.left
                    } catch {}
                }

                # 5. 寫入 9 欄明細資料
                for ($i = 0; $i -lt $newCount; $i++) {
                    $rowNum = $dataStart + $i
                    $it = $items[$i]

                    # A: Conf. delivery date
                    if ($it.deliv_date) {
                        $dt = [datetime]::ParseExact($it.deliv_date, "yyyy-MM-dd", $null)
                        $ws.Cells.Item($rowNum, 1).Value2 = $dt.ToOADate()
                    } else {
                        $ws.Cells.Item($rowNum, 1).Value2 = ""
                    }
                    # B: PO No.（純文字避免科學記號）
                    $cPo = $ws.Cells.Item($rowNum, 2)
                    $cPo.NumberFormat = "@"
                    $cPo.Value2 = [string]$it.po_no
                    # C: Sales documents（純文字）
                    $cSo = $ws.Cells.Item($rowNum, 3)
                    $cSo.NumberFormat = "@"
                    $cSo.Value2 = [string]$it.sales_doc
                    # D: Item
                    $ws.Cells.Item($rowNum, 4).Value2 = [string]$it.item_no
                    # E: Material Description
                    $ws.Cells.Item($rowNum, 5).Value2 = [string]$it.material_desc
                    # F: Q'ty
                    $ws.Cells.Item($rowNum, 6).Value2 = [double]$it.qty
                    # G: Net price
                    $ws.Cells.Item($rowNum, 7).Value2 = [double]$it.net_price
                    # H: Net Value
                    $ws.Cells.Item($rowNum, 8).Value2 = [double]$it.net_value
                    # I: Cur.
                    $ws.Cells.Item($rowNum, 9).Value2 = [string]$it.curr
                }

                # 6. 儲存新版 Excel 並原樣匯出 PDF（0 = xlTypePDF）
                $wb.Save()
                $wb.ExportAsFixedFormat(0, $job.target_pdf)
            } finally {
                $wb.Close($false)
            }
        } catch {
            $entry.status = "ERROR"
            $entry.message = $_.Exception.Message
        }
        $results += $entry
    }
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}

@{ results = $results } | ConvertTo-Json -Depth 5 | Set-Content -Path $OutputJsonPath -Encoding UTF8
"""
    return _run_powershell_script(ps_code, payload={"jobs": jobs})


def _batch_create_outlook_drafts(draft_jobs: list[dict[str, Any]], open_drafts: bool = False) -> dict[str, Any]:
    """透過 Classic Outlook COM 批次建立草稿（保留使用者預設 HTML 簽名檔，絕不自動寄送）。"""
    ps_code = r"""
$payload = Get-Content -Path $InputJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
$results = @()

$outlook = New-Object -ComObject Outlook.Application

foreach ($job in $payload.jobs) {
    $entry = @{
        customer_code = $job.customer_code
        subject       = $job.subject
        status        = "DRAFT_SAVED"
        message       = ""
    }
    try {
        $mail = $outlook.CreateItem(0) # olMailItem
        # 觸發載入預設 HTML 簽名檔
        $inspector = $mail.GetInspector
        $existingHtml = [string]$mail.HTMLBody

        $bodyHtml = [string]$job.body_html
        if ($existingHtml -match "(?i)(<body[^>]*>)") {
            $mail.HTMLBody = $existingHtml -replace "(?i)(<body[^>]*>)", ('$1' + $bodyHtml)
        } else {
            $mail.HTMLBody = "<html><body>" + $bodyHtml + $existingHtml + "</body></html>"
        }

        $mail.To = [string]$job.to_email
        if ($job.cc_email) { $mail.CC = [string]$job.cc_email }
        $mail.Subject = [string]$job.subject
        $mail.Attachments.Add([string]$job.pdf_path) | Out-Null

        # 僅存至草稿匣，絕不自動呼叫 Send()
        $mail.Save()
        if ($payload.open_drafts) {
            $mail.Display($false)
        }
    } catch {
        $entry.status = "ERROR"
        $entry.message = $_.Exception.Message
    }
    $results += $entry
}

@{ results = $results } | ConvertTo-Json -Depth 5 | Set-Content -Path $OutputJsonPath -Encoding UTF8
"""
    return _run_powershell_script(ps_code, payload={"jobs": draft_jobs, "open_drafts": open_drafts})


def _lines_to_html(lines: list[str]) -> str:
    """將純文字公版內文轉為與 Outlook 預設樣式協調之 HTML 段落。"""
    import html

    parts = []
    for line in lines:
        if line.strip() == "":
            parts.append("<br/>")
        else:
            parts.append(f"{html.escape(line)}<br/>")
    return (
        "<div style='font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000000;'>"
        + "".join(parts)
        + "<br/></div>"
    )


def compute_default_response_window(target_dt: date) -> tuple[date, date, str]:
    """計算當日執行發 PI 應抓取之 Response Date 區間（一律不含當日）。

    - 週一（weekday == 0）：抓取上週五至週日（target_dt - 3 天 ～ target_dt - 1 天，含假日回單）。
    - 週二至週五：僅抓前一日（target_dt - 1 天）。
    """
    if target_dt.weekday() == 0:
        return target_dt - timedelta(days=3), target_dt - timedelta(days=1), "週一規則：抓上週五至週日（含假日回單，不含今日）"
    return target_dt - timedelta(days=1), target_dt - timedelta(days=1), "平日規則：僅抓前一日回單（不含今日）"


def _export_batch_summary_workbook(
    output_path: Path,
    summary_rows: list[dict[str, Any]],
    writeback_rows: list[dict[str, Any]],
    blocked_df: pd.DataFrame,
    out_of_window_df: pd.DataFrame | None = None,
    direct_alert_df: pd.DataFrame | None = None,
) -> None:
    """輸出本批產出摘要、直客可發PI提醒、待回寫人工 PI 紀錄表清單、非今日回覆日與未發備查。"""
    wb = openpyxl.Workbook()
    fill_direct = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")

    # Sheet 1: 本批產出與草稿摘要
    ws1 = wb.active
    ws1.title = "本批產出與草稿摘要"
    s_cols = [
        "Customer Code", "客戶簡稱", "執行狀態", "可發PI筆數", "總金額", "幣別",
        "使用範本", "產出XLS", "產出PDF", "信件主旨", "To_Email", "CC_Email", "說明",
    ]
    ws1.append(s_cols)
    for c in range(1, len(s_cols) + 1):
        cell = ws1.cell(1, c)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.border = BORDER_CELL
    for r_idx, row in enumerate(summary_rows, start=2):
        for c_idx, col in enumerate(s_cols, start=1):
            val = row.get(col, "")
            cell = ws1.cell(r_idx, c_idx, val)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if col == "總金額" and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
            if col == "執行狀態":
                cell.font = FONT_BOLD
                if "完成" in str(val):
                    cell.fill = FILL_OK
                elif "失敗" in str(val):
                    cell.fill = FILL_ERR
                elif "直客提醒" in str(val):
                    cell.fill = fill_direct
                else:
                    cell.fill = FILL_WARN
    ws1.freeze_panes = "A2"
    ws1.auto_filter.ref = f"A1:{get_column_letter(len(s_cols))}{max(len(summary_rows) + 1, 1)}"
    for c_idx, w in enumerate([14, 16, 26, 12, 14, 8, 28, 36, 36, 26, 36, 28, 48], start=1):
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # Sheet 2: 直客_可發PI提醒（不自動產檔，依整單齊發邏輯提醒）
    ws_direct = wb.create_sheet("直客_可發PI提醒")
    if direct_alert_df is not None and not direct_alert_df.empty:
        cps._write_df_to_sheet(
            ws_direct,
            direct_alert_df,
            highlight_cols=[cps.COL_ORDER_RELEASE],
        )
    else:
        ws_direct.append(["本批追蹤之直客目前無可發PI（整單齊發）之訂單"])

    # Sheet 3: 待回寫_人工PI紀錄表（前 4 欄完全對齊 SharePoint Backup Backlog 格式）
    ws2 = wb.create_sheet("待回寫_人工PI紀錄表")
    w_cols = ["for vlookup", "發送日期", "SO", "Item No.", "Customer Code", "客戶簡稱", "Model", "Con Deliv. dat", "Net value", "納入來源"]
    ws2.append(w_cols)
    for c in range(1, len(w_cols) + 1):
        cell = ws2.cell(1, c)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.border = BORDER_CELL
    for r_idx, row in enumerate(writeback_rows, start=2):
        for c_idx, col in enumerate(w_cols, start=1):
            val = row.get(col, "")
            cell = ws2.cell(r_idx, c_idx, val)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if col == "Net value" and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
            if col == "納入來源" and "解鎖" in str(val):
                cell.font = FONT_BOLD
                cell.fill = FILL_WARN
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(w_cols))}{max(len(writeback_rows) + 1, 1)}"
    for c_idx, w in enumerate([16, 13, 12, 10, 14, 16, 28, 14, 14, 28], start=1):
        ws2.column_dimensions[get_column_letter(c_idx)].width = w

    # Sheet 3: 非今日回覆日_未納入本批（可發PI 但 Response Date 不在本批區間，方便檢核是否漏登或留待明日）
    ws3 = wb.create_sheet("非今日回覆日_未納入本批")
    if out_of_window_df is not None and not out_of_window_df.empty:
        cps._write_df_to_sheet(
            ws3,
            out_of_window_df,
            highlight_cols=[cps.COL_ITEM_RELEASE],
        )
    else:
        ws3.append(["無因 Response Date 區間而排除之可發PI 明細"])

    # Sheet 4: PDF客戶_不可發PI明細備查
    ws4 = wb.create_sheet("PDF客戶_不可發PI備查")
    if not blocked_df.empty:
        cps._write_df_to_sheet(
            ws4,
            blocked_df,
            highlight_cols=[cps.COL_ITEM_RELEASE, "本項調價處置"],
        )
    else:
        ws4.append(["本批啟用之 PDF 客戶無不可發PI 明細"])

    wb.save(output_path)


def _make_item_key(so_val: Any, item_val: Any) -> str:
    """正規化 (Sales Doc., Item) 為穩定唯一鍵，避免前導零或 .0 造成比對失誤。"""
    if pd.isna(so_val) or pd.isna(item_val):
        return ""
    so_s = str(so_val).strip().removesuffix(".0")
    it_s = str(item_val).strip().removesuffix(".0")
    if it_s.isdigit():
        it_s = str(int(it_s))
    return f"{so_s}|{it_s}" if (so_s and it_s) else ""


def _is_price_or_quote_block(price_action: Any, block_reason: Any) -> bool:
    """判斷該項次是否因「價格調整」或「報價效期」而被攔截（排除單純缺交期）。"""
    act = "" if pd.isna(price_action) else str(price_action).strip()
    rsn = "" if pd.isna(block_reason) else str(block_reason).strip()
    if act in (cps.ACTION_REPRICE, cps.ACTION_EXTEND_OR_REPRICE):
        return True
    for kw in ("需改新價", "需延長報價效期", "待查報價效期"):
        if kw in rsn or kw in act:
            return True
    return False


def _load_blocked_history(history_path: Path) -> dict[str, Any]:
    """讀取本機歷史價格／報價效期攔截清單（pi_blocked_history.json）。"""
    if not history_path.exists():
        return {"updated_at": "", "records": {}}
    try:
        raw = json.loads(history_path.read_text(encoding="utf-8"))
        if isinstance(raw, dict) and isinstance(raw.get("records"), dict):
            return raw
    except Exception:
        pass
    return {"updated_at": "", "records": {}}


def _save_blocked_history(history_path: Path, data: dict[str, Any]) -> None:
    """寫回本機歷史價格／報價效期攔截清單。"""
    data["updated_at"] = datetime.now().isoformat(timespec="seconds")
    history_path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def run_batch_pi_generation(
    backlog_path: Path,
    pi_weekly_dir: Path,
    config_xlsx_path: Path,
    manual_log_path: Path | None = None,
    target_date_str: str | None = None,
    output_override_dir: Path | None = None,
    create_drafts: bool = True,
    open_drafts: bool = False,
    overwrite: bool = False,
    email_body_lines: list[str] | None = None,
    only_clients: list[str] | None = None,
    resp_from_str: str | None = None,
    resp_to_str: str | None = None,
    filter_response_date: bool = True,
    blocked_history_path: Path | None = None,
) -> dict[str, Any]:
    """端對端執行：篩選逐項可發 PI（含前工作日視窗與前期價格／效期解鎖）→ 套表產製 PDF → 建立 Outlook 草稿 → 產出回寫清單。"""
    target_dt = date.fromisoformat(target_date_str) if target_date_str else date.today()
    target_yyyymmdd = target_dt.strftime("%Y%m%d")
    target_iso = target_dt.strftime("%Y-%m-%d")
    history_path = blocked_history_path or (config_xlsx_path.parent / DEFAULT_BLOCKED_HISTORY_JSON)
    blocked_history = _load_blocked_history(history_path)
    history_records: dict[str, dict[str, Any]] = blocked_history.setdefault("records", {})
    prev_blocked_keys = {
        k for k, rec in history_records.items() if isinstance(rec, dict) and rec.get("status") == "blocked"
    }

    # 決定 Response Date 篩選區間
    if filter_response_date:
        def_start, def_end, def_desc = compute_default_response_window(target_dt)
        win_start = date.fromisoformat(resp_from_str) if resp_from_str else def_start
        win_end = date.fromisoformat(resp_to_str) if resp_to_str else def_end
        if win_start > win_end:
            raise ValueError(f"Response Date 起始日（{win_start}）不可晚於結束日（{win_end}）。")
        win_label = f"{win_start.isoformat()} ～ {win_end.isoformat()}"
        win_desc = f"自訂區間（{win_label}）" if (resp_from_str or resp_to_str) else f"{win_label}（{def_desc}）"
    else:
        win_start = None
        win_end = None
        win_label = "不限日期（全部未發可發PI）"
        win_desc = win_label

    directory = load_client_directory(config_xlsx_path)
    enabled_codes = {
        code
        for code, cfg in directory.items()
        if cfg["enabled"] == "Y" and not cfg.get("is_direct", False)
    }
    direct_codes = {
        code
        for code, cfg in directory.items()
        if cfg.get("is_direct", False)
    }
    if only_clients:
        wanted = {c.strip().lower() for c in only_clients}
        enabled_codes = {
            code
            for code in enabled_codes
            if code.lower() in wanted
            or directory[code]["customer_short"].lower() in wanted
            or directory[code]["folder_name"].lower() in wanted
        }
        direct_codes = {
            code
            for code in direct_codes
            if code.lower() in wanted
            or directory[code]["customer_short"].lower() in wanted
            or directory[code]["folder_name"].lower() in wanted
        }

    # 1. 呼叫既有核心引擎，套用 100% 驗證過的雙軌放行與 2027 調價規則
    analysis = cps.analyze_backlog(
        excel_source=backlog_path,
        manual_log_source=manual_log_path,
    )
    detail_df: pd.DataFrame = analysis["detail_df"]
    if "Sold-to pt" not in detail_df.columns:
        raise ValueError("Backlog 報表缺少「Sold-to pt」客戶代號欄位，無法對應客戶資料夾。")

    detail_df["_cust_code"] = detail_df["Sold-to pt"].astype(str).str.strip()
    detail_df["_item_key"] = [
        _make_item_key(so_v, it_v)
        for so_v, it_v in zip(detail_df[cps.DEFAULT_ORDER_COL], detail_df[cps.DEFAULT_ITEM_COL])
    ]
    all_can_send_df = detail_df.loc[
        (detail_df[cps.COL_ITEM_RELEASE] == cps.RELEASE_CAN_SEND)
        & (detail_df["_cust_code"].isin(enabled_codes))
    ].copy()

    # 1b. 套用 Response Date 視窗篩選 + 方案 A 前期價格／效期解鎖自動納管
    audit_cols = [
        c
        for c in [
            "Sold-to pt", "Sold-to Name(F)", cps.DEFAULT_ORDER_COL, cps.DEFAULT_ITEM_COL,
            cps.COL_ITEM_RELEASE, cps.DEFAULT_RESP_COL, cps.DEFAULT_DELIV_COL,
            "PO No.", "Model", "Material Description", "Order Quantity", "Net value", "Curr.",
            "本項調價處置", "本項人工PI核銷",
        ]
        if c in detail_df.columns
    ]
    auto_pi_cutoff_dt = date.fromisoformat(cps.DEFAULT_AUTO_PI_STOP_DATE)
    if filter_response_date and win_start is not None and win_end is not None:
        resp_dates = pd.to_datetime(all_can_send_df[cps.DEFAULT_RESP_COL], errors="coerce").dt.date
        if "Pricing Date" in all_can_send_df.columns:
            pricing_dates = pd.to_datetime(all_can_send_df["Pricing Date"], errors="coerce").dt.date
        else:
            pricing_dates = pd.Series([pd.NaT] * len(all_can_send_df), index=all_can_send_df.index)

        in_win_mask = resp_dates.notna() & (resp_dates >= win_start) & (resp_dates <= win_end)
        not_today_mask = resp_dates.isna() | (resp_dates < target_dt)
        # 規則 A1：先前曾被價格／報價效期攔截，今日轉為可發PI（且非今日新回覆）
        unlocked_hist_mask = (~in_win_mask) & not_today_mask & all_can_send_df["_item_key"].isin(prev_blocked_keys)
        # 規則 A2：冷啟動防漏，Response Date 早於視窗（>= 12/1）但 Pricing Date 落於前工作日視窗內
        unlocked_pricing_mask = (
            (~in_win_mask)
            & (~unlocked_hist_mask)
            & resp_dates.notna()
            & (resp_dates >= auto_pi_cutoff_dt)
            & (resp_dates < win_start)
            & pricing_dates.notna()
            & (pricing_dates >= win_start)
            & (pricing_dates <= win_end)
        )

        include_mask = in_win_mask | unlocked_hist_mask | unlocked_pricing_mask
        can_send_df = all_can_send_df.loc[include_mask].copy()
        source_labels: list[str] = []
        for idx in can_send_df.index:
            if bool(in_win_mask.loc[idx]):
                source_labels.append("前工作日回單")
            elif bool(unlocked_hist_mask.loc[idx]):
                source_labels.append("前期價格／效期解鎖")
            else:
                source_labels.append("前工作日改價解鎖(Pricing Date)")
        can_send_df["_include_source"] = source_labels

        out_of_window_df = all_can_send_df.loc[~include_mask, audit_cols].copy()
        if not out_of_window_df.empty:
            out_rd = pd.to_datetime(out_of_window_df[cps.DEFAULT_RESP_COL], errors="coerce").dt.date

            def _classify_out_reason(d_val) -> str:
                if pd.isna(d_val):
                    return "Response Date 空白"
                if d_val >= target_dt:
                    return "當日(含以後)回覆（留待下個工作日發送）"
                if d_val > win_end:
                    return f"晚於篩選區間（> {win_end.isoformat()}）"
                return f"早於本批區間（< {win_start.isoformat()}，請確認是否已發或漏登紀錄表）"

            out_of_window_df.insert(0, "未納入本批原因", out_rd.apply(_classify_out_reason))
    else:
        can_send_df = all_can_send_df.copy()
        can_send_df["_include_source"] = "不限日期（全部未發可發PI）"
        out_of_window_df = pd.DataFrame(columns=["未納入本批原因"] + audit_cols)

    blocked_cols = [
        c
        for c in [
            "Sold-to pt", "Sold-to Name(F)", cps.DEFAULT_ORDER_COL, cps.DEFAULT_ITEM_COL,
            cps.COL_ITEM_RELEASE, cps.COL_ITEM_BLOCK_REASON, "本項調價處置", "調價規則明細",
            "PO No.", "Model", "Material Description", "Order Quantity", "Net value", "Curr.",
            cps.DEFAULT_DELIV_COL, cps.DEFAULT_RESP_COL,
        ]
        if c in detail_df.columns
    ]
    blocked_df = detail_df.loc[
        (detail_df[cps.COL_ITEM_RELEASE] == cps.RELEASE_BLOCKED)
        & (detail_df["_cust_code"].isin(enabled_codes))
    ][blocked_cols].copy()

    # 2. 依客戶分組並準備 Excel COM 套表任務
    excel_jobs: list[dict[str, Any]] = []
    job_meta: dict[str, dict[str, Any]] = {}
    summary_rows: list[dict[str, Any]] = []
    writeback_rows: list[dict[str, Any]] = []

    for code in sorted(enabled_codes):
        cfg = directory[code]
        grp = can_send_df.loc[can_send_df["_cust_code"] == code].copy()
        if grp.empty:
            summary_rows.append(
                {
                    "Customer Code": code,
                    "客戶簡稱": cfg["customer_short"],
                    "執行狀態": "略過（無可發PI項次）",
                    "可發PI筆數": 0,
                    "總金額": 0.0,
                    "幣別": "",
                    "使用範本": "",
                    "產出XLS": "",
                    "產出PDF": "",
                    "信件主旨": "",
                    "To_Email": cfg["to_email"],
                    "CC_Email": cfg["cc_email"],
                    "說明": "所有項次均已發送或被交期／調價攔截",
                }
            )
            continue

        client_dir = pi_weekly_dir / cfg["folder_name"]
        latest_tpl = find_latest_client_template(client_dir)
        if not latest_tpl:
            summary_rows.append(
                {
                    "Customer Code": code,
                    "客戶簡稱": cfg["customer_short"],
                    "執行狀態": "失敗（找不到範本）",
                    "可發PI筆數": len(grp),
                    "總金額": float(pd.to_numeric(grp["Net value"], errors="coerce").sum()),
                    "幣別": str(grp["Curr."].dropna().iloc[0]) if "Curr." in grp.columns and grp["Curr."].notna().any() else "",
                    "使用範本": "",
                    "產出XLS": "",
                    "產出PDF": "",
                    "信件主旨": "",
                    "To_Email": cfg["to_email"],
                    "CC_Email": cfg["cc_email"],
                    "說明": f"資料夾不存在或無 .xls/.xlsx 範本：{client_dir}",
                }
            )
            continue

        # 依 Sales Doc. + Item 數值升冪排序
        grp["_item_num"] = pd.to_numeric(grp[cps.DEFAULT_ITEM_COL], errors="coerce").fillna(10**9)
        grp = grp.sort_values(
            [cps.DEFAULT_ORDER_COL, "_item_num", cps.DEFAULT_ITEM_COL],
            ascending=[True, True, True],
        )

        target_dir = (output_override_dir / cfg["folder_name"]) if output_override_dir else client_dir
        base_stem = build_target_stem(latest_tpl.stem, target_yyyymmdd)
        target_xls, target_pdf, final_stem = resolve_non_conflicting_paths(
            target_dir, base_stem, latest_tpl.suffix, overwrite=overwrite
        )

        items_payload: list[dict[str, Any]] = []
        total_val = 0.0
        curr = ""
        for _, r in grp.iterrows():
            deliv_ts = pd.to_datetime(r.get(cps.DEFAULT_DELIV_COL), errors="coerce")
            deliv_iso = deliv_ts.strftime("%Y-%m-%d") if pd.notna(deliv_ts) else ""
            po_val = "" if pd.isna(r.get("PO No.")) else str(r.get("PO No.")).strip()
            so_val = str(r.get(cps.DEFAULT_ORDER_COL, "")).strip()
            it_val = str(r.get(cps.DEFAULT_ITEM_COL, "")).strip()
            desc_col = "Material Description" if "Material Description" in grp.columns else "Model"
            desc_val = "" if pd.isna(r.get(desc_col)) else str(r.get(desc_col)).strip()
            qty_val = float(pd.to_numeric(r.get("Order Quantity"), errors="coerce") or 0.0)
            price_val = float(pd.to_numeric(r.get("Net price"), errors="coerce") or 0.0)
            net_val = float(pd.to_numeric(r.get("Net value"), errors="coerce") or 0.0)
            curr_val = "" if pd.isna(r.get("Curr.")) else str(r.get("Curr.")).strip()
            if not curr and curr_val:
                curr = curr_val
            total_val += net_val

            items_payload.append(
                {
                    "deliv_date": deliv_iso,
                    "po_no": po_val,
                    "sales_doc": so_val,
                    "item_no": it_val,
                    "material_desc": desc_val,
                    "qty": qty_val,
                    "net_price": price_val,
                    "net_value": net_val,
                    "curr": curr_val,
                }
            )
            writeback_rows.append(
                {
                    "for vlookup": f"{so_val}{it_val}",
                    "發送日期": target_iso,
                    "SO": so_val,
                    "Item No.": it_val,
                    "Customer Code": code,
                    "客戶簡稱": cfg["customer_short"],
                    "Model": "" if pd.isna(r.get("Model")) else str(r.get("Model")).strip(),
                    "Con Deliv. dat": deliv_iso,
                    "Net value": net_val,
                    "納入來源": str(r.get("_include_source", "前工作日回單")),
                }
            )

        excel_jobs.append(
            {
                "customer_code": code,
                "template_path": str(latest_tpl),
                "target_xls": str(target_xls),
                "target_pdf": str(target_pdf),
                "items": items_payload,
            }
        )
        job_meta[code] = {
            "cfg": cfg,
            "count": len(items_payload),
            "total_val": round(total_val, 2),
            "curr": curr,
            "template_name": latest_tpl.name,
            "target_xls": str(target_xls),
            "target_pdf": str(target_pdf),
            "subject": base_stem,
        }

    # 3. 執行 Excel COM 批次產檔
    excel_res_map: dict[str, dict[str, Any]] = {}
    if excel_jobs:
        print(f"  [進度 1/3] 已篩出 {len(excel_jobs)} 家待發客戶，開始透過 Excel COM 套表並匯出 PDF（約需 30–60 秒）...", flush=True)
        com_out = _batch_generate_pi_files_via_excel_com(excel_jobs)
        for item in com_out.get("results", []):
            excel_res_map[item["customer_code"]] = item
        ok_cnt = sum(1 for r in excel_res_map.values() if r.get("status") == "OK")
        print(f"  [進度 2/3] Excel 套表與 PDF 匯出完成（成功 {ok_cnt}/{len(excel_jobs)} 家）。", flush=True)

    # 4. 針對產檔成功且具備收件人的客戶建立 Classic Outlook 草稿
    draft_jobs: list[dict[str, Any]] = []
    body_html = _lines_to_html(email_body_lines or DEFAULT_EMAIL_BODY_LINES)
    if create_drafts:
        for code, meta in job_meta.items():
            ex_res = excel_res_map.get(code, {})
            if ex_res.get("status") != "OK":
                continue
            if not meta["cfg"]["to_email"]:
                continue
            draft_jobs.append(
                {
                    "customer_code": code,
                    "to_email": meta["cfg"]["to_email"],
                    "cc_email": meta["cfg"]["cc_email"],
                    "subject": meta["subject"],
                    "body_html": body_html,
                    "pdf_path": meta["target_pdf"],
                }
            )

    draft_res_map: dict[str, dict[str, Any]] = {}
    if draft_jobs:
        print(f"  [進度 3/3] 正在透過 Classic Outlook 建立 {len(draft_jobs)} 封草稿（含簽名檔與 PDF 附件）...", flush=True)
        d_out = _batch_create_outlook_drafts(draft_jobs, open_drafts=open_drafts)
        for item in d_out.get("results", []):
            draft_res_map[item["customer_code"]] = item

    # 5. 彙整結果摘要
    for code, meta in job_meta.items():
        ex_res = excel_res_map.get(code, {})
        dr_res = draft_res_map.get(code, {})
        if ex_res.get("status") != "OK":
            status_txt = "失敗（Excel 套表錯誤）"
            note_txt = ex_res.get("message", "未知錯誤")
        elif not create_drafts:
            status_txt = "完成（僅產檔，未建草稿）"
            note_txt = "依設定停用 Outlook 草稿建立"
        elif not meta["cfg"]["to_email"]:
            status_txt = "部分完成（已產檔，缺 To_Email）"
            note_txt = "請至設定表補填 To_Email"
        elif dr_res.get("status") == "DRAFT_SAVED":
            status_txt = "完成（已產檔 + Outlook草稿）"
            note_txt = "已存至 Outlook 草稿匣，請確認後寄出"
        else:
            status_txt = "部分完成（已產檔，草稿失敗）"
            note_txt = dr_res.get("message", "Outlook 草稿建立失敗")

        summary_rows.append(
            {
                "Customer Code": code,
                "客戶簡稱": meta["cfg"]["customer_short"],
                "執行狀態": status_txt,
                "可發PI筆數": meta["count"],
                "總金額": meta["total_val"],
                "幣別": meta["curr"],
                "使用範本": meta["template_name"],
                "產出XLS": meta["target_xls"],
                "產出PDF": meta["target_pdf"],
                "信件主旨": meta["subject"],
                "To_Email": meta["cfg"]["to_email"],
                "CC_Email": meta["cfg"]["cc_email"],
                "說明": note_txt,
            }
        )

    # 5b. 掃描「直客（整單齊發）」可發 PI 清單（僅提醒，絕不自動產檔或建立草稿）
    direct_alerts: list[dict[str, Any]] = []
    direct_alert_cols = [
        c
        for c in [
            "Sold-to pt", "Sold-to Name(F)", cps.DEFAULT_ORDER_COL, cps.DEFAULT_ITEM_COL,
            cps.COL_ORDER_RELEASE, cps.DEFAULT_RESP_COL, cps.DEFAULT_DELIV_COL,
            "PO No.", "Model", "Material Description", "Order Quantity", "Net value", "Curr.",
            "本項調價處置", "本項人工PI核銷",
        ]
        if c in detail_df.columns
    ]
    direct_alert_df = pd.DataFrame(
        columns=["本批視窗狀態", "整單最新Response Date", "客戶簡稱"] + direct_alert_cols
    )
    if direct_codes:
        direct_can_df = detail_df.loc[
            (detail_df[cps.COL_ORDER_RELEASE] == cps.RELEASE_CAN_SEND)
            & (detail_df["_cust_code"].isin(direct_codes))
        ].copy()
        if not direct_can_df.empty:
            direct_can_df["_rd"] = pd.to_datetime(
                direct_can_df[cps.DEFAULT_RESP_COL], errors="coerce"
            ).dt.date
            if "Pricing Date" in direct_can_df.columns:
                direct_can_df["_pd"] = pd.to_datetime(
                    direct_can_df["Pricing Date"], errors="coerce"
                ).dt.date
            else:
                direct_can_df["_pd"] = pd.NaT
            order_max_rd = direct_can_df.groupby(cps.DEFAULT_ORDER_COL)["_rd"].transform("max")
            order_has_hist_unlock = direct_can_df["_item_key"].isin(prev_blocked_keys).groupby(
                direct_can_df[cps.DEFAULT_ORDER_COL]
            ).transform("any")
            if filter_response_date and win_start is not None and win_end is not None:
                order_has_pricing_unlock = (
                    direct_can_df["_pd"].notna()
                    & (direct_can_df["_pd"] >= win_start)
                    & (direct_can_df["_pd"] <= win_end)
                ).groupby(direct_can_df[cps.DEFAULT_ORDER_COL]).transform("any")
            else:
                order_has_pricing_unlock = pd.Series([False] * len(direct_can_df), index=direct_can_df.index)

            direct_win_statuses: list[str] = []
            for idx in direct_can_df.index:
                max_d = order_max_rd.loc[idx]
                if not filter_response_date or win_start is None or win_end is None:
                    direct_win_statuses.append("符合本批（可發PI）")
                elif pd.isna(max_d):
                    direct_win_statuses.append(
                        "符合本批（前期價格／效期解鎖）"
                        if bool(order_has_hist_unlock.loc[idx])
                        else "Response Date 空白"
                    )
                elif win_start <= max_d <= win_end:
                    direct_win_statuses.append("符合本批（可發PI）")
                elif max_d >= target_dt:
                    direct_win_statuses.append("當日回覆（留待明日）")
                elif bool(order_has_hist_unlock.loc[idx]) or (
                    max_d >= auto_pi_cutoff_dt and bool(order_has_pricing_unlock.loc[idx])
                ):
                    direct_win_statuses.append("符合本批（前期價格／效期解鎖）")
                elif max_d > win_end:
                    direct_win_statuses.append(f"晚於篩選區間（> {win_end.isoformat()}）")
                else:
                    direct_win_statuses.append("前期已湊齊（請確認是否未發或漏登紀錄表）")

            direct_can_df["本批視窗狀態"] = direct_win_statuses
            direct_can_df["整單最新Response Date"] = order_max_rd.apply(
                lambda d: d.isoformat() if pd.notna(d) else ""
            )
            direct_can_df["客戶簡稱"] = direct_can_df["_cust_code"].map(
                lambda c: directory.get(c, {}).get("customer_short", c)
            )
            # 依「符合本批」優先排序，再依客戶、單號、項次升冪
            direct_can_df["_prio"] = direct_can_df["本批視窗狀態"].map(
                lambda s: 0 if str(s).startswith("符合本批") else (1 if "前期已湊齊" in str(s) else 2)
            )
            direct_can_df["_item_num"] = pd.to_numeric(
                direct_can_df[cps.DEFAULT_ITEM_COL], errors="coerce"
            ).fillna(10**9)
            direct_can_df = direct_can_df.sort_values(
                ["_prio", "_cust_code", cps.DEFAULT_ORDER_COL, "_item_num", cps.DEFAULT_ITEM_COL]
            )
            direct_alert_df = direct_can_df[
                ["本批視窗狀態", "整單最新Response Date", "客戶簡稱"] + direct_alert_cols
            ].copy()

        for code in sorted(direct_codes):
            cfg = directory[code]
            c_sub = (
                direct_alert_df.loc[
                    direct_alert_df["Sold-to pt"].astype(str).str.strip() == code
                ]
                if not direct_alert_df.empty
                else pd.DataFrame()
            )
            in_win = (
                c_sub.loc[c_sub["本批視窗狀態"].str.startswith("符合本批", na=False)]
                if not c_sub.empty
                else pd.DataFrame()
            )
            earlier = (
                c_sub.loc[c_sub["本批視窗狀態"].str.contains("前期已湊齊", na=False)]
                if not c_sub.empty
                else pd.DataFrame()
            )
            today_wait = (
                c_sub.loc[c_sub["本批視窗狀態"].str.contains("當日", na=False)]
                if not c_sub.empty
                else pd.DataFrame()
            )
            in_win_orders = (
                sorted(in_win[cps.DEFAULT_ORDER_COL].astype(str).str.strip().unique().tolist())
                if not in_win.empty
                else []
            )
            in_win_val = (
                float(pd.to_numeric(in_win["Net value"], errors="coerce").sum())
                if not in_win.empty and "Net value" in in_win.columns
                else 0.0
            )
            in_win_curr = (
                str(in_win["Curr."].dropna().iloc[0])
                if not in_win.empty and "Curr." in in_win.columns and in_win["Curr."].notna().any()
                else ""
            )
            alert_info = {
                "customer_code": code,
                "customer_short": cfg["customer_short"],
                "sold_to_name": cfg["sold_to_name"],
                "in_window_orders": in_win_orders,
                "in_window_order_count": len(in_win_orders),
                "in_window_item_count": len(in_win),
                "in_window_total_val": in_win_val,
                "curr": in_win_curr,
                "earlier_order_count": int(earlier[cps.DEFAULT_ORDER_COL].nunique()) if not earlier.empty else 0,
                "today_wait_order_count": int(today_wait[cps.DEFAULT_ORDER_COL].nunique()) if not today_wait.empty else 0,
            }
            direct_alerts.append(alert_info)

            if in_win_orders or alert_info["earlier_order_count"] > 0:
                note_parts = [f"本批可發 {len(in_win_orders)} 張 SO（{len(in_win)} 筆）"]
                if in_win_orders:
                    preview = ", ".join(in_win_orders[:8])
                    if len(in_win_orders) > 8:
                        preview += f" 等共 {len(in_win_orders)} 張"
                    note_parts.append(f"單號：{preview}")
                if alert_info["earlier_order_count"] > 0:
                    note_parts.append(f"另前期未核銷 {alert_info['earlier_order_count']} 張")
                if alert_info["today_wait_order_count"] > 0:
                    note_parts.append(f"當日回覆留待明日 {alert_info['today_wait_order_count']} 張")
                summary_rows.append(
                    {
                        "Customer Code": code,
                        "客戶簡稱": cfg["customer_short"],
                        "執行狀態": "直客提醒（可發PI／不自動產檔）",
                        "可發PI筆數": len(in_win),
                        "總金額": in_win_val,
                        "幣別": in_win_curr,
                        "使用範本": "",
                        "產出XLS": "",
                        "產出PDF": "",
                        "信件主旨": "",
                        "To_Email": cfg["to_email"],
                        "CC_Email": cfg["cc_email"],
                        "說明": "；".join(note_parts),
                    }
                )
            else:
                summary_rows.append(
                    {
                        "Customer Code": code,
                        "客戶簡稱": cfg["customer_short"],
                        "執行狀態": "直客提醒（無可發PI）",
                        "可發PI筆數": 0,
                        "總金額": 0.0,
                        "幣別": "",
                        "使用範本": "",
                        "產出XLS": "",
                        "產出PDF": "",
                        "信件主旨": "",
                        "To_Email": cfg["to_email"],
                        "CC_Email": cfg["cc_email"],
                        "說明": "直客採整單齊發判斷，本批無可發PI 訂單",
                    }
                )

    # 只保留產檔成功的待回寫明細
    ok_codes = {c for c, r in excel_res_map.items() if r.get("status") == "OK"}
    writeback_ok = [w for w in writeback_rows if w["Customer Code"] in ok_codes]
    unlocked_ok = [w for w in writeback_ok if "解鎖" in str(w.get("納入來源", ""))]
    released_ok_keys = {_make_item_key(w["SO"], w["Item No."]) for w in writeback_ok}

    # 6. 更新本機「歷史價格／報價效期攔截清單」（僅正式模式寫回，試跑模式不汙染正式紀錄）
    tracked_codes = enabled_codes | direct_codes
    managed_df = detail_df.loc[detail_df["_cust_code"].isin(tracked_codes)]
    for _, row in managed_df.iterrows():
        k = row["_item_key"]
        if not k:
            continue
        rel_status = str(row.get(cps.COL_ITEM_RELEASE, "")).strip()
        price_act = row.get("本項調價處置", "")
        blk_reason = row.get(cps.COL_ITEM_BLOCK_REASON, "")
        if rel_status == cps.RELEASE_BLOCKED and _is_price_or_quote_block(price_act, blk_reason):
            old_rec = history_records.get(k) if isinstance(history_records.get(k), dict) else {}
            history_records[k] = {
                "so": str(row.get(cps.DEFAULT_ORDER_COL, "")).strip().removesuffix(".0"),
                "item": str(row.get(cps.DEFAULT_ITEM_COL, "")).strip().removesuffix(".0"),
                "customer_code": str(row["_cust_code"]),
                "first_blocked_date": old_rec.get("first_blocked_date") or target_iso,
                "last_blocked_date": target_iso,
                "price_action": "" if pd.isna(price_act) else str(price_act).strip(),
                "block_reason": "" if pd.isna(blk_reason) else str(blk_reason).strip(),
                "status": "blocked",
            }
        elif k in history_records and isinstance(history_records[k], dict):
            if (k in released_ok_keys) or ("已發" in rel_status):
                history_records[k]["status"] = "released"
                history_records[k]["released_date"] = target_iso

    tracked_blocked_count = sum(
        1 for rec in history_records.values() if isinstance(rec, dict) and rec.get("status") == "blocked"
    )
    if output_override_dir is None:
        _save_blocked_history(history_path, blocked_history)

    report_dir = output_override_dir if output_override_dir else backlog_path.parent
    report_dir.mkdir(parents=True, exist_ok=True)
    summary_xlsx = report_dir / f"PI產出與回寫清單_{target_yyyymmdd}.xlsx"
    if summary_xlsx.exists() and not overwrite:
        ts_tag = datetime.now().strftime("%H%M%S")
        summary_xlsx = report_dir / f"PI產出與回寫清單_{target_yyyymmdd}_{ts_tag}.xlsx"

    _export_batch_summary_workbook(
        summary_xlsx,
        summary_rows,
        writeback_ok,
        blocked_df,
        out_of_window_df=out_of_window_df,
        direct_alert_df=direct_alert_df,
    )

    return {
        "target_date": target_iso,
        "resp_window_desc": win_desc,
        "resp_window_label": win_label,
        "summary_xlsx": str(summary_xlsx),
        "processed_clients": len(excel_jobs),
        "excel_ok_clients": len(ok_codes),
        "drafts_saved": sum(1 for r in draft_res_map.values() if r.get("status") == "DRAFT_SAVED"),
        "writeback_items": len(writeback_ok),
        "unlocked_items": len(unlocked_ok),
        "unlocked_list": unlocked_ok,
        "tracked_blocked_count": tracked_blocked_count,
        "blocked_history_path": str(history_path),
        "out_of_window_items": len(out_of_window_df),
        "blocked_items": len(blocked_df),
        "direct_alerts": direct_alerts,
        "direct_in_window_orders": sum(a["in_window_order_count"] for a in direct_alerts),
        "direct_in_window_items": sum(a["in_window_item_count"] for a in direct_alerts),
        "summary_rows": summary_rows,
    }


def _load_local_json(path: Path) -> dict[str, Any]:
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {}


def _pick_excel_file_dialog(title: str, initial_dir: Path) -> Path | None:
    """呼叫 Windows 原生檔案選擇視窗選取 .xlsx 檔案（不依賴 tkinter）。"""
    ps_code = r"""
Add-Type -AssemblyName System.Windows.Forms
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = $TITLE
$dlg.InitialDirectory = $INIT_DIR
$dlg.Filter = "Excel Files (*.xlsx)|*.xlsx|All Files (*.*)|*.*"
$dlg.Multiselect = $false
$res = $dlg.ShowDialog()
$picked = if ($res -eq [System.Windows.Forms.DialogResult]::OK) { $dlg.FileName } else { "" }
@{ path = $picked } | ConvertTo-Json | Set-Content -Path $OutputJsonPath -Encoding UTF8
""".replace("$TITLE", json.dumps(title, ensure_ascii=False)).replace(
        "$INIT_DIR", json.dumps(str(initial_dir), ensure_ascii=False)
    )
    out = _run_powershell_script(ps_code)
    p = str(out.get("path", "")).strip()
    return Path(p) if p else None


def _print_unlocked_items(res: dict[str, Any]) -> None:
    """於終端機列出本批因「前期價格／效期解鎖」而跨日期自動補納之項次。"""
    unlocked = res.get("unlocked_list") or []
    if not unlocked:
        return
    print("-" * 68)
    print(f"  [前期價格／效期解鎖補納] 本批自動補入 {len(unlocked)} 筆先前被價格或報價效期攔截之項次：")
    for w in unlocked:
        print(
            f"  + [{w['Customer Code']} {w['客戶簡稱']}] SO {w['SO']} / Item {w['Item No.']} | "
            f"{w['Model']} | {w['Net value']:,.2f} | {w['納入來源']}"
        )


def _print_direct_client_alerts(res: dict[str, Any]) -> None:
    """於終端機顯眼印出直客（整單齊發）可發 PI 提醒清單（僅提醒，不自動產檔）。"""
    alerts = res.get("direct_alerts") or []
    if not alerts:
        return
    print("-" * 68)
    print("  [直客可發 PI 提醒] 以下直客採「整單齊發」判斷，僅提醒不自動產檔：")
    has_any = False
    for a in alerts:
        code = a["customer_code"]
        short = a["customer_short"]
        cnt_so = a["in_window_order_count"]
        cnt_it = a["in_window_item_count"]
        earlier = a["earlier_order_count"]
        wait = a["today_wait_order_count"]
        if cnt_so > 0 or earlier > 0:
            has_any = True
            orders_str = ", ".join(a["in_window_orders"])
            extra = []
            if earlier > 0:
                extra.append(f"前期未核銷 {earlier} 張")
            if wait > 0:
                extra.append(f"當日回覆留待明日 {wait} 張")
            extra_txt = f"（{'；'.join(extra)}）" if extra else ""
            print(
                f"  * [{code} {short}] 本批可發 PI：{cnt_so} 張 SO（{cnt_it} 筆｜"
                f"{a['in_window_total_val']:,.2f} {a['curr']}）{extra_txt}"
            )
            if orders_str:
                print(f"      -> 可發 Sales Doc.：{orders_str}")
        else:
            wait_txt = f"（另有當日回覆留待明日 {wait} 張）" if wait > 0 else ""
            print(f"  - [{code} {short}] 本批無可發 PI 訂單{wait_txt}")
    if has_any:
        print("  （詳細項次已整理於報表之「直客_可發PI提醒」工作表）")


def _run_interactive_mode(
    cwd: Path,
    pi_weekly_dir: Path,
    config_xlsx_path: Path,
    default_manual_log: Path | None,
    local_cfg: dict[str, Any],
) -> None:
    """提供雙擊 .bat 啟動時使用的純 UTF-8 繁體中文互動流程。"""
    import sys

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    today_dt = date.today()
    weekday_names = ["週一", "週二", "週三", "週四", "週五", "週六", "週日"]
    def_start, def_end, def_desc = compute_default_response_window(today_dt)

    print("=" * 68)
    print("  自動製作人工 PI (.xls + .pdf) 並建立 Classic Outlook 草稿")
    print("=" * 68)
    print(f"  今日日期　　　：{today_dt.isoformat()}（{weekday_names[today_dt.weekday()]}）")
    print(f"  預設回覆日區間：{def_start.isoformat()} ～ {def_end.isoformat()}（{def_desc}）")
    print(f"  PI 範本資料夾：{pi_weekly_dir}")
    print(f"  客戶設定表　　：{config_xlsx_path.name}")
    print(f"  人工 PI 紀錄表：{default_manual_log.name if default_manual_log else '未設定'}")
    print("  安全機制　　　：僅建立 Outlook 草稿（Drafts），絕不自動寄出")
    print("-" * 68)

    # 1. 選取 Backlog 檔案
    try:
        auto_backlog = cps.find_default_input(cwd)
    except FileNotFoundError:
        auto_backlog = None

    print("\n[步驟 1/4] 請選擇要處理的 SAP Backlog Excel (.xlsx)：")
    print("  - 直接按 Enter：開啟 Windows 選檔視窗（建議）")
    if auto_backlog:
        print(f"  - 輸入 1 並按 Enter：直接使用本資料夾最新檔（{auto_backlog.name}）")
    print("  - 或直接貼上／拖曳 .xlsx 檔案路徑後按 Enter")
    choice = input("請選擇：").strip().strip('"')

    if choice == "":
        print("正在開啟 Windows 檔案選擇視窗...")
        picked = _pick_excel_file_dialog("請選擇最新 SAP Backlog Excel (.xlsx)", cwd)
        if picked is None:
            if auto_backlog:
                print(f"已取消選檔，改用本資料夾最新檔：{auto_backlog.name}")
                backlog_path = auto_backlog
            else:
                print("已取消執行。")
                return
        else:
            backlog_path = picked
    elif choice == "1" and auto_backlog:
        backlog_path = auto_backlog
    else:
        backlog_path = Path(choice)

    if not backlog_path.exists():
        raise FileNotFoundError(f"找不到指定的 Backlog 檔案：{backlog_path}")
    print(f"  -> 已選取 Backlog：{backlog_path}")

    # 2. 確認人工 PI 紀錄表
    manual_log_path = default_manual_log
    print("\n[步驟 2/4] 人工 PI 已發送紀錄表確認：")
    print(f"  - 直接按 Enter：沿用預設（{manual_log_path.name if manual_log_path else '不使用'}）")
    print("  - 輸入 C 並按 Enter：重新開啟視窗選擇其他紀錄表")
    log_choice = input("請選擇：").strip().upper()
    if log_choice == "C":
        picked_log = _pick_excel_file_dialog("請選擇人工 PI 已發送紀錄表 (.xlsx)", cwd)
        if picked_log:
            manual_log_path = picked_log
    print(f"  -> 使用紀錄表：{manual_log_path if manual_log_path else '不使用'}")

    # 3. 確認 Response Date 篩選區間
    filter_resp = True
    resp_from_str: str | None = None
    resp_to_str: str | None = None
    print(f"\n[步驟 3/4] Response Date 抓取區間確認：")
    print(f"  - 直接按 Enter：套用預設 {def_start.isoformat()} ～ {def_end.isoformat()}（{def_desc}）")
    print("  - 輸入 C 並按 Enter：自訂起訖日期（例如國定連假後使用）")
    print("  - 輸入 ALL 並按 Enter：不限 Response Date（補抓所有未發可發PI）")
    resp_choice = input("請選擇：").strip().upper()
    if resp_choice == "ALL":
        filter_resp = False
        print("  -> Response Date 區間：不限日期")
    elif resp_choice == "C":
        resp_from_str = input(f"  請輸入起始日 YYYY-MM-DD（預設 {def_start.isoformat()}）：").strip() or def_start.isoformat()
        resp_to_str = input(f"  請輸入結束日 YYYY-MM-DD（預設 {def_end.isoformat()}）：").strip() or def_end.isoformat()
        print(f"  -> Response Date 區間：{resp_from_str} ～ {resp_to_str}")
    else:
        print(f"  -> Response Date 區間：{def_start.isoformat()} ～ {def_end.isoformat()}")

    # 4. 確認執行模式
    print("\n[步驟 4/4] 確認執行模式：")
    print("  - 直接按 Enter（或輸入 Y）：正式產出 .xls + .pdf 至 PI weekly 並建立 Outlook 草稿")
    print("  - 輸入 T：試跑模式（產檔至本資料夾暫存區，不建 Outlook 草稿）")
    print("  - 輸入 N：取消退出")
    mode = input("請選擇 [Y/T/N]：").strip().upper()
    if mode == "N":
        print("已取消執行。")
        return

    is_test = mode == "T"
    today_tag = today_dt.strftime("%Y%m%d")
    out_dir = (cwd / f"PI產出試跑_{today_tag}") if is_test else None

    print("\n正在計算可發 PI 清單、套表產生 PDF 並建立 Outlook 草稿，請稍候...\n")
    res = run_batch_pi_generation(
        backlog_path=backlog_path,
        pi_weekly_dir=pi_weekly_dir,
        config_xlsx_path=config_xlsx_path,
        manual_log_path=manual_log_path,
        output_override_dir=out_dir,
        create_drafts=not is_test,
        email_body_lines=local_cfg.get("email_body_lines") or DEFAULT_EMAIL_BODY_LINES,
        resp_from_str=resp_from_str,
        resp_to_str=resp_to_str,
        filter_response_date=filter_resp,
    )

    print("=" * 68)
    print(f"  執行完成（日期：{res['target_date']}）")
    print(f"  Response Date 篩選：{res['resp_window_desc']}")
    print(f"  待發客戶數：{res['processed_clients']} 家 ｜ 成功產出 XLS+PDF：{res['excel_ok_clients']} 家 ｜ Outlook 草稿：{res['drafts_saved']} 封")
    print(f"  本批待回寫：{res['writeback_items']} 筆（含價格／效期解鎖 {res.get('unlocked_items', 0)} 筆）｜ 非今日回覆日未納入：{res['out_of_window_items']} 筆 ｜ 仍被攔截不可發：{res['blocked_items']} 筆")
    print(f"  歷史價格／效期追蹤中：{res.get('tracked_blocked_count', 0)} 筆（下次解鎖將自動補發）")
    print(f"  檢核與回寫報表：{res['summary_xlsx']}")
    print("-" * 68)
    for row in res["summary_rows"]:
        if "直客提醒" in str(row.get("執行狀態", "")):
            continue
        if row["可發PI筆數"] > 0 or "失敗" in row["執行狀態"]:
            print(
                f"  - [{row['Customer Code']} {row['客戶簡稱']}] {row['執行狀態']} | "
                f"{row['可發PI筆數']} 筆 | {row['總金額']:,.2f} {row['幣別']} | {row['信件主旨']}"
            )
    if res["processed_clients"] == 0:
        print("  本批啟用的 PDF 客戶於指定 Response Date 區間內無新的「逐項可發PI」項次。")
    elif not is_test:
        print("\n請開啟 Classic Outlook「草稿匣 (Drafts)」核對信件與 PDF 附件後再寄出，")
        print("寄出後可將檢核報表內「待回寫_人工PI紀錄表」貼回 SharePoint 紀錄表。")
    _print_unlocked_items(res)
    _print_direct_client_alerts(res)
    print("=" * 68)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="依據 Backlog 與人工 PI 紀錄表，自動抓取 PI weekly 最新範本產出 PDF 並建立 Classic Outlook 草稿"
    )
    parser.add_argument("backlog_file", nargs="?", help="SAP Backlog Excel 路徑（省略時自動抓取目前資料夾最新 Backlog 檔）")
    parser.add_argument("--interactive", action="store_true", help="啟動互動選檔模式（供雙擊 .bat 呼叫）")
    parser.add_argument("--manual-log", help="人工 PI 已發送紀錄表 Excel 路徑（省略時讀取 pi_local_config.json）")
    parser.add_argument("--no-manual-log", action="store_true", help="明確停用人工 PI 紀錄表核銷（測試用）")
    parser.add_argument("--pi-weekly-dir", help="PI weekly 範本根目錄路徑（省略時讀取 pi_local_config.json）")
    parser.add_argument("--config-xlsx", help=f"客戶與 Email 設定表路徑（預設：{DEFAULT_CONFIG_XLSX}）")
    parser.add_argument("--config-json", default=DEFAULT_CONFIG_JSON, help=f"本機設定 JSON 路徑（預設：{DEFAULT_CONFIG_JSON}）")
    parser.add_argument("--date", help="產出日期（YYYY-MM-DD，預設今天；同時決定預設前工作日 Response Date 視窗）")
    parser.add_argument("--resp-from", help="覆寫 Response Date 起始日（YYYY-MM-DD，含當日）")
    parser.add_argument("--resp-to", help="覆寫 Response Date 結束日（YYYY-MM-DD，含當日）")
    parser.add_argument("--all-resp-dates", action="store_true", help="不限 Response Date（補抓全部未發可發PI）")
    parser.add_argument("--output-dir", help="將產出的 .xls/.pdf 改存至此測試／暫存目錄（省略時直接存入各客戶 PI weekly 資料夾）")
    parser.add_argument("--clients", nargs="+", help="僅處理指定客戶（可輸入 Customer Code、客戶簡稱或資料夾名）")
    parser.add_argument("--no-draft", action="store_true", help="僅製作 .xls 與 .pdf，不建立 Outlook 草稿")
    parser.add_argument("--open-drafts", action="store_true", help="建立草稿後同時開啟 Outlook 郵件視窗")
    parser.add_argument("--overwrite", action="store_true", help="若當日同名檔案已存在，直接覆蓋（預設加上 _v2 防覆蓋）")
    parser.add_argument("--init-config", action="store_true", help="自動掃描 PI weekly、Master 表與 Outlook 歷史信件初始化設定表")
    parser.add_argument("--op", help="搭配 --init-config 篩選指定 OP 負責的 PDF 客戶")
    args = parser.parse_args()

    cwd = Path.cwd()
    cfg_json_path = Path(args.config_json)
    if not cfg_json_path.is_absolute():
        cfg_json_path = cwd / cfg_json_path
    local_cfg = _load_local_json(cfg_json_path)

    config_xlsx_path = Path(args.config_xlsx or local_cfg.get("config_xlsx_path") or (cwd / DEFAULT_CONFIG_XLSX))
    pi_weekly_str = args.pi_weekly_dir or local_cfg.get("pi_weekly_dir")
    manual_log_str = None if args.no_manual_log else (args.manual_log or local_cfg.get("manual_log_path") or None)

    if args.init_config:
        if not pi_weekly_str:
            raise ValueError("執行 --init-config 時必須提供 --pi-weekly-dir 路徑。")
        backlog_p = Path(args.backlog_file) if args.backlog_file else None
        if backlog_p is None:
            try:
                backlog_p = cps.find_default_input(cwd)
            except FileNotFoundError:
                backlog_p = None
        res = init_local_config(
            pi_weekly_dir=Path(pi_weekly_str),
            manual_log_path=Path(manual_log_str) if manual_log_str else None,
            backlog_path=backlog_p,
            config_xlsx_path=config_xlsx_path,
            config_json_path=cfg_json_path,
            op_filter=args.op,
            scan_outlook=True,
        )
        print(f"設定表初始化完成：{res['config_xlsx']}")
        print(f"本機設定檔已寫入：{res['config_json']}")
        print(f"共偵測 {res['total_clients']} 家 PDF 客戶，已自動啟用 {res['enabled_clients']} 家（可直接開啟 Excel 調整 Email 或啟用狀態）。")
        return

    if not pi_weekly_str:
        raise ValueError("找不到 PI weekly 路徑，請先執行 --init-config 或傳入 --pi-weekly-dir。")

    if args.interactive:
        _run_interactive_mode(
            cwd=cwd,
            pi_weekly_dir=Path(pi_weekly_str),
            config_xlsx_path=config_xlsx_path,
            default_manual_log=Path(manual_log_str) if manual_log_str else None,
            local_cfg=local_cfg,
        )
        return

    backlog_path = Path(args.backlog_file) if args.backlog_file else cps.find_default_input(cwd)
    manual_log_path = Path(manual_log_str) if manual_log_str else None

    res = run_batch_pi_generation(
        backlog_path=backlog_path,
        pi_weekly_dir=Path(pi_weekly_str),
        config_xlsx_path=config_xlsx_path,
        manual_log_path=manual_log_path,
        target_date_str=args.date,
        output_override_dir=Path(args.output_dir) if args.output_dir else None,
        create_drafts=not args.no_draft,
        open_drafts=args.open_drafts,
        overwrite=args.overwrite,
        email_body_lines=local_cfg.get("email_body_lines") or DEFAULT_EMAIL_BODY_LINES,
        only_clients=args.clients,
        resp_from_str=args.resp_from,
        resp_to_str=args.resp_to,
        filter_response_date=not args.all_resp_dates,
    )

    print(f"=== PI 自動產檔與草稿建立完成（日期：{res['target_date']}） ===")
    print(f"Response Date 篩選：{res['resp_window_desc']}")
    print(f"待發客戶數：{res['processed_clients']} 家 ｜ 成功產出 Excel+PDF：{res['excel_ok_clients']} 家 ｜ Outlook 草稿建立：{res['drafts_saved']} 封")
    print(f"本批待回寫：{res['writeback_items']} 筆（含價格／效期解鎖 {res.get('unlocked_items', 0)} 筆）｜ 非今日回覆日未納入：{res['out_of_window_items']} 筆 ｜ 仍被攔截不可發：{res['blocked_items']} 筆")
    print(f"歷史價格／效期追蹤中：{res.get('tracked_blocked_count', 0)} 筆（下次解鎖將自動補發）")
    print(f"檢核與回寫報表：{res['summary_xlsx']}")
    for row in res["summary_rows"]:
        if "直客提醒" in str(row.get("執行狀態", "")):
            continue
        if row["可發PI筆數"] > 0 or "失敗" in row["執行狀態"]:
            print(f"  - [{row['Customer Code']} {row['客戶簡稱']}] {row['執行狀態']} | {row['可發PI筆數']} 筆 | {row['總金額']:,.2f} {row['幣別']} | {row['信件主旨']}")
    _print_unlocked_items(res)
    _print_direct_client_alerts(res)


if __name__ == "__main__":
    main()
