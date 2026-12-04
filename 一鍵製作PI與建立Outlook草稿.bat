@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo   自動製作人工 PI (.xls + .pdf) 並建立 Classic Outlook 草稿
echo ============================================================
echo.
echo [說明]
echo   1. 本工具會依「逐項放行 (By Line Item)」自動篩出可發 PI 項次，
echo      並排除 11/30 前 Auto PI、紀錄表已核銷項次與需改新價／延長效期項次。
echo   2. 僅會將信件存入 Outlook「草稿匣 (Drafts)」，絕不會自動寄出。
echo   3. 請將最新 SAP Backlog Excel 拖曳至此視窗後按 Enter；
echo      若直接按 Enter，將自動讀取本資料夾內最新的 Backlog 檔案。
echo.

set "BACKLOG_INPUT="
set /p "BACKLOG_INPUT=請拖曳 Backlog Excel 檔案（或直接按 Enter 自動偵測）："

if defined BACKLOG_INPUT (
    set "BACKLOG_INPUT=%BACKLOG_INPUT:"=%"
    echo.
    echo 正在執行：%BACKLOG_INPUT%
    uv run python pi_auto_generator.py "%BACKLOG_INPUT%"
) else (
    echo.
    echo 正在自動偵測本資料夾最新 Backlog 檔案並執行...
    uv run python pi_auto_generator.py
)

echo.
if %ERRORLEVEL% NEQ 0 (
    echo [錯誤] 執行過程發生異常，請檢視上方訊息。
) else (
    echo [完成] 請至 Classic Outlook「草稿匣」確認各客戶信件與 PDF 附件後寄出，
    echo        並將產出的「PI產出與回寫清單」內「待回寫_人工PI紀錄表」貼回紀錄表。
)
echo.
pause
