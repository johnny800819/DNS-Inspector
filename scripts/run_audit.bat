@echo off
chcp 65001 >nul
setlocal

echo.
echo =================================================================
echo  DNS_Inspector - 自動化稽核腳本啟動
echo  執行時間: %date% %time%
echo =================================================================
echo.

REM === 自動判斷執行環境 ===
REM 檢查是否存在 PowerShell_Scripts 目錄（生產環境）
if exist "%~dp0PowerShell_Scripts\" (
    set "PS_SCRIPT=%~dp0PowerShell_Scripts\dns_snapshots_v5.ps1"
    set "PY_INSPECTOR=%~dp0Python_Inspector\DNS_Inspector.exe"
    echo [環境] 已偵測到生產環境配置
) else (
    REM 開發環境路徑
    set "PS_SCRIPT=%~dp0dns_snapshots_v5.ps1"
    set "PY_INSPECTOR=%~dp0..\dist\DNS_Inspector.exe"
    echo [環境] 已偵測到開發環境配置
)

echo.
echo [步驟 1/2] 正在執行 DNS 快照匯出...
echo 腳本路徑: %PS_SCRIPT%

REM 檢查 PowerShell 腳本是否存在
if not exist "%PS_SCRIPT%" (
    echo [錯誤] 找不到 PowerShell 腳本: %PS_SCRIPT%
    echo.
    pause
    exit /b 1
)

REM 執行 PowerShell 腳本，並繞過執行原則限制
powershell.exe -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%"
if errorlevel 1 (
    echo [警告] PowerShell 腳本執行時出現錯誤（錯誤碼: %errorlevel%）
    echo 繼續執行稽核程式...
)
echo.

echo [步驟 2/2] 正在執行 DNS 稽核比對與報告產出...
echo 執行檔路徑: %PY_INSPECTOR%

REM 檢查 Python Inspector 是否存在
if not exist "%PY_INSPECTOR%" (
    echo [錯誤] 找不到稽核程式: %PY_INSPECTOR%
    echo.
    pause
    exit /b 1
)

REM 執行 Python 封裝的稽核工具
"%PY_INSPECTOR%"
if errorlevel 1 (
    echo [錯誤] 稽核程式執行失敗（錯誤碼: %errorlevel%）
    echo.
    pause
    exit /b %errorlevel%
)
echo.

echo =================================================================
echo  所有任務執行完畢
echo  完成時間: %date% %time%
echo =================================================================
echo.

endlocal
pause