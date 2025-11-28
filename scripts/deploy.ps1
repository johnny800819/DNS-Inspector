# DNS_Inspector 部署腳本
# 用途：自動化將開發環境的檔案部署到生產環境

param(
    [Parameter(Mandatory = $false)]
    [string]$DeployPath = "C:\AuditLogs\DNS_Snapshots",
    
    [Parameter(Mandatory = $false)]
    [switch]$SkipBuild,
    
    [Parameter(Mandatory = $false)]
    [switch]$DryRun
)

# 設定錯誤處理
$ErrorActionPreference = "Stop"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "DNS_Inspector 部署腳本" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# 檢查是否在正確的目錄
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not (Test-Path "$ScriptDir\DNS_Inspector.spec")) {
    Write-Host "[錯誤] 請在 Source 目錄下執行此腳本！" -ForegroundColor Red
    exit 1
}

Write-Host "[資訊] 部署目標路徑: $DeployPath" -ForegroundColor Yellow
Write-Host ""

# 步驟 1：檢查並打包 Python 程式
if (-not $SkipBuild) {
    Write-Host "[步驟 1/5] 檢查是否需要重新打包..." -ForegroundColor Green
    
    if (Test-Path "$ScriptDir\dist\DNS_Inspector.exe") {
        $exeTime = (Get-Item "$ScriptDir\dist\DNS_Inspector.exe").LastWriteTime
        $pyTime = (Get-Item "$ScriptDir\src\dns_config_audit_v3.py").LastWriteTime
        
        if ($pyTime -gt $exeTime) {
            Write-Host "   偵測到 Python 程式已更新，準備重新打包..." -ForegroundColor Yellow
            
            if ($DryRun) {
                Write-Host "   [模擬] pyinstaller DNS_Inspector.spec" -ForegroundColor Gray
            }
            else {
                Write-Host "   執行: pyinstaller DNS_Inspector.spec"
                & pyinstaller DNS_Inspector.spec
                if ($LASTEXITCODE -ne 0) {
                    Write-Host "[錯誤] 打包失敗！" -ForegroundColor Red
                    exit 1
                }
            }
        }
        else {
            Write-Host "   執行檔是最新的，跳過打包。" -ForegroundColor Gray
        }
    }
    else {
        Write-Host "   找不到執行檔，開始打包..." -ForegroundColor Yellow
        
        if ($DryRun) {
            Write-Host "   [模擬] pyinstaller DNS_Inspector.spec" -ForegroundColor Gray
        }
        else {
            & pyinstaller DNS_Inspector.spec
            if ($LASTEXITCODE -ne 0) {
                Write-Host "[錯誤] 打包失敗！" -ForegroundColor Red
                exit 1
            }
        }
    }
}
else {
    Write-Host "[步驟 1/5] 跳過打包（使用 -SkipBuild 參數）" -ForegroundColor Gray
}

Write-Host ""

# 步驟 2：建立目錄結構
Write-Host "[步驟 2/5] 建立部署目錄結構..." -ForegroundColor Green

$directories = @(
    "$DeployPath\bin",
    "$DeployPath\bin\PowerShell_Scripts",
    "$DeployPath\bin\Python_Inspector"
)

foreach ($dir in $directories) {
    if ($DryRun) {
        Write-Host "   [模擬] 建立目錄: $dir" -ForegroundColor Gray
    }
    else {
        if (-not (Test-Path $dir)) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            Write-Host "   已建立: $dir" -ForegroundColor Gray
        }
        else {
            Write-Host "   已存在: $dir" -ForegroundColor Gray
        }
    }
}

Write-Host ""

# 步驟 3：複製 PowerShell 腳本
Write-Host "[步驟 3/5] 複製 PowerShell 腳本..." -ForegroundColor Green

$psSource = "$ScriptDir\scripts\dns_snapshots_v5.ps1"
$psDest = "$DeployPath\bin\PowerShell_Scripts\dns_snapshots_v5.ps1"

if ($DryRun) {
    Write-Host "   [模擬] $psSource -> $psDest" -ForegroundColor Gray
}
else {
    Copy-Item $psSource $psDest -Force
    Write-Host "   已複製: dns_snapshots_v5.ps1" -ForegroundColor Gray
}

Write-Host ""

# 步驟 4：複製 Python Inspector
Write-Host "[步驟 4/5] 複製 Python Inspector..." -ForegroundColor Green

$exeSource = "$ScriptDir\dist\DNS_Inspector.exe"
$exeDest = "$DeployPath\bin\Python_Inspector\DNS_Inspector.exe"

if ($DryRun) {
    Write-Host "   [模擬] $exeSource -> $exeDest" -ForegroundColor Gray
}
else {
    if (-not (Test-Path $exeSource)) {
        Write-Host "   [錯誤] 找不到執行檔: $exeSource" -ForegroundColor Red
        exit 1
    }
    Copy-Item $exeSource $exeDest -Force
    Write-Host "   已複製: DNS_Inspector.exe" -ForegroundColor Gray
}

# 複製或更新 config.ini
$configSource = "$ScriptDir\src\config.ini.template"
$configDest = "$DeployPath\bin\Python_Inspector\config.ini"

if ($DryRun) {
    Write-Host "   [模擬] $configSource -> $configDest" -ForegroundColor Gray
}
else {
    if (Test-Path $configDest) {
        Write-Host "   [警告] config.ini 已存在，不覆蓋。如需更新請手動處理。" -ForegroundColor Yellow
    }
    else {
        Copy-Item $configSource $configDest -Force
        Write-Host "   已建立: config.ini（請記得編輯此檔案）" -ForegroundColor Yellow
    }
}

Write-Host ""

# 步驟 5：複製批次檔
Write-Host "[步驟 5/5] 複製批次執行檔..." -ForegroundColor Green

$batSource = "$ScriptDir\scripts\run_audit.bat"
$batDest = "$DeployPath\bin\run_audit.bat"

if ($DryRun) {
    Write-Host "   [模擬] $batSource -> $batDest" -ForegroundColor Gray
}
else {
    Copy-Item $batSource $batDest -Force
    Write-Host "   已複製: run_audit.bat" -ForegroundColor Gray
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "部署完成！" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

if (-not $DryRun) {
    Write-Host "下一步操作建議：" -ForegroundColor Yellow
    Write-Host "1. 編輯配置檔：" -ForegroundColor White
    Write-Host "   notepad $DeployPath\bin\Python_Inspector\config.ini" -ForegroundColor Gray
    Write-Host ""
    Write-Host "2. 檢查 PowerShell 腳本設定：" -ForegroundColor White
    Write-Host "   notepad $DeployPath\bin\PowerShell_Scripts\dns_snapshots_v5.ps1" -ForegroundColor Gray
    Write-Host ""
    Write-Host "3. 測試執行：" -ForegroundColor White
    Write-Host "   cd $DeployPath\bin" -ForegroundColor Gray
    Write-Host "   .\run_audit.bat" -ForegroundColor Gray
    Write-Host ""
}
else {
    Write-Host "[資訊] 這是模擬執行，實際檔案未被修改。" -ForegroundColor Yellow
    Write-Host "       移除 -DryRun 參數以執行真正的部署。" -ForegroundColor Yellow
}
