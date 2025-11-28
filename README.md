# DNS_Inspector 自動化組態稽核專案

> **自動化 DNS 伺服器組態變更追蹤與稽核報告系統**

## 📋 專案簡介

DNS_Inspector 是一個針對 Windows DNS Server 設計的自動化稽核工具，透過定期快照比對機制，自動追蹤 DNS 組態變更並產生精美的 Excel 稽核報告。

### 主要功能

- ✅ **自動化快照**：透過 PowerShell 腳本定期匯出 DNS 組態
- ✅ **智慧比對**：比對最新兩份快照，識別新增/刪除的 DNS 紀錄
- ✅ **精美報告**：自動產生格式化的 Excel 稽核報告
- ✅ **郵件通知**：當偵測到變更時，自動寄送報告通知
- ✅ **生命週期管理**：自動清理過期的快照、報告與日誌
- ✅ **穩定性檢查**：確保快照資料完整性與一致性

### 架構說明

本專案包含兩個核心元件：

1. **PowerShell 快照腳本** (`dns_snapshots_v5.ps1`)
   - 從 DNS 伺服器匯出正向對應區域（A/AAAA 紀錄）
   - 匯出條件式轉寄站設定
   - 內建穩定性檢查機制，避免快照資料不完整

2. **Python 稽核程式** (`dns_config_audit_v3.py`)
   - 比對最新的兩份 CSV 快照
   - 產生 Excel 格式的稽核報告
   - 寄送郵件通知
   - 執行檔案生命週期管理

---

## 🎯 完整工作流程總覽

### 開發者工作流程（程式碼更新時）

```mermaid
graph LR
    A[修改 Python 程式碼] --> B[封裝為 EXE]
    B --> C[使用 deploy.ps1 部署]
    C --> D[編輯生產環境設定]
    D --> E[測試執行]
```

**詳細步驟**：

```powershell
# 步驟 1：封裝（在開發環境）
請參閱「封裝指南」

# 步驟 2：部署（自動化）
cd scripts
.\deploy.ps1 -SkipBuild

# 步驟 3：配置（在生產環境）
notepad C:\AuditLogs\DNS_Snapshots\bin\Python_Inspector\config.ini

# 步驟 4：測試
cd C:\AuditLogs\DNS_Snapshots\bin
.\run_audit.bat
```

### 使用者工作流程（僅部署）

如果您只是要部署已經打包好的程式：

```powershell
# 使用自動化部署
cd Source\scripts
.\deploy.ps1 -SkipBuild

# 或手動複製檔案到生產環境
# 詳見「部署與安裝」章節
```

### 生產環境執行（自動化）

設定 Windows 工作排程器，每日自動執行：

```
工作排程器 → DNS 自動稽核
觸發: 每日凌晨 2:00
執行: C:\AuditLogs\DNS_Snapshots\bin\run_audit.bat
```

---

### 重新封裝（程式碼更新後）

當您修改 `dns_config_audit_v3.py` 後，重新封裝的流程：

```powershell
# 1. 導覽至專案目錄
cd Source

# 2. 啟用虛擬環境（進入乾淨的打包環境）
.\venv\Scripts\activate

# 3. 清理舊建置
Remove-Item -Recurse -Force build, dist -ErrorAction SilentlyContinue

# 4. 重新封裝
請參閱「封裝指南」

# 5. 退出虛擬環境
deactivate
```

> **專業提示**：每次封裝前都要先啟用虛擬環境（`activate`），這能確保使用正確的套件版本，避免打包出肥大或錯誤的執行檔。


## 📦 部署與安裝

### 生產環境部署結構

建議在 DNS 伺服器上建立以下目錄結構：

```
C:\AuditLogs\DNS_Snapshots\
├── bin\                                   # 執行檔目錄
│   ├── PowerShell_Scripts\
│   │   └── dns_snapshots_v5.ps1           # PowerShell 快照腳本
│   ├── Python_Inspector\
│   │   ├── DNS_Inspector.exe              # Python 稽核程式
│   │   └── config.ini                     # 配置檔（與 exe 同目錄）
│   └── run_audit.bat                      # 一鍵執行批次檔
├── Reports\                               # 稽核報告輸出目錄（自動建立）
├── Logs\                                  # 日誌檔案目錄（自動建立）
└── *.csv                                  # 快照檔案（自動產生）
```

### 部署步驟

> **重要**：部署前請先完成「封裝為執行檔」步驟，確保 `dist/` 目錄中有 `DNS_Inspector.exe`。

#### 生產環境部署

**基本用法**：

```powershell
# 在開發環境的 Source 目錄下
cd Source\scripts

# 部署到預設路徑（C:\AuditLogs\DNS_Snapshots）
.\deploy.ps1 -SkipBuild

# 或部署到自訂路徑
.\deploy.ps1 -SkipBuild -DeployPath "Server ... \AuditLogs\DNS_Snapshots"
```

**deploy.ps1 會自動執行**：

1. ✅ 建立標準目錄結構
   ```
   Server ... \AuditLogs\DNS_Snapshots\
   ├── bin\
   │   ├── PowerShell_Scripts\
   │   ├── Python_Inspector\
   │   └── run_audit.bat
   ```

2. ✅ 複製 PowerShell 腳本
   - `scripts\dns_snapshots_v5.ps1` → `bin\PowerShell_Scripts\`

3. ✅ 複製 Python Inspector
   - `dist\DNS_Inspector.exe` → `bin\Python_Inspector\`
   - `src\config.ini.template` → `bin\Python_Inspector\config.ini`（如果不存在）

4. ✅ 複製批次執行檔
   - `scripts\run_audit.bat` → `bin\`

5. ✅ 顯示後續設定提示

**部署完成後的提示**：

```
下一步操作建議：
1. 編輯配置檔：
   notepad C:\AuditLogs\DNS_Snapshots\bin\Python_Inspector\config.ini

2. 檢查 PowerShell 腳本設定：
   notepad C:\AuditLogs\DNS_Snapshots\bin\PowerShell_Scripts\dns_snapshots_v5.ps1

3. 測試執行：
   cd C:\AuditLogs\DNS_Snapshots\bin
   .\run_audit.bat
```

**參數說明**：
- `-SkipBuild`：跳過重新打包，使用現有的 `dist\DNS_Inspector.exe`
- `-DeployPath`：指定部署目標路徑（預設為 `C:\AuditLogs\DNS_Snapshots`）
- `-DryRun`：模擬執行，不實際複製檔案（用於測試）

#### 開發環境部署

1. **Clone 專案**
   ```powershell
   git clone <repository-url> DNS_Inspector
   cd DNS_Inspector\Source
   ```

2. **建立虛擬環境並安裝相依套件**
   ```powershell
   python -m venv venv
   .\venv\Scripts\Activate.ps1
   pip install -r docs\requirements.txt
   ```

3. **準備配置檔**
   ```powershell
   cd src
   Copy-Item config.ini.template config.ini
   # 編輯 config.ini 設定路徑
   ```

4. **測試執行**
   ```powershell
   # 測試 Python 程式
   python dns_config_audit_v3.py
   ```

---

## 🚀 執行方式

這是最簡單的執行方式，會自動依序執行快照和稽核：

```powershell
# 在生產環境
cd C:\AuditLogs\DNS_Snapshots\bin
.\run_audit.bat
```

批次檔會自動：
1. 判斷執行環境（生產或開發）
2. 執行 PowerShell 快照腳本
3. 執行 Python 稽核程式
4. 顯示執行狀態與錯誤訊息

**特色**：
- ✅ 自動環境偵測
- ✅ 錯誤檢查與提示
- ✅ 支援中文輸出
- ✅ 顯示執行時間

---

## ⚙️ 配置說明

### config.ini 主要設定項目

```ini
[Paths]
# 快照檔案存放目錄
snapshot_directory = C:\AuditLogs\DNS_Snapshots

# 報告輸出目錄
report_output_directory = C:\AuditLogs\DNS_Snapshots\Reports

# 日誌存放目錄
log_directory = C:\AuditLogs\DNS_Snapshots\Logs

[Policy]
# 檔案保留天數
days_to_keep_snapshots = 30
days_to_keep_reports = 365
days_to_keep_logs = 30

# 是否自動清理舊檔案
cleanup_snapshots = True
cleanup_reports = True
cleanup_logs = True

[Email]
# 錯誤通知郵件設定
enabled = True
smtp_server = your-smtp-server.com
smtp_port = 25
sender = dns-inspector@your-domain.com
receivers = admin@your-domain.com

[ReportEmail]
# 稽核報告郵件設定
enabled = True
subject = [DNS 稽核通知] DNS 組態變更報告
receivers = dns-admin@your-domain.com
attach_report = True
```

### PowerShell 腳本設定

編輯 `dns_snapshots_v5.ps1` 的設定區塊（第 14-29 行）：

```powershell
# 快照存放路徑
$ExportPath = "C:\AuditLogs\DNS_Snapshots"

# IP 位址過濾模式（空陣列代表全部納入）
$IpAddressPatternsToInclude = @()

# 日誌目錄
$LogDirectory = "C:\AuditLogs\DNS_Snapshots\Logs"

# 郵件告警設定（穩定性檢查失敗時使用）
$SmtpServer = "your-smtp-server.com"
$SmtpPort   = 25
$MailFrom   = "dns-inspector@your-domain.com"
$MailTo     = "admin@your-domain.com"
```

---

## 📊 輸出範例

### Excel 稽核報告內容

報告包含以下區塊：

1. **報告標題與時間戳記**
2. **本次快照統計**
   - 正向對應區域總筆數
   - 條件式轉寄站總筆數
3. **正向對應區域變更**
   - 🟢 新增 (CREATED)
   - 🔴 刪除 (DELETED)
4. **條件式轉寄站變更**
   - 🟢 新增 (CREATED)
   - 🔴 刪除 (DELETED)

### 日誌檔案

- **Python 稽核日誌**：`dns_audit_YYYY-MM-DD.log`
- **PowerShell 快照日誌**：`dns_export_YYYY-MM-DD.log`

---

## 🔧 專案結構

### 開發環境結構

```
Source/
├── README.md                       # 專案說明文檔
├── .gitignore                      # Git 忽略清單
├── DNS_Inspector.spec              # PyInstaller 打包配置
├── upx.exe                         # UPX 壓縮工具
│
├── src/                            # 原始碼目錄
│   ├── dns_config_audit_v3.py      # Python 主程式
│   ├── config.ini                  # 實際配置（.gitignore）
│   └── config.ini.template         # 配置範本
│
├── scripts/                        # 腳本目錄
│   ├── dns_snapshots_v5.ps1        # PowerShell 快照腳本
│   ├── run_audit.bat               # 一鍵執行批次檔
│   └── deploy.ps1                  # 自動化部署腳本
│
├── docs/                           # 文檔目錄
│   ├── requirements.txt            # Python 相依套件清單
│   └── 封裝指南.docx                # 封裝說明
│
├── dist/                           # 打包輸出目錄（.gitignore）
│   └── DNS_Inspector.exe           # 打包好的執行檔
│
├── build/                          # 建置暫存（.gitignore）
├── venv/                           # 虛擬環境（.gitignore）
└── 歷史版本留存/                    # 歷史版本參考
```

### 生產環境結構（實際部署）

```
C:\AuditLogs\DNS_Snapshots\
├── bin\
│   ├── PowerShell_Scripts\
│   │   └── dns_snapshots_v5.ps1
│   ├── Python_Inspector\
│   │   ├── DNS_Inspector.exe
│   │   └── config.ini
│   └── run_audit.bat
├── Reports\                        
├── Logs\                           
├── Zones_應用層_*.csv            
└── ConditionalForwarders_*.csv    
```

### 主要依賴套件

- `pandas` - 資料處理與 CSV 讀寫
- `openpyxl` - Excel 報告產生
- `configparser` - 配置檔解析（Python 內建）

---

## ❓ 疑難排解

### 常見問題

**Q1: 執行時提示「找不到 config.ini」**

```
FileNotFoundError: 設定檔 'config.ini' 不存在於腳本目錄
```

**解決方法**：
- 確認 `config.ini` 與執行檔或 .py 檔在同一目錄
- 從 `config.ini.template` 複製一份並修改

---

**Q2: PowerShell 腳本報告「穩定性檢查超時」**

**原因**：DNS 伺服器資料在取樣期間持續變動

**解決方法**：
- 調整腳本的 `$delaySeconds` 參數（預設 300 秒）
- 調整 `$requiredMatches` 參數（預設連續 3 次一致）
- 檢查是否有其他程序正在修改 DNS 設定

---

**Q3: 郵件無法寄送**

**檢查項目**：
1. SMTP 伺服器位址與連接埠是否正確
2. 防火牆是否允許 SMTP 連線
3. 寄件人與收件人 Email 格式是否正確
4. 是否需要 SMTP 認證（目前版本不支援，需修改程式碼）

---

**Q4: Excel 報告中文顯示亂碼**

**原因**：CSV 編碼問題

**解決方法**：
- 確認 PowerShell 腳本使用 `UTF8` 編碼匯出
- 檢查 Python 讀取時是否指定正確編碼

---

## 📄 授權資訊

本專案為內部使用工具，僅供組織內部使用。

---