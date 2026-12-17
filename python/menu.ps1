# Excel 密碼移除工具 - PowerShell 版本
# 設定控制台編碼為 UTF-8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$python = Join-Path $PSScriptRoot '..\.venv\Scripts\python.exe'
if (-not (Test-Path -LiteralPath $python -PathType Leaf)) {
    $python = 'python'
}
$inputDir = Join-Path $PSScriptRoot 'input'

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "    Excel 密碼移除工具" -ForegroundColor Green
Write-Host "    統一檔案命名規則版本" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host ""

# 檢查 Python 環境
Write-Host "檢查 Python 環境..." -ForegroundColor Yellow
try {
    $pythonVersion = & $python --version 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Host "錯誤：找不到 Python，請安裝 Python 3.9 或更高版本" -ForegroundColor Red
        Write-Host "請訪問 https://www.python.org/downloads/ 下載並安裝 Python" -ForegroundColor Red
        Read-Host "按 Enter 鍵退出"
        exit 1
    }
    Write-Host "Python 環境檢查通過：$pythonVersion" -ForegroundColor Green
} catch {
    Write-Host "錯誤：無法檢查 Python 環境" -ForegroundColor Red
    Read-Host "按 Enter 鍵退出"
    exit 1
}

# 檢查依賴
Write-Host "檢查依賴套件..." -ForegroundColor Yellow
try {
    $msoffcrypto = & $python -c "import msoffcrypto; print('msoffcrypto-tool 已安裝')" 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Host "安裝依賴套件..." -ForegroundColor Yellow
        & $python -m pip install -r (Join-Path $PSScriptRoot 'requirements.txt')
        if ($LASTEXITCODE -ne 0) {
            Write-Host "依賴套件安裝失敗" -ForegroundColor Red
            Read-Host "按 Enter 鍵退出"
            exit 1
        }
    } else {
        Write-Host "依賴套件檢查通過" -ForegroundColor Green
    }
} catch {
    Write-Host "依賴套件檢查失敗" -ForegroundColor Red
    Read-Host "按 Enter 鍵退出"
    exit 1
}

# 檢查檔案
Write-Host "檢查檔案..." -ForegroundColor Yellow
if (-not (Test-Path -LiteralPath $inputDir -PathType Container)) {
    Write-Host "建立 input 資料夾..." -ForegroundColor Yellow
    New-Item -ItemType Directory -Path $inputDir | Out-Null
    Write-Host "請將要處理的 Excel 檔案放入 input 資料夾" -ForegroundColor Cyan
    Write-Host ""
    Read-Host "按 Enter 鍵繼續"
}

# 檢查根目錄檔案
$rootFiles = Get-ChildItem -Path (Join-Path $inputDir '*') -Include "*.xlsx", "*.xls", "*.zip", "*.rar" -File -ErrorAction SilentlyContinue
$rootFilesExist = $rootFiles.Count -gt 0

# 檢查平台資料夾檔案
$platformFolders = @("Shopee_files", "MOMO_files", "PChome_files", "Yahoo_files", "ETMall_files", "mo_store_plus_files", "coupang_files")
$platformFilesExist = $false

foreach ($folder in $platformFolders) {
    $folderPath = Join-Path $inputDir $folder
    if (Test-Path $folderPath) {
        $files = Get-ChildItem -Path "$folderPath\*" -Include "*.xlsx", "*.xls", "*.zip", "*.rar" -File -ErrorAction SilentlyContinue
        if ($files.Count -gt 0) {
            $platformFilesExist = $true
            break
        }
    }
}

if (-not $rootFilesExist -and -not $platformFilesExist) {
    Write-Host "在 input 資料夾或平台資料夾中找不到檔案" -ForegroundColor Red
    Write-Host "請將 .xlsx、.xls、.zip 或 .rar 檔案放入：" -ForegroundColor Yellow
    Write-Host "  - input 資料夾（根目錄）" -ForegroundColor Cyan
    Write-Host "  - input\Shopee_files 資料夾（蝦皮平台檔案）" -ForegroundColor Cyan
    Write-Host "  - input\MOMO_files 資料夾（MOMO 平台檔案）" -ForegroundColor Cyan
    Write-Host "  - input\PChome_files 資料夾（PChome 平台檔案）" -ForegroundColor Cyan
    Write-Host "  - input\Yahoo_files 資料夾（Yahoo 平台檔案）" -ForegroundColor Cyan
    Write-Host "  - input\ETMall_files 資料夾（ETMall 平台檔案）" -ForegroundColor Cyan
    Write-Host "  - input\mo_store_plus_files 資料夾（MO Store Plus 平台檔案）" -ForegroundColor Cyan
    Write-Host "  - input\coupang_files 資料夾（Coupang 平台檔案）" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "檔案命名規則: {shop_id}_{shop_account}_{shop_name}_{執行日期時間}_{流水號}" -ForegroundColor Magenta
    Write-Host ""
    Read-Host "按 Enter 鍵退出"
    exit 1
}

Write-Host "正在啟動批次密碼移除工具..." -ForegroundColor White
Write-Host ""

try {
    & $python (Join-Path $PSScriptRoot 'scripts/excel_password_remover.py')
    if ($LASTEXITCODE -ne 0) {
        throw "程式結束代碼 $LASTEXITCODE"
    }
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "    執行完成" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
}
catch {
    Write-Host "錯誤：$($_.Exception.Message)" -ForegroundColor Red
    Read-Host "按 Enter 鍵退出"
    exit 1
}

Write-Host ""
Write-Host "按任意鍵退出..." -ForegroundColor Yellow
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
