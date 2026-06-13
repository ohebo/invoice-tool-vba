param(
    [string]$OutputPath = ""
)

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir = Split-Path -Parent $scriptDir

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $rootDir "dist\invoice_tool.xlsm"
}

$OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
$outputDir = Split-Path -Parent $OutputPath
$archiveDir = Join-Path $outputDir "archive"
$vbaDir = Join-Path $rootDir "src\vba"
$modulePath = Join-Path $vbaDir "modInvoiceTool.bas"
$thisWorkbookPath = Join-Path $vbaDir "ThisWorkbookCode.bas"

foreach ($path in @($modulePath, $thisWorkbookPath)) {
    if (-not (Test-Path -LiteralPath $path)) {
        throw "Required VBA source file was not found: $path"
    }
}

New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

if (Test-Path -LiteralPath $OutputPath) {
    New-Item -ItemType Directory -Force -Path $archiveDir | Out-Null
    $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $backup = Join-Path $archiveDir ("invoice_tool_{0}.xlsm" -f $stamp)
    Move-Item -LiteralPath $OutputPath -Destination $backup
    Write-Host "Existing workbook moved to: $backup"
}

$moduleCode = [System.IO.File]::ReadAllText($modulePath, [System.Text.Encoding]::UTF8)
$thisWorkbookCode = [System.IO.File]::ReadAllText($thisWorkbookPath, [System.Text.Encoding]::UTF8)
$logPath = Join-Path $outputDir "build.log"
if (Test-Path -LiteralPath $logPath) {
    Remove-Item -LiteralPath $logPath -Force
}

function Write-BuildLog {
    param([string]$Message)
    $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Message
    [System.IO.File]::AppendAllText($logPath, $line + [Environment]::NewLine, [System.Text.Encoding]::UTF8)
    Write-Host $Message
}

$securityPath = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
$hadSecurityKey = Test-Path $securityPath
if (-not $hadSecurityKey) {
    New-Item -Path $securityPath -Force | Out-Null
}

$oldAccessProperty = Get-ItemProperty -Path $securityPath -Name AccessVBOM -ErrorAction SilentlyContinue
$hadAccessValue = $null -ne $oldAccessProperty
$oldAccessValue = if ($hadAccessValue) { $oldAccessProperty.AccessVBOM } else { $null }

$excel = $null
$workbook = $null

try {
    Write-BuildLog "Temporarily enabling AccessVBOM."
    New-ItemProperty -Path $securityPath -Name AccessVBOM -Value 1 -PropertyType DWord -Force | Out-Null

    Write-BuildLog "Starting Excel."
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1

    Write-BuildLog "Creating workbook."
    $workbook = $excel.Workbooks.Add()
    $vbProject = $workbook.VBProject
    if ($null -eq $vbProject) {
        throw "Excel did not expose VBProject. Enable 'Trust access to the VBA project object model' and rerun this script."
    }

    Write-BuildLog "Adding standard VBA module."
    $module = $vbProject.VBComponents.Add(1)
    $module.Name = "modInvoiceTool"
    $module.CodeModule.AddFromString($moduleCode)

    Write-BuildLog "Adding ThisWorkbook event code."
    $thisWorkbook = $vbProject.VBComponents.Item("ThisWorkbook")
    $thisWorkbook.CodeModule.AddFromString($thisWorkbookCode)

    Write-BuildLog "Running InitializeWorkbookLayout."
    $excel.Run("InitializeWorkbookLayout")

    Write-BuildLog "Saving macro-enabled workbook."
    $xlOpenXMLWorkbookMacroEnabled = 52
    $workbook.SaveAs($OutputPath, $xlOpenXMLWorkbookMacroEnabled)
    Write-BuildLog "Resetting default PDF folder."
    $excel.Run("ResetDefaultPdfFolder")
    $workbook.Save()

    Write-BuildLog "Created workbook: $OutputPath"
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($true) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }

    if ($excel -ne $null) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }

    if ($hadAccessValue) {
        New-ItemProperty -Path $securityPath -Name AccessVBOM -Value $oldAccessValue -PropertyType DWord -Force | Out-Null
    }
    else {
        Remove-ItemProperty -Path $securityPath -Name AccessVBOM -ErrorAction SilentlyContinue
        if (-not $hadSecurityKey) {
            Remove-Item -Path $securityPath -ErrorAction SilentlyContinue
        }
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
