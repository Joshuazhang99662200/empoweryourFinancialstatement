param(
    [Parameter(Mandatory=$true)][string]$WorkbookPath,
    [Parameter(Mandatory=$true)][string]$ReceiptPath
)
$ErrorActionPreference = 'Stop'
$excelApp = $null
$workbook = $null
try {
    Write-Output 'Starting independent Excel instance'
    $excelApp = New-Object -ComObject Excel.Application
    $excelApp.Visible = $false
    $excelApp.DisplayAlerts = $false
    $excelApp.AskToUpdateLinks = $false
    $excelApp.EnableEvents = $false
    $excelApp.AutomationSecurity = 3
    Write-Output 'Opening prepared workbook'
    $workbook = $excelApp.Workbooks.Open([IO.Path]::GetFullPath($WorkbookPath), 0, $false)
    $workbook.ForceFullCalculation = $false
    $excelApp.Calculation = -4105
    Write-Output 'Calculating workbook'
    $excelApp.CalculateFullRebuild()
    $timer = [Diagnostics.Stopwatch]::StartNew()
    # CalculateFullRebuild is synchronous. Some imported WPS workbooks keep
    # xlPending (2) after valid calculation; wait only while actually calculating.
    # Saved caches and cross-statement results are independently checked in Python.
    while ($excelApp.CalculationState -eq 1) {
        if ($timer.Elapsed.TotalSeconds -gt 120) { throw 'Excel calculation did not finish within 120 seconds.' }
        Start-Sleep -Milliseconds 100
    }
    $workbook.Worksheets.Item(6).Activate()
    Write-Output 'Saving recalculated workbook'
    $workbook.Save()
    $receipt = [ordered]@{engine='Microsoft Excel';version=$excelApp.Version;calculation='CalculateFullRebuild';calculation_state=$excelApp.CalculationState;completed_utc=[DateTime]::UtcNow.ToString('o')}
    [IO.File]::WriteAllText([IO.Path]::GetFullPath($ReceiptPath), ($receipt | ConvertTo-Json), [Text.UTF8Encoding]::new($false))
} finally {
    if ($null -ne $workbook) { $workbook.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbook) }
    if ($null -ne $excelApp) { $excelApp.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excelApp) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
