param([switch] $Excel)
$ErrorActionPreference = 'Stop'
$dir = Join-Path ([System.IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
New-Item -ItemType Directory -Path $dir | Out-Null
try {
    $audit = Join-Path $dir audit.json
    $history = Join-Path $dir history.json
    $reports = Join-Path $dir reports
    & "$PSScriptRoot/../Invoke-FleetAudit.ps1" -OutputPath $audit -HistoryPath $history | Out-Null
    & "$PSScriptRoot/../Export-FleetReport.ps1" -AuditPath $audit -OutputDirectory $reports -Excel:$Excel | Out-Null
    $summary = Get-Content (Join-Path $reports summary.json) -Raw | ConvertFrom-Json
    if ($summary.total -ne 6 -or $summary.counts.Compliant -ne 1 -or $summary.counts.NonCompliant -ne 3) { throw 'Incorrect counts' }
    if ($summary.compliancePercent -ne 25 -or $summary.evidenceCoveragePercent -ne 66.67) { throw 'Incorrect denominators' }
    if (@(Import-Csv (Join-Path $reports devices.csv)).Count -ne 6) { throw 'CSV record count incorrect' }
    if ($Excel) {
        $xlsx = Join-Path $reports fleet-audit.xlsx
        if (@(Import-Excel -Path $xlsx -WorksheetName Devices).Count -ne 6) { throw 'Excel device records incorrect' }
        if (@(Import-Excel -Path $xlsx -WorksheetName Summary).Count -lt 5) { throw 'Excel summary missing' }
    }
    $items = Get-Content $audit -Raw | ConvertFrom-Json
    $items[0].reasons = @('=1+1')
    ConvertTo-Json -InputObject @($items) -Depth 12 | Set-Content $audit
    & "$PSScriptRoot/../Export-FleetReport.ps1" -AuditPath $audit -OutputDirectory $reports | Out-Null
    $row = Import-Csv (Join-Path $reports devices.csv) | Where-Object Device -eq DEMO-0001
    if ($row.Reasons -ne "'=1+1") { throw 'Formula-like text was not escaped' }
    foreach ($item in $items) { $item.status = 'Unknown' }
    ConvertTo-Json -InputObject @($items) -Depth 12 | Set-Content $audit
    & "$PSScriptRoot/../Export-FleetReport.ps1" -AuditPath $audit -OutputDirectory $reports | Out-Null
    $summary = Get-Content (Join-Path $reports summary.json) -Raw | ConvertFrom-Json
    if ($null -ne $summary.compliancePercent -or $summary.evidenceCoveragePercent -ne 0) { throw 'Unknown-only denominator handled incorrectly' }
}
finally { Remove-Item $dir -Recurse -Force }
Write-Output 'Reporting, denominators and spreadsheet safety checks passed.'
