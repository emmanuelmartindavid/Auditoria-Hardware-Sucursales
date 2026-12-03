[CmdletBinding()]
param(
    [string] $AuditPath = "$PSScriptRoot/artifacts/audit.json",
    [string] $OutputDirectory = "$PSScriptRoot/artifacts/reports",
    [switch] $Excel
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
function Protect-Cell([string] $Value) {
    if ($Value -match '^\s*[=+@-]') { return "'" + $Value }
    return $Value
}
$items = Get-Content -LiteralPath $AuditPath -Raw | ConvertFrom-Json -NoEnumerate
if ($items -isnot [array] -or $items.Count -eq 0) { throw 'Expected nonempty audit array' }
$statuses = @('Compliant','NonCompliant','Unknown','Offline','Error')
$seen = @{}
$policy = $items[0]
$rows = @(foreach ($item in ($items | Sort-Object device)) {
    if ($item.device -cnotmatch '^DEMO-[0-9]{4}$' -or $seen.ContainsKey($item.device) -or
        $item.simulation -ne $true -or $item.status -cnotin $statuses) { throw 'Invalid report entry' }
    if ($item.minimumRamGiB -ne $policy.minimumRamGiB -or $item.minimumSsdGB -ne $policy.minimumSsdGB) {
        throw 'A report must represent one policy'
    }
    if ($null -ne $item.previousStatus -and $item.previousStatus -cnotin $statuses) { throw 'Invalid previous status' }
    $seen[$item.device] = $true
    [pscustomobject][ordered]@{
        Device = $item.device
        Status = $item.status
        PreviousStatus = $item.previousStatus
        HardwareChanged = $item.hardwareChanged
        ObservedAt = ([datetimeoffset] $item.observedAt).ToUniversalTime().ToString('o')
        LastCompliantAt = if ($null -ne $item.lastCompliantAt) { ([datetimeoffset] $item.lastCompliantAt).ToUniversalTime().ToString('o') }
        LastEvidenceAt = if ($null -ne $item.lastEvidenceAt) { ([datetimeoffset] $item.lastEvidenceAt).ToUniversalTime().ToString('o') }
        LastKnownRamGiB = if ($null -ne $item.lastEvidence) { [math]::Round($item.lastEvidence.ramBytes / 1GB, 2) }
        LastKnownSystemDisk = if ($null -ne $item.lastEvidence) { Protect-Cell $item.lastEvidence.systemDisk.mediaType }
        LastKnownSsdGB = if ($null -ne $item.lastEvidence -and $item.lastEvidence.systemDisk.mediaType -eq 'SSD') {
            [math]::Round($item.lastEvidence.systemDisk.sizeBytes / 1000000000, 2)
        }
        Reasons = Protect-Cell ($item.reasons -join '; ')
    }
})
$counts = [ordered]@{}
foreach ($status in $statuses) { $counts[$status] = @($rows | Where-Object Status -eq $status).Count }
$known = $counts.Compliant + $counts.NonCompliant
$summary = [pscustomobject][ordered]@{
    simulation = $true
    total = $rows.Count
    counts = $counts
    determinate = $known
    compliancePercent = if ($known -gt 0) { [math]::Round(100.0 * $counts.Compliant / $known, 2) }
    evidenceCoveragePercent = [math]::Round(100.0 * $known / $rows.Count, 2)
    changedHardware = @($rows | Where-Object HardwareChanged -eq $true).Count
    becameCompliant = @($rows | Where-Object { $_.Status -eq 'Compliant' -and $_.PreviousStatus -eq 'NonCompliant' }).Count
    regressed = @($rows | Where-Object { $_.Status -eq 'NonCompliant' -and $_.PreviousStatus -eq 'Compliant' }).Count
    minimumRamGiB = $policy.minimumRamGiB
    minimumSsdGB = $policy.minimumSsdGB
}
if ($Excel) {
    Import-Module ImportExcel -RequiredVersion 7.8.10 -ErrorAction Stop
}
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$rows | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'devices.csv') -NoTypeInformation -Encoding utf8
$summaryRows = @(foreach ($status in $statuses) {
    [pscustomobject]@{ Metric = $status; Value = $counts[$status] }
})
$summaryRows += @(
    [pscustomobject]@{ Metric='Total'; Value=$summary.total }
    [pscustomobject]@{ Metric='Compliance percent (determinate only)'; Value=$summary.compliancePercent }
    [pscustomobject]@{ Metric='Evidence coverage percent'; Value=$summary.evidenceCoveragePercent }
    [pscustomobject]@{ Metric='Changed hardware'; Value=$summary.changedHardware }
    [pscustomobject]@{ Metric='Became compliant'; Value=$summary.becameCompliant }
    [pscustomobject]@{ Metric='Regressed'; Value=$summary.regressed }
)
ConvertTo-Json -InputObject $summary -Depth 6 | Set-Content -LiteralPath (Join-Path $OutputDirectory 'summary.json') -Encoding utf8
$summaryRows | Export-Csv -LiteralPath (Join-Path $OutputDirectory 'summary.csv') -NoTypeInformation -Encoding utf8
if ($Excel) {
    $xlsx = Join-Path $OutputDirectory 'fleet-audit.xlsx'
    $temp = Join-Path $OutputDirectory ("fleet-" + [guid]::NewGuid().ToString() + '.xlsx')
    try {
        $rows | Export-Excel -Path $temp -WorksheetName Devices -AutoFilter -FreezeTopRow -BoldTopRow -AutoSize
        $summaryRows | Export-Excel -Path $temp -WorksheetName Summary -AutoFilter -FreezeTopRow -BoldTopRow -AutoSize
        [System.IO.File]::Move([System.IO.Path]::GetFullPath($temp), [System.IO.Path]::GetFullPath($xlsx), $true)
    }
    finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force } }
}
$summary
