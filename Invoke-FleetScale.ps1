[CmdletBinding()]
param(
    [ValidateRange(20,9999)] [int] $Devices = 2000,
    [string] $OutputDirectory = "$PSScriptRoot/artifacts/scale",
    [switch] $Excel
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$work = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
New-Item -ItemType Directory -Path $work | Out-Null
try {
    $inputFile = Join-Path $work 'snapshots.json'
    $auditFile = Join-Path $work 'audit.json'
    $historyFile = Join-Path $work 'history.json'
    $start = [datetimeoffset]'2026-01-01T00:00:00Z'
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $first = @(for ($i=1; $i -le $Devices; $i++) {
        [pscustomobject]@{
            device = 'DEMO-{0:D4}' -f $i
            collectionStatus = 'Collected'
            ramBytes = if ($i % 4 -eq 0) { 4GB } else { 8GB }
            systemDisk = [pscustomobject]@{mediaType='SSD';sizeBytes=256000000000L}
        }
    })
    ConvertTo-Json -InputObject $first -Depth 5 | Set-Content -LiteralPath $inputFile
    & "$PSScriptRoot/Invoke-FleetAudit.ps1" -InputPath $inputFile -OutputPath $auditFile -HistoryPath $historyFile -ObservedAt $start | Out-Null
    $second = @(for ($i=1; $i -le $Devices; $i++) {
        $id = 'DEMO-{0:D4}' -f $i
        if ($i % 20 -eq 0) {
            [pscustomobject]@{device=$id;collectionStatus='Offline';ramBytes=$null;systemDisk=$null}
        } else {
            [pscustomobject]@{
                device=$id;collectionStatus='Collected'
                ramBytes=if ($i % 20 -eq 1) { 4GB } else { 8GB }
                systemDisk=[pscustomobject]@{mediaType='SSD';sizeBytes=256000000000L}
            }
        }
    })
    ConvertTo-Json -InputObject $second -Depth 5 | Set-Content -LiteralPath $inputFile
    & "$PSScriptRoot/Invoke-FleetAudit.ps1" -InputPath $inputFile -OutputPath $auditFile -HistoryPath $historyFile -ObservedAt $start.AddDays(1) | Out-Null
    $timer.Stop()
    $summary = & "$PSScriptRoot/Export-FleetReport.ps1" -AuditPath $auditFile -OutputDirectory $OutputDirectory -Excel:$Excel
    $rows = Get-Content -LiteralPath $historyFile -Raw | ConvertFrom-Json
    $expectedOffline = [int][math]::Floor($Devices / 20)
    $expectedRegressed = [int][math]::Ceiling($Devices / 20)
    $expectedImproved = [int][math]::Floor($Devices / 4) - $expectedOffline
    if ($rows.entries.Count -ne 2 * $Devices -or
        $summary.total -ne $Devices -or
        $summary.counts.Offline -ne $expectedOffline -or
        $summary.counts.NonCompliant -ne $expectedRegressed -or
        $summary.counts.Compliant -ne ($Devices - $expectedOffline - $expectedRegressed) -or
        $summary.becameCompliant -ne $expectedImproved -or
        $summary.regressed -ne $expectedRegressed -or
        $summary.changedHardware -ne ($expectedImproved + $expectedRegressed)) {
        throw 'Scale scenario did not match expected results'
    }
    $result = [pscustomobject]@{
        simulation = $true
        devices = $Devices
        observations = $rows.entries.Count
        auditElapsedSeconds = [math]::Round($timer.Elapsed.TotalSeconds,3)
        summary = $summary
    }
    ConvertTo-Json -InputObject $result -Depth 8 | Set-Content -LiteralPath (Join-Path $OutputDirectory 'scale-result.json')
    $result | ConvertTo-Json -Depth 8
}
finally { Remove-Item -LiteralPath $work -Recurse -Force }
