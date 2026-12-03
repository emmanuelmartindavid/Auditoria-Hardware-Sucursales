$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/../src/FleetAudit.psm1" -Force
function Assert-True($Condition, $Message) {
    if (-not $Condition) { throw $Message }
}
function Assert-Rejected([scriptblock] $Action) {
    $rejected = $false
    try { & $Action | Out-Null } catch { $rejected = $true }
    if (-not $rejected) { throw 'Expected rejection' }
}
$fixture = [pscustomobject]@{
    device='DEMO-0001'; collectionStatus='Collected'; ramBytes=8GB
    systemDisk=[pscustomobject]@{mediaType='SSD'; sizeBytes=256000000000L}
}
$t1 = [datetimeoffset]'2026-01-01T00:00:00Z'
$t2 = $t1.AddDays(1)
$t3 = $t2.AddDays(1)
$first = Get-FleetHistoryEntry -Snapshot $fixture -Previous $null -ObservedAt $t1
Assert-True ($first.status -eq 'Compliant') 'Initial verdict'
$offline = [pscustomobject]@{device='DEMO-0001'; collectionStatus='Offline'; ramBytes=$null; systemDisk=$null}
$second = Get-FleetHistoryEntry -Snapshot $offline -Previous $first -ObservedAt $t2
Assert-True ($second.lastCompliantAt -eq $first.lastCompliantAt) 'Compliance date lost'
Assert-True ($null -eq $second.hardwareChanged) 'Offline is not hardware change'
$fixture.ramBytes = 4GB
$third = Get-FleetHistoryEntry -Snapshot $fixture -Previous $second -ObservedAt $t3
Assert-True ($third.hardwareChanged -eq $true -and $third.status -eq 'NonCompliant') 'Hardware regression missed'
Assert-True ($third.lastCompliantAt -eq $first.lastCompliantAt) 'Historical date lost'
Assert-Rejected { Get-FleetHistoryEntry -Snapshot $fixture -Previous $third -ObservedAt $t2 }
$fixture.ramBytes = '8589934592'
Assert-Rejected { Get-FleetCompliance $fixture }
$fixture.ramBytes = -1
Assert-Rejected { Get-FleetCompliance $fixture }
$fixture.ramBytes = 8GB
$fixture.systemDisk.sizeBytes = -1
Assert-Rejected { Get-FleetCompliance $fixture }
$fixture.systemDisk.sizeBytes = 256000000000L
$fixture.collectionStatus = 'Offline'
Assert-Rejected { Get-FleetCompliance $fixture }
$fixture.collectionStatus = 'Collected'
$dir = Join-Path ([System.IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
New-Item -ItemType Directory -Path $dir | Out-Null
try {
    $inputFile = Join-Path $dir input.json
    $report = Join-Path $dir report.json
    $history = Join-Path $dir history.json
    ConvertTo-Json -InputObject @($fixture) -Depth 5 | Set-Content $inputFile
    $runner = "$PSScriptRoot/../Invoke-FleetAudit.ps1"
    & $runner -InputPath $inputFile -OutputPath $report -HistoryPath $history -ObservedAt $t1 | Out-Null
    ConvertTo-Json -InputObject @($offline) -Depth 5 | Set-Content $inputFile
    & $runner -InputPath $inputFile -OutputPath $report -HistoryPath $history -ObservedAt $t2 | Out-Null
    $loaded = Get-Content $history -Raw | ConvertFrom-Json
    Assert-True ($loaded.entries.Count -eq 2) 'History was not appended'
    Assert-True (([datetimeoffset]$loaded.entries[1].lastCompliantAt) -eq $t1) 'Persisted date lost'
    $before = Get-FileHash $history
    Assert-Rejected { & $runner -InputPath $inputFile -OutputPath $report -HistoryPath $history -ObservedAt $t1 }
    Assert-True ((Get-FileHash $history).Hash -eq $before.Hash) 'Rejected run modified history'
    ConvertTo-Json -InputObject @($fixture,$fixture) -Depth 5 | Set-Content $inputFile
    Assert-Rejected { & $runner -InputPath $inputFile -OutputPath $report -HistoryPath $history -ObservedAt $t3 }
    Assert-True ((Get-FileHash $history).Hash -eq $before.Hash) 'Duplicate run modified history'
}
finally { Remove-Item $dir -Recurse -Force }
Write-Output 'History, schema and persistence checks passed.'
