[CmdletBinding()]
param(
    [string] $InputPath = "$PSScriptRoot/fixtures/snapshots.json",
    [string] $OutputPath = "$PSScriptRoot/artifacts/audit.json",
    [string] $HistoryPath = "$PSScriptRoot/artifacts/history.json",
    [ValidateRange(1, 1024)] [int] $MinimumRamGiB = 7,
    [ValidateRange(1, 100000)] [int] $MinimumSsdGB = 128,
    [datetimeoffset] $ObservedAt = [datetimeoffset]::UtcNow
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Import-Module "$PSScriptRoot/src/FleetAudit.psm1" -Force

function Write-AtomicJson {
    param([string] $Path, [object] $Value)
    $temporary = "$Path.$([guid]::NewGuid()).tmp"
    try {
        ConvertTo-Json -InputObject $Value -Depth 12 |
            Set-Content -LiteralPath $temporary -Encoding utf8
        [System.IO.File]::Move($temporary, $Path, $true)
    }
    finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force }
    }
}

$InputPath = [System.IO.Path]::GetFullPath($InputPath)
$OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
$HistoryPath = [System.IO.Path]::GetFullPath($HistoryPath)
$lockPath = "$HistoryPath.lock"
if (@($InputPath, $OutputPath, $HistoryPath, $lockPath | Sort-Object -Unique).Count -ne 4) {
    throw 'Input, report, history and lock paths must be distinct'
}
$items = Get-Content -LiteralPath $InputPath -Raw | ConvertFrom-Json -NoEnumerate
if ($items -isnot [array] -or $items.Count -eq 0) { throw 'Input must be a nonempty JSON array' }
$ids = @{}
foreach ($item in $items) {
    Assert-FleetSnapshot $item
    if ($ids.ContainsKey($item.device)) { throw 'Duplicate device identifier' }
    $ids[$item.device] = $true
}
foreach ($path in @($OutputPath, $HistoryPath)) {
    New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force | Out-Null
}

# One writer per history file. Keep the lock inode so concurrent writers cannot
# acquire different locks by deleting and recreating the lock file.
$lock = [System.IO.File]::Open($lockPath, 'OpenOrCreate', 'ReadWrite', 'None')
try {
    $entries = [System.Collections.Generic.List[object]]::new()
    $latest = @{}
    if (Test-Path -LiteralPath $HistoryPath) {
        $history = Get-Content -LiteralPath $HistoryPath -Raw | ConvertFrom-Json
        if ($history.schemaVersion -ne 1 -or $history.entries -isnot [array]) {
            throw 'Unsupported history format'
        }
        foreach ($entry in $history.entries) {
            if ($entry.device -cnotmatch '^DEMO-[0-9]{4}$' -or $entry.simulation -ne $true) { throw 'Invalid history entry' }
            if ($latest.ContainsKey($entry.device) -and
                ([datetimeoffset] $latest[$entry.device].observedAt) -ge ([datetimeoffset] $entry.observedAt)) {
                throw 'History observations must be strictly chronological per device'
            }
            $entries.Add($entry)
            $latest[$entry.device] = $entry
        }
    }
    $results = @(foreach ($item in ($items | Sort-Object device)) {
        Get-FleetHistoryEntry -Snapshot $item -Previous $latest[$item.device] -ObservedAt $ObservedAt -MinimumRamGiB $MinimumRamGiB -MinimumSsdGB $MinimumSsdGB
    })
    foreach ($result in $results) { $entries.Add($result) }
    # History is authoritative; the latest report is a separate derived output.
    Write-AtomicJson -Path $HistoryPath -Value ([pscustomobject]@{schemaVersion=1; entries=@($entries.ToArray())})
    Write-AtomicJson -Path $OutputPath -Value $results
    $results | Group-Object status | Select-Object Name, Count
}
finally {
    $lock.Dispose()
}
