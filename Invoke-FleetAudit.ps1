[CmdletBinding()]
param(
    [string] $InputPath = "$PSScriptRoot/fixtures/snapshots.json",
    [string] $OutputPath = "$PSScriptRoot/artifacts/audit.json"
)
$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/src/FleetAudit.psm1" -Force
$items = @(Get-Content -LiteralPath $InputPath -Raw | ConvertFrom-Json)
if ($items.Count -eq 0) { throw 'Empty fixture' }
$ids = @{}
$results = @(foreach ($item in $items) {
    if ($ids.ContainsKey($item.device)) { throw 'Duplicate device identifier' }
    $ids[$item.device] = $true
    Get-FleetCompliance -Snapshot $item
})
$parent = Split-Path -Parent ([System.IO.Path]::GetFullPath($OutputPath))
New-Item -ItemType Directory -Path $parent -Force | Out-Null
ConvertTo-Json -InputObject $results -Depth 5 | Set-Content -LiteralPath $OutputPath -Encoding utf8
$results | Group-Object status | Select-Object Name, Count
