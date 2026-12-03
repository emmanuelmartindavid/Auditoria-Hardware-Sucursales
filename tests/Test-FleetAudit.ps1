$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/../src/FleetAudit.psm1" -Force
$items = Get-Content "$PSScriptRoot/../fixtures/snapshots.json" -Raw | ConvertFrom-Json
$expected = @('Compliant', 'NonCompliant', 'NonCompliant', 'Unknown', 'Offline', 'NonCompliant')
for ($i = 0; $i -lt $expected.Count; $i++) {
    $actual = Get-FleetCompliance -Snapshot $items[$i]
    if ($actual.status -ne $expected[$i]) {
        throw "Unexpected result for $($items[$i].device): $($actual.status)"
    }
}
$boundary = [pscustomobject]@{
    device = 'DEMO-0100'; collectionStatus = 'Collected'; ramBytes = 7GB
    systemDisk = [pscustomobject]@{ mediaType = 'SSD'; sizeBytes = 128000000000L }
}
if ((Get-FleetCompliance $boundary).status -ne 'Compliant') { throw 'Exact boundary rejected' }
$boundary.ramBytes = 7GB - 1
if ((Get-FleetCompliance $boundary).status -ne 'NonCompliant') { throw 'RAM boundary rounded incorrectly' }
Write-Output '8 compliance checks passed.'
