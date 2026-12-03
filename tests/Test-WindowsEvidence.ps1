$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/../src/WindowsEvidence.psm1" -Force
Import-Module "$PSScriptRoot/../src/FleetAudit.psm1" -Force
$memory = @([pscustomobject]@{Capacity=4GB},[pscustomobject]@{Capacity=4GB})
$system = @([pscustomobject]@{UniqueId='synthetic-id'})
$ssd = [pscustomobject]@{UniqueId='synthetic-id';MediaType='SSD';Size=128000000000L}
$other = [pscustomobject]@{UniqueId='other-id';MediaType='SSD';Size=256000000000L}
$hdd = [pscustomobject]@{UniqueId='synthetic-id';MediaType='HDD';Size=256000000000L}
$a = Resolve-LocalWindowsEvidence $memory $system @($ssd,$other)
if ($a.ramBytes -ne 8GB -or (Get-FleetCompliance $a).status -ne 'Compliant') { throw 'Valid evidence rejected' }
$b = Resolve-LocalWindowsEvidence $memory $system @($hdd,$other)
if ((Get-FleetCompliance $b).status -ne 'NonCompliant') { throw 'Non-system SSD incorrectly accepted' }
$c = Resolve-LocalWindowsEvidence $memory $system @($other)
if ((Get-FleetCompliance $c).status -ne 'Unknown') { throw 'Unmatched disk incorrectly inferred' }
$d = Resolve-LocalWindowsEvidence $memory $system @($ssd,$hdd)
if ((Get-FleetCompliance $d).status -ne 'Unknown') { throw 'Ambiguous disk incorrectly accepted' }
$e = Resolve-LocalWindowsEvidence @() @() @()
if ((Get-FleetCompliance $e).status -ne 'Unknown') { throw 'Missing evidence should be unknown' }
if ($IsWindows) {
    $actual = & "$PSScriptRoot/../Get-LocalWindowsAudit.ps1" -ConfirmLocalCollection
    if ($actual.source -ne 'local_windows' -or $actual.simulation -ne $false -or
        $actual.status -notin @('Compliant','NonCompliant','Unknown')) { throw 'Local Windows collector returned invalid metadata' }
    if ('device' -in $actual.PSObject.Properties.Name -or 'UniqueId' -in $actual.PSObject.Properties.Name) { throw 'Unexpected identifier in local report' }
    # Do not print or upload the actual runner hardware data.
    Write-Output 'Local Windows collector smoke check passed.'
}
Write-Output 'Five local evidence normalization checks passed.'
