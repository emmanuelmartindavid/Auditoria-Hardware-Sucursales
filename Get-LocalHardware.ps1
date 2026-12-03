[CmdletBinding()]
param(
    [Parameter(Mandatory)] [switch] $ConfirmLocalCollection
)
$ErrorActionPreference = 'Stop'
if (-not $ConfirmLocalCollection) { throw 'Explicit local collection confirmation required.' }
Import-Module "$PSScriptRoot/src/WindowsCollector.psm1" -Force
# Output to console only. No host names, serial numbers, credentials or network addresses.
Get-LocalHardwareEvidence | ConvertTo-Json -Depth 5
