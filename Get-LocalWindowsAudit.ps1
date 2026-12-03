[CmdletBinding()]
param(
    [Parameter(Mandatory)] [switch] $ConfirmLocalCollection,
    [ValidateRange(1, 1024)] [int] $MinimumRamGiB = 7,
    [ValidateRange(1, 100000)] [int] $MinimumSsdGB = 128
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if (-not $ConfirmLocalCollection) { throw 'Explicit consent to local collection is required.' }
if (-not $IsWindows) { throw 'Local collection requires PowerShell 7 on Windows.' }
Import-Module "$PSScriptRoot/src/FleetAudit.psm1" -Force
Import-Module "$PSScriptRoot/src/WindowsEvidence.psm1" -Force

# Local, read-only queries. No computer name, credentials, remote sessions,
# serial numbers, or disk identities are written to the result.
$memory = @()
$system = @()
$physical = @()
try { $memory = @(Get-CimInstance -ClassName Win32_PhysicalMemory -ErrorAction Stop) } catch { Write-Verbose 'Memory evidence unavailable' }
try {
    $drive = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).SystemDrive
    if ($drive -cmatch '^[A-Z]:$') {
        $partitions = @(Get-Partition -DriveLetter $drive.Substring(0,1) -ErrorAction Stop)
        if ($partitions.Count -eq 1) { $system = @(Get-Disk -Number $partitions[0].DiskNumber -ErrorAction Stop) }
    }
    $physical = @(Get-PhysicalDisk -ErrorAction Stop)
} catch { Write-Verbose 'System disk mapping unavailable'; $system = @(); $physical = @() }
$snapshot = Resolve-LocalWindowsEvidence -MemoryModules $memory -SystemDisks $system -PhysicalDisks $physical
$verdict = Get-FleetCompliance $snapshot -MinimumRamGiB $MinimumRamGiB -MinimumSsdGB $MinimumSsdGB
# Keep local evidence distinct from synthetic fleet history and reports.
[pscustomobject][ordered]@{
    source='local_windows'
    simulation=$false
    observedAt=[datetimeoffset]::UtcNow.ToString('o')
    ramBytes=$snapshot.ramBytes
    systemDisk=$snapshot.systemDisk
    status=$verdict.status
    reasons=$verdict.reasons
    minimumRamGiB=$MinimumRamGiB
    minimumSsdGB=$MinimumSsdGB
}
