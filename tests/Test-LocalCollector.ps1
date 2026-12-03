$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/../src/WindowsCollector.psm1" -Force
if (-not $IsWindows) {
    $rejected = $false
    try { Get-LocalHardwareEvidence | Out-Null } catch { $rejected = $true }
    if (-not $rejected) { throw 'Non-Windows collection accepted' }
} else {
    # Mock local CIM and Storage commands in module scope; do not inspect runner hardware.
    $module = Get-Module WindowsCollector
    & $module {
        function script:Get-CimInstance {
            param($ClassName, $ErrorAction)
            if ($ClassName -eq 'Win32_PhysicalMemory') { [pscustomobject]@{Capacity=8GB} }
            else { [pscustomobject]@{SystemDrive='C:'} }
        }
        function script:Get-Partition { param($DriveLetter, $ErrorAction) [pscustomobject]@{DiskNumber=1} }
        function script:Get-Disk {
            param($Number, $ErrorAction)
            if ($Number -ne 1) { throw 'Incorrect disk number' }
            [pscustomobject]@{UniqueId='synthetic-id'; Size=128000000000L}
        }
        function script:Get-PhysicalDisk {
            param($ErrorAction)
            [pscustomobject]@{UniqueId='other-id';MediaType='HDD'}
            [pscustomobject]@{UniqueId='synthetic-id';MediaType='SSD'}
        }
    }
    $result = Get-LocalHardwareEvidence
    if ($result.ramBytes -ne 8GB -or $result.systemDisk.mediaType -ne 'SSD' -or $result.systemDisk.sizeBytes -ne 128000000000L) {
        throw ('Synthetic local collector mapping failed: ' + ($result | ConvertTo-Json -Depth 5 -Compress))
    }
    & $module {
        function script:Get-PhysicalDisk {
            param($ErrorAction)
            [pscustomobject]@{UniqueId='unrelated';MediaType='SSD'}
        }
    }
    $result = Get-LocalHardwareEvidence
    if ($result.systemDisk.mediaType -ne 'Unknown') { throw 'Unrelated SSD incorrectly accepted' }
}
Write-Output 'Local collector platform and synthetic mapping checks passed.'
