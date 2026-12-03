Set-StrictMode -Version Latest

function Get-LocalHardwareEvidence {
    [CmdletBinding()]
    param()
    if (-not $IsWindows) { throw 'Local collection requires Windows and PowerShell 7.' }
    # Local, read-only queries only. Never accepts computer names or credentials.
    $ram = $null
    $disk = $null
    $warnings = [System.Collections.Generic.List[string]]::new()
    try {
        $modules = @(Get-CimInstance -ClassName Win32_PhysicalMemory -ErrorAction Stop)
        if ($modules.Count -gt 0 -and @($modules | Where-Object { -not $_.Capacity }).Count -eq 0) {
            $ram = [long](($modules | Measure-Object -Property Capacity -Sum).Sum)
        }
    } catch { $warnings.Add('RAM query unavailable') }
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $letter = ([string]$os.SystemDrive).TrimEnd(':')
        if ($letter -notmatch '^[A-Za-z]$') { throw 'Unknown system volume' }
        $partition = @(Get-Partition -DriveLetter $letter -ErrorAction Stop)
        if ($partition.Count -ne 1) { throw 'Ambiguous system partition' }
        $systemDisk = @(Get-Disk -Number $partition[0].DiskNumber -ErrorAction Stop)
        if ($systemDisk.Count -ne 1) { throw 'Ambiguous system disk' }
        # Match a stable unique ID, never assume disk number equals physical device ID.
        $unique = [string]$systemDisk[0].UniqueId
        $physical = @()
        if (-not [string]::IsNullOrWhiteSpace($unique)) {
            $physical = @(Get-PhysicalDisk -ErrorAction Stop | Where-Object {
                ([string]$_.UniqueId).Trim() -eq $unique.Trim()
            })
        }
        $media = 'Unknown'
        if ($physical.Count -eq 1 -and [string]$physical[0].MediaType -in @('SSD','HDD')) {
            $media = [string]$physical[0].MediaType
        } else { $warnings.Add('System disk media not established') }
        $size = if ($systemDisk[0].Size -gt 0) { [long]$systemDisk[0].Size } else { $null }
        $disk = [pscustomobject]@{mediaType=$media; sizeBytes=$size}
    } catch { $warnings.Add('System disk query unavailable') }
    [pscustomobject]@{
        source = 'local_windows'
        ramBytes = $ram
        systemDisk = $disk
        warnings = @($warnings.ToArray())
    }
}

Export-ModuleMember -Function Get-LocalHardwareEvidence
