Set-StrictMode -Version Latest

function Resolve-LocalWindowsEvidence {
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()] [object[]] $MemoryModules,
        [AllowEmptyCollection()] [object[]] $SystemDisks,
        [AllowEmptyCollection()] [object[]] $PhysicalDisks
    )
    $ramBytes = $null
    if ($MemoryModules.Count -gt 0 -and @($MemoryModules | Where-Object { $null -eq $_.Capacity -or $_.Capacity -le 0 }).Count -eq 0) {
        $ramBytes = [long](($MemoryModules | Measure-Object -Property Capacity -Sum).Sum)
    }
    $disk = $null
    if ($SystemDisks.Count -eq 1) {
        $identity = [string]$SystemDisks[0].UniqueId
        $matches = @()
        if (-not [string]::IsNullOrWhiteSpace($identity)) {
            $matches = @($PhysicalDisks | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.UniqueId) -and $_.UniqueId -ceq $identity })
        }
        $media = 'Unknown'
        $size = $null
        if ($matches.Count -eq 1) {
            $raw = [string]$matches[0].MediaType
            if ($raw -cin @('SSD','HDD')) {
                $media = $raw
                if ($matches[0].Size -gt 0) { $size = [long]$matches[0].Size }
            }
        }
        $disk = [pscustomobject]@{mediaType=$media; sizeBytes=$size}
    }
    [pscustomobject]@{
        device='DEMO-0000'
        collectionStatus='Collected'
        ramBytes=$ramBytes
        systemDisk=$disk
    }
}

Export-ModuleMember -Function Resolve-LocalWindowsEvidence
