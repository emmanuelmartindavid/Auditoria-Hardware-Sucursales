Set-StrictMode -Version Latest

function Get-FleetCompliance {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] [pscustomobject] $Snapshot,
        [ValidateRange(1, 1024)] [int] $MinimumRamGiB = 7,
        [ValidateRange(1, 100000)] [int] $MinimumSsdGB = 128
    )
    if ($Snapshot.device -notmatch '^DEMO-[0-9]{4}$') {
        throw 'Only synthetic DEMO device identifiers are supported.'
    }
    $status = 'Unknown'
    $reasons = [System.Collections.Generic.List[string]]::new()
    if ($Snapshot.collectionStatus -in @('Offline', 'Error')) {
        $status = $Snapshot.collectionStatus
        $reasons.Add('Collection unsuccessful')
    }
    elseif ($Snapshot.collectionStatus -eq 'Collected') {
        $unknown = $false
        $noncompliant = $false
        if ($null -eq $Snapshot.ramBytes) {
            $unknown = $true
            $reasons.Add('RAM evidence unavailable')
        }
        elseif ($Snapshot.ramBytes -lt ($MinimumRamGiB * 1GB)) {
            $noncompliant = $true
            $reasons.Add('Insufficient RAM')
        }
        if ($null -eq $Snapshot.systemDisk -or $Snapshot.systemDisk.mediaType -eq 'Unknown') {
            $unknown = $true
            $reasons.Add('System disk media unknown')
        }
        elseif ($Snapshot.systemDisk.mediaType -eq 'HDD') {
            $noncompliant = $true
            $reasons.Add('System disk is not SSD')
        }
        elseif ($Snapshot.systemDisk.mediaType -eq 'SSD') {
            if ($null -eq $Snapshot.systemDisk.sizeBytes) {
                $unknown = $true
                $reasons.Add('System SSD capacity unknown')
            }
            elseif ($Snapshot.systemDisk.sizeBytes -lt ($MinimumSsdGB * 1000000000L)) {
                $noncompliant = $true
                $reasons.Add('System SSD capacity below threshold')
            }
        }
        else {
            throw 'Unsupported disk media type'
        }
        $status = if ($noncompliant) { 'NonCompliant' } elseif ($unknown) { 'Unknown' } else { 'Compliant' }
    }
    else {
        throw 'Unsupported collection status'
    }
    [pscustomobject]@{
        device = $Snapshot.device
        status = $status
        reasons = @($reasons.ToArray())
        minimumRamGiB = $MinimumRamGiB
        minimumSsdGB = $MinimumSsdGB
        simulation = $true
    }
}

Export-ModuleMember -Function Get-FleetCompliance
