Set-StrictMode -Version Latest

function Assert-FleetSnapshot {
    [CmdletBinding()]
    param([Parameter(Mandatory)] [pscustomobject] $Snapshot)
    foreach ($field in @('device','collectionStatus','ramBytes','systemDisk')) {
        if ($field -notin $Snapshot.PSObject.Properties.Name) { throw "Missing snapshot field: $field" }
    }
    if ($Snapshot.device -isnot [string] -or $Snapshot.device -cnotmatch '^DEMO-[0-9]{4}
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] [pscustomobject] $Snapshot,
        [ValidateRange(1, 1024)] [int] $MinimumRamGiB = 7,
        [ValidateRange(1, 100000)] [int] $MinimumSsdGB = 128
    )
    Assert-FleetSnapshot -Snapshot $Snapshot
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

function Get-FleetEvidence {
    param([Parameter(Mandatory)] [pscustomobject] $Snapshot)
    Assert-FleetSnapshot $Snapshot
    [pscustomobject][ordered]@{
        ramBytes = $Snapshot.ramBytes
        systemDisk = if ($null -eq $Snapshot.systemDisk) { $null } else {
            [pscustomobject][ordered]@{
                mediaType = $Snapshot.systemDisk.mediaType
                sizeBytes = $Snapshot.systemDisk.sizeBytes
            }
        }
    }
}

function Get-FleetHistoryEntry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] [pscustomobject] $Snapshot,
        [AllowNull()] [pscustomobject] $Previous,
        [Parameter(Mandatory)] [datetimeoffset] $ObservedAt,
        [ValidateRange(1, 1024)] [int] $MinimumRamGiB = 7,
        [ValidateRange(1, 100000)] [int] $MinimumSsdGB = 128
    )
    $result = Get-FleetCompliance $Snapshot -MinimumRamGiB $MinimumRamGiB -MinimumSsdGB $MinimumSsdGB
    $at = $ObservedAt.ToUniversalTime().ToString('o')
    $lastCompliantAt = $null
    $lastEvidence = $null
    $lastEvidenceAt = $null
    $previousStatus = $null
    $hardwareChanged = $null
    if ($null -ne $Previous) {
        if ($Previous.device -cne $Snapshot.device) { throw 'History device mismatch' }
        if (([datetimeoffset] $Previous.observedAt) -ge $ObservedAt) { throw 'Observation must be newer than previous history' }
        $lastCompliantAt = if ($null -ne $Previous.lastCompliantAt) { ([datetimeoffset] $Previous.lastCompliantAt).ToUniversalTime().ToString('o') } else { $null }
        $lastEvidence = $Previous.lastEvidence
        $lastEvidenceAt = if ($null -ne $Previous.lastEvidenceAt) { ([datetimeoffset] $Previous.lastEvidenceAt).ToUniversalTime().ToString('o') } else { $null }
        $previousStatus = $Previous.status
    }
    # Compare complete evidence only: missing data is not a hardware change.
    if ($Snapshot.collectionStatus -eq 'Collected' -and $null -ne $Snapshot.ramBytes -and
        $null -ne $Snapshot.systemDisk -and $Snapshot.systemDisk.mediaType -ne 'Unknown' -and
        $null -ne $Snapshot.systemDisk.sizeBytes) {
        $currentEvidence = Get-FleetEvidence $Snapshot
        if ($null -ne $lastEvidence) {
            $hardwareChanged = (ConvertTo-Json $lastEvidence -Depth 5 -Compress) -cne (ConvertTo-Json $currentEvidence -Depth 5 -Compress)
        }
        $lastEvidence = $currentEvidence
        $lastEvidenceAt = $at
    }
    if ($result.status -eq 'Compliant') { $lastCompliantAt = $at }
    [pscustomobject][ordered]@{
        device = $result.device
        status = $result.status
        reasons = $result.reasons
        observedAt = $at
        previousStatus = $previousStatus
        hardwareChanged = $hardwareChanged
        lastCompliantAt = $lastCompliantAt
        lastEvidenceAt = $lastEvidenceAt
        lastEvidence = $lastEvidence
        minimumRamGiB = $MinimumRamGiB
        minimumSsdGB = $MinimumSsdGB
        simulation = $true
    }
}

Export-ModuleMember -Function Get-FleetCompliance, Get-FleetHistoryEntry, Assert-FleetSnapshot
) {
        throw 'Only synthetic DEMO device identifiers are supported.'
    }
    if ($Snapshot.collectionStatus -isnot [string] -or $Snapshot.collectionStatus -cnotin @('Collected','Offline','Error')) {
        throw 'Invalid collection status'
    }
    if ($null -ne $Snapshot.ramBytes -and ($Snapshot.ramBytes -isnot [long] -and $Snapshot.ramBytes -isnot [int] -or $Snapshot.ramBytes -lt 0)) {
        throw 'RAM bytes must be a nonnegative integer or null'
    }
    if ($null -ne $Snapshot.systemDisk) {
        if ($Snapshot.systemDisk -isnot [pscustomobject]) { throw 'Invalid disk evidence' }
        foreach ($field in @('mediaType','sizeBytes')) {
            if ($field -notin $Snapshot.systemDisk.PSObject.Properties.Name) { throw "Missing disk field: $field" }
        }
        if ($Snapshot.systemDisk.mediaType -isnot [string] -or $Snapshot.systemDisk.mediaType -cnotin @('SSD','HDD','Unknown')) {
            throw 'Invalid disk media type'
        }
        $size = $Snapshot.systemDisk.sizeBytes
        if ($null -ne $size -and ($size -isnot [long] -and $size -isnot [int] -or $size -le 0)) {
            throw 'Disk capacity must be a positive integer or null'
        }
    }
    if ($Snapshot.collectionStatus -ne 'Collected' -and ($null -ne $Snapshot.ramBytes -or $null -ne $Snapshot.systemDisk)) {
        throw 'Unsuccessful collection must not contain hardware evidence'
    }
}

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
