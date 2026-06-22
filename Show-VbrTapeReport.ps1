#Requires -Version 5.1

<#
.SYNOPSIS
    Reports all LTO tapes in Veeam Backup & Replication.

.DESCRIPTION
    Reads all tapes from library slots (excluding cleaning tapes) and emits one
    PSCustomObject per tape into the pipeline.

    Output properties:
        Barcode          - Tape barcode
        MediaSet         - Media set name ('n/a' if none assigned)
        ExpirationStatus - 'Active' | 'Expired' | 'NoDate'
        Expiration       - Display string including date
        ExpirationDate   - DateTime for filtering ($null if not set)
        LastWriteTime    - DateTime of last write ($null if unknown)
        Slot             - Slot number, 1-based ($null if unknown)
        FreeGB           - Free space in GB ($null if unknown)

.EXAMPLE
    .\Show-VbrTapeReport.ps1
    Default table output of all tapes.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Format-List
    Detail view of all tapes.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Where-Object { $_.ExpirationStatus -eq 'Expired' }
    Expired tapes only.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Where-Object { $_.FreeGB -gt 100 } | Format-Table Barcode, MediaSet, FreeGB
    Tapes with more than 100 GB free space, custom column selection.

.INPUTS
    None. This script does not accept pipeline input.

.OUTPUTS
    PSCustomObject
        One object per tape with the properties described above.

.NOTES
    Author:       Björn Wolter
    Version:      2.0
    Last Edit:    2026-06-20
    Requirements: Veeam Backup & Replication PowerShell Module (v12 / v13)
#>

[CmdletBinding()]
param()

#region Helper Functions

function Import-VeeamModule {
    [CmdletBinding()]
    param()

    try {
        Import-Module Veeam.Backup.PowerShell -DisableNameChecking -ErrorAction Stop
    }
    catch {
        throw "The Veeam Backup & Replication PowerShell module could not be loaded: $_"
    }
}

#endregion

#region Main

try {
    Import-VeeamModule

    $Now = Get-Date

    try {
        $Tapes = Get-VBRTapeMedium -ErrorAction Stop |
            Where-Object { $_.Location -like 'Slot' -and $_.Barcode -notlike 'CLN*' } |
            Sort-Object  { if ($_.MediaSet) { $_.MediaSet.Name } else { '' } }
    }
    catch {
        throw "Tape media could not be retrieved: $_"
    }

    if (-not $Tapes) {
        Write-Warning 'No tapes found in library slots.'
        return
    }

    foreach ($Tape in $Tapes) {

        # Media set name
        $MediaSetName = if ($Tape.MediaSet -and $Tape.MediaSet.Name) {
            $Tape.MediaSet.Name
        }
        else {
            'n/a'
        }

        # Slot number (1-based)
        $Slot = if ($null -ne $Tape.Location -and $null -ne $Tape.Location.SlotAddress) {
            $Tape.Location.SlotAddress + 1
        }
        else {
            $null
        }

        # Free space in GB
        $FreeGB = if ($null -ne $Tape.Free) {
            [math]::Round($Tape.Free / 1GB, 2)
        }
        else {
            $null
        }

        # Expiration date and status
        $ExpDate = $Tape.ExpirationDate

        $ExpirationStatus = if ($null -eq $ExpDate) {
            'NoDate'
        }
        elseif ($ExpDate -lt $Now) {
            'Expired'
        }
        else {
            'Active'
        }

        $Expiration = switch ($ExpirationStatus) {
            'NoDate'  { 'n/a' }
            'Expired' { "Expired ($($ExpDate.ToString('yyyy-MM-dd')))" }
            'Active'  { $ExpDate.ToString('yyyy-MM-dd') }
        }

        [PSCustomObject]@{
            Barcode          = $Tape.Barcode
            MediaSet         = $MediaSetName
            ExpirationStatus = $ExpirationStatus
            Expiration       = $Expiration
            ExpirationDate   = $ExpDate
            LastWriteTime    = $Tape.LastWriteTime
            Slot             = $Slot
            FreeGB           = $FreeGB
        }
    }
}
catch {
    Write-Error "Failed to retrieve tape data: $_"
}

#endregion
