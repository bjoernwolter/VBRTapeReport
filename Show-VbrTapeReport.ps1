#Requires -Version 5.1

<#
.SYNOPSIS
    Reports all LTO tapes in Veeam Backup & Replication including backup contents.

.DESCRIPTION
    Reads all tapes from library slots (excluding cleaning tapes) and emits one
    PSCustomObject per tape into the pipeline. Tape job names and dates are
    collected from successful sessions and stored as a string array in Contents.

    Output properties:
        Barcode          - Tape barcode
        MediaSet         - Media set name ('n/a' if none assigned)
        ExpirationStatus - 'Active' | 'Expired' | 'NoDate'
        Expiration       - Display string including date
        ExpirationDate   - DateTime for filtering ($null if not set)
        LastWriteTime    - DateTime of last write ($null if unknown)
        Slot             - Slot number, 1-based ($null if unknown)
        FreeGB           - Free space in GB ($null if unknown)
        Contents         - String array: 'JobName (yyyy-MM-dd)' per entry,
                           or @('n/a') if no content could be determined

.EXAMPLE
    .\Show-VbrTapeReport.ps1
    Default table output of all tapes.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Format-List
    Detail view with full tape contents.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Where-Object { $_.ExpirationStatus -eq 'Expired' }
    Expired tapes only.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Where-Object { $_.Contents -like '*DailyJob*' }
    Tapes containing a specific job.

.EXAMPLE
    .\Show-VbrTapeReport.ps1 | Where-Object { $_.FreeGB -gt 100 } | Format-Table Barcode, MediaSet, FreeGB, Contents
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

    The tape content lookup correlates job sessions to tape media via
    GetTaskSessions(). If TapeMediumId is exposed under a different property
    name in a future Veeam version, update the resolution block inside
    Get-VbrTapeContentMap accordingly. Run with -Verbose for diagnostics.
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

function Get-VbrTapeContentMap {
    <#
    .SYNOPSIS
        Builds a hashtable mapping TapeMediumId (string) to a list of
        PSCustomObject { JobName, JobDate } from successful tape job sessions.
    #>
    [OutputType([hashtable])]
    [CmdletBinding()]
    param()

    $ContentMap = @{}

    try {
        $TapeJobs = Get-VBRTapeJob -ErrorAction Stop
    }
    catch {
        Write-Warning "Tape jobs could not be retrieved: $_"
        return $ContentMap
    }

    if (-not $TapeJobs) {
        Write-Verbose 'No tape jobs found.'
        return $ContentMap
    }

    foreach ($TapeJob in $TapeJobs) {
        try {
            $Sessions = Get-VBRSession -Job $TapeJob -ErrorAction SilentlyContinue |
                Where-Object { $_.Result -in @('Success', 'Warning') }
        }
        catch {
            Write-Verbose "Sessions for job '$($TapeJob.Name)' could not be retrieved: $_"
            continue
        }

        if (-not $Sessions) { continue }

        foreach ($Session in $Sessions) {
            $JobName     = $Session.JobName
            $SessionDate = $Session.CreationTime

            try {
                $TaskSessions = $Session.GetTaskSessions()
                if (-not $TaskSessions) { continue }

                foreach ($Task in $TaskSessions) {
                    # Resolve TapeMediumId from task session properties.
                    # Property location may vary between Veeam versions — extend
                    # this block if needed and verify with: $Task | Get-Member
                    $MediumId = $null

                    if ($Task.PSObject.Properties.Name -contains 'TapeMediumId') {
                        $MediumId = $Task.TapeMediumId
                    }
                    elseif ($null -ne $Task.Info -and
                            $Task.Info.PSObject.Properties.Name -contains 'TapeMediumId') {
                        $MediumId = $Task.Info.TapeMediumId
                    }

                    if ($null -eq $MediumId) {
                        Write-Verbose "No TapeMediumId found in task session for job '$JobName'."
                        continue
                    }

                    $Key = $MediumId.ToString()

                    if (-not $ContentMap.ContainsKey($Key)) {
                        $ContentMap[$Key] = [System.Collections.Generic.List[PSCustomObject]]::new()
                    }

                    # Skip duplicate entries (same job, same day)
                    $AlreadyExists = $ContentMap[$Key] |
                        Where-Object { $_.JobName -eq $JobName -and $_.JobDate.Date -eq $SessionDate.Date }

                    if (-not $AlreadyExists) {
                        $ContentMap[$Key].Add([PSCustomObject]@{
                            JobName = $JobName
                            JobDate = $SessionDate
                        })
                    }
                }
            }
            catch {
                Write-Verbose "Task sessions for '$JobName' could not be read: $_"
            }
        }
    }

    return $ContentMap
}

#endregion

#region Main

try {
    Import-VeeamModule

    $Now        = Get-Date
    $ContentMap = Get-VbrTapeContentMap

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

        # Tape contents
        $TapeKey     = $Tape.Id.ToString()
        $TapeEntries = $ContentMap[$TapeKey]

        $Contents = if (-not $TapeEntries -or $TapeEntries.Count -eq 0) {
            @('n/a')
        }
        else {
            @(
                $TapeEntries |
                    Sort-Object JobDate -Descending |
                    ForEach-Object { "$($_.JobName) ($($_.JobDate.ToString('yyyy-MM-dd')))" }
            )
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
            Contents         = $Contents
        }
    }
}
catch {
    Write-Error "Failed to retrieve tape data: $_"
}

#endregion
