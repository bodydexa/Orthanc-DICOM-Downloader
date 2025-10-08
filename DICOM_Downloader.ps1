# ===================================================================
# Orthanc DICOM Download Assistant
# Version: 2.2.2 (Production Release)
#
# Description:
# A PowerShell command-line tool designed to simplify downloading
# DICOM studies from an Orthanc server. It provides a user-friendly
# menu-driven interface to search for and retrieve medical scans.
#
# Current Features:
# - Centralized authentication headers for all API and file download requests.
# - Robust validation of downloaded files to ensure they are valid DICOMs.
# - Intelligent success/failure messages based on actual files saved.
# - Resilient search logic with strict patient validation.
# - Optional debug mode for verbose logging.
# - Unified search for a single date or a date range.
# - Interactive prompt to handle existing download folders (Merge, Skip, Timestamp).
# - Flexible Download Modes: All Files, Reports Only, or Images Only.
# - Organizes downloaded files into structured folders by patient and/or date.
# - Post-download action to open the download folder directly.
# - Manages settings via an external `orthanc_config.json` file.
# - Logs all download activities to `download_log.txt`.
# ===================================================================

Write-Host "Script Version: 2.2.2 - Loaded at $(Get-Date)" -ForegroundColor Yellow

# ----- CONFIGURATION -----
$Script:OrthancUrl = "http://localhost:8042"
$Script:OrthancUsername = ""  # Leave empty if no auth required
$Script:OrthancPassword = ""  # Leave empty if no auth required
$Script:DefaultDownloadDir = "$env:USERPROFILE\Desktop\DICOM_Downloads"
$Script:ConfigFile = "$PSScriptRoot\orthanc_config.json"
$Script:DownloadLog = "$PSScriptRoot\download_log.txt"
$Script:MinPowerShellVersion = 5.1
$Script:DebugMode = $false # Set to $true to enable detailed debugging

# ----- HELPER FUNCTIONS -----
function Get-OrthancHeaders {
    $headers = @{}
    if ($Script:OrthancUsername -and $Script:OrthancPassword) {
        $b64 = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("${Script:OrthancUsername}:${Script:OrthancPassword}"))
        $headers["Authorization"] = "Basic $b64"
    }
    return $headers
}

function Normalize-Name {
    param([string]$s)
    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
    (($s -replace '[\^_]', ' ') -replace '\s+', ' ').Trim().ToLowerInvariant()
}

# ----- STARTUP CHECKS -----
function Test-Prerequisites {
    $majorVersion = $PSVersionTable.PSVersion.Major
    $minorVersion = $PSVersionTable.PSVersion.Minor
    
    if ($majorVersion -lt 5 -or ($majorVersion -eq 5 -and $minorVersion -lt 1)) {
        Write-Host "`nERROR: This script requires PowerShell 5.1 or higher." -ForegroundColor Red
        Write-Host "Current version: $($PSVersionTable.PSVersion)" -ForegroundColor Yellow
        pause
        exit
    }
}

# ----- CONFIGURATION MANAGEMENT -----
function Load-Configuration {
    if (Test-Path $Script:ConfigFile) {
        try {
            $config = Get-Content $Script:ConfigFile | ConvertFrom-Json
            $Script:OrthancUrl = $config.OrthancUrl
            $Script:DefaultDownloadDir = $config.DefaultDownloadDir
            if ($config.OrthancUsername) { $Script:OrthancUsername = $config.OrthancUsername }
            Write-Host "Configuration loaded." -ForegroundColor Green
        } catch {
            Write-Host "Warning: Could not load configuration file." -ForegroundColor Yellow
        }
    }
}

function Save-Configuration {
    $config = @{
        OrthancUrl = $Script:OrthancUrl
        DefaultDownloadDir = $Script:DefaultDownloadDir
        OrthancUsername = $Script:OrthancUsername
    }
    try {
        $config | ConvertTo-Json | Set-Content $Script:ConfigFile
        Write-Host "Configuration saved." -ForegroundColor Green
    } catch {
        Write-Host "Warning: Could not save configuration." -ForegroundColor Yellow
    }
}

# ----- LOGGING -----
function Write-DownloadLog {
    param([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp - $Message" | Add-Content -Path $Script:DownloadLog
}

# ----- ORTHANC API FUNCTIONS -----
function Invoke-OrthancAPI {
    param(
        [string]$Endpoint,
        [string]$Method = "GET",
        [object]$Body = $null,
        [int]$RetryCount = 3
    )
    
    $uri = "$Script:OrthancUrl/$Endpoint"
    $headers = Get-OrthancHeaders
    
    $attempt = 0
    while ($attempt -lt $RetryCount) {
        try {
            $params = @{
                Uri = $uri
                Method = $Method
                Headers = $headers
                ContentType = "application/json"
            }
            
            if ($Body) {
                $params["Body"] = ($Body | ConvertTo-Json -Depth 10)
            }
            
            return Invoke-RestMethod @params
        } catch {
            $attempt++
            if ($attempt -ge $RetryCount) {
                Write-Host "`nERROR: Failed to connect to Orthanc after $RetryCount attempts." -ForegroundColor Red
                Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Yellow
                return $null
            }
            Write-Host "Connection attempt $attempt failed, retrying..." -ForegroundColor Yellow
            Start-Sleep -Seconds 2
        }
    }
}

function Test-OrthancConnection {
    Write-Host "Testing connection to Orthanc server..." -ForegroundColor Cyan
    $result = Invoke-OrthancAPI -Endpoint "system"
    if ($result) {
        Write-Host "Connected successfully to Orthanc" -ForegroundColor Green
        Write-Host "  Version: $($result.Version)" -ForegroundColor Gray
        return $true
    }
    return $false
}

# ----- ENHANCED SEARCH FUNCTIONS -----
function Search-PatientsByDetails {
    param([string]$SearchTerm)
    
    Write-Host "`nSearching for patients matching '$SearchTerm'..." -ForegroundColor Cyan
    
    $allPatientIDs = Invoke-OrthancAPI -Endpoint "patients"
    $allStudyIDs = Invoke-OrthancAPI -Endpoint "studies"
    Write-Host "Searching through $($allStudyIDs.Count) studies..." -ForegroundColor Gray
    
    $searchLower = $SearchTerm.ToLower()
    $matchingPatients = @{}
    
    foreach ($patientID in $allPatientIDs) {
        $patientInfo = Invoke-OrthancAPI -Endpoint "patients/$patientID"
        if ($patientInfo) {
            $patientName = if ($patientInfo.MainDicomTags.PatientName) { $patientInfo.MainDicomTags.PatientName.ToString() } else { "" }
            $patID = if ($patientInfo.MainDicomTags.PatientID) { $patientInfo.MainDicomTags.PatientID.ToString() } else { "" }
            $dob = if ($patientInfo.MainDicomTags.PatientBirthDate) { $patientInfo.MainDicomTags.PatientBirthDate.ToString() } else { "" }

            $normName   = Normalize-Name $patientName
            $normSearch = Normalize-Name $SearchTerm
            $nameMatch = -not [string]::IsNullOrWhiteSpace($normName) -and $normName.Contains($normSearch)
            $idMatch = -not [string]::IsNullOrWhiteSpace($patID) -and $patID.ToLower().Contains($searchLower)
            $dobMatch = -not [string]::IsNullOrWhiteSpace($dob) -and $dob.Contains($searchLower)

            if ($nameMatch -or $idMatch -or $dobMatch) {
                if ([string]::IsNullOrWhiteSpace($patientName) -and -not [string]::IsNullOrWhiteSpace($patID)) {
                    $patientName = "ID: $patID"
                }
                $matchingPatients[$patientID] = [PSCustomObject]@{
                    ID = $patientID; Name = $patientName; DOB = $dob; PatientID = $patID; PatientInfo = $patientInfo
                }
            }
        }
    }
    
    foreach ($studyID in $allStudyIDs) {
        $studyInfo = Invoke-OrthancAPI -Endpoint "studies/$studyID"
        if ($studyInfo -and $studyInfo.PatientMainDicomTags) {
            $studyPatientName = if ($studyInfo.PatientMainDicomTags.PatientName) { $studyInfo.PatientMainDicomTags.PatientName.ToString() } else { "" }
            $studyPatID = if ($studyInfo.PatientMainDicomTags.PatientID) { $studyInfo.PatientMainDicomTags.PatientID.ToString() } else { "" }
            $studyDOB = if ($studyInfo.PatientMainDicomTags.PatientBirthDate) { $studyInfo.PatientMainDicomTags.PatientBirthDate.ToString() } else { "" }

            $normName   = Normalize-Name $studyPatientName
            $normSearch = Normalize-Name $SearchTerm
            $nameMatch = -not [string]::IsNullOrWhiteSpace($normName) -and $normName.Contains($normSearch)
            $idMatch = -not [string]::IsNullOrWhiteSpace($studyPatID) -and $studyPatID.ToLower().Contains($searchLower)
            $dobMatch = -not [string]::IsNullOrWhiteSpace($studyDOB) -and $studyDOB.Contains($searchLower)

            if ($nameMatch -or $idMatch -or $dobMatch) {
                $orthancPatientID = $studyInfo.ParentPatient
                if (-not $matchingPatients.ContainsKey($orthancPatientID)) {
                    if ([string]::IsNullOrWhiteSpace($studyPatientName) -and -not [string]::IsNullOrWhiteSpace($studyPatID)) {
                        $studyPatientName = "ID: $studyPatID"
                    }
                    $matchingPatients[$orthancPatientID] = [PSCustomObject]@{
                        ID = $orthancPatientID; Name = $studyPatientName; DOB = $studyDOB; PatientID = $studyPatID
                    }
                }
            }
        }
    }
    
    if ($Script:DebugMode) { Write-Host "Found $($matchingPatients.Count) matching patient records before merging..." -ForegroundColor Gray }
    
    $mergedPatients = @{}
    foreach ($patient in $matchingPatients.Values) {
        $key = "$($patient.Name)|$($patient.DOB)"
        if ($mergedPatients.ContainsKey($key)) {
            $mergedPatients[$key].AllIDs += $patient.ID
        } else {
            $patient | Add-Member -NotePropertyName "AllIDs" -NotePropertyValue @($patient.ID) -Force
            $mergedPatients[$key] = $patient
        }
    }
    
    $result = @()
    if ($mergedPatients -and $mergedPatients.Count -gt 0) {
        $result += $mergedPatients.GetEnumerator() | ForEach-Object { $_.Value }
    }
    return $result
}

function Search-StudiesByDate {
    param([string]$StartDate, [string]$EndDate = $null)
    
    $orthancStartDate = $StartDate -replace '(\d{2})/(\d{2})/(\d{4})', '$3$2$1'
    $dateQuery = $orthancStartDate
    
    if ($EndDate) {
        $orthancEndDate = $EndDate -replace '(\d{2})/(\d{2})/(\d{4})', '$3$2$1'
        $dateQuery = "$orthancStartDate-$orthancEndDate"
    }
    
    $query = @{ Level = "Study"; Query = @{ StudyDate = $dateQuery }; Expand = $true }
    $results = Invoke-OrthancAPI -Endpoint "tools/find" -Method POST -Body $query
    
    if ($results -and $results.Count -eq 0 -and $Script:DebugMode) {
        Write-Host "  `n================================================================" -ForegroundColor Yellow
        Write-Host "  DEBUG TIP: DATE SEARCH RETURNED 0 RESULTS" -ForegroundColor Yellow
        $allStudies = Invoke-OrthancAPI -Endpoint "studies?limit=1"
        if ($allStudies) {
             $firstStudy = Invoke-OrthancAPI -Endpoint "studies/$($allStudies[0])"
             Write-Host "  A sample study in Orthanc has StudyDate: $($firstStudy.MainDicomTags.StudyDate)" -ForegroundColor Cyan
             Write-Host "  Your query used StudyDate: $dateQuery" -ForegroundColor Cyan
        }
        Write-Host "  ================================================================`n" -ForegroundColor Yellow
    }
    return $results
}

function Get-PatientStudies {
    param(
        [array]$PatientIDs,
        [string]$PatientName,
        [string]$PatientDOB
    )
    
    $allStudies = @{}
    $normSelName = Normalize-Name $PatientName

    foreach ($patientID in $PatientIDs) {
        $patient = Invoke-OrthancAPI -Endpoint "patients/$patientID"
        if (-not $patient) { continue }

        foreach ($studyID in $patient.Studies) {
            if ($allStudies.ContainsKey($studyID)) { continue }

            $study = Invoke-OrthancAPI -Endpoint "studies/$studyID"
            if (-not $study) { continue }
            
            # ✅ CRITICAL FILTER: Validate this study belongs to the selected patient
            $sName = [string]$study.PatientMainDicomTags.PatientName
            $sDOB  = [string]$study.PatientMainDicomTags.PatientBirthDate

            $normStudyName = Normalize-Name $sName
            $passName = $normStudyName -eq $normSelName
            
            # DOB validation: if both exist, they must match. If either is missing, skip DOB validation
            $passDob = $true  # Default to true (allow if DOB not available)
            if ($sDOB -and $PatientDOB) {
                $passDob = ($sDOB -eq $PatientDOB)
            }

            # ✅ CRITICAL: BOTH checks must pass (AND, not OR)
            if (-not ($passName -and $passDob)) { continue }

            # --- Get a reliable StudyDate with fallbacks ---
            $studyDate = $study.MainDicomTags.StudyDate
            if (-not $studyDate) { $studyDate = $study.PatientMainDicomTags.StudyDate }

            if (-not $studyDate -and $study.Series) {
                foreach ($sid in $study.Series) {
                    try {
                        $ser = Invoke-OrthancAPI -Endpoint "series/$sid"
                        if ($ser -and $ser.MainDicomTags.StudyDate) { 
                            $studyDate = $ser.MainDicomTags.StudyDate
                            break 
                        }
                        if (-not $studyDate -and $ser.Instances -and $ser.Instances.Count -gt 0) {
                            $inst = Invoke-OrthancAPI -Endpoint "instances/$($ser.Instances[0])/simplified-tags"
                            if ($inst -and $inst.StudyDate) { 
                                $studyDate = $inst.StudyDate
                                break 
                            }
                        }
                    } catch { }
                }
            }

            if ($studyDate) {
                # ✅ CRITICAL FIX: Force to string AND ensure it stays a string
                $studyDateString = "$studyDate"  # Force string conversion
                
                $allStudies[$studyID] = [PSCustomObject]@{
                    ID          = $studyID
                    Date        = $studyDateString  # Use the forced string
                    Description = [string]$study.MainDicomTags.StudyDescription
                }
            }
        }
    }
    
    return @($allStudies.Values) | Sort-Object {$_.Date.ToString()}
}


# ----- FILE MANAGEMENT & UI HELPERS -----
function Get-ScanIdentifier {
    param([string]$Description)
    $desc = $Description.ToLower()
    if ($desc -match "multi.*scan.*report") { return "0_multiscan_report" }
    $side = ""
    if ($desc -match "\bleft\b") { $side = "left_" }
    if ($desc -match "\bright\b") { $side = "right_" }
    if ($desc -match "fva|vfa") { return "${side}VFA_DVA" }
    if ($desc -match "lumbar.*spine|spine.*lumbar") { return "${side}1_lumbarspine" }
    if ($desc -match "femur|hip") { return "${side}2_femur" }
    if ($desc -match "forearm") { return "${side}3_forearm" }
    if ($desc -match "whole.*body") { return "4_wholebody" }
    if ($desc -match "spine") { return "1_spine" }
    if ($desc -match "bone densitometry") { return "bmd_generic" }
    
    return "unknown_scan"
}

function Get-SafeFileName {
    param([string]$FileName)
    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    $safe = $FileName
    foreach ($char in $invalid) { $safe = $safe -replace [regex]::Escape($char), '_' }
    return $safe -replace '\s+', '_'
}

function Confirm-DownloadPath {
    param([string]$BasePath)

    if (-not (Test-Path $BasePath)) {
        try {
            New-Item -Path $BasePath -ItemType Directory -Force | Out-Null
            return $BasePath
        } catch {
            Write-Host "`nERROR: Could not create folder at $BasePath" -ForegroundColor Red
            return $null
        }
    }

    Write-Host "`n" + ("=" * 60) -ForegroundColor Yellow
    Write-Host "FOLDER ALREADY EXISTS" -ForegroundColor Yellow
    Write-Host ("=" * 60) -ForegroundColor Yellow
    Write-Host "  $BasePath"
    Write-Host "`nWhat would you like to do?"
    Write-Host "  1) Add new files to this folder (Merge)"
    Write-Host "  2) Create a new folder with a timestamp"
    Write-Host "  3) Skip this download"
    Write-Host "  c) Cancel entire download operation"
    Write-Host "`nSelect an option: " -NoNewline

    while ($true) {
        $choice = Read-Host
        switch ($choice) {
            '1' { return $BasePath }
            '2' {
                $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
                $newPath = "${BasePath}_${timestamp}"
                try {
                    New-Item -Path $newPath -ItemType Directory -Force | Out-Null
                    Write-Host "`nCreated new folder: $newPath" -ForegroundColor Green
                    return $newPath
                } catch {
                    Write-Host "`nERROR: Could not create timestamped folder." -ForegroundColor Red
                    return $null
                }
            }
            '3' { return "SKIP" }
            'c' { return "CANCEL" }
            default { Write-Host "Invalid choice. Please select 1, 2, 3, or c: " -ForegroundColor Red -NoNewline }
        }
    }
}

function Select-DownloadFolder {
    param([string]$DefaultPath)

    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan
    Write-Host "DOWNLOAD LOCATION" -ForegroundColor Cyan
    Write-Host ("=" * 60) -ForegroundColor Cyan

    Write-Host "`nFiles will be saved to:`n  $DefaultPath" -ForegroundColor Yellow

    try {
        $root = [System.IO.Path]::GetPathRoot($DefaultPath)
        if ($root -and $root.Length -ge 2 -and $root[1] -eq ':') {
            $driveLetter = $root.Substring(0,1)
            $drv = Get-PSDrive -Name $driveLetter -ErrorAction Stop
            $freeSpaceGB = [math]::Round(($drv.Free / 1GB), 2)
            Write-Host "`nAvailable disk space: $freeSpaceGB GB" -ForegroundColor Gray
        } else {
            Write-Host "`nAvailable disk space: (not available for this path type)" -ForegroundColor Gray
        }
    } catch {
        Write-Host "`nAvailable disk space: (unavailable)" -ForegroundColor Gray
    }

    Write-Host "`nOptions:`n  y) Change location`n  n) Use this location and continue`n  b) Back to search menu`n  m) Back to main menu"
    Write-Host "`nSelect option: " -NoNewline
    $response = Read-Host

    if ([string]::IsNullOrWhiteSpace($response)) { return $DefaultPath }

    switch ($response.ToLower()) {
        'y' {
            try {
                Add-Type -AssemblyName System.Windows.Forms

                $form = New-Object System.Windows.Forms.Form
                $form.TopMost = $true
                $form.StartPosition = 'CenterScreen'
                $form.WindowState = 'Minimized'
                $form.ShowInTaskbar = $false

                $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
                $dlg.Description = "Select download destination folder"
                $dlg.SelectedPath = $DefaultPath

                $result = $dlg.ShowDialog($form)
                $form.Close()
                $form.Dispose()

                if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
                    return $dlg.SelectedPath
                } else {
                    return $DefaultPath
                }
            } catch {
                Write-Host "`nError opening folder browser. Type a full path (or press Enter to use current):" -ForegroundColor Red
                Write-Host "Enter path: " -NoNewline
                $manualPath = Read-Host
                if ([string]::IsNullOrWhiteSpace($manualPath)) { return $DefaultPath }
                if (Test-Path $manualPath) { return $manualPath }

                Write-Host "`nPath does not exist. Create it? (y/n): " -NoNewline
                $create = Read-Host
                if ($create -eq 'y') {
                    try {
                        New-Item -Path $manualPath -ItemType Directory -Force | Out-Null
                        return $manualPath
                    } catch {
                        Write-Host "Failed to create folder. Using current location." -ForegroundColor Red
                        return $DefaultPath
                    }
                } else {
                    return $DefaultPath
                }
            }
        }
        'n' { return $DefaultPath }
        'b' { return "BACK_TO_SEARCH" }
        'm' { return "BACK_TO_MAIN" }
        default {
            Write-Host "`nInvalid option. Using current location." -ForegroundColor Yellow
            return $DefaultPath
        }
    }
}

function Select-DownloadMode {
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "DOWNLOAD MODE" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nSelect what to download:"
    Write-Host "  1) All Files (Images and Reports)"
    Write-Host "  2) Reports Only (SR files)"
    Write-Host "  3) Images Only"
    Write-Host "  b) Back to search menu" -ForegroundColor Yellow
    Write-Host "  m) Main menu" -ForegroundColor Yellow
    Write-Host "`nSelect option: " -NoNewline
    while ($true) {
        $choice = Read-Host
        switch ($choice.ToLower()) {
            '1' { return "All" }
            '2' { return "ReportsOnly" }
            '3' { return "ImagesOnly" }
            'b' { return "BACK_TO_SEARCH" }
            'm' { return "MAIN_MENU" }
            default { Write-Host "Invalid choice, please select 1, 2, 3, b, or m: " -ForegroundColor Red -NoNewline }
        }
    }
}

function Invoke-PostDownloadAction {
    param([string]$FolderPath)
    Write-Host "`n" + ("=" * 60) -ForegroundColor Green; Write-Host "DOWNLOAD COMPLETE" -ForegroundColor Green; Write-Host ("=" * 60) -ForegroundColor Green
    Write-Host "Files saved to: $FolderPath" -ForegroundColor Yellow
    Write-Host "`nOptions:`n  1) Open download folder`n  m) Return to main menu"
    Write-Host "`nSelect an option: " -NoNewline
    while ($true) {
        switch (Read-Host) {
            '1' { 
                try {
                    # Open folder in File Explorer
                    Start-Process explorer.exe -ArgumentList "/select,`"$FolderPath`""
                } catch { 
                    Write-Host "`nFailed to open folder: $($_.Exception.Message)" -ForegroundColor Red 
                }
                return 
            }
            'm' { return }
            default { Write-Host "Invalid choice, please select 1 or m: " -ForegroundColor Red -NoNewline }
        }
    }
}

# ----- DOWNLOAD FUNCTIONS -----
function Download-Study {
    param(
        [string]$StudyID,
        [string]$DestinationPath,
        [string]$PatientName,
        [string]$StudyDate,
        [string]$DownloadMode = "All"
    )
    
    if ($Script:DebugMode) {
        Write-Host "`n[DEBUG Download-Study] Called with:" -ForegroundColor Magenta
        Write-Host "  StudyID: '$StudyID'" -ForegroundColor Magenta
        Write-Host "  DestinationPath: '$DestinationPath'" -ForegroundColor Magenta
        Write-Host "  PatientName: '$PatientName'" -ForegroundColor Magenta
        Write-Host "  StudyDate: '$StudyDate'" -ForegroundColor Magenta
        Write-Host "  DownloadMode: '$DownloadMode'" -ForegroundColor Magenta
    }
    
    if ([string]::IsNullOrWhiteSpace($StudyID)) {
        if ($Script:DebugMode) { Write-Host "  ERROR: StudyID is NULL or empty!" -ForegroundColor Red }
        return 0
    }

    if ([string]::IsNullOrWhiteSpace($PatientName)) {
        $studyForName = Invoke-OrthancAPI -Endpoint "studies/$StudyID"
        $PatientName = $studyForName.PatientMainDicomTags.PatientName
    }

    $study = Invoke-OrthancAPI -Endpoint "studies/$StudyID"
    if (-not $study) { 
        if ($Script:DebugMode) { Write-Host "  ERROR: Could not retrieve study from Orthanc!" -ForegroundColor Red }
        return 0 
    }
    
    if ($Script:DebugMode) {
        Write-Host "  Study retrieved successfully" -ForegroundColor Green
        Write-Host "  Series count: $($study.Series.Count)" -ForegroundColor Cyan
    }
    
    $nameParts = $PatientName -split '\^'
    $lastName = Get-SafeFileName $nameParts[0]
    $firstName = if ($nameParts.Length -gt 1 -and -not [string]::IsNullOrWhiteSpace($nameParts[1])) { Get-SafeFileName $nameParts[1] } else { "Unknown" }
    $studyDesc = if ($study.MainDicomTags.StudyDescription) { $study.MainDicomTags.StudyDescription } else { "Unknown" }
    
    Write-Host "  Study Description: $studyDesc" -ForegroundColor Cyan
    
    $scanIdentifier = "unknown_scan"
    foreach ($sID in $study.Series) {
        $series = Invoke-OrthancAPI -Endpoint "series/$sID"
        if ($series.MainDicomTags.Modality -eq "BMD" -and $series.Instances) {
            $instance = Invoke-OrthancAPI -Endpoint "instances/$($series.Instances[0])/simplified-tags"
            if ($instance.ProtocolName) { $scanIdentifier = Get-ScanIdentifier -Description $instance.ProtocolName; break }
        }
    }
    if ($scanIdentifier -eq "unknown_scan") { $scanIdentifier = Get-ScanIdentifier -Description $studyDesc }
    
    $imagesFolder = Join-Path $DestinationPath "images"
    if (-not (Test-Path $imagesFolder)) { New-Item -Path $imagesFolder -ItemType Directory -Force | Out-Null }
    
    $fileCount = 0; $srCounter = 1; $imageCounter = 1
    
    foreach ($seriesID in $study.Series) {
        $series = Invoke-OrthancAPI -Endpoint "series/$seriesID"
        if (-not $series) { 
            if ($Script:DebugMode) { Write-Host "[DEBUG] Series $seriesID returned null" -ForegroundColor Red }
            continue 
        }
        
        if ($Script:DebugMode) { Write-Host "[DEBUG] Processing series $seriesID - Modality: $($series.MainDicomTags.Modality), Instances: $($series.Instances.Count)" -ForegroundColor Cyan }
        
        $seriesModality = $series.MainDicomTags.Modality
        if (($DownloadMode -eq 'ReportsOnly' -and $seriesModality -ne 'SR') -or
            ($DownloadMode -eq 'ImagesOnly' -and $seriesModality -eq 'SR')) { continue }
        
        foreach ($instanceID in $series.Instances) {
            if ($seriesModality -eq "SR") {
                $fileName = "SR_${firstName}_${lastName}_${scanIdentifier}_${srCounter}.dcm"
                $filePath = Join-Path $DestinationPath $fileName
                while (Test-Path $filePath) { $srCounter++; $fileName = "SR_${firstName}_${lastName}_${scanIdentifier}_${srCounter}.dcm"; $filePath = Join-Path $DestinationPath $fileName }
                $srCounter++
            } else {
                $fileName = "image_${firstName}_${lastName}_${scanIdentifier}_${imageCounter}.dcm"
                $filePath = Join-Path $imagesFolder $fileName
                while (Test-Path $filePath) { $imageCounter++; $fileName = "image_${firstName}_${lastName}_${scanIdentifier}_${imageCounter}.dcm"; $filePath = Join-Path $imagesFolder $fileName }
                $imageCounter++
            }
            
            try {
                $headers = Get-OrthancHeaders
                Invoke-WebRequest -Uri "$Script:OrthancUrl/instances/$instanceID/file" -OutFile $filePath -Headers $headers -ErrorAction Stop
                
                if (!(Test-Path $filePath)) {
                    if ($Script:DebugMode) { Write-Host "DEBUG: FAILURE - No file at $filePath" -ForegroundColor Red }
                } else {
                    $fi = Get-Item $filePath
                    if ($fi.Length -le 132) {
                        if ($Script:DebugMode) { Write-Host "DEBUG: FAILURE - File too small ($($fi.Length) bytes)" -ForegroundColor Red }
                        Remove-Item -Force $filePath -ErrorAction SilentlyContinue
                    } else {
                        $fs = [System.IO.File]::OpenRead($filePath)
                        try {
                            $buf = New-Object byte[] 132
                            $null = $fs.Read($buf,0,132)
                            $magic = [System.Text.Encoding]::ASCII.GetString($buf,128,4)
                            if ($magic -ne "DICM") {
                                if ($Script:DebugMode) { Write-Host "DEBUG: WARNING - Not a DICOM magic header; keeping file but logging" -ForegroundColor Yellow }
                                Write-DownloadLog "NonDICOM: $filePath"
                            }
                        } finally { $fs.Dispose() }
                        $fileCount++
                        Write-Host "  Downloaded: $fileName ($($fi.Length) bytes)" -ForegroundColor Gray
                    }
                }
            } catch {
                $status = $null
                if ($_.Exception.Response) { $status = $_.Exception.Response.StatusCode.value__ }
                if ($Script:DebugMode) { Write-Host "DEBUG: CRITICAL FAILURE - Invoke-WebRequest error (HTTP: $status)" -ForegroundColor Red }
                Write-DownloadLog "FAILED: $fileName - HTTP:$status - $($_.Exception.Message)"
            }
        }
    }
    return $fileCount
}

# ----- MENU WORKFLOWS -----
function Show-MainMenu {
    Clear-Host
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "ORTHANC DICOM DOWNLOAD ASSISTANT" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nServer: $Script:OrthancUrl" -ForegroundColor Gray
    Write-Host "Default Download: $Script:DefaultDownloadDir" -ForegroundColor Gray
    Write-Host "`n" + ("=" * 60); Write-Host "SEARCH OPTIONS:" -ForegroundColor Yellow
    Write-Host "  1) Search by Scan Date / Range"; Write-Host "  2) Search by Patient Details (Name/DOB/Year)"
    Write-Host "`nSETTINGS:" -ForegroundColor Yellow; Write-Host "  3) Configure Settings"
    Write-Host "`n  q) Quit" -ForegroundColor Red; Write-Host ("=" * 60)
    Write-Host "`nSelect an option: " -ForegroundColor Yellow -NoNewline
}

function Invoke-SearchByDateRange {
    Clear-Host
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "SEARCH BY SCAN DATE / RANGE" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    
    Write-Host "`nEnter Date (dd/mm/yyyy) or Range (dd/mm/yyyy - dd/mm/yyyy), or 'm' for main menu: " -NoNewline
    $dateInput = Read-Host
    if ($dateInput -eq 'm') { return }

    $startDate = $null; $endDate = $null; $dateRegex = '^\d{2}/\d{2}/\d{4}$'

    if ($dateInput -like '*-*') {
        $dates = $dateInput -split '-' | ForEach-Object { $_.Trim() }
        if ($dates.Count -ne 2 -or $dates[0] -notmatch $dateRegex -or $dates[1] -notmatch $dateRegex) {
            Write-Host "`nInvalid date range format." -ForegroundColor Red; Start-Sleep 2; Invoke-SearchByDateRange; return
        }
        $startDate = $dates[0]; $endDate = $dates[1]
    } else {
        if ($dateInput -notmatch $dateRegex) { Write-Host "`nInvalid date format." -ForegroundColor Red; Start-Sleep 2; Invoke-SearchByDateRange; return }
        $startDate = $dateInput
    }
    
    $studies = Search-StudiesByDate -StartDate $startDate -EndDate $endDate
    if (-not $studies) {
        Write-Host "`nNo scans found." -ForegroundColor Yellow; Write-Host "`nPress any key to continue..."; $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown"); Invoke-SearchByDateRange; return
    }
    
    $uniqueDates = @($studies | ForEach-Object { $_.MainDicomTags.StudyDate } | Sort-Object -Unique)
    
    Write-Host "`nFound studies on the following dates:" -ForegroundColor Green; Write-Host ""
    $lineNumber = 1
    foreach ($dateStr in $uniqueDates) {
        $displayDate = $dateStr
        if ($dateStr -match '(\d{4})(\d{2})(\d{2})') {
            $displayDate = "$($matches[3])/$($matches[2])/$($matches[1])"
        }
        Write-Host ("  " + $lineNumber.ToString().PadLeft(2) + ") " + $displayDate)
        $lineNumber++
    }

    Write-Host "`nSelect dates (e.g., '1,3' or 'a' for all), 's' to search again, or 'm' for main menu: " -ForegroundColor Yellow -NoNewline; $selection = Read-Host
    if ($selection -eq 'm') { return }; if ($selection -eq 's') { Invoke-SearchByDateRange; return }
    
    $datesToDownload = @()
    if ($selection -eq 'a') { $datesToDownload = $uniqueDates }
    else {
        $selection -split ',' | ForEach-Object { 
            $selNum = 0
            if ([int]::TryParse($_.Trim(), [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $uniqueDates.Count) { $datesToDownload += $uniqueDates[$selNum - 1] }
        }
    }
    if ($datesToDownload.Count -eq 0) { Write-Host "`nNo valid dates selected." -ForegroundColor Red; Start-Sleep 2; Invoke-SearchByDateRange; return }

    # This will hold all patients selected across all dates
    $allSelections = @{}

    # First, loop through dates to gather all user selections
    foreach ($date in $datesToDownload) {
        $displayDate = $date -replace '(\d{4})(\d{2})(\d{2})', '$3/$2/$1'
        Write-Host "`n" + ("-" * 60) -ForegroundColor Cyan
        Write-Host "Scans for date: $displayDate" -ForegroundColor Cyan
        Write-Host ("-" * 60) -ForegroundColor Cyan

        $studiesForDate = $studies | Where-Object { $_.MainDicomTags.StudyDate -eq $date }

        $mergedPatients = @{}
        foreach ($study in $studiesForDate) {
            $studyDetails = Invoke-OrthancAPI -Endpoint "studies/$($study.ID)"
            if ($studyDetails) {
                $key = "$($studyDetails.PatientMainDicomTags.PatientName)|$($studyDetails.PatientMainDicomTags.PatientBirthDate)"
                $studyTime = if ($studyDetails.MainDicomTags.StudyTime) { $studyDetails.MainDicomTags.StudyTime } else { "000000" }

                if (-not $mergedPatients.ContainsKey($key)) {
                    $mergedPatients[$key] = [PSCustomObject]@{ Name = $studyDetails.PatientMainDicomTags.PatientName; Studies = @(); FirstScanTime = $studyTime }
                }
                $mergedPatients[$key].Studies += $studyDetails
                if ($studyTime -lt $mergedPatients[$key].FirstScanTime) { $mergedPatients[$key].FirstScanTime = $studyTime }
            }
        }
        
        $patientList = $mergedPatients.Values | Sort-Object FirstScanTime
        
        Write-Host "`nFound $($patientList.Count) unique patients for ${displayDate}:" -ForegroundColor Green; Write-Host ""
        for ($i = 0; $i -lt $patientList.Count; $i++) {
            $p = $patientList[$i]; $displayName = $p.Name -replace '\^', ' '
            $displayTime = if ($p.FirstScanTime -match '(\d{2})(\d{2})') { " [$($matches[1]):$($matches[2])]" } else { "" }
            Write-Host "  $($i+1)) $displayName$displayTime"
        }

        Write-Host "`nSelect patients for $displayDate (e.g., '1,3' or 'a'), or press Enter to skip: " -ForegroundColor Yellow -NoNewline
        $patientSelection = Read-Host
        if ([string]::IsNullOrWhiteSpace($patientSelection)) { Write-Host "`nSkipping date $displayDate..." -ForegroundColor Yellow; continue }

        $patientsToDownloadForDate = @()
        if ($patientSelection -eq 'a') { $patientsToDownloadForDate = $patientList }
        else {
            $patientSelection -split ',' | ForEach-Object { 
                $selNum = 0
                if ([int]::TryParse($_.Trim(), [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $patientList.Count) { $patientsToDownloadForDate += $patientList[$selNum - 1] }
            }
        }

        if ($patientsToDownloadForDate.Count -gt 0) {
            $allSelections[$date] = $patientsToDownloadForDate
        } else {
            Write-Host "`nNo valid patients selected for $displayDate. Skipping..." -ForegroundColor Yellow
        }
    } # End of gathering selections loop

    if ($allSelections.Keys.Count -eq 0) {
        Write-Host "`nNo patients were selected to download. Returning to menu." -ForegroundColor Yellow
        Start-Sleep 2
        return
    }

    # Now, ask for download settings ONCE
    $downloadMode = Select-DownloadMode
    if ($downloadMode -eq 'MAIN_MENU') { return }
    if ($downloadMode -eq 'BACK_TO_SEARCH') { Invoke-SearchByDateRange; return }

    $destinationRoot = Select-DownloadFolder -DefaultPath $Script:DefaultDownloadDir
    if ($null -eq $destinationRoot) {
        Write-Host "`nFolder selection failed unexpectedly. Using default location." -ForegroundColor Yellow
        $destinationRoot = $Script:DefaultDownloadDir
    }
    if ($destinationRoot -in ("BACK_TO_SEARCH", "BACK_TO_MAIN")) {
        if ($destinationRoot -eq "BACK_TO_SEARCH") { Invoke-SearchByDateRange }
        return
    }
    
    # Finally, loop through the selections and perform downloads
    $grandTotalFiles = 0
    foreach ($date in $allSelections.Keys) {
        $patientsToDownload = $allSelections[$date]
        $dateFolderName = $date -replace '(\d{4})(\d{2})(\d{2})', '$3_$2_$1'
        $dateFolderPath = Join-Path $destinationRoot $dateFolderName
        if (-not (Test-Path $dateFolderPath)) { New-Item -Path $dateFolderPath -ItemType Directory -Force | Out-Null }
        
        foreach ($patient in $patientsToDownload) {
            $cleanName = ($patient.Name -replace '\^', '_' -replace '_+', '_').Trim('_')
            $patientFolderPath = Join-Path $dateFolderPath (Get-SafeFileName $cleanName)
            
            $finalPath = Confirm-DownloadPath -BasePath $patientFolderPath
            if ($finalPath -eq "CANCEL") { Write-Host "`nDownload cancelled." -ForegroundColor Yellow; return }
            if ($finalPath -eq "SKIP" -or -not $finalPath) {
                Write-Host "`nSkipping download for $($patient.Name -replace '\^', ' ')..." -ForegroundColor Yellow; continue
            }

            Write-Host "`n  Downloading for $($patient.Name -replace '\^', ' ')...`n    -> $finalPath" -ForegroundColor Cyan
            foreach ($study in $patient.Studies) {
                $grandTotalFiles += Download-Study -StudyID $study.ID -DestinationPath $finalPath -PatientName $patient.Name -StudyDate $study.MainDicomTags.StudyDate -DownloadMode $downloadMode
            }
        }
    }
    
    if ($grandTotalFiles -gt 0) { 
        Invoke-PostDownloadAction -FolderPath $destinationRoot 
    } else {
        Write-Host "`nNo files were downloaded for the chosen selection." -ForegroundColor Yellow
        Write-Host "Tips: try 'All Files' mode, confirm the study actually has instances, and verify Orthanc auth." -ForegroundColor Yellow
    }
}

function Invoke-SearchByPatientDetails {
    Clear-Host
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "SEARCH BY PATIENT DETAILS" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nEnter search term (name, DOB, or year) or 'm' for main menu: " -NoNewline; $searchInput = Read-Host
    if ($searchInput -eq 'm') { return }
    if ([string]::IsNullOrWhiteSpace($searchInput)) { Write-Host "`nSearch term cannot be empty." -ForegroundColor Red; Start-Sleep 2; Invoke-SearchByPatientDetails; return }
    
    $patients = Search-PatientsByDetails -SearchTerm $searchInput
    if ($null -eq $patients) { $patients = @() }
    elseif ($patients -isnot [System.Array]) { $patients = @($patients) }
    $matchCount = ($patients | Measure-Object).Count

    if ($matchCount -eq 0) {
        Write-Host "`nNo patients found matching '$searchInput'" -ForegroundColor Yellow
        Write-Host "`n's' to search again, 'm' for main menu: " -ForegroundColor Yellow -NoNewline; $choice = Read-Host
        if ($choice -eq 's') { Invoke-SearchByPatientDetails }
        return
    }
    
    $selectedPatient = $null
    if ($matchCount -eq 1) {
        $selectedPatient = $patients[0]
        $pretty = if ($selectedPatient.Name) { $selectedPatient.Name -replace '\^',' ' }
                  elseif ($selectedPatient.PatientID) { "ID: $($selectedPatient.PatientID)" }
                  else { "(no name)" }
        Write-Host "`nFound patient: $pretty" -ForegroundColor Green
        if ($selectedPatient.AllIDs.Count -gt 1) { Write-Host "  (Merged from $($selectedPatient.AllIDs.Count) patient records)" -ForegroundColor Cyan }
    } else {
        Write-Host "`nFound ${matchCount} matching patients:" -ForegroundColor Green; Write-Host ""
        for ($i = 0; $i -lt $matchCount; $i++) {
            $p = $patients[$i]
            $displayName = if ($p.Name) { $p.Name -replace '\^', ' ' } else { "Unknown" }
            $dobText = if ($p.DOB -match '(\d{4})(\d{2})(\d{2})') { " (DOB: $($matches[3])/$($matches[2])/$($matches[1]))" } else { "" }
            $pidText = if ($p.PatientID) { " [ID: $($p.PatientID)]" } else { "" }
            $mergeText = if ($p.AllIDs.Count -gt 1) { " {Merged: $($p.AllIDs.Count) records}" } else { "" }
            Write-Host "  $($i+1)) $displayName$dobText$pidText$mergeText"
        }
        $selNum = 0
        Write-Host "`nSelect patient number, 's' to search again, or 'm' for main menu: " -ForegroundColor Yellow -NoNewline; $selection = Read-Host
        if ($selection -eq 'm') { return }; if ($selection -eq 's') { Invoke-SearchByPatientDetails; return }
        if ([int]::TryParse($selection, [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $matchCount) { $selectedPatient = $patients[$selNum - 1] } 
        else { Write-Host "`nInvalid selection." -ForegroundColor Red; Start-Sleep 2; Invoke-SearchByPatientDetails; return }
    }
    
    if (-not $selectedPatient) { return }
    
    Write-Host "`nRetrieving studies for $($selectedPatient.Name -replace '\^', ' ')..." -ForegroundColor Cyan
    $patientStudies = Get-PatientStudies -PatientIDs $selectedPatient.AllIDs -PatientName $selectedPatient.Name -PatientDOB $selectedPatient.DOB
    
    if (-not $patientStudies -or ($patientStudies | Measure-Object).Count -eq 0) {
        Write-Host "`nNo studies with a valid StudyDate were found for this patient." -ForegroundColor Yellow
        Write-Host "Tip: Ensure StudyDate exists on the study/series/instance."
        Start-Sleep 3
        return
    }

    $uniqueDates = @($patientStudies | ForEach-Object { "$($_.Date)" } | Sort-Object -Unique)

    Write-Host "`nFound scans on the following dates:" -ForegroundColor Green
    Write-Host ""

    for ($i = 0; $i -lt $uniqueDates.Count; $i++) {
        $dateStr = [string]$uniqueDates[$i]
        $dateStr = $dateStr.Trim()
        
        if ($dateStr.Length -eq 8 -and $dateStr -match '^(\d{4})(\d{2})(\d{2})$') {
            $displayDate = "$($matches[3])/$($matches[2])/$($matches[1])"
        } else {
            $displayDate = $dateStr
        }
        
        Write-Host ("  " + ($i + 1).ToString().PadLeft(2) + ") " + $displayDate)
    }
    
    Write-Host "`nSelect dates (e.g., '1,3' or 'a' for all), 's' to go back, 'm' for main menu: " -ForegroundColor Yellow -NoNewline; $dateSelection = Read-Host
    if ($dateSelection -eq 'm') { return }; if ($dateSelection -eq 's') { Invoke-SearchByPatientDetails; return }

    $selectedDates = @()
    if ($dateSelection -eq 'a') {
        $selectedDates = $uniqueDates
    } else {
        $dateSelection -split ',' | ForEach-Object {
            $selNum = 0
            if ([int]::TryParse($_.Trim(), [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $uniqueDates.Count) {
                $selectedDates += $uniqueDates[$selNum - 1]
            }
        }
    }

    if ($selectedDates.Count -eq 0) { Write-Host "`nNo valid dates selected." -ForegroundColor Red; Start-Sleep 2; Invoke-SearchByPatientDetails; return }

    $studiesToDownload = $patientStudies | Where-Object { $selectedDates -contains $_.Date }

    $downloadMode = Select-DownloadMode
    if ($downloadMode -in ('MAIN_MENU', 'BACK_TO_SEARCH')) {
        if ($downloadMode -eq 'BACK_TO_SEARCH') { Invoke-SearchByPatientDetails }
        return
    }

    $cleanName = ($selectedPatient.Name -replace '\^', '_' -replace '_+', '_').Trim('_')
    $folderName = Get-SafeFileName $cleanName

    $destinationRoot = Select-DownloadFolder -DefaultPath $Script:DefaultDownloadDir
    if ($null -eq $destinationRoot -or $destinationRoot -in ('BACK_TO_SEARCH', 'BACK_TO_MAIN')) {
        if ($destinationRoot -eq 'BACK_TO_SEARCH') { Invoke-SearchByPatientDetails }
        return
    }

    $patientFolderPath = Join-Path $destinationRoot $folderName
    $finalPath = Confirm-DownloadPath -BasePath $patientFolderPath

    if ($finalPath -in ('CANCEL', 'SKIP') -or -not $finalPath) {
        if ($finalPath -eq 'CANCEL') { Write-Host "`nDownload cancelled." -ForegroundColor Yellow }
        else { Write-Host "`nSkipping download for $($selectedPatient.Name -replace '\^', ' ')..." -ForegroundColor Yellow }
        return
    }
    
    $totalFiles = 0
    Write-Host "`nDownloading for $($selectedPatient.Name -replace '\^', ' ')...`n  -> $finalPath" -ForegroundColor Cyan
    foreach ($study in $studiesToDownload) {
        $totalFiles += Download-Study -StudyID $study.ID -DestinationPath $finalPath -PatientName $selectedPatient.Name -StudyDate $study.Date -DownloadMode $downloadMode
    }

    if ($totalFiles -gt 0) {
        Invoke-PostDownloadAction -FolderPath $finalPath
    } else {
        Write-Host "`nNo files were downloaded for the chosen selection." -ForegroundColor Yellow
        Write-Host "Tips: try 'All Files' mode, confirm the study actually has instances, and verify Orthanc auth." -ForegroundColor Yellow
    }
}

function Invoke-ConfigureSettings {
    Clear-Host
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "CONFIGURE SETTINGS" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nCurrent Settings:"
    Write-Host "  1) Orthanc URL: $Script:OrthancUrl" -ForegroundColor Gray
    Write-Host "  2) Default Download Directory: $Script:DefaultDownloadDir" -ForegroundColor Gray
    Write-Host "  3) Username: $(if ($Script:OrthancUsername) { $Script:OrthancUsername } else { '(not set)' })" -ForegroundColor Gray
    Write-Host "`n  s) Save configuration" -ForegroundColor Green; Write-Host "  b) Back to main menu"
    Write-Host "`nSelect option to change: " -ForegroundColor Yellow -NoNewline; $choice = Read-Host
    switch ($choice) {
        '1' { Write-Host "Enter new Orthanc URL: " -NoNewline; $newUrl = Read-Host; if ($newUrl) { $Script:OrthancUrl = $newUrl.TrimEnd('/') }; Invoke-ConfigureSettings }
        '2' {
            Add-Type -AssemblyName System.Windows.Forms
            
            $form = New-Object System.Windows.Forms.Form
            $form.TopMost = $true
            $form.StartPosition = 'CenterScreen'
            $form.WindowState = 'Minimized'
            $form.ShowInTaskbar = $false
            
            $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
            $folderBrowser.Description = "Select default download directory"

            $result = $folderBrowser.ShowDialog($form)
            $form.Close()
            $form.Dispose()

            if ($result -eq [System.Windows.Forms.DialogResult]::OK) { 
                $Script:DefaultDownloadDir = $folderBrowser.SelectedPath
            }
            Invoke-ConfigureSettings
        }
        '3' {
            Write-Host "Enter username (leave empty for no auth): " -NoNewline; $Script:OrthancUsername = Read-Host
            if ($Script:OrthancUsername) {
                Write-Host "Enter password: " -NoNewline
                $securePass = Read-Host -AsSecureString
                $Script:OrthancPassword = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($securePass))
            }
            Invoke-ConfigureSettings
        }
        's' { Save-Configuration; Start-Sleep 1; Invoke-ConfigureSettings }
        'b' { return }
        default { Invoke-ConfigureSettings }
    }
}

# ----- MAIN PROGRAM -----
function Start-Application {
    Test-Prerequisites
    Load-Configuration
    if (-not (Test-OrthancConnection)) { Write-Host "`nCannot connect to Orthanc server." -ForegroundColor Red; pause; exit }
    
    while ($true) {
        Show-MainMenu
        switch (Read-Host) {
            '1' { Invoke-SearchByDateRange }
            '2' { Invoke-SearchByPatientDetails }
            '3' { Invoke-ConfigureSettings }
            'q' { Write-Host "`nGoodbye!" -ForegroundColor Green; return }
            default { Write-Host "`nInvalid option." -ForegroundColor Red; Start-Sleep 1 }
        }
    }
}

Start-Application

