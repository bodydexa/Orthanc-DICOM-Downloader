# ===================================================================
# Orthanc DICOM Download Assistant
# Version: 1.5
#
# Description:
# A PowerShell command-line tool designed to simplify downloading
# DICOM studies from an Orthanc server. It provides a user-friendly
# menu-driven interface to search for and retrieve medical scans.
#
# Current Features:
# - Connects to a configurable Orthanc server with optional basic auth.
# - Search for patients by name, ID, or date of birth.
# - Unified search for a single date or a date range (e.g., "dd/mm/yyyy - dd/mm/yyyy").
# - Intelligently merges duplicate patient records from search results.
# - Allows selection of specific dates to download from a range search.
# - Lists patients from a date search chronologically by their first scan time.
# - Flexible Download Modes:
#   - All Files (Images and Structured Reports)
#   - Reports Only (SR files)
#   - Images Only
# - Organizes downloaded files into structured folders:
#   - By Patient Name for individual searches.
#   - Into a parent date folder (e.g., "DD_MM_YYYY") for date searches.
# - Post-download action to open the download folder directly.
# - Manages settings via an external `orthanc_config.json` file.
# - Logs all download activities to `download_log.txt`.
# ===================================================================

# ----- CONFIGURATION -----
$Script:OrthancUrl = "http://localhost:8042"
$Script:OrthancUsername = ""  # Leave empty if no auth required
$Script:OrthancPassword = ""  # Leave empty if no auth required
$Script:DefaultDownloadDir = "$env:USERPROFILE\Desktop\DICOM_Downloads"
$Script:ConfigFile = "$PSScriptRoot\orthanc_config.json"
$Script:DownloadLog = "$PSScriptRoot\download_log.txt"
$Script:MinPowerShellVersion = 5.1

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
    $headers = @{}
    
    if ($Script:OrthancUsername -and $Script:OrthancPassword) {
        $base64Auth = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("${Script:OrthancUsername}:${Script:OrthancPassword}"))
        $headers["Authorization"] = "Basic $base64Auth"
    }
    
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
            $patientName = $patientInfo.MainDicomTags.PatientName -as [string]
            $patID = $patientInfo.MainDicomTags.PatientID -as [string]
            $dob = $patientInfo.MainDicomTags.PatientBirthDate -as [string]
            
            if (($patientName.ToLower().Contains($searchLower)) -or 
                ($patID.ToLower().Contains($searchLower)) -or 
                ($dob.Contains($searchLower))) {
                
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
            $studyPatientName = $studyInfo.PatientMainDicomTags.PatientName -as [string]
            $studyPatID = $studyInfo.PatientMainDicomTags.PatientID -as [string]
            $studyDOB = $studyInfo.PatientMainDicomTags.PatientBirthDate -as [string]

            if (($studyPatientName.ToLower().Contains($searchLower)) -or 
                ($studyPatID.ToLower().Contains($searchLower)) -or 
                ($studyDOB.Contains($searchLower))) {
                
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
    
    return @($mergedPatients.Values)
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
    
    if ($results -and $results.Count -eq 0) {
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
    param([array]$PatientIDs, [string]$PatientName, [string]$PatientDOB)
    
    $allStudies = @{}
    foreach ($patientID in $PatientIDs) {
        $patient = Invoke-OrthancAPI -Endpoint "patients/$patientID"
        if (-not $patient) { continue }
        
        foreach ($studyID in $patient.Studies) {
            if ($allStudies.ContainsKey($studyID)) { continue }
            
            $study = Invoke-OrthancAPI -Endpoint "studies/$studyID"
            if ($study) {
                $nameMatch = ($study.PatientMainDicomTags.PatientName -eq $PatientName)
                $dobMatch = ($study.PatientMainDicomTags.PatientBirthDate -eq $PatientDOB)
                
                if ($nameMatch -and $dobMatch) {
                    $allStudies[$studyID] = [PSCustomObject]@{
                        ID = $studyID; Date = $study.MainDicomTags.StudyDate; Description = $study.MainDicomTags.StudyDescription
                    }
                }
            }
        }
    }
    return @($allStudies.Values) | Sort-Object -Property Date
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
    if ($desc -match "spine") { return "1_spine" }
    return "unknown_scan"
}

function Get-SafeFileName {
    param([string]$FileName)
    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    $safe = $FileName
    foreach ($char in $invalid) { $safe = $safe -replace [regex]::Escape($char), '_' }
    return $safe -replace '\s+', '_'
}

function Select-DownloadFolder {
    param([string]$DefaultPath)
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "DOWNLOAD LOCATION" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nFiles will be saved to:`n  $DefaultPath" -ForegroundColor Yellow
    $freeSpaceGB = [math]::Round((Get-PSDrive $DefaultPath.Substring(0,1)).Free / 1GB, 2)
    Write-Host "`nAvailable disk space: $freeSpaceGB GB" -ForegroundColor Gray
    Write-Host "`nOptions:`n  y) Change location`n  n) Use this location and continue`n  b) Back to search menu`n  m) Back to main menu"
    Write-Host "`nSelect option: " -NoNewline; $response = Read-Host
    switch ($response.ToLower()) {
        'y' {
            try {
                Add-Type -AssemblyName System.Windows.Forms
                $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
                $folderBrowser.SelectedPath = $DefaultPath
                if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $folderBrowser.SelectedPath }
                else { Write-Host "`nFolder selection cancelled." -ForegroundColor Yellow; return Select-DownloadFolder -DefaultPath $DefaultPath }
            } catch {
                Write-Host "`nError opening folder browser. Please type the full path instead:" -ForegroundColor Red
                Write-Host "Enter path (or press Enter to go back): " -NoNewline; $manualPath = Read-Host
                if ([string]::IsNullOrWhiteSpace($manualPath)) { return Select-DownloadFolder -DefaultPath $DefaultPath }
                if (Test-Path $manualPath) { return $manualPath }
                else {
                    Write-Host "`nPath does not exist. Create it? (y/n): " -NoNewline; $create = Read-Host
                    if ($create -eq 'y') { try { New-Item -Path $manualPath -ItemType Directory -Force | Out-Null; return $manualPath } catch { Write-Host "Failed to create folder." -r; return Select-DownloadFolder -DefaultPath $DefaultPath } }
                    else { return Select-DownloadFolder -DefaultPath $DefaultPath }
                }
            }
        }
        'n' { return $DefaultPath }
        'b' { return "BACK_TO_SEARCH" }
        'm' { return "BACK_TO_MAIN" }
        default { Write-Host "`nInvalid." -r; Start-Sleep 1; return Select-DownloadFolder -DefaultPath $DefaultPath }
    }
}

function Select-DownloadMode {
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "DOWNLOAD MODE" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nSelect what to download:"
    Write-Host "  1) All Files (Images and Reports)"
    Write-Host "  2) Reports Only (SR files)"
    Write-Host "  3) Images Only"
    Write-Host "`nSelect option: " -NoNewline
    while ($true) {
        switch (Read-Host) {
            '1' { return "All" }
            '2' { return "ReportsOnly" }
            '3' { return "ImagesOnly" }
            default { Write-Host "Invalid choice, please select 1, 2, or 3: " -r -NoNewline }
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
            '1' { try { Invoke-Item $FolderPath } catch { Write-Host "`nFailed to open folder." -r }; return }
            'm' { return }
            default { Write-Host "Invalid choice, please select 1 or m: " -r -NoNewline }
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
    
    $study = Invoke-OrthancAPI -Endpoint "studies/$StudyID"
    if (-not $study) { return 0 }
    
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
        if (-not $series) { continue }
        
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
                Invoke-WebRequest -Uri "$Script:OrthancUrl/instances/$instanceID/file" -OutFile $filePath -ErrorAction Stop
                $fileCount++; Write-Host "  Downloaded: $fileName" -ForegroundColor Gray
            } catch {
                Write-Host "  Failed to download: $fileName" -ForegroundColor Red
                Write-DownloadLog "FAILED: $fileName - $($_.Exception.Message)"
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
    
    # Get unified date or date range input
    Write-Host "`nEnter Date (dd/mm/yyyy) or Range (dd/mm/yyyy - dd/mm/yyyy), or 'm' for main menu: " -NoNewline
    $dateInput = Read-Host
    if ($dateInput -eq 'm') { return }

    $startDate = $null
    $endDate = $null
    $dateRegex = '^\d{2}/\d{2}/\d{4}$'

    if ($dateInput -like '*-*') {
        $dates = $dateInput -split '-' | ForEach-Object { $_.Trim() }
        if ($dates.Count -ne 2 -or $dates[0] -notmatch $dateRegex -or $dates[1] -notmatch $dateRegex) {
            Write-Host "`nInvalid date range format. Please use 'dd/mm/yyyy - dd/mm/yyyy'." -r; Start-Sleep 2; Invoke-SearchByDateRange; return
        }
        $startDate = $dates[0]
        $endDate = $dates[1]
    } else {
        if ($dateInput -notmatch $dateRegex) {
            Write-Host "`nInvalid date format. Please use 'dd/mm/yyyy'." -r; Start-Sleep 2; Invoke-SearchByDateRange; return
        }
        $startDate = $dateInput
    }
    
    $studies = Search-StudiesByDate -StartDate $startDate -EndDate $endDate
    if (-not $studies) {
        Write-Host "`nNo scans found in the specified date range." -y
        Write-Host "`nPress any key to continue..."; $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
        Invoke-SearchByDateRange; return
    }
    
    $uniqueDates = $studies | ForEach-Object { $_.MainDicomTags.StudyDate } | Sort-Object -Unique
    
    Write-Host "`nFound studies on the following dates:" -g; Write-Host ""
    for ($i = 0; $i -lt $uniqueDates.Count; $i++) {
        $displayDate = $uniqueDates[$i] -replace '(\d{4})(\d{2})(\d{2})', '$3/$2/$1'
        Write-Host ("  {0,2}) {1}" -f ($i + 1), $displayDate)
    }

    Write-Host "`nSelect dates to download (e.g., '1,3,4' or 'a' for all), 's' to search again, or 'm' for main menu: " -y -NoNewline; $selection = Read-Host
    if ($selection -eq 'm') { return }; if ($selection -eq 's') { Invoke-SearchByDateRange; return }
    
    $datesToDownload = @()
    if ($selection -eq 'a') { $datesToDownload = $uniqueDates }
    else {
        $selNum = 0
        $selection -split ',' | ForEach-Object { 
            if ([int]::TryParse($_.Trim(), [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $uniqueDates.Count) {
                $datesToDownload += $uniqueDates[$selNum - 1]
            }
        }
    }
    if ($datesToDownload.Count -eq 0) { Write-Host "`nNo valid dates selected." -r; Start-Sleep 2; Invoke-SearchByDateRange; return }

    $downloadMode = Select-DownloadMode
    $destinationRoot = Select-DownloadFolder -DefaultPath $Script:DefaultDownloadDir
    if ($destinationRoot -in ("BACK_TO_SEARCH", "BACK_TO_MAIN") -or !$destinationRoot) { if ($destinationRoot -eq "BACK_TO_SEARCH") { Invoke-SearchByDateRange }; return }

    foreach ($date in $datesToDownload) {
        $studiesForDate = $studies | Where-Object { $_.MainDicomTags.StudyDate -eq $date }
        $dateFolderName = $date -replace '(\d{4})(\d{2})(\d{2})', '$3_$2_$1'
        $dateFolderPath = Join-Path $destinationRoot $dateFolderName
        if (-not (Test-Path $dateFolderPath)) { New-Item -Path $dateFolderPath -ItemType Directory -Force | Out-Null }

        Write-Host "`nProcessing $($studiesForDate.Count) studies for $($dateFolderName -replace '_', '/')..." -c

        # Group studies by patient for this specific day
        $mergedPatients = @{}
        foreach ($study in $studiesForDate) {
            $studyDetails = Invoke-OrthancAPI -Endpoint "studies/$($study.ID)"
            if ($studyDetails) {
                $key = "$($studyDetails.PatientMainDicomTags.PatientName)|$($studyDetails.PatientMainDicomTags.PatientBirthDate)"
                if (-not $mergedPatients.ContainsKey($key)) {
                    $mergedPatients[$key] = [PSCustomObject]@{ PatientName = $studyDetails.PatientMainDicomTags.PatientName; Studies = @() }
                }
                $mergedPatients[$key].Studies += $studyDetails
            }
        }
        
        # Download for each patient within the date folder
        foreach ($patient in $mergedPatients.Values) {
            $cleanName = ($patient.PatientName -replace '\^', '_' -replace '_+', '_').Trim('_')
            $patientFolderPath = Join-Path $dateFolderPath (Get-SafeFileName $cleanName)
            if (-not (Test-Path $patientFolderPath)) { New-Item -Path $patientFolderPath -ItemType Directory -Force | Out-Null }
            
            Write-Host "`n  Downloading for $($patient.PatientName -replace '\^', ' ')...`n    -> $patientFolderPath" -c
            foreach ($study in $patient.Studies) {
                Download-Study -StudyID $study.ID -DestinationPath $patientFolderPath -PatientName $study.PatientMainDicomTags.PatientName -StudyDate $study.MainDicomTags.StudyDate -DownloadMode $downloadMode
            }
        }
    }
    
    Invoke-PostDownloadAction -FolderPath $destinationRoot
}

function Invoke-SearchByPatientDetails {
    Clear-Host
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "SEARCH BY PATIENT DETAILS" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nEnter search term (name, DOB, or year) or 'm' for main menu: " -NoNewline; $searchInput = Read-Host
    if ($searchInput -eq 'm') { return }
    if ([string]::IsNullOrWhiteSpace($searchInput)) { Write-Host "`nSearch term cannot be empty." -r; Start-Sleep 2; Invoke-SearchByPatientDetails; return }
    
    $patients = Search-PatientsByDetails -SearchTerm $searchInput
    if ($patients.Count -eq 0) {
        Write-Host "`nNo patients found matching '$searchInput'" -y
        Write-Host "`n's' to search again, 'm' for main menu: " -y -NoNewline; $choice = Read-Host
        if ($choice -eq 's') { Invoke-SearchByPatientDetails }
        return
    }
    
    $selectedPatient = $null
    if ($patients.Count -eq 1) {
        $selectedPatient = $patients[0]
        Write-Host "`nFound patient: $($selectedPatient.Name -replace '\^', ' ')" -g
        if ($selectedPatient.AllIDs.Count -gt 1) { Write-Host "  (Merged from $($selectedPatient.AllIDs.Count) patient records)" -c }
    } else {
        Write-Host "`nFound $($patients.Count) matching patients:" -g; Write-Host ""
        for ($i = 0; $i -lt $patients.Count; $i++) {
            $p = $patients[$i]; $displayName = $p.Name -replace '\^', ' '
            $dobText = if ($p.DOB -match '(\d{4})(\d{2})(\d{2})') { " (DOB: $($matches[3])/$($matches[2])/$($matches[1]))" } else { "" }
            $pidText = if ($p.PatientID) { " [ID: $($p.PatientID)]" } else { "" }
            $mergeText = if ($p.AllIDs.Count -gt 1) { " {Merged: $($p.AllIDs.Count) records}" } else { "" }
            Write-Host "  $($i+1)) $displayName$dobText$pidText$mergeText"
        }
        $selNum = 0
        Write-Host "`nSelect patient number, 's' to search again, or 'm' for main menu: " -y -NoNewline; $selection = Read-Host
        if ($selection -eq 'm') { return }; if ($selection -eq 's') { Invoke-SearchByPatientDetails; return }
        if ([int]::TryParse($selection, [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $patients.Count) { $selectedPatient = $patients[$selNum - 1] } 
        else { Write-Host "`nInvalid selection." -r; Start-Sleep 2; Invoke-SearchByPatientDetails; return }
    }
    
    if (-not $selectedPatient) { return }
    
    Write-Host "`nRetrieving studies for $($selectedPatient.Name -replace '\^', ' ')..." -c
    $studies = Get-PatientStudies -PatientIDs $selectedPatient.AllIDs -PatientName $selectedPatient.Name -PatientDOB $selectedPatient.DOB
    if ($studies.Count -eq 0) { Write-Host "`nNo studies found." -y; Start-Sleep 2; Invoke-SearchByPatientDetails; return }
    
    $uniqueDates = $studies | Select-Object -Property Date -Unique | Sort-Object Date
    Write-Host "`nFound scans on the following dates:" -g; Write-Host ""
    for ($i = 0; $i -lt $uniqueDates.Count; $i++) {
        if ($uniqueDates[$i].Date -match '(\d{4})(\d{2})(\d{2})') { Write-Host "  $($i+1)) $($matches[3])/$($matches[2])/$($matches[1])" }
    }
    
    Write-Host "`nSelect dates (e.g., '1,3' or 'a' for all), 's' to go back, 'm' for main menu: " -y -NoNewline; $dateSelection = Read-Host
    if ($dateSelection -eq 'm') { return }; if ($dateSelection -eq 's') { Invoke-SearchByPatientDetails; return }
    
    $selectedDates = @()
    if ($dateSelection -eq 'a') { $selectedDates = $uniqueDates.Date }
    else {
        $selNum = 0 # Initialize variable
        $dateSelection -split ',' | ForEach-Object {
            if ([int]::TryParse($_.Trim(), [ref]$selNum) -and $selNum -ge 1 -and $selNum -le $uniqueDates.Count) { $selectedDates += $uniqueDates[$selNum - 1].Date }
        }
    }
    if ($selectedDates.Count -eq 0) { Write-Host "`nNo valid dates." -r; Start-Sleep 2; Invoke-SearchByPatientDetails; return }
    
    $studiesToDownload = $studies | Where-Object { $selectedDates -contains $_.Date }
    $studyList = $studiesToDownload | ForEach-Object { @{ ID = $_.ID; PatientName = $selectedPatient.Name; Date = $_.Date } }
    
    $downloadMode = Select-DownloadMode
    $cleanName = ($selectedPatient.Name -replace '\^', '_' -replace '_+', '_').Trim('_')
    $folderName = Get-SafeFileName $cleanName
    
    $destinationRoot = Select-DownloadFolder -DefaultPath $Script:DefaultDownloadDir
    if ($destinationRoot -in ("BACK_TO_SEARCH", "BACK_TO_MAIN") -or !$destinationRoot) { if ($destinationRoot -eq "BACK_TO_SEARCH") { Invoke-SearchByPatientDetails }; return }
    
    $patientFolderPath = Join-Path $destinationRoot $folderName
    if (-not (Test-Path $patientFolderPath)) { New-Item -Path $patientFolderPath -ItemType Directory -Force | Out-Null }
    
    $totalFiles = 0
    Write-Host "`nDownloading for $($selectedPatient.Name -replace '\^', ' ')...`n  -> $patientFolderPath" -c
    foreach ($study in $studyList) {
        $totalFiles += Download-Study -StudyID $study.ID -DestinationPath $patientFolderPath -PatientName $study.PatientName -StudyDate $study.Date -DownloadMode $downloadMode
    }
    Invoke-PostDownloadAction -FolderPath $patientFolderPath
}

function Invoke-ConfigureSettings {
    Clear-Host
    Write-Host "`n" + ("=" * 60) -ForegroundColor Cyan; Write-Host "CONFIGURE SETTINGS" -ForegroundColor Cyan; Write-Host ("=" * 60) -ForegroundColor Cyan
    Write-Host "`nCurrent Settings:"
    Write-Host "  1) Orthanc URL: $Script:OrthancUrl" -ForegroundColor Gray
    Write-Host "  2) Default Download Directory: $Script:DefaultDownloadDir" -ForegroundColor Gray
    Write-Host "  3) Username: $(if ($Script:OrthancUsername) { $Script:OrthancUsername } else { '(not set)' })" -ForegroundColor Gray
    Write-Host "`n  s) Save configuration" -g; Write-Host "  b) Back to main menu"
    Write-Host "`nSelect option to change: " -y -NoNewline; $choice = Read-Host
    switch ($choice) {
        '1' { Write-Host "Enter new Orthanc URL: " -NoNewline; $newUrl = Read-Host; if ($newUrl) { $Script:OrthancUrl = $newUrl.TrimEnd('/') }; Invoke-ConfigureSettings }
        '2' {
            Add-Type -AssemblyName System.Windows.Forms
            $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
            if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $Script:DefaultDownloadDir = $folderBrowser.SelectedPath }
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
    if (-not (Test-OrthancConnection)) { Write-Host "`nCannot connect to Orthanc server." -r; pause; exit }
    
    while ($true) {
        Show-MainMenu
        switch (Read-Host) {
            '1' { Invoke-SearchByDateRange }
            '2' { Invoke-SearchByPatientDetails }
            '3' { Invoke-ConfigureSettings }
            'q' { Write-Host "`nGoodbye!" -g; return }
            default { Write-Host "`nInvalid option." -r; Start-Sleep 1 }
        }
    }
}

Start-Application

