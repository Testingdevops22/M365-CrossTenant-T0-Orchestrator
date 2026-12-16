# =====================================================================================
# T-0 ADAPTED COPY of '3.odbcutover.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -InputFolder (batch user list folder), -OutputFolder, -Files, admin URL parameters (defaults = original values).
# =====================================================================================
<#
.SYNOPSIS
    Monitors OneDrive Cross-Tenant Migration Users
.DESCRIPTION
    Connects to SharePoint Online using Modern Authentication -and retrieves 
    migration status for users specified in an input CSV file
.REQUIREMENTS
    SharePoint Online Management Shell module
    Global Admin or SharePoint Admin permissions
.NOTES
    Uses Modern Authentication (Interactive Login)
    No credential caching - prompts for login each time
    Uses SPO Management Shell only (no Microsoft Graph)connect-
    Includes Windows Explorer file picker for input file selection
.AUTHOR
    Brian Cook
    Dan Buckley
 
.REVIEWER
    
 
.LASTUPDATED
    2026-01-15
 
.VERSION
#>
param(
    [string]$InputFolder,
    [string]$OutputFolder,
    [string[]]$Files,
    [string]$SourceTenantAdminUrl = "https://nttdatagroup-admin.sharepoint.com",
    [string]$TargetTenantAdminUrl = "https://nttdata-admin.sharepoint.com",
    [string]$PartnerCrossTenantHostUrl = "https://nttdata-my.sharepoint.com"
)
$Version = 3.0


# -------------------- Configuration --------------------
# (admin URLs come from the parameters above; defaults = original values)
$PartnerRole = "Target"

# -------------------- Status Categories --------------------
$StatusCategories = @("Synced", "Completed", "CompletedWithWarning", "Failed", "InProgress", "Queued", "Syncing", "CompletedWithErrors", "Completing", "Corrupted", "IncrementalSyncing", "Removing", "Starting", "Stopped", "Stopping", "NoOneDrive", "Waiting")
 

# ----------------- Get Input File Folder Information --------------
if ($InputFolder) { $folderPath = $InputFolder } else {
Add-Type -AssemblyName System.Windows.Forms

# Browse for folder
$folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
$folderBrowser.RootFolder = [System.Environment+SpecialFolder]::MyComputer
$folderBrowser.Description = "Select source file folder"

# Set initial directory
$startFolder = "$home\NTT DATA EMEAL\1Collab-DataGov-NTTDataNorthAmerica - Documents\Migration Factory - 365\Audit\Batch Userlists\"
if (Test-Path $startFolder) {
    $folderBrowser.SelectedPath = $startFolder
}

# Create a dummy form to use as parent (makes dialog topmost)
$dummyForm = New-Object System.Windows.Forms.Form
$dummyForm.TopMost = $true
$dummyForm.StartPosition = "Manual"
$dummyForm.Location = New-Object System.Drawing.Point(-2000, -2000)
$dummyForm.Size = New-Object System.Drawing.Size(1, 1)
$dummyForm.Show()

if ($folderBrowser.ShowDialog($dummyForm) -ne [System.Windows.Forms.DialogResult]::OK) {
    $dummyForm.Close()
    $dummyForm.Dispose()
    Write-Host "No folder selected. Exiting."
    exit
}

$folderPath = $folderBrowser.SelectedPath
$dummyForm.Close()
$dummyForm.Dispose()
}

# ----------------- Get Output Folder Information --------------
if ($OutputFolder) { $OutputPath = $OutputFolder; New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null } else {
Add-Type -AssemblyName System.Windows.Forms

# Browse for folder
$folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
$folderBrowser.RootFolder = [System.Environment+SpecialFolder]::MyComputer
$folderBrowser.Description = "Select outputfolder"

# Set initial directory
$startFolder = "$home\NTT DATA EMEAL\1Collab-DataGov-NTTDataNorthAmerica - Documents\Migration Factory - 365\Audit\Batch Userlists\"
if (Test-Path $startFolder) {
    $folderBrowser.SelectedPath = $startFolder
}

# Create a dummy form to use as parent (makes dialog topmost)
$dummyForm = New-Object System.Windows.Forms.Form
$dummyForm.TopMost = $true
$dummyForm.StartPosition = "Manual"
$dummyForm.Location = New-Object System.Drawing.Point(-2000, -2000)
$dummyForm.Size = New-Object System.Drawing.Size(1, 1)
$dummyForm.Show()

if ($folderBrowser.ShowDialog($dummyForm) -ne [System.Windows.Forms.DialogResult]::OK) {
    $dummyForm.Close()
    $dummyForm.Dispose()
    Write-Host "No folder selected. Exiting."
    exit
}

$OutputPath = $folderBrowser.SelectedPath
$dummyForm.Close()
$dummyForm.Dispose()
}

# -------------------- Logging Function --------------------
$LogFile = "$OutputPath\ODB_migration_monitor_log_test_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
function Write-Log {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "$timestamp  [$Level] $Message"
    try {
        Add-Content -Path $LogFile -Value $line -ErrorAction Stop
    } catch {
        # Fallback to console only if file logging fails
        Write-Host "LOG FILE ERROR: Could not write to log file. Continuing with console output only." -ForegroundColor Red
    }
    Write-Host $line
}

# Function to connect to SharePoint Online using Modern Authentication
function Connect-SPOTenantModernAuth {
    param(
        [string]$AdminUrl = $SourceTenantAdminUrl
    )
    
    try {
        Write-Log -Message "=== SharePoint Online Connection ===" -ForegroundColor Yellow
        Write-Log -Message "Admin URL: $AdminUrl" -ForegroundColor Yellow
        Write-Log -Message "Using Modern Authentication (Interactive Login)" -ForegroundColor Yellow
        
        # Check if already connected, disconnect first to ensure fresh connection
        try { 
            Disconnect-SPOService -ErrorAction SilentlyContinue 
            Write-Log -Message "Disconnected from any previous SPO sessions" -ForegroundColor Gray
        } catch {}
        
        # Connect to SharePoint Online using Modern Authentication
        Write-Log -Message "Please sign in with your admin credentials in the popup window..." -ForegroundColor Cyan
        Connect-SPOService -Url $AdminUrl -ErrorAction Stop
        
        Write-Log -Message "Successfully connected to SharePoint Online using Modern Authentication" -ForegroundColor Green
        return $true
    }
    catch {
        Write-Error "Failed to connect to SharePoint Online: $($_.Exception.Message)"
        Write-Warning "Please ensure you have the SharePoint Online Management Shell module installed:"
        Write-Warning "Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Force"
        return $false
    }
}

# Function to get migration status for a specific user
function Get-UserMigrationStatus {
    param(
        [string]$SourceUserPrincipalName
    )
    
    try {
        Write-Log -Message "Checking migration status for: $SourceUserPrincipalName" -ForegroundColor Cyan
        
        # Get migration state for the specific user using SourceUserPrincipalName parameter with -Verbose
        $migrationState = Get-SPOCrossTenantUserContentMoveState -PartnerCrossTenantHostUrl $PartnerCrossTenantHostUrl -PartnerRole $PartnerRole -SourceUserPrincipalName $SourceUserPrincipalName -Verbose -ErrorAction Stop
        
        if ($migrationState) {
            # Extract individual property values from verbose output
            $status = [PSCustomObject]@{
                DestinationDataLocation = if ($migrationState.DestinationDataLocation) { $migrationState.DestinationDataLocation } else { "" }
                ErrorMessage = if ($migrationState.ErrorMessage) { $migrationState.ErrorMessage } else { "" }
                FinishedDate = if ($migrationState.FinishedDate) { $migrationState.FinishedDate.ToString() } else { "" }
                IsContentMoved = if ($null -ne $migrationState.IsContentMoved) { $migrationState.IsContentMoved.ToString() } else { "" }
                MoveDirection = if ($migrationState.MoveDirection) { $migrationState.MoveDirection } else { "" }
                MoveJobId = if ($migrationState.MoveJobId) { $migrationState.MoveJobId } else { "" }
                MoveJobPhase = if ($migrationState.MoveJobPhase) { $migrationState.MoveJobPhase } else { "" }
                MoveJobType = if ($migrationState.MoveJobType) { $migrationState.MoveJobType } else { "" }
                MoveState = if ($migrationState.MoveState) { $migrationState.MoveState } else { "" }
                Option = if ($migrationState.Option) { $migrationState.Option } else { "" }
                PreferredMoveBeginDate = if ($migrationState.PreferredMoveBeginDate) { $migrationState.PreferredMoveBeginDate.ToString() } else { "" }
                PreferredMoveEndDate = if ($migrationState.PreferredMoveEndDate) { $migrationState.PreferredMoveEndDate.ToString() } else { "" }
                SiteId = if ($migrationState.SiteId) { $migrationState.SiteId } else { "" }
                SourceDataLocation = if ($migrationState.SourceDataLocation) { $migrationState.SourceDataLocation } else { "" }
                SourceSiteUrl = if ($migrationState.SourceSiteUrl) { $migrationState.SourceSiteUrl } else { "" }
                StartedDate = if ($migrationState.StartedDate) { $migrationState.StartedDate.ToString() } else { "" }
                TargetSiteUrl = if ($migrationState.TargetSiteUrl) { $migrationState.TargetSiteUrl } else { "" }
                TimeStamp = if ($migrationState.TimeStamp) { $migrationState.TimeStamp.ToString() } else { "" }
                TriggeredBy = if ($migrationState.TriggeredBy) { $migrationState.TriggeredBy } else { "" }
                StatusRetrieved = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
            }
            
            return $status
        }
        else {
            Write-Warning "No migration state found for user: $SourceUserPrincipalName"
            return $null
        }
    }
    catch {
        Write-Warning "Error retrieving migration state for $SourceUserPrincipalName : $($_.Exception.Message)"
        return $null
    }
}

# Safe function to group objects by property with null h-andling
function Safe-GroupByProperty {
    param(
        [array]$InputObjects,
        [string]$PropertyName,
        [string]$DefaultValue = "Unknown"
    )
    
    $groupedResults = @{}
    
    foreach ($item in $InputObjects) {
        $propertyValue = if ($item.$PropertyName) { 
            $item.$PropertyName 
        } else { 
            $DefaultValue 
        }
        
        if ($groupedResults.ContainsKey($propertyValue)) {
            $groupedResults[$propertyValue]++
        } else {
            $groupedResults[$propertyValue] = 1
        }
    }
    
    return $groupedResults
}

# Main script execution
Write-Log -Message "=== OneDrive Cross-Tenant Migration Reporting Version: $version ===" -ForegroundColor Magenta
Write-Log -Message "Using SPO Management Shell with Modern Authentication" -ForegroundColor Yellow

# Display configuration
Write-Log -Message "Configuration:" -ForegroundColor Cyan
Write-Log -Message "  Source Tenant Admin URL: $SourceTenantAdminUrl" -ForegroundColor White
Write-Log -Message "  Target Tenant Admin URL: $TargetTenantAdminUrl" -ForegroundColor White
Write-Log -Message "  Partner Host URL: $PartnerCrossTenantHostUrl" -ForegroundColor White
Write-Log -Message "  Partner Role: $PartnerRole" -ForegroundColor White


# Connect to Target SharePoint Online using Modern Authentication
Write-Log -Message "Connecting Target Tenant Admin URL: $TargetTenantAdminUrl" -ForegroundColor White
Connect-SPOService -Url $TargetTenantAdminUrl
Write-Host "Retrieving all target personal sites (OneDrive sites) one time only..."
$alltargetPersonalSites = Get-SPOSite -IncludePersonalSite $true -Limit All
Disconnect-SPOService

# Connect to Source SharePoint Online using Modern Authentication
Write-Log -Message "Connecting Source Tenant Admin URL: $SourceTenantAdminUrl" -ForegroundColor White
Connect-SPOService -Url $SourceTenantAdminUrl
Write-Host "Retrieving all source personal sites (OneDrive sites) one time only..."
$allsourcePersonalSites = Get-SPOSite -IncludePersonalSite $true -Limit All
#if (-not $connected) {
 #   try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { Read-Host "Press Enter to exit" }
  #  exit
#}

    # Get all CSV files in the folder
    Write-Log -Message "==== Getting List of Files  ===="
    $csvFiles = Get-ChildItem -Path $folderPath -Filter *.csv -file
    $currentDate = Get-Date -Format "yyyyMMdd"

    # Prompt user to select which files (T-0: skipped when -InputFolder is passed)
    if ($InputFolder) {
        if ($Files) { $csvFiles = @($csvFiles | Where-Object { $Files -contains $_.Name }) }
        Write-Log -Message "Files (from orchestrator): $(@($csvFiles.Name) -join ', ')"
    } else {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    # Create the form
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Select CSV Files'
    $form.Size = New-Object System.Drawing.Size(500,400)
    $form.StartPosition = 'CenterScreen'
    $form.TopMost = $true
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false

    # Create a checked listbox
    $listBox = New-Object System.Windows.Forms.CheckedListBox
    $listBox.Location = New-Object System.Drawing.Point(10,10)
    $listBox.Size = New-Object System.Drawing.Size(460,280)
    $listBox.CheckOnClick = $true

    # Add files to the listbox
    foreach ($file in $csvfiles) {
        $listBox.Items.Add($file.Name) | Out-Null
    }

    $form.Controls.Add($listBox)

    # Create Select All button
    $selectAllButton = New-Object System.Windows.Forms.Button
    $selectAllButton.Location = New-Object System.Drawing.Point(10,300)
    $selectAllButton.Size = New-Object System.Drawing.Size(100,30)
    $selectAllButton.Text = 'Select All'
    $selectAllButton.Add_Click({
        for ($i = 0; $i -lt $listBox.Items.Count; $i++) {
            $listBox.SetItemChecked($i, $true)
        }
    })
    $form.Controls.Add($selectAllButton)

    # Create Clear All button
    $clearAllButton = New-Object System.Windows.Forms.Button
    $clearAllButton.Location = New-Object System.Drawing.Point(120,300)
    $clearAllButton.Size = New-Object System.Drawing.Size(100,30)
    $clearAllButton.Text = 'Clear All'
    $clearAllButton.Add_Click({
        for ($i = 0; $i -lt $listBox.Items.Count; $i++) {
            $listBox.SetItemChecked($i, $false)
        }
    })
    $form.Controls.Add($clearAllButton)

    # Create OK button
    $okButton = New-Object System.Windows.Forms.Button
    $okButton.Location = New-Object System.Drawing.Point(270,300)
    $okButton.Size = New-Object System.Drawing.Size(100,30)
    $okButton.Text = 'OK'
    $okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.AcceptButton = $okButton
    $form.Controls.Add($okButton)

    # Create Cancel button
    $cancelButton = New-Object System.Windows.Forms.Button
    $cancelButton.Location = New-Object System.Drawing.Point(380,300)
    $cancelButton.Size = New-Object System.Drawing.Size(100,30)
    $cancelButton.Text = 'Cancel'
    $cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $form.CancelButton = $cancelButton
    $form.Controls.Add($cancelButton)

    # Show the form -and get the result
    $result = $form.ShowDialog()

    # Process the selected files
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        $selectedFiles = @()
        for ($i = 0; $i -lt $listBox.Items.Count; $i++) {
            if ($listBox.GetItemChecked($i)) {
                $selectedFiles += $csvfiles[$i]
            }
        }
    
        # Update $csvfiles with only the selected files
        $csvfiles = $selectedFiles
    
        Write-Host "Selected $($csvfiles.Count) file(s):"
        $csvfiles | ForEach-Object { Write-Host "  - $($_.Name)" }
    } else {
        Write-Host "Selection cancelled."
    }

    # Clean up
    $form.Dispose()
    }
 
    # Loop through each file -and extract its header
     Write-Log -Message "==== Starting Processing CSVs ===="
    foreach ($file in $csvFiles) {
        $filePath = $file.FullName
        $parts = $file.Name -split [regex]::Escape("-")
        $BatchName = $file.baseName
        
        

            # Create output folder
    #$SavePath = Join-Path -Path $OutputPath -ChildPath "${BatchName}_${currentDate}_MonitoringLogs"

    #if (-not (Test-Path -Path $SavePath)) {
    #    New-Item -Path $SavePath -ItemType Directory -Force | Out-Null
    #}
    $ExportFileName = "$BatchName_Spo"
    Write-Log -Message "Export file name: $ExportFileName" -ForegroundColor Green

         Write-Log -Message "==== Processing $batchname  ===="
        try {
            $batch = import-csv -Path $filePath
        }
        catch{
            exit 1
        }
 

        # Process each user
        $results = @()
        $globalFailedUsers = @()
        $totalUsers = $batch.Count
        $currentUser = 1
       
        # 2. Fetch the specified migration batch
        Write-Log -Message "Retrieving migration batch: $BatchName..."
 
        # Use the SANITIZED batch name for file paths (not the original with colons)
        $basePath = Join-Path -Path $OutputPath -ChildPath $BatchName
        
 
        $batchStatusDescription = "Complete"
        $migrationTypeDescription = "Final"


        foreach ($user in $batch) {
            $userPrincipalName = $user."S-UserPrincipalName"
            if ($userPrincipalName  -match '^\d{6}@nttdata\.com$')
            {
            Write-Log -Message "Processing user ${currentUser} of ${totalUsers}: ${userPrincipalName}" -ForegroundColor Gray
            $currentUser++
            
            # Get migration status for this specific user
            $migrationState = Get-UserMigrationStatus -SourceUserPrincipalName $user."S-UserPrincipalName"
            
            if ($migrationState) {
                # Combine input data with migration status
                $userRecord = [PSCustomObject]@{
                    "User"                      = "User"
                    "SourceTenantID"              = "65e4e06f-f263-4c1f-becb-90deb8c2d9ff"
                    "S-UserPrincipalName"       = $user."S-UserPrincipalName"
                    "T-UserPrincipalName"       = $user."T-UserPrincipalName"
                    "S-EmailAddress"            = $user."S-mail"
                    "UserType"                  = "RegularUser"
                    "DestinationDataLocation"   = "XTENANT"
                    "ErrorMessage"              = $migrationState.ErrorMessage
                    "FinishedDate"              = $migrationState.FinishedDate
                    "IsContentMoved"            = $migrationState.IsContentMoved
                    "MoveDirection"             = $migrationState.MoveDirection
                    "MoveJobId"                 = $migrationState.MoveJobId
                    "MoveJobPhase"              = $migrationState.MoveJobPhase
                    "MoveJobType"               = $migrationState.MoveJobType
                    "MigrationState"            = $migrationState.MoveState
                    "Option"                    = $migrationState.Option
                    "PreferredMoveBeginDate"    = $migrationState.PreferredMoveBeginDate
                    "PreferredMoveEndDate"      = $migrationState.PreferredMoveEndDate
                    "SiteId"                    = $migrationState.SiteId
                    "SourceDataLocation"        = $migrationState.SourceDataLocation
                    "SourceSiteUrl"             = $migrationState.SourceSiteUrl
                    "StartedDate"               = $migrationState.StartedDate
                    "StatusRetrieved"           = $migrationState.StatusRetrieved
                    "TargetSiteUrl"             = $migrationState.TargetSiteUrl
                    "TimeStamp"                 = $migrationState.TimeStamp
                    "TriggeredBy"               = $migrationState.TriggeredBy
                }
               
                $results += $userRecord
                Write-Log -Message "  Migration State: $($migrationState.MoveState)" -ForegroundColor Green
            }
            else {
            Write-Log -Message "  No migration state found for this user" -ForegroundColor Yellow
            # Add user with no migration data found - ensure all properties exist

            $Upnsource = $user."S-UserPrincipalName"
            $Upntarget = $user."T-UserPrincipalName"
            Write-Host "Checkking for source onedrive for $Upnsource ..."
 
            # Query cached site array instead of calling SPO again
            $sourcesite = $allSourcePersonalSites | Where-Object { $_.Owner -eq $Upnsource }

            $targetsite = $alltargetPersonalSites | Where-Object { $_.Owner -eq $Upntarget }
 
            if (-not $targetsite) {
                # OneDrive NOT provisioned
                    $TargetOneDriveExists = $false
            }else{
            # If OneDrive exists
                    $TargetOneDriveExists = $true
            }
            
            if (-not $sourcesite -and -not $TargetOneDriveExists) {   
                $failedstate = "NoOneDrive"
            }elseif(-not $sourcesite -and $TargetOneDriveExists){
                $failedstate = "Success"
            
            }else{
                $failedstate = "Failed"
            }

                $userrecord = [PSCustomObject]@{
                    "User"                      = "User"
                    "SourceTenantID"              = "65e4e06f-f263-4c1f-becb-90deb8c2d9ff"
                    "S-UserPrincipalName"       = $user."S-UserPrincipalName"
                    "T-UserPrincipalName"       = $user."T-UserPrincipalName"
                    "S-EmailAddress"            = $user."S-mail"
                    "UserType"                  = "RegularUser"
                    "DestinationDataLocation"   = "XTENANT"
                    "ErrorMessage"              = "Error"
                    "FinishedDate"              = "Error"
                    "IsContentMoved"            = "Error"
                    "MoveDirection"             = "Error"
                    "MoveJobId"                 = "Error"
                    "MoveJobPhase"              = "Error"
                    "MoveJobType"               = "Error"
                    "MigrationState"            = $failedstate
                    "Option"                    = "Error"
                    "PreferredMoveBeginDate"    = "Error"
                    "PreferredMoveEndDate"      = "Error"
                    "SiteId"                    = "Error"
                    "SourceDataLocation"        = "Error"
                    "SourceSiteUrl"             = "Error"
                    "StartedDate"               = "Error"
                    "StatusRetrieved"           = "Error"
                    "TargetSiteUrl"             = "Error"
                    "TimeStamp"                 = "Error"
                    "TriggeredBy"               = "Error"
                }

            
            Write-Log -Message "  Migration State: $($migrationState.MoveState)" -ForegroundColor Red
            $results += $userRecord

            if ($failedstate -eq "Failed"){
                $globalFailedUsers += $userRecord
            }

        }
        }
        }
        # Create directory structure -and export results
        if ($results.Count -gt 0) {
                $FileNameParts = $BatchName -split '-'
                write-host $BatchName
            #$Party = $FileNameParts[0]
            $Batchname2 = $FileNameParts[3]
            $SubBatchname = $FileNameParts[4]
            $Regionname = $FileNameParts[5]
            $Removename = $FileNameParts[6]
            $inputFileDirectory = Split-Path $basePath -Parent
            $monitoringLogsDir = Join-Path $inputFileDirectory "Monitoring_logs_spo"
            $exportSubDir =  $OutputPath 
            $outputFile = Join-Path $OutputPath "${BatchName}"
            
            # Create directories if they don't exist
            if (-not (Test-Path $monitoringLogsDir)) {
                New-Item -ItemType Directory -Path $monitoringLogsDir -Force | Out-Null
            }
            if (-not (Test-Path $exportSubDir)) {
                New-Item -ItemType Directory -Path $exportSubDir -Force | Out-Null
            }
            
            # Export results
            If ($Regionname) {
                $ReportFile = "$OutputPath\$(Get-Date -Format 'yyyyMMdd')-ODB-1ST-$Batchname2-$subbatchname-$regionname.csv"
                $statusCsvPath = "$OutputPath\$(Get-Date -Format 'yyyyMMdd')-ODB-1ST-$Batchname2-$subbatchname-$regionname-ODBFIX.csv"
            }
            else {
                $ReportFile = "$OutputPath\$(Get-Date -Format 'yyyyMMdd')-ODB-1ST-$Batchname2-$subbatchname.csv"
                $statusCsvPath = "$OutputPath\$(Get-Date -Format 'yyyyMMdd')-ODB-1ST-$Batchname2-$subbatchname-ODBFIX.csv"
            }

            If ($results) {
                $results | Export-Csv -Path $ReportFile -NoTypeInformation -Encoding UTF8 
                Write-Log -Message "=== Results Summary ===" -ForegroundColor Green
                Write-Log -Message "Processed users: $($results.Count)" -ForegroundColor White
                Write-Log -Message "Output file: $ReportFile" -ForegroundColor White
            }
            
            # Use safe grouping function instead of Group-Object to avoid null reference errors
            $migrationSummary = Safe-GroupByProperty -InputObjects $results -PropertyName "MoveState" -DefaultValue "Unknown"

            # Export error-specific reports - use sanitized filename
            If ($globalFailedUsers) {
                    $globalFailedUsers | Export-Csv -Path $statusCsvPath -NoTypeInformation -Encoding UTF8
                    Write-Log -Message ("Exported {0} users with status '{1}' to {2}" -f $globalFailedUsers.Count, $status, $statusCsvPath)
                }
            
            
            Write-Log -Message "`nMigration Status Summary:" -ForegroundColor Yellow
            foreach ($state in ($migrationSummary.GetEnumerator() | Sort-Object Value -Descending)) {
                Write-Log -Message "  $($state.Name): $($state.Value) users" -ForegroundColor Cyan
            }
            
            # Additional summary for IsContentMoved property
            $contentMovedSummary = Safe-GroupByProperty -InputObjects $results -PropertyName "IsContentMoved" -DefaultValue "Unknown"
            Write-Log -Message "`nContent Moved Summary:" -ForegroundColor Yellow
            foreach ($status in ($contentMovedSummary.GetEnumerator() | Sort-Object Value -Descending)) {
                Write-Log -Message "  $($status.Name): $($status.Value) users" -ForegroundColor Cyan
            }

        }
        else {
            Write-Warning "No migration data was retrieved for any users."
        }
}
    

# Clean up connection
try {
    Disconnect-SPOService -ErrorAction SilentlyContinue
    Write-Log -Message "Disconnected from SharePoint Online" -ForegroundColor Gray
} catch {}

Write-Log -Message ""
Write-Log -Message "Script completed." -ForegroundColor Gray


