# =====================================================================================
# T-0 ADAPTED COPY of '2.exocutover.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -InputFolder (InProgress report folder), -OutputFolder, -Files, -SourceAdminUPN/-TargetAdminUPN (defaults = original values).
# =====================================================================================
<#
.SYNOPSIS
    Monitors mailbox migration status for a specified batch.
 
.DESCRIPTION
    Connects to Exchange Online in the target tenant.
    For the specified batch, it generates a detailed report of all users.
    Creates consolidated reports for Failed, Synced, and Completed users.
    All actions and errors are logged in a single UTC log file.
    Runs once and sends email report via Outlook.
 
.AUTHOR
    Brian Cook
    Dan Buckley
 
.REVIEWER
    
 
.LASTUPDATED
    2026-01-15
 
.VERSION
    3.0
 
.DEPENDENCIES
    PowerShell 7+, ExchangeOnlineManagement module
#>
param(
    [string]$InputFolder,
    [string]$OutputFolder,
    [string[]]$Files,
    [string]$SourceAdminUPN,
    [string]$TargetAdminUPN
)

 
# -------------------- Initial Logging Setup --------------------
# Init log file early so we can capture all activity
$UtcNow = Get-Date -AsUTC -Format "yyyy-MM-dd HH:mm:ss"
$version = 3.0
 
 
 
# -------------------- Status Categories --------------------
$StatusCategories = @("Synced", "Completed", "CompletedWithWarning", "Failed", "InProgress", "Queued", "Syncing", "CompletedWithErrors", "Completing", "Corrupted", "IncrementalSyncing", "Removing", "Starting", "Stopped", "Stopping", "SyncedwithErrors", "Waiting")
 
# -------------------- Global Collections --------------------
$globalFailedUsers = @()
 
# -------------------- Configuration --------------------
$TargetAdminUPN = if ($TargetAdminUPN) { $TargetAdminUPN } else { "20489210.adm@adm.global.nttdata.com" }
$SourceAdminUPN = if ($SourceAdminUPN) { $SourceAdminUPN } else { "20489210.adm@NTTDataGroup.onmicrosoft.com" }
$SourceTenant = "nttdatagroup.onmicrosoft.com"
$TargetTenant = "nttdata.onmicrosoft.com"
 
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
$LogFile = "$OutputPath\EXO-exocutover-Log_$(Get-Date -AsUTC -Format 'yyyyMMdd_HHmmss')_UTC.log"
function Write-Log {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -AsUTC -Format "yyyy-MM-dd HH:mm:ss"
    $line = "$timestamp UTC [$Level] $Message"
    try {
        Add-Content -Path $LogFile -Value $line -ErrorAction Stop
    } catch {
        # Fallback to console only if file logging fails
        Write-Host "LOG FILE ERROR: Could not write to log file. Continuing with console output only." -ForegroundColor Red
    }
    Write-Host $line
}
 
# Start logging immediately
Write-Log -Message "==== EXO Source Stats Starting ===="
Write-Log -Message "Script version: $version"   
Write-Log -Message "Current UTC time: $(Get-Date -AsUTC -Format 'yyyy-MM-dd HH:mm:ss')"
Write-Log -Message "Batch name: $BatchName"
Write-Log -Message "Output folder: $SavePath"
 
# -------------------- Module Check --------------------
Write-Log -Message "Checking for ExchangeOnlineManagement module..."
try {
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-Log -Message "ExchangeOnlineManagement module not found. Please install it first." -Level "ERROR"
        exit 1
    }
    Write-Log -Message "ExchangeOnlineManagement module is available."
} catch {
    $errorMessage = $_.Exception.Message
    Write-Log -Message ("Failed to check for ExchangeOnlineManagement module: {0}" -f $errorMessage) -Level "ERROR"
    exit 1
}
 
# -------------------- Helper Functions --------------------
function Convert-BytesToGB {
    param([string]$BytesString)
    if ($BytesString -match '\((\d+) bytes\)') {
        $bytes = [double]$matches[1]
        return [math]::Round($bytes / 1GB, 2)
    }
    # Handle case where BytesTransferred is already in GB format (e.g., "2.003 GB")
    elseif ($BytesString -match '(\d+\.\d+)\s+GB') {
        return [math]::Round([double]$matches[1], 2)
    }
    return 0
}
 
function Convert-PercentToNumber {
    param([string]$PercentString)
    if ($PercentString -match '(\d+)%') {
        return [int]$matches[1]
    }
    return 0
}
 
function Remove-GlobalFromUPN {
    param([string]$UserPrincipalName)
    return $UserPrincipalName -replace '@global\.', '@'
}
 
function Get-BatchStatusDescription {
    param([int]$Status)
    $statusMap = @{
        1 = 'Created'
        2 = 'Syncing'
        3 = 'Completed'
        4 = 'CompletedWithWarnings'
        5 = 'Failed'
        6 = 'Stopped'
        7 = 'Stopping'
        8 = 'Removing'
        9 = 'Removed'
        10 = 'Starting'
        11 = 'SyncedWithErrors'
        12 = 'Corrupted'
        13 = 'CompletedWithErrors'
        16 = 'IncrementalSyncing'
    }
    return $statusMap[[string]$Status]
}
 
function Get-MigrationTypeDescription {
    param([int]$MigrationType)
    $typeMap = @{
        1 = 'LocalMove'
        2 = 'CrossTenant'
        3 = 'RemoteMove'
        4 = 'RemoteMoveToCloud'
        5 = 'RemoteMoveFromCloud'
        16 = 'CrossTenant'
    }
    return $typeMap[[string]$MigrationType]
}
 
function Get-MigrationStatusDescription {
    param([string]$Status)
    if ($Status -eq "Synced") {
        return "Success"
    }
    return $Status
}
 
function Get-BulkMailboxStatistics {
    param(
        [array]$EmailAddresses
    )
   
    $mailboxStats = @{}
    $batchSize = 20  # Smaller batch size for Get-MailboxStatistics
   
    for ($i = 0; $i -lt $EmailAddresses.Count; $i += $batchSize) {
        $currentBatch = [math]::Ceiling($i / $batchSize) + 1
        $totalBatches = [math]::Ceiling($EmailAddresses.Count / $batchSize)
        $batchAddresses = $EmailAddresses[$i..($i + $batchSize - 1)] | Where-Object { $_ -ne $null }
       
        Write-Log -Message ("Processing mailbox statistics batch {0} of {1}" -f $currentBatch, $totalBatches)
       
        foreach ($address in $batchAddresses) {
            try {
                $stat = Get-MailboxStatistics -Identity $address -ErrorAction Stop
               
                $mailboxStats[$address] = @{
                    targetmailboxsize = if ($stat.TotalItemSize) { $stat.TotalItemSize.ToString() } else { "N/A" }
                    Targetdeleteditemsize = if ($stat.TotalDeletedItemSize) { $stat.TotalDeletedItemSize.ToString() } else { "N/A" }
                    TargetItemcount = if ($stat.ItemCount) { $stat.ItemCount } else { "N/A" }
                    TargetDeleteditemcount = if ($stat.DeletedItemCount) { $stat.DeletedItemCount } else { "N/A" }
                }
               
                Write-Log -Message ("Successfully retrieved statistics for {0}" -f $address)
            } catch {
                Write-Log -Message ("Failed to get mailbox statistics for {0}: {1}" -f $address, $_.Exception.Message) -Level "WARN"
                $mailboxStats[$address] = @{
                    TargetMailboxSize = "Error"
                    Targetdeleteditemsize = "Error"
                    TargetItemcount = "Error"
                    TargetDeleteditemcount = "Error"
                }
            }
           
            # Small delay to avoid throttling
            Start-Sleep -Milliseconds 100
        }
    }
       
    return $mailboxStats
}
 
# -------------------- Main Execution --------------------
$scriptStartTime = Get-Date
 

 
 
    Write-Log -Message "==== Starting Target Stats run at $($scriptStartTime.ToString('yyyy-MM-dd HH:mm:ss')) ===="
 
    # Clear global collections
    $globalFailedUsers = @()
 
 
    # Get all CSV files in the folder
    Write-Log -Message "==== Getting List of Files at $($scriptStartTime.ToString('yyyy-MM-dd HH:mm:ss')) ===="
    $csvFiles = Get-ChildItem -Path $folderPath -Filter *.csv -File

# Prompt user to select which files they want to run the script against
# (T-0: skipped when -InputFolder is passed; -Files limits the run to those file names)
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

    # Show the form and get the result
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

        Write-Log -Message "Selected $($csvfiles.Count) file(s):"
        $csvfiles | ForEach-Object { Write-Log -Message "  - $($_.Name)" }
    } else {
        Write-Log -Message "Selection cancelled."
    }

    # Clean up
    $form.Dispose()
}
 
    # Loop through each file and extract its header
     Write-Log -Message "==== Starting Processing CSVs $($scriptStartTime.ToString('yyyy-MM-dd HH:mm:ss')) ===="
    foreach ($file in $csvFiles) {
        $filePath = $file.FullName
        $BatchName = $file.baseName
         Write-Log -Message "==== Processing $batchname $($scriptStartTime.ToString('yyyy-MM-dd HH:mm:ss')) ===="
        try {
            $batch = import-csv -Path $filePath
        }
        catch{
            exit 1
        }
 
 
        # Set output folder
        #$SavePath = Join-Path -Path $OutputPath -ChildPath "${BatchName}_${currentDate}_MonitoringLogs"
 
        #if (-not (Test-Path -Path $SavePath)) {
        #    New-Item -Path $SavePath -ItemType Directory -Force | Out-Null
        #}
 
       
    # 2. Fetch the specified migration batch
        Write-Log -Message "Retrieving migration batch: $BatchName..."
 
        # Use the SANITIZED batch name for file paths (not the original with colons)
        $basePath = Join-Path -Path $OutputPath -ChildPath "$BatchName.csv"
 
 
        $reportData = @()
        $statusReports = @{}
        $statusReports["Failed"] = @() 
        $totalUsers = $batch.Count
        $currentUser = 0

            # 5. Connect to Target Tenant for Target mailbox statistics
    Write-Log -Message "Connecting to Target Exchange Online $TargetTenant with $TargetAdminUPN..."
    try {
        Connect-ExchangeOnline -UserPrincipalName $TargetAdminUPN -ShowBanner:$false
        Write-Log -Message "Successfully connected to Target Exchange Online $TargetTenant with $TargetAdminUPN."
    } catch {
        $errorMessage = $_.Exception.Message
        Write-Log -Message ("Failed to connect to Target Exchange Online: {0}" -f $errorMessage) -Level "ERROR"
        # Continue without Target data
    }
 
        # Collect all target email addresses for bulk processing later
        $targetEmailAddresses = @()
        Write-Log -Message "Getting target mailbox statistics in bulk using Get-MailboxStatistics..."
        $targetgroupedemails = $batch."T-PrimarySMTP"
        $targetEmailAddresses = $targetgroupedemails
        $targetMailboxStats = Get-BulkMailboxStatistics -EmailAddresses $targetEmailAddresses


       
foreach ($user in $batch) {
            $currentUser++
            $targetEmail = $user."T-PrimarySMTP"

            if ($targetEmail -match '^[A-Za-z0-9._%+-]+@global\.nttdata\.com$')
            {
            # Progress bar with user countdown
            $progressParams = @{
                Activity        = "Processing Migration Users"
                Status          = "User $currentUser of $totalUsers - Current: $targetEmail"
                PercentComplete = ($currentUser / $totalUsers) * 100
                CurrentOperation = "Retrieving migration statistics..."
            }
            Write-Progress @progressParams
            
            write-log -message ("Processing user: $targetEmail")
                    # 6. Get source mailbox statistics in bulk using Get-MailboxStatistics
 
 
            # 7. Update report data with source mailbox statistics
            Write-Log -Message "Updating report with Target mailbox statistics..."

                if ($TargetMailboxStats.ContainsKey($TargetEmail)) {
                    $stats = $TargetMailboxStats[$TargetEmail]
                        $migrationstate=$true
                }
                else{
                    $stats.TargetMailboxSize = "Not Found"
                    $stats.Targetdeleteditemsize = "Not Found"
                    $stats.TargetItemcount = "Not Found"
                    $stats.TargetDeleteditemcount  = "Not Found"
                    $migrationstate=$false
                }
            

            Write-Log -Message "Updating report with migration statistics..."
            try {
                # Update progress for migration stats retrieval
                Write-Progress @progressParams -CurrentOperation "Getting migration statistics for $targetEmail..."
                
                $migstats = Get-MigrationUserStatistics -Identity $targetEmail -ErrorAction Stop
                if ($migrationstate){
                $userStatus = $migstats.Status.ToString()
               
                # Extract numeric values from string formats
                $percentComplete = Convert-PercentToNumber $migstats.PercentageComplete
                }else{
                    $userStatus = "Failed"
                }
                # Get actual percent complete from move request statistics
                Write-Progress @progressParams -CurrentOperation "Getting move request statistics..."
                $moveStats = Get-MoveRequestStatistics -Identity $targetEmail -ErrorAction SilentlyContinue
                if ($moveStats -and $null -ne $moveStats.PercentComplete) {
                    $percentComplete = $moveStats.PercentComplete
                }

                if ($userstatus="Completed"){
                    $userstatus="Success"
                }
 
                Write-Progress @progressParams -CurrentOperation "Building user record..."
                  
               
                # Create initial user record with correct column names (quoted property names with hyphens)
                $userRecord = [PSCustomObject]@{
                    "BatchName"               = $BatchName
                    "BatchSubmitter"          = $TargetAdminUPN
                    "S-UserPrincipalName"     = $user."S-UserPrincipalName"
                    "T-UserPrincipalName"     = $user."T-UserPrincipalName"
                    "Createdtime"             = $migstats.CreatedTime
                    "CompletionTime"          = $migstats.LastUpdatedTime
                    MigrationState            = $userStatus
                    PercentComplete           = $percentComplete
                    "BytesTransferred"        = ($migstats.BytesTransferred  -replace ',', '')
                    BadItemLimit              = $migstats.BadItemLimit
                    SkippedItems              = $migstats.SkippedItems
                    LargeItemLimit            = $migstats.LargeItemLimit
                    LastSyncTime              = $migstats.LastSuccessfulSyncTime
                    SuspendedTime             = $migstats.SuspendedTime
                    ErrorSummary              = $migstats.ErrorSummary
                    ErrorTime                 = $migstats.ErrorTime
                    Error                     = $migstats.Error
                    ErrorCode                 = $migstats.ErrorCode
                    ErrorType                 = $migstats.ErrorType
                    TotalQueuedDuration       = $migstats.TotalQueuedDuration
                    TotalInProgressDuration   = $migstats.TotalInProgressDuration
                    TotalSyncedDuration       = $migstats.TotalSyncedDuration
                    SyncedItemCount           = $migstats.SyncedItemCount
                    SourceMailboxSize         = ($user.SourceMailboxSize -replace ',', '')
                    Sourcedeleteditemsize     = ($user.Sourcedeleteditemsize -replace ',', '')
                    SourceItemcount           = $user.SourceItemcount
                    SourceDeleteditemcount    = $user.SourceDeleteditemcount
                    TargetItemcount           = $stats.TargetItemCount
                    targetDeleteditemcount    = $stats.TargetDeletedItemCount
                    targetmailboxsize         = ($stats.targetmailboxsize -replace ',', '')
                    Targetdeleteditemsize     = ($stats.Targetdeleteditemsize -replace ',', '')
                }
               
                $reportData += $userRecord
                #$statusReports[$userStatus] += $userRecord
               
                                   } catch {
                $errorMessage = $_.Exception.Message
                Write-Log -Message ("Error retrieving stats for {0}: {1}" -f $user.Identity, $errorMessage) -Level "ERROR"
                
                Write-Progress @progressParams -CurrentOperation "Handling error for $targetEmail..."
                
                $errorRecord = [PSCustomObject]@{
                    "BatchName"               = $BatchName
                    "BatchSubmitter"          = $TargetAdminUPN
                    "S-UserPrincipalName"     = $user."S-UserPrincipalName"
                    "T-UserPrincipalName"     = $user."T-UserPrincipalName"
                    "Createdtime"             = $migstats.CreatedTime
                    "CompletionTime"          = $migstats.LastUpdatedTime
                    MigrationState            = "Failed"
                    PercentComplete           = 0
                    "BytesTransferred"        = "Error"
                    BadItemLimit              = ""
                    SkippedItems              = ""
                    LargeItemLimit            = ""
                    LastSyncTime              = ""
                    SuspendedTime             = ""
                    ErrorSummary              = ($errorMessage -replace ',', '')
                    ErrorTime                 = $UtcNow
                    Error                     = ($errorMessage -replace ',', '')
                    ErrorCode                 = ""
                    ErrorType                 = "StatisticsError"
                    TotalQueuedDuration       = ""
                    TotalInProgressDuration   = ""
                    TotalSyncedDuration       = ""
                    SyncedItemCount           = ""
                    SourceMailboxSize         = ($user.SourceMailboxSize -replace ',', '')
                    Sourcedeleteditemsize     = ($user.Sourcedeleteditemsize -replace ',', '')
                    SourceItemcount           = $user.SourceItemcount
                    SourceDeleteditemcount    = $user.SourceDeleteditemcount
                    TargetItemcount           = $stats.TargetItemCount
                    targetDeleteditemcount    = $stats.TargetDeletedItemCount
                    targetmailboxsize         = ($stats.targetmailboxsize -replace ',', '')
                    Targetdeleteditemsize     = ($stats.Targetdeleteditemsize -replace ',', '')
                }
                $reportData += $errorRecord
                $statusReports["Failed"] += $errorRecord
                $globalFailedUsers += $errorRecord
            }
        }
}
        
        # Clear the progress bar when done
        Write-Progress -Activity "Processing Migration Users" -Completed
    

        try {
            # Export complete report - use sanitized filename
            $completeCsvPath = "$basePath"
            $FileNameParts = $BatchName -split '-'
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
                $ReportFile = "$OutputPath\$(Get-Date -Format 'yyyyMMdd')-EXO-1ST-$Batchname2-$subbatchname-$regionname.csv"
            }
            else {
                $ReportFile = "$OutputPath\$(Get-Date -Format 'yyyyMMdd')-EXO-1ST-$Batchname2-$subbatchname.csv"
            }
            $reportData | Export-Csv -Path $ReportFile -NoTypeInformation -Encoding UTF8 -UseQuotes Never -ErrorAction Stop
            Write-Log -Message ("Successfully exported complete report: {0}" -f $ReportFile)
           
            # Export status-specific reports - use sanitized filename
            foreach ($status in $StatusCategories) {
                if ($statusReports[$status].Count -gt 0) {
                    $statusCsvPath = "$ReportFile`_$status"
                    $statusReports[$status] | Export-Csv -Path $statusCsvPath -NoTypeInformation -Encoding UTF8 -UseQuotes Never -ErrorAction Stop
                    Write-Log -Message ("Exported {0} users with status '{1}' to {2}" -f $statusReports[$status].Count, $status, $statusCsvPath)
                }
            }
           
            Write-Log -Message ("Total users processed in batch {0}: {1}" -f $user."S-Mail", $reportData.Count)
        } catch {
            $errorMessage = $_.Exception.Message
            Write-Log -Message ("Failed to export CSV for batch {0}: {1}" -f $user."S-Mail", $errorMessage) -Level "ERROR"
        }
    }
    
 
$scriptEndTime = Get-Date
$executionTime = $scriptEndTime - $scriptStartTime
Write-Log -Message "Script execution completed in $($executionTime.Hours)h $($executionTime.Minutes)m $($executionTime.Seconds)s"
Write-Log -Message "Log file location: $LogFile"
Write-Log -Message "Report files location: $OutputPath"
Write-Log -Message "==== EXO Source Stats Finished ===="
 