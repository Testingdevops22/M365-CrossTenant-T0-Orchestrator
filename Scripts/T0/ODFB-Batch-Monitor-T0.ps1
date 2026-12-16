# =====================================================================================
# T-0 ADAPTED COPY of 'ODFB-Batch-Monitor-Updated-Latest_1_1.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -InputFile, -BatchName, -EmailMode (Ask = original prompt, Display = open in Outlook, Send, None), URL parameters (defaults = original values).
# =====================================================================================
<#
.SYNOPSIS
    Monitors OneDrive Cross-Tenant Migration Users
.DESCRIPTION
    Connects to SharePoint Online using Modern Authentication and retrieves 
    migration status for users specified in an input CSV file
.REQUIREMENTS
    SharePoint Online Management Shell module
    Global Admin or SharePoint Admin permissions
.NOTES
    Uses Modern Authentication (Interactive Login)
    No credential caching - prompts for login each time
    Uses SPO Management Shell only (no Microsoft Graph)
    Includes Windows Explorer file picker for input file selection
    Uses Outlook COM Object for sending emails
#>
param(
    [string]$InputFile,
    [string]$BatchName,
    [ValidateSet('Ask','Display','Send','None')][string]$EmailMode = 'Ask',
    [string]$SourceTenantAdminUrl = "https://nttdatagroup-admin.sharepoint.com",
    [string]$PartnerCrossTenantHostUrl = "https://nttdata-my.sharepoint.com"
)

# -----------------------------------------
# Hardcoded configuration values
# -----------------------------------------
# Admin/host URLs come from the parameters above (defaults = original values)
$PartnerRole = "Target"

# Multiple recipients in To field
$EmailTo = @(
    "anchal11.tomar@global.ntt",
    "Anshul.Khare@global.ntt",
    "Shivm.Goel@global.ntt",
    "Julie.Kumari@global.ntt",
    "Juned11.Khan@global.ntt",
    "Poornima.Srivastava@global.ntt",
    "Himanshu11.Malik@global.ntt",
    "Gulab.Prasad@global.ntt",
    "Priyanshu.Upadhyay@global.ntt",
    "Bhairavi.JaiSingh@global.ntt"
)

# Multiple recipients in CC field
$EmailCC = @(
    "Hemant.Jha@global.ntt"
)

$EmailSubjectPrefix = "OneDrive Migration Monitor Results for Batch Name - "
$EmailBody = "Attached is the OneDrive migration monitor results file, for Batch Name - "

# -----------------------------------------
# Utility: Remove illegal characters from filenames only (do NOT use on full paths)
# -----------------------------------------
function Remove-IllegalFilenameCharacters {
    param(
        [string]$InputString
    )

    if ($null -eq $InputString) { return $InputString }

    # Trim whitespace
    $s = $InputString.Trim()

    # Remove Windows illegal filename chars and common problematic unicode like ellipsis
    # Also remove control characters. NOTE: do NOT remove backslashes or colons here because
    # this function is intended for filenames only.
    $s = $s -replace '[<>:"/\\|?*\u0000-\u001F\u2026]', ''

    # Additionally collapse multiple spaces to single space and trim again
    $s = ($s -replace '\s{2,}', ' ').Trim()

    return $s
}

# -----------------------------------------
# Function to open file dialog for selecting input CSV
# -----------------------------------------
function Get-FilePath {
    Add-Type -AssemblyName System.Windows.Forms
    $fileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $fileDialog.Title = "Select Input CSV File"
    $fileDialog.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
    $fileDialog.InitialDirectory = [Environment]::GetFolderPath('Desktop')
    $fileDialog.Multiselect = $false
    
    $result = $fileDialog.ShowDialog()
    
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        return $fileDialog.FileName
    } else {
        return $null
    }
}

# -----------------------------------------
# Function to connect to SharePoint Online using Modern Authentication
# -----------------------------------------
function Connect-SPOTenantModernAuth {
    param(
        [string]$AdminUrl = $SourceTenantAdminUrl
    )
    
    try {
        Write-Host "=== SharePoint Online Connection ===" -ForegroundColor Yellow
        Write-Host "Admin URL: $AdminUrl" -ForegroundColor Yellow
        Write-Host "Using Modern Authentication (Interactive Login)" -ForegroundColor Yellow
        Write-Host ""
        
        # Check if already connected, disconnect first to ensure fresh connection
        try { 
            Disconnect-SPOService -ErrorAction SilentlyContinue 
            Write-Host "Disconnected from any previous SPO sessions" -ForegroundColor Gray
        } catch {}
        
        # Connect to SharePoint Online using Modern Authentication
        Write-Host "Please sign in with your admin credentials in the popup window..." -ForegroundColor Cyan
        Connect-SPOService -Url $AdminUrl -ErrorAction Stop
        
        Write-Host "Successfully connected to SharePoint Online using Modern Authentication" -ForegroundColor Green
        return $true
    }
    catch {
        Write-Error "Failed to connect to SharePoint Online: $($_.Exception.Message)"
        Write-Warning "Please ensure you have the SharePoint Online Management Shell module installed:"
        Write-Warning "Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Force"
        return $false
    }
}

# -----------------------------------------
# Function to read input file
# -----------------------------------------
function Read-InputFile {
    param(
        [string]$FilePath
    )
    
    try {
        if (-not (Test-Path -LiteralPath $FilePath)) {
            throw "Input file not found: $FilePath"
        }
        
        $data = Import-Csv -Path $FilePath
        if (-not $data) {
            throw "Input file is empty or invalid format"
        }
        
        # Validate required columns based on your input format
        $requiredColumns = @("User", "Source Tenant ID", "SourceUserPrincipalName", "TargetUserPrincipalName", "Source Email Address", "UserType")
        $availableColumns = $data[0].PSObject.Properties.Name
        
        foreach ($column in $requiredColumns) {
            if (-not ($availableColumns -contains $column)) {
                throw "Input file is missing required column: $column"
            }
        }
        
        Write-Host "Successfully loaded $($data.Count) user(s) from input file" -ForegroundColor Green
        return $data
    }
    catch {
        Write-Error "Error reading input file: $($_.Exception.Message)"
        return $null
    }
}

# -----------------------------------------
# Function to get migration status for a specific user
# -----------------------------------------
function Get-UserMigrationStatus {
    param(
        [string]$SourceUserPrincipalName
    )
    
    try {
        Write-Host "Checking migration status for: $SourceUserPrincipalName" -ForegroundColor Cyan
        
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

# -----------------------------------------
# Safe function to group objects by property with null handling
# -----------------------------------------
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

# -----------------------------------------
# Function to send email with attachment using Outlook COM Object
# -----------------------------------------
function Send-EmailWithAttachment {
    param(
        [string]$AttachmentPath,
        [string]$BatchName
    )
    
    try {
        Write-Host "Preparing to send email using Outlook..." -ForegroundColor Cyan
        
        if (-not (Test-Path -LiteralPath $AttachmentPath)) {
            throw "Attachment file does not exist: $AttachmentPath"
        }

        # Create Outlook Application object
        $outlook = New-Object -ComObject Outlook.Application
        
        # Create a new mail item
        $mail = $outlook.CreateItem(0)  # 0 = olMailItem
        
        # Set email properties
        $mail.Subject = $EmailSubjectPrefix + "'${BatchName}'"
        $mail.Body = $EmailBody + "'${BatchName}'"
        
        # Add To recipients
        foreach ($recipient in $EmailTo) {
            $mail.Recipients.Add($recipient) | Out-Null
        }
        
        # Add CC recipients
        foreach ($recipient in $EmailCC) {
            $ccRecipient = $mail.Recipients.Add($recipient)
            $ccRecipient.Type = 2  # 2 = olCC
        }
        
        # Add attachment (use LiteralPath)
        $mail.Attachments.Add((Resolve-Path -LiteralPath $AttachmentPath).Path) | Out-Null
        
        # Resolve all recipients (validates email addresses)
        $mail.Recipients.ResolveAll() | Out-Null
        
        # Display the email for user to review and send
        Write-Host "Opening Outlook email for review. Please click 'Send' to send the email." -ForegroundColor Yellow
        if ($EmailMode -eq 'Send') { $mail.Send() } else { $mail.Display() }
        
        # Alternatively, to send automatically without review, uncomment the line below:
        # $mail.Send()
        
        Write-Host "Email prepared in Outlook. Please review and send." -ForegroundColor Green
        Write-Host "To recipients: $($EmailTo -join ', ')" -ForegroundColor Gray
        Write-Host "CC recipients: $($EmailCC -join ', ')" -ForegroundColor Gray
        Write-Host "Attachment: $AttachmentPath" -ForegroundColor Gray
        
        # Clean up COM objects
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($mail) | Out-Null
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
        
        return $true
    }
    catch {
        Write-Error "Failed to create email in Outlook: $($_.Exception.Message)"
        Write-Host ""
        Write-Host "TROUBLESHOOTING TIPS:" -ForegroundColor Red
        Write-Host "1. Ensure Outlook is installed and configured on this computer" -ForegroundColor Yellow
        Write-Host "2. Make sure you are logged into Outlook with appropriate permissions" -ForegroundColor Yellow
        Write-Host "3. Verify the attachment file path is accessible" -ForegroundColor Yellow
        Write-Host "4. Check if Outlook is running and accessible" -ForegroundColor Yellow
        
        # Force garbage collection to clean up COM objects
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        
        return $false
    }
}

# -----------------------------------------
# Main script execution
# -----------------------------------------
Write-Host "=== OneDrive Cross-Tenant Migration Monitor ===" -ForegroundColor Magenta
Write-Host "Using SPO Management Shell with Modern Authentication" -ForegroundColor Yellow
Write-Host "Using Outlook COM Object for email sending" -ForegroundColor Yellow
Write-Host ""

# Display configuration
Write-Host "Configuration:" -ForegroundColor Cyan
Write-Host "  Source Tenant Admin URL: $SourceTenantAdminUrl" -ForegroundColor White
Write-Host "  Partner Host URL: $PartnerCrossTenantHostUrl" -ForegroundColor White
Write-Host "  Partner Role: $PartnerRole" -ForegroundColor White
Write-Host "  Email To: $($EmailTo.Count) recipients" -ForegroundColor White
Write-Host "  Email CC: $($EmailCC.Count) recipients" -ForegroundColor White
Write-Host ""

# Prompt for input file using Windows Explorer dialog
Write-Host "Please select your input CSV file..." -ForegroundColor Cyan
$inputFile = if ($InputFile) { $InputFile } else { Get-FilePath }

if (-not $inputFile) {
    Write-Host "No file selected. Exiting script." -ForegroundColor Red
    Write-Host "Press any key to exit..."
    try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { Read-Host "Press Enter to exit" }
    exit
}

Write-Host "Selected file: $inputFile" -ForegroundColor Green

# Prompt for EXO batch name
Write-Host ""
$EXOBatchName = if ($BatchName) { $BatchName } else { Read-Host "Please enter the EXO Batch Name (e.g., Batch001)" }
if ([string]::IsNullOrEmpty($EXOBatchName)) {
    Write-Host "No batch name provided. Exiting script." -ForegroundColor Red
    try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { Read-Host "Press Enter to exit" }
    exit
}

# Clean and normalize the batch name to create safe filenames (filenames only)
$ExportFileName = "${EXOBatchName}_Spo"
$SafeExportFileName = Remove-IllegalFilenameCharacters -InputString $ExportFileName

Write-Host "Export file name: $SafeExportFileName" -ForegroundColor Green

# Read input file
$userData = Read-InputFile -FilePath $inputFile
if (-not $userData) {
    try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { Read-Host "Press Enter to exit" }
    exit
}

# Connect to SharePoint Online using Modern Authentication
$connected = Connect-SPOTenantModernAuth
if (-not $connected) {
    try { $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown") } catch { Read-Host "Press Enter to exit" }
    exit
}

# Process each user
$results = @()
$totalUsers = $userData.Count
$currentUser = 1

foreach ($user in $userData) {
    $userPrincipalName = $user.SourceUserPrincipalName
    Write-Host "Processing user ${currentUser} of ${totalUsers}: ${userPrincipalName}" -ForegroundColor Gray
    $currentUser++
    
    # Get migration status for this specific user
    $migrationState = Get-UserMigrationStatus -SourceUserPrincipalName $user.SourceUserPrincipalName
    
    if ($migrationState) {
        # Combine input data with migration status
        $combinedResult = $user | Select-Object *
        
        # Add all properties from migration state to the result (excluding UserPrincipalName)
        $migrationProps = $migrationState | Get-Member -MemberType NoteProperty | Where-Object { $_.Name -ne "UserPrincipalName" } | Select-Object -ExpandProperty Name
        
        foreach ($prop in $migrationProps) {
            $propValue = $migrationState.$prop
            $combinedResult | Add-Member -MemberType NoteProperty -Name $prop -Value $propValue -Force
        }
        
        $results += $combinedResult
        Write-Host "  Migration State: $($migrationState.MoveState)" -ForegroundColor Green
    }
    else {
        Write-Host "  No migration state found for this user" -ForegroundColor Yellow
        # Add user with no migration data found - ensure all properties exist
        $combinedResult = $user | Select-Object *
        
        # Add default migration properties with empty values
        $defaultProperties = @{
            "DestinationDataLocation" = ""
            "ErrorMessage" = ""
            "FinishedDate" = ""
            "IsContentMoved" = ""
            "MoveDirection" = ""
            "MoveJobId" = ""
            "MoveJobPhase" = ""
            "MoveJobType" = ""
            "MoveState" = "No migration data found"
            "Option" = ""
            "PreferredMoveBeginDate" = ""
            "PreferredMoveEndDate" = ""
            "SiteId" = ""
            "SourceDataLocation" = ""
            "SourceSiteUrl" = ""
            "StartedDate" = ""
            "TargetSiteUrl" = ""
            "TimeStamp" = ""
            "TriggeredBy" = ""
            "StatusRetrieved" = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        }
        
        foreach ($prop in $defaultProperties.GetEnumerator()) {
            $combinedResult | Add-Member -MemberType NoteProperty -Name $prop.Name -Value $prop.Value -Force
        }
        
        $results += $combinedResult
    }
    
    # Add a small delay to avoid throttling
    Start-Sleep -Milliseconds 500
}

# Create directory structure and export results
if ($results.Count -gt 0) {
    $inputFileDirectory = Split-Path $inputFile -Parent
    if ([string]::IsNullOrEmpty($inputFileDirectory)) { $inputFileDirectory = [Environment]::GetFolderPath('Desktop') }

    $monitoringLogsDir = Join-Path $inputFileDirectory "Monitoring_logs_spo"
    
    # Use sanitized export subdir name (filename only)
    $exportSubDirName = $SafeExportFileName
    $exportSubDir = Join-Path $monitoringLogsDir $exportSubDirName

    # Build output file path (ensure .csv extension)
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $outputFile = Join-Path $exportSubDir ("{0}_{1}.csv" -f $SafeExportFileName, $timestamp)

    # Create directories if they don't exist (use -LiteralPath)
    if (-not (Test-Path -LiteralPath $monitoringLogsDir)) {
        New-Item -ItemType Directory -Path $monitoringLogsDir -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $exportSubDir)) {
        New-Item -ItemType Directory -Path $exportSubDir -Force | Out-Null
    }
    
    # Export results
    try {
        $results | Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8 -Force
    }
    catch {
        Write-Error "Failed to export CSV to path: $outputFile. Error: $($_.Exception.Message)"
        Write-Host "Attempting to export to fallback location on Desktop..."
        $desktopFallback = Join-Path ([Environment]::GetFolderPath('Desktop')) ("${SafeExportFileName}_{0}.csv" -f $timestamp)
        try {
            $results | Export-Csv -Path $desktopFallback -NoTypeInformation -Encoding UTF8 -Force
            Write-Host "Exported to fallback: $desktopFallback" -ForegroundColor Yellow
            $outputFile = $desktopFallback
        } catch {
            Write-Error "Failed fallback export as well. Please check file system permissions." 
        }
    }
    
    Write-Host ""
    Write-Host "=== Results Summary ===" -ForegroundColor Green
    Write-Host "Processed users: $($results.Count)" -ForegroundColor White
    Write-Host "Output file: $outputFile" -ForegroundColor White
    
    # Use safe grouping function instead of Group-Object to avoid null reference errors
    $migrationSummary = Safe-GroupByProperty -InputObjects $results -PropertyName "MoveState" -DefaultValue "Unknown"
    
    Write-Host "`nMigration Status Summary:" -ForegroundColor Yellow
    foreach ($state in ($migrationSummary.GetEnumerator() | Sort-Object Value -Descending)) {
        Write-Host "  $($state.Name): $($state.Value) users" -ForegroundColor Cyan
    }
    
    # Additional summary for IsContentMoved property
    $contentMovedSummary = Safe-GroupByProperty -InputObjects $results -PropertyName "IsContentMoved" -DefaultValue "Unknown"
    Write-Host "`nContent Moved Summary:" -ForegroundColor Yellow
    foreach ($status in ($contentMovedSummary.GetEnumerator() | Sort-Object Value -Descending)) {
        Write-Host "  $($status.Name): $($status.Value) users" -ForegroundColor Cyan
    }
    
    # Ask if user wants to send email
    Write-Host ""
    $sendEmail = switch ($EmailMode) { 'Ask' { Read-Host "Do you want to send the results via email? (Y/N)" } 'None' { 'N' } default { 'Y' } }
    if ($sendEmail -eq "Y" -or $sendEmail -eq "y") {
        # double-check output file exists before attempting to attach
        if (-not (Test-Path -LiteralPath $outputFile)) {
            Write-Warning "Attachment file not found: $outputFile";
            Write-Host "Please verify the file and send manually." -ForegroundColor Yellow
        } else {
            $emailSent = Send-EmailWithAttachment -AttachmentPath $outputFile -BatchName $SafeExportFileName
            if (-not $emailSent) {
                Write-Warning "Email was not sent. You can manually send the file from: $outputFile"
            }
        }
    }
    else {
        Write-Host "Email not sent. Results file saved at: $outputFile" -ForegroundColor Yellow
    }
}
else {
    Write-Warning "No migration data was retrieved for any users."
}

# Clean up connection
try {
    Disconnect-SPOService -ErrorAction SilentlyContinue
    Write-Host "Disconnected from SharePoint Online" -ForegroundColor Gray
} catch {}

Write-Host ""
Write-Host "Script completed." -ForegroundColor Gray
Write-Host "Monitoring completed for ODFB Batch Name $SafeExportFileName and File is saved at $outputFile. Emails (if any) were targeted to: $($EmailTo -join ', ')"
