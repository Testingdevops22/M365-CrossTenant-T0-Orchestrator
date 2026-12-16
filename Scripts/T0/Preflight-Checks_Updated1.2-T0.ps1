# =====================================================================================
# T-0 ADAPTED COPY of 'Preflight-Checks_Updated1.2.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -UserCSVPath, -BatchName, -OutputFolder (results go to <OutputFolder>\Logs\<batch>), admin UPN/tenant/group parameters (defaults = original values), -NoEmail.
# =====================================================================================
<#
=================================================================
CROSS-TENANT MAILBOX MIGRATION VALIDATION SCRIPT - v11.7.1
=================================================================
WHAT THIS SCRIPT DOES:

1. SOURCE TENANT PROCESSING:
   - Connects to source Exchange Online and Microsoft Graph
   - Retrieves mailbox details for all source users
   - Checks Microsoft 365 licenses via Graph API
   - Verifies membership in migration eligibility group
   - Gathers mailbox statistics and folder sizes
   - Validates litigation hold and in-place hold statuses
   - Captures Full Access and Send As permissions
   - Captures GrantSendOnBehalfTo permissions

2. TARGET TENANT PROCESSING:
   - Connects to target Exchange Online and Microsoft Graph
   - Retrieves mail user details for all target users
   - Checks Microsoft 365 licenses via Graph API
   - Validates mail user configurations
   - Gets target mail user PrimarySmtpAddress using Get-Recipient

3. VALIDATION CHECKS:
   - Matches Exchange GUIDs between source and target
   - Validates ExternalEmailAddress configuration
   - Checks X500/LegacyExchangeDN matching
   - Verifies license requirements
   - Ensures proper migration group membership

4. OUTPUT GENERATION:
   - Creates comprehensive CSV reports
   - Generates detailed log files
   - Produces mailbox statistics reports
   - Creates per-user folder statistics
   - Exports Full Access permissions
   - Exports Send As permissions
   - Exports SendOnBehalf permissions
   - Includes GrantSendOnBehalfTo in reports

5. ADDITIONAL FEATURES:
   - Prompt for input file selection
   - Dynamic log folder creation
   - Batch name prompt and subfolder creation
   - ZIP archive creation
   - Email notification with attachment
   - Generates Output file for Mailbox Preloading
   

=================================================================
.SYNOPSIS
    Validates cross-tenant mailbox migrations with proper ExternalEmailAddress checks
.VERSION
    11.7.1 - Fixed group membership check performance issues and improved error handling
    11.8 - Fixed Onedrive backup errors, optimized performance,added shared mailbox,room and Equipment mailbox exception,Updated column headers,Added validusers_Emailaddresses output file for further processing
.AUTHOR
    Brian Cook
.REVIEWER
    Ankit Shukla, Himangshu Malik
.DATE_CREATED
    15th June 2025
.DATE_MODIFIED
    5th January 2026
.COPYRIGHT
    Thomas Ren Associates Limited (All rights reserved)
#>

param(
    [string]$UserCSVPath,
    [string]$BatchName,
    [string]$OutputFolder,
    [string]$SourceAdminUPN = "Anchal11.Tomar@nttglobalnet.onmicrosoft.com",
    [string]$TargetAdminUPN = "20489210.adm@adm.global.nttdata.com",
    [string]$TargetTenantId = "48ced072-2493-4aac-bc0d-ab53a4da54d1",
    [string]$TargetGraphClientId = "bd9e473f-c0cf-465f-b6cb-4f9bac49825f",
    [string]$MigrationEligibleGroup = "NTTGN-1CollabM365MigrationScope01@nttglobalnet.onmicrosoft.com",
    [switch]$NoEmail
)
$t0CsvParam = $UserCSVPath; $t0BatchParam = $BatchName
#region Configuration
# Initialize config as empty, will be populated dynamically
$config = @{}

# Get script directory for relative paths
$scriptDirectory = Split-Path -Parent $MyInvocation.MyCommand.Definition

# Prompt for input file (T-0: skipped when -UserCSVPath is passed)
if ($t0CsvParam) { $config.UserCSVPath = $t0CsvParam; Write-Host "Input file (from orchestrator): $t0CsvParam" -ForegroundColor Green } else {
Add-Type -AssemblyName System.Windows.Forms
$fileDialog = New-Object System.Windows.Forms.OpenFileDialog
$fileDialog.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
$fileDialog.Title = "Select User CSV File"
$fileDialog.InitialDirectory = "$env:USERPROFILE\NTT DATA EMEAL\1Collab-DataGov-NTTDataNorthAmerica - Documents\Migration Factory - 365\Audit\Batch Userlists"

if ($fileDialog.ShowDialog() -eq 'OK') {
    $config.UserCSVPath = $fileDialog.FileName
    Write-Host "Selected file: $($config.UserCSVPath)" -ForegroundColor Green
} else {
    Write-Host "No file selected. Exiting script." -ForegroundColor Red
    exit 1
}
}

# Prompt for batch name (T-0: skipped when -BatchName is passed)
$batchName = if ($t0BatchParam) { $t0BatchParam } else { Read-Host "Enter EXO Batch Name" }
if ([string]::IsNullOrEmpty($batchName)) {
    Write-Host "Batch name cannot be empty. Exiting script." -ForegroundColor Red
    exit 1
}

# Get input file directory
$inputFileDirectory = Split-Path -Path $config.UserCSVPath -Parent
if ($OutputFolder) { $inputFileDirectory = $OutputFolder }

# Create Logs folder if it doesn't exist
$logsFolder = Join-Path -Path $inputFileDirectory -ChildPath "Logs"
if (-not (Test-Path -Path $logsFolder)) {
    New-Item -ItemType Directory -Path $logsFolder -Force | Out-Null
    Write-Host "Created Logs folder: $logsFolder" -ForegroundColor Green
}

# Create batch subfolder
$batchFolder = Join-Path -Path $logsFolder -ChildPath $batchName
if (-not (Test-Path -Path $batchFolder)) {
    New-Item -ItemType Directory -Path $batchFolder -Force | Out-Null
    Write-Host "Created batch folder: $batchFolder" -ForegroundColor Green
}

# Update config with dynamic paths
$config.CombinedResultsOutput = Join-Path -Path $batchFolder -ChildPath "CombinedResults.csv"
$config.ValidUsersOutput = Join-Path -Path $batchFolder -ChildPath "ValidUsers.csv"
$config.InvalidUsersOutput = Join-Path -Path $batchFolder -ChildPath "InvalidUsers.csv"
$config.LogOutput = Join-Path -Path $batchFolder -ChildPath "ValidationLog.txt"
$config.MailboxStatsOutput = Join-Path -Path $batchFolder -ChildPath "MailboxStats.csv"
$config.MailboxFolderStatsDir = Join-Path -Path $batchFolder -ChildPath "MailboxFolderStats"
$config.FullAccessPermissionsOutput = Join-Path -Path $batchFolder -ChildPath "FullAccessPermissions.csv"
$config.SendAsPermissionsOutput = Join-Path -Path $batchFolder -ChildPath "SendAsPermissions.csv"
$config.SendOnBehalfPermissionsOutput = Join-Path -Path $batchFolder -ChildPath "SendOnBehalfPermissions.csv"

# Other config settings
$config.SourceAdminUPN = $SourceAdminUPN
$config.TargetAdminUPN = $TargetAdminUPN
$config.TargetTenantId = $TargetTenantId
$config.TargetGraphScopes = "Directory.Read.All", "MailboxSettings.ReadWrite", "User.Read", "User.Read.All"
$config.MigrationEligibleGroup = $MigrationEligibleGroup
$config.BatchSize = 15
$config.ThrottleDelay = 200 # Milliseconds
#endregion

#region Helper Functions
function Write-Log {
    param (
        [string]$Message, 
        [string]$Level = "INFO",
        [bool]$WriteHost = $true
    )
    $timestamp = (Get-Date).ToUniversalTime().ToString("yyyy/MM/dd HH:mm:ss UTC")
    $logLine = "$timestamp [$Level] $Message"
    Add-Content -Path $config.LogOutput -Value $logLine -ErrorAction SilentlyContinue
    if ($WriteHost) {
        switch ($Level) {
            "ERROR" { Write-Host $logLine -ForegroundColor Red }
            "WARNING" { Write-Host $logLine -ForegroundColor Yellow }
            default { Write-Host $logLine }
        }
    }
}

function Write-ProgressInfo {
    param (
        [string]$Message,
        [string]$UserPrincipalName,
        [string]$Step,
        [string]$TenantType = ""
    )
    $displayMessage = if ($TenantType) {
        "[$TenantType] $Step for $UserPrincipalName : $Message"
    } else {
        "$Step for $UserPrincipalName : $Message"
    }
    Write-Log -Message $displayMessage -Level "INFO" -WriteHost $true
}

function Get-BulkGroupMembershipCheck {
    param (
        [string[]]$UserPrincipalNames,
        [string]$GroupEmail,
        [string]$TenantType
    )
    
    Write-Log -Message "Starting bulk group membership check for $($UserPrincipalNames.Count) users" -Level "INFO" -WriteHost $true
    
    $results = @{}
    
    try {
        # Get all group members in one call with Unlimited result size
        Write-ProgressInfo -Message "Retrieving all group members" -UserPrincipalName "Bulk Processing" -Step "Group Check" -TenantType $TenantType
        
        $allMembers = Get-DistributionGroupMember -Identity $GroupEmail -ResultSize Unlimited -ErrorAction Stop
        
        Write-Log -Message "Retrieved $($allMembers.Count) group members" -Level "INFO" -WriteHost $true
        
        # Create lookup table for faster membership checking
        $memberLookup = @{}
        foreach ($member in $allMembers) {
            if ($member.PrimarySmtpAddress) {
                $memberLookup[$member.PrimarySmtpAddress.ToLower()] = $true
            }
            if ($member.UserPrincipalName) {
                $memberLookup[$member.UserPrincipalName.ToLower()] = $true
            }
            if ($member.WindowsLiveID) {
                $memberLookup[$member.WindowsLiveID.ToLower()] = $true
            }
        }
        
        # Check each user against the lookup table
        foreach ($upn in $UserPrincipalNames) {
            $normalizedUPN = $upn.ToLower()
            $isMember = $memberLookup.ContainsKey($normalizedUPN)
            
            $results[$upn] = [PSCustomObject]@{
                IsMember = $isMember
                Checked = $true
            }
            
            Write-ProgressInfo -Message "Group check result: $isMember" -UserPrincipalName $upn -Step "Group Check" -TenantType $TenantType
        }
        
    } catch {
        Write-Log -Message "Failed bulk group membership check: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        
        # Fall back to individual checks if bulk method fails
        foreach ($upn in $UserPrincipalNames) {
            $results[$upn] = Test-MigrationGroupMembership -UserPrincipalName $upn -GroupEmail $GroupEmail -TenantType $TenantType
        }
    }
    
    Write-Log -Message "Completed bulk group membership check" -Level "INFO" -WriteHost $true
    return $results
}

function Get-ExchangeRecipient {
    param (
        [string]$Identity, 
        [string]$Type, 
        [string]$TenantType
    )

    Write-ProgressInfo -Message "Starting retrieval" -UserPrincipalName $Identity -Step "Get $Type" -TenantType $TenantType
    
    try {
        if ($Type -eq "Mailbox") {
            $result = Get-Mailbox -Identity $Identity -ErrorAction Stop | 
                      Select-Object DisplayName, PrimarySmtpAddress, ExchangeGuid, RecipientTypeDetails,
                                    ExternalEmailAddress, TargetAddress, LitigationHoldEnabled, InPlaceHolds,
                                    LegacyExchangeDN, EmailAddresses, GrantSendOnBehalfTo
        } else {
            $result = Get-MailUser -Identity $Identity -ErrorAction Stop | 
                      Select-Object DisplayName, PrimarySmtpAddress, ExchangeGuid, RecipientTypeDetails,
                                    ExternalEmailAddress, TargetAddress, EmailAddresses
            $x500Addresses = @($result.EmailAddresses | Where-Object { $_ -like "X500:*" })
        }


        Write-ProgressInfo -Message "Successfully retrieved" -UserPrincipalName $Identity -Step "Get $Type" -TenantType $TenantType
        
        return [PSCustomObject]@{
            DisplayName          = $result.DisplayName
            PrimarySmtpAddress   = $result.PrimarySmtpAddress
            ExchangeGuid         = $result.ExchangeGuid
            RecipientTypeDetails = $result.RecipientTypeDetails
            ExternalEmailAddress = $result.ExternalEmailAddress
            TargetAddress        = $result.TargetAddress
            LitigationHold       = if ($result.LitigationHoldEnabled) { "Yes" } else { "No" }
            InPlaceHolds         = if ($null -ne $result.InPlaceHolds -and $result.InPlaceHolds.Count -gt 0) { 
                                    $result.InPlaceHolds -join ";" 
                                  } else { "None" }
            LegacyExchangeDN     = if ($Type -eq "Mailbox") { $result.LegacyExchangeDN } else { $null }
            X500Addresses       = if ($Type -eq "MailUser") { $x500Addresses -join ";" } else { $null }
            EmailAddresses      = $result.EmailAddresses -join ";"
            GrantSendOnBehalfTo = if ($Type -eq "Mailbox" -and $result.GrantSendOnBehalfTo) { 
                                    ($result.GrantSendOnBehalfTo | ForEach-Object { $_.PrimarySmtpAddress }) -join ";" 
                                 } else { "None" }
            Found               = $true
        }
    } catch {
        Write-ProgressInfo -Message "Failed to retrieve: $($_.Exception.Message)" -UserPrincipalName $Identity -Step "Get $Type" -TenantType $TenantType
        Write-Log -Message "Failed to get $Type $Identity : $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        return [PSCustomObject]@{
            DisplayName          = "Not Found"
            PrimarySmtpAddress   = "Not Found"
            ExchangeGuid         = "Not Found"
            RecipientTypeDetails = "Not Found"
            ExternalEmailAddress = "Not Found"
            TargetAddress        = "Not Found"
            LitigationHold       = "Not Found"
            InPlaceHolds         = "Not Found"
            LegacyExchangeDN     = "Not Found"
            X500Addresses       = "Not Found"
            EmailAddresses      = "Not Found"
            GrantSendOnBehalfTo = "Not Found"
            Found               = $false
        }
    }
}

function Get-TargetRecipientDetails {
    param (
        [string]$Identity,
        [string]$TenantType
    )
    
    Write-ProgressInfo -Message "Getting recipient details" -UserPrincipalName $Identity -Step "Get Recipient" -TenantType $TenantType
    
    try {
        $recipient = Get-Recipient -Identity $Identity -ErrorAction Stop | 
                     Select-Object PrimarySmtpAddress, RecipientTypeDetails
        
        Write-ProgressInfo -Message "Successfully retrieved recipient details" -UserPrincipalName $Identity -Step "Get Recipient" -TenantType $TenantType
        
        return [PSCustomObject]@{
            PrimarySmtpAddress = $recipient.PrimarySmtpAddress
            RecipientTypeDetails = $recipient.RecipientTypeDetails
            Found = $true
        }
    } catch {
        Write-ProgressInfo -Message "Failed to get recipient details: $($_.Exception.Message)" -UserPrincipalName $Identity -Step "Get Recipient" -TenantType $TenantType
        Write-Log -Message "Failed to get recipient details for $Identity : $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        return [PSCustomObject]@{
            PrimarySmtpAddress = "Not Found"
            RecipientTypeDetails = "Not Found"
            Found = $false
        }
    }
}

function Get-MailboxPermissions {
    param (
        [string[]]$UserPrincipalNames,
        [string]$TenantType
    )
    
    $fullAccessPermissions = @()
    $sendAsPermissions = @()
    $sendOnBehalfPermissions = @()
    
    Write-Log -Message "Starting mailbox permissions collection for $($UserPrincipalNames.Count) mailboxes" -Level "INFO" -WriteHost $true
    
    foreach ($upn in $UserPrincipalNames) {
        try {
            Write-ProgressInfo -Message "Collecting permissions" -UserPrincipalName $upn -Step "Permissions" -TenantType $TenantType
            
            # Get mailbox details
            $mailbox = Get-Mailbox -Identity $upn -ErrorAction Stop
            
            # Collect Full Access permissions
            $fullAccess = Get-MailboxPermission -Identity $upn -ErrorAction Stop | 
                         Where-Object { 
                             $_.AccessRights -like "*FullAccess*" -and 
                             -not $_.User.ToString().EndsWith("\SELF") -and
                             -not $_.IsInherited
                         }
            
            foreach ($permission in $fullAccess) {
                $delegate = Get-Recipient -Identity $permission.User -ErrorAction SilentlyContinue
                $fullAccessPermissions += [PSCustomObject]@{
                    MailboxPrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                    MailboxGuid = $mailbox.ExchangeGuid
                    MailboxDisplayName = $mailbox.DisplayName
                    DelegateDisplayName = if ($delegate) { $delegate.DisplayName } else { "Unknown" }
                    DelegatePrimarySmtpAddress = if ($delegate) { $delegate.PrimarySmtpAddress } else { $permission.User }
                    DelegateMailboxExchangeGuid = if ($delegate -and $delegate.ExchangeGuid) { $delegate.ExchangeGuid } else { "Unknown" }
                    AccessType = "FullAccess"
                }
            }
            
            # Collect Send As permissions
            $sendAs = Get-RecipientPermission -Identity $upn -ErrorAction Stop | 
                      Where-Object { 
                          $_.AccessRights -like "*SendAs*" -and 
                          -not $_.Trustee.EndsWith("\SELF")
                      }
            
            foreach ($permission in $sendAs) {
                $delegate = Get-Recipient -Identity $permission.Trustee -ErrorAction SilentlyContinue
                $sendAsPermissions += [PSCustomObject]@{
                    MailboxPrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                    MailboxGuid = $mailbox.ExchangeGuid
                    MailboxDisplayName = $mailbox.DisplayName
                    DelegateDisplayName = if ($delegate) { $delegate.DisplayName } else { "Unknown" }
                    DelegatePrimarySmtpAddress = if ($delegate) { $delegate.PrimarySmtpAddress } else { $permission.Trustee }
                    DelegateMailboxExchangeGuid = if ($delegate -and $delegate.ExchangeGuid) { $delegate.ExchangeGuid } else { "Unknown" }
                    AccessType = "SendAs"
                }
            }
            
            # Collect SendOnBehalf permissions
            if ($mailbox.GrantSendOnBehalfTo) {
                foreach ($delegate in $mailbox.GrantSendOnBehalfTo) {
                    $delegateInfo = Get-Recipient -Identity $delegate -ErrorAction SilentlyContinue
                    $sendOnBehalfPermissions += [PSCustomObject]@{
                        MailboxPrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                        MailboxGuid = $mailbox.ExchangeGuid
                        MailboxDisplayName = $mailbox.DisplayName
                        DelegateDisplayName = if ($delegateInfo) { $delegateInfo.DisplayName } else { "Unknown" }
                        DelegatePrimarySmtpAddress = if ($delegateInfo) { $delegateInfo.PrimarySmtpAddress } else { $delegate.ToString() }
                        DelegateMailboxExchangeGuid = if ($delegateInfo -and $delegateInfo.ExchangeGuid) { $delegateInfo.ExchangeGuid } else { "Unknown" }
                        AccessType = "SendOnBehalf"
                    }
                }
            }
            
            Write-ProgressInfo -Message "Collected $($fullAccess.Count) FullAccess, $($sendAs.Count) SendAs, and $($mailbox.GrantSendOnBehalfTo.Count) SendOnBehalf permissions" -UserPrincipalName $upn -Step "Permissions" -TenantType $TenantType
            
        } catch {
            Write-ProgressInfo -Message "Failed to collect permissions: $($_.Exception.Message)" -UserPrincipalName $upn -Step "Permissions" -TenantType $TenantType
            Write-Log -Message "Failed to get permissions for $upn : $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        }
    }
    
    Write-Log -Message "Completed mailbox permissions collection" -Level "INFO" -WriteHost $true
    
    return @{
        FullAccessPermissions = $fullAccessPermissions
        SendAsPermissions = $sendAsPermissions
        SendOnBehalfPermissions = $sendOnBehalfPermissions
    }
}

function Get-MailboxStatisticsData {
    param (
        [string]$UserPrincipalName,
        [string]$TenantType
    )
    
    Write-ProgressInfo -Message "Gathering mailbox statistics" -UserPrincipalName $UserPrincipalName -Step "Mailbox Stats" -TenantType $TenantType
    
    try {
        $stats = Get-EXOMailboxStatistics -Identity $UserPrincipalName -ErrorAction Stop | 
                 Select-Object TotalItemSize, TotalDeletedItemSize, DisplayName, MailboxGuid, DeletedItemCount, ItemCount
        
        Write-ProgressInfo -Message "Successfully gathered statistics" -UserPrincipalName $UserPrincipalName -Step "Mailbox Stats" -TenantType $TenantType
        
        return [PSCustomObject]@{
            TotalItemSize = $stats.TotalItemSize
            TotalDeletedItemSize = $stats.TotalDeletedItemSize
            DisplayName = $stats.DisplayName
            MailboxGuid = $stats.MailboxGuid
            DeletedItemCount = $stats.DeletedItemCount
            ItemCount = $stats.ItemCount
            Success = $true
        }
    } catch {
        Write-ProgressInfo -Message "Failed to gather statistics: $($_.Exception.Message)" -UserPrincipalName $UserPrincipalName -Step "Mailbox Stats" -TenantType $TenantType
        Write-Log -Message "Failed to get mailbox statistics for $UserPrincipalName : $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        return [PSCustomObject]@{
            TotalItemSize = "Error"
            TotalDeletedItemSize = "Error"
            DisplayName = "Error"
            MailboxGuid = "Error"
            DeletedItemCount = "Error"
            ItemCount = "Error"
            Success = $false
            Error = $_.Exception.Message
        }
    }
}

function Export-MailboxFolderStatistics {
    param (
        [string]$UserPrincipalName,
        [string]$DisplayName,
        [string]$OutputDir,
        [string]$TenantType
    )
    
    Write-ProgressInfo -Message "Exporting folder statistics" -UserPrincipalName $UserPrincipalName -Step "Folder Stats" -TenantType $TenantType
    
    try {
        $folderStats = Get-EXOMailboxFolderStatistics -Identity $UserPrincipalName -ErrorAction Stop | 
                       Select-Object Name, FolderSize, ItemsInFolder
        
        if (-not (Test-Path -Path $OutputDir)) {
            New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
        }
        
        $outputFile = Join-Path -Path $OutputDir -ChildPath "$($UserPrincipalName.Replace('@','_'))-FolderStats.csv"
        $folderStats | Export-Csv -Path $outputFile -NoTypeInformation -Force
        
        Write-ProgressInfo -Message "Successfully exported folder stats" -UserPrincipalName $UserPrincipalName -Step "Folder Stats" -TenantType $TenantType
        
        return [PSCustomObject]@{
            Success = $true
            FilePath = $outputFile
        }
    } catch {
        Write-ProgressInfo -Message "Failed to export folder stats: $($_.Exception.Message)" -UserPrincipalName $UserPrincipalName -Step "Folder Stats" -TenantType $TenantType
        Write-Log -Message "Failed to get mailbox folder statistics for $UserPrincipalName : $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        return [PSCustomObject]@{
            Success = $false
            Error = $_.Exception.Message
        }
    }
}

function Get-BulkLicenseInfo {
    param (
        [string[]]$UserPrincipalNames, 
        [string]$TenantType
    )

    $licenseInfo = @{}
    $batchCount = [math]::Ceiling($UserPrincipalNames.Count / $config.BatchSize)

    Write-Log -Message "Starting bulk license check via Microsoft Graph for $TenantType tenant" -Level "INFO" -WriteHost $true

    for ($i = 0; $i -lt $batchCount; $i++) {
        $currentBatch = $UserPrincipalNames | Select-Object -Skip ($i * $config.BatchSize) -First $config.BatchSize
        $filter = ($currentBatch | ForEach-Object { "userPrincipalName eq '$($_.Replace("'","''"))'" }) -join " or "
        
        try {
            Write-ProgressInfo -Message "Processing batch $($i+1) of $batchCount" -UserPrincipalName "Batch Processing" -Step "License Check" -TenantType $TenantType
            
            $users = Get-MgUser -Filter $filter -All -Property Id, UserPrincipalName -ErrorAction Stop
            $userIds = $users | Select-Object -ExpandProperty Id
            
            if ($userIds) {
                foreach ($userId in $userIds) {
                    try {
                        $user = $users | Where-Object { $_.Id -eq $userId }
                        $details = Get-MgUserLicenseDetail -UserId $userId -ErrorAction Stop
                        
                        $skus = $details.SkuPartNumber
                        $hasExchange = [bool]($details.ServicePlans | 
                            Where-Object { $_.ServicePlanName -match "EXCHANGE_S_ENTERPRISE" -and $_.ProvisioningStatus -eq "Success" })
                        $hascross = [bool]($details.ServicePlans |
                            Where-Object { $_.ServicePlanName -match "EXCHANGEONLINE_T2TMBXMOVE" -and $_.ProvisioningStatus -eq "Success" })
                        
                        $licenseInfo[$user.UserPrincipalName] = [PSCustomObject]@{
                            Licenses = if ($skus.Count -gt 0) { $skus -join ", " } else { "None" }
                            HasExchangeLicense = $hasExchange
                            HasCrosstenantLicense = $hascross
                        }
                    } catch {
                        Write-ProgressInfo -Message "License check failed: $($_.Exception.Message)" -UserPrincipalName $user.UserPrincipalName -Step "License Check" -TenantType $TenantType
                        Write-Log -Message "License check failed for $($user.UserPrincipalName) : $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
                        $licenseInfo[$user.UserPrincipalName] = [PSCustomObject]@{
                            Licenses = "Error"
                            HasExchangeLicense = $false
                            HasCrosstenantLicense = $false
                        }
                    }
                }
            }
            
            foreach ($upn in $currentBatch) {
                if (-not $licenseInfo.ContainsKey($upn)) {
                    $licenseInfo[$upn] = [PSCustomObject]@{
                        Licenses = "User not found"
                        HasExchangeLicense = $false
                        HasCrosstenantLicense = $false
                    }
                    Write-ProgressInfo -Message "User not found in tenant" -UserPrincipalName $upn -Step "License Check" -TenantType $TenantType
                    Write-Log -Message "User $upn not found in $TenantType tenant" -Level "WARNING" -WriteHost $true
                }
            }
            
            if ($i -lt $batchCount - 1) {
                Start-Sleep -Milliseconds $config.ThrottleDelay
            }
        } catch {
            Write-ProgressInfo -Message "Batch processing failed: $($_.Exception.Message)" -UserPrincipalName "Batch Processing" -Step "License Check" -TenantType $TenantType
            Write-Log -Message "Batch processing failed for $TenantType tenant (batch $($i+1)): $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
            foreach ($upn in $currentBatch) {
                $licenseInfo[$upn] = [PSCustomObject]@{
                    Licenses = "Error"
                    HasExchangeLicense = $false
                    HasCrosstenantLicense = $false
                }
            }
        }
    }
    
    Write-Log -Message "Completed bulk license check via Microsoft Graph for $TenantType tenant" -Level "INFO" -WriteHost $true
    return $licenseInfo
}

function Test-EmailInList {
    param (
        [string]$EmailToCheck,
        [string]$EmailList
    )
    
    if ([string]::IsNullOrEmpty($EmailToCheck) -or [string]::IsNullOrEmpty($EmailList)) {
        return $false
    }
    
    $cleanEmailToCheck = ($EmailToCheck -replace "^[^:]+:","").Trim().ToLower()
    $emailArray = $EmailList -split ";"
    
    foreach ($email in $emailArray) {
        $cleanEmail = ($email -replace "^[^:]+:","").Trim().ToLower()
        if ($cleanEmail -eq $cleanEmailToCheck) {
            return $true
        }
    }
    
    return $false
}

function Test-X500Match {
    param (
        [string]$LegacyExchangeDN,
        [string]$X500Addresses
    )
    
    if ($LegacyExchangeDN -eq "Not Found" -or $X500Addresses -eq "Not Found") {
        return $false
    }
    
    $expectedX500 = "X500:$LegacyExchangeDN"
    $x500Array = $X500Addresses -split ";"
    foreach ($address in $x500Array) {
        if ($address -eq $expectedX500) {
            return $true
        }
    }
    
    return $false
}

function Compress-BatchFolder {
    param (
        [string]$FolderPath,
        [string]$BatchName
    )
    
    try {
        $zipPath = Join-Path -Path (Split-Path -Path $FolderPath -Parent) -ChildPath "$BatchName.zip"
        
        if (Test-Path -Path $zipPath) {
            Remove-Item -Path $zipPath -Force
        }
        
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::CreateFromDirectory($FolderPath, $zipPath)
        
        Write-Log -Message "Created ZIP archive: $zipPath" -Level "INFO" -WriteHost $true
        return $zipPath
    } catch {
        Write-Log -Message "Failed to create ZIP archive: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        return $null
    }
}

function Send-EmailWithAttachment {
    param (
        [string]$AttachmentPath,
        [string]$BatchName
    )
    
    try {
        # Create Outlook application object
        $outlook = New-Object -ComObject Outlook.Application
        $mail = $outlook.CreateItem(0)
        
        # Set email properties
        $mail.To = "8218c000.DimensionData.onmicrosoft.com@emea.teams.ms"
        $mail.CC = "Himanshu11.Malik@global.ntt; Anchal11.Tomar@global.ntt"
        $mail.Subject = "Pre-Flight Checks for EXO Batch Name - $BatchName"
        $mail.Body = "PFA the Logs for Pre-Flight Checks for EXO Batch Name - $BatchName`n`nThanks `nMigration Factory Team"
        
        # Add attachment
        $mail.Attachments.Add($AttachmentPath) | Out-Null
        
        # Send email
        $mail.Send()
        
        Write-Log -Message "Email sent successfully with attachment: $AttachmentPath" -Level "INFO" -WriteHost $true
        return $true
    } catch {
        Write-Log -Message "Failed to send email: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        return $false
    } finally {
        # Clean up COM objects
        if ($mail) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($mail) | Out-Null }
        if ($outlook) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

#endregion

#region Main Execution
try {
    # Initialize
    Write-Log -Message "Script v11.7.1 started - Fixed group membership check performance issues" -Level "INFO" -WriteHost $true
    Write-Log -Message "Processing batch: $batchName" -Level "INFO" -WriteHost $true

    # Load user mappings
    try {
        $users = Import-Csv -Path $config.UserCSVPath
        Write-Log -Message "Loaded $($users.Count) user mappings" -Level "INFO" -WriteHost $true
    } catch {
        Write-Log -Message "Failed to load user CSV: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        exit 1
    }

    # Initialize collections
    $sourceData = @{}
    $targetData = @{}
    $mailboxStatsCollection = @()

    #region SOURCE TENANT PROCESSING
    Write-Log -Message "`nPROCESSING SOURCE TENANT - ALL OPERATIONS" -Level "INFO" -WriteHost $true

    try {
        # Clean up existing sessions
        Get-PSSession | Remove-PSSession -ErrorAction SilentlyContinue
        Disconnect-MgGraph -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2

        # Connect to Source Tenant
        Write-Log -Message "Connecting to Source Exchange Online" -Level "INFO" -WriteHost $true
        Connect-ExchangeOnline -UserPrincipalName $config.SourceAdminUPN -ShowBanner:$false -ErrorAction Stop | Out-Null
        
        Write-Log -Message "Connecting to Source Microsoft Graph" -Level "INFO" -WriteHost $true
        Connect-MgGraph -Scopes "User.Read.All","Directory.Read.All" -ErrorAction Stop | Out-Null

        # Get source UPNs
        $sourceUPNs = $users.'S-UserPrincipalName' | ForEach-Object { $_.Trim() }

        # 1. Bulk license check (Microsoft Graph)
        Write-Log -Message "Starting bulk license check for source users (Microsoft Graph)" -Level "INFO" -WriteHost $true
        $sourceLicenseInfo = Get-BulkLicenseInfo -UserPrincipalNames $sourceUPNs -TenantType "Source"
        Write-Log -Message "Completed source bulk license check (Microsoft Graph)" -Level "INFO" -WriteHost $true

        # 2. Bulk group membership check (NEW - more efficient)
        Write-Log -Message "Checking Migration Eligible Group membership using bulk method" -Level "INFO" -WriteHost $true
        $groupCheckResults = Get-BulkGroupMembershipCheck -UserPrincipalNames $sourceUPNs -GroupEmail $config.MigrationEligibleGroup -TenantType "Source"
        Write-Log -Message "Completed bulk group membership check" -Level "INFO" -WriteHost $true

        # 3. Mailbox processing and statistics
        Write-Log -Message "Processing source mailboxes and gathering statistics" -Level "INFO" -WriteHost $true
        foreach ($upn in $sourceUPNs) {
            # Get recipient details first
            $recipientDetails = Get-ExchangeRecipient -Identity $upn -Type "Mailbox" -TenantType "Source"
            $sourceData[$upn] = @{
                Details = $recipientDetails
                Licenses = $sourceLicenseInfo[$upn].Licenses
                HasExchangeLicense = $sourceLicenseInfo[$upn].HasExchangeLicense
                GroupMembership = $groupCheckResults[$upn]
                SharedMailbox = ($recipientDetails.RecipientTypeDetails -eq "SharedMailbox")
                RoomMailbox = ($recipientDetails.RecipientTypeDetails -eq "RoomMailbox")
                EquipmentMailbox = ($recipientDetails.RecipientTypeDetails -eq "EquipmentMailbox")
            }

            # Get mailbox statistics
            $stats = Get-MailboxStatisticsData -UserPrincipalName $upn -TenantType "Source"
            $mailboxStatsCollection += [PSCustomObject]@{
                DisplayName = $stats.DisplayName
                UserPrincipalName = $upn
                TotalItemSize = $stats.TotalItemSize
                TotalDeletedItemSize = $stats.TotalDeletedItemSize
                MailboxGuid = $stats.MailboxGuid
                DeletedItemCount = $stats.DeletedItemCount
                ItemCount = $stats.ItemCount
                Success = $stats.Success
            }
        }

        # 4. Mailbox folder statistics
        Write-Log -Message "Exporting mailbox folder statistics to individual files" -Level "INFO" -WriteHost $true
        if (-not (Test-Path -Path $config.MailboxFolderStatsDir)) {
            New-Item -ItemType Directory -Path $config.MailboxFolderStatsDir -Force | Out-Null
        }
        
        foreach ($upn in $sourceUPNs) {
            if ($sourceData[$upn].Details.Found) {
                $exportResult = Export-MailboxFolderStatistics -UserPrincipalName $upn -DisplayName $sourceData[$upn].Details.DisplayName -OutputDir $config.MailboxFolderStatsDir -TenantType "Source"
                if ($exportResult.Success) {
                    Write-Log -Message "Folder stats exported for $upn to $($exportResult.FilePath)" -Level "INFO" -WriteHost $false
                } else {
                    Write-Log -Message "Failed to export folder stats for $upn : $($exportResult.Error)" -Level "ERROR" -WriteHost $true
                }
            }
        }

        # 5. Mailbox permissions collection
        Write-Log -Message "Collecting mailbox permissions (FullAccess, SendAs, and SendOnBehalf)" -Level "INFO" -WriteHost $true
        $permissions = Get-MailboxPermissions -UserPrincipalNames $sourceUPNs -TenantType "Source"
        
        # Export permissions to CSV files
        try {
            $permissions.FullAccessPermissions | Export-Csv -Path $config.FullAccessPermissionsOutput -NoTypeInformation -Force
            Write-Log -Message "Full Access permissions exported to $($config.FullAccessPermissionsOutput)" -Level "INFO" -WriteHost $true
            
            $permissions.SendAsPermissions | Export-Csv -Path $config.SendAsPermissionsOutput -NoTypeInformation -Force
            Write-Log -Message "Send As permissions exported to $($config.SendAsPermissionsOutput)" -Level "INFO" -WriteHost $true
            
            $permissions.SendOnBehalfPermissions | Export-Csv -Path $config.SendOnBehalfPermissionsOutput -NoTypeInformation -Force
            Write-Log -Message "Send On Behalf permissions exported to $($config.SendOnBehalfPermissionsOutput)" -Level "INFO" -WriteHost $true
        } catch {
            Write-Log -Message "Failed to export permissions: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        }

        # Disconnect from Source Tenant
        Write-Log -Message "Disconnecting from Source Tenant" -Level "INFO" -WriteHost $true
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null

    } catch {
        Write-Log -Message "Error in source tenant processing: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        exit 1
    }
    #endregion

    #region TARGET TENANT PROCESSING
    Write-Log -Message "`nPROCESSING TARGET TENANT - EXCHANGE AND GRAPH OPERATIONS" -Level "INFO" -WriteHost $true

    try {
        # Clean up existing sessions
        Get-PSSession | Remove-PSSession -ErrorAction SilentlyContinue
        Disconnect-MgGraph -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2

        # Connect to Target Tenant
        Write-Log -Message "Connecting to Target Exchange Online" -Level "INFO" -WriteHost $true
        Connect-ExchangeOnline -UserPrincipalName $config.TargetAdminUPN -ShowBanner:$false -ErrorAction Stop | Out-Null
        
        Write-Log -Message "Connecting to Target Microsoft Graph with specified app ID and tenant-specific endpoint" -Level "INFO" -WriteHost $true
        Connect-MgGraph -TenantId $config.TargetTenantId -Scopes $config.TargetGraphScopes -ClientId $TargetGraphClientId -ErrorAction Stop | Out-Null

        # Get target UPNs
        $targetUPNs = $users.'T-UserPrincipalName'| ForEach-Object { $_.Trim() }

        # 1. Bulk license check (Microsoft Graph)
        Write-Log -Message "Starting bulk license check for target users (Microsoft Graph)" -Level "INFO" -WriteHost $true
        $targetLicenseInfo = Get-BulkLicenseInfo -UserPrincipalNames $targetUPNs -TenantType "Target"
        Write-Log -Message "Completed target bulk license check (Microsoft Graph)" -Level "INFO" -WriteHost $true

        # 2. Mail user processing
        Write-Log -Message "Processing target mail users" -Level "INFO" -WriteHost $true
        foreach ($upn in $targetUPNs) {
            $targetData[$upn] = @{
                Details = Get-ExchangeRecipient -Identity $upn -Type "MailUser" -TenantType "Target"
                Licenses = $targetLicenseInfo[$upn].Licenses
                HasExchangeLicense = $targetLicenseInfo[$upn].HasExchangeLicense
                HasCrosstenantLicense = $targetLicenseInfo[$upn].HasCrosstenantLicense
                }
            
            # Get recipient details for PrimarySmtpAddress
            $recipientDetails = Get-TargetRecipientDetails -Identity $upn -TenantType "Target"
            $targetData[$upn].RecipientDetails = $recipientDetails
        }

        # Disconnect from Target Tenant
        Write-Log -Message "Disconnecting from Target Tenant" -Level "INFO" -WriteHost $true
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null

    } catch {
        Write-Log -Message "Error in target tenant processing: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
        exit 1
    }
    #endregion

    #region VALIDATION AND EXPORTS
    Write-Log -Message "`nPERFORMING VALIDATION CHECKS AND EXPORTS" -Level "INFO" -WriteHost $true

    # Validation
    $results = foreach ($user in $users) {
        $sourceUPN = $user.'S-UserPrincipalName'.Trim()
        $targetUPN = $user.'T-UserPrincipalName'.Trim()

        $source = $sourceData[$sourceUPN].Details
        $target = $targetData[$targetUPN].Details
        $targetRecipient = $targetData[$targetUPN].RecipientDetails
        $sourceLicenses = $sourceData[$sourceUPN].Licenses
        $targetLicenses = $targetData[$targetUPN].Licenses
        $hasExchangeLicense = $sourceData[$sourceUPN].HasExchangeLicense
        $hastargetExchangeLicense = $targetData[$targetUPN].HasExchangeLicense
        $hascross = $targetData[$targetUPN].HasCrosstenantLicense
        $groupMembership = $sourceData[$sourceUPN].GroupMembership
        $isSharedMailbox = $sourceData[$sourceUPN].SharedMailbox
        $isRoomMailbox = $sourceData[$sourceUPN].RoomMailbox
        $isEquipmentMailbox = $sourceData[$sourceUPN].EquipmentMailbox

        $status = "Valid"
        $sourceReasons = @()
        $targetReasons = @()
        $matchedAttributes = @()

        if (-not $source.Found) {
            $status = "Invalid"
            $sourceReasons += "Source mailbox not found"
        } else {
            if ($source.LitigationHold -eq "Yes") {
                $status = "Invalid"
                $sourceReasons += "LitigationHoldEnabled"
            }
            if ($source.InPlaceHolds -ne "None") {
                $status = "Invalid"
                $sourceReasons += "InPlaceHolds: $($source.InPlaceHolds)"
            }
            if (-not $hasExchangeLicense -and -not $isSharedMailbox -and -not $isRoomMailbox -and -not $isEquipmentMailbox)  {
                $status = "Invalid"
                $sourceReasons += "No Exchange license"
            }
            if (-not $groupMembership.Checked) {
                $status = "Invalid"
                $sourceReasons += "Group membership check failed"
                Write-Log -Message "Group membership check failed for $sourceUPN" -Level "ERROR" -WriteHost $false
            } elseif (-not $groupMembership.IsMember) {
                $status = "Invalid"
                $sourceReasons += "Not in Migration Eligible group"
                Write-Log -Message "User $sourceUPN is not a member of $($config.MigrationEligibleGroup)" -Level "WARNING" -WriteHost $false
            } else {
                $matchedAttributes += "Distribution Group Scope Ok"
            }
        }

        if (-not $target.Found) {
            $status = "Invalid"
            $targetReasons += "Target mail user not found"
        } else {
            if ($target.RecipientTypeDetails -ne "MailUser") {
                $status = "Invalid"
                $targetReasons += "Wrong recipient type: $($target.RecipientTypeDetails)"
            }
        if (-not $hastargetExchangeLicense) {
                $status = "Invalid"
                $targetReasons += "No Exchange license"
            }
            if (-not $hascross) {
                $status = "Invalid"
                $targetReasons += "No Cross tenant license"
            }  
            
            if ($source.Found) {
                if ($source.ExchangeGuid -eq $target.ExchangeGuid) {
                    $matchedAttributes += "ExchangeGuid"
                } else {
                    $status = "Invalid"
                    $targetReasons += "ExchangeGuid mismatch"
                }

                $externalEmailMatch = Test-EmailInList -EmailToCheck $target.ExternalEmailAddress -EmailList $source.EmailAddresses
                if ($externalEmailMatch) {
                    $matchedAttributes += "ExternalEmailAddress"
                } else {
                    $status = "Invalid"
                    $targetReasons += "ExternalEmailAddress '$($target.ExternalEmailAddress)' not found in source emails"
                    Write-Log -Message "Email mismatch for $($source.DisplayName):" -Level "WARNING" -WriteHost $false
                    Write-Log -Message "Source emails: $($source.EmailAddresses)" -Level "WARNING" -WriteHost $false
                    Write-Log -Message "Target ExternalEmail: $($target.ExternalEmailAddress)" -Level "WARNING" -WriteHost $false
                }

                $x500Match = Test-X500Match -LegacyExchangeDN $source.LegacyExchangeDN -X500Addresses $target.X500Addresses
                if ($x500Match) {
                    $matchedAttributes += "LegacyExchangeDN/X500"
                } else {
                    $status = "Invalid"
                    $targetReasons += "LegacyExchangeDN/X500 mismatch"
                }
            }
        }

        [PSCustomObject]@{
            DisplayName           = $source.DisplayName
           'S-UserPrincipalName'  = $sourceUPN
           'T-UserPrincipalName'  = $targetUPN
            Status                = $status
            SourceRecipientType   = $source.RecipientTypeDetails
            TargetRecipientType   = $target.RecipientTypeDetails
            TargetPrimarySmtp     = if ($targetRecipient.Found) { $targetRecipient.PrimarySmtpAddress } else { "Not Found" }
            SourceLicenses        = $sourceLicenses
            TargetLicenses        = $targetLicenses
            ExchangeEnabled       = $hasExchangeLicense
            SourceExchangeGuid    = $source.ExchangeGuid.ToString()
            TargetExchangeGuid    = $target.ExchangeGuid.ToString()
            PrimarySmtp           = $source.PrimarySmtpAddress
            SourceLitigationHold  = $source.LitigationHold
            SourceInPlaceHolds    = $source.InPlaceHolds
            TargetExternalEmail   = $target.ExternalEmailAddress
            TargetAddress         = $target.TargetAddress
            SourceExchangeDN      = $source.LegacyExchangeDN
            TargetX500DNAddress   = $target.X500Addresses
            SourceEmailAddresses  = $source.EmailAddresses
            GrantSendOnBehalfTo   = $source.GrantSendOnBehalfTo
            MigrationScopeGroup   = if ($groupMembership.Checked) { 
                                      if ($groupMembership.IsMember) { "Yes" } else { "No" } 
                                   } else { "Check Failed" }
            GroupCheckPerformed   = if ($groupMembership.Checked) { "Yes" } else { "No" }
            MatchedAttributes     = if ($matchedAttributes) { $matchedAttributes -join ", " } else { "None" }
            SourceReasons         = if ($sourceReasons) { $sourceReasons -join "; " } else { "None" }
            TargetReasons         = if ($targetReasons) { $targetReasons -join "; " } else { "None" }
        }
    }

    # Export results
    try {
        $results | Export-Csv -Path $config.CombinedResultsOutput -NoTypeInformation -Force
        $results | Where-Object { $_.Status -eq "Valid" } | Export-Csv -Path $config.ValidUsersOutput -NoTypeInformation -Force
        $results | Where-Object { $_.Status -eq "Invalid" } | Export-Csv -Path $config.InvalidUsersOutput -NoTypeInformation -Force

        # Create simplified valid users file with EmailAddress column for migration tools
        $validUsersSimplified = $results | Where-Object { $_.Status -eq "Valid" } | Select-Object @{Name='EmailAddress'; Expression={$_.TargetPrimarySmtp}}
        $validUsersSimplifiedPath = Join-Path -Path $batchFolder -ChildPath "ValidUsers_EmailAddress.csv"
        $validUsersSimplified | Export-Csv -Path $validUsersSimplifiedPath -NoTypeInformation -Force
        Write-Log -Message "Valid users with EmailAddress exported to $validUsersSimplifiedPath" -Level "SUCCESS" -WriteHost $true
        
        $mailboxStatsCollection | Export-Csv -Path $config.MailboxStatsOutput -NoTypeInformation -Force
        Write-Log -Message "Mailbox statistics exported to $($config.MailboxStatsOutput)" -Level "INFO" -WriteHost $true
        
        Write-Log -Message "All results exported successfully" -Level "INFO" -WriteHost $true
    } catch {
        Write-Log -Message "Failed to export results: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
    }
    #endregion

    #region POST-PROCESSING: ZIP, EMAIL
    Write-Log -Message "`nPOST-PROCESSING: CREATING ZIP, SENDING EMAIL" -Level "INFO" -WriteHost $true

    # Create ZIP archive
    $zipPath = Compress-BatchFolder -FolderPath $batchFolder -BatchName $batchName
    
    if ($zipPath) {
              
        # Send email with attachment (T-0: -NoEmail skips it)
        $emailResult = if ($NoEmail) { Write-Log -Message "Email skipped (-NoEmail)" -Level "INFO" -WriteHost $true; $true } else { Send-EmailWithAttachment -AttachmentPath $zipPath -BatchName $batchName }
        
        if ($emailResult) {
            Write-Log -Message "Email sent successfully with ZIP attachment" -Level "INFO" -WriteHost $true
        } else {
            Write-Log -Message "Failed to send email" -Level "ERROR" -WriteHost $true
        }
        
    } else {
        Write-Log -Message "ZIP creation failed, skipping email" -Level "ERROR" -WriteHost $true
    }
    #endregion

    Write-Log -Message "Script completed successfully for batch: $batchName" -Level "INFO" -WriteHost $true
    Write-Host "`nProcessing complete! Check the following locations:" -ForegroundColor Green
    Write-Host "• Logs and reports: $batchFolder" -ForegroundColor Yellow
    Write-Host "• ZIP archive: $zipPath" -ForegroundColor Yellow
    Write-Host "`nEmail sent to recipients with the ZIP attachment." -ForegroundColor Green
    
    exit 0
} catch {
    Write-Log -Message "Script failed: $($_.Exception.Message)" -Level "ERROR" -WriteHost $true
    Write-Log -Message "StackTrace: $($_.ScriptStackTrace)" -Level "ERROR" -WriteHost $false
    exit 1
}
#endregion