# =====================================================================================
# T-0 ADAPTED COPY of 'ODBMigrate.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -CsvPath, tenant URL/UPN parameters (defaults = original values), -NoExplorer. BUG FIX: Get-MigrationStatus was called with -SourceTenantUrl/-PartnerHostUrl/-ResultsFilePath that the function did not declare, so the original always ended with FATAL ERROR after the moves started; the function now accepts them, and the results file name matches what the status step reads (MigrationResults_<ts>.csv).
# =====================================================================================
<#

.SYNOPSIS

    Cross Tenant OneDrive Migration Script - Updated Version

.DESCRIPTION
    This script performs cross-tenant OneDrive migrations with:
    - Pure Modern Authentication (no device code or credential prompts)
    - UTC timestamp logging
    - Comprehensive status tracking
    - Detailed CSV reporting
    - Improved workflow sequence

.NOTES

    Version: 6.5
    Author         : Himangshu Malik

    Direct CSV processing without identity mapping upload

#>
param(
    [string]$CsvPath,
    [string]$SourceTenantAdminURL = "https://nttdatagroup-admin.sharepoint.com",
    [string]$SourceAdminUPN = "20489210.adm@NTTDataGroup.onmicrosoft.com",
    [string]$TargetTenantAdminURL = "https://nttdata-admin.sharepoint.com",
    [string]$TargetAdminUPN = "20489210.adm@adm.global.nttdata.com",
    [string]$SourceCrossTenantHostUrl = "https://nttdatagroup-my.sharepoint.com/",
    [string]$TargetCrossTenantHostUrl = "https://nttdata-my.sharepoint.com/",
    [switch]$NoExplorer
)
 
#region Configuration

# $SourceTenantAdminURL comes from the parameters above (default = original value)

# $SourceAdminUPN comes from the parameters above (default = original value)

# $TargetTenantAdminURL comes from the parameters above (default = original value)

# $TargetAdminUPN comes from the parameters above (default = original value)

# $SourceCrossTenantHostUrl comes from the parameters above (default = original value)

# $TargetCrossTenantHostUrl comes from the parameters above (default = original value)

$ExecutionTimestamp = (Get-Date).ToUniversalTime().ToString("yyyyMMddHHmmss")

#endregion
 
#region Functions
function Initialize-MigrationEnvironment {
    param (
        [string]$LogPath
    )
    # Create log directory if it doesn't exist
    if (-not (Test-Path $LogPath)) {
        New-Item -ItemType Directory -Path $LogPath -Force | Out-Null
    }
    # Initialize the global log file
    $global:LogFile = Join-Path $LogPath "MigrationLog_$ExecutionTimestamp.log"
    if (-not (Test-Path $global:LogFile)) {
        New-Item -ItemType File -Path $global:LogFile -Force | Out-Null
    }
    Write-Host "Log file initialized at: $global:LogFile" -ForegroundColor Cyan
}

function Write-Log {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )
    
    $utcTimestamp = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss UTC")
    $logEntry = "$utcTimestamp [$Level] $Message"
    
    # Always write to console
    switch ($Level) {
        "ERROR" { Write-Host $logEntry -ForegroundColor Red }
        "WARN"  { Write-Host $logEntry -ForegroundColor Yellow }
        default { Write-Host $logEntry -ForegroundColor White }
    }
    
    # Write to log file if available
    if ($global:LogFile -and (Test-Path $global:LogFile)) {
        try {
            Add-Content -Path $global:LogFile -Value $logEntry -ErrorAction Stop
        }
        catch {
            Write-Host "Failed to write to log file: $_" -ForegroundColor Red
        }
    }
    else {
        Write-Host "Log file not available for writing: $Message" -ForegroundColor Yellow
    }
}

function Select-CSVFile {

    Add-Type -AssemblyName System.Windows.Forms

    $dialog = New-Object System.Windows.Forms.OpenFileDialog

    $dialog.Filter = "CSV Files (*.csv)|*.csv"

    $dialog.Title = "Select Identity Mapping CSV File"

    if ($dialog.ShowDialog() -eq 'OK') {

        Write-Log "Selected: $($dialog.FileName)"

        return $dialog.FileName

    }

    return $null

}
 
function Test-CSVFormat {

    param([string]$Path)

    try {

        $csv = Import-Csv -Path $Path

        $required = @("SourceUserPrincipalName", "TargetUserPrincipalName")

        foreach ($col in $required) {

            if (-not ($csv | Get-Member -Name $col)) {

                Write-Log "Missing column: $col" "ERROR"

                return $false

            }

        }

        return $true

    }

    catch {

        Write-Log "CSV validation error: $_" "ERROR"

        return $false

    }

}
 
function Connect-SPOTenant {

    param([string]$Url)

    try {

        Write-Log "Connecting to $Url..."

        Connect-SPOService -Url $Url -ModernAuth:$true -ErrorAction Stop

        Write-Log "Connected successfully"

        return $true

    }

    catch {

        Write-Log "Connection failed: $_" "ERROR"

        return $false

    }

}
 
function Test-TenantRelationship {

    param([string]$Role, [string]$PartnerUrl)

    try {

        Write-Log "Verifying cross-tenant relationship as $Role..."

        $validation = Test-SPOCrossTenantRelationship -Scenario MnA -PartnerRole $Role -PartnerCrossTenantHostUrl $PartnerUrl

        if ($validation.Value -ne "GoodToProceed") {

            Write-Log "Validation failed" "ERROR"

            return $false

        }

        Write-Log "Validation successful"

        return $true

    }

    catch {

        Write-Log "Validation error: $_" "ERROR"

        return $false

    }

}
 
function Test-Compatibility {

    param([string]$PartnerUrl)

    try {

        Write-Log "Checking compatibility..."

        $compat = Get-SPOCrossTenantCompatibilityStatus -PartnerCrossTenantHostURL $PartnerUrl

        if ($compat.CompatibilityStatus -ne "Compatible") {

            Write-Log "Not compatible" "ERROR"

            return $false

        }

        Write-Log "Compatible"

        return $true

    }

    catch {

        Write-Log "Compatibility check error: $_" "ERROR"

        return $false

    }

}
 
function Start-Migrations {

    param([string]$CsvPath, [string]$TargetHostUrl)

    try {

        Write-Log "Starting migrations..."

        $users = Import-Csv -Path $CsvPath

        $batchId = "NTT_Batch_" + (Get-Date).ToUniversalTime().ToString("yyyyMMddHHmmss")

        $results = @()

        foreach ($user in $users) {

            try {

                Write-Log "Starting migration for $($user.SourceUserPrincipalName) to $($user.TargetUserPrincipalName)"

                $moveJob = Start-SPOCrossTenantUserContentMove -SourceUserPrincipalName $user.SourceUserPrincipalName -TargetUserPrincipalName $user.TargetUserPrincipalName -TargetCrossTenantHostUrl $TargetHostUrl

                $results += [PSCustomObject]@{

                    BatchId = $batchId

                    SourceUserPrincipalName = $user.SourceUserPrincipalName

                    TargetUserPrincipalName = $user.TargetUserPrincipalName

                    MoveJobId = $moveJob.MoveJobId

                    SourceSiteUrl = $moveJob.SourceSiteUrl

                    TargetSiteUrl = $moveJob.TargetSiteUrl

                    Timestamp = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss UTC")

                    Status = "Started"

                }

                $results += $result
                Write-Log "Successfully started job $($moveJob.JobId) for $($user.SourceUserPrincipalName)"
                Write-Log "Job details:"
                $moveJob | Format-List | Out-String | ForEach-Object { Write-Log $_ }

            }

            catch {

                Write-Log "Failed for $($user.SourceUserPrincipalName): $_" "ERROR"

                $results += [PSCustomObject]@{

                    BatchId = $batchId

                    SourceUserPrincipalName = $user.SourceUserPrincipalName

                    TargetUserPrincipalName = $user.TargetUserPrincipalName

                    MoveJobId = "FAILED"

                    SourceSiteUrl = ""

                    TargetSiteUrl = ""

                    Timestamp = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss UTC")

                    Status = "Failed: $_"

                }

            }

        }

        $resultsFile = Join-Path (Split-Path $CsvPath -Parent) "MigrationResults_$ExecutionTimestamp.csv"

        $results | Export-Csv -Path $resultsFile -NoTypeInformation

        Write-Log "Results saved: $resultsFile"

        return $results

    }

    catch {

        Write-Log "Migration error: $_" "ERROR"

        throw

    }

}
 
function Get-MigrationStatus {

    param([string]$PartnerUrl, [string]$LogDirectory, [string]$SourceTenantUrl, [string]$PartnerHostUrl, [string]$ResultsFilePath)
    if (-not $PartnerUrl) { $PartnerUrl = $PartnerHostUrl }
    if (-not $LogDirectory) { $LogDirectory = Split-Path $ResultsFilePath -Parent }

    try {

        Write-Log "Getting migration status..."

        $allstates = Get-SPOCrossTenantUserContentMoveState -PartnerCrossTenantHostURL $PartnerUrl -PartnerRole Target

        $statusFile = Join-Path $LogDirectory "MigrationStatus_$ExecutionTimestamp.csv"

        $allstates | Select-Object SourceSiteUrl, TargetSiteUrl, MoveJobId, MoveState, TimeStamp | 

            Export-Csv -Path $statusFile -NoTypeInformation

        Write-Log "Saved complete migration status to $statusFile"

if ($ResultsFilePath -and (Test-Path $ResultsFilePath)) {
            $results = Import-Csv -Path $ResultsFilePath
            $detailedStatus = @()
            
            foreach ($result in $results) {
                if ($result.MoveJobId -ne "FAILED") {
                    try {
                        $userState = Get-SPOCrossTenantUserContentMoveState `
                            -PartnerCrossTenantHostURL $PartnerHostUrl `
                            -SourceUserPrincipalName $result.SourceUserPrincipalName
                        
                        $detailedStatus += $userState
                        Write-Log "Status for $($result.SourceUserPrincipalName): $($userState.MoveState)"
                    }
                    catch {
                        Write-Log "Failed to get status for $($result.SourceUserPrincipalName): $_" "WARN"
                    }
                }
            }
            
            $detailedFile = Join-Path (Split-Path $ResultsFilePath -Parent) "UserDetailedStatus_$ExecutionTimestamp.csv"
            $detailedStatus | Export-Csv -Path $detailedFile -NoTypeInformation -Force
            Write-Log "Saved detailed user status to $detailedFile"
        }
        $summary = $states | Group-Object MoveState

        Write-Log "=== Migration Summary ==="

        $statusSummary = $allStates | Group-Object MoveState
        $statusSummary | ForEach-Object {
            Write-Log "$($_.Count) jobs in state: $($_.Name)"
        }
        return $allstates

    }

    catch {

        Write-Log "Error getting migration status: $_" "ERROR"

        throw

    }

}

#endregion
 
#region Main

try {

    # Select CSV and initialize

    $csvPath = if ($CsvPath) { $CsvPath } else { Select-CSVFile }

    if (-not $csvPath) { throw "No CSV selected" }

# Set log directory to same as CSV file location
    $LogDirectory = Split-Path $csvPath -Parent

    # Initialize the migration environment and log file
    Initialize-MigrationEnvironment -LogPath $LogDirectory
    
    Write-Log "Starting Cross Tenant Migration Process (v6.5)"
    Write-Log "All output files will be saved in: $LogDirectory"

    # Validate CSV

    if (-not (Test-CSVFormat -Path $csvPath)) { throw "CSV validation failed" }

    # Connect and verify

    if (-not (Connect-SPOTenant -Url $SourceTenantAdminURL)) { throw "Connection failed" }

    if (-not (Test-TenantRelationship -Role "Target" -PartnerUrl $TargetCrossTenantHostUrl)) { throw "Validation failed" }

    if (-not (Test-Compatibility -PartnerUrl $TargetCrossTenantHostUrl)) { throw "Compatibility failed" }

    # Migrate

    $results = Start-Migrations -CsvPath $csvPath -TargetHostUrl $TargetCrossTenantHostUrl
    $resultsFile = Join-Path $LogDirectory "MigrationResults_$ExecutionTimestamp.csv"
    $status = Get-MigrationStatus -SourceTenantUrl $SourceTenantAdminURL -PartnerHostUrl $TargetCrossTenantHostUrl -ResultsFilePath $resultsFile

    # Summary

    Write-Log "=== Summary ==="

    Write-Log "Total users: $($results.Count)"

    Write-Log "Started: $(($results | Where-Object {$_.MoveJobId -ne 'FAILED'}).Count)"

    Write-Log "Failed: $(($results | Where-Object {$_.MoveJobId -eq 'FAILED'}).Count)"

    Write-Log "=== Migration Completed ==="

}

catch {

    Write-Log "FATAL ERROR: $_" "ERROR"

    exit 1

}

finally {

    Disconnect-SPOService -ErrorAction SilentlyContinue

    Write-Log "Disconnected"

    if ($LogDirectory -and -not $NoExplorer) { Invoke-Item -Path $LogDirectory -ErrorAction SilentlyContinue }

}

#endregion
 