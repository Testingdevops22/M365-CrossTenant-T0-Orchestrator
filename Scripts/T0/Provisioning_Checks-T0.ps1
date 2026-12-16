# =====================================================================================
# T-0 ADAPTED COPY of 'Provisoning_Checks.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -CsvPath, -ExportPath, -Tenant (defaults = original values), -RequestProvisioning (default $true = original behaviour; the orchestrator passes the value from T0-Config.json).
# =====================================================================================
param(
    [string]$CsvPath = "C:\Users\anchal11.tomar\OneDrive - NTT Ltd\Desktop\MASS053\ODB\ODB_Provisiong_Checks\AMERICAS-02\MASS053-AMERICAS-ODBProvisoning.csv",
    [string]$ExportPath = "C:\Users\anchal11.tomar\OneDrive - NTT Ltd\Desktop\MASS053\ODB\ODB_Provisiong_Checks\AMERICAS-02\OneDriveProvisioningResults.csv",
    [string]$Tenant = "nttdata",
    [bool]$RequestProvisioning = $true
)
# Install SharePoint Online module if not already present
if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
    Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Force
}

# Import module
Import-Module Microsoft.Online.SharePoint.PowerShell

# Set your tenant name (just the tenant prefix, e.g., "nttdata")
$tenant = $Tenant
$adminUrl = "https://$tenant-admin.sharepoint.com"
$mySiteDomain = "$tenant-my.sharepoint.com"

# Connect to SharePoint Online Admin
Connect-SPOService -Url $adminUrl

# Path to CSV file
$csvPath = $CsvPath  # <-- passed by the orchestrator (default = original path)

# Import users
$users = Import-Csv -Path $csvPath

# Prepare results array
$results = @()

# Loop through users
foreach ($user in $users) {
    $upn = $user.UserPrincipalName
    $userPrefix = $upn.Split("@")[0] -replace "\.", "_"
    $domainPart = $upn.Split("@")[1] -replace "\.", "_"
    $expectedUrl = "https://$mySiteDomain/personal/${userPrefix}_$domainPart"

    try {
        # Try to get user's OneDrive site
        $site = Get-SPOSite -Identity $expectedUrl -ErrorAction SilentlyContinue

        if ($site) {
            Write-Host "${upn}: OneDrive is provisioned at $($site.Url)" -ForegroundColor Green
            $results += [PSCustomObject]@{
                User         = $upn
                Status       = "Provisioned"
                OneDriveUrl  = $site.Url
                ActionTaken  = "None"
            }
        } else {
            Write-Host "${upn}: OneDrive not provisioned.$(if ($RequestProvisioning) { ' Requesting...' })" -ForegroundColor Yellow
            if ($RequestProvisioning) { Request-SPOPersonalSite -UserEmails $upn }
            $results += [PSCustomObject]@{
                User         = $upn
                Status       = "Not Provisioned"
                OneDriveUrl  = "N/A"
                ActionTaken  = $(if ($RequestProvisioning) { "Provisioning Requested" } else { "None (check only)" })
            }
        }
    } catch {
        Write-Host "${upn}: Error - $_" -ForegroundColor Red
        $results += [PSCustomObject]@{
            User         = $upn
            Status       = "Error"
            OneDriveUrl  = "N/A"
            ActionTaken  = "Error"
        }
    }
}

# Export results to a CSV
$exportPath = $ExportPath
$results | Export-Csv -Path $exportPath -NoTypeInformation -Encoding UTF8

Write-Host "`nDone! Results exported to: $exportPath" -ForegroundColor Cyan
