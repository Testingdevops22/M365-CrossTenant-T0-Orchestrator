# =====================================================================================
# T-0 ADAPTED COPY of 'Post_Cutover_EXO_Forwarding_Check.ps1' (used by the M365 T-0 orchestrator).
# Only the interactive file/folder pickers and prompts were turned into parameters, so
# the orchestrator can pass the right files automatically. When a parameter is not
# given, the ORIGINAL picker/prompt runs exactly as before. All migration logic is unchanged.
# Changes: -InputFile (Post-Forwarding mapping file), -OutputRoot, -AdminUPN (default = original value), -NoPause.
# =====================================================================================
#!/usr/bin/env pwsh
#Requires -Version 7.0
#Requires -Module ExchangeOnlineManagement

param(
    [Parameter(Mandatory=$true)]
    [string]$BatchName,
    [string]$InputFile,
    [string]$OutputRoot,
    [string]$AdminUPN = "20489210.adm@NTTDataGroup.onmicrosoft.com",
    [switch]$NoPause
)

# Set execution policy and culture to UTC
$ErrorActionPreference = "Stop"
[System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::InvariantCulture
[System.Threading.Thread]::CurrentThread.CurrentUICulture = [System.Globalization.CultureInfo]::InvariantCulture

# Function to display colored output
function Write-ColorOutput {
    param(
        [string]$Message,
        [string]$Color = "White"
    )
    Write-Host $Message -ForegroundColor $Color
}

# Function to validate email format
function Test-ValidEmailFormat {
    param([string]$Email)
    try {
        $mailAddress = [System.Net.Mail.MailAddress]::new($Email)
        return $mailAddress.Address -eq $Email
    }
    catch {
        return $false
    }
}

# Function to Get UTC Timestamp
function Get-UTCTimestamp {
    return [System.DateTime]::UtcNow.ToString("yyyy-MM-dd HH:mm:ss UTC")
}

# Function to Write-Log with UTC timestamp (only writes to host, not file)
function Write-Log {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-UTCTimestamp
    $logMessage = "[$timestamp] [$Level] $Message"
    Write-Host $logMessage
}

# Clear screen and display header
Clear-Host
Write-ColorOutput "==============================================" "Cyan"
Write-ColorOutput "   EXO Validation Forwarding Check Tool" "Cyan"
Write-ColorOutput "   PowerShell Version: $($PSVersionTable.PSVersion)" "Cyan"
Write-ColorOutput "   Batch: $BatchName" "Cyan"
Write-ColorOutput "   UTC Time: $(Get-UTCTimestamp)" "Cyan"
Write-ColorOutput "==============================================" "Cyan"
Write-Host ""

# Create main output directory
$mainScriptDir = if ($OutputRoot) { $OutputRoot } else { $PSScriptRoot }
$outputDirName = "${BatchName}_PostCutoverForwardingCheck"
$outputDir = Join-Path $mainScriptDir $outputDirName

if (-not (Test-Path $outputDir)) {
    New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
    Write-ColorOutput "Created output directory: $outputDir" "Green"
}

# Start transcript logging
$logFileName = "$BatchName-$(Get-Date -Format 'yyyyMMdd-HHmmss').log"
$logFile = Join-Path $outputDir $logFileName
Start-Transcript -Path $logFile -Append
Write-Log "Transcript logging started: $logFile" "INFO"

try {
    Write-Log "Script execution started" "INFO"
    Write-Log "UTC Time: $(Get-UTCTimestamp)" "INFO"
    Write-Log "Batch Name: $BatchName" "INFO"
    Write-Log "Computer Name: $env:COMPUTERNAME" "INFO"
    Write-Log "User Name: $env:USERNAME" "INFO"
    
    # Prompt for input CSV file (T-0: skipped when -InputFile is passed)
    if ($InputFile) { $inputFile = $InputFile; Write-Log "Input file (from orchestrator): $inputFile" "INFO" } else {
    Write-Log "Prompting user for input CSV file..." "INFO"
    Add-Type -AssemblyName System.Windows.Forms
    $fileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $fileDialog.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
    $fileDialog.Title = "Select Input CSV File"
    
    if ($fileDialog.ShowDialog() -eq 'OK') {
        $inputFile = $fileDialog.FileName
        Write-Log "User selected input file: $inputFile" "INFO"
    } else {
        throw "File selection cancelled by user"
    }
    }

    # Validate input file
    Write-Log "Validating input file..." "INFO"
    if (-not (Test-Path $inputFile)) {
        throw "Input file not found: $inputFile"
    }

    if (-not $inputFile.EndsWith('.csv')) {
        throw "Input file must be a CSV file"
    }

    Write-Log "Input file validation passed" "INFO"

    # Set working directory to input file directory
    $inputFileDir = Split-Path $inputFile -Parent
    Set-Location $inputFileDir
    Write-Log "Working directory set to: $inputFileDir" "INFO"

    # Read input CSV
    Write-Log "Reading input CSV file..." "INFO"
    $users = Import-Csv $inputFile
    Write-Log "Found $($users.Count) users in the input file" "INFO"
    
    # Log all users from input file
    Write-Log "Users from input file:" "DEBUG"
    foreach ($user in $users) {
        Write-Log "  - $($user.PrimarySMTPAddress)" "DEBUG"
    }

    # Connect to Exchange Online
    Write-Log "Connecting to Exchange Online..." "INFO"
    $adminUPN = $AdminUPN
    
    # Check if already connected
    $existingSessions = Get-PSSession | Where-Object { $_.ComputerName -like "*.outlook.com" -and $_.State -eq "Opened" }
    if ($existingSessions.Count -eq 0) {
        Write-Log "No existing Exchange Online session found. Connecting..." "INFO"
        Connect-ExchangeOnline -UserPrincipalName $adminUPN -ShowProgress $true
        Write-Log "Successfully connected to Exchange Online" "INFO"
    }
    else {
        Write-Log "Using existing Exchange Online session" "INFO"
        Write-Log "Existing sessions: $($existingSessions.Count)" "DEBUG"
    }

    # Initialize results array
    $results = @()
    $processedCount = 0
    $totalCount = $users.Count

    Write-Log "Starting user processing loop..." "INFO"
    Write-Log "Total users to process: $totalCount" "INFO"

    # Process each user
    foreach ($user in $users) {
        $processedCount++
        $currentUser = $user.PrimarySMTPAddress
        Write-Log "Processing user $processedCount of $totalCount ${currentUser}" "INFO"
        Write-Progress -Activity "Processing Users" -Status "Processing $processedCount of $totalCount - ${currentUser}" -PercentComplete (($processedCount / $totalCount) * 100)

        $result = [PSCustomObject]@{
            PrimarySMTPAddress = $currentUser
            DisplayName = ""
            RecipientTypeDetails = ""
            ExternalEmailAddress = ""
            ValidForwarding = "No"
            Comments = ""
            ProcessedUTC = Get-UTCTimestamp
        }

        try {
            # Validate email format
            Write-Log "Validating email format for: ${currentUser}" "DEBUG"
            if (-not (Test-ValidEmailFormat $currentUser)) {
                Write-Log "Invalid email format: ${currentUser}" "WARNING"
                $result.Comments = "Invalid email format"
                $results += $result
                continue
            }
            Write-Log "Email format validation passed" "DEBUG"

            # Get recipient information
            Write-Log "Querying Exchange Online for recipient: ${currentUser}" "DEBUG"
            $recipient = Get-Recipient -Identity $currentUser -ErrorAction Stop
            
            Write-Log "Retrieved recipient details for: ${currentUser}" "DEBUG"
            Write-Log "  - DisplayName: $($recipient.DisplayName)" "DEBUG"
            Write-Log "  - RecipientTypeDetails: $($recipient.RecipientTypeDetails)" "DEBUG"
            Write-Log "  - ExternalEmailAddress: $($recipient.ExternalEmailAddress)" "DEBUG"
            
            $result.DisplayName = $recipient.DisplayName
            $result.RecipientTypeDetails = $recipient.RecipientTypeDetails
            $result.ExternalEmailAddress = if ($recipient.ExternalEmailAddress) { 
                $externalEmail = $recipient.ExternalEmailAddress -replace '^SMTP:', ''
                Write-Log "  - Cleaned ExternalEmailAddress: $externalEmail" "DEBUG"
                $externalEmail
            } else { 
                Write-Log "  - No ExternalEmailAddress found" "DEBUG"
                "N/A" 
            }

            # Check forwarding logic
            Write-Log "Checking forwarding logic for: ${currentUser}" "DEBUG"
            if ($currentUser -like "*@nttdata.com") {
                Write-Log "User has @nttdata.com domain" "DEBUG"
                $expectedDomain = $currentUser -replace "@nttdata\.com$", "@global.nttdata.com"
                Write-Log "Expected forwarding address: $expectedDomain" "DEBUG"
                Write-Log "Actual forwarding address: $($result.ExternalEmailAddress)" "DEBUG"
                
                if ($result.ExternalEmailAddress -eq $expectedDomain) {
                    Write-Log "Forwarding validation PASSED for: ${currentUser}" "INFO"
                    $result.ValidForwarding = "Yes"
                    $result.Comments = "Forwarding correctly configured"
                }
                else {
                    Write-Log "Forwarding validation FAILED for: ${currentUser}" "WARNING"
                    Write-Log "Expected: $expectedDomain, Found: $($result.ExternalEmailAddress)" "WARNING"
                    $result.Comments = "Expected: $expectedDomain, Found: $($result.ExternalEmailAddress)"
                }
            }
            else {
                Write-Log "User does not have @nttdata.com domain: ${currentUser}" "WARNING"
                $result.Comments = "Email domain is not @nttdata.com"
            }

            Write-Log "Completed processing for: ${currentUser}" "DEBUG"
        }
        catch {
            $errorMsg = "Error processing user ${currentUser} : $($_.Exception.Message)"
            Write-Log $errorMsg "ERROR"
            $result.Comments = "Error: $($_.Exception.Message)"
        }

        $results += $result
        Write-Log "Added result to output array for: ${currentUser}" "DEBUG"
    }

    Write-Progress -Activity "Processing Users" -Completed
    Write-Log "Completed processing all users" "INFO"

    # Export results to CSV in the output directory
    $outputFileName = "$BatchName.csv"
    $outputFile = Join-Path $outputDir $outputFileName
    Write-Log "Exporting results to CSV: $outputFile" "INFO"
    $results | Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8
    Write-Log "Results exported successfully to: $outputFile" "INFO"

    # Generate summary statistics
    $validCount = ($results | Where-Object { $_.ValidForwarding -eq "Yes" }).Count
    $invalidCount = ($results | Where-Object { $_.ValidForwarding -eq "No" }).Count
    $errorCount = ($results | Where-Object { $_.Comments -like "Error:*" }).Count

    Write-Log "Summary Statistics:" "INFO"
    Write-Log "  - Total Users Processed: $totalCount" "INFO"
    Write-Log "  - Valid Forwarding: $validCount" "INFO"
    Write-Log "  - Invalid Forwarding: $invalidCount" "INFO"
    Write-Log "  - Errors Encountered: $errorCount" "INFO"
    Write-Log "  - Success Rate: $([math]::Round(($validCount/$totalCount)*100, 2))%" "INFO"

    # Create HTML report
    $htmlFileName = "$BatchName-Report.html"
    $htmlFile = Join-Path $outputDir $htmlFileName
    Write-Log "Generating HTML report: $htmlFile" "INFO"
    
    $htmlReport = @"
<!DOCTYPE html>
<html>
<head>
    <title>EXO Validation Forwarding Check - $BatchName</title>
    <style>
        body { font-family: Segoe UI, Arial, sans-serif; font-size: 10pt; margin: 20px; }
        .header { background-color: #0078D4; color: white; padding: 20px; border-radius: 5px; }
        .summary { background-color: #F3F2F1; padding: 15px; border-radius: 5px; margin: 20px 0; }
        .success { color: #107C10; }
        .warning { color: #D83B01; }
        .error { color: #A80000; }
        table { width: 100%; border-collapse: collapse; margin: 20px 0; font-size: 10pt; }
        th { background-color: #0078D4; color: white; padding: 10px; text-align: left; }
        td { padding: 8px; border-bottom: 1px solid #ddd; }
        tr:nth-child(even) { background-color: #F3F2F1; }
        .valid { background-color: #DFF6DD; }
        .invalid { background-color: #FDE7E9; }
    </style>
</head>
<body>
    <div class="header">
        <h1 style="font-family: Segoe UI; font-size: 16pt;">Post Cutover EXO Validation Forwarding Check</h1>
        <h2 style="font-family: Segoe UI; font-size: 14pt;">Batch: $BatchName</h2>
    </div>

    <div class="summary">
        <h3 style="font-family: Segoe UI;">Summary Statistics</h3>
        <p><strong>Total Users Processed:</strong> $totalCount</p>
        <p class="success"><strong>Valid Forwarding:</strong> $validCount</p>
        <p class="warning"><strong>Invalid Forwarding:</strong> $invalidCount</p>
        <p class="error"><strong>Errors Encountered:</strong> $errorCount</p>
        <p><strong>Success Rate:</strong> $([math]::Round(($validCount/$totalCount)*100, 2))%</p>
        <p><strong>Processing Time (UTC):</strong> $(Get-UTCTimestamp)</p>
    </div>

    <h3 style="font-family: Segoe UI;">Detailed Results</h3>
    <table>
        <thead>
            <tr>
                <th>Primary SMTP Address</th>
                <th>Display Name</th>
                <th>Recipient Type</th>
                <th>External Email</th>
                <th>Valid Forwarding</th>
                <th>Comments</th>
                <th>Processed UTC</th>
            </tr>
        </thead>
        <tbody>
"@

    foreach ($result in $results) {
        $rowClass = if ($result.ValidForwarding -eq "Yes") { "valid" } else { "invalid" }
        $htmlReport += @"
            <tr class="$rowClass">
                <td>$($result.PrimarySMTPAddress)</td>
                <td>$($result.DisplayName)</td>
                <td>$($result.RecipientTypeDetails)</td>
                <td>$($result.ExternalEmailAddress)</td>
                <td><strong>$($result.ValidForwarding)</strong></td>
                <td>$($result.Comments)</td>
                <td>$($result.ProcessedUTC)</td>
            </tr>
"@
    }

    $htmlReport += @"
        </tbody>
    </table>

    <div class="summary">
        <h3 style="font-family: Segoe UI;">Report Generated On (UTC)</h3>
        <p>$(Get-UTCTimestamp)</p>
        <p>Generated by: $env:USERNAME</p>
        <p>Machine: $env:COMPUTERNAME</p>
    </div>
</body>
</html>
"@

    $htmlReport | Out-File -FilePath $htmlFile -Encoding UTF8
    Write-Log "HTML report generated successfully: $htmlFile" "INFO"

    # Send email using Outlook
    Write-Log "Preparing email for sending..." "INFO"
    
    $outlook = New-Object -ComObject Outlook.Application
    $mail = $outlook.CreateItem(0)
    
    $mail.To = "60583697.global.ntt@emea.teams.ms"
    $mail.CC = "Shivani Sharma17 [C] <Shivani17.Sharma@global.ntt>; Abhay Goel [C] <Abhay.Goel@global.ntt>; Hemant Jha [C] <Hemant.Jha@global.ntt>; Shivm Goel [C] <Shivm.Goel@global.ntt>; Poornima Srivastava [C] <Poornima.Srivastava@global.ntt>; Juned Khan11 [C] <Juned11.Khan@global.ntt>; Julie Kumari [C] <Julie.Kumari@global.ntt>; 
Atul Rajendra Ramrohiya [C] <AtulRajendra.Ramrohiya@global.ntt>; Gulab Prasad [C] <Gulab.Prasad@global.ntt>; Himanshu Malik11 [C] <Himanshu11.Malik@global.ntt>; Anchal11.Tomar@global.ntt; Anshul.Khare@global.ntt; Priyanshu.Upadhyay@global.ntt; Bhairavi.JaiSingh@global.ntt"
    $mail.Subject = "Post Cutover EXO Validation Forwarding Check - $BatchName"
    
    $mail.HTMLBody = @"
<html>
<head>
    <style>
        body { font-family: Segoe UI, Arial, sans-serif; font-size: 10pt; margin: 20px; }
        .header { background-color: #0078D4; color: white; padding: 20px; border-radius: 5px; }
        .summary { background-color: #F3F2F1; padding: 15px; border-radius: 5px; margin: 20px 0; }
        .success { color: #107C10; }
        .warning { color: #D83B01; }
        .error { color: #A80000; }
    </style>
</head>
<body>
    <div class="header">
        <h1 style="font-family: Segoe UI; font-size: 16pt;">Post Cutover EXO Validation Forwarding Check</h1>
        <h2 style="font-family: Segoe UI; font-size: 14pt;">Batch: $BatchName</h2>
    </div>

    <div class="summary">
        <h3 style="font-family: Segoe UI;">Execution Summary</h3>
        <p><strong>Total Users Processed:</strong> $totalCount</p>
        <p class="success"><strong>Valid Forwarding Configurations:</strong> $validCount</p>
        <p class="warning"><strong>Invalid Forwarding Configurations:</strong> $invalidCount</p>
        <p class="error"><strong>Errors Encountered:</strong> $errorCount</p>
        <p><strong>Success Rate:</strong> $([math]::Round(($validCount/$totalCount)*100, 2))%</p>
        <p><strong>Processing Time (UTC):</strong> $(Get-UTCTimestamp)</p>
    </div>

    <p>Please find attached:</p>
    <ul>
        <li>Detailed HTML Report: $htmlFileName</li>
        <li>Output CSV File: $outputFileName</li>
        <li>Input CSV File: $(Split-Path $inputFile -Leaf)</li>
        <li>Execution Log File: $(Split-Path $logFile -Leaf)</li>
    </ul>

    <p><strong>Note:</strong> The detailed HTML report contains the complete validation results with color-coded status indicators.</p>

    <div class="summary">
        <p><strong>Generated on (UTC):</strong> $(Get-UTCTimestamp)</p>
        <p><strong>Generated by:</strong> $env:USERNAME</p>
        <p><strong>Machine:</strong> $env:COMPUTERNAME</p>
        <p><strong>Migration Factory Team</strong></p>
    </div>
</body>
</html>
"@

    # Add attachments
    Write-Log "Adding attachments to email..." "INFO"
    $mail.Attachments.Add($outputFile)
    Write-Log "Added attachment: $outputFileName" "DEBUG"
    $mail.Attachments.Add($htmlFile)
    Write-Log "Added attachment: $htmlFileName" "DEBUG"
    $mail.Attachments.Add($inputFile)
    Write-Log "Added attachment: $(Split-Path $inputFile -Leaf)" "DEBUG"
    $mail.Attachments.Add($logFile)
    Write-Log "Added attachment: $(Split-Path $logFile -Leaf)" "DEBUG"

    # Send email
    Write-Log "Sending email..." "INFO"
    $mail.Send()
    Write-Log "Email sent successfully!" "INFO"

    # Display final summary
    Write-Host ""
    Write-ColorOutput "==============================================" "Cyan"
    Write-ColorOutput "           PROCESSING COMPLETE" "Green"
    Write-ColorOutput "==============================================" "Cyan"
    Write-Log "Script execution completed successfully" "INFO"
    Write-Log "UTC Time: $(Get-UTCTimestamp)" "INFO"
    Write-Log "Batch Name: $BatchName" "INFO"
    Write-Log "Total Users: $totalCount" "INFO"
    Write-Log "Valid Forwarding: $validCount" "INFO"
    Write-Log "Invalid Forwarding: $invalidCount" "INFO"
    Write-Log "Errors: $errorCount" "INFO"
    Write-Log "Success Rate: $([math]::Round(($validCount/$totalCount)*100, 2))%" "INFO"
    Write-Log "Output Directory: $outputDir" "INFO"

}
catch {
    $errorMsg = "Script execution failed: $($_.Exception.Message)"
    Write-Log $errorMsg "ERROR"
    Write-ColorOutput $errorMsg "Red"
    Write-Error $errorMsg
}
finally {
    # Stop transcript
    Write-Log "Stopping transcript logging" "INFO"
    Stop-Transcript
    
    # Clean up Exchange Online session
    try {
        $existingSessions = Get-PSSession | Where-Object { $_.ComputerName -like "*.outlook.com" -and $_.State -eq "Opened" }
        if ($existingSessions.Count -gt 0) {
            Write-Log "Disconnecting from Exchange Online..." "INFO"
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
            Write-Log "Disconnected from Exchange Online" "INFO"
        }
    }
    catch {
        $warningMsg = "Could not disconnect from Exchange Online: $($_.Exception.Message)"
        Write-Log $warningMsg "WARNING"
        Write-ColorOutput $warningMsg "Yellow"
    }
    
    Write-Log "Script execution finished" "INFO"
}

# Pause to view results
Write-Host ""
if (-not $NoPause) { Read-Host "Press Enter to exit" }