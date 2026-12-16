#requires -Version 7.1
<#
.SYNOPSIS
    M365 Cross-Tenant Migration Orchestrator - v10.3 T-0 DAG ENGINE
.DESCRIPTION
    Controller/skeleton for the supplied EXO migration scripts. Runs every child script
    in PowerShell 7.1+ processes, keeps batch evidence, supports T-14/T-10/T-4/T-0,
    and uses explicit human approval gates for destructive/production steps.

    IMPORTANT:
    - This controller does not rewrite the migration logic in child scripts.
    - Several child scripts still show their own file/folder dialogs.
    - Runbook field population is intentionally pending the user's template and
      activity-to-column mapping. Mapping CSV/TXT schema matches user samples. Simulation generates fictional mock Preflight valid users automatically; production requires a real Preflight export.
    - Verify all scripts in a non-production test batch before production use.
    v9.0 (T-0 only; T-14/T-10/T-4 unchanged):
    - T-0 runs as a DAG with a dynamic ready-queue, a runspace pool for in-process steps and
      async child windows (submit + status polling) for tenant steps.
    - Compatibility & readiness check incl. target PIM role activation and expiry.
    - One machine-wide sign-in lock with an 8 s gap; admin UPN pre-filled (MFA approval only).
    - Teams channel alerts (Workflows webhook) for every step, sign-in and MFA number (OCR of the
      10-second screenshots); Outlook email for milestones.
    - ODB provisioning check (bulk) -> 1st party (not provisioned) / 3rd party (provisioned)
      migrate + monitor mapping files; post-forwarding check on the source tenant.
    - Fills the Migration Factory rows of the runbook's Cutover Tasks sheet.
    - Settings: Config\T0-Config.json (sample written on first run).
#>

[CmdletBinding()]
param(
    [string]$ProjectRoot = $PSScriptRoot,
    [string]$NotificationRecipient = 'anusha.guddati@agyom.com',
    # Safety default: child migration scripts are NOT executed unless -ExecuteScripts is supplied.
    [switch]$ExecuteScripts,
    [ValidateRange(1,240)][int]$CutoverMonitorMinutes = 60,
    [ValidateRange(15,900)][int]$CutoverPollSeconds = 60,
    [ValidateRange(1,240)][int]$CutoverEmailIntervalMinutes = 15,
    [ValidateRange(1,15)][int]$DelegationLaunchGapSeconds = 3,
    # ---- T-0 engine (v10.3) ----
    # T0 (default) starts straight in the T-0 cutover; Full shows the original T-14/T-10/T-4/T-0 menu.
    [ValidateSet('T0','Full')][string]$Mode = 'T0',
    [string]$TeamsWebhookUrl,
    [string]$T0ConfigPath,
    [ValidateRange(5,30)][int]$AuthStaggerSeconds = 8,
    [ValidateRange(5,120)][int]$ScreenshotIntervalSeconds = 10
)
$script:T0BoundParams = @($PSBoundParameters.Keys)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# --------------------------- Global paths ---------------------------
$ProjectRoot = [IO.Path]::GetFullPath($ProjectRoot)
$script:Paths = @{
    Scripts       = Join-Path $ProjectRoot 'Scripts'
    Config        = Join-Path $ProjectRoot 'Config'
    Templates     = Join-Path $ProjectRoot 'Templates'
    Batches       = [Environment]::GetFolderPath('Desktop')
    Exo           = Join-Path $ProjectRoot 'Scripts\EXO Migration'
    BatchCreation   = Join-Path $ProjectRoot 'Scripts\EXO Migration\Batch Creation'
    Preflight       = Join-Path $ProjectRoot 'Scripts\EXO Migration\Preflight'
    Preload         = Join-Path $ProjectRoot 'Scripts\EXO Migration\Preload'
    InProgress      = Join-Path $ProjectRoot 'Scripts\EXO Migration\InProgress'
    Removals        = Join-Path $ProjectRoot 'Scripts\EXO Migration\Removals'
    Unclassified    = Join-Path $ProjectRoot 'Scripts\EXO Migration\Unclassified - Review Only'
    Delegations   = Join-Path $ProjectRoot 'Scripts\EXO Migration\Delegations'
    Cutover       = Join-Path $ProjectRoot 'Scripts\EXO Migration\Cutover'
    Reports       = Join-Path $ProjectRoot 'Scripts\EXO Migration\Reports'
}
$script:RunHistory = [Collections.Generic.List[object]]::new()
$script:CurrentBatch = $null
$script:CurrentBatchRoot = $null
$script:Timeline = $null
$script:PwshPath = $null
$script:T0MappingJob = $null
$script:MassTag = $null
$script:RegionTag = $null
$script:WorkspaceDate = $null

# --------------------------- Utilities ---------------------------
function Write-Log {
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('INFO','WARN','ERROR','SUCCESS')][string]$Level = 'INFO'
    )
    $stamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "$stamp [$Level] $Message"
    $colour = switch ($Level) {
        'INFO'    { 'Gray' }
        'WARN'    { 'Yellow' }
        'ERROR'   { 'Red' }
        'SUCCESS' { 'Green' }
    }
    Write-Host $line -ForegroundColor $colour
    if ($script:CurrentBatchRoot) {
        $logDir = Join-Path $script:CurrentBatchRoot '02 - Logs'
        New-Item -ItemType Directory -Path $logDir -Force | Out-Null
        Add-Content -LiteralPath (Join-Path $logDir 'Orchestrator.log') -Value $line
    }
}

function Read-Choice {
    param(
        [Parameter(Mandatory)][string]$Prompt,
        [Parameter(Mandatory)][string[]]$Allowed
    )
    while ($true) {
        $answer = (Read-Host $Prompt).Trim()
        if ($Allowed -contains $answer) { return $answer }
        Write-Host "Invalid choice. Enter: $($Allowed -join ', ')" -ForegroundColor Yellow
    }
}

function Get-PowerShell7Path {
    $cmd = Get-Command pwsh.exe -ErrorAction SilentlyContinue
    if (-not $cmd) { $cmd = Get-Command pwsh -ErrorAction SilentlyContinue }
    if (-not $cmd) {
        throw 'PowerShell 7.1+ (pwsh.exe) was not found. Install PowerShell 7.1 or later and reopen the terminal.'
    }
    $exe = $cmd.Source
    $versionText = & $exe -NoLogo -NoProfile -Command '$PSVersionTable.PSVersion.ToString()' 2>$null
    $version = [version]($versionText | Select-Object -Last 1)
    if ($version -lt [version]'7.1') {
        throw "Found PowerShell $version at $exe. PowerShell 7.1 or later is required."
    }
    $script:PwshPath = $exe
    Write-Log "Using PowerShell $version at $exe" 'SUCCESS'
    return $exe
}

function Initialize-ProjectFolders {
    foreach ($path in $script:Paths.Values) {
        New-Item -ItemType Directory -Path $path -Force | Out-Null
    }
}

function Find-UploadedScript {
    param([Parameter(Mandatory)][string]$FileName)
    $expected = Join-Path $ProjectRoot $FileName
    if (Test-Path -LiteralPath $expected -PathType Leaf) { return $expected }

    $found = Get-ChildItem -LiteralPath $ProjectRoot -Filter $FileName -File -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -notmatch '[\\/]Batches[\\/]' } |
        Select-Object -First 1
    if ($found) { return $found.FullName }
    return $null
}

function Install-ScriptIntoStructure {
    param(
        [Parameter(Mandatory)][string]$FileName,
        [Parameter(Mandatory)][string]$DestinationFolder
    )
    $destination = Join-Path $DestinationFolder $FileName
    if (Test-Path -LiteralPath $destination -PathType Leaf) { return $destination }

    $source = Find-UploadedScript -FileName $FileName
    if (-not $source) {
        Write-Log "Script not found: $FileName. Expected under $DestinationFolder or project root." 'WARN'
        return $null
    }
    if ([IO.Path]::GetFullPath($source) -ne [IO.Path]::GetFullPath($destination)) {
        Copy-Item -LiteralPath $source -Destination $destination -Force
        Write-Log "Placed $FileName in $DestinationFolder" 'SUCCESS'
    }
    return $destination
}

function Initialize-ScriptCatalog {
    $script:Catalog = @{
        BatchCreation = Install-ScriptIntoStructure -FileName '1st Party Batch Creation 1.ps1' -DestinationFolder $script:Paths.BatchCreation
        Preflight     = Install-ScriptIntoStructure -FileName 'Preflight-Checks_Updated.ps1' -DestinationFolder $script:Paths.Preflight
        # User explicitly designated Migrateusers-EXO as the T-14 Preload activity.
        # Display name remains Preload; the original filename is preserved.
        Preload       = Install-ScriptIntoStructure -FileName 'Migrateusers-EXO 1 4 2.ps1' -DestinationFolder $script:Paths.Preload
        InProgress    = Install-ScriptIntoStructure -FileName '1.newinprogressexo.ps1' -DestinationFolder $script:Paths.InProgress
        Removals      = Install-ScriptIntoStructure -FileName '1st Party Removals.ps1' -DestinationFolder $script:Paths.Removals
        ExoReports    = Install-ScriptIntoStructure -FileName 'exocutover.1.ps1' -DestinationFolder $script:Paths.Reports
    }
    if (-not $script:Catalog.ExoReports) { $script:Catalog.ExoReports = Install-ScriptIntoStructure -FileName '2.exocutover 1.ps1' -DestinationFolder $script:Paths.Reports }
    # Allow the supplied report script to retain its exact name if it has a suffix/version.
    if (-not $script:Catalog.ExoReports) {
        $reportCandidate = Get-ChildItem -LiteralPath $ProjectRoot -File -Recurse -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -like 'exocutover.1*' -and $_.FullName -notmatch '[\\/]Batches[\\/]' } | Select-Object -First 1
        if ($reportCandidate) {
            $reportDestination = Join-Path $script:Paths.Reports $reportCandidate.Name
            if ([IO.Path]::GetFullPath($reportCandidate.FullName) -ne [IO.Path]::GetFullPath($reportDestination)) { Copy-Item -LiteralPath $reportCandidate.FullName -Destination $reportDestination -Force }
            $script:Catalog.ExoReports = $reportDestination
        }
    }
}

# The four top-level output folders are fixed. A single MASS/region/date workspace is
# shared by all timeline stages. Exchange batch identity is bound separately for safety.
function Initialize-MassWorkspace {
    while ($true) {
        $rawMass = (Read-Host 'Enter MASS number (example: 031 or MASS031)').Trim().ToUpperInvariant()
        if ($rawMass -match '^(?:MASS)?([0-9]{1,8})$') { $script:MassTag = 'MASS' + $Matches[1]; break }
        Write-Host 'Invalid MASS number. Use digits or MASS followed by digits.' -ForegroundColor Yellow
    }
    Write-Host "Select region: 1. AMERICAS   2. EU   3. INDIA"
    $selection = Read-Choice -Prompt 'Region' -Allowed @('1','2','3')
    $regionMap = @{ '1'='AMERICAS'; '2'='EU'; '3'='INDIA' }
    $script:RegionTag = $regionMap[$selection]
    $script:WorkspaceDate = Get-Date -Format 'yyyyMMdd'
    $baseName = "$($script:MassTag)-$($script:RegionTag)-$($script:WorkspaceDate)"
    $basePath = Join-Path $script:Paths.Batches $baseName
    $selected = $basePath
    if (Test-Path -LiteralPath $basePath -PathType Container) {
        Write-Host "Workspace already exists: $basePath" -ForegroundColor Yellow
        $decision = Read-Choice -Prompt '1. Resume workspace   2. Create separate run' -Allowed @('1','2')
        if ($decision -eq '2') {
            $suffix = Get-Date -Format 'HHmmss'
            $selected = Join-Path $script:Paths.Batches "$baseName-$suffix"
            $index = 1
            while (Test-Path -LiteralPath $selected) {
                $selected = Join-Path $script:Paths.Batches "$baseName-$suffix-$index"
                $index++
            }
        }
    }
    $script:CurrentBatchRoot = $selected
    foreach ($folder in @('01 - Timelines','02 - Logs','03 - Scripts Base','04 - Runbooks')) {
        New-Item -ItemType Directory -Path (Join-Path $selected $folder) -Force | Out-Null
    }
    $timelines = @{
        'T-14' = @('Batch Creation','Preflight','Preload','Screenshots')
        'T-10' = @('InProgress','Screenshots')
        'T-4'  = @('InProgress','Screenshots')
        'T-0'  = @('InProgress','Preflight','EXO Reports','Delegations','Screenshots','Removals','Mapping Files')
    }
    foreach ($time in $timelines.Keys) {
        foreach ($stage in $timelines[$time]) {
            New-Item -ItemType Directory -Path (Join-Path $selected "01 - Timelines\$time\$stage") -Force | Out-Null
        }
    }
    New-Item -ItemType Directory -Path (Join-Path $selected '02 - Logs\System') -Force | Out-Null
    if ($PSCommandPath -and (Test-Path -LiteralPath $PSCommandPath -PathType Leaf)) {
        $controllerCopy = Join-Path $selected ('03 - Scripts Base\' + [IO.Path]::GetFileName($PSCommandPath))
        Copy-Item -LiteralPath $PSCommandPath -Destination $controllerCopy -Force
    }
    # Existing template is copied centrally, never fabricated.
    foreach ($ext in @('xlsx','xlsm','docx','doc')) {
        $template = Join-Path $script:Paths.Templates "Runbook-Template.$ext"
        if (Test-Path -LiteralPath $template -PathType Leaf) {
            Copy-Item -LiteralPath $template -Destination (Join-Path $selected '04 - Runbooks') -Force
            break
        }
    }
    Write-Log "Workspace ready: $selected" 'SUCCESS'
    Write-Host "Master folder: $selected" -ForegroundColor Cyan
}

function New-BatchWorkspace {
    param([Parameter(Mandatory)][string]$BatchName)
    if ($BatchName -notmatch '^[A-Za-z0-9._-]{2,100}$') { throw 'Invalid Exchange batch identity.' }
    $match = [regex]::Match($BatchName, '(?i)MASS[0-9]+')
    if ($match.Success -and $match.Value.ToUpperInvariant() -ne $script:MassTag) {
        throw "Batch $BatchName belongs to $($match.Value), not selected $($script:MassTag). Choose the correct workspace."
    }
    if (-not $match.Success -and $ExecuteScripts) { throw 'Production batch identity must include the selected MASS identifier.' }
    $metadata = Join-Path $script:CurrentBatchRoot '02 - Logs\System\Workspace-Identity.json'
    if (Test-Path -LiteralPath $metadata -PathType Leaf) {
        $saved = Get-Content -LiteralPath $metadata -Raw | ConvertFrom-Json
        if ($saved.Mass -ne $script:MassTag -or $saved.Region -ne $script:RegionTag -or $saved.Batch -ne $BatchName) {
            throw 'Existing workspace belongs to a different MASS/region/Exchange batch. Do not reuse its cutover state.'
        }
    } else {
        [pscustomobject]@{ Mass=$script:MassTag; Region=$script:RegionTag; Batch=$BatchName; Created=(Get-Date).ToString('o') } |
            ConvertTo-Json | Set-Content -LiteralPath $metadata -Encoding UTF8
    }
    if ($script:CurrentBatch -ne $BatchName) {
        $script:T0MappingResult = $null
        $script:T0DelegationOpened = $false
        $script:T0MappingJob = $null
    }
    $script:CurrentBatch = $BatchName
    # Make a stable copy of every available child script within this batch workspace.
    foreach ($key in $script:Catalog.Keys) {
        $source = $script:Catalog[$key]
        if ($source -and (Test-Path -LiteralPath $source -PathType Leaf)) {
            $copy = Join-Path $script:CurrentBatchRoot ("03 - Scripts Base\" + [IO.Path]::GetFileName($source))
            if (-not (Test-Path -LiteralPath $copy)) { Copy-Item -LiteralPath $source -Destination $copy }
        }
    }
    Write-Log "Exchange batch selected: $BatchName" 'SUCCESS'
}

function Save-DesktopScreenshot {
    param(
        [Parameter(Mandatory)][string]$Label,
        [Parameter(Mandatory)][string]$Status
    )
    try {
        if (-not $IsWindows) { throw 'Desktop screenshots are supported only on Windows.' }
        Add-Type -AssemblyName System.Drawing
        $b = Get-T0ScreenBounds
        $bitmap = [System.Drawing.Bitmap]::new([int]$b.W, [int]$b.H)
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        $graphics.CopyFromScreen([int]$b.X, [int]$b.Y, 0, 0, $bitmap.Size)
        $safeLabel = $Label -replace '[^A-Za-z0-9._-]','_'
        $file = '{0}_{1}_{2}.png' -f (Get-Date -Format 'yyyyMMdd_HHmmss'),$safeLabel,$Status
        New-Item -ItemType Directory -Path (Join-Path $script:CurrentBatchRoot ('01 - Timelines\' + ($script:Timeline ?? 'T-0') + '\Screenshots')) -Force | Out-Null
        $path = Join-Path (Join-Path $script:CurrentBatchRoot ('01 - Timelines\' + ($script:Timeline ?? 'T-0') + '\Screenshots')) $file
        $bitmap.Save($path,[Drawing.Imaging.ImageFormat]::Png)
        $graphics.Dispose(); $bitmap.Dispose()
        Write-Log "Desktop screenshot saved: $path" 'INFO'
    }
    catch {
        Write-Log "Screenshot could not be captured ($Label): $($_.Exception.Message)" 'WARN'
    }
}

function Confirm-ScriptTargetConfiguration {
    param([Parameter(Mandatory)][string]$Name,[Parameter(Mandatory)][string]$Path)
    $content = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
    $markers = @('nttdata','nttdatagroup','poornima.srivastava','global.ntt','everisgroup','NTT DATA')
    $hits = @($markers | Where-Object { $content -match [regex]::Escape($_) })
    if ($hits.Count -gt 0) {
        Write-Host "`nWARNING: $Name contains tenant/customer-specific hard-coded values:" -ForegroundColor Red
        Write-Host ($hits -join ', ') -ForegroundColor Yellow
        Write-Host 'The original customer configuration will be preserved; this orchestrator will not replace tenant IDs or UPNs.' -ForegroundColor Yellow
        if (-not $ExecuteScripts) {
            Write-Log "$Name contains customer-specific values. Safe dry-run mode: child script will NOT be executed." 'WARN'
            return $true
        }
        Write-Host 'EXECUTION MODE IS ENABLED. This may connect to or write data in the configured customer environment.' -ForegroundColor Red
        $approval = Read-Host 'Type RUN only if you are authorized and have verified every tenant, account, endpoint and path'
        if ($approval -cne 'RUN') {
            Write-Log "$Name blocked: target configuration was not explicitly approved." 'WARN'
            return $false
        }
    }
    return $true
}

function Invoke-MigrationScript {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Path,
        [switch]$Wait
    )
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Write-Log "$Name script missing: $Path" 'ERROR'
        return $null
    }
    if (-not (Confirm-ScriptTargetConfiguration -Name $Name -Path $Path)) {
        return $null
    }

    New-Item -ItemType Directory -Path (Join-Path $script:CurrentBatchRoot '02 - Logs') -Force | Out-Null
    $stageLog = Join-Path (Join-Path $script:CurrentBatchRoot '02 - Logs') "$Name`_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
    $start = Get-Date

    if (-not $ExecuteScripts) {
        $dryResult = [pscustomobject]@{
            Name=$Name; Path=$Path; PID=$null; ExitCode=0
            Status='DRY_RUN'; Started=$start; Finished=Get-Date; Log=$stageLog
        }
        $script:RunHistory.Add($dryResult)
        "DRY RUN ONLY. Child script was inspected but NOT executed: $Path" |
            Set-Content -LiteralPath $stageLog -Encoding UTF8
        Write-Log "DRY RUN: would launch $Name using PowerShell 7: $Path. No child code was executed." 'WARN'
        Save-DesktopScreenshot -Label $Name -Status 'DRY_RUN'
        return $dryResult
    }

    Write-Log "Launching $Name using PowerShell 7: $Path" 'INFO'
    $stage = if ($Name -match 'Reports') {'EXO Reports'} elseif ($Name -match 'Batch-Creation') {'Batch Creation'} elseif ($Name -match 'Preflight') {'Preflight'} elseif ($Name -match 'InProgress') {'InProgress'} elseif ($Name -match 'Preload') {'Preload'} elseif ($Name -match 'Removals') {'Removals'} else {'Cutover'}
    $outputTimeline = if ($stage -eq 'EXO Reports') { 'T-0' } else { $script:Timeline ?? 'T-14' }
    $stageDir = Join-Path $script:CurrentBatchRoot ("01 - Timelines\$outputTimeline\$stage")
    New-Item -ItemType Directory -Path $stageDir -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $script:CurrentBatchRoot '03 - Scripts Base') -Force | Out-Null
    $copy = Join-Path (Join-Path $script:CurrentBatchRoot '03 - Scripts Base') ("{0}_{1}" -f $Name, [IO.Path]::GetFileName($Path))
    Copy-Item -LiteralPath $Path -Destination $copy -Force
    $wrapper = Join-Path (Join-Path $script:CurrentBatchRoot '03 - Scripts Base') "$Name-Runner.ps1"
    # Child process transcript, not just the parent-process event log.
    $wrapperText = @'
param([string]$ChildScript,[string]$TranscriptPath,[string]$OutputFolder)
$ErrorActionPreference = 'Stop'
$env:EXO_CUTOVER_OUTPUT = $OutputFolder
try {
    Start-Transcript -LiteralPath $TranscriptPath -Force | Out-Null
    Write-Host "Recommended output folder: $OutputFolder" -ForegroundColor Cyan
    Write-Host 'If the original script opens a folder picker, select this output folder.' -ForegroundColor Yellow
    & $ChildScript
    if (-not $?) { throw 'Child script ended unsuccessfully.' }
    exit 0
} catch {
    Write-Error $_
    exit 1
} finally { try { Stop-Transcript | Out-Null } catch {} }
'@
    Set-Content -LiteralPath $wrapper -Value $wrapperText -Encoding utf8
    $args = @('-NoLogo','-NoProfile','-ExecutionPolicy','Bypass','-File', ('"' + $wrapper + '"'), '-ChildScript', ('"' + $Path + '"'), '-TranscriptPath', ('"' + $stageLog + '"'), '-OutputFolder', ('"' + $stageDir + '"'))
    try {
        $proc = Start-Process -FilePath $script:PwshPath -ArgumentList $args `
            -WorkingDirectory (Split-Path -Parent $Path) -PassThru -WindowStyle Normal
        if ($Wait) {
            $proc.WaitForExit()
            $proc.Refresh()
            $status = if ($proc.ExitCode -eq 0) { 'SUCCESS' } else { 'FAILED' }
            $result = [pscustomobject]@{
                Name=$Name; Path=$Path; PID=$proc.Id; ExitCode=$proc.ExitCode
                Status=$status; Started=$start; Finished=Get-Date; Log=$stageLog
            }
            $script:RunHistory.Add($result)
            Write-Log "$Name finished with exit code $($proc.ExitCode)" $(if ($status -eq 'SUCCESS') { 'SUCCESS' } else { 'ERROR' })
            Save-DesktopScreenshot -Label $Name -Status $status
            return $result
        }
        return [pscustomobject]@{ Name=$Name; Path=$Path; Process=$proc; PID=$proc.Id; Started=$start; Log=$stageLog }
    }
    catch {
        Write-Log "Could not launch $Name`: $($_.Exception.Message)" 'ERROR'
        Save-DesktopScreenshot -Label $Name -Status 'LAUNCH_FAILED'
        return $null
    }
}

function Wait-ParallelJobs {
    param([Parameter(Mandatory)][object[]]$Jobs)

    # Dry-run result objects intentionally have no Process property. Treat them as
    # already-completed simulation results instead of dereferencing a missing property.
    $pending = [Collections.Generic.List[object]]::new()
    $completed = [Collections.Generic.List[object]]::new()

    foreach ($job in $Jobs) {
        if ($null -eq $job) { continue }
        $processProperty = $job.PSObject.Properties['Process']
        if ($null -ne $processProperty -and $null -ne $processProperty.Value) {
            $pending.Add($job)
        }
        else {
            $completed.Add($job)
        }
    }

    while ($pending.Count -gt 0) {
        foreach ($job in @($pending.ToArray())) {
            $process = $job.PSObject.Properties['Process'].Value
            $process.Refresh()
            if ($process.HasExited) {
                $code = $process.ExitCode
                $status = if ($code -eq 0) { 'SUCCESS' } else { 'FAILED' }
                $result = [pscustomobject]@{
                    Name=$job.Name; Path=$job.Path; PID=$job.PID; ExitCode=$code
                    Status=$status; Started=$job.Started; Finished=Get-Date; Log=$job.Log
                }
                $script:RunHistory.Add($result)
                $completed.Add($result)
                Write-Log "$($job.Name) finished with exit code $code" $(if ($status -eq 'SUCCESS') { 'SUCCESS' } else { 'ERROR' })
                Save-DesktopScreenshot -Label $job.Name -Status $status
                [void]$pending.Remove($job)
            }
        }
        if ($pending.Count -gt 0) { Start-Sleep -Seconds 2 }
    }

    return @($completed.ToArray())
}

function Confirm-Runbook {
    param([Parameter(Mandatory)][string]$Timeline)
    $answer = Read-Choice -Prompt "Would you like to create/update the $Timeline runbook copy now? (Y/N)" -Allowed @('Y','N')
    if ($answer -eq 'N') {
        Write-Log "$Timeline runbook deferred by operator." 'WARN'
        return
    }
    $templateCandidates = @(
        (Join-Path $script:CurrentBatchRoot '04 - Runbooks\Runbook-Template.xlsx'),
        (Join-Path $script:Paths.Templates 'Runbook-Template.xlsx'),
        (Join-Path $script:CurrentBatchRoot '04 - Runbooks\Runbook-Template.xlsm'),
        (Join-Path $script:Paths.Templates 'Runbook-Template.xlsm'),
        (Join-Path $script:CurrentBatchRoot '04 - Runbooks\Runbook-Template.docx'),
        (Join-Path $script:Paths.Templates 'Runbook-Template.docx'),
        (Join-Path $script:CurrentBatchRoot '04 - Runbooks\Runbook-Template.doc'),
        (Join-Path $script:Paths.Templates 'Runbook-Template.doc')
    )
    $template = $templateCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $template) {
        Write-Log 'Runbook template not supplied yet. Put Runbook-Template.xlsx/.xlsm/.docx in the package Templates folder or workspace 04 - Runbooks; no empty or invented template was created.' 'WARN'
        return
    }
    $destFolder = Join-Path (Join-Path $script:CurrentBatchRoot '04 - Runbooks') $Timeline
    New-Item -ItemType Directory -Path $destFolder -Force | Out-Null
    $extension = [IO.Path]::GetExtension($template)
    $dest = Join-Path $destFolder "$($script:CurrentBatch)_$Timeline`_Runbook$extension"
    if (Test-Path -LiteralPath $dest) { Write-Log "Existing runbook preserved: $dest" 'WARN'; return }
    Copy-Item -LiteralPath $template -Destination $dest
    Write-Log "Runbook template copied for ${Timeline}: $dest. Cell population awaits your activity-to-column mapping." 'SUCCESS'
    Save-DesktopScreenshot -Label "$Timeline-Runbook-Copy" -Status 'CREATED'
}

function Send-ExecutionEmail {
    param([Parameter(Mandatory)][string]$Timeline)
    # Include only records belonging to this timeline, not all stages across the batch.
    $timelineHistory = @($script:RunHistory | Where-Object {
        if ($Timeline -eq 'T-0') { $_.Name -like 'T0-*' }
        else { $_.Name -like "$($Timeline.Replace('-',''))-*" }
    })
    $summaryRows = @($timelineHistory | ForEach-Object {
        [pscustomobject]@{ Activity = [string]$_.Name; Result = [string]$_.Status; ExitCode = [string]$_.ExitCode }
    })
    if ($summaryRows.Count -eq 0) {
        $state = Get-TimelineState -Timeline $Timeline
        $summaryRows = @($state.Completed.Keys | Sort-Object | ForEach-Object {
            [pscustomobject]@{ Activity = [string]$_; Result = [string]$state.Completed[$_]; ExitCode = '-' }
        })
    }
    if ($summaryRows.Count -eq 0) { $summaryRows = @([pscustomobject]@{ Activity = 'Timeline'; Result = 'No validated activity results'; ExitCode = '-' }) }
    $tableText = ($summaryRows | Format-Table Activity,Result,ExitCode -AutoSize | Out-String).Trim()
    $body = @"
M365 MIGRATION - TIMELINE SUMMARY
Batch: $script:CurrentBatch
Timeline: $Timeline
Checked: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')

$tableText

Evidence location: $script:CurrentBatchRoot
NOTE: Script completion alone does not validate mailbox migration success.
"@
    # Write an audit preview even in simulation; do not send email in simulation.
    $mailDir = Join-Path $script:CurrentBatchRoot '02 - Logs\Email'
    New-Item -ItemType Directory -Path $mailDir -Force | Out-Null
    $summaryPath = Join-Path $mailDir ("{0}-{1}-TimelineSummary.txt" -f $script:CurrentBatch,$Timeline)
    $body | Set-Content -LiteralPath $summaryPath -Encoding UTF8
    if (-not $ExecuteScripts) {
        Write-Log "[SIMULATION] $Timeline email summary preview created: $summaryPath. No email sent." 'WARN'
        return
    }
    try {
        if (-not $IsWindows) { throw 'Outlook COM email requires Windows.' }
        $outlook = New-Object -ComObject Outlook.Application
        $mail = $outlook.CreateItem(0)
        $mail.To = $NotificationRecipient
        $mail.Subject = "M365 Migration | $script:CurrentBatch | $Timeline summary"
        $mail.Body = $body
        $scopes = if ($Timeline -eq 'T-0') {
            @('01 - Timelines\T-0\Preflight','01 - Timelines\T-0\InProgress','01 - Timelines\T-0\Removals','01 - Timelines\T-0\EXO Reports','04 - Runbooks\T-0')
        } else { @("01 - Timelines\$Timeline", "04 - Runbooks\$Timeline") }
        $candidates = foreach ($scope in $scopes) {
            $p = Join-Path $script:CurrentBatchRoot $scope
            if (Test-Path -LiteralPath $p) {
                Get-ChildItem -LiteralPath $p -Recurse -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.Extension -in @('.csv','.xlsx','.xlsm','.pdf','.txt') -and $_.Length -gt 0 -and $_.Length -le 5MB -and $_.Name -notmatch '(?i)preview|mock|simulation' } |
                    Sort-Object LastWriteTime -Descending | Select-Object -First 3
            }
        }
        # A maximum of six useful attachments; no blanket log/script/screenshot attachment.
        foreach ($file in @($candidates | Sort-Object FullName -Unique | Sort-Object LastWriteTime -Descending | Select-Object -First 6)) {
            try { [void]$mail.Attachments.Add($file.FullName) } catch { Write-Log "Attachment skipped: $($file.Name): $($_.Exception.Message)" 'WARN' }
        }
        $mail.Send()
        Write-Log "Timeline summary email sent for $Timeline to $NotificationRecipient" 'SUCCESS'
    } catch { Write-Log "Timeline $Timeline email not sent: $($_.Exception.Message)" 'ERROR' }
}

function Get-TimelineStatePath {
    param([Parameter(Mandatory)][string]$Timeline)
    $stateFolder = Join-Path $script:CurrentBatchRoot '02 - Logs\System'
    New-Item -ItemType Directory -Path $stateFolder -Force | Out-Null
    return (Join-Path $stateFolder "$Timeline-state.json")
}

function Get-TimelineState {
    param([Parameter(Mandatory)][string]$Timeline)
    $path = Get-TimelineStatePath -Timeline $Timeline
    if (Test-Path -LiteralPath $path) {
        try { return (Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -AsHashtable) }
        catch { throw "Cannot read saved state for $Timeline. Manual recovery required to avoid duplicate cutover operations: $($_.Exception.Message)" }
    }
    return @{ Completed = @{}; Updated = (Get-Date).ToString('o') }
}

function Set-TimelineActivityState {
    param([string]$Timeline,[string]$Activity,[string]$Status)
    $state = Get-TimelineState -Timeline $Timeline
    if ($Status -eq 'DRY_RUN') { Write-Log "Simulation only: $Timeline/$Activity NOT marked completed." 'WARN'; return }; $state.Completed[$Activity] = $Status
    $state.Updated = (Get-Date).ToString('o')
    $statePath = Get-TimelineStatePath -Timeline $Timeline; $temporary = "$statePath.tmp"; $state | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $temporary -Encoding UTF8; Move-Item -LiteralPath $temporary -Destination $statePath -Force
    Write-Log "Saved progress: $Timeline / $Activity = $Status" 'INFO'
}

function Get-ResumeSelection {
    param([string]$Timeline,[string[]]$Activities)
    $state = Get-TimelineState -Timeline $Timeline
    $done = @($Activities | Where-Object { $state.Completed.ContainsKey($_) -and $state.Completed[$_] -in @('SUCCESS','DRY_RUN') })
    if ($done.Count -eq 0) { return @($Activities) }
    Write-Host "`nPreviously completed for $Timeline`: $($done -join ', ')" -ForegroundColor Yellow
    Write-Host '1. Continue from the first incomplete activity'
    Write-Host '2. Select a specific activity to rerun'
    Write-Host '3. Rerun all activities'
    $mode = Read-Choice -Prompt 'Resume choice' -Allowed @('1','2','3')
    if ($mode -eq '3') { return @($Activities) }
    if ($mode -eq '2') {
        for ($i=0; $i -lt $Activities.Count; $i++) { Write-Host "$($i+1). $($Activities[$i])" }
        $valid = @(); for ($i=1; $i -le $Activities.Count; $i++) { $valid += [string]$i }
        $idx = [int](Read-Choice -Prompt 'Select activity number to rerun' -Allowed $valid) - 1
        return @($Activities[$idx])
    }
    return @($Activities | Where-Object { $_ -notin $done })
}

function Start-DelegationHelperWindow {
    param([string]$BatchName)
    New-Item -ItemType Directory -Path (Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Delegations') -Force | Out-Null
    $helper = Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Delegations\Delegation-Helper.ps1'
    $helperText = @'
param(
    [string]$BatchName,
    [switch]$ExecuteDelegations,
    [string]$LogPath
)
$ErrorActionPreference = 'Stop'
function Write-DelegationLog([string]$Message,[string]$Level='INFO') {
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [$Level] $Message"
    Write-Host $line
    if ($LogPath) { Add-Content -LiteralPath $LogPath -Value $line }
}
Write-Host "T-0 DELEGATION WORKBENCH — Batch: $BatchName" -ForegroundColor Cyan
Write-Host 'This window is independent. Keep it open until delegation work is finished.' -ForegroundColor Yellow
Write-Host 'Exchange Online connection is established only when you confirm APPLY, not while this window is idle.' -ForegroundColor DarkGray
while ($true) {
    Write-Host ''
    Write-Host '1. Full Access   2. Send As   3. Send on Behalf   0. Close this window'
    $choice = (Read-Host 'Select delegation type').Trim()
    if ($choice -eq '0') { break }
    $typeMap = @{ '1'='FullAccess'; '2'='SendAs'; '3'='SendOnBehalf' }
    if (-not $typeMap.ContainsKey($choice)) { Write-Host 'Invalid choice.' -ForegroundColor Yellow; continue }
    $mapped = @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter "*Delegations-$($typeMap[$choice])-Target.csv" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
    $csv = $null
    if ($mapped.Count) {
        Write-Host "Prepared from Preflight (mapped to TARGET addresses):" -ForegroundColor Cyan
        for ($i = 0; $i -lt $mapped.Count; $i++) { Write-Host ("  {0}. {1} ({2} rows)" -f ($i + 1), $mapped[$i].Name, @(Import-Csv -LiteralPath $mapped[$i].FullName).Count) }
        $pick = (Read-Host 'Press Enter for file 1, type a number, or paste another CSV path').Trim().Trim('"')
        if (-not $pick) { $csv = $mapped[0].FullName } elseif ($pick -match '^\d+$' -and [int]$pick -ge 1 -and [int]$pick -le $mapped.Count) { $csv = $mapped[[int]$pick - 1].FullName } else { $csv = $pick }
    } else { $csv = (Read-Host 'Enter full path to the delegation CSV').Trim().Trim('"') }
    if (-not (Test-Path -LiteralPath $csv -PathType Leaf)) { Write-Host 'CSV not found.' -ForegroundColor Red; continue }
    try {
        $rows = @(Import-Csv -LiteralPath $csv -ErrorAction Stop)
        if ($rows.Count -eq 0) { throw 'CSV contains no data rows.' }
        $headers = @($rows[0].PSObject.Properties.Name)
        $mailboxColumn = @('Mailbox','MailboxIdentity','SharedMailbox','Identity','PrimarySmtpAddress') | Where-Object { $_ -in $headers } | Select-Object -First 1
        $delegateColumn = @('Delegate','DelegateUPN','Trustee','User','UserPrincipalName','Member') | Where-Object { $_ -in $headers } | Select-Object -First 1
        if (-not $mailboxColumn) { $mailboxColumn = Read-Host "Enter the mailbox column name. CSV columns: $($headers -join ', ')" }
        if (-not $delegateColumn) { $delegateColumn = Read-Host "Enter the delegate column name. CSV columns: $($headers -join ', ')" }
        if ($mailboxColumn -notin $headers -or $delegateColumn -notin $headers) { throw 'The selected mailbox/delegate column does not exist in the CSV.' }
        Write-Host "Validated $($rows.Count) rows for $($typeMap[$choice])." -ForegroundColor Green
        $confirm = (Read-Host 'Proceed with these delegation entries? Type APPLY to confirm').Trim()
        if ($confirm -cne 'APPLY') { Write-DelegationLog 'Operator cancelled delegation apply.' 'WARN'; continue }
        if (-not $ExecuteDelegations) {
            Write-DelegationLog "DRY RUN: validated $($rows.Count) $($typeMap[$choice]) rows from $csv. No permissions changed." 'WARN'
            continue
        }
        if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) { throw 'ExchangeOnlineManagement module is missing. Install it before applying delegations.' }
        Import-Module ExchangeOnlineManagement -ErrorAction Stop
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null
        if (-not (Get-Command Add-MailboxPermission -ErrorAction SilentlyContinue)) { throw 'Exchange Online cmdlets are unavailable after connection.' }
        $success = 0; $failed = 0
        foreach ($row in $rows) {
            $mailbox = [string]$row.$mailboxColumn
            $delegate = [string]$row.$delegateColumn
            if ([string]::IsNullOrWhiteSpace($mailbox) -or [string]::IsNullOrWhiteSpace($delegate)) {
                $failed++; Write-DelegationLog 'Skipped row with empty mailbox or delegate.' 'ERROR'; continue
            }
            try {
                switch ($typeMap[$choice]) {
                    'FullAccess' { Add-MailboxPermission -Identity $mailbox -User $delegate -AccessRights FullAccess -InheritanceType All -AutoMapping:$false -Confirm:$false -ErrorAction Stop | Out-Null }
                    'SendAs' { Add-RecipientPermission -Identity $mailbox -Trustee $delegate -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null }
                    'SendOnBehalf' { Set-Mailbox -Identity $mailbox -GrantSendOnBehalfTo @{Add=$delegate} -ErrorAction Stop }
                }
                $success++; Write-DelegationLog "Applied $($typeMap[$choice]) : $delegate -> $mailbox" 'SUCCESS'
            } catch { $failed++; Write-DelegationLog "FAILED $($typeMap[$choice]) : $delegate -> $mailbox : $($_.Exception.Message)" 'ERROR' }
        }
        Write-DelegationLog "Delegation run finished. Success=$success Failed=$failed" $(if ($failed) {'WARN'} else {'SUCCESS'})
    } catch { Write-DelegationLog $_.Exception.Message 'ERROR' }
}
Write-DelegationLog 'Delegation workbench closed.'
'@
    Set-Content -LiteralPath $helper -Value $helperText -Encoding UTF8
    $helperArgs = @('-NoExit','-NoLogo','-NoProfile','-File',('"' + $helper + '"'),'-BatchName',$BatchName,'-LogPath',('"' + (Join-Path $script:CurrentBatchRoot '02 - Logs\Delegations.log') + '"'))
    if ($ExecuteScripts) { $helperArgs += '-ExecuteDelegations' }
    Start-Process -FilePath $script:PwshPath -ArgumentList $helperArgs -WorkingDirectory $script:CurrentBatchRoot -WindowStyle Normal
    Write-Log 'Opened a persistent, separate PowerShell 7 delegation workbench. It accepts CSVs at any time and stays open until manually closed.' 'SUCCESS'
}

function Get-ValidUserRows {
    # Only preflight VALID user exports are acceptable. Do not scrape logs or historic CSV templates.
    $candidates = @()
    $preflightDir = Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Preflight'
    if (Test-Path -LiteralPath $preflightDir) {
        $candidates += @(Get-ChildItem -LiteralPath $preflightDir -Recurse -File -Filter '*.csv' |
            Where-Object { $ExecuteScripts -or $_.Name -eq 'Preflight-ValidUsers-SIMULATION.csv' } |
            Where-Object { $_.Name -match '(?i)valid.*user|user.*valid|preflight.*passed|passed.*preflight' } |
            Sort-Object LastWriteTime -Descending | Select-Object -ExpandProperty FullName)
    }
    $picked = $null; $rows = @(); $identityKey = $null
    foreach ($candidate in $candidates) {
        if (-not (Test-Path -LiteralPath $candidate -PathType Leaf)) { continue }
        try {
            $items = @(Import-Csv -LiteralPath $candidate -ErrorAction Stop)
            if ($items.Count -eq 0) { continue }
            $columns = @($items[0].PSObject.Properties.Name)
            $identityKey = @('TargetUPN','TargetUserPrincipalName','TargetEmailAddress','TargetPrimarySMTPAddress','TargetPrimarySmtpAddress','TargetMailbox','Target','TargetUser','EmailAddress','UserPrincipalName','UPN','PrimarySMTPAddress','PrimarySmtpAddress','Member object ID or user principal name [memberObjectIdOrUpn] Required') |
                Where-Object { $columns -contains $_ } | Select-Object -First 1
            if (-not $identityKey) { continue }
            $picked = $candidate; $rows = $items; break
        } catch { Write-Log "Cannot inspect valid-users file ${candidate}: $($_.Exception.Message)" 'WARN' }
    }
    # No file-path prompt. Real Preflight must export a recognizable valid-users CSV.
    # Simulation creates a synthetic valid-users CSV in that same output directory.
    if (-not $picked) { return $null }
    Write-Log "Valid users input: $picked ($($rows.Count) records; identity column $identityKey)" 'INFO'
    return [pscustomobject]@{ Path=$picked; Rows=$rows; IdentityKey=$identityKey }
}

function New-SimulatedPreflightValidUsers {
    # SIMULATION ONLY: generate this mock output as if Preflight had exported valid users.
    # RFC 2606 example domains prevent confusing synthetic identities with actual accounts.
    if ($ExecuteScripts) { return }
    $preflightOutput = Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Preflight'
    New-Item -ItemType Directory -Path $preflightOutput -Force | Out-Null
    $mockCsv = Join-Path $preflightOutput 'Preflight-ValidUsers-SIMULATION.csv'
    @(
        [pscustomobject]@{ TargetUPN='demo.user01@target.example.com'; SourcePrimarySMTPAddress='demo.user01@source.example.com'; Status='Valid' },
        [pscustomobject]@{ TargetUPN='demo.user02@target.example.com'; SourcePrimarySMTPAddress='demo.user02@source.example.com'; Status='Valid' },
        [pscustomobject]@{ TargetUPN='demo.user03@target.example.com'; SourcePrimarySMTPAddress='demo.user03@source.example.com'; Status='Valid' }
    ) | Export-Csv -LiteralPath $mockCsv -NoTypeInformation -Encoding utf8
    Write-Log "[SIMULATION] Mock Preflight exported 3 fictional valid users: $mockCsv" 'WARN'
}

function New-ValidUserMappings {
    $folder = Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Mapping Files'
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $source = Get-ValidUserRows
    $prefix = "$($script:CurrentBatch)_$(Get-Date -Format 'yyyyMMdd')"
    $groupPath = Join-Path $folder "${prefix}_Group-Removal-ValidUsers.csv"
    $postPath = Join-Path $folder "${prefix}_Post-Forwarding.csv"
    $provisionPath = Join-Path $folder "${prefix}_Provisioning-Check.csv"
    $proofPath = Join-Path $folder "${prefix}_Proofpoint.txt"
    $validationPath = Join-Path $folder "${prefix}_Mapping-Validation.csv"
    $template = @(
        @{Name='Group Removals'; File='Group-Removal-ValidUsers.csv'; Header='Member object ID or user principal name [memberObjectIdOrUpn] Required'},
        @{Name='Post Forwarding'; File='post forwarding mapping file MASS46.csv'; Header='PrimarySMTPAddress'},
        @{Name='Provisioning'; File='Provisioning mapping file MASS46.csv'; Header='EmailAddress'}
    )
    foreach ($spec in $template) {
        $sample = Join-Path $script:Paths.Templates $spec.File
        if (Test-Path -LiteralPath $sample) {
            $header = (Get-Content -LiteralPath $sample -TotalCount 1 -ErrorAction Stop).Trim([char]0xFEFF).Trim('"')
            if ($header -ne $spec.Header) { throw "Unexpected header in reference $sample (found '$header')" }
        } else { Write-Log "Original sample '$($spec.File)' not installed; using verified supplied header '$($spec.Header)'" 'WARN' }
    }
    if (-not $source) {
        # Schema-only files in simulation; never claim they were populated from Preflight.
        '"Member object ID or user principal name [memberObjectIdOrUpn] Required"' | Set-Content -LiteralPath $groupPath -Encoding utf8
        '"PrimarySMTPAddress"' | Set-Content -LiteralPath $postPath -Encoding utf8
        '"EmailAddress"' | Set-Content -LiteralPath $provisionPath -Encoding utf8
        '' | Set-Content -LiteralPath $proofPath -Encoding utf8
        Write-Log 'Mapping headers created but NO valid Preflight user list is available. All mapping rows are missing.' 'WARN'
        return [pscustomobject]@{ Valid=$false; Count=0; MissingSource=0; Folder=$folder; Reason='MISSING_VALID_USERS' }
    }
    $targets = [Collections.Generic.List[string]]::new()
    $sources = [Collections.Generic.List[string]]::new()
    $issues = [Collections.Generic.List[object]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $columns = @($source.Rows[0].PSObject.Properties.Name)
    $sourceColumn = @('SourcePrimarySMTPAddress','SourcePrimarySmtpAddress','SourceSMTP','SourceEmailAddress','SourceUPN','SourceUserPrincipalName','OriginalPrimarySMTPAddress','PrimarySMTPAddress') |
        Where-Object { $columns -contains $_ -and $_ -ne $source.IdentityKey } | Select-Object -First 1
    $statusColumn = @('Status','ValidationStatus','PreflightStatus','Result','ValidationResult') |
        Where-Object { $columns -contains $_ } | Select-Object -First 1
    foreach ($row in $source.Rows) {
        $target = ([string]$row.($source.IdentityKey)).Trim()
        $status = if ($statusColumn) { ([string]$row.$statusColumn).Trim() } else { '' }
        if ($status -and $status -notmatch '(?i)^(valid|passed|pass|success|successful|ready|ok)$') {
            $issues.Add([pscustomobject]@{ User=$target; Issue="Preflight status not valid: $status" }); continue
        }
        if ($target -notmatch '^[^\s@]+@[^\s@]+\.[^\s@]+$') { $issues.Add([pscustomobject]@{ User=$target; Issue='Invalid or missing target email/UPN' }); continue }
        if (-not $seen.Add($target)) { $issues.Add([pscustomobject]@{ User=$target; Issue='Duplicate target address' }); continue }
        $targets.Add($target)
        $original = if ($sourceColumn) { ([string]$row.$sourceColumn).Trim() } else { '' }
        if ($original -match '^[^\s@]+@[^\s@]+\.[^\s@]+$') { $sources.Add($original) }
        else { $issues.Add([pscustomobject]@{ User=$target; Issue='Missing source PrimarySMTPAddress for Post Forwarding' }) }
    }
    # Match the uploaded file schemas (one column, CSV quoted by Export-Csv).
    if ($targets.Count -gt 0) {
        @($targets | ForEach-Object { [pscustomobject]@{ 'Member object ID or user principal name [memberObjectIdOrUpn] Required' = $_ } }) |
            Export-Csv -LiteralPath $groupPath -NoTypeInformation -Encoding UTF8
        @($targets | ForEach-Object { [pscustomobject]@{ EmailAddress = $_ } }) |
            Export-Csv -LiteralPath $provisionPath -NoTypeInformation -Encoding UTF8
    } else {
        '"Member object ID or user principal name [memberObjectIdOrUpn] Required"' | Set-Content -LiteralPath $groupPath -Encoding UTF8
        '"EmailAddress"' | Set-Content -LiteralPath $provisionPath -Encoding UTF8
    }
    if ($sources.Count -gt 0) {
        @($sources | ForEach-Object { [pscustomobject]@{ PrimarySMTPAddress = $_ } }) |
            Export-Csv -LiteralPath $postPath -NoTypeInformation -Encoding UTF8
    } else { '"PrimarySMTPAddress"' | Set-Content -LiteralPath $postPath -Encoding UTF8 }
    # TXT: one target email per line, as in the supplied Proofpoint example.
    $targets | Set-Content -LiteralPath $proofPath -Encoding UTF8
    if ($issues.Count) { $issues | Export-Csv -LiteralPath $validationPath -NoTypeInformation -Encoding UTF8 }
    foreach ($made in @($groupPath,$postPath,$provisionPath,$proofPath)) {
        Write-Log "Created successfully: $([IO.Path]::GetFileName($made))" 'SUCCESS'
    }
    Write-Log "Generated mapping files from $($targets.Count) valid Preflight targets; $($sources.Count) source post-forward addresses; issues=$($issues.Count)." $(if ($issues.Count) {'WARN'} else {'SUCCESS'})
    Save-DesktopScreenshot -Label 'T0-MappingFiles' -Status 'GENERATED'
    return [pscustomobject]@{ Valid=($targets.Count -gt 0 -and $issues.Count -eq 0); Count=$targets.Count; MissingSource=($targets.Count - $sources.Count); Folder=$folder; Reason= $(if ($issues.Count) {'REVIEW_VALIDATION_CSV'} else {'OK'}) }
}

function Invoke-T0MainConsoleRemovals {
    param([bool]$Simulated)
    if (-not (Confirm-Operation 'Have you VERIFIED the removals list and are ready to proceed?')) {
        Write-Log 'Removals verification not confirmed; no cutover operation will be started.' 'WARN'
        return $false
    }
    $mappingFolder = Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Mapping Files'
    $defaultCsv = @(Get-ChildItem -LiteralPath $mappingFolder -Filter '*Group-Removal-ValidUsers.csv' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName)
    Write-Host 'NORMAL REMOVALS - MAIN POWERSHELL TERMINAL' -ForegroundColor Cyan
    if ($Simulated -and $defaultCsv.Count) { Write-Host "SIMULATION: Press Enter to use the generated example CSV: $($defaultCsv[0])" -ForegroundColor Yellow }
    $csv = (Read-Host 'Enter the input CSV full path for Removals').Trim().Trim('"')
    if (-not $csv -and $Simulated -and $defaultCsv.Count) { $csv = $defaultCsv[0] }
    if (-not $csv -or -not (Test-Path -LiteralPath $csv -PathType Leaf)) {
        Write-Log 'Removals CSV was not found. Nothing removed; cutover not approved.' 'WARN'
        return $false
    }
    try {
        $rows = @(Import-Csv -LiteralPath $csv -ErrorAction Stop)
        if (-not $rows.Count) { throw 'Removals CSV is empty.' }
        Write-Log "Removals input accepted in main terminal: $csv ($($rows.Count) rows)" 'SUCCESS'
    } catch { Write-Log "Cannot read Removals CSV: $($_.Exception.Message)" 'ERROR'; return $false }
    $out = Join-Path $script:CurrentBatchRoot '01 - Timelines\T-0\Removals'
    New-Item -ItemType Directory -Path $out -Force | Out-Null
    if ($Simulated) {
        $evidence = Join-Path $out 'Removals-SIMULATION-RESULT.txt'
        @("Batch: $script:CurrentBatch", "Input CSV: $csv", "Rows read: $($rows.Count)", 'Stage: normal Removals in MAIN PowerShell terminal', 'Result: SIMULATED_ONLY', 'No account, group or tenant modification occurred.') | Set-Content -LiteralPath $evidence -Encoding utf8
        Write-Host '[SIMULATION] Removals completed in MAIN terminal. No changes performed.' -ForegroundColor Green
        Write-Log "Removals simulation evidence: $evidence" 'SUCCESS'
        return $true
    }
    if (-not $script:Catalog.Removals -or -not (Test-Path -LiteralPath $script:Catalog.Removals -PathType Leaf)) {
        Write-Log '1st Party Removals.ps1 missing. Cannot run normal removals.' 'ERROR'; return $false
    }
    # Preserve the original v7 script logic and its interactive prompts; do not guess its parameters.
    # It may request the file again if its own picker ignores the environment variable.
    $env:EXO_REMOVALS_INPUT_CSV = $csv
    $env:EXO_CUTOVER_OUTPUT = $out
    Set-TimelineActivityState 'T-0' 'Removals' 'RUNNING'
    Write-Host "Executing original Removals script in THIS PowerShell terminal: $($script:Catalog.Removals)" -ForegroundColor Cyan
    Write-Host 'If its own CSV picker opens, select the same reviewed file shown above.' -ForegroundColor Yellow
    try {
        & $script:Catalog.Removals
        if (-not $?) { throw 'Original removals script reported unsuccessful completion.' }
        # Script exit alone does not prove that all targeted removals succeeded.
        if (-not (Confirm-Operation 'Did the Removals script finish successfully for the reviewed users?')) {
            Set-TimelineActivityState 'T-0' 'Removals' 'UNKNOWN'; return $false
        }
        Set-TimelineActivityState 'T-0' 'Removals' 'SUCCESS'
        return $true
    } catch {
        Write-Log "Removals script failed: $($_.Exception.Message)" 'ERROR'
        Set-TimelineActivityState 'T-0' 'Removals' 'UNKNOWN'
        return $false
    } finally {
        Remove-Item Env:\EXO_REMOVALS_INPUT_CSV -ErrorAction SilentlyContinue
        Remove-Item Env:\EXO_CUTOVER_OUTPUT -ErrorAction SilentlyContinue
    }
}

function Invoke-AvailableSingleStep {
    param([Parameter(Mandatory)][string]$Key,[Parameter(Mandatory)][string]$DisplayName)
    $path = $script:Catalog[$Key]
    if (-not $path) {
        Write-Log "$DisplayName script is not available yet. Add it to the matching Scripts subfolder." 'WARN'
        return $false
    }
    $result = Invoke-MigrationScript -Name $DisplayName -Path $path -Wait
    return ($null -ne $result -and $result.ExitCode -eq 0)
}

# --------------------------- Timeline workflows ---------------------------
function Invoke-T14 {
    Write-Host "`n========== T-14 WORKFLOW ==========" -ForegroundColor Cyan
    $activityRan = $false
    while ($true) {
        Write-Host "`nT-14 options"
        Write-Host '1. Batch Creation'
        Write-Host '2. Preflight'
        Write-Host '3. Preload'
        Write-Host '4. Runbook'
        Write-Host '0. Back to timeline selection'
        $choice = Read-Choice -Prompt 'Select T-14 option' -Allowed @('1','2','3','4','0')

        if ($choice -eq '0') {
            if ($activityRan) {
                Confirm-Runbook -Timeline 'T-14'
                Send-ExecutionEmail -Timeline 'T-14'
            }
            break
        }
        if ($choice -eq '4') { Confirm-Runbook -Timeline 'T-14'; Send-ExecutionEmail -Timeline 'T-14'; continue }

        if ($choice -eq '1') {
            $auto = Read-Choice -Prompt 'Would you like to run all three T-14 steps automatically (Batch Creation -> Preflight -> Preload)? (Y/N)' -Allowed @('Y','N')
            $ok = Invoke-AvailableSingleStep -Key 'BatchCreation' -DisplayName 'T14-Batch-Creation'
            $activityRan = $true
            if ($ok) { $last = $script:RunHistory | Select-Object -Last 1; Set-TimelineActivityState -Timeline 'T-14' -Activity 'BatchCreation' -Status $last.Status }
            if ($auto -eq 'Y' -and $ok) {
                $ok = Invoke-AvailableSingleStep -Key 'Preflight' -DisplayName 'T14-Preflight'
                if ($ok) { $last = $script:RunHistory | Select-Object -Last 1; Set-TimelineActivityState -Timeline 'T-14' -Activity 'Preflight' -Status $last.Status }
                if ($ok) { $ok = Invoke-AvailableSingleStep -Key 'Preload' -DisplayName 'T14-Preload'; if ($ok) { $last = $script:RunHistory | Select-Object -Last 1; Set-TimelineActivityState -Timeline 'T-14' -Activity 'Preload' -Status $last.Status } }
                if (-not $ok) { Write-Log 'Automatic T-14 sequence stopped because a preceding script returned a non-zero exit code.' 'ERROR' }
                Confirm-Runbook -Timeline 'T-14'
                Send-ExecutionEmail -Timeline 'T-14'
                break
            }
        }
        elseif ($choice -eq '2') {
            $ok = Invoke-AvailableSingleStep -Key 'Preflight' -DisplayName 'T14-Preflight'
            if ($ok) { $last = $script:RunHistory | Select-Object -Last 1; Set-TimelineActivityState -Timeline 'T-14' -Activity 'Preflight' -Status $last.Status }
            $activityRan = $true
        }
        elseif ($choice -eq '3') {
            $ok = Invoke-AvailableSingleStep -Key 'Preload' -DisplayName 'T14-Preload'
            if ($ok) { $last = $script:RunHistory | Select-Object -Last 1; Set-TimelineActivityState -Timeline 'T-14' -Activity 'Preload' -Status $last.Status }
            $activityRan = $true
        }

        if ($activityRan) {
            $again = Read-Choice -Prompt 'Do you want to go back to T-14 options and run another activity? (Y/N)' -Allowed @('Y','N')
            if ($again -eq 'N') {
                Confirm-Runbook -Timeline 'T-14'
                Send-ExecutionEmail -Timeline 'T-14'
                break
            }
        }
    }
}

function Confirm-Operation {
    param([string]$Message)
    return ((Read-Choice -Prompt "$Message (Y/N)" -Allowed @('Y','N')) -eq 'Y')
}
# Session checkpoint files are separate from the workspace identity and the
# =============================================================================================
#  T-0 CUTOVER ENGINE (v9.0)  -  everything from here to "Invoke-OtherTimeline" is T-0 only.
# ---------------------------------------------------------------------------------------------
#  How it works (read this first):
#   * The T-0 work is a DAG (directed acyclic graph) of steps. A step starts as soon as the
#     steps it depends on are done, so independent branches run side by side.
#   * The scheduler keeps a dynamic ready-queue: whenever a worker slot is free it takes the
#     next ready step. In-process steps run on a runspace pool; tenant steps run as separate
#     PowerShell windows (async submit + status-file polling, never a blocking wait).
#   * Every sign-in goes through one machine-wide authentication lock with an 8-second gap,
#     so two windows never hit the MFA/WAM broker at the same time.
#   * Alerts go to the Teams channel (Workflows webhook, Adaptive Cards) and key milestones go
#     to Outlook. A screenshot is taken every 10 seconds; while a sign-in is pending the
#     screenshot is OCR'd and the Authenticator number is posted to Teams.
#   * Progress is checkpointed after every state change, so T-0 can be resumed safely.
# =============================================================================================

$script:T0 = $null
$script:T0IdentityCache = @{}

#region ---- Shared library: loaded by the orchestrator, runspaces and every T-0 child window ----
# Kept Windows PowerShell 5.1 compatible because the SharePoint Online module and the OCR helper
# run under powershell.exe.
$script:T0LibText = @'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

function Get-T0Env {
    param([string]$Name,[string]$Default = '')
    $value = [Environment]::GetEnvironmentVariable($Name)
    if ([string]::IsNullOrEmpty($value)) { return $Default }
    return $value
}

function Write-T0Line {
    param([string]$Message,[string]$Level = 'INFO',[string]$LogPath)
    if (-not $LogPath) { $LogPath = Get-T0Env 'T0_LOG' }
    $line = '{0} [{1}] [{2}] {3}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, (Get-T0Env 'T0_NODE' 'T0'), $Message
    if ($LogPath) {
        for ($i = 0; $i -lt 6; $i++) {
            try { [IO.File]::AppendAllText($LogPath, $line + [Environment]::NewLine); break }
            catch { Start-Sleep -Milliseconds (40 * ($i + 1)) }
        }
    }
    return $line
}

function Write-T0JsonAtomic {
    param([string]$Path,$Object,[int]$Depth = 10)
    $tmp = '{0}.{1}.tmp' -f $Path, $PID
    $json = $Object | ConvertTo-Json -Depth $Depth
    [IO.File]::WriteAllText($tmp, $json, (New-Object Text.UTF8Encoding($false)))
    for ($i = 0; $i -lt 6; $i++) {
        try { Move-Item -LiteralPath $tmp -Destination $Path -Force -ErrorAction Stop; return }
        catch { Start-Sleep -Milliseconds (60 * ($i + 1)) }
    }
    throw "Could not write $Path"
}

function Read-T0Json {
    param([string]$Path)
    for ($i = 0; $i -lt 5; $i++) {
        try {
            if (-not (Test-Path -LiteralPath $Path)) { return $null }
            return (Get-Content -LiteralPath $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop)
        } catch { Start-Sleep -Milliseconds 80 }
    }
    return $null
}

function Get-T0Icon {
    param([string]$Level)
    $code = switch ($Level) {
        'SUCCESS' { 0x2705 } 'WARN' { 0x26A0 } 'ERROR' { 0x274C } 'ACTION' { 0x1F514 }
        'MFA' { 0x1F522 } 'AUTH' { 0x1F510 } 'START' { 0x1F680 } 'PROGRESS' { 0x23F3 } default { 0x2139 }
    }
    return [char]::ConvertFromUtf32($code)
}

function New-T0ProgressBar {
    param([int]$Percent,[int]$Width = 20)
    if ($Percent -lt 0) { $Percent = 0 }; if ($Percent -gt 100) { $Percent = 100 }
    $filled = [int][Math]::Round($Width * $Percent / 100)
    return ([string][char]0x2588 * $filled) + ([string][char]0x2591 * ($Width - $filled)) + " $Percent%"
}

function New-T0Card {
    param([string]$Title,[string]$Text,[string]$Level = 'INFO',$Facts,[string]$ImageBase64,[string]$Priority)
    if (-not $Priority) { if ($Level -eq 'ERROR') { $Priority = 'High' } elseif ($Level -eq 'ACTION') { $Priority = 'Action' } }
    $style = switch ($Level) { 'SUCCESS' {'good'} 'WARN' {'warning'} 'ERROR' {'attention'} 'ACTION' {'accent'} 'MFA' {'accent'} 'AUTH' {'accent'} default {'emphasis'} }
    $mode = 'SIMULATION'; if ((Get-T0Env 'T0_LIVE' '0') -eq '1') { $mode = 'LIVE' }
    $subtitle = '{0} | {1} | {2} | {3} | {4}' -f (Get-T0Env 'T0_MASS' '-'), (Get-T0Env 'T0_REGION' '-'), (Get-T0Env 'T0_BATCH' '-'), $mode, (Get-Date -Format 'dd-MMM-yyyy HH:mm:ss')
    $body = New-Object System.Collections.ArrayList
    if ($Priority -eq 'High') { [void]$body.Add(@{ type = 'Container'; style = 'attention'; bleed = $true; items = @(@{ type = 'TextBlock'; text = ([char]::ConvertFromUtf32(0x1F6A8) + ' HIGH PRIORITY - sensitive, needs immediate attention'); weight = 'Bolder'; size = 'Large'; color = 'Attention'; wrap = $true }) }) }
    elseif ($Priority -eq 'Action') { [void]$body.Add(@{ type = 'Container'; style = 'accent'; bleed = $true; items = @(@{ type = 'TextBlock'; text = ([char]::ConvertFromUtf32(0x1F4CC) + ' ACTION REQUIRED - mandatory step, the T-0 console is waiting'); weight = 'Bolder'; size = 'Medium'; color = 'Accent'; wrap = $true }) }) }
    [void]$body.Add(@{ type = 'Container'; style = $style; bleed = $true; items = @(
        @{ type = 'TextBlock'; text = ((Get-T0Icon $Level) + ' ' + $Title); weight = 'Bolder'; size = 'Medium'; wrap = $true },
        @{ type = 'TextBlock'; text = $subtitle; isSubtle = $true; spacing = 'None'; size = 'Small'; wrap = $true }
    ) })
    if ($Text) { [void]$body.Add(@{ type = 'TextBlock'; text = $Text; wrap = $true }) }
    if ($Facts) {
        $factList = New-Object System.Collections.ArrayList
        foreach ($entry in $Facts.GetEnumerator()) { [void]$factList.Add(@{ title = [string]$entry.Key; value = [string]$entry.Value }) }
        if ($factList.Count) { [void]$body.Add(@{ type = 'FactSet'; facts = @($factList) }) }
    }
    if ($ImageBase64) { [void]$body.Add(@{ type = 'Image'; url = ('data:image/jpeg;base64,' + $ImageBase64); size = 'Stretch' }) }
    return @{ type = 'message'; attachments = @(@{ contentType = 'application/vnd.microsoft.card.adaptive'; contentUrl = $null; content = @{
        '$schema' = 'http://adaptivecards.io/schemas/adaptive-card.json'; type = 'AdaptiveCard'; version = '1.4'; msteams = @{ width = 'Full' }; body = @($body) } }) }
}

function Send-T0Teams {
    param([string]$Title,[string]$Text,[string]$Level = 'INFO',$Facts,[string]$ImageBase64,[string]$Webhook,[string]$Priority)
    if (-not $Webhook) { $Webhook = Get-T0Env 'T0_TEAMS_WEBHOOK' }
    if (-not $Webhook) { return $false }
    if ((Get-T0Env 'T0_LIVE' '0') -ne '1') {
        if ((Get-T0Env 'T0_SIM_ALERTS' '1') -ne '1') { return $false }
        $Title = '[SIMULATION] ' + $Title
    }
    $payload = (New-T0Card -Title $Title -Text $Text -Level $Level -Facts $Facts -ImageBase64 $ImageBase64 -Priority $Priority) | ConvertTo-Json -Depth 20 -Compress
    if ($payload.Length -gt 27000 -and $ImageBase64) {
        $payload = (New-T0Card -Title $Title -Text ($Text + "`n`n(Screenshot too large for Teams; it is saved in the batch Screenshots folder.)") -Level $Level -Facts $Facts -Priority $Priority) | ConvertTo-Json -Depth 20 -Compress
    }
    $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
    for ($attempt = 1; $attempt -le 4; $attempt++) {
        try {
            Invoke-RestMethod -Uri $Webhook -Method Post -ContentType 'application/json; charset=utf-8' -Body $bytes -TimeoutSec 25 -ErrorAction Stop | Out-Null
            return $true
        } catch {
            $code = 0
            try { $code = [int]$_.Exception.Response.StatusCode } catch {}
            if ($code -ge 400 -and $code -lt 500 -and $code -ne 408 -and $code -ne 429) {
                [void](Write-T0Line "Teams webhook rejected the card (HTTP $code): $($_.Exception.Message)" 'WARN')
                return $false
            }
            Start-Sleep -Seconds ([int][Math]::Min(30, [Math]::Pow(2, $attempt)))
        }
    }
    [void](Write-T0Line "Teams alert not delivered after retries: $Title" 'WARN')
    return $false
}

function Send-T0Mail {
    param([string]$Subject,[string]$Body,[string[]]$Attachments,[string]$To,[switch]$High)
    if (-not $To) { $To = Get-T0Env 'T0_EMAIL_TO' }
    if ((Get-T0Env 'T0_LIVE' '0') -ne '1') {
        $dir = Get-T0Env 'T0_MAIL_PREVIEW_DIR'
        if ($dir) {
            $safe = ($Subject -replace '[^A-Za-z0-9._-]', '_')
            if ($safe.Length -gt 80) { $safe = $safe.Substring(0, 80) }
            $file = Join-Path $dir ('{0}_{1}.txt' -f (Get-Date -Format 'yyyyMMdd_HHmmss'), $safe)
            $text = "To: $To`r`nSubject: $Subject`r`nAttachments: $((@($Attachments) | Where-Object { $_ }) -join '; ')`r`n`r`n$Body"
            try { [IO.File]::WriteAllText($file, $text, (New-Object Text.UTF8Encoding($false))) } catch {}
        }
        return $false
    }
    if (-not $To) { return $false }
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $mail = $outlook.CreateItem(0)
        $mail.To = $To
        if ($High) { $mail.Importance = 2 }
        $mail.Subject = $Subject
        $mail.Body = $Body
        foreach ($file in @($Attachments)) {
            if ($file -and (Test-Path -LiteralPath $file -PathType Leaf) -and ((Get-Item -LiteralPath $file).Length -le 8MB)) { [void]$mail.Attachments.Add($file) }
        }
        $mail.Send()
        return $true
    } catch {
        [void](Write-T0Line "Outlook email not sent ($Subject): $($_.Exception.Message)" 'WARN')
        return $false
    }
}

function Get-T0ScreenBounds {
    # Virtual-screen bounds: Windows Forms first, then user32 GetSystemMetrics, then a safe default.
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        $b = [System.Windows.Forms.SystemInformation]::VirtualScreen
        if ($b.Width -gt 0) { return @{ X = $b.Left; Y = $b.Top; W = $b.Width; H = $b.Height } }
    } catch {}
    try {
        if (-not ('T0Screen.Native' -as [type])) { Add-Type -Namespace T0Screen -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern int GetSystemMetrics(int n);' -ErrorAction Stop }
        $w = [T0Screen.Native]::GetSystemMetrics(78); $h = [T0Screen.Native]::GetSystemMetrics(79)
        if ($w -gt 0) { return @{ X = [T0Screen.Native]::GetSystemMetrics(76); Y = [T0Screen.Native]::GetSystemMetrics(77); W = $w; H = $h } }
    } catch {}
    return @{ X = 0; Y = 0; W = 1920; H = 1080 }
}

function Save-T0Screenshot {
    param([string]$Path,[int]$Quality = 55)
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    $bounds = Get-T0ScreenBounds
    $bitmap = New-Object System.Drawing.Bitmap([int]$bounds.W, [int]$bounds.H)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.CopyFromScreen([int]$bounds.X, [int]$bounds.Y, 0, 0, $bitmap.Size)
        $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
        $parameters = New-Object System.Drawing.Imaging.EncoderParameters(1)
        $parameters.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]$Quality)
        $bitmap.Save($Path, $codec, $parameters)
        return $Path
    } finally { $graphics.Dispose(); $bitmap.Dispose() }
}

function ConvertTo-T0JpegBase64 {
    # Downscales/crops an image until it fits a Teams card (cards are limited to ~28 KB).
    param([string]$Path,[int]$MaxWidth = 720,[int]$MaxChars = 19000,$Crop)
    Add-Type -AssemblyName System.Drawing
    $source = [Drawing.Image]::FromFile($Path)
    try {
        $x = 0; $y = 0; $w = $source.Width; $h = $source.Height
        if ($Crop) {
            $x = [Math]::Max(0, [int]$Crop.X); $y = [Math]::Max(0, [int]$Crop.Y)
            $w = [Math]::Min($source.Width - $x, [int]$Crop.W); $h = [Math]::Min($source.Height - $y, [int]$Crop.H)
            if ($w -lt 10 -or $h -lt 10) { $x = 0; $y = 0; $w = $source.Width; $h = $source.Height }
        }
        $rect = New-Object Drawing.Rectangle($x, $y, $w, $h)
        $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
        foreach ($width in @($MaxWidth, [int]($MaxWidth * 0.75), [int]($MaxWidth * 0.55), 360)) {
            foreach ($quality in @(70, 50, 35)) {
                $scale = [Math]::Min(1.0, $width / [double]$rect.Width)
                $nw = [Math]::Max(1, [int]($rect.Width * $scale)); $nh = [Math]::Max(1, [int]($rect.Height * $scale))
                $bmp = New-Object Drawing.Bitmap($nw, $nh)
                $g = [Drawing.Graphics]::FromImage($bmp)
                $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $g.DrawImage($source, (New-Object Drawing.Rectangle(0, 0, $nw, $nh)), $rect, [Drawing.GraphicsUnit]::Pixel)
                $g.Dispose()
                $stream = New-Object IO.MemoryStream
                $ep = New-Object Drawing.Imaging.EncoderParameters(1)
                $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]$quality)
                $bmp.Save($stream, $codec, $ep); $bmp.Dispose()
                $b64 = [Convert]::ToBase64String($stream.ToArray()); $stream.Dispose()
                if ($b64.Length -le $MaxChars) { return $b64 }
            }
        }
        return $null
    } finally { $source.Dispose() }
}

function Find-T0MfaNumber {
    # Input: OCR lines {Text,X,Y,W,H}. Output: the Authenticator number-matching code, if on screen.
    param($Lines)
    $all = @($Lines | Where-Object { $_ -and $_.Text })
    if (-not $all.Count) { return $null }
    $context = @($all | Where-Object { $_.Text -match '(?i)enter the number|number shown|approve sign.?in|authenticator|approve (the )?request|sign-in request|verify your identity' })
    $candidates = @($all | Where-Object { ([string]$_.Text).Trim() -match '^\d{2,3}$' })
    if (-not $context.Count -or -not $candidates.Count) { return $null }
    $best = $candidates | Sort-Object @{ Expression = { $c = $_; ($context | ForEach-Object { [Math]::Abs($_.Y - $c.Y) + [Math]::Abs($_.X - $c.X) } | Measure-Object -Minimum).Minimum } }, @{ Expression = { -1 * $_.H } } | Select-Object -First 1
    return New-Object psobject -Property @{ Number = ([string]$best.Text).Trim(); X = [int]$best.X; Y = [int]$best.Y; W = [int]$best.W; H = [int]$best.H }
}

function Invoke-T0WithAuthLock {
    # One sign-in at a time on this machine, with a fixed gap between sign-ins.
    param([scriptblock]$Action,$Command,[hashtable]$Parameters,[string]$Label = 'Sign-in',[string]$Upn,[string]$Tenant)
    if (-not $Upn) { $Upn = Get-T0Env 'T0_AUTH_UPN' '(account picker)' }
    if (-not $Tenant) { $Tenant = Get-T0Env 'T0_AUTH_TENANT' 'Target' }
    $node = Get-T0Env 'T0_NODE' 'Orchestrator'
    $gap = [int](Get-T0Env 'T0_AUTH_STAGGER' '8')
    $stamp = Get-T0Env 'T0_AUTH_STAMP' (Join-Path ([IO.Path]::GetTempPath()) 'M365-T0-Auth.stamp')
    $mutex = New-Object System.Threading.Mutex($false, (Get-T0Env 'T0_AUTH_MUTEX' 'Global\M365-T0-Auth'))
    $owned = $false
    $waitStart = Get-Date
    try {
        try { $owned = $mutex.WaitOne([TimeSpan]::FromMinutes(15)) } catch [System.Threading.AbandonedMutexException] { $owned = $true }
        if (-not $owned) { throw "Timed out after 15 minutes waiting for another sign-in to finish ($Label)." }
        if (Test-Path -LiteralPath $stamp) {
            try {
                $last = [datetime]::Parse((Get-Content -LiteralPath $stamp -Raw).Trim(), [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
                $remaining = $gap - ((Get-Date) - $last).TotalSeconds
                if ($remaining -gt 0) { Write-Host ("Waiting {0:N0}s so this sign-in does not collide with the previous one..." -f $remaining) -ForegroundColor DarkYellow; Start-Sleep -Milliseconds ([int]($remaining * 1000)) }
            } catch {}
        }
        $waited = [int]((Get-Date) - $waitStart).TotalSeconds
        $watchFile = $null
        $watchDir = Get-T0Env 'T0_AUTHWATCH_DIR'
        if ($watchDir -and (Test-Path -LiteralPath $watchDir)) {
            $watchFile = Join-Path $watchDir ('{0}_{1}.json' -f ($node -replace '[^A-Za-z0-9_-]', '_'), $PID)
            Write-T0JsonAtomic -Path $watchFile -Object ([ordered]@{ Node = $node; Label = $Label; Upn = $Upn; Tenant = $Tenant; Pid = $PID; Started = (Get-Date).ToString('o'); Expires = (Get-Date).AddMinutes([int](Get-T0Env 'T0_MFA_WATCH_MINUTES' '5')).ToString('o') })
        }
        [void](Write-T0Line "AUTH START $Label for $Upn ($Tenant tenant); waited ${waited}s for the sign-in lock.")
        Write-Host "Sign-in: $Label -> $Upn ($Tenant tenant). Approve the MFA prompt." -ForegroundColor Cyan
        [void](Send-T0Teams -Title "Sign-in requested: $node" -Level 'AUTH' -Text "Authentication has been sent to **$Upn** ($Tenant tenant). Approve it in Microsoft Authenticator. The MFA number is posted here as soon as it appears on screen." -Facts ([ordered]@{ Step = $node; Service = $Label; Account = $Upn; Tenant = $Tenant }))
        $sw = [Diagnostics.Stopwatch]::StartNew()
        try {
            if ($Action) { $output = & $Action } else { $output = & $Command @Parameters }
            [void](Write-T0Line ("AUTH OK {0} for {1} in {2:N0}s" -f $Label, $Upn, $sw.Elapsed.TotalSeconds) 'SUCCESS')
            [void](Send-T0Teams -Title "Signed in: $node" -Level 'SUCCESS' -Facts ([ordered]@{ Account = $Upn; Tenant = $Tenant; Service = $Label; 'Took' = ('{0:N0}s' -f $sw.Elapsed.TotalSeconds) }))
            return $output
        } catch {
            [void](Write-T0Line "AUTH FAILED $Label for ${Upn}: $($_.Exception.Message)" 'ERROR')
            [void](Send-T0Teams -Title "Sign-in failed: $node" -Level 'ERROR' -Text $_.Exception.Message -Facts ([ordered]@{ Account = $Upn; Tenant = $Tenant; Service = $Label }))
            throw
        } finally {
            if ($watchFile) { Remove-Item -LiteralPath $watchFile -Force -ErrorAction SilentlyContinue }
            try { [IO.File]::WriteAllText($stamp, (Get-Date).ToString('o')) } catch {}
        }
    } finally {
        if ($owned) { try { $mutex.ReleaseMutex() } catch {} }
        $mutex.Dispose()
    }
}

function Register-T0AuthProxies {
    # Wraps Connect-* cmdlets (without editing the original scripts) so every sign-in:
    #   - waits for the machine-wide auth lock + gap, - pre-fills the admin UPN (MFA only),
    #   - raises the Teams "sign-in requested" alert and the MFA screenshot watch.
    param([string[]]$Commands = @('ExchangeOnlineManagement\Connect-ExchangeOnline','ExchangeOnlineManagement\Connect-IPPSSession','Microsoft.Graph.Authentication\Connect-MgGraph','Microsoft.Online.SharePoint.PowerShell\Connect-SPOService','PnP.PowerShell\Connect-PnPOnline'))
    $registered = @()
    foreach ($qualified in $Commands) {
        if (-not $qualified) { continue }
        $parts = $qualified -split '\\', 2
        $module = $parts[0]; $name = $parts[1]
        if (-not (Get-Module -ListAvailable -Name $module)) { continue }
        try { Import-Module $module -ErrorAction Stop -WarningAction SilentlyContinue -DisableNameChecking } catch { [void](Write-T0Line "Auth proxy: cannot import ${module}: $($_.Exception.Message)" 'WARN'); continue }
        $real = Get-Command -Module $module -Name $name -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $real) { continue }
        $meta = New-Object System.Management.Automation.CommandMetadata($real)
        $binding = [System.Management.Automation.ProxyCommand]::GetCmdletBindingAttribute($meta)
        $paramBlock = [System.Management.Automation.ProxyCommand]::GetParamBlock($meta)
        $functionName = 'T0Proxy_' + ($name -replace '-', '_')
        $body = $binding + "`nparam(`n" + $paramBlock + "`n)`n" + @"
`$t0Real = Get-Command -Module '$module' -Name '$name' | Select-Object -First 1
`$t0Hint = Get-T0Env 'T0_AUTH_UPN'
`$t0Bound = @{}
foreach (`$t0Key in `$PSBoundParameters.Keys) { `$t0Bound[`$t0Key] = `$PSBoundParameters[`$t0Key] }
if (`$t0Hint -and -not `$t0Bound.ContainsKey('UserPrincipalName') -and `$t0Real.Parameters.ContainsKey('UserPrincipalName')) { `$t0Bound['UserPrincipalName'] = `$t0Hint }
`$t0Upn = if (`$t0Bound.ContainsKey('UserPrincipalName')) { [string]`$t0Bound['UserPrincipalName'] } else { `$t0Hint }
`$t0Tenant = if (`$t0Upn -and (Get-T0Env 'T0_SOURCE_UPN') -and `$t0Upn -eq (Get-T0Env 'T0_SOURCE_UPN')) { 'Source' } elseif (`$t0Upn -and (Get-T0Env 'T0_TARGET_UPN') -and `$t0Upn -eq (Get-T0Env 'T0_TARGET_UPN')) { 'Target' } elseif (`$t0Upn -and `$t0Upn -ne (Get-T0Env 'T0_TARGET_UPN') -and (Get-T0Env 'T0_TARGET_UPN')) { 'Source' } else { Get-T0Env 'T0_AUTH_TENANT' 'Target' }
Invoke-T0WithAuthLock -Command `$t0Real -Parameters `$t0Bound -Label '$name' -Upn `$t0Upn -Tenant `$t0Tenant
"@
        Set-Item -Path ("function:global:" + $functionName) -Value ([scriptblock]::Create($body))
        Set-Alias -Name $name -Value $functionName -Scope Global -Force
        $registered += $name
    }
    if ($registered.Count) { [void](Write-T0Line "Auth proxies active: $($registered -join ', ')") }
    return $registered
}

function Unregister-T0AuthProxies {
    foreach ($name in @('Connect-ExchangeOnline','Connect-IPPSSession','Connect-MgGraph','Connect-SPOService','Connect-PnPOnline')) {
        $alias = Get-Alias -Name $name -ErrorAction SilentlyContinue
        if ($alias -and $alias.Definition -like 'T0Proxy_*') {
            Remove-Item -Path ("alias:" + $name) -Force -ErrorAction SilentlyContinue
            Remove-Item -Path ("function:" + $alias.Definition) -Force -ErrorAction SilentlyContinue
        }
    }
}

function Set-T0ChildStatus {
    # Child windows report live progress through a status file the orchestrator polls.
    param([hashtable]$Status)
    $file = Get-T0Env 'T0_STATUS_FILE'
    if (-not $file) { return }
    $Status['Updated'] = (Get-Date).ToString('o')
    try { Write-T0JsonAtomic -Path $file -Object $Status } catch {}
}
'@
. ([scriptblock]::Create($script:T0LibText))
#endregion

#region ---- Child window runner (wraps original scripts; PS 5.1 compatible) ----
$script:T0RunnerText = @'
param([string]$NodeId,[string]$Title,[string]$ChildScript,[string]$EnvFile,[string]$ResultFile,[string]$TranscriptPath,[string]$ArgsFile)
$envData = Get-Content -LiteralPath $EnvFile -Raw | ConvertFrom-Json
foreach ($p in $envData.PSObject.Properties) { [Environment]::SetEnvironmentVariable($p.Name, [string]$p.Value) }
. $env:T0_LIB
$ErrorActionPreference = 'Stop'
try { $Host.UI.RawUI.WindowTitle = "T-0 | $Title | $env:T0_BATCH" } catch {}
$started = Get-Date
$exitCode = 1
$detail = ''
try { Start-Transcript -LiteralPath $TranscriptPath -Force | Out-Null } catch {}
Write-Host ('=' * 78) -ForegroundColor Cyan
Write-Host (" T-0 STEP  : {0}" -f $Title) -ForegroundColor Cyan
Write-Host (" BATCH     : {0}   ({1} / {2})" -f $env:T0_BATCH, $env:T0_MASS, $env:T0_REGION)
Write-Host (" OUTPUT    : {0}" -f $env:EXO_CUTOVER_OUTPUT)
Write-Host (" SIGN-IN AS: {0} ({1} tenant) - only the MFA approval is needed" -f $env:T0_AUTH_UPN, $env:T0_AUTH_TENANT)
Write-Host ' If a folder picker opens, choose the OUTPUT folder above. Keep this window open.' -ForegroundColor Yellow
Write-Host ('=' * 78) -ForegroundColor Cyan
try {
    $mods = @()
    if ($env:T0_AUTH_MODULES) { $mods = @($env:T0_AUTH_MODULES -split ';' | Where-Object { $_ }) }
    if ($mods.Count) { [void](Register-T0AuthProxies -Commands $mods) }
    [void](Send-T0Teams -Title "$Title started" -Level 'START' -Facts ([ordered]@{ Step = $Title; 'Window PID' = $PID; 'Sign-in account' = $env:T0_AUTH_UPN }))
    $splat = @{}
    if ($ArgsFile -and (Test-Path -LiteralPath $ArgsFile)) {
        $a = Get-Content -LiteralPath $ArgsFile -Raw | ConvertFrom-Json
        foreach ($p in $a.PSObject.Properties) { $splat[$p.Name] = $p.Value }
    }
    $global:LASTEXITCODE = 0
    & $ChildScript @splat
    $code = $global:LASTEXITCODE
    if ($null -eq $code) { $code = 0 }
    $exitCode = [int]$code
} catch {
    $detail = $_.Exception.Message
    Write-Host "ERROR: $detail" -ForegroundColor Red
    $exitCode = 1
} finally {
    $duration = (Get-Date) - $started
    $status = 'FAILED'
    if ($exitCode -eq 0) { $status = 'SUCCESS' } elseif ($exitCode -eq 3) { $status = 'WARN' }
    if (-not $detail -and $env:T0_STATUS_FILE -and (Test-Path -LiteralPath $env:T0_STATUS_FILE)) {
        try { $s = Get-Content -LiteralPath $env:T0_STATUS_FILE -Raw | ConvertFrom-Json; if ($s.Summary) { $detail = [string]$s.Summary } } catch {}
    }
    if (-not $detail) { $detail = "exit code $exitCode" }
    Write-T0JsonAtomic -Path $ResultFile -Object ([ordered]@{ Node = $NodeId; ExitCode = $exitCode; Status = $status; Detail = $detail; Started = $started.ToString('o'); Finished = (Get-Date).ToString('o'); DurationSeconds = [int]$duration.TotalSeconds; Pid = $PID })
    $level = 'ERROR'; if ($status -eq 'SUCCESS') { $level = 'SUCCESS' } elseif ($status -eq 'WARN') { $level = 'WARN' }
    [void](Send-T0Teams -Title "$Title finished: $status" -Level $level -Text $detail -Facts ([ordered]@{ Duration = ('{0:hh\:mm\:ss}' -f $duration); 'Exit code' = $exitCode }))
    if ($status -eq 'FAILED') { [void](Send-T0Mail -High -Subject "HIGH PRIORITY | T-0 step failed | $env:T0_BATCH | $Title" -Body "Step: $Title`r`nBatch: $env:T0_BATCH`r`nExit code: $exitCode`r`nDetail: $detail`r`nLog: $TranscriptPath" -Attachments @($TranscriptPath)) }
    try { Stop-Transcript | Out-Null } catch {}
}
Write-Host ''
if ($exitCode -eq 0) { Write-Host "STEP COMPLETED: $Title. This window closes in 10 seconds." -ForegroundColor Green; Start-Sleep -Seconds 10 }
else { Write-Host "STEP FINISHED WITH STATUS $status. The orchestrator has the result; review this window, then close it." -ForegroundColor Yellow; if ($env:T0_HOLD_WINDOW -eq '1') { try { [void](Read-Host 'Press Enter to close') } catch {} } }
exit $exitCode
'@
#endregion

#region ---- OCR helper (Windows PowerShell 5.1, Windows.Media.Ocr) ----
$script:T0OcrText = @'
param([string]$Path)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, [Type]$type) { $t = $asTask.MakeGenericMethod($type).Invoke($null, @($op)); [void]$t.Wait(-1); $t.Result }
[void][Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
[void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
[void][Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType = WindowsRuntime]
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
$result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
$lines = foreach ($line in $result.Lines) {
    $rects = @($line.Words | ForEach-Object { $_.BoundingRect })
    $x = ($rects | Measure-Object -Property X -Minimum).Minimum
    $y = ($rects | Measure-Object -Property Y -Minimum).Minimum
    $r = ($rects | ForEach-Object { $_.X + $_.Width } | Measure-Object -Maximum).Maximum
    $b = ($rects | ForEach-Object { $_.Y + $_.Height } | Measure-Object -Maximum).Maximum
    New-Object psobject -Property @{ Text = $line.Text; X = [int]$x; Y = [int]$y; W = [int]($r - $x); H = [int]($b - $y) }
}
$stream.Dispose()
@($lines) | ConvertTo-Json -Compress
'@
#endregion

#region ---- T-0 tenant step scripts (run in their own windows through the runner) ----

# EXO cutover: submit once (only from Synced), then poll until 100% / terminal, reporting pending users.
$script:T0CutoverText = @'
param([string]$BatchName,[bool]$Submit = $false,[int]$PollSeconds = 60,[int]$MonitorMinutes = 720,[int]$EmailIntervalMinutes = 15,[string]$OutDir)
$ErrorActionPreference = 'Stop'
$st = @{ Phase = 'Connecting'; Batch = $BatchName; SubmitRequested = $Submit; SubmitAttempted = $false; Submitted = $false; BatchStatus = ''; Completed = 0; Total = 0; Failed = 0; Pending = 0; Percent = 0; Summary = '' }
Set-T0ChildStatus $st
New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
Import-Module ExchangeOnlineManagement -ErrorAction Stop
if (-not (Get-Command Get-MigrationBatch -ErrorAction SilentlyContinue)) { Connect-ExchangeOnline -ShowBanner:$false }
foreach ($cmd in @('Get-MigrationBatch','Get-MigrationUser','Complete-MigrationBatch')) { if (-not (Get-Command $cmd -ErrorAction SilentlyContinue)) { throw "$cmd is unavailable after connecting. Check the admin role (PIM) on the target tenant." } }
function Get-T0PendingAction([string]$Status,[string]$Id) {
    switch -Regex ($Status) {
        'Failed|Corrupted' { return "INVESTIGATE: Get-MigrationUserStatistics -Identity '$Id' -IncludeReport | fl Status,StatusDetail,ErrorSummary,Error" }
        'Stalled|Suspend'  { return "STALLED: Get-MoveRequestStatistics -Identity '$Id' | fl StatusDetail,Message,PercentComplete" }
        '^Synced'          { return "Waiting for completion: Get-MigrationUserStatistics -Identity '$Id' | fl Status,PercentageComplete" }
        'Completing|Incremental|Syncing|InProgress|Queued|Starting|Provisioning' { return 'In progress - no action yet' }
        default { return "CHECK: Get-MigrationUser -Identity '$Id' | fl Status,StatusSummary,ErrorSummary" }
    }
}
$mass = [regex]::Match($BatchName, '(?i)MASS\d+')
$filter = $BatchName; if ($mass.Success) { $filter = "*$($mass.Value)*" }
$discovery = @(Get-MigrationBatch -ErrorAction Stop | Where-Object { [string]$_.Identity -like $filter })
$discovery | Format-Table Identity, Status, TotalCount -AutoSize | Out-Host
$discovery | Select-Object Identity, Status, TotalCount | Export-Csv -LiteralPath (Join-Path $OutDir 'MigrationBatch_Status_Latest.csv') -NoTypeInformation -Encoding utf8
if (@($discovery | Where-Object { [string]$_.Identity -eq $BatchName }).Count -ne 1) {
    $st.Summary = "Exact batch '$BatchName' was not found uniquely in this tenant. Nothing submitted."; $st.Phase = 'NotFound'; Set-T0ChildStatus $st; exit 6
}
$batch = Get-MigrationBatch -Identity $BatchName -ErrorAction Stop
$status = [string]$batch.Status
$st.BatchStatus = $status; Set-T0ChildStatus $st
Write-Host "Batch $BatchName status: $status" -ForegroundColor Yellow
if ($Submit) {
    if ($status -in @('Synced','SyncedWithErrors')) {
        $st.Phase = 'Submitting'; $st.SubmitAttempted = $true; Set-T0ChildStatus $st
        Write-Host "Executing: Complete-MigrationBatch -Identity '$BatchName'" -ForegroundColor Yellow
        Complete-MigrationBatch -Identity $BatchName -Confirm:$false -ErrorAction Stop
        $st.Submitted = $true; $st.Phase = 'Submitted'; Set-T0ChildStatus $st
        [void](Send-T0Teams -Title 'Complete-MigrationBatch submitted' -Level 'SUCCESS' -Text "Cutover has been submitted for **$BatchName**. Monitoring continues until every user is Completed; the EXO cutover report starts automatically at 100%." -Facts ([ordered]@{ Batch = $BatchName; 'Status before submit' = $status }))
        [void](Send-T0Mail -Subject "EXO cutover submitted | $BatchName" -Body "Complete-MigrationBatch was submitted for $BatchName at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss'). Status before submit: $status.")
    } elseif ($status -in @('Completing','Completed','CompletedWithErrors','Starting','Queued')) {
        Write-Host "Batch is already '$status'. Monitoring only; nothing is submitted." -ForegroundColor Yellow
    } else {
        $st.Summary = "Batch status is '$status'. Cutover can only be submitted from Synced / SyncedWithErrors. Nothing submitted."
        $st.Phase = 'NotSynced'; Set-T0ChildStatus $st; exit 5
    }
} elseif ($status -in @('Synced','SyncedWithErrors')) {
    $st.Summary = "Batch is still '$status' and a previous submission is recorded as uncertain. Verify in EXO, then use T-0 menu > Verify to clear it. Nothing submitted."
    $st.Phase = 'NotSubmitted'; Set-T0ChildStatus $st; exit 5
}
$deadline = (Get-Date).AddMinutes($MonitorMinutes)
$lastKey = ''; $lastTeams = [datetime]::MinValue; $lastMail = [datetime]::MinValue; $failedAlerted = @{}
$st.Phase = 'Monitoring'
while ($true) {
    $batch = Get-MigrationBatch -Identity $BatchName -ErrorAction Stop
    $bs = [string]$batch.Status
    $users = @(Get-MigrationUser -BatchId $BatchName -ResultSize Unlimited -ErrorAction Stop)   # one bulk call per poll
    $total = $users.Count
    $done = @($users | Where-Object { [string]$_.Status -eq 'Completed' }).Count
    $failedUsers = @($users | Where-Object { [string]$_.Status -match 'Failed|Corrupted' })
    $pending = @($users | Where-Object { [string]$_.Status -ne 'Completed' } | ForEach-Object {
        $id = [string]$_.Identity
        [pscustomobject]@{ User = $id; Status = [string]$_.Status; ErrorSummary = [string]$_.ErrorSummary; Action = (Get-T0PendingAction -Status ([string]$_.Status) -Id $id) } })
    $pct = 0; if ($total -gt 0) { $pct = [int][Math]::Floor(100 * $done / $total) }
    $st.BatchStatus = $bs; $st.Completed = $done; $st.Total = $total; $st.Failed = $failedUsers.Count; $st.Pending = $pending.Count; $st.Percent = $pct
    $st.Summary = "$bs | $done/$total completed | $($pending.Count) pending | $($failedUsers.Count) failed"
    Set-T0ChildStatus $st
    Write-Progress -Activity "EXO cutover $BatchName" -Status $st.Summary -PercentComplete $pct
    Write-Host ("{0}  {1}  {2}" -f (Get-Date -Format 'HH:mm:ss'), (New-T0ProgressBar $pct), $st.Summary)
    $pendingCsv = Join-Path $OutDir 'Cutover_PendingUsers_Latest.csv'
    $key = "$bs/$done/$total/$($failedUsers.Count)"
    if ($key -ne $lastKey) {
        $users | Select-Object Identity, Status, BatchId | Export-Csv -LiteralPath (Join-Path $OutDir ("MigrationStatus_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))) -NoTypeInformation -Encoding utf8
        @($batch) | Select-Object Identity, Status, TotalCount | Export-Csv -LiteralPath (Join-Path $OutDir 'MigrationBatch_Status_Latest.csv') -NoTypeInformation -Encoding utf8
        $pending | Export-Csv -LiteralPath $pendingCsv -NoTypeInformation -Encoding utf8
        $users | Select-Object Identity, Status, ErrorSummary | Export-Csv -LiteralPath (Join-Path $OutDir 'Cutover_FinalUsers.csv') -NoTypeInformation -Encoding utf8
        if ($pending.Count) { $pending | Select-Object -First 25 | Format-Table User, Status, Action -AutoSize -Wrap | Out-Host }
    }
    if ($key -ne $lastKey -or ((Get-Date) - $lastTeams).TotalMinutes -ge $EmailIntervalMinutes) {
        $facts = [ordered]@{ Batch = $BatchName; 'Batch status' = $bs; Completed = "$done / $total"; Pending = $pending.Count; Failed = $failedUsers.Count }
        foreach ($p in @($pending | Sort-Object { if ($_.Status -match 'Failed|Corrupted') { 0 } else { 1 } } | Select-Object -First 12)) { $facts[$p.User] = "$($p.Status) - $($p.Action)" }
        if ($pending.Count -gt 12) { $facts['...'] = "$($pending.Count - 12) more in Cutover_PendingUsers_Latest.csv" }
        [void](Send-T0Teams -Title "EXO cutover progress: $pct% (pending $($pending.Count))" -Level 'PROGRESS' -Text ((New-T0ProgressBar $pct) + "`n`nEXO cutover report is ON HOLD until every user is Completed.") -Facts $facts)
        $lastTeams = Get-Date
    }
    $newFailed = @($failedUsers | Where-Object { -not $failedAlerted.ContainsKey([string]$_.Identity) })
    if ($newFailed.Count) {
        foreach ($f in $newFailed) { $failedAlerted[[string]$f.Identity] = $true }
        $ff = [ordered]@{}; foreach ($f in @($newFailed | Select-Object -First 12)) { $ff[[string]$f.Identity] = Get-T0PendingAction -Status ([string]$f.Status) -Id ([string]$f.Identity) }
        [void](Send-T0Teams -Title "Cutover: $($newFailed.Count) user(s) FAILED" -Level 'ERROR' -Text 'These mailboxes failed during cutover. Run the command shown for each user to see the reason.' -Facts $ff)
        [void](Send-T0Mail -High -Subject "HIGH PRIORITY | EXO cutover failures | $BatchName" -Body (($newFailed | ForEach-Object { "$($_.Identity) : $($_.Status) : $($_.ErrorSummary)" }) -join "`r`n") -Attachments @($pendingCsv))
    }
    if (((Get-Date) - $lastMail).TotalMinutes -ge $EmailIntervalMinutes) {
        [void](Send-T0Mail -Subject "EXO status | $BatchName | $bs | $pct% | pending $($pending.Count)" -Body ("EXO MIGRATION STATUS`r`nChecked: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`r`nBatch: $BatchName`r`nStatus: $bs`r`nCompleted: $done/$total | Pending: $($pending.Count) | Failed: $($failedUsers.Count) | Progress: $pct%`r`n`r`nPending users:`r`n" + (($pending | Select-Object -First 50 | ForEach-Object { "$($_.User) : $($_.Status) : $($_.Action)" }) -join "`r`n")) -Attachments @((Join-Path $OutDir 'MigrationBatch_Status_Latest.csv'), $pendingCsv))
        $lastMail = Get-Date
    }
    $lastKey = $key
    if ($bs -eq 'Completed' -and $total -gt 0 -and $done -eq $total) {
        $st.Phase = 'Completed'; $st.Percent = 100; $st.Summary = "Completed | $done/$total mailboxes completed"; Set-T0ChildStatus $st
        [void](Send-T0Mail -Subject "EXO cutover COMPLETED | $BatchName | 100%" -Body "Migration batch $BatchName reports Completed and all $total migration users are Completed. The EXO cutover report starts now." -Attachments @(Join-Path $OutDir 'MigrationBatch_Status_Latest.csv'))
        exit 0
    }
    if ($bs -in @('CompletedWithErrors','Failed','Corrupted','Stopped') -or ($total -gt 0 -and $failedUsers.Count -gt 0 -and ($done + $failedUsers.Count) -eq $total)) {
        $st.Phase = 'Terminal'; $st.Summary = "Batch reached '$bs' | $done/$total completed | $($failedUsers.Count) failed. EXO report on hold - see Cutover_PendingUsers_Latest.csv."; Set-T0ChildStatus $st
        [void](Send-T0Mail -High -Subject "HIGH PRIORITY | EXO cutover $bs | $BatchName" -Body $st.Summary -Attachments @((Join-Path $OutDir 'MigrationBatch_Status_Latest.csv'), $pendingCsv))
        exit 2
    }
    if ((Get-Date) -ge $deadline) {
        $st.Phase = 'MonitorWindowElapsed'; $st.Summary = "Still $bs after $MonitorMinutes min ($done/$total). Resume T-0 to keep monitoring; nothing will be resubmitted."; Set-T0ChildStatus $st
        exit 4
    }
    Start-Sleep -Seconds $PollSeconds
}
'@

# Removal re-check: collects the facts behind every Preflight reason (SOURCE or TARGET side).
$script:T0RemovalCheckText = @'
param([ValidateSet('Source','Target')][string]$Side,[string]$CandidatesCsv,[string]$OutputCsv,[string]$GroupMail,[string]$TenantId,[string]$ClientId)
$ErrorActionPreference = 'Stop'
$rows = @(Import-Csv -LiteralPath $CandidatesCsv)
$col = if ($Side -eq 'Source') { 'S-UserPrincipalName' } else { 'T-UserPrincipalName' }
$ids = @($rows | ForEach-Object { ([string]$_.$col).Trim() } | Where-Object { $_ } | Sort-Object -Unique)
Set-T0ChildStatus @{ Phase = 'Connecting'; Summary = "Checking $($ids.Count) users in the $Side tenant" }
Import-Module ExchangeOnlineManagement -ErrorAction Stop
Connect-ExchangeOnline -ShowBanner:$false
$graph = $false
if (Get-Module -ListAvailable Microsoft.Graph.Users) {
    try {
        $gp = @{ Scopes = @('User.Read.All','Directory.Read.All'); NoWelcome = $true; ErrorAction = 'Stop' }
        if ($TenantId) { $gp.TenantId = $TenantId }; if ($ClientId) { $gp.ClientId = $ClientId }
        Connect-MgGraph @gp | Out-Null; $graph = $true
    } catch { Write-Host "Graph not available ($($_.Exception.Message)) - licence facts skipped." -ForegroundColor Yellow }
}
$groupLookup = @{}
if ($Side -eq 'Source' -and $GroupMail) {
    try { foreach ($m in @(Get-DistributionGroupMember -Identity $GroupMail -ResultSize Unlimited -ErrorAction Stop)) { foreach ($v in @($m.PrimarySmtpAddress, $m.WindowsLiveID)) { if ($v) { $groupLookup[([string]$v).ToLowerInvariant()] = $true } } } } catch { Write-Host "Group lookup failed: $($_.Exception.Message)" -ForegroundColor Yellow }
}
$out = foreach ($id in $ids) {
    $f = [ordered]@{ Side = $Side; Identity = $id; Found = $false; RecipientType = ''; ExchangeGuid = ''; LitigationHold = ''; InPlaceHolds = ''; LegacyExchangeDN = ''; ExternalEmailAddress = ''; X500 = ''; EmailAddresses = ''; HasExchangeLicense = ''; HasCrossTenantLicense = ''; InMigrationGroup = ''; Error = '' }
    try {
        if ($Side -eq 'Source') {
            $m = Get-EXOMailbox -Identity $id -Properties LitigationHoldEnabled, InPlaceHolds, LegacyExchangeDN, EmailAddresses, ExchangeGuid, RecipientTypeDetails -ErrorAction Stop
            $f.Found = $true; $f.RecipientType = [string]$m.RecipientTypeDetails; $f.ExchangeGuid = [string]$m.ExchangeGuid
            $f.LitigationHold = $(if ($m.LitigationHoldEnabled) { 'Yes' } else { 'No' }); $f.InPlaceHolds = $(if (@($m.InPlaceHolds).Count) { @($m.InPlaceHolds) -join ';' } else { 'None' })
            $f.LegacyExchangeDN = [string]$m.LegacyExchangeDN; $f.EmailAddresses = (@($m.EmailAddresses) -join ';')
            if ($GroupMail) { $f.InMigrationGroup = $(if ($groupLookup.ContainsKey($id.ToLowerInvariant()) -or $groupLookup.ContainsKey(([string]$m.PrimarySmtpAddress).ToLowerInvariant())) { 'Yes' } else { 'No' }) }
        } else {
            $u = Get-MailUser -Identity $id -ErrorAction Stop
            $f.Found = $true; $f.RecipientType = [string]$u.RecipientTypeDetails; $f.ExchangeGuid = [string]$u.ExchangeGuid
            $f.ExternalEmailAddress = [string]$u.ExternalEmailAddress; $f.X500 = (@($u.EmailAddresses | Where-Object { $_ -like 'X500:*' }) -join ';'); $f.EmailAddresses = (@($u.EmailAddresses) -join ';')
        }
    } catch {
        $f.Error = $_.Exception.Message
        try { $r = Get-Recipient -Identity $id -ErrorAction Stop; $f.Found = $true; $f.RecipientType = [string]$r.RecipientTypeDetails } catch {}
    }
    if ($graph) {
        try {
            $plans = @(Get-MgUserLicenseDetail -UserId $id -ErrorAction Stop | ForEach-Object { $_.ServicePlans })
            $f.HasExchangeLicense = $(if (@($plans | Where-Object { $_.ServicePlanName -match 'EXCHANGE_S_ENTERPRISE' -and $_.ProvisioningStatus -eq 'Success' }).Count) { 'Yes' } else { 'No' })
            $f.HasCrossTenantLicense = $(if (@($plans | Where-Object { $_.ServicePlanName -match 'EXCHANGEONLINE_T2TMBXMOVE' -and $_.ProvisioningStatus -eq 'Success' }).Count) { 'Yes' } else { 'No' })
        } catch { if (-not $f.Error) { $f.Error = "Licence: $($_.Exception.Message)" } }
    }
    New-Object psobject -Property $f
    Set-T0ChildStatus @{ Phase = 'Checking'; Summary = "$Side tenant: $id" }
}
@($out) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding utf8
Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$Side tenant: $(@($out).Count) users checked" }
exit 0
'@

# Removes the reviewed users from the EXO migration batch (the preload batch). Re-runnable: users
# already gone are reported as NotInBatch.
$script:T0BatchRemovalText = @'
param([string]$BatchName,[string]$ListCsv,[string]$OutputCsv)
$ErrorActionPreference = 'Stop'
$list = @(Import-Csv -LiteralPath $ListCsv)
Set-T0ChildStatus @{ Phase = 'Connecting'; Summary = "Removing $($list.Count) users from $BatchName" }
Import-Module ExchangeOnlineManagement -ErrorAction Stop
if (-not (Get-Command Get-MigrationUser -ErrorAction SilentlyContinue)) { Connect-ExchangeOnline -ShowBanner:$false }
$inBatch = @{}
foreach ($m in @(Get-MigrationUser -BatchId $BatchName -ResultSize Unlimited -ErrorAction Stop)) { $inBatch[([string]$m.Identity).ToLowerInvariant()] = $m }
Write-Host "Batch $BatchName currently has $($inBatch.Count) migration users." -ForegroundColor Cyan
$results = foreach ($r in $list) {
    $keys = @([string]$r.TargetPrimarySmtp, [string]$r.'T-UserPrincipalName') | Where-Object { $_ -and $_ -ne 'Not Found' } | ForEach-Object { $_.Trim().ToLowerInvariant() }
    $hit = $null; foreach ($k in $keys) { if ($inBatch.ContainsKey($k)) { $hit = $inBatch[$k]; break } }
    $o = [ordered]@{ DisplayName = $r.DisplayName; 'S-UserPrincipalName' = $r.'S-UserPrincipalName'; 'T-UserPrincipalName' = $r.'T-UserPrincipalName'; MigrationUser = ''; Result = ''; Detail = ''; TimeUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') }
    if (-not $hit) { $o.Result = 'NotInBatch'; $o.Detail = 'Not a member of this migration batch (already removed or never added)' }
    else {
        $o.MigrationUser = [string]$hit.Identity
        try { Remove-MigrationUser -Identity $hit.Identity -Confirm:$false -ErrorAction Stop; $o.Result = 'Removed'; $o.Detail = "Remove-MigrationUser -Identity '$($hit.Identity)'"; Write-Host "Removed $($hit.Identity)" -ForegroundColor Green }
        catch { $o.Result = 'Failed'; $o.Detail = $_.Exception.Message; Write-Host "FAILED $($hit.Identity): $($_.Exception.Message)" -ForegroundColor Red }
    }
    New-Object psobject -Property $o
}
@($results) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding utf8
$removed = @($results | Where-Object Result -eq 'Removed').Count; $failed = @($results | Where-Object Result -eq 'Failed').Count; $absent = @($results | Where-Object Result -eq 'NotInBatch').Count
Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$removed removed | $absent not in batch | $failed failed" }
if ($failed) { exit 3 } else { exit 0 }
'@

# Removes migrated (valid) users from the target security group listed in T0-Config.json (GroupRemoval.Group).
$script:T0GroupRemovalText = @'
param([string]$Group,[string]$ListCsv,[string]$OutputCsv,[string]$TenantId,[string]$ClientId)
$ErrorActionPreference = 'Stop'
$col = 'Member object ID or user principal name [memberObjectIdOrUpn] Required'
$upns = @(Import-Csv -LiteralPath $ListCsv | ForEach-Object { ([string]$_.$col).Trim() } | Where-Object { $_ })
Import-Module Microsoft.Graph.Groups -ErrorAction Stop
$gp = @{ Scopes = @('GroupMember.ReadWrite.All','User.Read.All'); NoWelcome = $true; ErrorAction = 'Stop' }
if ($TenantId) { $gp.TenantId = $TenantId }; if ($ClientId) { $gp.ClientId = $ClientId }
Connect-MgGraph @gp | Out-Null
$g = if ($Group -match '^[0-9a-fA-F-]{36}$') { Get-MgGroup -GroupId $Group } else { Get-MgGroup -Filter "mail eq '$Group' or displayName eq '$Group'" | Select-Object -First 1 }
if (-not $g) { throw "Group '$Group' not found in the target tenant." }
$members = @{}; foreach ($m in @(Get-MgGroupMember -GroupId $g.Id -All)) { $members[$m.Id] = $true }
$results = foreach ($u in $upns) {
    $o = [ordered]@{ User = $u; Group = $g.DisplayName; Result = ''; Detail = '' }
    try {
        $user = Get-MgUser -UserId $u -Property Id -ErrorAction Stop
        if (-not $members.ContainsKey($user.Id)) { $o.Result = 'NotMember' }
        else { Remove-MgGroupMemberDirectoryObjectByRef -GroupId $g.Id -DirectoryObjectId $user.Id -ErrorAction Stop; $o.Result = 'Removed' }
    } catch { $o.Result = 'Failed'; $o.Detail = $_.Exception.Message }
    New-Object psobject -Property $o
}
@($results) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding utf8
$failed = @($results | Where-Object Result -eq 'Failed').Count
Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$(@($results | Where-Object Result -eq 'Removed').Count) removed | $(@($results | Where-Object Result -eq 'NotMember').Count) not member | $failed failed" }
if ($failed) { exit 3 } else { exit 0 }
'@

# SIMULATION worker: same windows, same sign-in lock/gap, same alerts and output file layouts as the
# real scripts - but no tenant command is executed. Data is fictional (example.com).
$script:T0MockText = @'
param([string]$Scenario,[string]$OutDir,[string]$InputCsv,[string]$OutputCsv,[string]$InputFolder,[string]$OutputFolder,[string[]]$Files,[string]$BatchName,
      [string]$UserCSVPath,[string]$CsvPath,[string]$ExportPath,[string]$InputFile,[string]$OutputRoot,[string]$ListCsv,[string]$CandidatesCsv,[string]$Side,[string]$FullAccessCsv,[string]$SendAsCsv,[string]$SendOnBehalfCsv,[int]$Seconds = 3)
$ErrorActionPreference = 'Stop'
Write-Host "[SIMULATION] $Scenario - no tenant command is executed." -ForegroundColor Yellow
if ($env:T0_SIM_FAIL -and $env:T0_SIM_FAIL -eq $Scenario) { throw "Simulated failure requested for $Scenario (T0_SIM_FAIL)" }
if ($OutDir) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
Set-T0ChildStatus @{ Phase = 'Signing in (simulated)'; Summary = 'Simulated sign-in' }
[void](Invoke-T0WithAuthLock -Label 'Connect-ExchangeOnline (simulated)' -Action { Start-Sleep -Seconds 2 })
$batch = if ($BatchName) { $BatchName } else { $env:T0_BATCH }
switch ($Scenario) {
    'SPO_COMPAT' {
        Start-Sleep -Seconds $Seconds
        $ok = $env:T0_SIM_SPO -ne 'NotCompatible'
        New-Object psobject -Property ([ordered]@{ CheckedUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss'); SourceAdminUrl = 'SIMULATED'; PartnerHostUrl = 'SIMULATED'; CompatibilityStatus = $(if ($ok) { 'Compatible' } else { 'Incompatible' }); Relationship = $(if ($ok) { 'GoodToProceed' } else { 'NotGoodToProceed' }); Result = $(if ($ok) { 'PASS' } else { 'FAIL' }) }) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = $(if ($ok) { 'Compatible | GoodToProceed (simulated)' } else { 'NOT compatible (simulated)' }) }
        if (-not $ok) { exit 2 }
    }
    'DELEGATIONS' {
        Start-Sleep -Seconds $Seconds
        $rows = foreach ($set in @(@('FullAccess', $FullAccessCsv), @('SendAs', $SendAsCsv), @('SendOnBehalf', $SendOnBehalfCsv))) { if ($set[1] -and (Test-Path -LiteralPath $set[1])) { foreach ($r in @(Import-Csv -LiteralPath $set[1])) { [pscustomobject]@{ Type = $set[0]; Mailbox = $r.Mailbox; Delegate = $r.Delegate; Result = 'Applied'; Detail = 'SIMULATED' } } } }
        @($rows) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$(@($rows).Count) delegation(s) applied (simulated)" }
    }
    'PREFLIGHT' {
        Start-Sleep -Seconds $Seconds
        $users = @(Import-Csv -LiteralPath $UserCSVPath)
        $dir = Join-Path (Join-Path $OutputFolder 'Logs') $batch
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $i = 0
        $res = foreach ($u in $users) {
            $i++
            $sr = 'None'; $tr = 'None'; $stt = 'Valid'
            if ($i -eq 3) { $stt = 'Invalid'; $sr = 'LitigationHoldEnabled' }
            if ($i -eq 5) { $stt = 'Invalid'; $tr = 'Target mail user not found' }
            [pscustomobject][ordered]@{ DisplayName = "Demo User $i"; 'S-UserPrincipalName' = $u.'S-UserPrincipalName'; 'T-UserPrincipalName' = $u.'T-UserPrincipalName'; Status = $stt
                SourceRecipientType = 'UserMailbox'; TargetRecipientType = $(if ($i -eq 5) { 'Not Found' } else { 'MailUser' }); TargetPrimarySmtp = $(if ($i -eq 5) { 'Not Found' } else { $u.'T-Mail' })
                SourceLicenses = 'SPE_E3'; TargetLicenses = 'SPE_E3'; ExchangeEnabled = $true; SourceExchangeGuid = [guid]::NewGuid(); TargetExchangeGuid = ''; PrimarySmtp = $u.'S-Mail'
                SourceLitigationHold = $(if ($i -eq 3) { 'Yes' } else { 'No' }); SourceInPlaceHolds = 'None'; TargetExternalEmail = "SMTP:$($u.'S-Mail')"; TargetAddress = ''; SourceExchangeDN = "/o=Demo/cn=user$i"; TargetX500DNAddress = "X500:/o=Demo/cn=user$i"
                SourceEmailAddresses = "SMTP:$($u.'S-Mail')"; GrantSendOnBehalfTo = 'None'; MigrationScopeGroup = 'Yes'; GroupCheckPerformed = 'Yes'; MatchedAttributes = 'ExchangeGuid'; SourceReasons = $sr; TargetReasons = $tr }
        }
        $res | Export-Csv -LiteralPath (Join-Path $dir 'CombinedResults.csv') -NoTypeInformation
        $res | Where-Object Status -eq 'Valid' | Export-Csv -LiteralPath (Join-Path $dir 'ValidUsers.csv') -NoTypeInformation
        $res | Where-Object Status -eq 'Invalid' | Export-Csv -LiteralPath (Join-Path $dir 'InvalidUsers.csv') -NoTypeInformation
        $res | Where-Object Status -eq 'Valid' | Select-Object @{ n = 'EmailAddress'; e = { $_.TargetPrimarySmtp } } | Export-Csv -LiteralPath (Join-Path $dir 'ValidUsers_EmailAddress.csv') -NoTypeInformation
        $v = @($res | Where-Object Status -eq 'Valid')
        @([pscustomobject]@{ MailboxPrimarySmtpAddress = $v[0].PrimarySmtp; MailboxGuid = ''; MailboxDisplayName = $v[0].DisplayName; DelegateDisplayName = $v[1].DisplayName; DelegatePrimarySmtpAddress = $v[1].PrimarySmtp; DelegateMailboxExchangeGuid = ''; AccessType = 'FullAccess' }) | Export-Csv -LiteralPath (Join-Path $dir 'FullAccessPermissions.csv') -NoTypeInformation
        @([pscustomobject]@{ MailboxPrimarySmtpAddress = $v[1].PrimarySmtp; MailboxGuid = ''; MailboxDisplayName = $v[1].DisplayName; DelegateDisplayName = $v[0].DisplayName; DelegatePrimarySmtpAddress = $v[0].PrimarySmtp; DelegateMailboxExchangeGuid = ''; AccessType = 'SendAs' }) | Export-Csv -LiteralPath (Join-Path $dir 'SendAsPermissions.csv') -NoTypeInformation
        @() | Export-Csv -LiteralPath (Join-Path $dir 'SendOnBehalfPermissions.csv') -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$($v.Count) valid | $(@($res).Count - $v.Count) invalid (simulated)" }
    }
    'INPROGRESS' {
        foreach ($k in 1..2) { Set-T0ChildStatus @{ Phase = 'Reporting'; Summary = "InProgress report pass $k/2" }; Start-Sleep -Seconds $Seconds }
        foreach ($f in @(Get-ChildItem -LiteralPath $InputFolder -Filter '*.csv' -File | Where-Object { -not $Files -or $Files -contains $_.Name })) {
            $p = $f.BaseName -split '-'
            $name = '{0}-EXO-1ST-{1}-{2}-{3}.csv' -f (Get-Date -Format 'yyyyMMdd'), $p[1], $p[2], $p[3]
            @(Import-Csv -LiteralPath $f.FullName) | ForEach-Object { [pscustomobject][ordered]@{ 'S-UserPrincipalName' = $_.'S-UserPrincipalName'; 'S-PrimarySMTP' = $_.'S-Mail'; 'T-UserPrincipalName' = $_.'T-UserPrincipalName'; 'T-PrimarySMTP' = $_.'T-Mail'; Status = 'Synced'; MigrationState = 'Synced'; PercentComplete = 95; SourceMailboxSize = '1.2 GB'; Sourcedeleteditemsize = '10 MB'; SourceItemcount = 1200; SourceDeleteditemcount = 10 } } |
                Export-Csv -LiteralPath (Join-Path $OutputFolder $name) -NoTypeInformation
        }
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = 'InProgress report simulated' }
    }
    'RCHECK' {
        $col = if ($Side -eq 'Source') { 'S-UserPrincipalName' } else { 'T-UserPrincipalName' }
        Start-Sleep -Seconds $Seconds
        $rows = foreach ($r in @(Import-Csv -LiteralPath $CandidatesCsv)) {
            $hold = [string]$r.SourceReasons -match 'LitigationHold'
            [pscustomobject][ordered]@{ Side = $Side; Identity = $r.$col; Found = $true; RecipientType = $(if ($Side -eq 'Source') { 'UserMailbox' } else { 'MailUser' }); ExchangeGuid = '00000000-0000-0000-0000-000000000001'
                LitigationHold = $(if ($hold) { 'Yes' } else { 'No' }); InPlaceHolds = 'None'; LegacyExchangeDN = '/o=Demo/cn=x'; ExternalEmailAddress = "SMTP:$($r.PrimarySmtp)"; X500 = 'X500:/o=Demo/cn=x'; EmailAddresses = "SMTP:$($r.PrimarySmtp)"
                HasExchangeLicense = 'Yes'; HasCrossTenantLicense = 'Yes'; InMigrationGroup = 'Yes'; Error = '' }
        }
        @($rows) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$Side tenant: $(@($rows).Count) users checked (simulated)" }
    }
    'REMOVALS' {
        Start-Sleep -Seconds $Seconds
        $rows = foreach ($r in @(Import-Csv -LiteralPath $ListCsv)) { [pscustomobject][ordered]@{ DisplayName = $r.DisplayName; 'S-UserPrincipalName' = $r.'S-UserPrincipalName'; 'T-UserPrincipalName' = $r.'T-UserPrincipalName'; MigrationUser = $r.'T-UserPrincipalName'; Result = 'Removed'; Detail = 'SIMULATED Remove-MigrationUser'; TimeUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') } }
        @($rows) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$(@($rows).Count) removed (simulated)" }
    }
    'GROUP_REMOVALS' {
        Start-Sleep -Seconds $Seconds
        $col = 'Member object ID or user principal name [memberObjectIdOrUpn] Required'
        @(Import-Csv -LiteralPath $ListCsv | ForEach-Object { [pscustomobject]@{ User = $_.$col; Group = 'SIMULATED-GROUP'; Result = 'Removed'; Detail = 'SIMULATED' } }) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = 'Group removals simulated' }
    }
    'CUTOVER' {
        Set-T0ChildStatus @{ Phase = 'Submitting'; SubmitAttempted = $true; Submitted = $false; Percent = 0; Summary = 'Submitting (simulated)' }
        Start-Sleep -Seconds 1
        $ids = @()
        if ($InputCsv -and (Test-Path -LiteralPath $InputCsv)) {
            $gone = @{}; if ($ListCsv -and (Test-Path -LiteralPath $ListCsv)) { foreach ($x in @(Import-Csv -LiteralPath $ListCsv | Where-Object Result -eq 'Removed')) { $gone[([string]$x.'T-UserPrincipalName').ToLowerInvariant()] = $true } }
            $ids = @(Import-Csv -LiteralPath $InputCsv | Where-Object { -not $gone.ContainsKey(([string]$_.'T-UserPrincipalName').ToLowerInvariant()) } | ForEach-Object { [string]$_.'T-Mail' })
        }
        if (-not $ids.Count) { $ids = @(1..4 | ForEach-Object { "demo.user0$_@target.example.com" }) }
        $total = $ids.Count; $nFail = [Math]::Min([int]('0' + $env:T0_SIM_CUTOVER_FAIL), $total - 1); $okTotal = $total - $nFail
        foreach ($step in 0..$okTotal) {
            $pct = [int][Math]::Floor(100 * $step / $total); $fl = $(if ($step -eq $okTotal) { $nFail } else { 0 }); $pend = $total - $step - $fl
            $bs = $(if ($pend -gt 0) { 'Completing' } elseif ($fl) { 'CompletedWithErrors' } else { 'Completed' })
            Set-T0ChildStatus @{ Phase = 'Monitoring'; SubmitAttempted = $true; Submitted = $true; BatchStatus = $bs; Completed = $step; Total = $total; Failed = $fl; Pending = $pend; Percent = $pct; Summary = "$bs | $step/$total completed | $pend pending | $fl failed" }
            $facts = [ordered]@{ 'Batch status' = $bs; Completed = "$step / $total"; Pending = $pend; Failed = $fl }
            for ($k = $step; $k -lt $total -and $facts.Count -lt 16; $k++) { $facts[$ids[$k]] = $(if ($k -ge $okTotal -and $fl) { 'Failed - TooManyBadItemsPermanentException (simulated)' } else { 'Completing - In progress - no action yet' }) }
            [void](Send-T0Teams -Title "EXO cutover progress: $pct% (pending $pend)" -Level 'PROGRESS' -Text ((New-T0ProgressBar $pct) + "`n`nEXO cutover report is ON HOLD until every user is Completed.") -Facts $facts)
            Write-Host ("{0}  {1}  {2}" -f (Get-Date -Format 'HH:mm:ss'), (New-T0ProgressBar $pct), $bs)
            Start-Sleep -Seconds 2
        }
        $k = 0
        @($ids | ForEach-Object { $k++; if ($k -gt $okTotal) { [pscustomobject]@{ Identity = $_; Status = 'Failed'; ErrorSummary = 'TooManyBadItemsPermanentException (simulated)' } } else { [pscustomobject]@{ Identity = $_; Status = 'Completed'; ErrorSummary = '' } } }) | Export-Csv -LiteralPath (Join-Path $OutDir 'Cutover_FinalUsers.csv') -NoTypeInformation -Encoding UTF8
        New-Object psobject -Property ([ordered]@{ Identity = $env:T0_BATCH; Status = $(if ($nFail) { 'CompletedWithErrors' } else { 'Completed' }); TotalCount = $total }) | Export-Csv -LiteralPath (Join-Path $OutDir 'MigrationBatch_Status_Latest.csv') -NoTypeInformation -Encoding UTF8
        if ($nFail) {
            [void](Send-T0Teams -Title "Cutover: $nFail user(s) FAILED" -Level 'ERROR' -Text 'These mailboxes failed during cutover (simulated).' -Facts ([ordered]@{ Users = (@($ids | Select-Object -Last $nFail) -join ', ') }))
            Set-T0ChildStatus @{ Phase = 'Terminal'; SubmitAttempted = $true; Submitted = $true; BatchStatus = 'CompletedWithErrors'; Completed = $okTotal; Total = $total; Failed = $nFail; Pending = 0; Percent = [int][Math]::Floor(100 * $okTotal / $total); Summary = "CompletedWithErrors | $okTotal/$total completed | $nFail failed (simulated)" }
            exit 2
        }
        Set-T0ChildStatus @{ Phase = 'Completed'; SubmitAttempted = $true; Submitted = $true; BatchStatus = 'Completed'; Completed = $total; Total = $total; Failed = 0; Pending = 0; Percent = 100; Summary = "Completed | $total/$total completed (simulated)" }
    }
    'EXO_REPORTS' {
        Start-Sleep -Seconds $Seconds
        foreach ($f in @(Get-ChildItem -LiteralPath $InputFolder -Filter '*.csv' -File | Where-Object { -not $Files -or $Files -contains $_.Name })) {
            @(Import-Csv -LiteralPath $f.FullName) | ForEach-Object { [pscustomobject][ordered]@{ BatchName = $f.BaseName; 'S-UserPrincipalName' = $_.'S-UserPrincipalName'; 'T-UserPrincipalName' = $_.'T-UserPrincipalName'; MigrationState = 'Success'; PercentComplete = 100 } } |
                Export-Csv -LiteralPath (Join-Path $OutputFolder ($f.BaseName + '-CUTOVER-SIMULATION.csv')) -NoTypeInformation
        }
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = 'EXO cutover report simulated' }
    }
    'POSTFWD' {
        Start-Sleep -Seconds $Seconds
        $dir = Join-Path $OutputRoot "${batch}_PostCutoverForwardingCheck"; New-Item -ItemType Directory -Path $dir -Force | Out-Null
        @(Import-Csv -LiteralPath $InputFile | ForEach-Object { [pscustomobject][ordered]@{ PrimarySMTPAddress = $_.PrimarySMTPAddress; DisplayName = 'Demo'; RecipientTypeDetails = 'MailUser'; ExternalEmailAddress = ($_.PrimarySMTPAddress -replace '@source\.', '@target.'); ValidForwarding = 'Yes'; Comments = 'SIMULATED'; ProcessedUTC = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') } }) |
            Export-Csv -LiteralPath (Join-Path $dir "$batch.csv") -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = 'Post-forwarding check simulated' }
    }
    'ODB_PROVISION' {
        Start-Sleep -Seconds $Seconds
        $i = 0
        @(Import-Csv -LiteralPath $CsvPath | ForEach-Object { $i++; $p = ($i % 2 -eq 0); [pscustomobject][ordered]@{ User = $_.UserPrincipalName; Status = $(if ($p) { 'Provisioned' } else { 'Not Provisioned' }); OneDriveUrl = $(if ($p) { 'https://target-my.sharepoint.example.com/personal/' + ($_.UserPrincipalName -replace '[@.]', '_') } else { 'N/A' }); ActionTaken = $(if ($p) { 'None' } else { 'None (check only)' }) } }) |
            Export-Csv -LiteralPath $ExportPath -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = 'ODB provisioning simulated' }
    }
    'ODB_MIGRATE' {
        Start-Sleep -Seconds $Seconds
        @(Import-Csv -LiteralPath $CsvPath | ForEach-Object { [pscustomobject][ordered]@{ BatchId = 'SIM'; SourceUserPrincipalName = $_.SourceUserPrincipalName; TargetUserPrincipalName = $_.TargetUserPrincipalName; MoveJobId = [guid]::NewGuid(); Status = 'Started' } }) |
            Export-Csv -LiteralPath (Join-Path (Split-Path $CsvPath -Parent) ("MigrationResults_{0}.csv" -f (Get-Date -Format 'yyyyMMddHHmmss'))) -NoTypeInformation
        Set-T0ChildStatus @{ Phase = 'Done'; Summary = 'OneDrive moves started (simulated)' }
    }
    default { Start-Sleep -Seconds $Seconds; $target = if ($OutputFolder) { $OutputFolder } elseif ($OutDir) { $OutDir } else { $env:TEMP }; New-Item -ItemType Directory -Path $target -Force | Out-Null; "SIMULATION_ONLY: $Scenario" | Set-Content -LiteralPath (Join-Path $target "$Scenario-SIMULATION.txt") -Encoding UTF8; Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$Scenario simulated" } }
}
exit 0
'@
#endregion


#region ---- Background watcher (separate hidden process: alert spool + 10-second screenshots + MFA OCR) ----
# Runs out-of-process on purpose: nothing here can crash or slow down the main console.
$script:T0WatcherText = @'
param([int]$ParentPid,[string]$EnvFile,[string]$OptFile)
$envData = Get-Content -LiteralPath $EnvFile -Raw | ConvertFrom-Json
foreach ($p in $envData.PSObject.Properties) { [Environment]::SetEnvironmentVariable($p.Name, [string]$p.Value) }
. $env:T0_LIB
$env:T0_NODE = 'Watcher'
$o = Get-Content -LiteralPath $OptFile -Raw | ConvertFrom-Json
function ConvertTo-T0Ordered($obj) { if ($null -eq $obj) { return $null }; $h = [ordered]@{}; foreach ($p in $obj.PSObject.Properties) { $h[$p.Name] = $p.Value }; return $h }
$sentDir = Join-Path $o.Spool 'sent'; $failDir = Join-Path $o.Spool 'failed'
New-Item -ItemType Directory -Path $sentDir, $failDir -Force | Out-Null
$seen = @{}; $fallback = @{}; $tick = 0; $nextShot = Get-Date; $lastPurge = Get-Date; $lastBoard = Get-Date; $shotWarned = $false
[void](Write-T0Line "Watcher started (PID $PID): alert spool + screenshot every $($o.Interval)s (screens: $($o.Screens))")
while ($true) {
    $stop = (Test-Path -LiteralPath $o.StopFile) -or -not (Get-Process -Id $ParentPid -ErrorAction SilentlyContinue)
    foreach ($f in @(Get-ChildItem -LiteralPath $o.Spool -Filter '*.json' -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
        $item = Read-T0Json $f.FullName
        if (-not $item) { continue }
        $ok = $true
        try {
            if ($item.Teams) { $ok = Send-T0Teams -Title $item.Title -Text $item.Text -Level $item.Level -Facts (ConvertTo-T0Ordered $item.Facts) -ImageBase64 $item.Image }
            if ($item.Email) { [void](Send-T0Mail -Subject $item.Subject -Body $item.Body -Attachments @($item.Attachments) -High:([bool]$item.High)) }
        } catch { $ok = $false; [void](Write-T0Line "Watcher alert error: $($_.Exception.Message)" 'WARN') }
        $dest = $sentDir
        if ($item.Teams -and -not $ok -and (Get-T0Env 'T0_TEAMS_WEBHOOK') -and ((Get-T0Env 'T0_LIVE' '0') -eq '1' -or (Get-T0Env 'T0_SIM_ALERTS' '1') -eq '1')) { $dest = $failDir }
        Move-Item -LiteralPath $f.FullName -Destination (Join-Path $dest $f.Name) -Force -ErrorAction SilentlyContinue
    }
    if ($stop) { break }
    if ($o.Screens -and (Get-Date) -ge $nextShot) {
        $nextShot = (Get-Date).AddSeconds([int]$o.Interval); $tick++
        $t = Get-Date
        $file = Join-Path $o.Auto ($t.ToString('yyyyMMdd_HHmmss') + '.jpg')
        $shot = $null
        try { $shot = Save-T0Screenshot -Path $file -Quality ([int]$o.Quality) } catch { if (-not $shotWarned) { [void](Write-T0Line "Screenshot failed (will keep trying): $($_.Exception.Message)" 'WARN'); $shotWarned = $true } }
        $watches = @()
        foreach ($w in @(Get-ChildItem -LiteralPath $o.Watch -Filter '*.json' -File -ErrorAction SilentlyContinue)) {
            $info = Read-T0Json $w.FullName
            if (-not $info) { continue }
            try { if ([datetime]$info.Expires -lt (Get-Date)) { Remove-Item -LiteralPath $w.FullName -Force -ErrorAction SilentlyContinue; continue } } catch {}
            $watches += $info
        }
        if ($shot -and $watches.Count) {
            $info = $watches | Sort-Object Started -Descending | Select-Object -First 1
            $lines = $null
            if ($o.WinPs -and (Test-Path -LiteralPath $o.Ocr)) {
                try { $json = & $o.WinPs -NoLogo -NoProfile -ExecutionPolicy Bypass -File $o.Ocr -Path $shot 2>$null; if ($json) { $lines = ($json | Out-String) | ConvertFrom-Json } } catch {}
            }
            $hit = Find-T0MfaNumber $lines
            if ($hit) {
                $key = "$($info.Node)|$($info.Pid)|$($hit.Number)"
                if (-not $seen.ContainsKey($key)) {
                    $seen[$key] = Get-Date
                    $img = $null
                    try { $img = ConvertTo-T0JpegBase64 -Path $shot -MaxWidth 560 -Crop @{ X = $hit.X - 380; Y = $hit.Y - 260; W = $hit.W + 760; H = $hit.H + 460 } } catch {}
                    try { Copy-Item -LiteralPath $shot -Destination (Join-Path $o.Marked ('{0}_MFA_{1}.jpg' -f $t.ToString('yyyyMMdd_HHmmss'), ($info.Node -replace '[^A-Za-z0-9_-]', '_'))) -Force } catch {}
                    [void](Send-T0Teams -Title "MFA number: $($hit.Number)" -Level 'MFA' -Text "Open Microsoft Authenticator for **$($info.Upn)** and enter **$($hit.Number)**." -Facts ([ordered]@{ Step = $info.Node; Account = $info.Upn; Tenant = $info.Tenant; 'Seen at' = $t.ToString('HH:mm:ss') }) -ImageBase64 $img)
                }
            } else {
                $fk = "$($info.Node)|$($info.Pid)"
                if (-not $fallback.ContainsKey($fk)) { $fallback[$fk] = 0 }
                if ($fallback[$fk] -lt [int]$o.FallbackMax -and ($tick % 2 -eq 0)) {
                    $fallback[$fk]++
                    $img = $null; try { $img = ConvertTo-T0JpegBase64 -Path $shot -MaxWidth 720 } catch {}
                    [void](Send-T0Teams -Title "Sign-in on screen: $($info.Node)" -Level 'AUTH' -Text "Screen capture while waiting for **$($info.Upn)** to approve sign-in (frame $($fallback[$fk])/$($o.FallbackMax))." -ImageBase64 $img)
                }
            }
        }
    }
    if ([int]$o.BoardInterval -gt 0 -and ((Get-Date) - $lastBoard).TotalMinutes -ge [int]$o.BoardInterval) {
        $b = Read-T0Json $o.BoardFile
        if ($b) { [void](Send-T0Teams -Title 'T-0 progress board' -Level 'PROGRESS' -Facts (ConvertTo-T0Ordered $b)) }
        $lastBoard = Get-Date
    }
    if (((Get-Date) - $lastPurge).TotalSeconds -ge 60) {
        $cut = (Get-Date).AddMinutes(-1 * [int]$o.Retention)
        Get-ChildItem -LiteralPath $o.Auto -Filter '*.jpg' -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cut } | Remove-Item -Force -ErrorAction SilentlyContinue
        $lastPurge = Get-Date
    }
    Start-Sleep -Milliseconds 400
}
[void](Write-T0Line 'Watcher stopped.')
'@
#endregion

#region ---- Configuration ----
function Get-T0DefaultConfig {
    return [ordered]@{
        SetupComplete              = $false  # true = never ask the setup questions; only MASS + input file + batch are asked
        Region                     = ''      # optional label for the workspace folder name (MASS###-<Region>-date); empty = T0
        WorkspaceRoot              = ''      # where T-0 workspaces are created; empty = C:\M365-T0\Workspaces (LOCAL, not OneDrive-synced)
        BatchUserlistFolder        = ''      # where the batch user lists live; empty = <home>\NTT DATA EMEAL\...\Audit\Batch Userlists
        RunbookPath                = ''      # your runbook .xlsx; empty = Templates folder (Runbook-Template.xlsx / Runbook.xlsx)
        TeamsWebhookUrl            = ''      # Teams Workflows "post to channel when a webhook request is received" URL
        PostAlertsInSimulation     = $true   # simulation cards are prefixed [SIMULATION]
        OperatorName               = ''
        TargetAdminUpn             = ''
        SourceAdminUpn             = ''      # empty = each team script keeps its own source admin default
        TargetTenantId             = '48ced072-2493-4aac-bc0d-ab53a4da54d1'
        TargetGraphClientId        = 'bd9e473f-c0cf-465f-b6cb-4f9bac49825f'
        SourceTenantId             = '65e4e06f-f263-4c1f-becb-90deb8c2d9ff'
        MigrationEligibleGroup     = 'NTTGN-1CollabM365MigrationScope01@nttglobalnet.onmicrosoft.com'
        SourceSpoAdminUrl          = 'https://nttdatagroup-admin.sharepoint.com'
        TargetSpoAdminUrl          = 'https://nttdata-admin.sharepoint.com'
        SourceCrossTenantHostUrl   = 'https://nttdatagroup-my.sharepoint.com/'
        TargetCrossTenantHostUrl   = 'https://nttdata-my.sharepoint.com/'
        OdbTargetTenantPrefix      = 'nttdata'
        OdbRequestProvisioning     = $false  # true = Provisioning_Checks requests a OneDrive for not-provisioned users (original behaviour)
        OdbMonitorEmailMode        = 'Display' # Display (open in Outlook to review) | Send | None
        ChildScriptsSendTheirOwnEmails = $true  # team scripts keep sending their own emails (LIVE only)
        GroupRemoval               = [ordered]@{ Group = '' }   # target security group (object id / mail / name) to remove migrated users from; empty = skip
        CutoverMonitorMinutes      = 720
        SpoCompatibilityGate       = $true    # SharePoint cross-tenant compatibility must pass before Preflight/InProgress start
        DelegationAutoMapping      = $false   # FullAccess -AutoMapping when delegations are applied after cutover
        AuthStaggerSeconds         = 8
        ScreenshotIntervalSeconds  = 10
        ScreenshotRetentionMinutes = 240
        ScreenshotQuality          = 55
        MfaWatchMinutes            = 5
        MaxRunspaces               = 4
        MaxProcesses               = 4
        BoardPostIntervalMinutes   = 15
        HoldFailedWindows          = $true
        PimCheck = [ordered]@{
            Target = $true
            TargetExchangeAnyOf   = @('Exchange Administrator','Global Administrator')
            TargetSharePointAnyOf = @('SharePoint Administrator','Global Administrator')
            MinimumRemainingMinutes = 120
        }
        PimReminderAtEnd     = $false
        ApprovedScriptHashes = [ordered]@{}   # 'Preflight-Checks_Updated1.2-T0.ps1' = '<SHA256>' (optional pinning)
        OdbMapping = [ordered]@{
            FirstPartyMigrate     = [ordered]@{ File = 'ODB-1stParty-Migrate.csv';  Columns = @('SourceUserPrincipalName','TargetUserPrincipalName') }
            FirstPartyMonitor     = [ordered]@{ File = 'ODB-1stParty-Monitor.csv';  Columns = @('User','Source Tenant ID','SourceUserPrincipalName','TargetUserPrincipalName','Source Email Address','UserType') }
            ThirdPartyMigrate     = [ordered]@{ File = 'ODB-3rdParty-Migrate.csv';  Columns = @('SourceEmail','TargetEmail') }
            ThirdPartyMonitor     = [ordered]@{ File = 'ODB-3rdParty-Monitor.csv';  Columns = @('SourceEmail','TargetEmail','OneDriveUrl') }
        }
        Runbook = [ordered]@{
            Sheet = 'Cutover Tasks'
            OwnerFilter = 'Migration Factory'
            Tasks = @(
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Readiness assessment';      Nodes = @('COMPAT','SPO_COMPAT') }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Issue identification';      Nodes = @('COMPAT'); Comment = 'issues' }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Identities';                Nodes = @('PREFLIGHT','REMOVAL_VERDICT','REMOVALS'); Comment = 'removals' }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'User aligned scope';        Nodes = @('INPROGRESS') }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Migration Scripts to use';  Nodes = @('COMPAT'); Comment = 'scripts' }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Reporting to use';          Nodes = @('COMPAT'); Comment = 'scripts' }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Mailbox Delegation';        Nodes = @('PREFLIGHT') }
                [ordered]@{ Section = 'Pre-Flight Checks'; Name = 'Mailbox Integrity';         Nodes = @('INPROGRESS') }
                [ordered]@{ Section = 'Exchange'; Name = 'Send Migration Notification - Commencement'; Nodes = @('RUN') }
                [ordered]@{ Section = 'Exchange'; Name = 'Cutover Mailboxes First Party';      Nodes = @('CUTOVER','CUTOVER_FAILED') }
                [ordered]@{ Section = 'Exchange'; Name = 'EXO have to be completed';           Nodes = @('ODB_RELEASE') }
                [ordered]@{ Section = 'Exchange'; Name = 'Cutover OneDrives';                  Nodes = @('ODB_PROVISION','ODB_MAPPINGS','ODB_MIGRATE'); InProgressWhenDone = $true }
                [ordered]@{ Section = 'Exchange'; Name = 'Update Mailbox Delegation For First Party'; Nodes = @('MAPPINGS','DELEGATIONS') }
                [ordered]@{ Section = 'Exchange'; Name = 'Report On OneDrive Status';          Nodes = @('ODB_MONITOR','ODB_REPORT') }
                [ordered]@{ Section = 'Exchange'; Name = 'Send Migration Notification - Progress Status'; Description = 'EXO First Party'; Nodes = @('CUTOVER','EXO_REPORTS') }
                [ordered]@{ Section = 'Exchange'; Name = 'Send Migration Notification - Completion'; Nodes = @('SUMMARY') }
                [ordered]@{ Section = 'OneDrive'; Name = 'Send Migration Notification - Commencement'; Nodes = @('ODB_RELEASE') }
                [ordered]@{ Section = 'OneDrive'; Name = 'Progress Status 1st Party';          Nodes = @('ODB_MONITOR') }
                [ordered]@{ Section = 'Post-Flight Checks'; Name = 'Mail Routing Validation'; Description = 'Source To Target forwarding'; Nodes = @('POSTFWD') }
                [ordered]@{ Section = 'Post-Flight Checks'; Name = 'Overall Cutover Summary';  Nodes = @('SUMMARY') }
            )
        }
    }
}

function Merge-T0Config {
    param([System.Collections.IDictionary]$Base,[System.Collections.IDictionary]$Override)
    foreach ($key in @($Override.Keys)) {
        if ($Base.Contains($key) -and $Base[$key] -is [System.Collections.IDictionary] -and $Override[$key] -is [System.Collections.IDictionary]) { Merge-T0Config -Base $Base[$key] -Override $Override[$key] }
        else { $Base[$key] = $Override[$key] }
    }
}

function Get-T0ConfigPath { if ($T0ConfigPath) { return $T0ConfigPath }; return (Join-Path $script:Paths.Config 'T0-Config.json') }

function Save-T0ConfigValues {
    param([hashtable]$Values)
    $path = Get-T0ConfigPath
    $data = if (Test-Path -LiteralPath $path) { Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -AsHashtable } else { Get-T0DefaultConfig }
    foreach ($k in $Values.Keys) { $data[$k] = $Values[$k] }
    $data | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $path -Encoding utf8
    Write-Log "Settings saved to $path - you will not be asked again." 'SUCCESS'
}

function Get-T0Config {
    $config = Get-T0DefaultConfig
    $path = Get-T0ConfigPath
    $sample = Join-Path $script:Paths.Config 'T0-Config.sample.json'
    if (-not (Test-Path -LiteralPath $sample)) {
        try { (Get-T0DefaultConfig) | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $sample -Encoding utf8 } catch {}
    }
    if (Test-Path -LiteralPath $path -PathType Leaf) {
        try {
            $override = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -AsHashtable -ErrorAction Stop
            Merge-T0Config -Base $config -Override $override
            Write-Log "T-0 configuration loaded: $path" 'INFO'
        } catch { throw "T-0 config '$path' is not valid JSON: $($_.Exception.Message)" }
    } else { Write-Log "No T-0 config at $path - using defaults (sample written to $sample)." 'INFO' }
    # Explicit command-line values win over the config file.
    if ('AuthStaggerSeconds' -in $script:T0BoundParams) { $config.AuthStaggerSeconds = $AuthStaggerSeconds }
    if ('ScreenshotIntervalSeconds' -in $script:T0BoundParams) { $config.ScreenshotIntervalSeconds = $ScreenshotIntervalSeconds }
    return $config
}
#endregion

#region ---- Context, identities, alert bus and observers ----
function Read-T0Value {
    param([string]$Prompt,[string]$Default,[string]$Pattern,[switch]$AllowEmpty)
    while ($true) {
        $shown = if ($Default) { " [$Default]" } else { '' }
        $value = (Read-Host "$Prompt$shown").Trim().Trim('"')
        if (-not $value) { $value = $Default }
        if (-not $value -and $AllowEmpty) { return '' }
        if ($value -and (-not $Pattern -or $value -match $Pattern)) { return $value }
        Write-Host 'Value not valid, try again.' -ForegroundColor Yellow
    }
}

function Initialize-T0Context {
    $root = $script:CurrentBatchRoot
    $t0Dir = Join-Path $root '01 - Timelines\T-0'
    $sysDir = Join-Path $root '02 - Logs\System'
    $engineDir = Join-Path $root '03 - Scripts Base\T0-Engine'
    $dirs = [ordered]@{
        T0 = $t0Dir; Compat = Join-Path $t0Dir 'Compatibility'; Preflight = Join-Path $t0Dir 'Preflight'; InProgress = Join-Path $t0Dir 'InProgress'
        Removals = Join-Path $t0Dir 'Removals'; Reports = Join-Path $t0Dir 'EXO Reports'; Mapping = Join-Path $t0Dir 'Mapping Files'
        Odb = Join-Path $t0Dir 'OneDrive'; PostFwd = Join-Path $t0Dir 'Post-Forwarding'; Delegations = Join-Path $t0Dir 'Delegations'
        Auto = Join-Path $t0Dir 'Screenshots\Auto'; Marked = Join-Path $t0Dir 'Screenshots\Marked'
        Status = Join-Path $sysDir 'T0-Status'; AuthWatch = Join-Path $sysDir 'T0-AuthWatch'; Logs = Join-Path $root '02 - Logs'
        Mail = Join-Path $root '02 - Logs\Email'; Engine = $engineDir; Runbooks = Join-Path $root '04 - Runbooks\T-0'; Input = Join-Path $t0Dir 'Input'
    }
    foreach ($d in $dirs.Values) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    $config = Get-T0Config
    $live = [bool]$ExecuteScripts

    # Identities are asked once per batch and kept in this PowerShell window (no passwords are stored;
    # the UPN is pre-filled into every Connect-* call so only the MFA approval is needed).
    $cacheKey = "$($script:CurrentBatchRoot)|$($script:CurrentBatch)"
    $identity = $script:T0IdentityCache[$cacheKey]
    if (-not $identity) {
        # Values in Config\T0-Config.json are used as-is. Questions are asked only for values that are
        # missing, and only until SetupComplete is true (answers can be saved there in one step).
        $setupDone = [bool]$config.SetupComplete
        $upnPattern = '^[^\s@]+@[^\s@]+\.[^\s@]+$'
        $spoPattern = '^https://[A-Za-z0-9-]+-admin\.sharepoint\.(com|us|de|cn)/?$'
        $identity = [ordered]@{}
        $asked = $false
        $header = { if (-not $asked) { Write-Host "`n---------- T-0 SETUP (only for values missing in $(Get-T0ConfigPath)) ----------" -ForegroundColor Cyan } }
        if ($config.OperatorName) { $identity.Operator = [string]$config.OperatorName }
        else { & $header; $asked = $true; $identity.Operator = Read-T0Value -Prompt 'Your name for the runbook (Primary resource)' -Default ([Environment]::UserName) }
        if ([string]$config.TargetAdminUpn -match $upnPattern) { $identity.TargetUpn = [string]$config.TargetAdminUpn }
        else { & $header; $asked = $true; $identity.TargetUpn = Read-T0Value -Prompt 'TARGET tenant admin UPN (PIM-activated)' -Pattern $upnPattern }
        if ($config.SourceAdminUpn -or $setupDone) { $identity.SourceUpn = [string]$config.SourceAdminUpn }
        else { & $header; $asked = $true; $identity.SourceUpn = Read-T0Value -Prompt 'SOURCE tenant admin UPN (post-forwarding check; Enter to skip)' -Pattern $upnPattern -AllowEmpty }
        $identity.SpoAdminUrl = [string]$config.TargetSpoAdminUrl
        $webhook = if ($TeamsWebhookUrl) { $TeamsWebhookUrl } elseif ($env:T0_TEAMS_WEBHOOK_URL) { $env:T0_TEAMS_WEBHOOK_URL } else { [string]$config.TeamsWebhookUrl }
        if (-not $webhook -and -not $setupDone) { & $header; $asked = $true; $webhook = Read-T0Value -Prompt 'Teams channel webhook URL (Workflows; Enter to skip Teams alerts)' -Pattern '^https://' -AllowEmpty }
        $identity.Webhook = $webhook
        if ($asked -and (Confirm-Operation "Save these answers to $(Get-T0ConfigPath) so they are not asked again?")) {
            Save-T0ConfigValues @{ OperatorName = $identity.Operator; TargetAdminUpn = $identity.TargetUpn; SourceAdminUpn = $identity.SourceUpn; TeamsWebhookUrl = $identity.Webhook; SetupComplete = $true }
        }
        Write-Host ''
        Write-Host '  T-0 settings in use' -ForegroundColor Cyan
        Write-Host ("    Operator        : {0}" -f $identity.Operator)
        Write-Host ("    Target admin    : {0}" -f $identity.TargetUpn)
        Write-Host ("    Source admin    : {0}" -f $(if ($identity.SourceUpn) { $identity.SourceUpn } else { '(not set - each team script uses its own source admin)' }))
        Write-Host ("    SharePoint admin: {0}" -f $identity.SpoAdminUrl)
        Write-Host ("    Batch user list : {0}" -f $script:T0SelectedInput)
        Write-Host ("    Teams alerts    : {0}" -f $(if ($identity.Webhook) { 'ON' } else { 'OFF' }))
        Write-Host ("    Settings file   : {0}" -f (Get-T0ConfigPath)) -ForegroundColor DarkGray
        $script:T0IdentityCache[$cacheKey] = $identity
    }

    $script:T0 = [hashtable]::Synchronized(@{
        Live = $live; Config = $config; Dirs = $dirs; Identity = $identity
        Batch = $script:CurrentBatch; Mass = $script:MassTag; Region = $script:RegionTag
        LibFile = Join-Path $engineDir 'T0-Lib.ps1'; Runner = Join-Path $engineDir 'T0-ChildRunner.ps1'
        StatePath = Join-Path $sysDir ("T-0-DAG-{0}.json" -f $(if ($live) { 'LIVE' } else { 'SIMULATION' }))
        Approved = @{}; Plan = $null; State = $null; Bus = $null; Observers = @(); ProxiesInMain = $false
        Log = Join-Path $dirs.Logs 'Orchestrator.log'
        Input = @{ Folder = $dirs.Input; Primary = $script:T0SelectedInput; Files = @($(if ($script:T0SelectedInput) { $script:T0SelectedInput })) }
    })
    $files = [ordered]@{
        'T0-Lib.ps1' = $script:T0LibText; 'T0-SpoCompatibility.ps1' = $script:T0SpoCompatText; 'T0-Delegations.ps1' = $script:T0DelegationsText; 'T0-ChildRunner.ps1' = $script:T0RunnerText; 'T0-Ocr.ps1' = $script:T0OcrText
        'T0-Cutover.ps1' = $script:T0CutoverText; 'T0-RemovalCheck.ps1' = $script:T0RemovalCheckText; 'T0-BatchRemoval.ps1' = $script:T0BatchRemovalText
        'T0-GroupRemoval.ps1' = $script:T0GroupRemovalText; 'T0-SimulationWorker.ps1' = $script:T0MockText; 'T0-Watcher.ps1' = $script:T0WatcherText
    }
    # UTF-8 with BOM so Windows PowerShell 5.1 reads the emoji/box characters correctly.
    foreach ($name in $files.Keys) { [IO.File]::WriteAllText((Join-Path $engineDir $name), $files[$name], (New-Object Text.UTF8Encoding($true))) }

    $script:T0.BaseEnv = [ordered]@{
        T0_LIB = $script:T0.LibFile; T0_LOG = $script:T0.Log; T0_LIVE = $(if ($live) { '1' } else { '0' }); T0_SIM_ALERTS = $(if ($config.PostAlertsInSimulation) { '1' } else { '0' })
        T0_TEAMS_WEBHOOK = [string]$identity.Webhook; T0_EMAIL_TO = $NotificationRecipient; T0_MAIL_PREVIEW_DIR = $dirs.Mail
        T0_BATCH = $script:CurrentBatch; T0_MASS = $script:MassTag; T0_REGION = $script:RegionTag
        T0_AUTH_MUTEX = 'Global\M365-T0-Auth'; T0_AUTH_STAGGER = [string]$config.AuthStaggerSeconds; T0_AUTHWATCH_DIR = $dirs.AuthWatch
        T0_AUTH_STAMP = Join-Path ([IO.Path]::GetTempPath()) 'M365-T0-Auth.stamp'; T0_MFA_WATCH_MINUTES = [string]$config.MfaWatchMinutes
        T0_HOLD_WINDOW = $(if ($config.HoldFailedWindows) { '1' } else { '0' }); T0_TARGET_UPN = [string]$identity.TargetUpn; T0_SOURCE_UPN = [string]$identity.SourceUpn
    }
    foreach ($k in $script:T0.BaseEnv.Keys) { [Environment]::SetEnvironmentVariable($k, [string]$script:T0.BaseEnv[$k]) }
    $env:T0_NODE = 'Orchestrator'; $env:T0_AUTH_UPN = $identity.TargetUpn; $env:T0_AUTH_TENANT = 'Target'
    Start-T0Observers
    Write-Log "T-0 context ready (mode: $(if ($live) { 'LIVE' } else { 'SIMULATION' }); Teams alerts: $(if ($identity.Webhook) { 'ON' } else { 'OFF' }); auth gap: $($config.AuthStaggerSeconds)s)." 'SUCCESS'
}

function Clear-T0Context {
    Stop-T0Observers
    if ($script:T0 -and $script:T0.ProxiesInMain) { Unregister-T0AuthProxies; $script:T0.ProxiesInMain = $false }
    if ($script:T0 -and $script:T0.BaseEnv) { foreach ($k in @($script:T0.BaseEnv.Keys) + @('T0_NODE','T0_AUTH_UPN','T0_AUTH_TENANT')) { [Environment]::SetEnvironmentVariable($k, $null) } }
}

function Send-T0Alert {
    # Queue an alert in the spool folder; the background watcher posts it to Teams (and Outlook when
    # -Email). If the watcher is not running, the alert is sent directly from this console.
    param([string]$Title,[string]$Text,[ValidateSet('INFO','SUCCESS','WARN','ERROR','ACTION','START','PROGRESS','MFA','AUTH')][string]$Level = 'INFO',$Facts,[switch]$Email,[switch]$NoTeams,[string]$Subject,[string]$Body,[string[]]$Attachments,[string]$Image)
    $high = ($Level -eq 'ERROR')
    if ($high) { $Email = [switch]$true; if ($Subject -and $Subject -notlike 'HIGH PRIORITY*') { $Subject = "HIGH PRIORITY | $Subject" } elseif (-not $Subject) { $Subject = "HIGH PRIORITY | M365 T-0 | $($script:CurrentBatch) | $Title" } }
    if ($NoTeams -and -not $Email) { return }
    $factText = if ($Facts) { (@($Facts.GetEnumerator()) | ForEach-Object { '{0}: {1}' -f $_.Key, $_.Value }) -join "`r`n" } else { '' }
    $item = [ordered]@{ Title = $Title; Text = $Text; Level = $Level; Facts = $Facts; Image = $Image; Email = [bool]$Email; High = $high; Teams = -not $NoTeams; Attachments = @($Attachments | Where-Object { $_ })
        Subject = $(if ($Subject) { $Subject } else { "M365 T-0 | $($script:CurrentBatch) | $Title" })
        Body = $(if ($Body) { $Body } else { "$Title`r`n`r`n$Text`r`n`r`n$factText`r`n`r`nBatch: $($script:CurrentBatch)`r`nEvidence: $($script:CurrentBatchRoot)" }) }
    if (Test-T0WatcherAlive) {
        $bus = $script:T0.Bus; $bus.Seq++
        try { Write-T0JsonAtomic -Path (Join-Path $bus.Spool ('{0}_{1:D5}.json' -f (Get-Date -Format 'yyyyMMddHHmmssfff'), $bus.Seq)) -Object $item; return } catch {}
    }
    if ($item.Teams) { [void](Send-T0Teams -Title $Title -Text $Text -Level $Level -Facts $Facts -ImageBase64 $Image) }
    if ($Email) { [void](Send-T0Mail -Subject $item.Subject -Body $item.Body -Attachments $item.Attachments -High:$high) }
}

function Test-T0WatcherAlive {
    $b = if ($script:T0) { $script:T0.Bus } else { $null }
    if (-not $b -or -not $b.Proc) { return $false }
    try { return -not $b.Proc.HasExited } catch { return $false }
}

function Start-T0Observers {
    if ($script:T0.Bus) { return }
    $d = $script:T0.Dirs
    $cfg = $script:T0.Config
    $spool = Join-Path $d.Status 'Spool'
    New-Item -ItemType Directory -Path $spool -Force | Out-Null
    $stopFile = Join-Path $d.Status 'watcher.stop'
    Remove-Item -LiteralPath $stopFile -Force -ErrorAction SilentlyContinue
    $bus = @{ Spool = $spool; StopFile = $stopFile; BoardFile = (Join-Path $d.Status 'board.json'); Proc = $null; Seq = 0 }
    $script:T0.Bus = $bus
    $envFile = Join-Path $d.Status 'watcher.env.json'; $optFile = Join-Path $d.Status 'watcher.options.json'
    $winps = if ($IsWindows) { (Get-Command powershell.exe -ErrorAction SilentlyContinue).Source } else { $null }
    Write-T0JsonAtomic -Path $envFile -Object $script:T0.BaseEnv
    Write-T0JsonAtomic -Path $optFile -Object ([ordered]@{ Spool = $spool; StopFile = $stopFile; Auto = $d.Auto; Marked = $d.Marked; Watch = $d.AuthWatch
        Interval = [int]$cfg.ScreenshotIntervalSeconds; Retention = [int]$cfg.ScreenshotRetentionMinutes; Quality = [int]$cfg.ScreenshotQuality; WinPs = $winps
        Ocr = (Join-Path $d.Engine 'T0-Ocr.ps1'); FallbackMax = 6; BoardFile = $bus.BoardFile; BoardInterval = [int]$cfg.BoardPostIntervalMinutes; Screens = [bool]$IsWindows })
    $watcher = Join-Path $d.Engine 'T0-Watcher.ps1'
    try {
        $sp = @{ FilePath = $script:PwshPath; PassThru = $true
            ArgumentList = @('-NoLogo','-NoProfile','-ExecutionPolicy','Bypass','-File', ('"' + $watcher + '"'), '-ParentPid', $PID, '-EnvFile', ('"' + $envFile + '"'), '-OptFile', ('"' + $optFile + '"')) }
        if ($IsWindows) { $sp.WindowStyle = 'Hidden' } else { $sp.RedirectStandardOutput = Join-Path $d.Status 'watcher.stdout.txt'; $sp.RedirectStandardError = Join-Path $d.Status 'watcher.stderr.txt' }
        $bus.Proc = Start-Process @sp
        Write-Log ("Background watcher started (hidden window, PID {0}): Teams/Outlook alerts{1}." -f $bus.Proc.Id, $(if ($IsWindows) { ", screenshot every $($cfg.ScreenshotIntervalSeconds)s, MFA OCR $(if ($winps) { 'on' } else { 'off (no powershell.exe)' })" } else { '' })) 'SUCCESS'
    } catch {
        $bus.Proc = $null
        Write-Log "Background watcher could not start ($($_.Exception.Message)). Alerts are sent directly from this console; automatic screenshots are off." 'WARN'
    }
}

function Stop-T0Observers {
    if (-not $script:T0 -or -not $script:T0.Bus) { return }
    $bus = $script:T0.Bus
    if ($bus.Proc) {
        try { Set-Content -LiteralPath $bus.StopFile -Value (Get-Date).ToString('o') } catch {}
        try { if (-not $bus.Proc.WaitForExit(30000)) { Stop-Process -Id $bus.Proc.Id -Force -ErrorAction SilentlyContinue } } catch {}
    }
    $script:T0.Bus = $null
}

function Save-T0MarkedScreenshot {
    # Freezes the newest 10-second screenshot as evidence for a step (runbook column J).
    param([string]$Label)
    if (-not $IsWindows -or -not $script:T0) { return $null }
    $latest = Get-ChildItem -LiteralPath $script:T0.Dirs.Auto -Filter '*.jpg' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $latest -or $latest.LastWriteTime -lt (Get-Date).AddSeconds(-90)) { return $null }
    $dest = Join-Path $script:T0.Dirs.Marked ('{0}_{1}.jpg' -f (Get-Date -Format 'yyyyMMdd_HHmmss'), ($Label -replace '[^A-Za-z0-9_-]', '_'))
    try { Copy-Item -LiteralPath $latest.FullName -Destination $dest -Force; return $dest } catch { return $null }
}
#endregion

#region ---- Compatibility & readiness check (incl. target PIM roles) ----
function Test-T0Tcp {
    param([string]$HostName,[int]$Port = 443,[int]$TimeoutMs = 3000)
    $client = [Net.Sockets.TcpClient]::new()
    try { $task = $client.ConnectAsync($HostName, $Port); return ($task.Wait($TimeoutMs) -and $client.Connected) } catch { return $false } finally { $client.Dispose() }
}

function Test-T0PimRoles {
    # Reads the signed-in TARGET admin's ACTIVE directory roles (PIM activations included) and their expiry.
    # Does not activate or deactivate anything.
    $out = [Collections.Generic.List[object]]::new()
    $cfg = $script:T0.Config.PimCheck
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        $out.Add([pscustomobject]@{ Area = 'PIM'; Check = 'Target role activation'; Result = 'WARN'; Detail = 'Microsoft.Graph.Authentication not installed - verify PIM activation in the Entra portal manually.' }); return $out
    }
    try {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        $connectParams = @{ Scopes = @('RoleManagement.Read.Directory','User.Read'); NoWelcome = $true; ErrorAction = 'Stop' }
        if ($script:T0.Config.TargetTenantId) { $connectParams.TenantId = $script:T0.Config.TargetTenantId }
        $env:T0_NODE = 'Compatibility (PIM check)'
        [void](Invoke-T0WithAuthLock -Command (Get-Command -Module Microsoft.Graph.Authentication -Name Connect-MgGraph) -Parameters $connectParams -Label 'Microsoft Graph (PIM role check)' -Upn $script:T0.Identity.TargetUpn -Tenant 'Target')
        $me = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName' -OutputType PSObject
        if ([string]$me.userPrincipalName -ne $script:T0.Identity.TargetUpn) {
            $out.Add([pscustomobject]@{ Area = 'PIM'; Check = 'Signed-in account'; Result = 'WARN'; Detail = "Signed in as $($me.userPrincipalName), expected $($script:T0.Identity.TargetUpn)." })
        }
        $roles = @{}
        $uri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignmentScheduleInstances?`$filter=principalId eq '$($me.id)'&`$expand=roleDefinition"
        foreach ($i in @((Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject).value)) {
            $name = [string]$i.roleDefinition.displayName
            $end = if ($i.endDateTime) { [datetime]$i.endDateTime } else { [datetime]::MaxValue }
            if ($name -and (-not $roles.ContainsKey($name) -or $roles[$name] -lt $end)) { $roles[$name] = $end }
        }
        foreach ($r in @((Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me/memberOf/microsoft.graph.directoryRole?$select=displayName' -OutputType PSObject).value)) {
            $name = [string]$r.displayName; if ($name -and -not $roles.ContainsKey($name)) { $roles[$name] = [datetime]::MaxValue }
        }
        $minimum = [int]$cfg.MinimumRemainingMinutes
        foreach ($set in @(@{ Label = 'Exchange admin role'; AnyOf = @($cfg.TargetExchangeAnyOf); Need = 'FAIL' }, @{ Label = 'SharePoint admin role (ODB)'; AnyOf = @($cfg.TargetSharePointAnyOf); Need = 'WARN' })) {
            $hit = @($set.AnyOf | Where-Object { $roles.ContainsKey($_) } | Sort-Object { $roles[$_] } -Descending | Select-Object -First 1)
            if (-not $hit.Count) { $out.Add([pscustomobject]@{ Area = 'PIM'; Check = $set.Label; Result = $set.Need; Detail = "None of [$($set.AnyOf -join ', ')] is active. Activate it in PIM before the cutover." }); continue }
            $end = $roles[$hit[0]]
            if ($end -eq [datetime]::MaxValue) { $out.Add([pscustomobject]@{ Area = 'PIM'; Check = $set.Label; Result = 'PASS'; Detail = "$($hit[0]) active (no expiry)" }); continue }
            $left = [int]($end.ToLocalTime() - (Get-Date)).TotalMinutes
            $res = if ($left -lt $minimum) { 'WARN' } else { 'PASS' }
            $out.Add([pscustomobject]@{ Area = 'PIM'; Check = $set.Label; Result = $res; Detail = "$($hit[0]) active until $($end.ToLocalTime().ToString('dd-MMM HH:mm')) ($left min left$(if ($res -eq 'WARN') { "; less than $minimum min - extend it" }))" })
        }
    } catch {
        $out.Add([pscustomobject]@{ Area = 'PIM'; Check = 'Target role activation'; Result = 'WARN'; Detail = "Could not read roles ($($_.Exception.Message)). Verify PIM activation in the Entra portal." })
    } finally {
        try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
        $env:T0_NODE = 'Orchestrator'
    }
    return $out
}

function Invoke-T0CompatibilityCheck {
    $live = $script:T0.Live
    $required = if ($live) { 'FAIL' } else { 'WARN' }
    $results = [Collections.Generic.List[object]]::new()
    $add = { param($Area,$Check,$Result,$Detail) $results.Add([pscustomobject]@{ Area = $Area; Check = $Check; Result = $Result; Detail = [string]$Detail }) }

    Write-Host "`nRunning compatibility & readiness checks..." -ForegroundColor Cyan
    & $add 'Platform' 'Operating system' $(if ($IsWindows) { 'PASS' } else { $required }) ([Runtime.InteropServices.RuntimeInformation]::OSDescription)
    & $add 'Platform' 'PowerShell 7.1+' 'PASS' $PSVersionTable.PSVersion.ToString()
    $winps = if ($IsWindows) { (Get-Command powershell.exe -ErrorAction SilentlyContinue).Source } else { $null }
    & $add 'Platform' 'Windows PowerShell 5.1 (OCR + SharePoint module)' $(if ($winps) { 'PASS' } else { 'WARN' }) $(if ($winps) { $winps } else { 'Not found: MFA number OCR and ODB provisioning check unavailable' })
    $drive = try { [IO.DriveInfo]::new([IO.Path]::GetPathRoot($script:CurrentBatchRoot)) } catch { $null }
    if ($drive) { $gb = [Math]::Round($drive.AvailableFreeSpace / 1GB, 1); & $add 'Platform' 'Free disk space (screenshots, reports)' $(if ($gb -ge 2) { 'PASS' } else { 'WARN' }) "$gb GB free on $($drive.Name)" }

    $rsOk = $false
    try { $rs = [runspacefactory]::CreateRunspace([initialsessionstate]::CreateDefault2()); $rs.Open(); $rs.Dispose(); $rsOk = $true } catch {}
    & $add 'Platform' 'In-process runspaces' $(if ($rsOk) { 'PASS' } else { 'INFO' }) $(if ($rsOk) { 'Available - background steps run in parallel' } else { 'Not available on this PowerShell build - in-process steps run in this console (no functional impact)' })
    & $add 'Platform' 'Background watcher (alerts + screenshots)' $(if (Test-T0WatcherAlive) { 'PASS' } else { 'WARN' }) $(if (Test-T0WatcherAlive) { "Running (PID $($script:T0.Bus.Proc.Id))" } else { 'Not running - alerts sent directly, no automatic screenshots' })
    $modules = @(
        @{ Name = 'ExchangeOnlineManagement'; Min = [version]'3.2.0'; Need = $required; Why = 'Preflight, InProgress, cutover, post-forwarding' }
        @{ Name = 'Microsoft.Online.SharePoint.PowerShell'; Min = [version]'16.0'; Need = 'WARN'; Why = 'ODB provisioning check' }
        @{ Name = 'Microsoft.Graph.Authentication'; Min = [version]'2.0'; Need = 'WARN'; Why = 'PIM role check' }
        @{ Name = 'Microsoft.Graph.Users'; Min = [version]'2.0'; Need = 'WARN'; Why = 'Preflight licence checks, removal re-check' }
        @{ Name = 'Microsoft.Graph.Groups'; Min = [version]'2.0'; Need = 'INFO'; Why = 'Group removals (only when GroupRemoval.Group is set)' }
    )
    foreach ($m in $modules) {
        $found = Get-Module -ListAvailable -Name $m.Name | Sort-Object Version -Descending | Select-Object -First 1
        if (-not $found) { & $add 'Modules' $m.Name $m.Need "Not installed ($($m.Why))" }
        elseif ($found.Version -lt $m.Min) { & $add 'Modules' $m.Name 'WARN' "Version $($found.Version) < $($m.Min) ($($m.Why))" }
        else { & $add 'Modules' $m.Name 'PASS' "$($found.Version)" }
    }
    $outlook = $IsWindows -and [bool]([Type]::GetTypeFromProgID('Outlook.Application'))
    $excel = $IsWindows -and [bool]([Type]::GetTypeFromProgID('Excel.Application'))
    & $add 'Office' 'Outlook (email alerts)' $(if ($outlook) { 'PASS' } else { 'WARN' }) $(if ($outlook) { 'Outlook COM available' } else { 'Outlook not available - emails are written as previews only' })
    & $add 'Office' 'Runbook writer' 'PASS' 'Built-in (edits the .xlsx directly - Excel not required; close the runbook in Excel while T-0 runs)'

    $hosts = [ordered]@{ 'login.microsoftonline.com' = 'Entra sign-in'; 'outlook.office365.com' = 'Exchange Online'; 'graph.microsoft.com' = 'Microsoft Graph' }
    foreach ($u in @($script:T0.Config.TargetSpoAdminUrl, $script:T0.Config.SourceSpoAdminUrl)) { if ($u) { $hosts[([uri]$u).Host] = 'SharePoint admin' } }
    if ($script:T0.Identity.Webhook) { $hosts[([uri]$script:T0.Identity.Webhook).Host] = 'Teams webhook' }
    $net = $null
    try {
        $net = @($hosts.Keys | ForEach-Object -Parallel {
            $c = [Net.Sockets.TcpClient]::new(); $ok = $false
            try { $t = $c.ConnectAsync($_, 443); $ok = $t.Wait(3000) -and $c.Connected } catch {} finally { $c.Dispose() }
            [pscustomobject]@{ Host = $_; Ok = $ok }
        } -ThrottleLimit 6 -ErrorAction Stop)
    } catch { $net = $null }
    if (-not $net -or $net.Count -ne $hosts.Count) { $net = foreach ($h in @($hosts.Keys)) { [pscustomobject]@{ Host = $h; Ok = (Test-T0Tcp -HostName $h) } } }
    foreach ($n in @($net)) { & $add 'Network' "HTTPS 443 $($n.Host)" $(if ($n.Ok) { 'PASS' } else { $required }) $hosts[$n.Host] }

    if ($script:T0.Identity.Webhook) {
        $sent = Send-T0Teams -Title 'Compatibility check started' -Level 'INFO' -Text 'Connectivity test from the T-0 orchestrator.' -Facts ([ordered]@{ Operator = $script:T0.Identity.Operator; Host = [Environment]::MachineName })
        & $add 'Alerts' 'Teams channel webhook' $(if ($sent -or -not $live -and -not $script:T0.Config.PostAlertsInSimulation) { 'PASS' } else { 'WARN' }) $(if ($sent) { 'Test card delivered' } else { 'Test card not delivered (see log)' })
    } else { & $add 'Alerts' 'Teams channel webhook' 'WARN' 'No webhook URL - Teams alerts are OFF' }
    & $add 'Alerts' 'Email recipient' $(if ($NotificationRecipient) { 'PASS' } else { 'WARN' }) $NotificationRecipient

    & $add 'Identity' 'Target admin UPN' 'PASS' $script:T0.Identity.TargetUpn
    & $add 'Identity' 'Source admin UPN' $(if ($script:T0.Identity.SourceUpn) { 'PASS' } else { 'WARN' }) $(if ($script:T0.Identity.SourceUpn) { $script:T0.Identity.SourceUpn } else { 'Not set - post-forwarding check will be skipped' })
    & $add 'Identity' 'Exchange batch identity' $(if ($script:CurrentBatch -match '(?i)MASS\d+') { 'PASS' } else { $required }) $script:CurrentBatch
    & $add 'Identity' 'SharePoint admin URLs (ODB)' 'PASS' "Target $($script:T0.Config.TargetSpoAdminUrl) | Source $($script:T0.Config.SourceSpoAdminUrl)"
    & $add 'Identity' 'Group removals' $(if ($script:T0.Config.GroupRemoval.Group) { 'PASS' } else { 'INFO' }) $(if ($script:T0.Config.GroupRemoval.Group) { $script:T0.Config.GroupRemoval.Group } else { 'No group in T0-Config.json (GroupRemoval.Group) - step will be skipped' })

    # Team scripts (adapted copies in Scripts\T0): present, fingerprinted for the runbook "script version" rows,
    # optional hash pinning, and customer-target approval collected NOW so nothing prompts mid-run.
    foreach ($key in $script:T0ScriptFiles.Keys) {
        $path = Get-T0ScriptPath $key
        $name = if ($path) { [IO.Path]::GetFileName($path) } else { $script:T0ScriptFiles[$key] }
        if (-not $path) { & $add 'Scripts' $key $(if ($key -in $script:T0RequiredScripts) { $required } else { 'WARN' }) "No script matching '$($script:T0ScriptPatterns[$key])' found under $ProjectRoot (expected $name in Scripts\T0)"; continue }
        if ($live -and -not (Get-T0ScriptMap)[$key].Adapted) { & $add 'Scripts' $key 'WARN' "$name is the ORIGINAL script (not the -T0 adapted copy) - it will show its own pickers/prompts. Use Scripts\T0\$($script:T0ScriptFiles[$key])." }
        $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
        $pinned = $script:T0.Config.ApprovedScriptHashes[$name]
        if ($pinned -and $pinned -ne $hash) { & $add 'Scripts' $key 'FAIL' "$name hash $($hash.Substring(0,12)) does not match the approved version $($pinned.Substring(0,12))"; continue }
        if (-not $live -or (Confirm-ScriptTargetConfiguration -Name "T0-$key" -Path $path)) {
            $script:T0.Approved[$path] = $hash
            & $add 'Scripts' $key 'PASS' ("{0} | SHA256 {1} | {2:dd-MMM-yyyy HH:mm}" -f $name, $hash.Substring(0, 16), (Get-Item -LiteralPath $path).LastWriteTime)
        } else { & $add 'Scripts' $key $required "$name not approved for this tenant" }
    }
    $inFile = $script:T0.Input.Primary
    if (-not $inFile -or -not (Test-Path -LiteralPath $inFile)) { & $add 'Input' 'Batch user list' $required 'No batch user list selected' }
    else {
        $cols = @((Import-Csv -LiteralPath $inFile | Select-Object -First 1).PSObject.Properties.Name)
        $miss = @('S-UserPrincipalName','T-UserPrincipalName','S-Mail','T-Mail') | Where-Object { $cols -notcontains $_ }
        $n = @(Import-Csv -LiteralPath $inFile).Count
        & $add 'Input' 'Batch user list' $(if ($miss.Count) { $required } else { 'PASS' }) $(if ($miss.Count) { "$([IO.Path]::GetFileName($inFile)) is missing columns: $($miss -join ', ')" } else { "$([IO.Path]::GetFileName($inFile)) | $n users" })
    }
    $rb = Get-T0RunbookTemplate
    & $add 'Input' 'Runbook workbook' $(if ($rb) { 'PASS' } else { 'WARN' }) $(if ($rb) { $rb } else { 'Not found - put your runbook .xlsx in Templates (or set RunbookPath)' })
    if ($live -and $script:T0.Config.PimCheck.Target) { foreach ($p in (Test-T0PimRoles)) { $results.Add($p) } }
    elseif (-not $live) { & $add 'PIM' 'Target role activation' 'INFO' 'Checked in LIVE mode only (Graph sign-in required)' }
    & $add 'PIM' 'Source tenant roles' 'INFO' 'Not checked automatically (PIM is not usable on every source tenant) - confirm access manually'
    return $results
}
#endregion

#region ---- T-0 step implementations ----
# Original team scripts (adapted copies in Scripts\T0: pickers became parameters, logic unchanged).
$script:T0ScriptFiles = [ordered]@{
    Preflight    = 'Preflight-Checks_Updated1.2-T0.ps1'
    InProgress   = '1.newinprogressexo-T0.ps1'
    ExoReport    = '2.exocutover-T0.ps1'
    PostFwd      = 'Post_Cutover_EXO_Forwarding_Check-T0.ps1'
    OdbProvision = 'Provisioning_Checks-T0.ps1'
    OdbMigrate   = 'ODBMigrate-T0.ps1'
    OdbMonitor   = 'ODFB-Batch-Monitor-T0.ps1'
    OdbReport    = '3.odbcutover-T0.ps1'
}
$script:T0RequiredScripts = @('Preflight','InProgress','ExoReport','PostFwd')

# SharePoint cross-tenant compatibility gate (same checks as ODBMigrate): T-0 does not move forward unless
# the tenants are Compatible and the relationship is GoodToProceed.
$script:T0SpoCompatText = @'
param([string]$SourceAdminUrl,[string]$TargetHostUrl,[string]$OutputCsv)
$ErrorActionPreference = 'Stop'
Set-T0ChildStatus @{ Phase = 'Connecting'; Summary = "Connecting to $SourceAdminUrl" }
Import-Module Microsoft.Online.SharePoint.PowerShell -DisableNameChecking -ErrorAction Stop
Connect-SPOService -Url $SourceAdminUrl
$compat = Get-SPOCrossTenantCompatibilityStatus -PartnerCrossTenantHostURL $TargetHostUrl
$rel = Test-SPOCrossTenantRelationship -Scenario MnA -PartnerRole Target -PartnerCrossTenantHostUrl $TargetHostUrl
$cs = [string]$compat.CompatibilityStatus; $rs = [string]$rel.Value
$ok = ($cs -eq 'Compatible' -and $rs -eq 'GoodToProceed')
New-Object psobject -Property ([ordered]@{ CheckedUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss'); SourceAdminUrl = $SourceAdminUrl; PartnerHostUrl = $TargetHostUrl; CompatibilityStatus = $cs; Relationship = $rs; Result = $(if ($ok) { 'PASS' } else { 'FAIL' }) }) | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding UTF8
Set-T0ChildStatus @{ Phase = 'Done'; Summary = "Compatibility: $cs | Relationship: $rs" }
if ($ok) { exit 0 } else { exit 2 }
'@

# Delegations: applies the Preflight permission exports (mapped to TARGET addresses) after cutover.
$script:T0DelegationsText = @'
param([string]$FullAccessCsv,[string]$SendAsCsv,[string]$SendOnBehalfCsv,[string]$OutputCsv,[bool]$AutoMapping = $false)
$ErrorActionPreference = 'Stop'
Import-Module ExchangeOnlineManagement -ErrorAction Stop
if (-not (Get-Command Add-MailboxPermission -ErrorAction SilentlyContinue)) { Connect-ExchangeOnline -ShowBanner:$false }
$results = New-Object System.Collections.Generic.List[object]
function Add-Result($type,$row,$result,$detail) { $results.Add((New-Object psobject -Property ([ordered]@{ Type = $type; Mailbox = $row.Mailbox; Delegate = $row.Delegate; Result = $result; Detail = $detail }))) }
foreach ($set in @(@('FullAccess', $FullAccessCsv), @('SendAs', $SendAsCsv), @('SendOnBehalf', $SendOnBehalfCsv))) {
    if (-not $set[1] -or -not (Test-Path -LiteralPath $set[1])) { continue }
    foreach ($row in @(Import-Csv -LiteralPath $set[1])) {
        if (-not $row.Mailbox -or -not $row.Delegate) { continue }
        try {
            switch ($set[0]) {
                'FullAccess' {
                    if (@(Get-MailboxPermission -Identity $row.Mailbox -User $row.Delegate -ErrorAction SilentlyContinue | Where-Object { $_.AccessRights -like '*FullAccess*' }).Count) { Add-Result $set[0] $row 'AlreadyPresent' ''; continue }
                    Add-MailboxPermission -Identity $row.Mailbox -User $row.Delegate -AccessRights FullAccess -InheritanceType All -AutoMapping:$AutoMapping -Confirm:$false -ErrorAction Stop | Out-Null
                }
                'SendAs' {
                    if (@(Get-RecipientPermission -Identity $row.Mailbox -Trustee $row.Delegate -ErrorAction SilentlyContinue | Where-Object { $_.AccessRights -like '*SendAs*' }).Count) { Add-Result $set[0] $row 'AlreadyPresent' ''; continue }
                    Add-RecipientPermission -Identity $row.Mailbox -Trustee $row.Delegate -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null
                }
                'SendOnBehalf' { Set-Mailbox -Identity $row.Mailbox -GrantSendOnBehalfTo @{ Add = $row.Delegate } -ErrorAction Stop }
            }
            Add-Result $set[0] $row 'Applied' ''
            Write-Host "Applied $($set[0]): $($row.Delegate) -> $($row.Mailbox)" -ForegroundColor Green
        } catch { Add-Result $set[0] $row 'Failed' $_.Exception.Message; Write-Host "FAILED $($set[0]): $($row.Delegate) -> $($row.Mailbox): $($_.Exception.Message)" -ForegroundColor Red }
        Set-T0ChildStatus @{ Phase = 'Applying'; Summary = "$($results.Count) delegation(s) processed" }
    }
}
$results | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding UTF8
$failed = @($results | Where-Object Result -eq 'Failed').Count
Set-T0ChildStatus @{ Phase = 'Done'; Summary = "$(@($results | Where-Object Result -eq 'Applied').Count) applied | $(@($results | Where-Object Result -eq 'AlreadyPresent').Count) already present | $failed failed" }
if ($failed) { exit 3 } else { exit 0 }
'@

#region ---- Team script discovery (matches YOUR scripts by name, adapted copies preferred) ----
$script:T0ScriptPatterns = [ordered]@{
    Preflight = '(?i)preflight'; InProgress = '(?i)inprogress'; ExoReport = '(?i)exo.?cutover'; PostFwd = '(?i)forwarding'
    OdbProvision = '(?i)provis'; OdbMigrate = '(?i)odb.?migrate'; OdbMonitor = '(?i)(odfb|onedrive).*monitor|monitor.*(odfb|onedrive)'; OdbReport = '(?i)odb.?cutover'
}
function Get-T0ScriptMap {
    if ($script:T0ScriptMapCache) { return $script:T0ScriptMapCache }
    $all = @(Get-ChildItem -LiteralPath $ProjectRoot -Filter '*.ps1' -File -Recurse -ErrorAction SilentlyContinue | Where-Object {
        $_.FullName -notmatch '(?i)[\\/](03 - Scripts Base|T0-Engine|Workspaces)[\\/]' -and $_.FullName -ne $PSCommandPath -and $_.Name -notmatch '(?i)orchestrator' })
    $map = [ordered]@{}
    foreach ($key in $script:T0ScriptPatterns.Keys) {
        $cands = @($all | Where-Object { $_.Name -match $script:T0ScriptPatterns[$key] })
        $exact = @($cands | Where-Object { $_.Name -eq $script:T0ScriptFiles[$key] })
        $pick = $null
        if ($exact.Count) { $pick = $exact[0] }
        else { $pick = @($cands | Sort-Object @{ e = { if ((Get-Content -LiteralPath $_.FullName -TotalCount 4 -ErrorAction SilentlyContinue) -match 'T-0 ADAPTED COPY') { 0 } else { 1 } } }, @{ e = { $_.LastWriteTime }; Descending = $true } | Select-Object -First 1)[0] }
        $adapted = $false
        if ($pick) { $adapted = [bool]((Get-Content -LiteralPath $pick.FullName -TotalCount 4 -ErrorAction SilentlyContinue) -match 'T-0 ADAPTED COPY') }
        $map[$key] = [pscustomobject]@{ Step = $key; Path = $(if ($pick) { $pick.FullName } else { $null }); Adapted = $adapted; Candidates = $cands.Count }
    }
    $script:T0ScriptMapCache = $map
    return $map
}
function Get-T0ScriptPath {
    param([string]$Key)
    $m = (Get-T0ScriptMap)[$Key]; if ($m) { return $m.Path }; return $null }
function Show-T0ScriptMap {
    $m = Get-T0ScriptMap
    Write-Host ''
    Write-Host '  YOUR SCRIPTS (found under the orchestrator folder)' -ForegroundColor Cyan
    foreach ($e in $m.Values) {
        $state = if (-not $e.Path) { 'NOT FOUND' } elseif ($e.Adapted) { 'ready' } else { 'ORIGINAL (shows its own file pickers)' }
        $colour = if (-not $e.Path) { 'Red' } elseif ($e.Adapted) { 'Green' } else { 'Yellow' }
        Write-Host ('  {0,-13} {1,-38} {2}' -f $e.Step, $(if ($e.Path) { [IO.Path]::GetFileName($e.Path) } else { '-' }), $state) -ForegroundColor $colour
    }
    if (-not $script:T0.Live) { Write-Host '  DRY RUN: these scripts are located and fingerprinted only - they run with -ExecuteScripts (LIVE).' -ForegroundColor DarkGray }
}
#endregion


function Get-T0LatestFile {
    param([string]$Folder,[string]$Suffix,[switch]$Recurse)
    return (Get-ChildItem -LiteralPath $Folder -File -Recurse:$Recurse -ErrorAction SilentlyContinue | Where-Object { $_.Name.EndsWith($Suffix, [StringComparison]::OrdinalIgnoreCase) } | Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName)
}

function ConvertTo-T0CsvLine {
    param([object[]]$Values)
    return ((@($Values) | ForEach-Object { $t = [string]$_; if ($t -match '[",\r\n]') { '"' + $t.Replace('"', '""') + '"' } else { $t } }) -join ',')
}

function Get-T0PreflightResults {
    # Reads the Preflight script outputs (CombinedResults.csv) and builds the removal candidate list:
    # every Invalid user, plus batch users that are missing from the Preflight results ("not found").
    param([string]$PreflightDir,[string[]]$InputFiles)
    $combined = Get-T0LatestFile -Folder $PreflightDir -Suffix 'CombinedResults.csv' -Recurse
    if (-not $combined) { return $null }
    $rows = @(Import-Csv -LiteralPath $combined)
    $valid = @($rows | Where-Object { ([string]$_.Status).Trim() -eq 'Valid' })
    $candidates = [Collections.Generic.List[object]]::new()
    foreach ($r in @($rows | Where-Object { ([string]$_.Status).Trim() -ne 'Valid' })) {
        $reasons = @(@([string]$r.SourceReasons, [string]$r.TargetReasons) | Where-Object { $_ -and $_ -ne 'None' })
        $cat = if (($reasons -join ';') -match '(?i)not found') { 'Not found' } else { 'Invalid' }
        $candidates.Add([pscustomobject][ordered]@{ Category = $cat; DisplayName = $r.DisplayName; 'S-UserPrincipalName' = $r.'S-UserPrincipalName'; 'T-UserPrincipalName' = $r.'T-UserPrincipalName'
            PrimarySmtp = $r.PrimarySmtp; TargetPrimarySmtp = $r.TargetPrimarySmtp; SourceReasons = $r.SourceReasons; TargetReasons = $r.TargetReasons; PreflightStatus = $r.Status })
    }
    $known = @{}; foreach ($r in $rows) { $known[([string]$r.'S-UserPrincipalName').Trim().ToLowerInvariant()] = $true }
    foreach ($f in @($InputFiles)) {
        if (-not $f -or -not (Test-Path -LiteralPath $f)) { continue }
        foreach ($u in @(Import-Csv -LiteralPath $f)) {
            $s = ([string]$u.'S-UserPrincipalName').Trim()
            if ($s -and -not $known.ContainsKey($s.ToLowerInvariant())) {
                $candidates.Add([pscustomobject][ordered]@{ Category = 'Not found'; DisplayName = ''; 'S-UserPrincipalName' = $s; 'T-UserPrincipalName' = $u.'T-UserPrincipalName'; PrimarySmtp = $u.'S-Mail'; TargetPrimarySmtp = $u.'T-Mail'
                    SourceReasons = 'Not in Preflight results'; TargetReasons = 'None'; PreflightStatus = 'Missing' })
            }
        }
    }
    return @{ CombinedFile = $combined; Folder = (Split-Path -Parent $combined); All = $rows; Valid = $valid; Candidates = @($candidates) }
}

function Get-T0FinalValidUsers {
    # The FINAL valid-user list, confirmed after the EXO cutover: the users the migration batch actually
    # completed. Everything that needs "valid users" (group removal, post-forwarding, OneDrive, Proofpoint,
    # delegations) is built from this list, so late changes to the Preflight valid list can no longer leave users out.
    param($Ctx,$Pf)
    $final = Join-Path $Ctx.Dirs.Reports 'Cutover_FinalUsers.csv'
    $byTarget = @{}
    foreach ($r in @($Pf.All)) { foreach ($k in @([string]$r.TargetPrimarySmtp, [string]$r.'T-UserPrincipalName')) { if ($k -and $k -ne 'Not Found') { $byTarget[$k.Trim().ToLowerInvariant()] = $r } } }
    $inputRows = @{}
    foreach ($f in @($Ctx.InputFiles)) { if ($f -and (Test-Path -LiteralPath $f)) { foreach ($u in @(Import-Csv -LiteralPath $f)) { foreach ($k in @([string]$u.'T-Mail', [string]$u.'T-UserPrincipalName')) { if ($k) { $inputRows[$k.Trim().ToLowerInvariant()] = $u } } } } }
    if (Test-Path -LiteralPath $final) {
        $cut = @(Import-Csv -LiteralPath $final)
        $rows = foreach ($c in @($cut | Where-Object { $_.Status -eq 'Completed' })) {
            $id = ([string]$c.Identity).Trim().ToLowerInvariant()
            if ($byTarget.ContainsKey($id)) { $byTarget[$id] }
            elseif ($inputRows.ContainsKey($id)) { $u = $inputRows[$id]; [pscustomobject]@{ DisplayName = ''; 'S-UserPrincipalName' = $u.'S-UserPrincipalName'; 'T-UserPrincipalName' = $u.'T-UserPrincipalName'; Status = 'Completed (not in Preflight)'; PrimarySmtp = $u.'S-Mail'; TargetPrimarySmtp = $u.'T-Mail' } }
            else { [pscustomobject]@{ DisplayName = ''; 'S-UserPrincipalName' = ''; 'T-UserPrincipalName' = $c.Identity; Status = 'Completed (unknown source)'; PrimarySmtp = ''; TargetPrimarySmtp = $c.Identity } }
        }
        return @{ Rows = @($rows); Source = 'EXO cutover (Completed users)'; NotCompleted = @($cut | Where-Object { $_.Status -ne 'Completed' }) }
    }
    # No cutover result file (simulation): Preflight valid users + users kept by the re-check, minus removed users.
    $removed = @{}
    $rf = Get-T0LatestFile -Folder $Ctx.Dirs.Removals -Suffix '_Removal-Results.csv'
    if ($rf) { foreach ($x in @(Import-Csv -LiteralPath $rf | Where-Object Result -eq 'Removed')) { $removed[([string]$x.'T-UserPrincipalName').ToLowerInvariant()] = $true } }
    $kept = @{}
    $vf = Get-T0LatestFile -Folder $Ctx.Dirs.Removals -Suffix 'Removal-Verification.csv'
    if ($vf) { foreach ($x in @(Import-Csv -LiteralPath $vf | Where-Object Decision -like 'KEEP*')) { $kept[([string]$x.'T-UserPrincipalName').ToLowerInvariant()] = $true } }
    $kf = Get-T0LatestFile -Folder $Ctx.Dirs.Removals -Suffix '_Removal-Kept-By-Operator.csv'
    if ($kf) { foreach ($x in @(Import-Csv -LiteralPath $kf)) { if ($x.'T-UserPrincipalName') { $kept[([string]$x.'T-UserPrincipalName').ToLowerInvariant()] = $true } } }
    $rows = @($Pf.All | Where-Object { $t = ([string]$_.'T-UserPrincipalName').ToLowerInvariant(); -not $removed.ContainsKey($t) -and (([string]$_.Status).Trim() -eq 'Valid' -or $kept.ContainsKey($t)) })
    return @{ Rows = $rows; Source = 'Preflight valid users (no cutover result file)'; NotCompleted = @() }
}

function New-T0RemovalCandidatesFile {
    param($Ctx)
    $pf = Get-T0PreflightResults -PreflightDir $Ctx.Dirs.Preflight -InputFiles $Ctx.InputFiles
    if (-not $pf) { return $null }
    $file = Join-Path $Ctx.Dirs.Removals "$($Ctx.Batch)_$(Get-Date -Format 'yyyyMMdd')_Removal-Candidates.csv"
    @($pf.Candidates) | Export-Csv -LiteralPath $file -NoTypeInformation -Encoding utf8
    return @{ File = $file; Count = @($pf.Candidates).Count }
}

function New-T0MappingFiles {
    # AFTER the EXO cutover: builds the final valid-user list and every mapping file from it, automatically.
    param($Ctx)
    $pf = Get-T0PreflightResults -PreflightDir $Ctx.Dirs.Preflight -InputFiles $Ctx.InputFiles
    if (-not $pf) { return @{ Status = 'FAILED'; Detail = 'Preflight CombinedResults.csv not found' } }
    $fv = Get-T0FinalValidUsers -Ctx $Ctx -Pf $pf
    $v = @($fv.Rows)
    $map = $Ctx.Dirs.Mapping
    $prefix = "$($Ctx.Batch)_$(Get-Date -Format 'yyyyMMdd')"
    $files = [ordered]@{
        FinalValid   = Join-Path $map "${prefix}_Final-Valid-Users.csv"
        GroupRemoval = Join-Path $map "${prefix}_Group-Removal-ValidUsers.csv"
        PostForward  = Join-Path $map "${prefix}_Post-Forwarding.csv"
        Provisioning = Join-Path $map "${prefix}_Provisioning-Check.csv"
        Proofpoint   = Join-Path $map "${prefix}_Proofpoint.txt"
    }
    $v | Export-Csv -LiteralPath $files.FinalValid -NoTypeInformation -Encoding utf8
    @($v | ForEach-Object { [pscustomobject]@{ 'Member object ID or user principal name [memberObjectIdOrUpn] Required' = ([string]$_.'T-UserPrincipalName').Trim() } }) | Export-Csv -LiteralPath $files.GroupRemoval -NoTypeInformation -Encoding utf8
    @($v | Where-Object { $_.PrimarySmtp -and $_.PrimarySmtp -ne 'Not Found' } | ForEach-Object { [pscustomobject]@{ PrimarySMTPAddress = ([string]$_.PrimarySmtp).Trim() } }) | Export-Csv -LiteralPath $files.PostForward -NoTypeInformation -Encoding utf8
    @($v | ForEach-Object { [pscustomobject]@{ UserPrincipalName = ([string]$_.'T-UserPrincipalName').Trim(); EmailAddress = ([string]$_.TargetPrimarySmtp).Trim() } }) | Export-Csv -LiteralPath $files.Provisioning -NoTypeInformation -Encoding utf8
    [IO.File]::WriteAllLines($files.Proofpoint, [string[]]@($v | ForEach-Object { ([string]$_.TargetPrimarySmtp).Trim() } | Where-Object { $_ -and $_ -ne 'Not Found' }), [Text.UTF8Encoding]::new($false))
    if (@($fv.NotCompleted).Count) { @($fv.NotCompleted) | Export-Csv -LiteralPath (Join-Path $map "${prefix}_Cutover-NotCompleted.csv") -NoTypeInformation -Encoding utf8 }
    # Delegations (Preflight exports SOURCE permissions): mailbox must be a final valid user; both sides mapped to TARGET.
    $toTarget = @{}
    foreach ($r in @($pf.All) + @($v)) { if ($r.PrimarySmtp -and $r.TargetPrimarySmtp -and $r.TargetPrimarySmtp -ne 'Not Found') { $toTarget[([string]$r.PrimarySmtp).ToLowerInvariant()] = [string]$r.TargetPrimarySmtp } }
    $finalTargets = @{}; foreach ($r in $v) { if ($r.TargetPrimarySmtp) { $finalTargets[([string]$r.TargetPrimarySmtp).ToLowerInvariant()] = $true } }
    $delDir = $Ctx.Dirs.Delegations
    $delCount = 0; $delFiles = [ordered]@{}; $unmapped = [Collections.Generic.List[object]]::new()
    foreach ($kind in @(@('FullAccess','FullAccessPermissions.csv'), @('SendAs','SendAsPermissions.csv'), @('SendOnBehalf','SendOnBehalfPermissions.csv'))) {
        $src = Join-Path $pf.Folder $kind[1]
        if (-not (Test-Path -LiteralPath $src)) { continue }
        $out = foreach ($p in @(Import-Csv -LiteralPath $src)) {
            $mb = $toTarget[([string]$p.MailboxPrimarySmtpAddress).ToLowerInvariant()]; $dl = $toTarget[([string]$p.DelegatePrimarySmtpAddress).ToLowerInvariant()]
            if ($mb -and $dl -and $finalTargets.ContainsKey($mb.ToLowerInvariant())) { [pscustomobject]@{ Mailbox = $mb; Delegate = $dl; SourceMailbox = $p.MailboxPrimarySmtpAddress; SourceDelegate = $p.DelegatePrimarySmtpAddress } }
            else { $unmapped.Add([pscustomobject]@{ Type = $kind[0]; SourceMailbox = $p.MailboxPrimarySmtpAddress; SourceDelegate = $p.DelegatePrimarySmtpAddress; Reason = $(if (-not $mb -or -not $finalTargets.ContainsKey(([string]$mb).ToLowerInvariant())) { 'Mailbox not migrated in this batch' } else { 'Delegate has no known target address - add manually' }) }) }
        }
        $out = @($out)
        if ($out.Count) { $f = Join-Path $delDir "${prefix}_Delegations-$($kind[0])-Target.csv"; $out | Export-Csv -LiteralPath $f -NoTypeInformation -Encoding utf8; $delFiles[$kind[0]] = $f; $delCount += $out.Count }
    }
    if ($unmapped.Count) { $unmapped | Export-Csv -LiteralPath (Join-Path $delDir "${prefix}_Delegations-Unmapped.csv") -NoTypeInformation -Encoding utf8 }
    # Reconciliation: every user of the raw batch list with where they ended up (raw -> removed -> failed -> FINAL).
    $setOf = { param($file, $filter) $h = @{}; if ($file) { foreach ($x in @(Import-Csv -LiteralPath $file | Where-Object $filter)) { foreach ($k in @([string]$x.'T-UserPrincipalName', [string]$x.TargetPrimarySmtp, [string]$x.MigrationUser)) { if ($k) { $h[$k.Trim().ToLowerInvariant()] = $true } } } }; $h }
    $preRm = & $setOf (Get-T0LatestFile -Folder $Ctx.Dirs.Removals -Suffix '_Removal-Results.csv') { $_.Result -eq 'Removed' }
    $postRm = & $setOf (Get-T0LatestFile -Folder $Ctx.Dirs.Removals -Suffix '_Cutover-FailedUser-Removals.csv') { $_.Result -eq 'Removed' }
    $keptOp = & $setOf (Get-T0LatestFile -Folder $Ctx.Dirs.Removals -Suffix '_Removal-Kept-By-Operator.csv') { $true }
    $finSet = @{}; foreach ($r in $v) { foreach ($k in @([string]$r.'T-UserPrincipalName', [string]$r.TargetPrimarySmtp)) { if ($k -and $k -ne 'Not Found') { $finSet[$k.Trim().ToLowerInvariant()] = $true } } }
    $hit = { param($h, $u) foreach ($k in @([string]$u.'T-UserPrincipalName', [string]$u.'T-Mail')) { if ($k -and $h.ContainsKey($k.Trim().ToLowerInvariant())) { return $true } }; return $false }
    $raw = @(); foreach ($f in @($Ctx.InputFiles)) { if ($f -and (Test-Path -LiteralPath $f)) { $raw += @(Import-Csv -LiteralPath $f) } }
    $recon = foreach ($u in $raw) {
        $state = if (& $hit $finSet $u) { 'FINAL VALID' } elseif (& $hit $postRm $u) { 'Failed in cutover - removed from batch' } elseif (& $hit $preRm $u) { 'Invalid - removed before cutover' } else { 'Not in final list - check' }
        [pscustomobject][ordered]@{ 'S-UserPrincipalName' = $u.'S-UserPrincipalName'; 'T-UserPrincipalName' = $u.'T-UserPrincipalName'; 'T-Mail' = $u.'T-Mail'; FinalState = $state; KeptByOperator = $(if (& $hit $keptOp $u) { 'Yes' } else { '' }) }
    }
    $recon = @($recon)
    $files.Reconciliation = Join-Path $map "${prefix}_Valid-User-Reconciliation.csv"
    $recon | Export-Csv -LiteralPath $files.Reconciliation -NoTypeInformation -Encoding utf8
    $nPre = @($recon | Where-Object FinalState -eq 'Invalid - removed before cutover').Count; $nPost = @($recon | Where-Object FinalState -eq 'Failed in cutover - removed from batch').Count; $nOdd = @($recon | Where-Object FinalState -eq 'Not in final list - check').Count
    $countLine = "Raw $($raw.Count) | removed before cutover $nPre | failed + removed after cutover $nPost | FINAL valid $($v.Count)"
    $nc = $nOdd
    return @{ Status = $(if ($nc) { 'WARN' } else { 'SUCCESS' }); Detail = "$countLine | $delCount delegations mapped$(if ($unmapped.Count) { " ($($unmapped.Count) unmapped)" })$(if ($nc) { " | $nc user(s) not in final list - see Valid-User-Reconciliation.csv" })"
        Outputs = @{ Valid = $v.Count; NotCompleted = $nc; CountLine = $countLine; Delegations = $delCount; DelegationFiles = $delFiles; Unmapped = $unmapped.Count; Source = $fv.Source; PreflightFolder = $pf.Folder; Files = $files } }
}


function New-T0OdbMappingFiles {
    param($Ctx)
    $cfg = $Ctx.Config
    $provFile = Get-T0LatestFile -Folder $Ctx.Dirs.Odb -Suffix 'OneDriveProvisioningResults.csv'
    if (-not $provFile) { return @{ Status = 'FAILED'; Detail = 'OneDriveProvisioningResults.csv not found' } }
    $prov = @{}; foreach ($r in @(Import-Csv -LiteralPath $provFile)) { $prov[([string]$r.User).Trim().ToLowerInvariant()] = $r }
    $pf = Get-T0PreflightResults -PreflightDir $Ctx.Dirs.Preflight -InputFiles $Ctx.InputFiles
    if (-not $pf) { return @{ Status = 'FAILED'; Detail = 'Preflight results not found' } }
    $pairs = [Collections.Generic.List[object]]::new(); $issues = [Collections.Generic.List[object]]::new()
    foreach ($r in @((Get-T0FinalValidUsers -Ctx $Ctx -Pf $pf).Rows)) {
        $t = ([string]$r.'T-UserPrincipalName').Trim(); $p = $prov[$t.ToLowerInvariant()]
        if (-not $p) { $issues.Add([pscustomobject]@{ User = $t; Issue = 'Not in provisioning results' }); continue }
        $route = switch -Regex ([string]$p.Status) { '^Provisioned$' { 'ThirdParty' } '^Not Provisioned$' { 'FirstParty' } default { '' } }
        if (-not $route) { $issues.Add([pscustomobject]@{ User = $t; Issue = "Provisioning status '$($p.Status)'" }); continue }
        $pairs.Add([pscustomobject]@{ Route = $route; SUpn = ([string]$r.'S-UserPrincipalName').Trim(); TUpn = $t; SMail = ([string]$r.PrimarySmtp).Trim(); TMail = ([string]$r.TargetPrimarySmtp).Trim(); Url = [string]$p.OneDriveUrl })
    }
    $value = {
        param($col, $p)
        switch ($col) {
            'User' { 'User' } 'ObjectType' { 'User' } 'Source Tenant ID' { $cfg.SourceTenantId } 'SourceTenantId' { $cfg.SourceTenantId } 'TargetTenantId' { $cfg.TargetTenantId }
            'SourceUserPrincipalName' { $p.SUpn } 'TargetUserPrincipalName' { $p.TUpn } 'SourceUpn' { $p.SUpn } 'TargetUpn' { $p.TUpn }
            'Source Email Address' { $p.SMail } 'SourceEmail' { $p.SMail } 'TargetEmail' { $p.TMail } 'UserType' { 'RegularUser' }
            'OneDriveUrl' { $p.Url } 'TargetCrossTenantHostUrl' { $cfg.TargetCrossTenantHostUrl } default { '' }
        }
    }
    $prefix = "$($Ctx.Batch)_$(Get-Date -Format 'yyyyMMdd')"
    $written = [ordered]@{}
    foreach ($kind in @('FirstPartyMigrate','FirstPartyMonitor','ThirdPartyMigrate','ThirdPartyMonitor')) {
        $spec = $cfg.OdbMapping[$kind]
        $route = if ($kind -like 'FirstParty*') { 'FirstParty' } else { 'ThirdParty' }
        $lines = [Collections.Generic.List[string]]::new()
        $lines.Add((ConvertTo-T0CsvLine @($spec.Columns)))
        foreach ($p in @($pairs | Where-Object Route -eq $route)) { $lines.Add((ConvertTo-T0CsvLine @(@($spec.Columns) | ForEach-Object { & $value $_ $p }))) }
        $file = Join-Path $Ctx.Dirs.Odb "${prefix}_$($spec.File)"
        [IO.File]::WriteAllLines($file, $lines, [Text.UTF8Encoding]::new($false))
        $written[$kind] = $file
    }
    if ($issues.Count) { $issues | Export-Csv -LiteralPath (Join-Path $Ctx.Dirs.Odb "${prefix}_ODB-Mapping-Issues.csv") -NoTypeInformation -Encoding utf8 }
    $first = @($pairs | Where-Object Route -eq 'FirstParty').Count; $third = @($pairs | Where-Object Route -eq 'ThirdParty').Count
    return @{ Status = $(if ($issues.Count) { 'WARN' } else { 'SUCCESS' }); Detail = "1st party (not provisioned) $first | 3rd party (provisioned) $third | $($issues.Count) issue(s)"
        Outputs = @{ FirstParty = $first; ThirdParty = $third; Issues = $issues.Count; Files = $written } }
}

function Invoke-T0StepCompat {
    $results = Invoke-T0CompatibilityCheck
    $csv = Join-Path $script:T0.Dirs.Compat ("Compatibility_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $results | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding utf8
    Write-Host ''
    foreach ($r in $results) {
        $colour = switch ($r.Result) { 'PASS' { 'Green' } 'WARN' { 'Yellow' } 'FAIL' { 'Red' } default { 'Gray' } }
        Write-Host ('  {0,-5} {1,-9} {2,-46} {3}' -f $r.Result, $r.Area, $r.Check, $r.Detail) -ForegroundColor $colour
    }
    $fail = @($results | Where-Object Result -eq 'FAIL'); $warn = @($results | Where-Object Result -eq 'WARN'); $pass = @($results | Where-Object Result -eq 'PASS')
    $detail = "$($pass.Count) pass | $($warn.Count) warn | $($fail.Count) fail"
    $facts = [ordered]@{ Result = $detail }
    foreach ($x in @($fail + $warn | Select-Object -First 8)) { $facts["$($x.Result) $($x.Check)"] = $x.Detail }
    $level = if ($fail.Count) { 'ERROR' } elseif ($warn.Count) { 'WARN' } else { 'SUCCESS' }
    Send-T0Alert -Title "Compatibility check: $detail" -Level $level -Facts $facts -Email -Attachments @($csv)
    $outputs = @{ Csv = $csv; Pass = $pass.Count; Warn = $warn.Count; Fail = $fail.Count; Issues = @($fail + $warn | ForEach-Object { "$($_.Check): $($_.Detail)" }); Scripts = @($results | Where-Object { $_.Area -eq 'Scripts' -and $_.Result -eq 'PASS' } | ForEach-Object { $_.Detail }) }
    if ($fail.Count) { return @{ Status = 'FAILED'; Detail = "$detail - fix the FAIL items (see $csv)"; Outputs = $outputs } }
    if ($warn.Count -and -not (Confirm-Operation "$($warn.Count) warning(s) found. Continue the T-0 run?")) { return @{ Status = 'DEFERRED'; Detail = "$detail - operator paused on warnings"; Outputs = $outputs } }
    return @{ Status = $(if ($warn.Count) { 'WARN' } else { 'SUCCESS' }); Detail = $detail; Outputs = $outputs }
}

$script:T0RunspaceMappings = { param($Ctx) New-T0MappingFiles -Ctx $Ctx }
$script:T0RunspaceOdbMappings = { param($Ctx) New-T0OdbMappingFiles -Ctx $Ctx }

function Get-T0ReasonCommands {
    # Exact commands an engineer can run to see why a user was rejected by Preflight.
    param($Row,[string]$Group)
    $s = $Row.'S-UserPrincipalName'; $t = $Row.'T-UserPrincipalName'
    $cmds = [Collections.Generic.List[string]]::new()
    $all = "$($Row.SourceReasons);$($Row.TargetReasons)"
    if ($all -match 'Source mailbox not found|Not in Preflight') { $cmds.Add("[SOURCE] Get-EXORecipient -Identity '$s' | fl RecipientTypeDetails,PrimarySmtpAddress") }
    if ($all -match 'LitigationHold') { $cmds.Add("[SOURCE] Get-EXOMailbox -Identity '$s' -Properties LitigationHoldEnabled,LitigationHoldDate,LitigationHoldOwner | fl Litigation*") }
    if ($all -match 'InPlaceHolds') { $cmds.Add("[SOURCE] (Get-EXOMailbox -Identity '$s' -Properties InPlaceHolds).InPlaceHolds") }
    if ([string]$Row.SourceReasons -match 'No Exchange license') { $cmds.Add("[SOURCE] Get-MgUserLicenseDetail -UserId '$s' | Select-Object -ExpandProperty ServicePlans | Where-Object ServicePlanName -like 'EXCHANGE*' | ft ServicePlanName,ProvisioningStatus") }
    if ($all -match 'Migration Eligible|Group membership') { $cmds.Add("[SOURCE] Get-DistributionGroupMember -Identity '$Group' -ResultSize Unlimited | Where-Object PrimarySmtpAddress -eq '$($Row.PrimarySmtp)'") }
    if ($all -match 'Target mail user not found|Wrong recipient type') { $cmds.Add("[TARGET] Get-Recipient -Identity '$t' | fl RecipientTypeDetails,PrimarySmtpAddress ; Get-MailUser -Identity '$t'") }
    if ([string]$Row.TargetReasons -match 'No Exchange license|Cross tenant license') { $cmds.Add("[TARGET] Get-MgUserLicenseDetail -UserId '$t' | Select-Object -ExpandProperty ServicePlans | Where-Object ServicePlanName -match 'EXCHANGE_S_ENTERPRISE|EXCHANGEONLINE_T2TMBXMOVE' | ft ServicePlanName,ProvisioningStatus") }
    if ($all -match 'ExchangeGuid') { $cmds.Add("[SOURCE] Get-EXOMailbox -Identity '$s' | fl ExchangeGuid  |  [TARGET] Get-MailUser -Identity '$t' | fl ExchangeGuid  (fix: Set-MailUser -Identity '$t' -ExchangeGuid <source guid>)") }
    if ($all -match 'ExternalEmailAddress') { $cmds.Add("[TARGET] Get-MailUser -Identity '$t' | fl ExternalEmailAddress  |  [SOURCE] (Get-EXOMailbox -Identity '$s').EmailAddresses") }
    if ($all -match 'X500') { $cmds.Add("[SOURCE] Get-EXOMailbox -Identity '$s' -Properties LegacyExchangeDN | fl LegacyExchangeDN  |  [TARGET] (Get-MailUser -Identity '$t').EmailAddresses -like 'X500:*'  (fix: Set-MailUser -Identity '$t' -EmailAddresses @{Add='X500:<LegacyExchangeDN>'})") }
    if (-not $cmds.Count) { $cmds.Add("[SOURCE] Get-EXOMailbox -Identity '$s' | fl  |  [TARGET] Get-MailUser -Identity '$t' | fl") }
    return @($cmds)
}

function Test-T0CandidateNow {
    # Re-applies the Preflight rules to the fresh source/target facts.
    param($Row,$Src,$Tgt)
    $now = [Collections.Generic.List[string]]::new()
    if (-not $Src -or $Src.Found -ne 'True') { $now.Add('Source mailbox not found') }
    else {
        if ($Src.LitigationHold -eq 'Yes') { $now.Add('LitigationHoldEnabled') }
        if ($Src.InPlaceHolds -and $Src.InPlaceHolds -ne 'None') { $now.Add("InPlaceHolds: $($Src.InPlaceHolds)") }
        if ($Src.HasExchangeLicense -eq 'No' -and $Src.RecipientType -notmatch 'Shared|Room|Equipment') { $now.Add('No Exchange license (source)') }
        if ($Src.InMigrationGroup -eq 'No') { $now.Add('Not in Migration Eligible group') }
    }
    if (-not $Tgt -or $Tgt.Found -ne 'True') { $now.Add('Target mail user not found') }
    else {
        if ($Tgt.RecipientType -ne 'MailUser') { $now.Add("Wrong recipient type: $($Tgt.RecipientType)") }
        if ($Tgt.HasExchangeLicense -eq 'No') { $now.Add('No Exchange license (target)') }
        if ($Tgt.HasCrossTenantLicense -eq 'No') { $now.Add('No Cross tenant license') }
        if ($Src -and $Src.Found -eq 'True') {
            if ($Src.ExchangeGuid -and $Tgt.ExchangeGuid -and $Src.ExchangeGuid -ne $Tgt.ExchangeGuid) { $now.Add('ExchangeGuid mismatch') }
            $ext = ([string]$Tgt.ExternalEmailAddress -replace '^[^:]+:', '').Trim().ToLowerInvariant()
            if ($ext -and -not (@(([string]$Src.EmailAddresses) -split ';' | ForEach-Object { ($_ -replace '^[^:]+:', '').Trim().ToLowerInvariant() }) -contains $ext)) { $now.Add('ExternalEmailAddress not found in source emails') }
            if ($Src.LegacyExchangeDN -and -not (@(([string]$Tgt.X500) -split ';') -contains "X500:$($Src.LegacyExchangeDN)")) { $now.Add('LegacyExchangeDN/X500 mismatch') }
        }
    }
    return @($now)
}

function ConvertFrom-T0Selection {
    # "3, 17, 40-42" -> sorted unique row numbers; $null when the text is not valid for 1..Max.
    param([string]$Text,[int]$Max)
    $set = [Collections.Generic.SortedSet[int]]::new()
    foreach ($part in ($Text -split '[,; ]+' | Where-Object { $_ })) {
        if ($part -match '^(\d+)\s*-\s*(\d+)$') { $a = [int]$Matches[1]; $b = [int]$Matches[2]; if ($a -gt $b) { $a, $b = $b, $a }; if ($a -lt 1 -or $b -gt $Max) { return $null }; for ($i = $a; $i -le $b; $i++) { [void]$set.Add($i) } }
        elseif ($part -match '^\d+$') { $n = [int]$part; if ($n -lt 1 -or $n -gt $Max) { return $null }; [void]$set.Add($n) }
        else { return $null }
    }
    if (-not $set.Count) { return $null }
    return @($set)
}

function Select-T0RemovalUsers {
    # Operator decides who is actually removed: all, all except the ones kept, or only the ones picked.
    param([object[]]$Rows)
    $n = $Rows.Count
    while ($true) {
        Write-Host '  How do you want to remove these users?' -ForegroundColor Cyan
        Write-Host "    A  Remove all $n user(s)"
        Write-Host '    K  Choose users to KEEP in the batch (everyone else is removed)'
        Write-Host '    R  Choose users to REMOVE (everyone else is kept)'
        Write-Host '    N  Remove nobody (keep all in the batch)'
        $c = ([string](Read-Host '  Choice [A/K/R/N]')).Trim().ToUpperInvariant()
        if (-not $c) { $c = 'A' }
        switch ($c) {
            'A' { return @{ Remove = @($Rows); Keep = @(); Mode = 'All' } }
            'N' { return @{ Remove = @(); Keep = @($Rows); Mode = 'None' } }
            { $_ -in @('K','R') } {
                $txt = Read-Host ("  Row numbers to {0} (e.g. 3, 17, 40-42)" -f $(if ($c -eq 'K') { 'KEEP' } else { 'REMOVE' }))
                $pick = ConvertFrom-T0Selection -Text $txt -Max $n
                if (-not $pick) { Write-Host "  Not valid - use numbers 1 to $n, separated by commas, ranges as 10-12." -ForegroundColor Yellow; continue }
                $sel = @{}; foreach ($p in $pick) { $sel[$p] = $true }
                $inPick = @(); $outPick = @(); for ($i = 0; $i -lt $n; $i++) { if ($sel.ContainsKey($i + 1)) { $inPick += $Rows[$i] } else { $outPick += $Rows[$i] } }
                if ($c -eq 'K') { return @{ Remove = $outPick; Keep = $inPick; Mode = 'Keep' } }
                return @{ Remove = $inPick; Keep = $outPick; Mode = 'Pick' }
            }
            default { Write-Host '  Type A, K, R or N.' -ForegroundColor Yellow }
        }
    }
}

function Get-T0CutoverFailedUsers {
    # Users that did NOT complete in the cutover, enriched with the Preflight row (name, source UPN).
    $final = Join-Path $script:T0.Dirs.Reports 'Cutover_FinalUsers.csv'
    if (-not (Test-Path -LiteralPath $final)) { return @() }
    $pf = Get-T0PreflightResults -PreflightDir $script:T0.Dirs.Preflight -InputFiles $script:T0.Input.Files
    $by = @{}; if ($pf) { foreach ($r in @($pf.All)) { foreach ($k in @([string]$r.TargetPrimarySmtp, [string]$r.'T-UserPrincipalName')) { if ($k -and $k -ne 'Not Found') { $by[$k.ToLowerInvariant()] = $r } } } }
    return @(Import-Csv -LiteralPath $final | Where-Object { $_.Status -ne 'Completed' } | ForEach-Object {
        $p = $by[([string]$_.Identity).ToLowerInvariant()]
        [pscustomobject][ordered]@{ Category = 'Cutover'; DisplayName = $(if ($p) { $p.DisplayName } else { '' }); 'S-UserPrincipalName' = $(if ($p) { $p.'S-UserPrincipalName' } else { '' }); 'T-UserPrincipalName' = $(if ($p) { $p.'T-UserPrincipalName' } else { $_.Identity }); TargetPrimarySmtp = $_.Identity; SourceReasons = [string]$_.Status; TargetReasons = [string]$_.ErrorSummary } })
}

function Get-T0UserCountLine {
    # Raw -> removed before cutover -> in cutover -> failed & removed -> final, for alerts and the board.
    param([int]$Final)
    $raw = 0; foreach ($f in @($script:T0.Input.Files)) { if ($f -and (Test-Path -LiteralPath $f)) { $raw += @(Import-Csv -LiteralPath $f).Count } }
    $pre = 0; $rf = Get-T0LatestFile -Folder $script:T0.Dirs.Removals -Suffix '_Removal-Results.csv'; if ($rf) { $pre = @(Import-Csv -LiteralPath $rf | Where-Object Result -eq 'Removed').Count }
    $post = 0; $ff = Get-T0LatestFile -Folder $script:T0.Dirs.Removals -Suffix '_Cutover-FailedUser-Removals.csv'; if ($ff) { $post = @(Import-Csv -LiteralPath $ff | Where-Object Result -eq 'Removed').Count }
    return "Raw $raw | removed before cutover $pre | in cutover $($raw - $pre) | failed + removed after cutover $post | FINAL valid $Final"
}

function Show-T0UserTable {
    param([object[]]$Rows,[string]$Title)
    Write-Host ''
    Write-Host "  $Title" -ForegroundColor Cyan
    Write-Host ('  {0,-3} {1,-10} {2,-24} {3,-40} {4}' -f '#', 'Category', 'Display name', 'Target UPN', 'Reason(s)') -ForegroundColor DarkCyan
    $i = 0
    foreach ($r in @($Rows)) {
        $i++
        $reason = (@(@([string]$r.SourceReasons, [string]$r.TargetReasons) | Where-Object { $_ -and $_ -ne 'None' }) -join ' | ')
        if ($r.PSObject.Properties['NowReasons'] -and $r.NowReasons -ne $null) { $reason = "$reason  =>  NOW: $(if ($r.NowReasons) { $r.NowReasons } else { 'looks VALID' })" }
        $dn = [string]$r.DisplayName; if ($dn.Length -gt 23) { $dn = $dn.Substring(0, 22) + '~' }
        $colour = if ($r.Category -eq 'Not found') { 'Yellow' } else { 'White' }
        Write-Host ('  {0,-3} {1,-10} {2,-24} {3,-40} {4}' -f $i, $r.Category, $dn, $r.'T-UserPrincipalName', $reason) -ForegroundColor $colour
    }
    Write-Host ''
}

function Invoke-T0RemovalReview {
    $cand = New-T0RemovalCandidatesFile -Ctx (Get-T0Ctx)
    if (-not $cand) { return @{ Status = 'FAILED'; Detail = 'Preflight CombinedResults.csv not found' } }
    $file = $cand.File
    $rows = if ($file -and (Test-Path -LiteralPath $file)) { @(Import-Csv -LiteralPath $file) } else { @() }
    if (-not $rows.Count) {
        Send-T0Alert -Title 'Removal review: no users to remove' -Level 'SUCCESS' -Text 'Preflight found no invalid or not-found users in this batch.'
        return @{ Status = 'SUCCESS'; Detail = 'No invalid / not-found users - nothing to remove'; Outputs = @{ Count = 0; Check = $false; File = $file } }
    }
    $cmdFile = Join-Path $script:T0.Dirs.Removals "$($script:CurrentBatch)_Removal-Investigation-Commands.txt"
    $lines = foreach ($r in $rows) { "### $($r.DisplayName)  |  $($r.'S-UserPrincipalName') -> $($r.'T-UserPrincipalName')  |  $($r.Category): $($r.SourceReasons) / $($r.TargetReasons)"; foreach ($c in (Get-T0ReasonCommands -Row $r -Group $script:T0.Config.MigrationEligibleGroup)) { "    $c" }; '' }
    [IO.File]::WriteAllLines($cmdFile, [string[]]@($lines), [Text.UTF8Encoding]::new($false))
    Show-T0UserTable -Rows $rows -Title "USERS TO REMOVE FROM THE MIGRATION BATCH ($($rows.Count)) - from Preflight (Invalid / Not found)"
    Write-Host "  Investigation commands for each reason: $cmdFile" -ForegroundColor DarkGray
    $facts = [ordered]@{ 'Users to review' = $rows.Count; 'Not found' = @($rows | Where-Object Category -eq 'Not found').Count }
    foreach ($r in @($rows | Select-Object -First 10)) { $facts[[string]$r.'T-UserPrincipalName'] = (@(@([string]$r.SourceReasons, [string]$r.TargetReasons) | Where-Object { $_ -and $_ -ne 'None' }) -join ' | ') }
    Send-T0Alert -Title "Removal list ready: $($rows.Count) user(s)" -Level 'ACTION' -Text 'These users failed Preflight (invalid or not found) and will be removed from the migration batch after verification.' -Facts $facts -Email -Attachments @($file, $cmdFile)
    $check = Confirm-Operation 'Do you want me to check these users in the SOURCE and TARGET tenants now (two windows, in parallel)?'
    if (-not $check) { Write-Host "OK - check them in the portal yourself. Commands: $cmdFile" -ForegroundColor Yellow }
    return @{ Status = 'SUCCESS'; Detail = "$($rows.Count) user(s) to review | $(if ($check) { 'automatic re-check' } else { 'manual portal check' })"; Outputs = @{ Count = $rows.Count; Check = $check; Commands = $cmdFile; File = $file } }
}

function Invoke-T0RemovalVerdict {
    $review = $script:T0.State.Nodes['REMOVAL_REVIEW'].Outputs
    if (-not $review.Count) { return @{ Status = 'SUCCESS'; Detail = 'Nothing to remove'; Outputs = @{ Count = 0 } } }
    $rows = @(Import-Csv -LiteralPath $review.File)
    $final = Join-Path $script:T0.Dirs.Removals "$($script:CurrentBatch)_Removal-Final.csv"
    if ($review.Check) {
        $sf = Join-Path $script:T0.Dirs.Removals 'RemovalCheck-Source.csv'; $tf = Join-Path $script:T0.Dirs.Removals 'RemovalCheck-Target.csv'
        $src = @{}; if (Test-Path -LiteralPath $sf) { foreach ($x in @(Import-Csv -LiteralPath $sf)) { $src[([string]$x.Identity).ToLowerInvariant()] = $x } }
        $tgt = @{}; if (Test-Path -LiteralPath $tf) { foreach ($x in @(Import-Csv -LiteralPath $tf)) { $tgt[([string]$x.Identity).ToLowerInvariant()] = $x } }
        $checked = ($src.Count -gt 0 -or $tgt.Count -gt 0)
        $ver = foreach ($r in $rows) {
            $s = $src[([string]$r.'S-UserPrincipalName').ToLowerInvariant()]; $t = $tgt[([string]$r.'T-UserPrincipalName').ToLowerInvariant()]
            $now = if ($checked) { (Test-T0CandidateNow -Row $r -Src $s -Tgt $t) -join ' | ' } else { $null }
            $r | Select-Object *, @{ n = 'NowReasons'; e = { $now } }, @{ n = 'Decision'; e = { if ($checked -and -not $now) { 'KEEP (now valid)' } else { 'REMOVE' } } }, @{ n = 'Commands'; e = { (Get-T0ReasonCommands -Row $r -Group $script:T0.Config.MigrationEligibleGroup) -join '  ||  ' } }
        }
        $ver = @($ver)
        $verFile = Join-Path $script:T0.Dirs.Removals "$($script:CurrentBatch)_Removal-Verification.csv"
        $ver | Export-Csv -LiteralPath $verFile -NoTypeInformation -Encoding utf8
        Show-T0UserTable -Rows $ver -Title 'RE-CHECK RESULT (Preflight reason  =>  what the tenants say now)'
        $nowValid = @($ver | Where-Object Decision -like 'KEEP*')
        if ($nowValid.Count -and -not (Confirm-Operation "$($nowValid.Count) user(s) now look VALID. Keep them in the batch (do NOT remove)?")) { foreach ($x in $nowValid) { $x.Decision = 'REMOVE' } }
        $remove = @($ver | Where-Object Decision -eq 'REMOVE')
        $facts = [ordered]@{ Checked = $ver.Count; 'Still invalid -> remove' = $remove.Count; 'Now valid -> keep' = @($ver | Where-Object Decision -like 'KEEP*').Count }
        foreach ($x in @($ver | Select-Object -First 10)) { $facts[[string]$x.'T-UserPrincipalName'] = "$($x.Decision) - $(if ($x.NowReasons) { $x.NowReasons } else { 'no issue found now' })" }
        Send-T0Alert -Title 'Removal re-check complete' -Level $(if ($remove.Count) { 'WARN' } else { 'SUCCESS' }) -Facts $facts -Email -Attachments @($verFile, $review.Commands)
    } else {
        $remove = $rows
        if (-not (Confirm-Operation "Have you checked the $($rows.Count) user(s) in the portal? Remove all of them from the batch?")) { return @{ Status = 'DEFERRED'; Detail = 'Manual portal check not confirmed yet' } }
    }
    @($remove) | Export-Csv -LiteralPath $final -NoTypeInformation -Encoding utf8
    return @{ Status = 'SUCCESS'; Detail = "$(@($remove).Count) user(s) confirmed for removal"; Outputs = @{ Count = @($remove).Count; File = $final } }
}

function Get-T0Spec {
    # Launch spec for a step: the adapted ORIGINAL script in LIVE mode, the simulation worker in DRY RUN.
    param([string]$Key,[string]$Scenario,[hashtable]$Arguments,[string]$OutputFolder,[string]$Tenant = 'Target',[ValidateSet('pwsh','winps')][string]$HostKind = 'pwsh',[string]$AuthModules,[hashtable]$Outputs,[string]$Script,[switch]$Hidden)
    if (-not $script:T0.Live) {
        $a = @{ Scenario = $Scenario; OutDir = $OutputFolder }; foreach ($k in $Arguments.Keys) { $a[$k] = $Arguments[$k] }
        foreach ($drop in @('SourceAdminUrl','TargetHostUrl','AutoMapping','NoEmail','NoPause','NoExplorer','RequestProvisioning','EmailMode','Submit','PollSeconds','MonitorMinutes','EmailIntervalMinutes','SourceAdminUPN','TargetAdminUPN','AdminUPN','TargetTenantId','TargetGraphClientId','MigrationEligibleGroup','Tenant','GroupMail','TenantId','ClientId','Group','SourceTenantAdminURL','SourceTenantAdminUrl','TargetTenantAdminURL','TargetTenantAdminUrl','SourceCrossTenantHostUrl','TargetCrossTenantHostUrl','PartnerCrossTenantHostUrl')) { $a.Remove($drop) }
        return @{ Host = 'pwsh'; Script = (Join-Path $script:T0.Dirs.Engine 'T0-SimulationWorker.ps1'); Arguments = $a; OutputFolder = $OutputFolder; Tenant = $Tenant; AuthModules = ''; Outputs = $Outputs; Hidden = [bool]$Hidden }
    }
    $path = if ($Script) { $Script } else { Get-T0ScriptPath $Key }
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return @{ Status = 'FAILED'; Detail = "Script for $Key not found ($($script:T0ScriptFiles[$Key])) - copy it to Scripts\T0" } }
    if (-not $Script) {
        $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
        if (-not $script:T0.Approved.ContainsKey($path)) { if (-not (Confirm-ScriptTargetConfiguration -Name "T0-$Key" -Path $path)) { return @{ Status = 'DEFERRED'; Detail = 'Target configuration not approved' } }; $script:T0.Approved[$path] = $hash }
        elseif ($script:T0.Approved[$path] -ne $hash) { return @{ Status = 'FAILED'; Detail = "$([IO.Path]::GetFileName($path)) changed after the compatibility check (hash mismatch). Re-run the check." } }
    }
    $mods = if ($AuthModules) { $AuthModules } elseif ($HostKind -eq 'winps') { 'Microsoft.Online.SharePoint.PowerShell\Connect-SPOService' } else { 'ExchangeOnlineManagement\Connect-ExchangeOnline;ExchangeOnlineManagement\Connect-IPPSSession;Microsoft.Graph.Authentication\Connect-MgGraph' }
    return @{ Host = $HostKind; Script = $path; Arguments = $Arguments; OutputFolder = $OutputFolder; Tenant = $Tenant; AuthModules = $mods; Outputs = $Outputs; Hidden = [bool]$Hidden }
}

function Get-T0CommonArgs {
    $a = @{ TargetAdminUPN = $script:T0.Identity.TargetUpn }
    if ($script:T0.Identity.SourceUpn) { $a.SourceAdminUPN = $script:T0.Identity.SourceUpn }
    return $a
}

function Get-T0Ctx { return @{ Live = $script:T0.Live; Batch = $script:CurrentBatch; Config = $script:T0.Config; Dirs = $script:T0.Dirs; InputFiles = @($script:T0.Input.Files) } }

function Get-T0Plan {
    # The T-0 DAG. Deps = must have finished OK (SKIPPED counts as OK unless SkipIfDepSkipped);
    # SoftDeps = must have finished (any outcome). A FAILED step blocks everything that depends on it.
    $plan = [Collections.Generic.List[object]]::new()
    $add = { param([hashtable]$n) foreach ($k in @('Deps','SoftDeps')) { if (-not $n.ContainsKey($k)) { $n[$k] = @() } }; foreach ($k in @{ Auth = 'None'; Idempotent = $true; Interactive = $false; SkipIfDepSkipped = $false }.GetEnumerator()) { if (-not $n.ContainsKey($k.Key)) { $n[$k.Key] = $k.Value } }; $n.Order = $plan.Count + 1; $plan.Add($n) }

    # ---- Gate: nothing moves forward unless both checks pass ----
    & $add @{ Id = 'COMPAT'; Title = 'Compatibility & readiness (incl. PIM)'; Kind = 'Main'; Interactive = $true; Email = $true; Invoke = { Invoke-T0StepCompat } }
    & $add @{ Id = 'SPO_COMPAT'; Title = 'SharePoint cross-tenant compatibility'; Kind = 'Process'; Deps = @('COMPAT'); Auth = 'Source'; Email = $true
        Prepare = { $c = $script:T0.Config
            if (-not $c.SpoCompatibilityGate) { return @{ Status = 'SKIPPED'; Detail = 'Gate disabled (SpoCompatibilityGate = false)' } }
            if ($script:T0.Live -and (-not (Get-Module -ListAvailable Microsoft.Online.SharePoint.PowerShell) -or -not (Get-Command powershell.exe -ErrorAction SilentlyContinue))) { return @{ Status = 'FAILED'; Detail = 'SharePoint Online module / Windows PowerShell missing - compatibility cannot be checked, T-0 stopped' } }
            $out = Join-Path $script:T0.Dirs.Compat "SPO-Compatibility_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
            Get-T0Spec -Key 'SpoCompat' -Scenario 'SPO_COMPAT' -Script (Join-Path $script:T0.Dirs.Engine 'T0-SpoCompatibility.ps1') -HostKind 'winps' -Tenant 'Source' -OutputFolder $script:T0.Dirs.Compat -Arguments @{ SourceAdminUrl = $c.SourceSpoAdminUrl; TargetHostUrl = $c.TargetCrossTenantHostUrl; OutputCsv = $out } -Outputs @{ Csv = $out } }
        Complete = { param($r) $csv = $script:T0.State.Nodes['SPO_COMPAT'].Outputs.Csv
            $row = if ($csv -and (Test-Path -LiteralPath $csv)) { Import-Csv -LiteralPath $csv | Select-Object -First 1 } else { $null }
            if ($row) { $r.Detail = "Compatibility: $($row.CompatibilityStatus) | Relationship: $($row.Relationship)" }
            if ($r.Status -eq 'SUCCESS') { Send-T0Alert -Title 'Compatible - T-0 work is starting' -Level 'SUCCESS' -Text 'SharePoint cross-tenant compatibility passed. Preflight and InProgress are starting now.' -Facts ([ordered]@{ Result = $r.Detail }) -Email -Attachments @($csv) }
            else { $r.Status = 'FAILED'; $r.Detail = "NOT compatible - T-0 stopped. $($r.Detail)" }
            $r } }

    # ---- Pre-cutover validation ----
    & $add @{ Id = 'PREFLIGHT'; Title = 'Preflight (source + target validation)'; Kind = 'Process'; Deps = @('SPO_COMPAT'); Auth = 'Target'; Email = $true
        Prepare = { $d = $script:T0.Dirs; $a = Get-T0CommonArgs; $a.UserCSVPath = $script:T0.Input.Primary; $a.BatchName = $script:CurrentBatch; $a.OutputFolder = $d.Preflight
            $a.TargetTenantId = $script:T0.Config.TargetTenantId; $a.TargetGraphClientId = $script:T0.Config.TargetGraphClientId; $a.MigrationEligibleGroup = $script:T0.Config.MigrationEligibleGroup
            if (-not $script:T0.Config.ChildScriptsSendTheirOwnEmails) { $a.NoEmail = $true }
            Get-T0Spec -Key 'Preflight' -Scenario 'PREFLIGHT' -Arguments $a -OutputFolder $d.Preflight }
        Complete = { param($r)
            $pf = Get-T0PreflightResults -PreflightDir $script:T0.Dirs.Preflight -InputFiles $script:T0.Input.Files
            if ($r.Status -in @('SUCCESS','WARN') -and -not $pf) { $r.Status = 'FAILED'; $r.Detail = 'Preflight finished but CombinedResults.csv was not found' }
            elseif ($pf) {
                $perm = foreach ($n in @('FullAccessPermissions.csv','SendAsPermissions.csv','SendOnBehalfPermissions.csv')) { $f = Join-Path $pf.Folder $n; if (Test-Path -LiteralPath $f) { '{0} {1}' -f ($n -replace 'Permissions.csv', ''), @(Import-Csv -LiteralPath $f).Count } }
                $r.Detail = "$(@($pf.Valid).Count) valid | $(@($pf.Candidates).Count) invalid / not found | delegations: $(@($perm) -join ', ')"; $r.Outputs = @{ Combined = $pf.CombinedFile } }
            Complete-T0ChildScript -LegacyKey 'Preflight' -Result $r } }
    & $add @{ Id = 'INPROGRESS'; Title = 'InProgress report (batch & integrity)'; Kind = 'Process'; Deps = @('SPO_COMPAT'); Auth = 'Target'
        Prepare = { $d = $script:T0.Dirs; $a = Get-T0CommonArgs; $a.InputFolder = $script:T0.Input.Folder; $a.OutputFolder = $d.InProgress; $a.Files = @($script:T0.Input.Files | ForEach-Object { [IO.Path]::GetFileName($_) })
            Get-T0Spec -Key 'InProgress' -Scenario 'INPROGRESS' -Arguments $a -OutputFolder $d.InProgress }
        Complete = { param($r) $rep = Get-ChildItem -LiteralPath $script:T0.Dirs.InProgress -Filter '*-EXO-1ST-*.csv' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($rep) { $r.Outputs = @{ Report = $rep.FullName }; $r.Detail = "Report: $($rep.Name)" } elseif ($r.Status -eq 'SUCCESS') { $r.Status = 'WARN'; $r.Detail = 'Finished but no *-EXO-1ST-*.csv report found (EXO cutover report will need it)' }
            Complete-T0ChildScript -LegacyKey 'InProgress' -Result $r } }

    # ---- Batch removals (invalid / not found) - BEFORE the cutover ----
    & $add @{ Id = 'REMOVAL_REVIEW'; Title = 'Removal review (invalid / not-found users)'; Kind = 'Main'; Interactive = $true; Deps = @('PREFLIGHT','INPROGRESS'); Invoke = { Invoke-T0RemovalReview } }
    foreach ($side in @('Source','Target')) {
        & $add @{ Id = "RCHECK_$($side.ToUpper())"; Title = "Removal re-check: $($side.ToLower()) tenant"; Kind = 'Process'; Deps = @('REMOVAL_REVIEW'); Auth = $side; Side = $side
            Prepare = { $def = $script:T0CurrentDef; $rv = $script:T0.State.Nodes['REMOVAL_REVIEW'].Outputs
                if (-not $rv.Check -or -not $rv.Count) { return @{ Status = 'SKIPPED'; Detail = 'Re-check not requested' } }
                $sd = $def.Side; $out = Join-Path $script:T0.Dirs.Removals "RemovalCheck-$sd.csv"
                $a = @{ Side = $sd; CandidatesCsv = $rv.File; OutputCsv = $out }
                if ($sd -eq 'Source') { $a.GroupMail = $script:T0.Config.MigrationEligibleGroup } else { $a.TenantId = $script:T0.Config.TargetTenantId; $a.ClientId = $script:T0.Config.TargetGraphClientId }
                Get-T0Spec -Key 'RemovalCheck' -Scenario 'RCHECK' -Script (Join-Path $script:T0.Dirs.Engine 'T0-RemovalCheck.ps1') -Arguments $a -OutputFolder $script:T0.Dirs.Removals -Tenant $sd -AuthModules 'ExchangeOnlineManagement\Connect-ExchangeOnline;Microsoft.Graph.Authentication\Connect-MgGraph' } }
    }
    & $add @{ Id = 'REMOVAL_VERDICT'; Title = 'Removal list confirmed'; Kind = 'Main'; Interactive = $true; Deps = @('REMOVAL_REVIEW'); SoftDeps = @('RCHECK_SOURCE','RCHECK_TARGET'); Invoke = { Invoke-T0RemovalVerdict } }
    & $add @{ Id = 'REMOVALS'; Title = 'Batch removals (EXO migration batch)'; Kind = 'Process'; Interactive = $true; Deps = @('REMOVAL_VERDICT'); Auth = 'Target'; Email = $true
        Prepare = { $v = $script:T0.State.Nodes['REMOVAL_VERDICT'].Outputs
            if (-not $v.Count) { return @{ Status = 'SKIPPED'; Detail = 'No users to remove' } }
            $rows = @(Import-Csv -LiteralPath $v.File)
            $rd = $script:T0.Dirs.Removals; $stamp = "$($script:CurrentBatch)_$(Get-Date -Format 'yyyyMMdd_HHmm')"
            Show-T0UserTable -Rows $rows -Title "USERS PROPOSED FOR REMOVAL - batch $($script:CurrentBatch) ($($rows.Count) user(s))"
            Send-T0Alert -Title "Operator action: choose and approve removal of up to $($rows.Count) user(s) from the batch" -Level 'ACTION' -Text "The console is waiting for the operator to choose which users are removed (Remove-MigrationUser) from batch $($script:CurrentBatch)."
            $pick = Select-T0RemovalUsers -Rows $rows
            $keepFile = Join-Path $rd "${stamp}_Removal-Kept-By-Operator.csv"
            if ($pick.Keep.Count) { @($pick.Keep) | Select-Object * -ExcludeProperty NowReasons | Export-Csv -LiteralPath $keepFile -NoTypeInformation -Encoding utf8 } else { Set-Content -LiteralPath $keepFile -Value '"T-UserPrincipalName"' -Encoding utf8 }
            if (-not $pick.Remove.Count) { return @{ Status = 'SKIPPED'; Detail = "Operator kept all $($rows.Count) user(s) in the batch - nothing removed"; Outputs = @{ Kept = $pick.Keep.Count; KeptFile = $keepFile } } }
            if ($pick.Keep.Count) { Show-T0UserTable -Rows $pick.Keep -Title "KEPT IN THE BATCH BY OPERATOR ($($pick.Keep.Count)) - these stay in the migration" }
            Show-T0UserTable -Rows $pick.Remove -Title "FINAL REMOVAL LIST - batch $($script:CurrentBatch) ($($pick.Remove.Count) of $($rows.Count) user(s))"
            if (-not (Confirm-Operation 'Have you verified the removal list and are you ready to proceed?')) { return @{ Status = 'DEFERRED'; Detail = 'Removal not confirmed yet' } }
            $selFile = Join-Path $rd "${stamp}_Removal-Selected.csv"
            @($pick.Remove) | Select-Object * -ExcludeProperty NowReasons | Export-Csv -LiteralPath $selFile -NoTypeInformation -Encoding utf8
            $out = Join-Path $rd "${stamp}_Removal-Results.csv"
            if ($script:T0.Live) { Set-TimelineActivityState 'T-0' 'Removals' 'RUNNING' }
            Get-T0Spec -Key 'BatchRemoval' -Scenario 'REMOVALS' -Script (Join-Path $script:T0.Dirs.Engine 'T0-BatchRemoval.ps1') -Arguments @{ BatchName = $script:CurrentBatch; ListCsv = $selFile; OutputCsv = $out } -OutputFolder $rd -AuthModules 'ExchangeOnlineManagement\Connect-ExchangeOnline' -Outputs @{ Csv = $out; Selected = $pick.Remove.Count; Kept = $pick.Keep.Count; KeptFile = $keepFile } }
        Complete = { param($r) $o = $script:T0.State.Nodes['REMOVALS'].Outputs
            if ($r.Status -in @('SUCCESS','WARN') -and $o.Selected) { $r.Detail = "$($r.Detail) | $($o.Selected) selected for removal, $([int]$o.Kept) kept by operator" }
            if ($script:T0.Live) { Set-TimelineActivityState 'T-0' 'Removals' $(if ($r.Status -in @('SUCCESS','WARN')) { 'SUCCESS' } else { 'UNKNOWN' }) }; $r } }

    # ---- Cutover ----
    & $add @{ Id = 'CUTOVER'; Title = 'EXO cutover (submit once + monitor to 100%)'; Kind = 'Process'; Interactive = $true; Deps = @('REMOVALS'); Auth = 'Target'; Email = $true
        Prepare = { Get-T0CutoverSpec }; Tick = { param($s) Update-T0CutoverTick $s }; Complete = { param($r) Complete-T0Cutover $r } }
    & $add @{ Id = 'CUTOVER_FAILED'; Title = 'Cutover failed users (review + remove)'; Kind = 'Process'; Interactive = $true; Deps = @('CUTOVER'); Auth = 'Target'; Email = $true
        Prepare = { $rows = @(Get-T0CutoverFailedUsers)
            if (-not $rows.Count) { return @{ Status = 'SKIPPED'; Detail = 'No failed users - every user in the cutover completed' } }
            $all = @(Import-Csv -LiteralPath (Join-Path $script:T0.Dirs.Reports 'Cutover_FinalUsers.csv')); $done = @($all | Where-Object Status -eq 'Completed').Count
            $rd = $script:T0.Dirs.Removals; $stamp = "$($script:CurrentBatch)_$(Get-Date -Format 'yyyyMMdd_HHmm')"
            $list = Join-Path $rd "${stamp}_Cutover-FailedUsers.csv"; $rows | Export-Csv -LiteralPath $list -NoTypeInformation -Encoding utf8
            Write-Host ''; Write-Host "  $($rows.Count) of $($all.Count) user(s) did NOT complete in the EXO cutover. Status + error are shown under Reason(s)." -ForegroundColor Yellow
            Show-T0UserTable -Rows $rows -Title "USERS FAILED DURING THE EXO CUTOVER ($($rows.Count))"
            $f = [ordered]@{ 'Completed' = "$done / $($all.Count)" }; foreach ($x in @($rows | Select-Object -First 12)) { $f[[string]$x.TargetPrimarySmtp] = "$($x.SourceReasons) - $($x.TargetReasons)" }
            Send-T0Alert -Title "Operator action: $($rows.Count) user(s) failed in the EXO cutover" -Level 'ACTION' -Text "Approve removal of the failed user(s) from batch $($script:CurrentBatch). The final valid user list becomes $done." -Facts $f -Email -Attachments @($list)
            if (-not (Confirm-Operation "Remove these $($rows.Count) failed user(s) from batch $($script:CurrentBatch)? The final valid user list becomes $done.")) { return @{ Status = 'DEFERRED'; Detail = "$($rows.Count) failed user(s) not removed yet - investigate, then resume T-0" } }
            $out = Join-Path $rd "${stamp}_Cutover-FailedUser-Removals.csv"
            Get-T0Spec -Key 'BatchRemoval' -Scenario 'REMOVALS' -Script (Join-Path $script:T0.Dirs.Engine 'T0-BatchRemoval.ps1') -Arguments @{ BatchName = $script:CurrentBatch; ListCsv = $list; OutputCsv = $out } -OutputFolder $rd -AuthModules 'ExchangeOnlineManagement\Connect-ExchangeOnline' -Outputs @{ Csv = $out; Failed = $rows.Count; Final = $done } }
        Complete = { param($r) $o = $script:T0.State.Nodes['CUTOVER_FAILED'].Outputs
            if ($r.Status -in @('SUCCESS','WARN')) { $r.Detail = "$($o.Failed) failed user(s) removed from the batch | final valid users: $($o.Final)" }
            $r } }
    & $add @{ Id = 'CUTOVER_HOLD'; Title = 'Go-ahead after cutover failures'; Kind = 'Main'; Interactive = $true; Deps = @('CUTOVER_FAILED'); SkipIfDepSkipped = $true
        Invoke = { $o = $script:T0.State.Nodes['CUTOVER_FAILED'].Outputs; $line = Get-T0UserCountLine -Final ([int]$o.Final)
            Write-Host ''; Write-Host '  T-0 IS PAUSED AFTER CUTOVER FAILURES' -ForegroundColor Yellow; Write-Host "  $line" -ForegroundColor Yellow
            Write-Host '  Post-cutover steps (mapping files, delegations, group removal, forwarding, OneDrive) wait for your go-ahead.' -ForegroundColor DarkGray
            Send-T0Alert -Title 'T-0 paused after cutover failures' -Level 'ACTION' -Text 'Failed users were removed from the batch. Post-cutover steps wait for the operator to continue.' -Facts ([ordered]@{ Users = $line })
            if (-not (Confirm-Operation "Investigation done - run the post-cutover steps now for the final $($o.Final) valid user(s)?")) { return @{ Status = 'DEFERRED'; Detail = "Paused by operator - resume T-0 to continue with $($o.Final) users" } }
            @{ Status = 'SUCCESS'; Detail = "Go-ahead given | $line" } } }
    & $add @{ Id = 'EXO_REPORTS'; Title = 'EXO cutover report (auto at 100%)'; Kind = 'Process'; Deps = @('CUTOVER_FAILED','INPROGRESS'); Auth = 'Target'; Email = $true
        Prepare = { $d = $script:T0.Dirs; $rep = $script:T0.State.Nodes['INPROGRESS'].Outputs.Report
            if (-not $rep -or -not (Test-Path -LiteralPath $rep)) { return @{ Status = 'FAILED'; Detail = 'InProgress report (*-EXO-1ST-*.csv) not found - it is the input of the cutover report' } }
            $a = Get-T0CommonArgs; $a.InputFolder = $d.InProgress; $a.OutputFolder = $d.Reports; $a.Files = @([IO.Path]::GetFileName($rep))
            Get-T0Spec -Key 'ExoReport' -Scenario 'EXO_REPORTS' -Arguments $a -OutputFolder $d.Reports } }

    # ---- AFTER cutover: final valid users -> every mapping file -> post-cutover work ----
    & $add @{ Id = 'MAPPINGS'; Title = 'Final valid users + mapping files (post-cutover)'; Kind = 'Runspace'; Deps = @('CUTOVER','CUTOVER_HOLD'); Script = $script:T0RunspaceMappings }
    & $add @{ Id = 'DELEGATIONS'; Title = 'Delegations (auto, from Preflight exports)'; Kind = 'Process'; Deps = @('MAPPINGS'); Auth = 'Target'; Email = $true
        Prepare = { $m = $script:T0.State.Nodes['MAPPINGS'].Outputs
            if (-not $m.Delegations) { return @{ Status = 'SKIPPED'; Detail = "No delegations to apply$(if ($m.Unmapped) { " ($($m.Unmapped) unmapped - see *Delegations-Unmapped.csv)" })" } }
            $f = $m.DelegationFiles; $out = Join-Path $script:T0.Dirs.Delegations "$($script:CurrentBatch)_$(Get-Date -Format 'yyyyMMdd_HHmm')_Delegations-Results.csv"
            $a = @{ OutputCsv = $out; AutoMapping = [bool]$script:T0.Config.DelegationAutoMapping }
            if ($f.FullAccess) { $a.FullAccessCsv = $f.FullAccess }; if ($f.SendAs) { $a.SendAsCsv = $f.SendAs }; if ($f.SendOnBehalf) { $a.SendOnBehalfCsv = $f.SendOnBehalf }
            Get-T0Spec -Key 'Delegations' -Scenario 'DELEGATIONS' -Script (Join-Path $script:T0.Dirs.Engine 'T0-Delegations.ps1') -Arguments $a -OutputFolder $script:T0.Dirs.Delegations -AuthModules 'ExchangeOnlineManagement\Connect-ExchangeOnline' -Hidden -Outputs @{ Csv = $out } } }
    & $add @{ Id = 'GROUP_REMOVALS'; Title = 'Group removals (target security group)'; Kind = 'Process'; Interactive = $true; Deps = @('MAPPINGS'); Auth = 'Target'
        Prepare = { $grp = [string]$script:T0.Config.GroupRemoval.Group; $file = $script:T0.State.Nodes['MAPPINGS'].Outputs.Files.GroupRemoval
            if (-not $grp) { return @{ Status = 'SKIPPED'; Detail = 'No group set (T0-Config.json > GroupRemoval.Group)' } }
            $n = @(Import-Csv -LiteralPath $file).Count
            if (-not (Confirm-Operation "Remove $n migrated (final valid) user(s) from group '$grp' (file: $([IO.Path]::GetFileName($file)))?")) { return @{ Status = 'DEFERRED'; Detail = 'Group removal not confirmed yet' } }
            $out = Join-Path $script:T0.Dirs.Removals "$($script:CurrentBatch)_$(Get-Date -Format 'yyyyMMdd_HHmm')_GroupRemovalResults.csv"
            Get-T0Spec -Key 'GroupRemoval' -Scenario 'GROUP_REMOVALS' -Script (Join-Path $script:T0.Dirs.Engine 'T0-GroupRemoval.ps1') -Arguments @{ Group = $grp; ListCsv = $file; OutputCsv = $out; TenantId = $script:T0.Config.TargetTenantId; ClientId = $script:T0.Config.TargetGraphClientId } -OutputFolder $script:T0.Dirs.Removals -AuthModules 'Microsoft.Graph.Authentication\Connect-MgGraph' } }
    & $add @{ Id = 'POSTFWD'; Title = 'Post-forwarding check (source tenant)'; Kind = 'Process'; Deps = @('MAPPINGS'); Auth = 'Source'; Email = $true
        Prepare = { $d = $script:T0.Dirs; $in = $script:T0.State.Nodes['MAPPINGS'].Outputs.Files.PostForward
            if (-not $in -or -not (Test-Path -LiteralPath $in)) { return @{ Status = 'FAILED'; Detail = 'Post-Forwarding mapping file not found' } }
            $a = @{ BatchName = $script:CurrentBatch; InputFile = $in; OutputRoot = $d.PostFwd; NoPause = $true }
            if ($script:T0.Identity.SourceUpn) { $a.AdminUPN = $script:T0.Identity.SourceUpn }
            Get-T0Spec -Key 'PostFwd' -Scenario 'POSTFWD' -Arguments $a -OutputFolder $d.PostFwd -Tenant 'Source' -AuthModules 'ExchangeOnlineManagement\Connect-ExchangeOnline' }
        Complete = { param($r) $f = Get-T0LatestFile -Folder $script:T0.Dirs.PostFwd -Suffix "$($script:CurrentBatch).csv" -Recurse
            if ($f) { $rows = @(Import-Csv -LiteralPath $f); $bad = @($rows | Where-Object { $_.ValidForwarding -ne 'Yes' })
                $r.Outputs = @{ Csv = $f; Bad = $bad.Count }; $r.Detail = "$($rows.Count - $bad.Count)/$($rows.Count) forwarding to target"
                if ($bad.Count -and $r.Status -eq 'SUCCESS') { $r.Status = 'WARN'; $r.Detail += " | $($bad.Count) NOT forwarding - see $([IO.Path]::GetFileName($f))" } }
            $r } }
    & $add @{ Id = 'ODB_PROVISION'; Title = 'ODB provisioning check'; Kind = 'Process'; Deps = @('MAPPINGS'); Auth = 'Target'
        Prepare = { $d = $script:T0.Dirs; $in = $script:T0.State.Nodes['MAPPINGS'].Outputs.Files.Provisioning
            if (-not $in -or -not (Test-Path -LiteralPath $in)) { return @{ Status = 'FAILED'; Detail = 'Provisioning-Check.csv not found' } }
            if ($script:T0.Live -and (-not (Get-Module -ListAvailable Microsoft.Online.SharePoint.PowerShell) -or -not (Get-Command powershell.exe -ErrorAction SilentlyContinue))) { return @{ Status = 'SKIPPED'; Detail = 'SharePoint Online module / Windows PowerShell not available - ODB steps skipped' } }
            $out = Join-Path $d.Odb "$($script:CurrentBatch)_$(Get-Date -Format 'yyyyMMdd')_OneDriveProvisioningResults.csv"
            Get-T0Spec -Key 'OdbProvision' -Scenario 'ODB_PROVISION' -HostKind 'winps' -OutputFolder $d.Odb -Arguments @{ CsvPath = $in; ExportPath = $out; Tenant = $script:T0.Config.OdbTargetTenantPrefix; RequestProvisioning = [bool]$script:T0.Config.OdbRequestProvisioning } -Outputs @{ Csv = $out } } }
    & $add @{ Id = 'ODB_MAPPINGS'; Title = 'ODB mapping files (1st/3rd party, migrate+mon)'; Kind = 'Runspace'; Deps = @('ODB_PROVISION'); SkipIfDepSkipped = $true; Script = $script:T0RunspaceOdbMappings }
    & $add @{ Id = 'ODB_RELEASE'; Title = 'ODB release (EXO 1st party complete)'; Kind = 'Main'; Deps = @('ODB_MAPPINGS'); SkipIfDepSkipped = $true
        Invoke = { $o = $script:T0.State.Nodes['ODB_MAPPINGS'].Outputs
            Send-T0Alert -Title 'EXO cutover complete - OneDrive migration can start' -Level 'SUCCESS' -Text 'Runbook rule: ODFB starts only after EXO 1st party is completed. Mapping files are ready.' -Facts ([ordered]@{ '1st party (not provisioned)' = $o.FirstParty; '3rd party (provisioned)' = $o.ThirdParty; 'Mapping issues' = $o.Issues }) -Email -Attachments @($o.Files.Values)
            @{ Status = 'SUCCESS'; Detail = "Released: 1st party $($o.FirstParty) | 3rd party $($o.ThirdParty)" } } }
    & $add @{ Id = 'ODB_MIGRATE'; Title = 'ODB 1st-party move (ODBMigrate)'; Kind = 'Process'; Interactive = $true; Deps = @('ODB_RELEASE'); SkipIfDepSkipped = $true; Auth = 'Source'; Idempotent = $false; Email = $true
        Prepare = { $o = $script:T0.State.Nodes['ODB_MAPPINGS'].Outputs
            if (-not $o.FirstParty) { return @{ Status = 'SKIPPED'; Detail = 'No 1st-party OneDrive users' } }
            if (-not (Confirm-Operation "Start the 1st-party OneDrive move for $($o.FirstParty) user(s) now (Start-SPOCrossTenantUserContentMove)?")) { return @{ Status = 'DEFERRED'; Detail = 'OneDrive move not started yet' } }
            $c = $script:T0.Config
            $a = @{ CsvPath = $o.Files.FirstPartyMigrate; NoExplorer = $true; SourceTenantAdminURL = $c.SourceSpoAdminUrl; TargetTenantAdminURL = $c.TargetSpoAdminUrl; SourceCrossTenantHostUrl = $c.SourceCrossTenantHostUrl; TargetCrossTenantHostUrl = $c.TargetCrossTenantHostUrl }
            if ($script:T0.Identity.SourceUpn) { $a.SourceAdminUPN = $script:T0.Identity.SourceUpn }; $a.TargetAdminUPN = $script:T0.Identity.TargetUpn
            Get-T0Spec -Key 'OdbMigrate' -Scenario 'ODB_MIGRATE' -HostKind 'winps' -Arguments $a -OutputFolder $script:T0.Dirs.Odb -Tenant 'Source' } }
    & $add @{ Id = 'ODB_MONITOR'; Title = 'ODB move monitor (ODFB monitor)'; Kind = 'Process'; Deps = @('ODB_MIGRATE'); SkipIfDepSkipped = $true; Auth = 'Source'
        Prepare = { $o = $script:T0.State.Nodes['ODB_MAPPINGS'].Outputs; $c = $script:T0.Config
            Get-T0Spec -Key 'OdbMonitor' -Scenario 'ODB_MONITOR' -HostKind 'winps' -Arguments @{ InputFile = $o.Files.FirstPartyMonitor; BatchName = $script:CurrentBatch; EmailMode = $c.OdbMonitorEmailMode; SourceTenantAdminUrl = $c.SourceSpoAdminUrl; PartnerCrossTenantHostUrl = ($c.TargetCrossTenantHostUrl).TrimEnd('/') } -OutputFolder $script:T0.Dirs.Odb -Tenant 'Source' } }
    & $add @{ Id = 'ODB_REPORT'; Title = 'ODB report (odbcutover)'; Kind = 'Process'; Deps = @('ODB_MONITOR'); SkipIfDepSkipped = $true; Auth = 'Target'
        Prepare = { $c = $script:T0.Config; $out = Join-Path $script:T0.Dirs.Odb 'Report'
            Get-T0Spec -Key 'OdbReport' -Scenario 'ODB_REPORT' -HostKind 'winps' -Arguments @{ InputFolder = $script:T0.Input.Folder; OutputFolder = $out; Files = @($script:T0.Input.Files | ForEach-Object { [IO.Path]::GetFileName($_) }); SourceTenantAdminUrl = $c.SourceSpoAdminUrl; TargetTenantAdminUrl = $c.TargetSpoAdminUrl; PartnerCrossTenantHostUrl = ($c.TargetCrossTenantHostUrl).TrimEnd('/') } -OutputFolder $out } }
    $all = @($plan | ForEach-Object { $_.Id })
    & $add @{ Id = 'SUMMARY'; Title = 'Completion notification (Teams + email)'; Kind = 'Main'; SoftDeps = $all; Invoke = { Send-T0Summary } }
    & $add @{ Id = 'RUNBOOK'; Title = 'T-0 runbook update (Excel + CSV)'; Kind = 'Main'; SoftDeps = @('SUMMARY'); Invoke = { Update-T0Runbook -Send } }
    return $plan
}


function Complete-T0ChildScript {
    param([string]$LegacyKey,$Result)
    if ($script:T0.Live -and $LegacyKey) { Set-TimelineActivityState 'T-0' $LegacyKey $(if ($Result.Status -in @('SUCCESS','WARN')) { 'SUCCESS' } else { 'UNKNOWN' }) }
    return $Result
}

function Get-T0CutoverSpec {
    $d = $script:T0.Dirs
    $legacy = if ($script:T0.Live) { Get-TimelineState 'T-0' } else { @{ Completed = @{} } }
    $monitorOnly = $script:T0.Live -and $legacy.Completed.ContainsKey('CutoverSubmission')
    $minutes = if ('CutoverMonitorMinutes' -in $script:T0BoundParams) { $CutoverMonitorMinutes } else { [int]$script:T0.Config.CutoverMonitorMinutes }
    $a = @{ BatchName = $script:CurrentBatch; PollSeconds = $CutoverPollSeconds; MonitorMinutes = $minutes; EmailIntervalMinutes = $CutoverEmailIntervalMinutes; OutDir = $d.Reports }
    $spec = { param($submit) $a.Submit = $submit
        if (-not $script:T0.Live) { return @{ Host = 'pwsh'; Script = (Join-Path $d.Engine 'T0-SimulationWorker.ps1'); Arguments = @{ Scenario = 'CUTOVER'; OutDir = $d.Reports; InputCsv = [string]$script:T0.Input.Primary; ListCsv = [string](Get-T0LatestFile -Folder $d.Removals -Suffix '_Removal-Results.csv') }; OutputFolder = $d.Reports; Tenant = 'Target'; Outputs = @{ Mode = 'Submit' } } }
        @{ Host = 'pwsh'; Script = (Join-Path $d.Engine 'T0-Cutover.ps1'); Arguments = $a; OutputFolder = $d.Reports; Tenant = 'Target'; AuthModules = 'ExchangeOnlineManagement\Connect-ExchangeOnline'; Outputs = @{ Mode = $(if ($submit) { 'Submit' } else { 'MonitorOnly' }) } } }
    if ($monitorOnly) {
        Write-Host "A cutover submission is already recorded ($($legacy.Completed['CutoverSubmission'])). This run MONITORS only - Complete-MigrationBatch will NOT be sent again." -ForegroundColor Yellow
        return (& $spec $false)
    }
    Send-T0Alert -Title 'Operator action: approve EXO cutover' -Level 'ACTION' -Text 'Removals are done. The main console is waiting for the COMPLETE confirmation.'
    if (-not (Confirm-Operation 'Removals are done. Would you like to COMPLETE EXO CUTOVER?')) { return @{ Status = 'DEFERRED'; Detail = 'Cutover postponed by operator' } }
    $entered = (Read-Host 'Re-enter the exact migration batch name for Complete-MigrationBatch').Trim()
    if ($entered -cne $script:CurrentBatch) { return @{ Status = 'DEFERRED'; Detail = "Batch name mismatch ('$entered'); nothing submitted" } }
    if ((Read-Host "This will finalize migration batch '$entered'. Type COMPLETE to proceed") -cne 'COMPLETE') { return @{ Status = 'DEFERRED'; Detail = 'COMPLETE not typed; nothing submitted' } }
    if ($script:T0.Live) { Set-TimelineActivityState -Timeline 'T-0' -Activity 'CutoverSubmission' -Status 'SUBMISSION_UNCERTAIN' }
    return (& $spec $true)
}

function Update-T0CutoverTick {
    param($Status)
    if (-not $Status) { return }
    if ($script:T0.Live -and $Status.Submitted) {
        $legacy = Get-TimelineState 'T-0'
        if ($legacy.Completed['CutoverSubmission'] -ne 'SUBMITTED') { Set-TimelineActivityState -Timeline 'T-0' -Activity 'CutoverSubmission' -Status 'SUBMITTED' }
    }
}

function Remove-T0LegacyKey {
    param([string]$Key)
    $state = Get-TimelineState -Timeline 'T-0'
    if ($state.Completed.ContainsKey($Key)) {
        $state.Completed.Remove($Key); $state.Updated = (Get-Date).ToString('o')
        $path = Get-TimelineStatePath -Timeline 'T-0'; $tmp = "$path.tmp"
        $state | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $tmp -Encoding UTF8; Move-Item -LiteralPath $tmp -Destination $path -Force
        Write-Log "Legacy T-0 key '$Key' cleared." 'WARN'
    }
}

function Complete-T0Cutover {
    param($Result)
    $s = Read-T0Json (Join-Path $script:T0.Dirs.Status 'CUTOVER.status.json')
    if ($script:T0.Live) {
        if ($s -and $s.SubmitRequested -and -not $s.SubmitAttempted) { Remove-T0LegacyKey 'CutoverSubmission' }
        elseif ($s -and $s.Submitted) { Set-TimelineActivityState 'T-0' 'CutoverSubmission' 'SUBMITTED' }
        switch ($Result.ExitCode) { 0 { Set-TimelineActivityState 'T-0' 'Cutover' 'SUCCESS' } 2 { Set-TimelineActivityState 'T-0' 'Cutover' 'COMPLETED_WITH_ERRORS' } 4 { Set-TimelineActivityState 'T-0' 'Cutover' 'IN_PROGRESS' } }
    }
    if ($s) { $Result.Outputs = @{ Percent = $s.Percent; Completed = $s.Completed; Total = $s.Total; Failed = $s.Failed; Pending = $s.Pending; BatchStatus = $s.BatchStatus } }
    if ($Result.ExitCode -eq 2) {
        $fu = Join-Path $script:T0.Dirs.Reports 'Cutover_FinalUsers.csv'
        $cu = if (Test-Path -LiteralPath $fu) { @(Import-Csv -LiteralPath $fu) } else { @() }
        $ok = @($cu | Where-Object Status -eq 'Completed').Count; $bad = $cu.Count - $ok
        if ($ok -gt 0 -and $bad -gt 0) {
            $Result.Status = 'WARN'; $Result.Detail = "$ok/$($cu.Count) completed | $bad user(s) FAILED - review and removal is the next step"
            $Result.Outputs.FailedUsers = $bad; return $Result
        }
    }
    if ($Result.ExitCode -eq 4) { $Result.Status = 'FAILED'; $Result.Detail = "Monitor window elapsed - $($Result.Detail). Resume T-0 to continue monitoring (no resubmission)." }
    if ($Result.Status -notin @('SUCCESS','WARN')) { $Result.Detail = "$($Result.Detail) | EXO cutover report ON HOLD" }
    return $Result
}

function Send-T0Summary {
    $nodes = $script:T0.State.Nodes
    $facts = [ordered]@{}
    foreach ($n in $script:T0.Plan) { if ($n.Id -in @('SUMMARY','RUNBOOK')) { continue }; $s = $nodes[$n.Id]; $facts[$n.Title] = '{0}{1}' -f $s.Status, $(if ($s.Detail) { " - $($s.Detail)" } else { '' }) }
    $bad = @($script:T0.Plan | Where-Object { $nodes[$_.Id].Status -in @('FAILED','UNKNOWN','BLOCKED') -and $_.Id -notin @('SUMMARY','RUNBOOK') })
    $text = if ($bad.Count) { "Cutover tasks finished with $($bad.Count) item(s) needing attention: $(@($bad.Title) -join ', ')." } else { 'All T-0 cutover tasks completed.' }
    if ($script:T0.Config.PimReminderAtEnd) { $text += ' Reminder: deactivate the PIM roles activated for this window.' }
    $csv = Export-T0RunSummary
    $attach = @($csv) + @(Get-ChildItem -LiteralPath $script:T0.Dirs.Reports -Filter 'MigrationBatch_Status_Latest.csv' -File -ErrorAction SilentlyContinue | Select-Object -ExpandProperty FullName) +
        @(Get-ChildItem -LiteralPath $script:T0.Dirs.Removals -Filter '*_Removal-Results.csv' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName)
    Send-T0Alert -Title 'T-0 cutover summary' -Level $(if ($bad.Count) { 'ERROR' } else { 'SUCCESS' }) -Text $text -Facts $facts -Email -Subject "M365 Migration | $($script:CurrentBatch) | T-0 summary" -Attachments $attach
    return @{ Status = 'SUCCESS'; Detail = "Summary posted ($($bad.Count) attention item(s))" }
}
#endregion

#region ---- Checkpoint state (resume-safe) ----
$script:T0DoneStates = @('SUCCESS','WARN')
$script:T0TerminalStates = @('SUCCESS','WARN','FAILED','SKIPPED','BLOCKED','UNKNOWN')

function Test-T0Done([string]$Activity) {
    $state = Get-TimelineState -Timeline 'T-0'
    return ($state.Completed.ContainsKey($Activity) -and $state.Completed[$Activity] -eq 'SUCCESS')
}

function New-T0NodeState { return @{ Status = 'PENDING'; Attempts = 0; Started = $null; Finished = $null; Detail = ''; Outputs = @{}; Pid = $null; ProcStart = $null; ExitCode = $null; Screenshot = $null } }

function Save-T0State {
    $s = $script:T0.State
    $s.Updated = (Get-Date).ToString('o')
    $tmp = "$($script:T0.StatePath).tmp"
    $s | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $tmp -Encoding utf8
    Move-Item -LiteralPath $tmp -Destination $script:T0.StatePath -Force
}

function Read-T0StateFile {
    $path = $script:T0.StatePath
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    try { $s = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -AsHashtable -ErrorAction Stop }
    catch { throw "Cannot trust T-0 checkpoint '$path': $($_.Exception.Message). Inspect it manually; live operations are never re-run automatically." }
    if (-not $s.ContainsKey('Nodes') -or $s.Batch -cne $script:CurrentBatch -or $s.Mass -ne $script:MassTag -or $s.Region -ne $script:RegionTag) {
        throw "T-0 checkpoint '$path' belongs to a different batch/MASS/region. Use the matching workspace."
    }
    return $s
}

function Set-T0Node {
    param([string]$Id,[string]$Status,[string]$Detail,$Outputs)
    $n = $script:T0.State.Nodes[$Id]
    if ($Status) { $n.Status = $Status }
    if ($PSBoundParameters.ContainsKey('Detail')) { $n.Detail = $Detail }
    if ($Outputs -is [System.Collections.IDictionary]) { if (-not ($n.Outputs -is [System.Collections.IDictionary])) { $n.Outputs = @{} }; foreach ($k in $Outputs.Keys) { $n.Outputs[$k] = $Outputs[$k] } }
    Save-T0State
}

function Initialize-T0State {
    param([switch]$Quiet)
    $script:T0.Plan = Get-T0Plan
    $existing = Read-T0StateFile
    $live = $script:T0.Live
    if ($existing -and -not $live -and -not $Quiet) {
        $touched = @($existing.Nodes.Values | Where-Object { $_.Status -ne 'PENDING' }).Count
        if ($touched) {
            Write-Host "`nA simulation checkpoint exists (started $($existing.Started))." -ForegroundColor Yellow
            if ((Read-Choice -Prompt '1. Resume it   2. Start a fresh simulation' -Allowed @('1','2')) -eq '2') {
                $archive = "$($script:T0.StatePath).archive.$(Get-Date -Format 'yyyyMMdd_HHmmss').json"
                Move-Item -LiteralPath $script:T0.StatePath -Destination $archive -Force
                Write-Log "Previous simulation checkpoint archived: $archive" 'WARN'
                $existing = $null
            }
        }
    }
    if (-not $existing) {
        $existing = @{ Schema = 2; Batch = $script:CurrentBatch; Mass = $script:MassTag; Region = $script:RegionTag; Mode = $(if ($live) { 'LIVE' } else { 'SIMULATION' })
            Started = (Get-Date).ToString('o'); Updated = (Get-Date).ToString('o'); CommencementSent = $false; Commencement = $null; Nodes = @{} }
    }
    $script:T0.State = $existing
    foreach ($n in $script:T0.Plan) { if (-not $existing.Nodes.ContainsKey($n.Id)) { $existing.Nodes[$n.Id] = New-T0NodeState } }
    if ($Quiet) { return $true }

    # Production idempotency state from earlier versions / earlier runs is authoritative.
    if ($live) {
        $legacy = Get-TimelineState 'T-0'
        foreach ($pair in @(@('Preflight','PREFLIGHT'), @('InProgress','INPROGRESS'), @('Removals','REMOVALS'), @('Cutover','CUTOVER'))) {
            $v = $legacy.Completed[$pair[0]]; $node = $existing.Nodes[$pair[1]]
            if ($v -eq 'SUCCESS' -and $node.Status -notin $script:T0DoneStates) { $node.Status = 'SUCCESS'; $node.Detail = 'Completed in an earlier run (production state)' }
            elseif ($pair[0] -eq 'Removals' -and $v -in @('RUNNING','UNKNOWN') -and $node.Status -notin $script:T0DoneStates) { $node.Status = 'UNKNOWN'; $node.Detail = 'Removals outcome uncertain from an earlier run - verify, then use Verify' }
        }
    }
    # Reconcile steps that were running when the previous session stopped.
    foreach ($def in $script:T0.Plan) {
        $node = $existing.Nodes[$def.Id]
        if ($node.Status -ne 'RUNNING') { continue }
        $resultFile = Join-Path $script:T0.Dirs.Status "$($def.Id).result.json"
        if ($def.Kind -eq 'Process' -and (Test-Path -LiteralPath $resultFile)) { $node.Detail = 'Finished while the orchestrator was closed - collecting result'; continue }
        $alive = $false
        if ($def.Kind -eq 'Process' -and $node.Pid) {
            $p = Get-Process -Id $node.Pid -ErrorAction SilentlyContinue
            if ($p) { try { $alive = ($p.StartTime.ToString('s') -eq ([datetime]$node.ProcStart).ToString('s')) } catch { $alive = $false } }
        }
        if ($alive) { $node.Detail = "Still running in its window (PID $($node.Pid)) - re-attached"; continue }
        if ($def.Idempotent) { $node.Status = 'PENDING'; $node.Detail = 'Interrupted earlier - will run again (safe to repeat)' }
        else { $node.Status = 'UNKNOWN'; $node.Detail = 'Interrupted while running - verify the outcome, then use Verify' }
    }
    foreach ($node in $existing.Nodes.Values) { if ($node.Status -in @('BLOCKED','DEFERRED')) { $node.Status = 'PENDING' } }
    $failed = @($script:T0.Plan | Where-Object { $existing.Nodes[$_.Id].Status -eq 'FAILED' })
    if ($failed.Count) {
        Write-Host "`nFailed steps from the previous run:" -ForegroundColor Yellow
        foreach ($f in $failed) { Write-Host ("  - {0}: {1}" -f $f.Title, $existing.Nodes[$f.Id].Detail) -ForegroundColor Yellow }
        if (Confirm-Operation 'Retry these steps now? (cutover never re-submits; it resumes monitoring)') { foreach ($f in $failed) { $existing.Nodes[$f.Id].Status = 'PENDING' } }
    }
    # Any re-opened step means the closing summary and runbook must be produced again at the end.
    if (@($script:T0.Plan | Where-Object { $_.Id -notin @('SUMMARY','RUNBOOK') -and $existing.Nodes[$_.Id].Status -eq 'PENDING' }).Count) {
        foreach ($id in @('SUMMARY','RUNBOOK')) { if ($existing.Nodes[$id].Status -ne 'PENDING') { $existing.Nodes[$id].Status = 'PENDING'; $existing.Nodes[$id].Detail = 'Will refresh after the remaining steps' } }
    }
    $unknown = @($script:T0.Plan | Where-Object { $existing.Nodes[$_.Id].Status -eq 'UNKNOWN' })
    foreach ($u in $unknown) { Write-Host "  VERIFY: $($u.Title) - $($existing.Nodes[$u.Id].Detail)" -ForegroundColor Magenta }
    Save-T0State
    return $true
}
#endregion

#region ---- Display ----
function Get-T0Tag {
    param([string]$Status)
    switch ($Status) {
        'SUCCESS' { @{ T = '[ DONE ]'; C = 'Green' } } 'WARN' { @{ T = '[DONE !]'; C = 'Yellow' } } 'RUNNING' { @{ T = '[ RUN  ]'; C = 'Cyan' } }
        'FAILED' { @{ T = '[ FAIL ]'; C = 'Red' } } 'UNKNOWN' { @{ T = '[VERIFY]'; C = 'Magenta' } } 'SKIPPED' { @{ T = '[ SKIP ]'; C = 'DarkGray' } }
        'BLOCKED' { @{ T = '[BLOCKD]'; C = 'DarkYellow' } } 'DEFERRED' { @{ T = '[ HOLD ]'; C = 'Yellow' } } default { @{ T = '[ WAIT ]'; C = 'DarkGray' } }
    }
}

function Format-T0Duration {
    param($Node)
    if (-not $Node.Started) { return '' }
    $end = if ($Node.Finished) { [datetime]$Node.Finished } else { Get-Date }
    $span = $end - [datetime]$Node.Started
    if ($span.TotalHours -ge 1) { return '{0:hh\:mm\:ss}' -f $span }
    return '{0:mm\:ss}' -f $span
}

function Show-T0PlanOverview {
    $g = $script:T0.Config.AuthStaggerSeconds
    Write-Host ''
    Write-Host '  HOW T-0 RUNS  (steps on the same line run in parallel; every file is picked automatically)' -ForegroundColor Cyan
    Write-Host '  1  Compatibility & readiness (PIM) -> SharePoint cross-tenant compatibility  (NOT compatible = T-0 stops)'
    Write-Host "  2  Preflight  ||  InProgress ....................................... two windows, sign-ins ${g}s apart"
    Write-Host '  3  Batch removals: invalid / not-found users shown here -> optional source || target re-check'
    Write-Host '     -> you confirm -> removed from the EXO migration batch'
    Write-Host '     (you choose: remove all, choose users to keep, or choose users to remove)'
    Write-Host '  4  EXO cutover: submit once, monitor to 100% (pending users + actions to Teams/Outlook)'
    Write-Host '     users that FAIL in the cutover: shown -> you approve removal -> T-0 pauses until you continue'
    Write-Host '  5  At 100%: FINAL valid users (completed in the cutover) -> every mapping file is built from them'
    Write-Host '     EXO cutover report || delegations (auto, background) || group removals || post-forwarding'
    Write-Host '     || ODB provisioning -> ODB mapping -> ODB release -> ODB move -> monitor -> report'
    Write-Host '  6  Summary to Teams + Outlook -> your runbook filled (Cutover Tasks, screenshots embedded) + CSV'
    Write-Host '  Teams: every step, sign-in and MFA number; ACTION REQUIRED when you are needed; HIGH PRIORITY on any error.' -ForegroundColor DarkGray
}

function Show-T0Board {
    $s = $script:T0.State
    if (-not $s) { return }
    $width = 104
    $mode = if ($script:T0.Live) { 'LIVE' } else { 'SIMULATION' }
    $elapsed = (Get-Date) - [datetime]$s.Started
    Write-Host ''
    Write-Host ('=' * $width) -ForegroundColor Cyan
    Write-Host (' T-0 CUTOVER  {0}  |  {1} / {2}  |  {3}  |  started {4:dd-MMM HH:mm} ({5:%d}d {5:hh\:mm} ago)' -f $script:CurrentBatch, $script:MassTag, $script:RegionTag, $mode, [datetime]$s.Started, $elapsed) -ForegroundColor Cyan
    Write-Host ('-' * $width) -ForegroundColor DarkCyan
    $facts = [ordered]@{}
    $running = @()
    foreach ($def in $script:T0.Plan) {
        $n = $s.Nodes[$def.Id]
        $tag = Get-T0Tag $n.Status
        $detail = [string]$n.Detail; if ($detail.Length -gt 46) { $detail = $detail.Substring(0, 43) + '...' }
        Write-Host (' {0,2}. ' -f $def.Order) -NoNewline
        Write-Host $tag.T -ForegroundColor $tag.C -NoNewline
        Write-Host (' {0,-48} {1,8}  {2}' -f $def.Title, (Format-T0Duration $n), $detail)
        $facts[$def.Title] = '{0}{1}' -f $n.Status, $(if ($n.Detail) { " - $($n.Detail)" } else { '' })
        if ($n.Status -eq 'RUNNING') { $running += $def.Title }
    }
    Write-Host ('-' * $width) -ForegroundColor DarkCyan
    if ($running.Count) { Write-Host (' Running now: ' + ($running -join '  ||  ')) -ForegroundColor Cyan }
    $shots = @(Get-ChildItem -LiteralPath $script:T0.Dirs.Auto -Filter '*.jpg' -File -ErrorAction SilentlyContinue).Count
    $watch = if (Test-T0WatcherAlive) { 'watcher on' } else { 'watcher off' }
    Write-Host (' Evidence: {0}   screenshots kept: {1}   ({2})' -f $script:CurrentBatchRoot, $shots, $watch) -ForegroundColor DarkGray
    Write-Host ('=' * $width) -ForegroundColor Cyan
    if ($script:T0.Bus) { try { Write-T0JsonAtomic -Path $script:T0.Bus.BoardFile -Object $facts } catch {} }
}

function Export-T0RunSummary {
    $file = Join-Path $script:T0.Dirs.T0 "$($script:CurrentBatch)_T-0-Run-Summary$(if (-not $script:T0.Live) { '-SIMULATION' }).csv"
    @($script:T0.Plan | ForEach-Object { $n = $script:T0.State.Nodes[$_.Id]
        [pscustomobject]@{ Step = $_.Order; Activity = $_.Title; Status = $n.Status; Started = $n.Started; Finished = $n.Finished; Duration = (Format-T0Duration $n); Attempts = $n.Attempts; Detail = $n.Detail; Screenshot = $n.Screenshot } }) |
        Export-Csv -LiteralPath $file -NoTypeInformation -Encoding utf8
    return $file
}
#endregion

#region ---- Scheduler: DAG + dynamic ready queue + runspace pool + async child windows ----
$script:T0RunspacePreamble = @'
param($Ctx,$BodyText)
foreach ($k in $Ctx.Env.Keys) { [Environment]::SetEnvironmentVariable($k, [string]$Ctx.Env[$k]) }
. ([scriptblock]::Create($Ctx.LibText))
Set-Variable -Name ExecuteScripts -Value ([bool]$Ctx.Live) -Scope Global
Set-Variable -Name CurrentBatchRoot -Value $Ctx.BatchRoot -Scope Global
Set-Variable -Name CurrentBatch -Value $Ctx.Batch -Scope Global
Set-Variable -Name MassTag -Value $Ctx.Mass -Scope Global
Set-Variable -Name Paths -Value @{ Templates = $Ctx.Templates } -Scope Global
function global:Write-Log { param([string]$Message,[string]$Level = 'INFO') [void](Write-T0Line -Message $Message -Level $Level) }
function global:Save-DesktopScreenshot { param([string]$Label,[string]$Status) }
$ErrorActionPreference = 'Stop'
& ([scriptblock]::Create($BodyText)) $Ctx
'@

function New-T0RunspacePool {
    $iss = [initialsessionstate]::CreateDefault2()
    foreach ($fn in @('Get-T0LatestFile','ConvertTo-T0CsvLine','Get-T0PreflightResults','Get-T0FinalValidUsers','New-T0MappingFiles','New-T0OdbMappingFiles')) {
        $iss.Commands.Add([System.Management.Automation.Runspaces.SessionStateFunctionEntry]::new($fn, (Get-Item "function:$fn").Definition))
    }
    $max = [Math]::Max(1, [int]$script:T0.Config.MaxRunspaces)
    try { $pool = [runspacefactory]::CreateRunspacePool(1, $max, $iss, $Host); $pool.Open(); return $pool }
    catch { $pool = [runspacefactory]::CreateRunspacePool(1, $max, $iss); $pool.Open(); return $pool }
}

function Complete-T0Node {
    param($Def,[hashtable]$Result)
    $n = $script:T0.State.Nodes[$Def.Id]
    $status = if ($Result.Status) { [string]$Result.Status } else { 'FAILED' }
    $n.Status = $status
    $n.Detail = [string]$Result.Detail
    if ($status -in $script:T0TerminalStates) { $n.Finished = (Get-Date).ToString('o') }
    if ($Result.ContainsKey('ExitCode')) { $n.ExitCode = $Result.ExitCode }
    if ($Result.Outputs -is [System.Collections.IDictionary]) { if (-not ($n.Outputs -is [System.Collections.IDictionary])) { $n.Outputs = @{} }; foreach ($k in $Result.Outputs.Keys) { $n.Outputs[$k] = $Result.Outputs[$k] } }
    if ($status -in $script:T0TerminalStates) {
        $shot = Save-T0MarkedScreenshot -Label "T0-$($Def.Id)-$status"
        if ($shot) { $n.Screenshot = $shot }
        $script:RunHistory.Add([pscustomobject]@{ Name = "T0-$($Def.Id)"; Path = ''; PID = $n.Pid; ExitCode = $n.ExitCode; Status = $status; Started = $n.Started; Finished = $n.Finished; Log = '' })
    }
    Save-T0State
    $level = switch ($status) { 'SUCCESS' { 'SUCCESS' } 'WARN' { 'WARN' } 'SKIPPED' { 'INFO' } 'DEFERRED' { 'WARN' } default { 'ERROR' } }
    Write-Log ("T-0 {0}: {1} - {2}" -f $Def.Title, $status, $n.Detail) $(if ($level -eq 'INFO') { 'INFO' } elseif ($level -eq 'ERROR') { 'ERROR' } elseif ($level -eq 'WARN') { 'WARN' } else { 'SUCCESS' })
    # Child windows post their own Teams card; in-process steps are posted here.
    $selfReported = ($Def.Kind -eq 'Process' -and $Result.ContainsKey('ExitCode'))
    if ($Def.Id -notin @('COMPAT','SUMMARY')) {
        Send-T0Alert -Title "$($Def.Title): $status" -Level $level -Text $n.Detail -Facts ([ordered]@{ Step = "$($Def.Order) of $($script:T0.Plan.Count)"; Duration = (Format-T0Duration $n) }) -NoTeams:$selfReported -Email:([bool]$Def.Email -and $status -in $script:T0TerminalStates)
    }
}

function Start-T0ProcessNode {
    param($Def,[hashtable]$Spec,[hashtable]$Running)
    $d = $script:T0.Dirs
    $id = $Def.Id
    $resultFile = Join-Path $d.Status "$id.result.json"; $statusFile = Join-Path $d.Status "$id.status.json"
    $envFile = Join-Path $d.Status "$id.env.json"; $argsFile = Join-Path $d.Status "$id.args.json"
    foreach ($f in @($resultFile, $statusFile)) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
    $tenant = if ($Spec.Tenant) { $Spec.Tenant } else { 'Target' }
    $upn = if ($tenant -eq 'Source') { $script:T0.Identity.SourceUpn } else { $script:T0.Identity.TargetUpn }
    $envMap = [ordered]@{}
    foreach ($k in $script:T0.BaseEnv.Keys) { $envMap[$k] = $script:T0.BaseEnv[$k] }
    $envMap.T0_NODE = $Def.Title; $envMap.T0_AUTH_UPN = [string]$upn; $envMap.T0_AUTH_TENANT = $tenant; $envMap.T0_STATUS_FILE = $statusFile
    $envMap.T0_AUTH_MODULES = [string]$Spec.AuthModules; $envMap.EXO_CUTOVER_OUTPUT = [string]$Spec.OutputFolder
    if ($Spec.Env) { foreach ($k in $Spec.Env.Keys) { $envMap[$k] = $Spec.Env[$k] } }
    Write-T0JsonAtomic -Path $envFile -Object $envMap
    Write-T0JsonAtomic -Path $argsFile -Object $(if ($Spec.Arguments) { $Spec.Arguments } else { @{} })
    $transcript = Join-Path $d.Logs ('T0-{0}_{1}.log' -f $id, (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $hostExe = if ($Spec.Host -eq 'winps') { (Get-Command powershell.exe -ErrorAction Stop).Source } else { $script:PwshPath }
    $q = { param($v) '"' + [string]$v + '"' }
    $argList = @('-NoLogo','-NoProfile','-ExecutionPolicy','Bypass','-File', (& $q $script:T0.Runner), '-NodeId', $id, '-Title', (& $q $Def.Title), '-ChildScript', (& $q $Spec.Script),
        '-EnvFile', (& $q $envFile), '-ResultFile', (& $q $resultFile), '-TranscriptPath', (& $q $transcript), '-ArgsFile', (& $q $argsFile))
    $sp = @{ FilePath = $hostExe; ArgumentList = $argList; PassThru = $true; WorkingDirectory = (Split-Path -Parent $Spec.Script) }
    if ($IsWindows) { $sp.WindowStyle = $(if ($Spec.Hidden) { 'Hidden' } else { 'Normal' }) } else { $sp.RedirectStandardOutput = Join-Path $d.Status "$id.stdout.txt"; $sp.RedirectStandardError = Join-Path $d.Status "$id.stderr.txt" }
    $proc = Start-Process @sp
    try { $null = $proc.Handle } catch {}
    $n = $script:T0.State.Nodes[$id]
    $n.Status = 'RUNNING'; $n.Attempts++; $n.Started = (Get-Date).ToString('o'); $n.Finished = $null; $n.Pid = $proc.Id
    $n.ProcStart = try { $proc.StartTime.ToString('o') } catch { (Get-Date).ToString('o') }
    $n.Detail = "Window PID $($proc.Id) | signs in as $upn"
    if ($Spec.Outputs) { foreach ($k in $Spec.Outputs.Keys) { $n.Outputs[$k] = $Spec.Outputs[$k] } }
    Save-T0State
    $Running[$id] = @{ Kind = 'Process'; Proc = $proc; ResultFile = $resultFile; StatusFile = $statusFile; ExitSeen = $null; LastSummary = '' }
    Write-Log "Started '$($Def.Title)' $(if ($Spec.Hidden) { 'in the background' } else { 'in its own window' }) (PID $($proc.Id), sign-in: $upn / $tenant)." 'INFO'
}

function Invoke-T0Scheduler {
    $plan = $script:T0.Plan
    $nodes = $script:T0.State.Nodes
    $running = @{}
    $deferredThisRun = [Collections.Generic.HashSet[string]]::new()
    $gap = [int]$script:T0.Config.AuthStaggerSeconds
    $lastAuthLaunch = [datetime]::MinValue
    $maxProc = [Math]::Max(1, [int]$script:T0.Config.MaxProcesses)
    $maxRs = [Math]::Max(1, [int]$script:T0.Config.MaxRunspaces)
    $pool = $null
    try { $pool = New-T0RunspacePool }
    catch { Write-Log "Runspace pool not available on this PowerShell build ($($_.Exception.Message)). In-process steps run directly in this console instead (no functional impact)." 'WARN' }
    # Re-attach child windows that are still running from a previous session.
    foreach ($def in $plan) {
        $n = $nodes[$def.Id]
        if ($def.Kind -eq 'Process' -and $n.Status -eq 'RUNNING') {
            $p = if ($n.Pid) { Get-Process -Id $n.Pid -ErrorAction SilentlyContinue } else { $null }
            $running[$def.Id] = @{ Kind = 'Process'; Proc = $p; ResultFile = (Join-Path $script:T0.Dirs.Status "$($def.Id).result.json"); StatusFile = (Join-Path $script:T0.Dirs.Status "$($def.Id).status.json"); ExitSeen = $null; LastSummary = '' }
        }
    }
    $dirty = $true
    try {
        while ($true) {
            # 1) Reap finished work ------------------------------------------------------------
            foreach ($id in @($running.Keys)) {
                $r = $running[$id]; $def = $plan | Where-Object Id -eq $id
                if ($r.Kind -eq 'Runspace') {
                    if (-not $r.Handle.IsCompleted) { continue }
                    $result = $null
                    try {
                        $out = $r.PS.EndInvoke($r.Handle)
                        $result = @($out | Where-Object { $_ -is [hashtable] -and $_.ContainsKey('Status') }) | Select-Object -Last 1
                        if (-not $result) { $err = @($r.PS.Streams.Error | Select-Object -Last 1); $result = @{ Status = 'FAILED'; Detail = $(if ($err) { "$err" } else { 'Step returned no result' }) } }
                    } catch { $result = @{ Status = 'FAILED'; Detail = $_.Exception.InnerException.Message ?? $_.Exception.Message } }
                    $r.PS.Dispose(); $running.Remove($id)
                    Complete-T0Node -Def $def -Result $result; $dirty = $true
                    continue
                }
                # Process step: the result file is authoritative; the status file carries live progress.
                $status = Read-T0Json $r.StatusFile
                if ($status -and $status.PSObject.Properties['Summary'] -and $status.Summary -and $status.Summary -ne $r.LastSummary) {
                    $r.LastSummary = [string]$status.Summary
                    $nodes[$id].Detail = $r.LastSummary
                    Write-Host ("  >> {0}: {1}" -f $def.Title, $r.LastSummary) -ForegroundColor DarkCyan
                    if ($def.Tick) { try { & $def.Tick $status } catch { Write-Log "Tick $id`: $($_.Exception.Message)" 'WARN' } }
                    Save-T0State
                }
                $res = Read-T0Json $r.ResultFile
                if (-not $res) {
                    $exited = $false
                    try { $exited = (-not $r.Proc) -or $r.Proc.HasExited } catch { $exited = $true }
                    if (-not $exited) { continue }
                    if (-not $r.ExitSeen) { $r.ExitSeen = Get-Date; continue }
                    if (((Get-Date) - $r.ExitSeen).TotalSeconds -lt 3) { continue }
                    $code = try { $r.Proc.ExitCode } catch { -1 }
                    $res = [pscustomobject]@{ ExitCode = $code; Status = 'FAILED'; Detail = "Window closed without a result (exit $code)" }
                }
                $result = @{ ExitCode = [int]$res.ExitCode; Status = [string]$res.Status; Detail = [string]$res.Detail; Outputs = @{} }
                if ($def.Complete) { try { $result = & $def.Complete $result } catch { $result.Status = 'FAILED'; $result.Detail = "Result handling failed: $($_.Exception.Message)" } }
                $running.Remove($id)
                Complete-T0Node -Def $def -Result $result; $dirty = $true
            }

            # 2) Evaluate the DAG: blocked / skipped propagation and the ready queue ------------
            $ready = [Collections.Generic.List[object]]::new()
            foreach ($def in $plan) {
                $n = $nodes[$def.Id]
                if ($n.Status -notin @('PENDING','DEFERRED') -or $deferredThisRun.Contains($def.Id) -or $running.ContainsKey($def.Id)) { continue }
                $hard = @($def.Deps | ForEach-Object { [pscustomobject]@{ Id = $_; S = $nodes[$_].Status } })
                $bad = @($hard | Where-Object { $_.S -in @('FAILED','BLOCKED','UNKNOWN') })
                if ($bad.Count) { $n.Status = 'BLOCKED'; $n.Detail = 'Waiting on: ' + (($bad | ForEach-Object { "$($_.Id) ($($_.S))" }) -join ', '); $n.Finished = $null; Save-T0State; $dirty = $true; continue }
                $skipped = @($hard | Where-Object { $_.S -eq 'SKIPPED' })
                if ($skipped.Count -and $def.SkipIfDepSkipped) { Complete-T0Node -Def $def -Result @{ Status = 'SKIPPED'; Detail = "Upstream skipped: $(($skipped.Id) -join ', ')" }; $dirty = $true; continue }
                if (@($hard | Where-Object { $_.S -notin @($script:T0DoneStates + 'SKIPPED') }).Count) { continue }
                if (@($def.SoftDeps | Where-Object { $nodes[$_].Status -notin $script:T0TerminalStates }).Count) { continue }
                $ready.Add($def)
            }

            # 3) Dynamic queue: give every free slot the next ready background step ----------------
            $startedSomething = $false; $waitingOnGap = $false
            foreach ($def in @($ready | Where-Object { -not $_.Interactive -and $_.Kind -ne 'Main' } | Sort-Object Order)) {
                $kindCount = @($running.Values | Where-Object Kind -eq $(if ($def.Kind -eq 'Process') { 'Process' } else { 'Runspace' })).Count
                if ($def.Kind -eq 'Process' -and $kindCount -ge $maxProc) { continue }
                if ($def.Kind -eq 'Runspace' -and $kindCount -ge $maxRs) { continue }
                if ($def.Auth -ne 'None' -and ((Get-Date) - $lastAuthLaunch).TotalSeconds -lt $gap) { $waitingOnGap = $true; continue }
                if ($def.Kind -eq 'Runspace') {
                    $ctx = @{ LibText = $script:T0LibText; Env = $script:T0.BaseEnv; Live = $script:T0.Live; BatchRoot = $script:CurrentBatchRoot; Batch = $script:CurrentBatch; Mass = $script:MassTag
                        Templates = $script:Paths.Templates; Config = $script:T0.Config; Dirs = $script:T0.Dirs; InputFiles = @($script:T0.Input.Files); NodeId = $def.Id }
                    $n = $nodes[$def.Id]; $n.Status = 'RUNNING'; $n.Attempts++; $n.Started = (Get-Date).ToString('o'); $n.Finished = $null
                    if ($pool) {
                        $ps = [powershell]::Create(); $ps.RunspacePool = $pool
                        [void]$ps.AddScript($script:T0RunspacePreamble).AddArgument($ctx).AddArgument($def.Script.ToString())
                        $n.Detail = 'Running in background runspace'; Save-T0State
                        $running[$def.Id] = @{ Kind = 'Runspace'; PS = $ps; Handle = $ps.BeginInvoke() }
                        Write-Log "Started '$($def.Title)' on the runspace pool." 'INFO'
                    } else {
                        $n.Detail = 'Running in this console'; Save-T0State
                        $result = $null
                        try { $result = @(& { function Save-DesktopScreenshot { param([string]$Label,[string]$Status) }; & $def.Script $ctx } | Where-Object { $_ -is [hashtable] -and $_.ContainsKey('Status') }) | Select-Object -Last 1 } catch { $result = @{ Status = 'FAILED'; Detail = $_.Exception.Message } }
                        if (-not $result) { $result = @{ Status = 'FAILED'; Detail = 'Step returned no result' } }
                        Complete-T0Node -Def $def -Result $result
                    }
                } else {
                    $spec = $null; $script:T0CurrentDef = $def
                    try { $spec = & $def.Prepare } catch { $spec = @{ Status = 'FAILED'; Detail = "Prepare failed: $($_.Exception.Message)" } }
                    if (-not $spec.Script) { Complete-T0Node -Def $def -Result $spec; if ($spec.Status -eq 'DEFERRED') { [void]$deferredThisRun.Add($def.Id) }; $dirty = $true; continue }
                    Start-T0ProcessNode -Def $def -Spec $spec -Running $running
                    if ($def.Auth -ne 'None') { $lastAuthLaunch = Get-Date }
                }
                $startedSomething = $true; $dirty = $true
            }

            # 4) Interactive / main-console steps run only when no background step can start now ----
            if (-not $startedSomething -and -not $waitingOnGap) {
                $main = @($ready | Where-Object { $_.Interactive -or $_.Kind -eq 'Main' } | Sort-Object Order | Select-Object -First 1)
                if ($main.Count) {
                    $def = $main[0]
                    if ($def.Interactive) { Show-T0Board; Write-Host "`n>>> NEXT: $($def.Title)" -ForegroundColor Cyan }
                    if ($def.Kind -eq 'Process') {
                        if ($def.Auth -ne 'None' -and ((Get-Date) - $lastAuthLaunch).TotalSeconds -lt $gap) { Start-Sleep -Seconds ([Math]::Ceiling($gap - ((Get-Date) - $lastAuthLaunch).TotalSeconds)) }
                        $spec = $null; $script:T0CurrentDef = $def
                        try { $spec = & $def.Prepare } catch { $spec = @{ Status = 'FAILED'; Detail = "Prepare failed: $($_.Exception.Message)" } }
                        if (-not $spec.Script) { Complete-T0Node -Def $def -Result $spec; if ($spec.Status -eq 'DEFERRED') { [void]$deferredThisRun.Add($def.Id) } }
                        else { Start-T0ProcessNode -Def $def -Spec $spec -Running $running; if ($def.Auth -ne 'None') { $lastAuthLaunch = Get-Date } }
                    } else {
                        $n = $nodes[$def.Id]; $n.Status = 'RUNNING'; $n.Attempts++; $n.Started = (Get-Date).ToString('o'); $n.Finished = $null; Save-T0State
                        $result = $null
                        try { $result = & $def.Invoke } catch { $result = @{ Status = 'FAILED'; Detail = $_.Exception.Message } }
                        if (-not ($result -is [hashtable])) { $result = @{ Status = 'FAILED'; Detail = 'Step returned no result' } }
                        Complete-T0Node -Def $def -Result $result
                        if ($result.Status -eq 'DEFERRED') { [void]$deferredThisRun.Add($def.Id) }
                    }
                    $dirty = $true
                    continue
                }
            }

            # 5) Finished? -------------------------------------------------------------------------
            if ($running.Count -eq 0 -and $ready.Count -eq 0 -and -not $waitingOnGap) { break }
            if ($running.Count -eq 0 -and -not $waitingOnGap -and -not @($ready | Where-Object { -not $deferredThisRun.Contains($_.Id) }).Count) { break }
            if ($dirty) { Show-T0Board; $dirty = $false }
            Start-Sleep -Milliseconds 700
        }
    } finally {
        foreach ($id in @($running.Keys)) {
            $r = $running[$id]
            if ($r.Kind -eq 'Runspace') { try { $r.PS.Stop(); $r.PS.Dispose() } catch {}; $nodes[$id].Status = 'PENDING'; $nodes[$id].Detail = 'Interrupted - will run again' }
            else { $nodes[$id].Detail = "Left running in its window (PID $($nodes[$id].Pid)); resume to re-attach" }
        }
        try { Save-T0State } catch {}
        if ($pool) { try { $pool.Close(); $pool.Dispose() } catch {} }
    }
}
#endregion

#region ---- T-0 runbook: fills YOUR runbook workbook (Cutover Tasks sheet) directly - no Excel needed ----
# The .xlsx is edited as Open XML: only the Migration Factory rows of the Cutover Tasks sheet are touched,
# cell formatting is kept, and each step's screenshot is embedded inside the Screenshot column cell.
$script:T0NsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:T0NsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$script:T0NsPkgRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
$script:T0NsXdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
$script:T0NsA = 'http://schemas.openxmlformats.org/drawingml/2006/main'

function ConvertTo-T0ColIndex { param([string]$Ref) $letters = ($Ref -replace '\d', '').ToUpperInvariant(); $n = 0; foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }; return $n }
function ConvertTo-T0ColLetter { param([int]$Index) $s = ''; while ($Index -gt 0) { $m = ($Index - 1) % 26; $s = [char](65 + $m) + $s; $Index = [int][Math]::Floor(($Index - 1) / 26) }; return $s }

function Get-T0ZipText { param($Zip,[string]$Name) $e = $Zip.GetEntry($Name); if (-not $e) { return $null }; $r = [IO.StreamReader]::new($e.Open()); try { return $r.ReadToEnd() } finally { $r.Dispose() } }
function Set-T0ZipBytes { param($Zip,[string]$Name,[byte[]]$Bytes) $old = $Zip.GetEntry($Name); if ($old) { $old.Delete() }; $e = $Zip.CreateEntry($Name); $s = $e.Open(); try { $s.Write($Bytes, 0, $Bytes.Length) } finally { $s.Dispose() } }
function Set-T0ZipXml { param($Zip,[string]$Name,[xml]$Xml) $ms = [IO.MemoryStream]::new(); $w = [Xml.XmlWriter]::Create($ms, [Xml.XmlWriterSettings]@{ Encoding = [Text.UTF8Encoding]::new($false) }); $Xml.Save($w); $w.Dispose(); Set-T0ZipBytes -Zip $Zip -Name $Name -Bytes $ms.ToArray(); $ms.Dispose() }
function Resolve-T0PartPath { param([string]$BaseDir,[string]$Target) if ($Target.StartsWith('/')) { return $Target.TrimStart('/') }; $parts = [Collections.Generic.List[string]]::new(); foreach ($p in (($BaseDir.TrimEnd('/') + '/' + $Target) -split '/')) { if ($p -eq '..') { if ($parts.Count) { $parts.RemoveAt($parts.Count - 1) } } elseif ($p -and $p -ne '.') { $parts.Add($p) } }; return ($parts -join '/') }

function Open-T0XlsxSheet {
    # Returns everything needed to read/write one worksheet of an open .xlsx zip.
    param($Zip,[string]$SheetName)
    [xml]$wb = Get-T0ZipText $Zip 'xl/workbook.xml'
    $ns = [Xml.XmlNamespaceManager]::new($wb.NameTable); $ns.AddNamespace('m', $script:T0NsMain); $ns.AddNamespace('r', $script:T0NsRel)
    $sheet = $wb.SelectSingleNode("//m:sheets/m:sheet[@name='$SheetName']", $ns)
    if (-not $sheet) { throw "Sheet '$SheetName' not found in the runbook." }
    $rid = $sheet.GetAttribute('id', $script:T0NsRel)
    [xml]$wbRels = Get-T0ZipText $Zip 'xl/_rels/workbook.xml.rels'
    $target = ($wbRels.Relationships.Relationship | Where-Object { $_.Id -eq $rid }).Target
    $path = Resolve-T0PartPath -BaseDir 'xl' -Target $target
    [xml]$xml = Get-T0ZipText $Zip $path
    $sns = [Xml.XmlNamespaceManager]::new($xml.NameTable); $sns.AddNamespace('m', $script:T0NsMain); $sns.AddNamespace('r', $script:T0NsRel)
    $shared = [Collections.Generic.List[string]]::new()
    $sst = Get-T0ZipText $Zip 'xl/sharedStrings.xml'
    if ($sst) { [xml]$sx = $sst; $sn = [Xml.XmlNamespaceManager]::new($sx.NameTable); $sn.AddNamespace('m', $script:T0NsMain); foreach ($si in $sx.SelectNodes('//m:si', $sn)) { $shared.Add((@($si.SelectNodes('.//m:t', $sn) | ForEach-Object { $_.InnerText }) -join '')) } }
    return @{ Path = $path; Xml = $xml; Ns = $sns; Shared = $shared; Rels = ('{0}/_rels/{1}.rels' -f (Split-Path $path -Parent).Replace('\', '/'), (Split-Path $path -Leaf)) }
}

function Get-T0XlsxCell {
    param($Sheet,[int]$Row,[int]$Col)
    $ref = (ConvertTo-T0ColLetter $Col) + $Row
    $c = $Sheet.Xml.SelectSingleNode("//m:sheetData/m:row[@r='$Row']/m:c[@r='$ref']", $Sheet.Ns)
    if (-not $c) { return '' }
    $t = $c.GetAttribute('t')
    if ($t -eq 's') { $v = $c.SelectSingleNode('m:v', $Sheet.Ns); if ($v) { return $Sheet.Shared[[int]$v.InnerText] } ; return '' }
    if ($t -eq 'inlineStr') { return (@($c.SelectNodes('.//m:t', $Sheet.Ns) | ForEach-Object { $_.InnerText }) -join '') }
    $v = $c.SelectSingleNode('m:v', $Sheet.Ns); if ($v) { return $v.InnerText }
    return ''
}

function Set-T0XlsxCell {
    # Writes text as an inline string and keeps the cell's existing style.
    param($Sheet,[int]$Row,[int]$Col,[string]$Text)
    $xml = $Sheet.Xml; $ns = $Sheet.Ns
    $sheetData = $xml.SelectSingleNode('//m:sheetData', $ns)
    $rowNode = $sheetData.SelectSingleNode("m:row[@r='$Row']", $ns)
    if (-not $rowNode) {
        $rowNode = $xml.CreateElement('row', $script:T0NsMain); $rowNode.SetAttribute('r', [string]$Row)
        $after = @($sheetData.SelectNodes('m:row', $ns) | Where-Object { [int]$_.GetAttribute('r') -gt $Row }) | Select-Object -First 1
        if ($after) { [void]$sheetData.InsertBefore($rowNode, $after) } else { [void]$sheetData.AppendChild($rowNode) }
    }
    $ref = (ConvertTo-T0ColLetter $Col) + $Row
    $c = $rowNode.SelectSingleNode("m:c[@r='$ref']", $ns)
    if (-not $c) {
        $c = $xml.CreateElement('c', $script:T0NsMain); $c.SetAttribute('r', $ref)
        $after = @($rowNode.SelectNodes('m:c', $ns) | Where-Object { (ConvertTo-T0ColIndex $_.GetAttribute('r')) -gt $Col }) | Select-Object -First 1
        $styleFrom = @($rowNode.SelectNodes('m:c', $ns) | Where-Object { (ConvertTo-T0ColIndex $_.GetAttribute('r')) -lt $Col -and $_.GetAttribute('s') }) | Select-Object -Last 1
        if ($styleFrom) { $c.SetAttribute('s', $styleFrom.GetAttribute('s')) }
        if ($after) { [void]$rowNode.InsertBefore($c, $after) } else { [void]$rowNode.AppendChild($c) }
        if ($rowNode.HasAttribute('spans')) { $rowNode.RemoveAttribute('spans') }
    }
    foreach ($child in @($c.ChildNodes)) { [void]$c.RemoveChild($child) }
    $c.SetAttribute('t', 'inlineStr')
    $is = $xml.CreateElement('is', $script:T0NsMain); $tn = $xml.CreateElement('t', $script:T0NsMain)
    $tn.SetAttribute('xml:space', 'preserve'); $tn.InnerText = $Text
    [void]$is.AppendChild($tn); [void]$c.AppendChild($is)
}

function Set-T0XlsxRowHeight { param($Sheet,[int]$Row,[double]$Points) $r = $Sheet.Xml.SelectSingleNode("//m:sheetData/m:row[@r='$Row']", $Sheet.Ns); if ($r) { $cur = 0.0; if ($r.HasAttribute('ht')) { [void][double]::TryParse($r.GetAttribute('ht'), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$cur) }; if ($cur -lt $Points) { $r.SetAttribute('ht', $Points.ToString([Globalization.CultureInfo]::InvariantCulture)); $r.SetAttribute('customHeight', '1') } } }

function Get-T0ImageForRunbook {
    # Small JPEG (bytes, width, height) for embedding; full screenshot is downscaled to ~560 px wide.
    param([string]$Path)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
    if ($IsWindows) {
        try {
            $b64 = ConvertTo-T0JpegBase64 -Path $Path -MaxWidth 560 -MaxChars 600000
            if ($b64) { $bytes = [Convert]::FromBase64String($b64); Add-Type -AssemblyName System.Drawing; $ms = [IO.MemoryStream]::new($bytes); $img = [Drawing.Image]::FromStream($ms); $w = $img.Width; $h = $img.Height; $img.Dispose(); $ms.Dispose(); return @{ Bytes = $bytes; W = $w; H = $h } }
        } catch {}
    }
    $bytes = [IO.File]::ReadAllBytes($Path); $w = 560; $h = 315
    # Read JPEG size from the SOF marker when possible.
    for ($i = 2; $i -lt $bytes.Length - 9; $i++) { if ($bytes[$i] -eq 0xFF -and ($bytes[$i + 1] -in 0xC0, 0xC2)) { $h0 = $bytes[$i + 5] * 256 + $bytes[$i + 6]; $w0 = $bytes[$i + 7] * 256 + $bytes[$i + 8]; if ($w0 -gt 0 -and $h0 -gt 0) { $h = [int](560 * $h0 / $w0) }; break } }
    return @{ Bytes = $bytes; W = $w; H = $h }
}

function Add-T0XlsxImages {
    # Embeds images anchored to cells. Previous T-0 images are replaced, so re-running stays clean.
    param($Zip,$Sheet,[object[]]$Images)   # Images: @{ Row; Col; Path }
    $xml = $Sheet.Xml; $ns = $Sheet.Ns
    $relsText = Get-T0ZipText $Zip $Sheet.Rels
    [xml]$rels = if ($relsText) { $relsText } else { "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Relationships xmlns=`"$($script:T0NsPkgRel)`"/>" }
    $drawingNode = $xml.SelectSingleNode('//m:drawing', $ns)
    $sheetDir = (Split-Path $Sheet.Path -Parent).Replace('\', '/')
    if ($drawingNode) {
        $rid = $drawingNode.GetAttribute('id', $script:T0NsRel)
        $drawingPath = Resolve-T0PartPath -BaseDir $sheetDir -Target (($rels.Relationships.Relationship | Where-Object { $_.Id -eq $rid }).Target)
        [xml]$drawing = Get-T0ZipText $Zip $drawingPath
    } else {
        $n = 1; while ($Zip.GetEntry("xl/drawings/drawing$n.xml")) { $n++ }
        $drawingPath = "xl/drawings/drawing$n.xml"
        [xml]$drawing = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><xdr:wsDr xmlns:xdr=`"$($script:T0NsXdr)`" xmlns:a=`"$($script:T0NsA)`"/>"
        $ids = @($rels.Relationships.Relationship | ForEach-Object { [int](($_.Id) -replace '\D', '0') }); $rid = 'rId' + ((@($ids) + 0 | Measure-Object -Maximum).Maximum + 1)
        $rel = $rels.CreateElement('Relationship', $script:T0NsPkgRel); $rel.SetAttribute('Id', $rid); $rel.SetAttribute('Type', "$($script:T0NsRel)/drawing"); $rel.SetAttribute('Target', "../drawings/drawing$n.xml")
        [void]$rels.DocumentElement.AppendChild($rel)
        $drawingNode = $xml.CreateElement('drawing', $script:T0NsMain); [void]$drawingNode.SetAttribute('id', $script:T0NsRel, $rid)
        $before = $null
        foreach ($name in @('legacyDrawing','legacyDrawingHF','drawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst')) { $before = $xml.DocumentElement.SelectSingleNode("m:$name", $ns); if ($before) { break } }
        if ($before) { [void]$xml.DocumentElement.InsertBefore($drawingNode, $before) } else { [void]$xml.DocumentElement.AppendChild($drawingNode) }
        [xml]$ct = Get-T0ZipText $Zip '[Content_Types].xml'
        $ov = $ct.CreateElement('Override', $ct.DocumentElement.NamespaceURI); $ov.SetAttribute('PartName', "/$drawingPath"); $ov.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.drawing+xml')
        [void]$ct.DocumentElement.AppendChild($ov); Set-T0ZipXml -Zip $Zip -Name '[Content_Types].xml' -Xml $ct
    }
    $drawingRelsPath = ('{0}/_rels/{1}.rels' -f (Split-Path $drawingPath -Parent).Replace('\', '/'), (Split-Path $drawingPath -Leaf))
    $drText = Get-T0ZipText $Zip $drawingRelsPath
    [xml]$drRels = if ($drText) { $drText } else { "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Relationships xmlns=`"$($script:T0NsPkgRel)`"/>" }
    $dns = [Xml.XmlNamespaceManager]::new($drawing.NameTable); $dns.AddNamespace('xdr', $script:T0NsXdr); $dns.AddNamespace('a', $script:T0NsA); $dns.AddNamespace('r', $script:T0NsRel)
    # remove earlier T-0 screenshots (anchors whose picture name starts with T0Shot)
    foreach ($anchor in @($drawing.DocumentElement.ChildNodes)) {
        $nv = $anchor.SelectSingleNode('.//xdr:pic/xdr:nvPicPr/xdr:cNvPr', $dns)
        if ($nv -and $nv.GetAttribute('name') -like 'T0Shot*') {
            $blip = $anchor.SelectSingleNode('.//a:blip', $dns); $embed = if ($blip) { $blip.GetAttribute('embed', $script:T0NsRel) } else { '' }
            $r = $drRels.Relationships.Relationship | Where-Object { $_.Id -eq $embed }
            if ($r) { $media = Resolve-T0PartPath -BaseDir (Split-Path $drawingPath -Parent).Replace('\', '/') -Target $r.Target; $me = $Zip.GetEntry($media); if ($me) { $me.Delete() }; [void]$drRels.DocumentElement.RemoveChild($r) }
            [void]$drawing.DocumentElement.RemoveChild($anchor)
        }
    }
    [xml]$ctx2 = Get-T0ZipText $Zip '[Content_Types].xml'
    if (-not @($ctx2.Types.Default | Where-Object { $_.Extension -eq 'jpeg' }).Count) { $df = $ctx2.CreateElement('Default', $ctx2.DocumentElement.NamespaceURI); $df.SetAttribute('Extension', 'jpeg'); $df.SetAttribute('ContentType', 'image/jpeg'); [void]$ctx2.DocumentElement.PrependChild($df); Set-T0ZipXml -Zip $Zip -Name '[Content_Types].xml' -Xml $ctx2 }
    $maxId = (@($drawing.SelectNodes('//xdr:cNvPr', $dns) | ForEach-Object { [int]$_.GetAttribute('id') }) + 0 | Measure-Object -Maximum).Maximum
    $relMax = (@($drRels.Relationships.Relationship | ForEach-Object { [int](($_.Id) -replace '\D', '0') }) + 0 | Measure-Object -Maximum).Maximum
    $count = 0
    foreach ($img in @($Images)) {
        $data = Get-T0ImageForRunbook -Path $img.Path
        if (-not $data) { continue }
        $count++; $maxId++; $relMax++
        $media = "xl/media/t0shot_r$($img.Row)_$([DateTime]::Now.ToString('HHmmssfff'))_$count.jpeg"
        Set-T0ZipBytes -Zip $Zip -Name $media -Bytes $data.Bytes
        $rr = $drRels.CreateElement('Relationship', $script:T0NsPkgRel); $rr.SetAttribute('Id', "rId$relMax"); $rr.SetAttribute('Type', "$($script:T0NsRel)/image"); $rr.SetAttribute('Target', "../media/$(Split-Path $media -Leaf)")
        [void]$drRels.DocumentElement.AppendChild($rr)
        $wPx = 240; $hPx = [int]($wPx * $data.H / [Math]::Max(1, $data.W))
        $cx = $wPx * 9525; $cy = $hPx * 9525
        $frag = @"
<xdr:oneCellAnchor xmlns:xdr="$($script:T0NsXdr)" xmlns:a="$($script:T0NsA)" xmlns:r="$($script:T0NsRel)"><xdr:from><xdr:col>$($img.Col - 1)</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>$($img.Row - 1)</xdr:row><xdr:rowOff>190500</xdr:rowOff></xdr:from><xdr:ext cx="$cx" cy="$cy"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="$maxId" name="T0Shot $($img.Row)" descr="T-0 screenshot row $($img.Row)"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId$relMax"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$cx" cy="$cy"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
"@
        $tmp = [xml]$frag
        [void]$drawing.DocumentElement.AppendChild($drawing.ImportNode($tmp.DocumentElement, $true))
        Set-T0XlsxRowHeight -Sheet $Sheet -Row $img.Row -Points ([Math]::Ceiling(($hPx + 26) * 0.75))
    }
    Set-T0ZipXml -Zip $Zip -Name $drawingPath -Xml $drawing
    Set-T0ZipXml -Zip $Zip -Name $drawingRelsPath -Xml $drRels
    Set-T0ZipXml -Zip $Zip -Name $Sheet.Rels -Xml $rels
    return $count
}

function Get-T0RunbookRowValues {
    param($Task)
    $s = $script:T0.State
    $items = foreach ($id in @($Task.Nodes)) {
        if ($id -eq 'RUN') { [pscustomobject]@{ Title = 'Commencement notification'; Status = $(if ($s.CommencementSent) { 'SUCCESS' } else { 'PENDING' }); Finished = $s.Commencement; Detail = 'Posted to the Teams channel by the orchestrator'; Screenshot = $null; Outputs = @{} }; continue }
        $def = $script:T0.Plan | Where-Object Id -eq $id
        $n = $s.Nodes[$id]
        if ($def -and $n) { [pscustomobject]@{ Title = $def.Title; Status = $n.Status; Finished = $n.Finished; Detail = $n.Detail; Screenshot = $n.Screenshot; Outputs = $n.Outputs } }
    }
    $items = @($items)
    if (-not $items.Count -or -not @($items | Where-Object { $_.Status -ne 'PENDING' }).Count) { return $null }
    $statuses = @($items.Status)
    $text = if (@($statuses | Where-Object { $_ -eq 'FAILED' }).Count) { 'Failed' }
        elseif (@($statuses | Where-Object { $_ -eq 'BLOCKED' }).Count) { 'On Hold' }
        elseif (@($statuses | Where-Object { $_ -in @('RUNNING','PENDING','DEFERRED','UNKNOWN') }).Count) { 'In Progress' }
        elseif (-not @($statuses | Where-Object { $_ -ne 'SKIPPED' }).Count) { 'N/A' }
        elseif ($Task.InProgressWhenDone) { 'In Progress' } else { 'Completed' }
    $finished = @($items | Where-Object Finished | ForEach-Object { [datetime]$_.Finished } | Sort-Object -Descending | Select-Object -First 1)
    $date = if ($finished.Count) { $finished[0] } else { Get-Date }
    $shot = @($items | Where-Object { $_.Screenshot -and (Test-Path -LiteralPath $_.Screenshot) } | Select-Object -Last 1)
    $parts = @($items | ForEach-Object { '{0}: {1}{2}' -f $_.Title, $_.Status, $(if ($_.Detail) { " - $($_.Detail)" } else { '' }) })
    $compat = $s.Nodes['COMPAT'].Outputs
    switch ($Task.Comment) {
        'issues'  { if ($compat.Issues) { $parts += 'Findings: ' + ((@($compat.Issues) | Select-Object -First 5) -join ' ; ') } else { $parts += 'No compatibility issues found' } }
        'scripts' { if ($compat.Scripts) { $parts += 'Scripts used: ' + (@($compat.Scripts) -join ' ; ') } }
        'removals' { $rv = $s.Nodes['REMOVAL_VERDICT'].Outputs; $rm = $s.Nodes['REMOVALS']; $parts += "Users removed from batch: $(if ($rv.Count) { $rv.Count } else { 0 }) ($($rm.Status))" }
    }
    $comment = ($(if (-not $script:T0.Live) { '[SIMULATION] ' } else { '' }) + ($parts -join ' | '))
    if ($comment.Length -gt 1500) { $comment = $comment.Substring(0, 1497) + '...' }
    return @{ Status = $text; Date = $date; Screenshot = $(if ($shot.Count) { $shot[0].Screenshot } else { $null }); Comment = $comment }
}

function Get-T0RunbookTemplate {
    $c = [string]$script:T0.Config.RunbookPath
    if ($c -and (Test-Path -LiteralPath $c -PathType Leaf)) { return $c }
    foreach ($dir in @((Join-Path $script:CurrentBatchRoot '04 - Runbooks'), $script:Paths.Templates)) {
        foreach ($n in @('Runbook-Template.xlsx','Runbook.xlsx')) { $p = Join-Path $dir $n; if (Test-Path -LiteralPath $p -PathType Leaf) { return $p } }
        $any = Get-ChildItem -LiteralPath $dir -Filter '*.xlsx' -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)runbook' -and $_.Name -notmatch '_T-0_' } | Select-Object -First 1
        if ($any) { return $any.FullName }
    }
    return $null
}

function Invoke-T0RunbookFill {
    # Runs INSIDE the separate runbook-writer process (fresh PowerShell, so no assembly-loading issues in the
    # main console). Opens the .xlsx as a zip, fills the Migration Factory rows, embeds the screenshots.
    param($Job)
    $res = @{ Status = 'FAILED'; Detail = ''; Rows = @(); Embedded = 0; Csv = '' }
    $zip = $null; $fs = $null
    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
        try { $fs = [IO.File]::Open($Job.Dest, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None) }
        catch { throw "The runbook is open in Excel (or locked by OneDrive) - close it and run Runbook again. $($_.Exception.Message)" }
        $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Update)
        $sheet = Open-T0XlsxSheet -Zip $zip -SheetName $Job.Sheet
        $col = @{}
        $want = [ordered]@{ Id = 'Task ID'; Stage = 'Stage'; Name = 'Task Name'; Desc = 'Task Description'; Owner = 'Owner'; Primary = 'Primary resource'; Shift = 'Shift Lead'; Status = 'Status'; Date = 'Date'; Shot = 'Provide a screenshot'; Comment = 'Comments' }
        $lastCol = 1
        foreach ($cNode in $sheet.Xml.SelectNodes("//m:sheetData/m:row[@r='1']/m:c", $sheet.Ns)) {
            $ci = ConvertTo-T0ColIndex $cNode.GetAttribute('r'); if ($ci -gt $lastCol) { $lastCol = $ci }
            $h = (Get-T0XlsxCell -Sheet $sheet -Row 1 -Col $ci).Trim()
            foreach ($k in $want.Keys) { if (-not $col.ContainsKey($k) -and $h -like "$($want[$k])*") { $col[$k] = $ci } }
        }
        $missing = @($want.Keys | Where-Object { -not $col.ContainsKey($_) })
        if ($missing.Count) { throw "Runbook sheet '$($Job.Sheet)' is missing columns: $($missing -join ', ')" }
        $rowNums = @($sheet.Xml.SelectNodes('//m:sheetData/m:row', $sheet.Ns) | ForEach-Object { [int]$_.GetAttribute('r') } | Sort-Object)
        $section = ''; $images = [Collections.Generic.List[object]]::new(); $rows = [Collections.Generic.List[object]]::new()
        foreach ($r in $rowNums) {
            if ($r -lt 2) { continue }
            $taskId = (Get-T0XlsxCell $sheet $r $col.Id).Trim(); $name = (Get-T0XlsxCell $sheet $r $col.Name).Trim()
            if (-not $taskId -and $name) { $section = $name; continue }
            if (-not $name) { continue }
            $owner = Get-T0XlsxCell $sheet $r $col.Owner; $desc = Get-T0XlsxCell $sheet $r $col.Desc
            if ($Job.OwnerFilter -and $owner -notlike "*$($Job.OwnerFilter)*") { continue }
            $task = @($Job.Tasks | Where-Object { $section -like "$($_.Section)*" -and $name -like "*$($_.Name)*" -and (-not $_.Description -or $desc -like "*$($_.Description)*") }) | Select-Object -First 1
            if (-not $task -or -not $task.Values) { continue }
            $v = $task.Values
            Set-T0XlsxCell $sheet $r $col.Status ([string]$v.Status)
            Set-T0XlsxCell $sheet $r $col.Date ([string]$v.Date)
            Set-T0XlsxCell $sheet $r $col.Comment ([string]$v.Comment)
            if (-not (Get-T0XlsxCell $sheet $r $col.Primary).Trim()) { Set-T0XlsxCell $sheet $r $col.Primary ([string]$Job.Operator) }
            if ($v.Screenshot -and (Test-Path -LiteralPath $v.Screenshot)) { Set-T0XlsxCell $sheet $r $col.Shot ("Screenshot $($v.Date) (embedded in this cell)"); $images.Add(@{ Row = $r; Col = $col.Shot; Path = [string]$v.Screenshot }) }
            else { Set-T0XlsxCell $sheet $r $col.Shot ("$($v.Date) - no screenshot captured") }
            $rows.Add([pscustomobject]@{ Row = $r; TaskId = $taskId; Task = $name; Status = [string]$v.Status })
        }
        if ($images.Count) { $res.Embedded = [int](@(Add-T0XlsxImages -Zip $zip -Sheet $sheet -Images $images) | Select-Object -Last 1) }
        Set-T0ZipXml -Zip $zip -Name $sheet.Path -Xml $sheet.Xml
        $csvPath = [IO.Path]::ChangeExtension($Job.Dest, '.CutoverTasks.csv')
        $lines = [Collections.Generic.List[string]]::new()
        foreach ($r in $rowNums) { $lines.Add((ConvertTo-T0CsvLine @(1..$lastCol | ForEach-Object { Get-T0XlsxCell $sheet $r $_ }))) }
        [IO.File]::WriteAllLines($csvPath, $lines, (New-Object Text.UTF8Encoding($true)))
        $res.Status = 'SUCCESS'; $res.Rows = @($rows); $res.Csv = $csvPath
        $res.Detail = "$($rows.Count) rows updated, $($res.Embedded) screenshot(s) embedded"
    } catch { $res.Detail = $_.Exception.Message }
    finally { if ($zip) { $zip.Dispose() } elseif ($fs) { $fs.Dispose() } }
    return $res
}

$script:T0RunbookWriterFunctions = @('ConvertTo-T0ColIndex','ConvertTo-T0ColLetter','Get-T0ZipText','Set-T0ZipBytes','Set-T0ZipXml','Resolve-T0PartPath','Open-T0XlsxSheet','Get-T0XlsxCell','Set-T0XlsxCell','Set-T0XlsxRowHeight','Get-T0ImageForRunbook','Add-T0XlsxImages','ConvertTo-T0CsvLine','Invoke-T0RunbookFill')

function New-T0RunbookWriterText {
    # Builds the stand-alone runbook writer from the functions above (single source of truth).
    $sb = [Text.StringBuilder]::new()
    [void]$sb.AppendLine('param([string]$JobFile)')
    [void]$sb.AppendLine('$ErrorActionPreference = ''Stop''')
    [void]$sb.AppendLine('if ($PSVersionTable.PSEdition -ne ''Core'') { $IsWindows = $true }')
    [void]$sb.AppendLine('$job = Get-Content -LiteralPath $JobFile -Raw | ConvertFrom-Json')
    [void]$sb.AppendLine('. $job.LibFile')
    foreach ($v in @('T0NsMain','T0NsRel','T0NsPkgRel','T0NsXdr','T0NsA')) { [void]$sb.AppendLine(('$script:{0} = ''{1}''' -f $v, (Get-Variable -Name $v -Scope Script).Value)) }
    foreach ($f in $script:T0RunbookWriterFunctions) { [void]$sb.AppendLine("function $f {"); [void]$sb.AppendLine((Get-Item "function:$f").Definition); [void]$sb.AppendLine('}') }
    [void]$sb.AppendLine('$r = Invoke-T0RunbookFill -Job $job')
    [void]$sb.AppendLine('Write-T0JsonAtomic -Path $job.Result -Object $r')
    [void]$sb.AppendLine('if ($r.Status -eq ''SUCCESS'') { exit 0 } else { exit 1 }')
    return $sb.ToString()
}

function Update-T0Runbook {
    param([switch]$Send)
    if (-not $script:T0.State) { [void](Initialize-T0State -Quiet) }
    $template = Get-T0RunbookTemplate
    if (-not $template) { return @{ Status = 'SKIPPED'; Detail = 'Runbook not found - put your runbook (.xlsx) in the Templates folder or set RunbookPath in T0-Config.json' } }
    $base = [IO.Path]::GetFileNameWithoutExtension($template) -replace '(?i)-Template$', ''
    $dest = Join-Path $script:T0.Dirs.Runbooks ("{0}_{1}_T-0{2}.xlsx" -f $base, $script:CurrentBatch, $(if (-not $script:T0.Live) { '_SIMULATION' } else { '' }))
    if (-not (Test-Path -LiteralPath $dest)) { if (-not (Copy-T0LocalFile -Source $template -Destination $dest)) { return @{ Status = 'FAILED'; Detail = "Runbook template could not be read (OneDrive online-only?): $template" } } }
    try { (Get-Item -LiteralPath $dest).IsReadOnly = $false } catch {}
    $cfg = $script:T0.Config.Runbook
    $tasks = foreach ($t in @($cfg.Tasks)) {
        $v = Get-T0RunbookRowValues -Task $t
        [ordered]@{ Section = $t.Section; Name = $t.Name; Description = $t.Description
            Values = $(if ($v) { [ordered]@{ Status = $v.Status; Date = $v.Date.ToString('dd-MMM-yyyy HH:mm', [Globalization.CultureInfo]::InvariantCulture); Screenshot = $v.Screenshot; Comment = $v.Comment } } else { $null }) }
    }
    $jobFile = Join-Path $script:T0.Dirs.Status 'runbook.job.json'; $resultFile = Join-Path $script:T0.Dirs.Status 'runbook.result.json'
    Remove-Item -LiteralPath $resultFile -Force -ErrorAction SilentlyContinue
    Write-T0JsonAtomic -Path $jobFile -Object ([ordered]@{ Dest = $dest; Sheet = $cfg.Sheet; OwnerFilter = $cfg.OwnerFilter; Operator = $script:T0.Identity.Operator; Tasks = @($tasks); Result = $resultFile; LibFile = $script:T0.LibFile })
    $writer = Join-Path $script:T0.Dirs.Engine 'T0-RunbookWriter.ps1'
    [IO.File]::WriteAllText($writer, (New-T0RunbookWriterText), (New-Object Text.UTF8Encoding($true)))
    # Windows PowerShell 5.1 (.NET Framework) is preferred: it always has the zip classes, whatever the pwsh build.
    $hosts = @(); if ($IsWindows -and (Get-Command powershell.exe -ErrorAction SilentlyContinue)) { $hosts += (Get-Command powershell.exe).Source }; $hosts += $script:PwshPath
    Write-Host 'Updating the runbook (separate background process)...' -ForegroundColor DarkGray
    $res = $null
    foreach ($writerHost in $hosts) {
        Remove-Item -LiteralPath $resultFile -Force -ErrorAction SilentlyContinue
        $sp = @{ FilePath = $writerHost; PassThru = $true; ArgumentList = @('-NoLogo','-NoProfile','-ExecutionPolicy','Bypass','-File', ('"' + $writer + '"'), '-JobFile', ('"' + $jobFile + '"')) }
        $sp.RedirectStandardOutput = Join-Path $script:T0.Dirs.Status 'runbook.stdout.txt'; $sp.RedirectStandardError = Join-Path $script:T0.Dirs.Status 'runbook.stderr.txt'
        if ($IsWindows) { $sp.WindowStyle = 'Hidden' }
        $p = Start-Process @sp
        if (-not $p.WaitForExit(240000)) { try { $p.Kill() } catch {}; $res = $null } else { $res = Read-T0Json $resultFile }
        if ($res -and ($res.Status -eq 'SUCCESS' -or $res.Detail -like '*open in Excel*')) { break }
        if (-not $res) { $err = (Get-Content -LiteralPath $sp.RedirectStandardError -Raw -ErrorAction SilentlyContinue); if ($err) { $res = [pscustomobject]@{ Status = 'FAILED'; Detail = "Runbook writer error: $($err.Trim())" } } }
    }
    if (-not $res -or $res.Status -ne 'SUCCESS') {
        $why = if ($res) { $res.Detail } else { 'Runbook writer did not finish within 4 minutes' }
        Send-T0Alert -Title 'Runbook update failed' -Level 'ERROR' -Text $why
        return @{ Status = 'FAILED'; Detail = $why }
    }
    Write-Log "T-0 runbook updated: $($res.Detail) -> $dest" 'SUCCESS'
    foreach ($u in @($res.Rows)) { Write-Host ('  row {0,-3} {1,-62} {2}' -f $u.Row, $u.Task, $u.Status) -ForegroundColor DarkGray }
    if ($Send) { Send-T0Alert -Title 'T-0 runbook updated' -Level 'SUCCESS' -Text "Migration Factory rows filled in the Cutover Tasks sheet ($($res.Detail))." -Facts ([ordered]@{ Workbook = [IO.Path]::GetFileName($dest); CSV = [IO.Path]::GetFileName($res.Csv) }) -Email -Subject "M365 Migration | $($script:CurrentBatch) | T-0 runbook" -Attachments @($dest, $res.Csv) }
    return @{ Status = 'SUCCESS'; Detail = [string]$res.Detail; Outputs = @{ File = $dest; Csv = $res.Csv } }
}


#endregion

#region ---- T-0 menus ----
function Start-T0Run {
    if (-not (Initialize-T0State)) { return }
    Show-T0PlanOverview
    $s = $script:T0.State
    if (-not $s.CommencementSent) {
        Send-T0Alert -Title 'T-0 cutover tasks started' -Level 'START' -Text 'Factory status update: the cutover tasks have started.' -Facts ([ordered]@{ Batch = $script:CurrentBatch; Operator = $script:T0.Identity.Operator; 'Target admin' = $script:T0.Identity.TargetUpn; Mode = $(if ($script:T0.Live) { 'LIVE' } else { 'SIMULATION' }); Steps = $script:T0.Plan.Count }) -Email
        $s.CommencementSent = $true; $s.Commencement = (Get-Date).ToString('o'); Save-T0State
    }
    Invoke-T0Scheduler
    Show-T0Board
    $nodes = $script:T0.State.Nodes
    $open = @($script:T0.Plan | Where-Object { $nodes[$_.Id].Status -notin @('SUCCESS','WARN','SKIPPED') })
    if (-not $open.Count) { Write-Host "`nT-0 complete. Evidence and runbook: $($script:T0.Dirs.T0)" -ForegroundColor Green; return }
    Write-Host "`nT-0 paused - $($open.Count) step(s) open:" -ForegroundColor Yellow
    foreach ($o in $open) { Write-Host ("  {0,-48} {1}  {2}" -f $o.Title, $nodes[$o.Id].Status, $nodes[$o.Id].Detail) -ForegroundColor Yellow }
    Write-Host 'Choose "Start / resume" to continue, or "Verify" for steps marked VERIFY/FAIL.' -ForegroundColor Cyan
}

function Invoke-T0VerifyMenu {
    [void](Initialize-T0State -Quiet)
    $nodes = $script:T0.State.Nodes
    $list = @($script:T0.Plan | Where-Object { $nodes[$_.Id].Status -in @('UNKNOWN','FAILED','BLOCKED','RUNNING','DEFERRED') })
    $legacy = if ($script:T0.Live) { Get-TimelineState 'T-0' } else { @{ Completed = @{} } }
    $canClear = $script:T0.Live -and $legacy.Completed.ContainsKey('CutoverSubmission') -and $nodes['CUTOVER'].Status -notin $script:T0DoneStates
    if (-not $list.Count -and -not $canClear) { Write-Host 'Nothing needs verification.' -ForegroundColor Green; return }
    for ($i = 0; $i -lt $list.Count; $i++) { Write-Host ('{0}. {1} [{2}] {3}' -f ($i + 1), $list[$i].Title, $nodes[$list[$i].Id].Status, $nodes[$list[$i].Id].Detail) }
    $allowed = @('0') + @(1..$list.Count | Where-Object { $list.Count } | ForEach-Object { [string]$_ })
    if ($canClear) { Write-Host "C. Clear the recorded cutover submission ($($legacy.Completed['CutoverSubmission'])) - only after confirming in EXO that Complete-MigrationBatch was NOT accepted" -ForegroundColor Yellow; $allowed += 'C' }
    Write-Host '0. Back'
    $pick = Read-Choice -Prompt 'Select' -Allowed $allowed
    if ($pick -eq '0') { return }
    if ($pick -eq 'C') {
        if ((Read-Host 'Type CLEAR to remove the submission record') -ceq 'CLEAR') { Remove-T0LegacyKey 'CutoverSubmission'; Set-T0Node -Id 'CUTOVER' -Status 'PENDING' -Detail "Submission record cleared by $($script:T0.Identity.Operator)" }
        return
    }
    $def = $list[[int]$pick - 1]
    Write-Host '1. I verified it in the tenant - mark as DONE'
    Write-Host '2. Allow it to run again'
    Write-Host '3. Leave it as is'
    switch (Read-Choice -Prompt 'Action' -Allowed @('1','2','3')) {
        '1' {
            if ((Read-Host 'Type VERIFIED to confirm') -cne 'VERIFIED') { return }
            $nodes[$def.Id].Finished = (Get-Date).ToString('o')
            Set-T0Node -Id $def.Id -Status 'SUCCESS' -Detail ("Verified manually by {0} at {1:dd-MMM HH:mm}" -f $script:T0.Identity.Operator, (Get-Date))
            if ($script:T0.Live -and $def.Id -eq 'REMOVALS') { Set-TimelineActivityState 'T-0' 'Removals' 'SUCCESS' }
            if ($script:T0.Live -and $def.Id -eq 'CUTOVER') { Set-TimelineActivityState 'T-0' 'Cutover' 'SUCCESS' }
            Send-T0Alert -Title "$($def.Title): verified manually" -Level 'SUCCESS' -Text $nodes[$def.Id].Detail
        }
        '2' {
            if ($script:T0.Live -and -not $def.Idempotent) {
                Write-Host 'WARNING: this step changes the tenant. Re-run only after confirming the previous attempt did not complete.' -ForegroundColor Red
                if ((Read-Host 'Type RERUN to allow it') -cne 'RERUN') { return }
                if ($def.Id -eq 'REMOVALS') { Remove-T0LegacyKey 'Removals' }
            }
            Set-T0Node -Id $def.Id -Status 'PENDING' -Detail "Re-run allowed by $($script:T0.Identity.Operator)"
        }
    }
}

function Invoke-T0 {
    # The T-0 engine uses optional keys on step/result hashtables, so strict mode is relaxed for
    # this scope (and everything it calls) only. T-14/T-10/T-4 keep the script-wide strict mode.
    Set-StrictMode -Off
    Initialize-T0Context
    $script:T0ScriptMapCache = $null; Show-T0ScriptMap
    try {
        while ($true) {
            Write-Host "`n========== T-0 CUTOVER ==========" -ForegroundColor Cyan
            if (Test-Path -LiteralPath $script:T0.StatePath) { [void](Initialize-T0State -Quiet); Show-T0Board }
            else { Write-Host "No T-0 run recorded yet for $($script:CurrentBatch)." -ForegroundColor DarkGray }
            Write-Host '1. Start / resume T-0 cutover'
            Write-Host '2. Status board'
            Write-Host '3. Verify or re-run an uncertain step'
            Write-Host '4. Runbook (fill the T-0 runbook now)'
            Write-Host $(if ($Mode -eq 'T0') { '5. Exit' } else { '5. Go back to main timeline' })
            switch (Read-Choice -Prompt 'T-0 option' -Allowed @('1','2','3','4','5')) {
                '1' { Start-T0Run }
                '2' { [void](Initialize-T0State -Quiet); Show-T0PlanOverview; Show-T0Board }
                '3' { Invoke-T0VerifyMenu }
                '4' { $r = Update-T0Runbook -Send; Write-Host $r.Detail -ForegroundColor $(if ($r.Status -eq 'SUCCESS') { 'Green' } else { 'Yellow' }) }
                '5' { return }
            }
        }
    } finally { Clear-T0Context }
}
#endregion


function Invoke-OtherTimeline {
    param([Parameter(Mandatory)][string]$Timeline)
    while ($true) {
        Write-Host "`n========== $Timeline WORKFLOW ==========" -ForegroundColor Cyan
        Write-Host '1. InProgress'
        Write-Host '2. Runbook'
        Write-Host '3. Go back to main timeline'
        $choice = Read-Choice -Prompt "Select $Timeline option" -Allowed @('1','2','3')
        if ($choice -eq '3') { return }
        if ($choice -eq '1') {
            # No rerun/state checking on T-10 or T-4, as explicitly requested.
            [void](Invoke-AvailableSingleStep -Key 'InProgress' -DisplayName "$($Timeline.Replace('-',''))-InProgress")
            Confirm-Runbook -Timeline $Timeline
            Send-ExecutionEmail -Timeline $Timeline
        } elseif ($choice -eq '2') { Confirm-Runbook -Timeline $Timeline; Send-ExecutionEmail -Timeline $Timeline }
    }
}

function Get-T0WorkspaceRoot {
    # T-0 writes logs, status files and a screenshot every 10 s: keep that OFF OneDrive-synced folders
    # (sync locks and "cloud operation" time-outs). Default: C:\M365-T0\Workspaces.
    param($Config)
    $root = [string]$Config.WorkspaceRoot
    if (-not $root) { $root = if ($IsWindows -and (Test-Path -LiteralPath 'C:\')) { 'C:\M365-T0\Workspaces' } else { Join-Path $HOME 'M365-T0-Workspaces' } }
    try { New-Item -ItemType Directory -Path $root -Force -ErrorAction Stop | Out-Null }
    catch { $root = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'M365-T0\Workspaces'; New-Item -ItemType Directory -Path $root -Force | Out-Null }
    if ($root -match '(?i)\\OneDrive') { Write-Host "WARNING: WorkspaceRoot '$root' is inside OneDrive. Sync can lock T-0 files - use a local folder." -ForegroundColor Yellow }
    return $root
}

function Copy-T0LocalFile {
    # Copies a file that may be "online-only" in OneDrive/SharePoint (Files On-Demand): pins it so Windows
    # downloads it ("Always keep on this device"), waits, and retries instead of failing on the cloud time-out.
    param([string]$Source,[string]$Destination)
    if ($IsWindows) { try { & attrib.exe +P -U "$Source" 2>$null | Out-Null } catch {} }
    $delays = @(0, 5, 10, 20, 30, 45)
    $lastError = $null
    foreach ($d in $delays) {
        if ($d) { Write-Host ("  OneDrive is still downloading '{0}' - retrying in {1}s..." -f [IO.Path]::GetFileName($Source), $d) -ForegroundColor DarkYellow; Start-Sleep -Seconds $d }
        try {
            $bytes = [IO.File]::ReadAllBytes($Source)          # forces the download (hydration)
            [IO.File]::WriteAllBytes($Destination, $bytes)
            return $true
        } catch { $lastError = $_.Exception.Message }
    }
    Write-Host "Could not read '$Source' from OneDrive/SharePoint: $lastError" -ForegroundColor Red
    Write-Host 'Fix: in File Explorer right-click the file (or its folder) > "Always keep on this device", wait for the green tick, then press Enter to retry.' -ForegroundColor Yellow
    return $false
}

function Select-T0BatchUserList {
    # Finds the batch user list for this MASS automatically (no file picker) and copies it into the workspace.
    param($Config,[string]$InputDir)
    $existing = @(Get-ChildItem -LiteralPath $InputDir -Filter '*.csv' -File -ErrorAction SilentlyContinue)
    if ($existing.Count -eq 1) { Write-Host "Batch user list (workspace): $($existing[0].Name)" -ForegroundColor Green; return $existing[0].FullName }
    $folder = if ($Config.BatchUserlistFolder) { [string]$Config.BatchUserlistFolder } else { Join-Path $HOME 'NTT DATA EMEAL\1Collab-DataGov-NTTDataNorthAmerica - Documents\Migration Factory - 365\Audit\Batch Userlists' }
    $digits = $script:MassTag -replace '\D', ''
    $found = @()
    if (Test-Path -LiteralPath $folder) {
        $found = @(Get-ChildItem -LiteralPath $folder -Filter '*.csv' -File -Recurse -ErrorAction SilentlyContinue | Where-Object { $_.Name -match "(?i)MASS0*$([int]$digits)(\D|$)" } | Sort-Object LastWriteTime -Descending)
    }
    $pick = $null
    if ($found.Count -eq 1) { $pick = $found[0]; Write-Host "Batch user list found: $($pick.FullName)" -ForegroundColor Green }
    elseif ($found.Count -gt 1) {
        Write-Host "`nBatch user lists for $($script:MassTag) in $folder :" -ForegroundColor Cyan
        for ($i = 0; $i -lt $found.Count; $i++) { Write-Host ('  {0}. {1}   ({2:dd-MMM HH:mm}, {3})' -f ($i + 1), $found[$i].Name, $found[$i].LastWriteTime, (Split-Path $found[$i].DirectoryName -Leaf)) }
        $n = Read-Choice -Prompt 'Select the batch user list for this cutover' -Allowed @(1..$found.Count | ForEach-Object { [string]$_ })
        $pick = $found[[int]$n - 1]
    }
    if (-not $pick) {
        if (-not $ExecuteScripts) {
            $file = Join-Path $InputDir "1ST-$($script:MassTag)-01-T0SIM.csv"
            @(1..6 | ForEach-Object { [pscustomobject][ordered]@{ 'S-UserPrincipalName' = "demo.user0$_@source.example.com"; 'T-UserPrincipalName' = "demo.user0$_@target.example.com"; 'S-Mail' = "demo.user0$_@source.example.com"; 'T-Mail' = "demo.user0$_@target.example.com" } }) | Export-Csv -LiteralPath $file -NoTypeInformation -Encoding utf8
            Write-Host "[SIMULATION] No batch user list for $($script:MassTag) in '$folder' - using 6 fictional users: $file" -ForegroundColor Yellow
            return $file
        }
        Write-Host "No batch user list for $($script:MassTag) found in '$folder' (set BatchUserlistFolder in T0-Config.json)." -ForegroundColor Yellow
        $path = Read-T0Value -Prompt 'Full path of the batch user list CSV' -Pattern '\.csv"?$'
        $pick = Get-Item -LiteralPath $path
    }
    $dest = Join-Path $InputDir $pick.Name
    while (-not (Copy-T0LocalFile -Source $pick.FullName -Destination $dest)) {
        $answer = (Read-Host 'Press Enter to retry, or paste the path of a LOCAL copy of the batch user list').Trim().Trim('"')
        if ($answer) { if (Test-Path -LiteralPath $answer) { $pick = Get-Item -LiteralPath $answer; $dest = Join-Path $InputDir $pick.Name } else { Write-Host 'File not found.' -ForegroundColor Yellow } }
    }
    Write-Host "Batch user list copied locally: $dest" -ForegroundColor Green
    return $dest
}

#region ---- T-0 direct start (default -Mode T0): MASS + batch only, no region / timeline menus ----
function Start-T0Direct {
    Write-Host ''
    Write-Host ('=' * 72) -ForegroundColor Cyan
    Write-Host '  M365 CROSS-TENANT MIGRATION  |  T-0 CUTOVER' -ForegroundColor Cyan
    Write-Host ('=' * 72) -ForegroundColor Cyan
    if ($ExecuteScripts) { Write-Host '  MODE: LIVE - tenant changes are possible after each confirmation.' -ForegroundColor Red }
    else { Write-Host '  MODE: DRY RUN - simulated windows, real prompts and alerts, no tenant commands.' -ForegroundColor Yellow }
    $config = Get-T0Config
    while ($true) {
        $raw = (Read-Host 'MASS number for this cutover (example: 053 or MASS053)').Trim().ToUpperInvariant()
        if ($raw -match '^(?:MASS)?([0-9]{1,8})$') { $script:MassTag = 'MASS' + $Matches[1]; break }
        Write-Host 'Invalid MASS number. Use digits or MASS followed by digits.' -ForegroundColor Yellow
    }
    $script:RegionTag = if ($config.Region) { ([string]$config.Region).ToUpperInvariant() -replace '[^A-Z0-9]', '' } else { 'T0' }
    $script:WorkspaceDate = Get-Date -Format 'yyyyMMdd'
    $baseName = "$($script:MassTag)-$($script:RegionTag)-$($script:WorkspaceDate)"
    # Cutovers can cross midnight: offer the most recent workspace of this MASS, whatever its date.
    $wsRoot = Get-T0WorkspaceRoot -Config $config
    Write-Host "Workspace root (local): $wsRoot" -ForegroundColor DarkGray
    $existing = Get-ChildItem -LiteralPath $wsRoot -Directory -Filter "$($script:MassTag)-$($script:RegionTag)-*" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    $selected = Join-Path $wsRoot $baseName
    if ($existing) {
        Write-Host "Existing T-0 workspace for $($script:MassTag): $($existing.FullName)" -ForegroundColor Yellow
        if ((Read-Choice -Prompt '1. Resume this workspace   2. Start a separate run' -Allowed @('1','2')) -eq '1') { $selected = $existing.FullName }
        elseif (Test-Path -LiteralPath $selected) { $selected = Join-Path $wsRoot "$baseName-$(Get-Date -Format 'HHmmss')" }
    }
    $script:CurrentBatchRoot = $selected
    foreach ($folder in @('01 - Timelines','02 - Logs\System','03 - Scripts Base','04 - Runbooks')) { New-Item -ItemType Directory -Path (Join-Path $selected $folder) -Force | Out-Null }
    foreach ($stage in @('InProgress','Preflight','EXO Reports','Delegations','Screenshots','Removals','Mapping Files','Input')) { New-Item -ItemType Directory -Path (Join-Path $selected "01 - Timelines\T-0\$stage") -Force | Out-Null }
    $script:T0SelectedInput = Select-T0BatchUserList -Config $config -InputDir (Join-Path $selected '01 - Timelines\T-0\Input')
    if ($PSCommandPath -and (Test-Path -LiteralPath $PSCommandPath -PathType Leaf)) { Copy-Item -LiteralPath $PSCommandPath -Destination (Join-Path $selected ('03 - Scripts Base\' + [IO.Path]::GetFileName($PSCommandPath))) -Force }
    Write-Log "T-0 workspace ready: $selected" 'SUCCESS'
    $identityFile = Join-Path $selected '02 - Logs\System\Workspace-Identity.json'
    $defaultBatch = if ($script:T0SelectedInput) { [IO.Path]::GetFileNameWithoutExtension($script:T0SelectedInput) } else { $script:MassTag }
    if (Test-Path -LiteralPath $identityFile) { try { $defaultBatch = (Get-Content -LiteralPath $identityFile -Raw | ConvertFrom-Json).Batch } catch {} }
    $batchName = Read-T0Value -Prompt 'Exchange migration batch name (exact, as in Get-MigrationBatch)' -Default $defaultBatch -Pattern '^[A-Za-z0-9._-]{2,100}$'
    New-BatchWorkspace -BatchName $batchName
    $script:Timeline = 'T-0'
    Invoke-T0
    Write-Host 'Exiting T-0 orchestrator. No further actions will be started.' -ForegroundColor Green
}
#endregion

# --------------------------- Main ---------------------------
try {
    if (-not (Test-Path -LiteralPath $ProjectRoot -PathType Container)) {
        New-Item -ItemType Directory -Path $ProjectRoot -Force | Out-Null
    }
    Initialize-ProjectFolders
    Get-PowerShell7Path | Out-Null
    Initialize-ScriptCatalog
    if ($Mode -eq 'T0') { Start-T0Direct; return }

    Write-Host "`nM365 CROSS-TENANT MIGRATION ORCHESTRATOR" -ForegroundColor Cyan
    Write-Host "Project root: $ProjectRoot"
    Write-Host 'Batch output: Desktop\MASS###-REGION-YYYYMMDD'
    Write-Host 'PowerShell 7.1+ enforced for all child scripts.'
    if ($ExecuteScripts) {
        Write-Host 'MODE: EXECUTION — child scripts may connect to tenant services and modify data.' -ForegroundColor Red
    } else {
        Write-Host 'MODE: SAFE DRY RUN — child scripts will NOT execute; tenant/customer IDs remain unchanged.' -ForegroundColor Yellow
        Write-Host 'T-0 simulation follows the SAME operator approval gates; no real tenant operations run.'
        Write-Host 'To deliberately enable execution later, start with -ExecuteScripts after reviewing every child script.'
    }
    Write-Host 'Type 0 at the main menu to exit.'
    Initialize-MassWorkspace

    while ($true) {
        Write-Host "`n========== SELECT MIGRATION TIMELINE ==========" -ForegroundColor Cyan
        Write-Host '1. T-14'
        Write-Host '2. T-10'
        Write-Host '3. T-4'
        Write-Host '4. T-0'
        Write-Host '0. EXIT'
        $timelineChoice = Read-Choice -Prompt 'Select timeline' -Allowed @('1','2','3','4','0')

        if ($timelineChoice -eq '0') {
            Write-Host 'Exiting Migration Orchestrator. No further actions will be started.' -ForegroundColor Green
            break
        }

        $batchName = Read-Host 'Enter full Exchange migration batch identity (include MASS number)'
        if ([string]::IsNullOrWhiteSpace($batchName)) {
            Write-Log 'Batch name cannot be blank. Returning to main menu.' 'WARN'
            continue
        }
        New-BatchWorkspace -BatchName $batchName

        switch ($timelineChoice) {
            '1' { $script:Timeline='T-14'; Invoke-T14 }
            '2' { $script:Timeline='T-10'; Invoke-OtherTimeline -Timeline 'T-10' }
            '3' { $script:Timeline='T-4'; Invoke-OtherTimeline -Timeline 'T-4' }
            '4' { $script:Timeline='T-0'; Invoke-T0 }
        }

        $back = Read-Choice -Prompt 'Return to the main timeline selection? (Y/N; N exits)' -Allowed @('Y','N')
        if ($back -eq 'N') {
            Write-Host 'Exiting Migration Orchestrator.' -ForegroundColor Green
            break
        }
    }
}
catch {
    Write-Host "`nFATAL ORCHESTRATOR ERROR: $($_.Exception.Message)" -ForegroundColor Red
    if ($script:CurrentBatchRoot) {
        Write-Log "Fatal error: $($_.Exception.Message)" 'ERROR'
        Save-DesktopScreenshot -Label 'Orchestrator' -Status 'FATAL'
        # Do not attempt to send email from the fatal-error handler without explicit approval.
    }
    exit 1
}
finally {
    Write-Host "`nOrchestrator session ended." -ForegroundColor Cyan
}
