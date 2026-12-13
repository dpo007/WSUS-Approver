<#
.SYNOPSIS
    Automates the approval and declination of updates in a WSUS (Windows Server Update Services) server.

.DESCRIPTION
    This script connects to a WSUS server and processes updates based on specified parameters.
    It can approve or decline updates, handle license agreements, and log actions to a file.
    It manages update policy only; declining updates does not guarantee immediate cleanup.
    Use WSUS maintenance tools separately to manage update metadata and content.
    Requires Windows PowerShell 5.1 Desktop in a 64-bit process and the UpdateServices module.
    Diagnostics are written to the logs directory and to the error stream on failure.

.PARAMETER WsusServer
    The WSUS server to connect to (default: 'localhost').

.PARAMETER Port
    The port to use for the WSUS server (default: 8530).

.PARAMETER UseSSL
    Use SSL to connect to the WSUS server.

.PARAMETER NoSync
    Do not synchronize updates before processing.

.PARAMETER Reset
    Include previously declined updates in processing; this does not delete update metadata.

.PARAMETER DryRun
    Skip update changes. Synchronization may still start unless NoSync is also specified.

.PARAMETER DeclineOnly
    Only decline updates, do not approve any. Declining does not delete update metadata or content.

.PARAMETER IncludeUpgrades
    Include upgrade classifications in the approval process.

.PARAMETER DeclineIA64
    Decline IA64 updates (default: $true).

.PARAMETER DeclineARM64
    Decline ARM64 updates (default: $true).

.PARAMETER DeclineX86
    Decline x86 updates (default: $true).

.PARAMETER DeclineX64
    Decline x64 updates (default: $false).

.PARAMETER DeclinePreview
    Decline preview updates (default: $true).

.PARAMETER DeclineBeta
    Decline beta updates (default: $true).

.PARAMETER RestrictToLanguages
    Only keep updates for specified languages/locales (default: @('en-us', 'en-gb')).

.NOTES
    The script logs its actions to a uniquely named log file in the 'logs' directory under its root.
    Its per-execution logs older than 30 days are removed on a best-effort basis at startup.
    Superseded and expired updates are declined after new updates are approved.
    This script does not delete update metadata or content, perform database maintenance, or run cleanup tools.
    Declining an update does not guarantee that WSUS will immediately clean it up.
    Unsupported runtimes are rejected; the script never relaunches itself.
    Exit codes: 0 success; 1 unexpected; 10 OS; 11 edition; 12 version; 13 architecture;
    14 missing WSUS module; 15 module load; 20 parameter configuration; 30 connection;
    31 permissions; 40 synchronization; 50 processing; 51 partial processing.
    Code 41 (synchronization timeout) is reserved for a future issue.
    PowerShell parameter-binding errors occur before the script body and are not logged or
    assigned the script's standardized exit codes.
    Repository: https://github.com/dpo007/WSUS-Approver


.EXAMPLE
    .\WSUS-Approver.ps1 -WsusServer 'wsus-server' -Port 8531 -UseSSL -DryRun

    Connects to the specified WSUS server using SSL on port 8531 and performs a dry run of the update approval process.
#>
param (
    [string]$WsusServer = 'localhost',
    [int]$Port = 8530,
    [switch]$UseSSL,
    [switch]$NoSync,
    [switch]$Reset,
    [switch]$DryRun,
    [switch]$DeclineOnly,
    [switch]$IncludeUpgrades,
    [bool]$DeclineIA64 = $true,
    [bool]$DeclineARM64 = $true,
    [bool]$DeclineX86 = $true,
    [bool]$DeclineX64 = $false,
    [bool]$DeclinePreview = $true,
    [bool]$DeclineBeta = $true,
    [string[]]$RestrictToLanguages = @('en-us', 'en-gb') # Only these languages/locales will be kept
)

# All runtime and WSUS work is gated behind the preflight below. Keep this bootstrap
# parseable in both Windows PowerShell 5.1 and PowerShell 7.
$ErrorActionPreference = 'Stop'

# The timestamp makes logs easy to find; the GUID prevents simultaneous runs
# from overwriting one another.
$script:logFolder = Join-Path $PSScriptRoot 'logs'
$script:logFile = Join-Path $script:logFolder (
    'wsus-approver_{0}_{1}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss_fff'), [guid]::NewGuid().ToString('N')
)
$script:diagnosticsLogAvailable = $false
$script:currentStage = 'startup'
$script:mutationAttempted = $false

#region Function Definitions
function Log {
    param (
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [System.ConsoleColor]$ForegroundColor = [System.ConsoleColor]::Gray
    )

    $timestamp = Get-Date -Format 's'
    $logEntry = '{0} :: {1}' -f $timestamp, $Message

    Write-Host ('{0} :: ' -f $timestamp) -NoNewline
    Write-Host $Message -ForegroundColor $ForegroundColor

    if ($script:diagnosticsLogAvailable) {
        try {
            Add-Content -Path $script:logFile -Value $logEntry -Encoding UTF8 -ErrorAction Stop
        }
        catch {
            # Stop attempting file writes after the first failure, but keep
            # sending this and subsequent messages to standard error.
            $script:diagnosticsLogAvailable = $false
            [System.Console]::Error.WriteLine(
                ('WSUS-Approver could not continue writing its diagnostic log at "{0}": {1}' -f
                    $script:logFile, $_.Exception.Message)
            )
            [System.Console]::Error.WriteLine($logEntry)
        }
    }
    else {
        [System.Console]::Error.WriteLine($logEntry)
    }
}

function Get-RuntimeInformation {
    return @{
        IsWindows = [System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT
        OSDescription = [System.Environment]::OSVersion.VersionString
        Edition = [string]$PSVersionTable.PSEdition
        Version = [version]$PSVersionTable.PSVersion
        Is64Bit = [System.Environment]::Is64BitProcess
    }
}

function Test-RuntimePrerequisites {
    param (
        [hashtable]$Runtime = (Get-RuntimeInformation)
    )

    if (-not $Runtime.IsWindows) {
        return @{ ExitCode = 10; Message = 'WSUS-Approver requires Windows.' }
    }

    if ($Runtime.Edition -ne 'Desktop') {
        return @{ ExitCode = 11; Message = 'WSUS-Approver requires Windows PowerShell Desktop edition.' }
    }

    if ($Runtime.Version.Major -ne 5 -or $Runtime.Version.Minor -ne 1) {
        return @{ ExitCode = 12; Message = 'WSUS-Approver requires Windows PowerShell 5.1.' }
    }

    if (-not $Runtime.Is64Bit) {
        return @{ ExitCode = 13; Message = 'WSUS-Approver requires a 64-bit PowerShell process.' }
    }

    return @{ ExitCode = 0; Message = '' }
}

function New-ExitCodeException {
    param (
        [Parameter(Mandatory = $true)]
        [int]$ExitCode,
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [System.Exception]$InnerException
    )

    # Attach the intended exit code without losing the original exception.
    # The central catch block reads this value when reporting the failure.
    $exception = New-Object System.Exception($Message, $InnerException)
    $exception.Data['ExitCode'] = $ExitCode
    return $exception
}

function Test-PermissionFailure {
    param (
        [Parameter(Mandatory = $true)]
        [System.Exception]$Exception
    )

    # WSUS and PowerShell can wrap the original permission exception in one or
    # more inner exceptions, so inspect the entire chain.
    $currentException = $Exception
    while ($null -ne $currentException) {
        if ($currentException -is [System.UnauthorizedAccessException] -or
            $currentException -is [System.Security.SecurityException] -or
            $currentException.Message -match '(?i)access denied|unauthori[sz]ed|not authorized|insufficient permissions') {
            return $true
        }

        $currentException = $currentException.InnerException
    }

    return $false
}

function Get-ExitCodeRemediation {
    param (
        [Parameter(Mandatory = $true)]
        [int]$ExitCode
    )

    switch ($ExitCode) {
        1 { return 'Review the complete exception details in the diagnostic log and resolve the reported failure.' }
        10 { return 'Run this script on a Windows computer with the WSUS administration tools installed.' }
        11 { return 'Start the script with Windows PowerShell 5.1 (powershell.exe); it will not relaunch itself.' }
        12 { return 'Use Windows PowerShell 5.1. PowerShell 7 and other versions are not supported.' }
        13 { return 'Start a 64-bit Windows PowerShell process.' }
        14 { return 'Install the WSUS Administration Console and its UpdateServices PowerShell module.' }
        15 { return 'Repair or reinstall the WSUS Administration Console, then retry the script.' }
        20 { return 'Check that WsusServer is not empty and Port is between 1 and 65535.' }
        30 { return 'Verify the WSUS server name, port, SSL setting, firewall, and server availability.' }
        31 { return 'Retry with an account authorized to read and administer this WSUS server; no write was used as a permission test.' }
        40 { return 'Check WSUS synchronization status and upstream connectivity, then retry.' }
        50 { return 'Review the diagnostic log and WSUS state before retrying update processing.' }
        51 { return 'Some update changes may have completed. Review the diagnostic log and WSUS state before retrying.' }
        default { return 'Review the diagnostic log and correct the reported problem before retrying.' }
    }
}

function Start-DiagnosticLogging {
    try {
        if (-not (Test-Path -LiteralPath $script:logFolder)) {
            New-Item -ItemType Directory -Path $script:logFolder -Force -ErrorAction Stop | Out-Null
        }

        New-Item -ItemType File -Path $script:logFile -ErrorAction Stop | Out-Null
        $script:diagnosticsLogAvailable = $true
    }
    catch {
        $script:diagnosticsLogAvailable = $false
        [System.Console]::Error.WriteLine(
            ('WSUS-Approver could not initialize its diagnostic log at "{0}": {1}' -f
                $script:logFile, $_.Exception.Message)
        )
        [System.Console]::Error.WriteLine(
            'Check that the current account can create and write files in the script logs directory.'
        )
    }
}

function Remove-ExpiredDiagnosticLogs {
    try {
        $cutoff = [DateTime]::UtcNow.AddDays(-30)
        $logFiles = Get-ChildItem -LiteralPath $script:logFolder -Filter 'wsus-approver_*.log' -File -ErrorAction Stop

        foreach ($file in $logFiles) {
            # Match only this script's current log filename format. Leave
            # unrelated files, legacy logs, and the active log untouched.
            if ($file.Name -match '^wsus-approver_\d{8}_\d{6}_\d{3}_[0-9a-f]{32}\.log$' -and
                $file.FullName -ne $script:logFile -and $file.LastWriteTimeUtc -lt $cutoff) {
                try {
                    $null = Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop
                }
                catch {
                    # A locked or inaccessible old log must not stop the run.
                    Log ('Could not remove expired diagnostic log "{0}": {1}' -f $file.FullName, $_.Exception.Message) -ForegroundColor Yellow
                }
            }
        }
    }
    catch {
        Log ('Could not enumerate diagnostic logs for retention: {0}' -f $_.Exception.Message) -ForegroundColor Yellow
    }
}

function Write-FailureDiagnostic {
    param (
        [Parameter(Mandatory = $true)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord,
        [Parameter(Mandatory = $true)]
        [int]$ExitCode
    )

    $message = 'Failure (exit code {0}): {1}' -f $ExitCode, $ErrorRecord.Exception.Message
    Log $message -ForegroundColor Red
    Write-Error -Message $message -ErrorId 'WSUSApprover.Failure' -ErrorAction Continue
    Log ('Exception type: {0}' -f $ErrorRecord.Exception.GetType().FullName) -ForegroundColor Red
    Log ('Exception details: {0}' -f $ErrorRecord.Exception.ToString()) -ForegroundColor Red
    Log ('Remediation: {0}' -f (Get-ExitCodeRemediation -ExitCode $ExitCode)) -ForegroundColor Yellow
}

function TestUpdateTitleLanguageMatch {
    param (
        [string]$Title,
        [string[]]$AllLocales,
        [string[]]$RestrictToLanguages
    )

    # The joined values form an OR regex. Decline only when a title mentions
    # a known locale but none of the allowed locales.
    $matchesLocale = $Title -imatch ($AllLocales -join "|")
    $matchesRestricted = $Title -imatch ($RestrictToLanguages -join "|")

    return $matchesLocale -and -not $matchesRestricted
}
#endregion Function Definitions

#################
# Main Entry Point
###################
function Invoke-WSUSApprover {
    $exitCode = 0
    $script:currentStage = 'startup'
    $script:mutationAttempted = $false

    # Initialize logging before validation so unsupported runtimes can explain
    # why they cannot run. Logging itself falls back to standard error.
    Start-DiagnosticLogging

    try {
        $runtime = Get-RuntimeInformation
        Log ('Environment: OS={0}; Edition={1}; PowerShell={2}; 64-bit process={3}' -f
            $runtime.OSDescription, $runtime.Edition, $runtime.Version, $runtime.Is64Bit)
        Log ('Diagnostic log: {0}' -f $script:logFile)

        if ($script:diagnosticsLogAvailable) {
            Remove-ExpiredDiagnosticLogs
        }

        $runtimeResult = Test-RuntimePrerequisites -Runtime $runtime
        if ($runtimeResult.ExitCode -ne 0) {
            throw (New-ExitCodeException -ExitCode $runtimeResult.ExitCode -Message $runtimeResult.Message)
        }

        if ([string]::IsNullOrWhiteSpace($WsusServer) -or $Port -lt 1 -or $Port -gt 65535) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'WSUS server and port configuration is invalid.')
        }

        $script:currentStage = 'module'
        if (-not (Get-Module -ListAvailable -Name UpdateServices)) {
            throw (New-ExitCodeException -ExitCode 14 -Message 'The UpdateServices PowerShell module is not installed or available.')
        }

        try {
            $null = Import-Module UpdateServices -ErrorAction Stop
        }
        catch {
            throw (New-ExitCodeException -ExitCode 15 -Message 'The UpdateServices PowerShell module could not be imported.' -InnerException $_.Exception)
        }

        $script:currentStage = 'connection'
        try {
            $wsus = Get-WsusServer -Name $WsusServer -PortNumber $Port -UseSsl:$UseSSL -ErrorAction Stop
        }
        catch {
            if (Test-PermissionFailure -Exception $_.Exception) {
                throw (New-ExitCodeException -ExitCode 31 -Message 'The current account is not authorized to connect to the WSUS server.' -InnerException $_.Exception)
            }

            throw (New-ExitCodeException -ExitCode 30 -Message 'Could not connect to the WSUS server.' -InnerException $_.Exception)
        }

        # These existing read operations can reveal permission failures without
        # making a write solely to test the account's access.
        $script:currentStage = 'permissions'
        try {
            $approve_group = 'All Computers'
            $group = $wsus.GetComputerTargetGroups() | Where-Object { $_.Name -eq $approve_group }
            $subscription = $wsus.GetSubscription()
        }
        catch {
            if (Test-PermissionFailure -Exception $_.Exception) {
                throw (New-ExitCodeException -ExitCode 31 -Message 'The current account does not have the required WSUS read permissions.' -InnerException $_.Exception)
            }

            throw
        }

        $approve_classifications = @(
            'Critical Updates',
            'Definition Updates',
            'Drivers',
            'Feature Packs',
            'Security Updates',
            'Service Packs',
            'Tools',
            'Update Rollups',
            'Updates'
        )
        if ($IncludeUpgrades) {
            $approve_classifications += 'Upgrades'
        }

        [string[]]$allLocales = [System.Globalization.CultureInfo]::GetCultures(
            [System.Globalization.CultureTypes]::AllCultures
        ) | Where-Object { $_.Name -match '-' } | Select-Object -ExpandProperty Name

        #region Output script parameter choices
        if ($DryRun) {
            Log ('{0} DryRun flag set, no update changes will be made.' -f [char]0x2713) -ForegroundColor Yellow
        }

        if ($NoSync) {
            Log ('{0} NoSync flag set, no synchronization will be performed.' -f [char]0x2713) -ForegroundColor Yellow
        }

        if ($IncludeUpgrades) {
            Log ('{0} IncludeUpgrades flag set, "Upgrades" classification will be included in the processing.' -f [char]0x2713) -ForegroundColor Yellow
        }

        if ($DeclineOnly) {
            Log ('{0} DeclineOnly flag set, only declining updates, no approvals will be made.' -f [char]0x2713) -ForegroundColor Yellow
        }

        if ($Reset) {
            Log ('{0} Reset flag set, the update list will be reset before processing.' -f [char]0x2713) -ForegroundColor Yellow
        }
        #endregion Output script parameter choices

        $script:currentStage = 'synchronization'
        if (-not $NoSync -and $subscription.GetSynchronizationStatus() -eq 'NotProcessing') {
            Log 'Starting synchronization...'

            # Discard WSUS method results: the only success-stream output from
            # Invoke-WSUSApprover must be its integer exit code.
            $null = $subscription.StartSynchronization()
        }

        # NoSync prevents starting a new synchronization, but an existing one
        # must still finish before updates are processed.
        while ($subscription.GetSynchronizationStatus() -ne 'NotProcessing') {
            Log ('{0} Waiting for synchronization to finish...' -f [char]0x2514) -ForegroundColor DarkGray
            Start-Sleep -Seconds 10
        }

        $script:currentStage = 'processing'
        if ($Reset) {
            Log 'Resetting update list...'
            $updates = $wsus.GetUpdates()
        }
        else {
            Log 'Refreshing update list...'
            $updates = $wsus.GetUpdates() | Where-Object { -not $_.IsDeclined }
        }

        Log 'Processing updates...'
        foreach ($update in $updates) {
            # Evaluate the decline rules in order; a matching rule takes
            # precedence over approval for this update.
            switch ($true) {
                { $DeclineIA64 -and ($update.Title -match 'ia64|itanium' -or $update.LegacyName -match 'ia64|itanium') } {
                    Log ('Declining {0} [ia64]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $DeclineARM64 -and $update.Title -match 'arm64' } {
                    Log ('Declining {0} [arm64]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $DeclineX86 -and $update.Title -match 'x86' } {
                    Log ('Declining {0} [x86]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $DeclineX64 -and $update.Title -match 'x64' } {
                    Log ('Declining {0} [x64]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $DeclinePreview -and $update.Title -match 'preview' } {
                    Log ('Declining {0} [preview]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $DeclineBeta -and ($update.IsBeta -or $update.Title -match 'beta') } {
                    Log ('Declining {0} [beta]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $RestrictToLanguages.Count -gt 0 -and (TestUpdateTitleLanguageMatch -Title $update.Title -AllLocales $allLocales -RestrictToLanguages $RestrictToLanguages) } {
                    Log ('Declining {0} [language]' -f $update.Title) -ForegroundColor Red

                    if (-not $DryRun) {
                        $script:mutationAttempted = $true
                        $null = $update.Decline()
                    }

                    break
                }

                { $update.IsSuperseded -or $update.PublicationState -eq 'Expired' } {
                    # Handle these after the approval pass, not before it.
                    continue
                }

                { -not $update.IsApproved -and -not $DeclineOnly } {
                    if ($update.IsWsusInfrastructureUpdate -or $approve_classifications.Contains($update.UpdateClassificationTitle)) {
                        if ($update.RequiresLicenseAgreementAcceptance) {
                            Log ('Accepting license agreement for {0}' -f $update.Title) -ForegroundColor DarkCyan

                            if (-not $DryRun) {
                                $script:mutationAttempted = $true
                                $null = $update.AcceptLicenseAgreement()
                            }
                        }

                        Log ('Approving {0}' -f $update.Title) -ForegroundColor Green

                        if (-not $DryRun) {
                            $script:mutationAttempted = $true
                            $null = $update.Approve('Install', $group)
                        }
                    }
                }
            }
        }

        # Refresh after approvals so that superseded updates are declined only
        # after their replacements have had an opportunity to be approved.
        Log 'Refreshing update list...'
        $updates = $wsus.GetUpdates() | Where-Object { -not $_.IsDeclined }

        Log 'Declining superseded and expired updates...'
        $updates | ForEach-Object {
            if ($_.IsSuperseded) {
                Log ('Declining {0} [superseded]' -f $_.Title) -ForegroundColor Red

                if (-not $DryRun) {
                    $script:mutationAttempted = $true
                    $null = $_.Decline()
                }
            }
            elseif ($_.IsSuperseded -or $_.PublicationState -eq 'Expired') {
                Log ('Declining {0} [expired]' -f $_.Title) -ForegroundColor Red

                if (-not $DryRun) {
                    $script:mutationAttempted = $true
                    $null = $_.Decline()
                }
            }
        }

        Log 'Processing complete.' -ForegroundColor DarkGreen
    }
    catch {
        $errorRecord = $_

        # Prefer an explicit preflight code. For later failures, the stage and
        # whether a write was attempted determine how safely the run can retry.
        # The flag is set before each write because a failed WSUS call may have
        # changed server state even if it did not return successfully.
        if ($errorRecord.Exception.Data.Contains('ExitCode')) {
            $exitCode = [int]$errorRecord.Exception.Data['ExitCode']
        }
        elseif (Test-PermissionFailure -Exception $errorRecord.Exception) {
            if ($script:currentStage -eq 'processing' -and $script:mutationAttempted) {
                $exitCode = 51
            }
            else {
                $exitCode = 31
            }
        }
        else {
            switch ($script:currentStage) {
                'synchronization' { $exitCode = 40 }
                'processing' {
                    if ($script:mutationAttempted) {
                        $exitCode = 51
                    }
                    else {
                        $exitCode = 50
                    }
                }
                { $_ -in @('connection', 'permissions') } { $exitCode = 30 }
                default { $exitCode = 1 }
            }
        }

        Write-FailureDiagnostic -ErrorRecord $errorRecord -ExitCode $exitCode
    }
    finally {
        Log ('Exit code: {0}' -f $exitCode)
    }

    return $exitCode
}

# Dot-sourcing defines the functions without running the script, which lets
# tests exercise them directly. A normal invocation exits with the result.
if ($MyInvocation.InvocationName -ne '.') {
    exit (Invoke-WSUSApprover)
}