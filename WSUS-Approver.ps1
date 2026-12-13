<#
.SYNOPSIS
    Validates WSUS policy configuration and synchronizes a WSUS server.

.DESCRIPTION
    This intermediate version is not production ready. It can synchronize WSUS,
    but policy declination, approval, and restoration are not implemented. It
    returns exit code 50 rather than reporting incomplete policy work as success.
    It never deletes update metadata or content.
    Requires Windows PowerShell 5.1 Desktop in a 64-bit process and the UpdateServices module.
    Diagnostics are written to the logs directory and to the error stream on failure.

.PARAMETER WsusServer
    The WSUS server to connect to (default: 'localhost').

.PARAMETER Port
    The port to use for the WSUS server (default: 8530).

.PARAMETER UseSSL
    Use SSL to connect to the WSUS server.

.PARAMETER AllowedCategories
    Required architecture permissions: X64, X86, ARM64 or IA64. Preview and Beta
    are optional independent release-type permissions, not architectures.

.PARAMETER AllowedLanguages
    Intended language permissions, defaulting to en-us and en-gb. An explicitly
    empty array means all languages. Language filtering is not implemented yet.

.PARAMETER NoSync
    Do not start a new synchronization. An existing synchronization is still awaited.

.PARAMETER AutoApprove
    Request automatic approval. This is not implemented and is rejected.

.PARAMETER IncludeUpgrades
    Request upgrade approval; requires AutoApprove. Approval is not implemented.

.PARAMETER ReevaluateDeclined
    Request reevaluation of declined updates. This is not implemented and is rejected.

.NOTES
    The script logs its actions to a uniquely named log file in the 'logs' directory under its root.
    Its per-execution logs older than 30 days are removed on a best-effort basis at startup.
    Synchronization is enabled by default and is a WSUS write, not a simulation.
    The wait is limited to two hours, polling every ten seconds to limit API load.
    DryRun has been removed; native WhatIf and Confirm are not implemented yet.
    Legacy switches are rejected. Replace Decline* booleans with the allowed
    category list, RestrictToLanguages with AllowedLanguages, and Reset with
    ReevaluateDeclined when restoration becomes available.
    Categories are trimmed and deduplicated case-insensitively; empty entries
    and unsupported names return code 20. IncludeUpgrades requires AutoApprove.
    Use WSUS maintenance tools separately; no update deletion or cleanup is performed.
    Unsupported runtimes are rejected; the script never relaunches itself.
    Exit codes: 0 success; 1 unexpected; 10 OS; 11 edition; 12 version; 13 architecture;
    14 missing WSUS module; 15 module load; 20 parameter configuration; 30 connection;
    31 permissions; 40 synchronization failure; 41 synchronization timeout;
    50 processing unavailable/failure; 51 partial processing failure.
    PowerShell parameter-binding errors occur before the script body and are not logged or
    assigned the script's standardized exit codes.
    Repository: https://github.com/dpo007/WSUS-Approver


.EXAMPLE
    .\WSUS-Approver.ps1 -AllowedCategories X64 -NoSync

    Validates configuration and does not start synchronization. Update processing
    is gated and returns exit code 50.
#>
param (
    [string]$WsusServer = 'localhost',
    [int]$Port = 8530,
    [switch]$UseSSL,
    [string[]]$AllowedCategories,
    [string[]]$AllowedLanguages = @('en-us', 'en-gb'),
    [switch]$NoSync,
    [switch]$AutoApprove,
    [switch]$IncludeUpgrades,
    [switch]$ReevaluateDeclined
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
$script:unrecognizedArguments = @($args)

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
        20 { return 'Check server, port, categories, languages, and incompatible options; see the script help.' }
        30 { return 'Verify the WSUS server name, port, SSL setting, firewall, and server availability.' }
        31 { return 'Retry with an account authorized to read and administer this WSUS server; no write was used as a permission test.' }
        40 { return 'Check WSUS synchronization status and upstream connectivity, then retry.' }
        41 { return 'Check the ongoing WSUS synchronization before retrying; the script did not stop it.' }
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

function Get-EffectivePolicy {
    param (
        [string[]]$Categories,
        [string[]]$Languages,
        [switch]$Approve,
        [switch]$Upgrades
    )

    $validCategories = @('X64', 'X86', 'ARM64', 'IA64', 'Preview', 'Beta')
    $architectures = @('X64', 'X86', 'ARM64', 'IA64')
    $normalizedCategories = @()

    foreach ($category in $Categories) {
        if ([string]::IsNullOrWhiteSpace($category)) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'AllowedCategories cannot contain empty or whitespace-only values.')
        }

        $name = $category.Trim()
        $canonical = $validCategories | Where-Object { $_ -ieq $name } | Select-Object -First 1
        if (-not $canonical) {
            throw (New-ExitCodeException -ExitCode 20 -Message ('Unsupported AllowedCategories value: "{0}".' -f $name))
        }
        if ($normalizedCategories -notcontains $canonical) {
            $normalizedCategories += $canonical
        }
    }

    $allowedArchitectures = @($normalizedCategories | Where-Object { $architectures -contains $_ })
    if ($allowedArchitectures.Count -eq 0) {
        throw (New-ExitCodeException -ExitCode 20 -Message 'AllowedCategories must include at least one architecture: X64, X86, ARM64 or IA64.')
    }

    if ($Upgrades -and -not $Approve) {
        throw (New-ExitCodeException -ExitCode 20 -Message 'IncludeUpgrades requires AutoApprove.')
    }

    $normalizedLanguages = @()
    foreach ($language in $Languages) {
        if ([string]::IsNullOrWhiteSpace($language)) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'AllowedLanguages cannot contain empty or whitespace-only values. Use an empty array to allow all languages.')
        }

        $name = $language.Trim().ToLowerInvariant()
        if ($normalizedLanguages -notcontains $name) {
            $normalizedLanguages += $name
        }
    }

    return @{
        Categories = $normalizedCategories
        Languages = $normalizedLanguages
    }
}

function Assert-SynchronizationDeadline {
    param (
        $Timer,
        [timespan]$Timeout
    )

    if ($Timer.Elapsed -ge $Timeout) {
        throw (New-ExitCodeException -ExitCode 41 -Message 'Synchronization did not complete within two hours. It was not stopped.')
    }
}

function Invoke-WsusSynchronization {
    param (
        [Parameter(Mandatory = $true)]
        $Subscription,
        [switch]$SkipStart,
        [timespan]$Timeout = ([timespan]::FromHours(2)),
        [int]$PollingSeconds = 10
    )

    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $status = [string]$Subscription.GetSynchronizationStatus()
    Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout

    if ($status -eq 'NotProcessing' -and $SkipStart) {
        Log 'NoSync: no synchronization is running; no new synchronization will be started.'
        return
    }

    if ($status -notin @('NotProcessing', 'Running', 'Stopping')) {
        throw (New-ExitCodeException -ExitCode 40 -Message ('Unrecognized synchronization status: {0}.' -f $status))
    }

    # Capture the previous history identity before starting or waiting, so an
    # old successful result cannot be mistaken for this synchronization.
    $previous = $Subscription.GetLastSynchronizationInfo()
    Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
    $previousId = if ($null -ne $previous) { [string]$previous.Id } else { '' }
    $previousResult = if ($null -ne $previous) { [string]$previous.Result } else { '' }
    $startedHere = $false

    if ($status -eq 'NotProcessing') {
        # Another administrator or scheduled job may have started a sync while
        # history was being read. The WSUS start call remains the final arbiter.
        $status = [string]$Subscription.GetSynchronizationStatus()
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
        if ($status -eq 'NotProcessing') {
            Log 'Starting synchronization...'
            Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
            $null = $Subscription.StartSynchronization()
            Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
            $startedHere = $true
        }
    }

    if (-not $startedHere) {
        if ($status -notin @('Running', 'Stopping')) {
            throw (New-ExitCodeException -ExitCode 40 -Message ('Unrecognized synchronization status: {0}.' -f $status))
        }
        Log ('Synchronization is already {0}; waiting without starting another.' -f $status)
    }

    while ($true) {
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout

        $status = [string]$Subscription.GetSynchronizationStatus()
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
        if ($status -eq 'NotProcessing') {
            $result = $Subscription.GetLastSynchronizationInfo()
            Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
            $id = [guid]::Empty
            $hasId = $null -ne $result -and [guid]::TryParse([string]$result.Id, [ref]$id) -and $id -ne [guid]::Empty
            $isNewResult = $hasId -and (
                [string]$result.Id -ne $previousId -or
                (-not $startedHere -and $previousResult -notin @('Succeeded', 'Failed', 'Canceled') -and [string]$result.Result -ne $previousResult)
            )

            if ($isNewResult) {
                if ([string]$result.Result -eq 'Succeeded') {
                    Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
                    Log ('Synchronization succeeded (history ID {0}).' -f $result.Id)
                    return
                }

                throw (New-ExitCodeException -ExitCode 40 -Message (
                    'Synchronization ended with result {0}; WSUS error: {1}; details: {2}' -f
                    $result.Result, $result.Error, $result.ErrorText
                ))
            }

            if (-not $startedHere -and $hasId -and [string]$result.Result -in @('Failed', 'Canceled')) {
                # The record may describe the active sync or an older one. In
                # either case, it is not evidence that the observed sync succeeded.
                throw (New-ExitCodeException -ExitCode 40 -Message (
                    'Could not verify the observed synchronization; the latest history result is {0}; WSUS error: {1}; details: {2}' -f
                    $result.Result, $result.Error, $result.ErrorText
                ))
            }
        }
        elseif ($status -notin @('Running', 'Stopping')) {
            throw (New-ExitCodeException -ExitCode 40 -Message ('Unrecognized synchronization status: {0}.' -f $status))
        }

        $remaining = $Timeout - $timer.Elapsed
        if ($remaining -gt [timespan]::Zero) {
            $sleepMilliseconds = [int][Math]::Min($PollingSeconds * 1000, [Math]::Ceiling($remaining.TotalMilliseconds))
            Start-Sleep -Milliseconds $sleepMilliseconds
        }
    }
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

        # Basic scripts otherwise collect unknown switches in $args, which
        # could silently turn an old DryRun or WhatIf invocation into a write.
        if ($script:unrecognizedArguments.Count -gt 0) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'Unrecognized arguments or legacy parameters were supplied. DryRun, WhatIf, and Confirm are not supported; see the migration guidance.')
        }

        if ([string]::IsNullOrWhiteSpace($WsusServer) -or $Port -lt 1 -or $Port -gt 65535) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'WSUS server and port configuration is invalid.')
        }

        $policy = Get-EffectivePolicy -Categories $AllowedCategories -Languages $AllowedLanguages `
            -Approve:$AutoApprove -Upgrades:$IncludeUpgrades
        $languageSummary = if ($policy.Languages.Count -eq 0) { 'all languages' } else { $policy.Languages -join ', ' }
        Log ('Effective configuration: server={0}; port={1}; SSL={2}; categories={3}; languages={4}' -f
            $WsusServer, $Port, $UseSSL.IsPresent, ($policy.Categories -join ', '), $languageSummary)
        Log ('Policy: synchronization={0}; policy declination=enabled but unavailable; auto-approval={1}; upgrades={2}; reevaluation={3}' -f
            (-not $NoSync), $AutoApprove.IsPresent, $IncludeUpgrades.IsPresent, $ReevaluateDeclined.IsPresent)

        $runtimeResult = Test-RuntimePrerequisites -Runtime $runtime
        if ($runtimeResult.ExitCode -ne 0) {
            throw (New-ExitCodeException -ExitCode $runtimeResult.ExitCode -Message $runtimeResult.Message)
        }

        if ($AutoApprove -or $ReevaluateDeclined) {
            $unavailable = @()
            if ($AutoApprove) {
                $unavailable += 'AutoApprove'
            }
            if ($ReevaluateDeclined) {
                $unavailable += 'ReevaluateDeclined'
            }
            throw (New-ExitCodeException -ExitCode 50 -Message (
                '{0} not implemented; no synchronization or update processing was attempted.' -f ($unavailable -join ' and ')
            ))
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
            $subscription = $wsus.GetSubscription()
        }
        catch {
            if (Test-PermissionFailure -Exception $_.Exception) {
                throw (New-ExitCodeException -ExitCode 31 -Message 'The current account does not have the required WSUS read permissions.' -InnerException $_.Exception)
            }

            throw
        }

        $script:currentStage = 'synchronization'
        Invoke-WsusSynchronization -Subscription $subscription -SkipStart:$NoSync

        $script:currentStage = 'processing'
        throw (New-ExitCodeException -ExitCode 50 -Message 'Policy-based update processing is not implemented; no updates were declined, approved, restored, or deleted.')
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