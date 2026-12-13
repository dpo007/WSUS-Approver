<#
.SYNOPSIS
    Validates WSUS policy configuration and synchronizes a WSUS server.

.DESCRIPTION
    This intermediate version is not production ready. It can synchronize WSUS,
    but policy declination, approval, and restoration are not implemented. It
    reads the current subscription after synchronization handling. The internal
    subscription evaluator requires a selected classification and at least one
    selected product (directly or through its family or company). Unresolved
    metadata and WSUS infrastructure updates are preserved for review. The
    internal category evaluator checks release permissions before host
    architecture, uses WSUS metadata for bounded catalogue inferences, and
    preserves uncertainty. This command does not run either evaluator against
    the catalogue or simulate update policy. It returns exit code 50 rather
    than reporting incomplete policy work as success.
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
    The internal evaluator requires both permissions when both types apply.
    Host applicability is distinct from a package's binary architecture.
    Verified architecture-neutral packages do not require a particular host
    architecture. Unresolved evidence is preserved for review, not accepted
    as production or neutral. Runtime update processing is still gated.

.PARAMETER AllowedLanguages
    Intended language permissions, defaulting to en-us and en-gb. An explicitly
    empty array means all languages. Language filtering is not implemented yet.

.PARAMETER NoSync
    Do not start a new synchronization. An existing synchronization is still awaited.

.PARAMETER WhatIf
    Report proposed WSUS mutations without performing them. Existing
    synchronizations are still awaited; policy simulation is not implemented.

.PARAMETER Confirm
    Request native PowerShell confirmation before WSUS mutations.

.PARAMETER AutoApprove
    Request automatic approval. This is not implemented and is rejected.

.PARAMETER IncludeUpgrades
    Request upgrade approval; requires AutoApprove. Approval is not implemented.

.PARAMETER ReevaluateDeclined
    Request reevaluation of declined updates. This is not implemented and is rejected.

.NOTES
    The script logs its actions to a uniquely named log file in the 'logs' directory under its root.
    Its per-execution logs older than 30 days are removed on a best-effort basis at startup.
    Synchronization is enabled by default and is a WSUS write. -WhatIf prevents
    a new synchronization and any future update mutations; local diagnostics
    and log retention still run. If synchronization is already active, it is
    not started or stopped, and the script waits for it to finish.
    Any future policy simulation will use the current WSUS catalogue, not
    hypothetical updates from a synchronization this run did not start.
    Update policy simulation is not implemented.
    The wait is limited to two hours, polling every ten seconds to limit API load.
    Native -Confirm requests confirmation; the default ConfirmPreference does
    not prompt for this medium-impact operation during ordinary unattended runs.
    A lower ConfirmPreference can prompt even when -Confirm is not specified.
    DryRun is obsolete; use -WhatIf to suppress WSUS writes.
    Legacy switches are rejected. Replace Decline* booleans with the allowed
    category list, RestrictToLanguages with AllowedLanguages, and Reset with
    ReevaluateDeclined when restoration becomes available.
    Categories are trimmed and deduplicated case-insensitively; empty entries
    and unsupported names return code 20. IncludeUpgrades requires AutoApprove.
    Use WSUS maintenance tools separately; no update deletion or cleanup is performed.
    Unsupported runtimes are rejected; the script never relaunches itself.
    Invalid or obsolete parameter names are rejected by PowerShell's native
    parameter binder before the script body runs, so those errors are not
    logged and do not receive a standardized exit code. This includes DryRun.
    Exit codes: 0 success; 1 unexpected; 10 OS; 11 edition; 12 version; 13 architecture;
    14 missing WSUS module; 15 module load; 20 parameter configuration; 30 connection;
    31 permissions; 40 synchronization failure; 41 synchronization timeout;
    50 processing unavailable/failure; 51 partial processing failure.
    PowerShell parameter-binding errors occur before the script body and are not logged or
    assigned the script's standardized exit codes.
    Repository: https://github.com/dpo007/WSUS-Approver


.EXAMPLE
    .\WSUS-Approver.ps1 -AllowedCategories X64

    Starts synchronization if idle. Update processing remains gated and returns
    exit code 50.

.EXAMPLE
    .\WSUS-Approver.ps1 -AllowedCategories X64 -WhatIf

    Reports the proposed synchronization but does not start it. The existing
    catalogue is used; policy simulation is not yet implemented.

.EXAMPLE
    .\WSUS-Approver.ps1 -AllowedCategories X64 -Confirm

    Requests native PowerShell confirmation before starting synchronization.

.EXAMPLE
    .\WSUS-Approver.ps1 -AllowedCategories X64, Beta -NoSync

    Configures X64 host and Beta permissions, not Preview. Skips a new
    synchronization and still stops at the exit-code-50 policy gate.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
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
            [System.IO.File]::AppendAllText(
                $script:logFile,
                ($logEntry + [Environment]::NewLine),
                [System.Text.Encoding]::UTF8
            )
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
        $null = [System.IO.Directory]::CreateDirectory($script:logFolder)
        $logStream = [System.IO.File]::Create($script:logFile)
        $logStream.Dispose()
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
                    [System.IO.File]::Delete($file.FullName)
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

    if ($script:currentStage -eq 'synchronization') {
        $message = 'Failed synchronization operation (exit code {0}): {1}' -f
            $ExitCode, $ErrorRecord.Exception.Message
    }
    else {
        $message = 'Failure (exit code {0}): {1}' -f $ExitCode, $ErrorRecord.Exception.Message
    }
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

function Get-WsusSubscriptionSelection {
    param ($Wsus)

    # ISubscription captures selections when obtained; synchronization may
    # have taken hours since the instance used for the preflight was opened.
    $read = 'current subscription'
    try {
        $subscription = $Wsus.GetSubscription()
        $read = 'selected product categories'
        $categories = $subscription.GetUpdateCategories()
        $read = 'selected classifications'
        $classifications = $subscription.GetUpdateClassifications()
    }
    catch {
        throw [System.InvalidOperationException]::new(
            ('Could not read WSUS {0}.' -f $read), $_.Exception
        )
    }

    if ($null -eq $categories -or $null -eq $classifications) {
        throw 'WSUS did not return both subscription selection collections.'
    }

    $categoryTypes = @{}
    $productPathTypes = @('Product')
    foreach ($category in $categories) {
        $id = $category.Id
        $type = [string]$category.Type
        if ($id -isnot [guid] -or $id -eq [guid]::Empty -or $type -notin @('Product', 'ProductFamily', 'Company')) {
            throw 'WSUS returned an invalid selected product category identity or type.'
        }
        if ($categoryTypes.ContainsKey($id) -and $categoryTypes[$id] -ne $type) {
            throw ('WSUS returned conflicting types for selected product category {0}.' -f $id)
        }
        $categoryTypes[$id] = $type
    }
    if ($categoryTypes.Values -contains 'Company') {
        $productPathTypes += 'ProductFamily', 'Company'
    }
    elseif ($categoryTypes.Values -contains 'ProductFamily') {
        $productPathTypes += 'ProductFamily'
    }

    $classificationIds = @{}
    foreach ($classification in $classifications) {
        $id = $classification.Id
        if ($id -isnot [guid] -or $id -eq [guid]::Empty) {
            throw 'WSUS returned an invalid selected classification identity.'
        }
        $classificationIds[$id] = $true
    }

    return @{
        CategoryTypes = $categoryTypes
        ClassificationIds = $classificationIds
        ProductPathTypes = $productPathTypes
    }
}

function Get-WsusUpdateSubscriptionMetadata {
    param (
        $Update,
        [hashtable]$Selection
    )

    $classification = $null
    $productPaths = @()
    $isInfrastructure = $null
    $missingObject = $null

    try {
        $read = 'classification'
        $classification = $Update.GetUpdateClassification()
        $read = 'product associations'
        $products = $Update.GetUpdateCategories()
        $read = 'product category ancestry'
        foreach ($product in $products) {
            $category = $product
            $path = @()
            foreach ($expectedType in $Selection.ProductPathTypes) {
                if ($null -eq $category) {
                    break
                }
                $path += [pscustomobject]@{ Id = $category.Id; Type = [string]$category.Type }
                if ($category.Type -ne $expectedType -or $expectedType -eq $Selection.ProductPathTypes[-1]) {
                    break
                }
                $category = $category.GetParentUpdateCategory()
            }
            $productPaths += [pscustomobject]@{ Categories = $path }
        }

        $read = 'infrastructure status'
        $isInfrastructure = $Update.IsWsusInfrastructureUpdate
    }
    catch {
        # PowerShell can wrap the WSUS exception more than once, so a typed
        # catch is not enough. Handle only the documented underlying cause.
        $cause = $_.Exception.GetBaseException()
        if ($cause.GetType().FullName -ne 'Microsoft.UpdateServices.Administration.WsusObjectNotFoundException') {
            throw
        }

        $missingObject = [pscustomobject]@{ Read = $read; Message = $cause.Message }
    }

    return [pscustomobject]@{
        ClassificationId = $classification.Id
        ProductPaths = $productPaths
        IsInfrastructure = $isInfrastructure
        MissingObject = $missingObject
    }
}

function New-PolicyFinding {
    param (
        [ValidateSet('Eligible', 'Ineligible', 'Indeterminate')]
        [string]$Status,
        [string[]]$Reasons,
        [hashtable]$Evidence
    )

    return [pscustomobject]@{ Status = $Status; Reasons = $Reasons; Evidence = $Evidence }
}

function Get-SubscriptionEligibility {
    param (
        [hashtable]$Selection,
        $Metadata
    )

    $reasons = @()
    $uncertain = $false
    if ($null -ne $Metadata.MissingObject) {
        $reasons += ('A WSUS object was not found while reading {0}; preserve for review.' -f $Metadata.MissingObject.Read)
        $uncertain = $true
    }

    $classificationSelected = $false
    $classificationId = $Metadata.ClassificationId
    if ($classificationId -isnot [guid] -or $classificationId -eq [guid]::Empty) {
        $reasons += 'Classification identity is missing or unresolved.'
        $uncertain = $true
    }
    elseif ($Selection.ClassificationIds.ContainsKey($classificationId)) {
        $classificationSelected = $true
        $reasons += 'Classification is selected.'
    }
    else {
        $reasons += 'Classification is not selected.'
    }

    $matchedIds = @{}
    $parentsById = @{}
    if (-not $Metadata.ProductPaths) {
        $reasons += 'No product associations were resolved.'
        $uncertain = $true
    }
    foreach ($productPath in $Metadata.ProductPaths) {
        $path = $productPath.Categories
        $pathMatches = @()
        $validPath = $path.Count -eq $Selection.ProductPathTypes.Count
        for ($index = 0; $validPath -and $index -lt $path.Count; $index++) {
            $category = $path[$index]
            $id = $category.Id
            $type = $Selection.ProductPathTypes[$index]
            $validPath = $id -is [guid] -and $id -ne [guid]::Empty -and $category.Type -eq $type
            if ($validPath -and $Selection.CategoryTypes.ContainsKey($id)) {
                $validPath = $Selection.CategoryTypes[$id] -eq $type
                $pathMatches += $id
            }
        }

        if (-not $validPath) {
            $reasons += 'A product association has missing or contradictory category identity or ancestry.'
            $uncertain = $true
            continue
        }

        # A category has one type and parent. Multiple paths can share an
        # ancestor, but must not disagree about its place in the hierarchy.
        for ($index = 0; $index -lt $path.Count; $index++) {
            $category = $path[$index]
            $parentId = if ($index + 1 -lt $path.Count) { $path[$index + 1].Id }
            $position = '{0}:{1}' -f $category.Type, $parentId
            if ($parentsById.ContainsKey($category.Id) -and $parentsById[$category.Id] -ne $position) {
                $reasons += ('Product hierarchy conflicts for category {0}.' -f $category.Id)
                $uncertain = $true
            }
            $parentsById[$category.Id] = $position
        }
        foreach ($id in $pathMatches) {
            $matchedIds[$id] = $true
        }
    }
    if ($matchedIds.Count -gt 0) {
        $reasons += 'At least one product matches a selected category.'
    }
    elseif ($Metadata.ProductPaths) {
        $reasons += 'No selected product match was established.'
    }

    if ($Metadata.IsInfrastructure -isnot [bool]) {
        $reasons += 'WSUS infrastructure status is unknown; preserve for review.'
        $uncertain = $true
    }
    elseif ($Metadata.IsInfrastructure) {
        # WSUS has its own approval rule for infrastructure updates. This
        # policy neither substitutes for that rule nor sets an action.
        $reasons += 'WSUS infrastructure update; preserve for review.'
        $uncertain = $true
    }

    $status = 'Ineligible'
    if ($uncertain) {
        $status = 'Indeterminate'
    }
    elseif ($classificationSelected -and $matchedIds.Count -gt 0) {
        $status = 'Eligible'
    }

    return New-PolicyFinding -Status $status -Reasons @($reasons | Select-Object -Unique) -Evidence @{
        ClassificationId = $classificationId
        ProductPaths = $Metadata.ProductPaths
        MatchedCategoryIds = @($matchedIds.Keys | Sort-Object)
        IsInfrastructure = $Metadata.IsInfrastructure
        MissingObject = $Metadata.MissingObject
    }
}

function Get-WindowsServicingTitle {
    param ([string]$Title)

    # A bare "for x64" is accepted only for the OS-specific .NET Framework
    # servicing form. Application binary labels do not identify host support.
    $pattern = '^(?:[0-9]{4}-(?:0[1-9]|1[0-2])[ \t]+)?(?<Kind>Cumulative Update(?: Preview)?|Security Update|Security Only Quality Update|Update Rollup)[ \t]+for[ \t]+' +
        '(?:(?<Framework>\.NET Framework[ \t]+[0-9]+(?:\.[0-9]+){1,2}(?:[ \t]+and[ \t]+[0-9]+(?:\.[0-9]+){1,2})?)[ \t]+for[ \t]+)?' +
        '(?<Platform>Windows(?:(?:[ \t]+Server)?[ \t]+[0-9]{1,4}(?:\.[0-9]+)?)?|Microsoft server operating system)' +
        '(?:,?[ \t]+Version[ \t]+(?:[0-9]{2}H[12]|[0-9]{4}))?[ \t]+' +
        'for[ \t]+(?<Architecture>[\p{L}\p{Nd}_]+)(?<HostSuffix>-based[ \t]+Systems)?' +
        '(?:[ \t]+(?:\(KB(?<KB>[0-9]{6,8})\)(?:[ \t]+\((?<OsBuild>[0-9]{5}\.[0-9]{1,5})\))?|KB(?<KB>[0-9]{6,8})))?[ \t]*\z'
    if ($Title -match $pattern -and ($Matches.HostSuffix -or $Matches.Framework) -and
        (-not $Matches.OsBuild -or ($Matches.HostSuffix -and -not $Matches.Framework))) {
        return [pscustomobject]@{
            Kind = $Matches.Kind
            Platform = $Matches.Platform
            Architecture = $Matches.Architecture.ToUpperInvariant()
            KnowledgeBaseArticle = $Matches.KB
            IsArchitectureSpecificOsServicing = [bool]($Matches.HostSuffix -and -not $Matches.Framework -and $Matches.Platform -ne 'Windows')
        }
    }
}

function Get-CategoryNameHints {
    param ([string]$Title, [string]$LegacyName)

    $releaseTypes = @()
    $hostArchitectures = @()
    foreach ($name in @($Title, $LegacyName)) {
        if ($name -match '(?<![\p{L}\p{Nd}_])(?:update[ \t]+preview[ \t]+for\b|preview[ \t]+channel\b|\(preview\))') {
            $releaseTypes += 'Preview'
        }
        if ($name -match '(?<![\p{L}\p{Nd}_])(?:update[ \t]+beta[ \t]+for\b|beta[ \t]+channel\b|\(beta\))') {
            $releaseTypes += 'Beta'
        }

        $servicing = Get-WindowsServicingTitle -Title $name
        if ($null -ne $servicing) {
            $hostArchitectures += $servicing.Architecture
        }
    }

    return @{
        ReleaseTypes = @($releaseTypes | Select-Object -Unique)
        HostArchitectures = @($hostArchitectures | Select-Object -Unique)
    }
}

function Get-WsusUpdateCategoryMetadata {
    param ($Update, $ClassificationId)

    $id = $Update.Id
    $title = [string]$Update.Title
    $legacyName = [string]$Update.LegacyName
    $source = [string]$Update.UpdateSource
    $articles = @($Update.KnowledgebaseArticles | Where-Object { $_ -match '^[0-9]{6,8}$' })
    $servicing = Get-WindowsServicingTitle -Title $title

    $titleArticle = $servicing.KnowledgeBaseArticle
    $applicationSecurityTitle = $title -match (
        '^Security Update for Microsoft (?:Office [0-9]{4} \(KB(?<KB>[0-9]{6,8})\) (?:32|64)-Bit Edition|' +
        'Visual C\+\+ [0-9]{4}(?: Service Pack [0-9]+)? Redistributable Package \(KB(?<KB>[0-9]{6,8})\))$'
    )
    if ($applicationSecurityTitle) {
        $titleArticle = $Matches.KB
    }

    $hasMatchingArticle = $titleArticle -and $titleArticle -in $articles
    $inferredRelease = $null
    if ($source -eq 'MicrosoftUpdate') {
        # Published WSUS classification GUIDs, not localized display titles.
        $security = [guid]'0fa1201d-4330-4fa8-8ae9-b877473b6441'
        $updates = [guid]'cd5ffd1e-e932-4e3a-bf74-18bf0b1bbd83'
        $rollups = [guid]'28bc880e-0592-4cbf-8f95-c79b17911d5f'

        if ($ClassificationId -eq $updates -and $title -match '^Microsoft Edge-Beta Channel Version [0-9]+ Update for (?:X64|X86|ARM64) based Editions \(Build [0-9]+(?:\.[0-9]+){3}\)$') {
            $inferredRelease = 'Beta'
        }
        elseif ($hasMatchingArticle) {
            if ($servicing.Kind -eq 'Cumulative Update Preview' -and $ClassificationId -in @($updates, $rollups)) {
                $inferredRelease = 'Preview'
            }
            elseif ($ClassificationId -eq $security -and ($applicationSecurityTitle -or
                ($servicing.Platform -ne 'Windows' -and $servicing.Kind -in @('Cumulative Update', 'Security Update', 'Security Only Quality Update')))) {
                $inferredRelease = 'Production'
            }
        }
    }

    return [pscustomobject]@{
        UpdateId = $id.UpdateId
        RevisionNumber = $id.RevisionNumber
        Title = $title
        LegacyName = $legacyName
        UpdateSource = $source
        ClassificationId = $ClassificationId
        KnowledgeBaseArticles = $articles
        TitleArticle = $titleArticle
        HasMatchingArticle = $hasMatchingArticle
        TitleHostArchitecture = $servicing.Architecture
        IsArchitectureSpecificOsServicing = $servicing.IsArchitectureSpecificOsServicing
        InferredReleaseType = $inferredRelease
    }
}

function Get-CategoryEligibility {
    param (
        [hashtable]$Policy,
        [string]$Title,
        [string]$LegacyName,
        [hashtable]$VerifiedMetadata = @{},
        [string]$InferredReleaseType,
        [bool]$AllowHostNameHints = $true,
        [switch]$AllowCatalogueHostExclusion
    )

    $knownArchitectures = @('X64', 'X86', 'ARM64', 'IA64')
    $allowedArchitectures = @($Policy.Categories | Where-Object { $_ -in $knownArchitectures })
    if (-not $allowedArchitectures) {
        throw 'Category eligibility requires a policy with at least one supported architecture.'
    }

    $nameHints = Get-CategoryNameHints -Title $Title -LegacyName $LegacyName
    $releaseTypes = @(foreach ($type in $VerifiedMetadata.ReleaseTypes) { $type })
    $hostArchitectures = @(foreach ($architecture in $VerifiedMetadata.HostArchitectures) { $architecture })
    $releaseSource = 'Unresolved'
    $hostSource = 'Unresolved'
    $reasons = @()
    $uncertain = $false
    $excluded = $false

    if ($null -ne $VerifiedMetadata -and $VerifiedMetadata.ContainsKey('ReleaseTypes')) {
        $releaseSource = 'Verified'
        if ($InferredReleaseType -and $InferredReleaseType -notin $releaseTypes) {
            $reasons += 'Catalogue release inference conflicts with the verified release types.'
            $uncertain = $true
        }
    }
    elseif ($InferredReleaseType) {
        $releaseTypes = @($InferredReleaseType)
        $releaseSource = 'CatalogueInference'
    }

    $unknownReleaseTypes = @($releaseTypes | Where-Object { $_ -isnot [string] -or $_ -notin @('Production', 'Preview', 'Beta') })
    $conflictingReleaseTypes = 'Production' -in $releaseTypes -and ($releaseTypes -contains 'Preview' -or $releaseTypes -contains 'Beta')
    if ($releaseTypes.Count -eq 0) {
        $reasons += 'Release type is unverified; update names do not establish production or a complete release classification.'
        $uncertain = $true
    }
    elseif ($unknownReleaseTypes.Count -gt 0 -or $conflictingReleaseTypes) {
        $reasons += 'Verified release metadata contains unknown or conflicting release types.'
        $uncertain = $true
    }
    elseif ($nameHints.ReleaseTypes | Where-Object { $_ -notin $releaseTypes }) {
        $reasons += 'A release-type name hint conflicts with the release evidence.'
        $uncertain = $true
    }

    foreach ($permission in @('Preview', 'Beta')) {
        if (($permission -in $releaseTypes -or $permission -in $nameHints.ReleaseTypes) -and $permission -notin $Policy.Categories) {
            $reasons += ('Release evidence indicates {0}, but {0} permission is not allowed.' -f $permission)
            $excluded = $true
        }
    }

    # Evaluate host evidence even when release filtering failed so a future
    # consumer cannot mistake a known release mismatch for safe declination.
    $knownHostValues = $knownArchitectures + 'Neutral'
    $unknownHostValues = @($hostArchitectures | Where-Object { $_ -isnot [string] -or $_ -notin $knownHostValues })
    $neutral = 'Neutral' -in $hostArchitectures
    $matchingArchitectures = @($allowedArchitectures | Where-Object { $_ -in $hostArchitectures })

    if ($unknownHostValues.Count -gt 0 -or ($neutral -and ($hostArchitectures | Where-Object { $_ -ne 'Neutral' }))) {
        $reasons += 'Verified host metadata contains unknown or conflicting architectures.'
        $uncertain = $true
    }
    elseif ($hostArchitectures.Count -gt 0) {
        $hostSource = 'Verified'
        if ($nameHints.HostArchitectures | Where-Object { $_ -notin $hostArchitectures }) {
            $reasons += 'A host architecture name hint conflicts with the verified host applicability.'
            $uncertain = $true
        }
        if ($neutral) {
            $reasons += 'Verified architecture-neutral package.'
        }
        elseif ($matchingArchitectures.Count -gt 0) {
            $reasons += ('Verified host applicability matches: {0}.' -f ($matchingArchitectures -join ', '))
        }
        else {
            $reasons += 'No verified supported host architecture is allowed.'
            $excluded = $true
        }
    }
    elseif ($AllowHostNameHints -and ($null -eq $VerifiedMetadata -or -not $VerifiedMetadata.ContainsKey('HostArchitectures')) -and
        $nameHints.HostArchitectures.Count -eq 1 -and
        ($nameHints.HostArchitectures[0] -in $allowedArchitectures -or
            ($AllowCatalogueHostExclusion -and $nameHints.HostArchitectures[0] -in $knownArchitectures))) {
        $catalogueArchitecture = $nameHints.HostArchitectures[0]
        $hostSource = 'CatalogueInference'
        if ($catalogueArchitecture -in $allowedArchitectures) {
            $matchingArchitectures = $nameHints.HostArchitectures
            $reasons += ('An explicit host name hint matches: {0}.' -f $catalogueArchitecture)
        }
        else {
            $reasons += ('Corroborated Windows OS servicing host {0} is not allowed by the architecture policy.' -f $catalogueArchitecture)
            $excluded = $true
        }
    }
    else {
        $reasons += 'Host applicability is unresolved; name hints cannot establish neutrality or exclude other architectures.'
        $uncertain = $true
    }

    $status = 'Eligible'
    if ($uncertain) {
        $status = 'Indeterminate'
    }
    elseif ($excluded) {
        $status = 'Ineligible'
    }

    return New-PolicyFinding -Status $status -Reasons $reasons -Evidence @{
        ReleaseTypes = $releaseTypes
        HostArchitectures = $hostArchitectures
        PackageArchitectures = $VerifiedMetadata.PackageArchitectures
        NameHints = $nameHints
        MatchingArchitectures = $matchingArchitectures
        ReleaseSource = $releaseSource
        HostSource = $hostSource
    }
}

function Test-WsusRevisionIdentity {
    param ($Identity)

    return $Identity.UpdateId -is [guid] -and $Identity.UpdateId -ne [guid]::Empty -and
        $Identity.RevisionNumber -is [int] -and $Identity.RevisionNumber -gt 0
}

function Get-WsusUpdateCategoryEligibility {
    param ($Update, $ClassificationId, [hashtable]$Policy, [hashtable]$VerifiedMetadata)

    $catalogue = Get-WsusUpdateCategoryMetadata -Update $Update -ClassificationId $ClassificationId
    $bindingIssue = $null
    $boundMetadata = $null
    if (-not (Test-WsusRevisionIdentity -Identity $catalogue)) {
        $bindingIssue = 'The WSUS update GUID or concrete revision is unavailable.'
    }
    elseif ($null -ne $VerifiedMetadata) {
        if (-not (Test-WsusRevisionIdentity -Identity $VerifiedMetadata)) {
            $bindingIssue = 'Verified category metadata has no valid update GUID and concrete revision.'
        }
        elseif ($VerifiedMetadata.UpdateId -ne $catalogue.UpdateId -or $VerifiedMetadata.RevisionNumber -ne $catalogue.RevisionNumber) {
            $bindingIssue = 'Verified category metadata does not match the WSUS update GUID and revision.'
        }
        else {
            $boundMetadata = $VerifiedMetadata
        }
    }

    $allowHostHint = $catalogue.UpdateSource -eq 'MicrosoftUpdate' -and
        $catalogue.HasMatchingArticle -and [bool]$catalogue.TitleHostArchitecture
    $bundleStatus = 'NotChecked'
    $bundleIssue = $null
    $missingObject = $null

    # A positive host hint does not establish an exhaustive host set. Only
    # a corroborated OS servicing title with no bundled children can exclude.
    if (-not $bindingIssue -and $allowHostHint -and $catalogue.IsArchitectureSpecificOsServicing -and
        $catalogue.InferredReleaseType -and $catalogue.TitleHostArchitecture -in @('X64', 'X86', 'ARM64', 'IA64') -and
        $catalogue.TitleHostArchitecture -notin $Policy.Categories -and
        ($null -eq $boundMetadata -or -not $boundMetadata.ContainsKey('HostArchitectures'))) {
        $bundledUpdates = $null
        try {
            $bundledUpdates = $Update.GetRelatedUpdates('UpdatesBundledByThisUpdate')
        }
        catch {
            $cause = $_.Exception.GetBaseException()
            if ($cause.GetType().FullName -ne 'Microsoft.UpdateServices.Administration.WsusObjectNotFoundException') {
                throw
            }
            $missingObject = [pscustomobject]@{ Read = 'bundled child updates'; Message = $cause.Message }
        }

        if ($missingObject) {
            $bundleStatus = 'Unresolved'
            $bundleIssue = 'A WSUS object was not found while reading bundled child updates; preserve for review.'
        }
        elseif ($bundledUpdates -isnot [System.Collections.IList]) {
            $bundleStatus = 'Unresolved'
            $bundleIssue = 'WSUS did not return a bundled child update collection; preserve for review.'
        }
        elseif ($bundledUpdates.Count -gt 0) {
            $bundleStatus = 'HasChildren'
            $bundleIssue = 'The update bundles child updates; the title does not establish all supported hosts.'
        }
        else {
            $bundleStatus = 'NoChildren'
        }
    }

    $finding = Get-CategoryEligibility -Policy $Policy -Title $catalogue.Title -LegacyName $catalogue.LegacyName `
        -VerifiedMetadata $boundMetadata -InferredReleaseType $catalogue.InferredReleaseType `
        -AllowHostNameHints:$allowHostHint -AllowCatalogueHostExclusion:($bundleStatus -eq 'NoChildren')
    $finding.Evidence.Catalogue = $catalogue
    $finding.Evidence.BundleStatus = $bundleStatus
    $finding.Evidence.MissingObject = $missingObject
    $readIssues = @($bindingIssue, $bundleIssue | Where-Object { $_ })
    if ($readIssues.Count -gt 0) {
        return New-PolicyFinding -Status 'Indeterminate' -Reasons ($readIssues + $finding.Reasons) -Evidence $finding.Evidence
    }

    return $finding
}

function Get-UpdatePolicyEligibility {
    param (
        $Update,
        [hashtable]$Selection,
        [hashtable]$Policy,
        [hashtable]$VerifiedCategoryMetadata
    )

    $subscriptionMetadata = Get-WsusUpdateSubscriptionMetadata -Update $Update -Selection $Selection
    $subscription = Get-SubscriptionEligibility -Selection $Selection -Metadata $subscriptionMetadata
    if ($null -ne $subscriptionMetadata.MissingObject) {
        $category = New-PolicyFinding -Status 'Indeterminate' -Reasons 'Category reads were skipped because a WSUS object was missing.' -Evidence @{}
    }
    else {
        $category = Get-WsusUpdateCategoryEligibility -Update $Update -ClassificationId $subscriptionMetadata.ClassificationId `
            -Policy $Policy -VerifiedMetadata $VerifiedCategoryMetadata
    }

    $status = 'Eligible'
    if ('Indeterminate' -in @($subscription.Status, $category.Status)) {
        $status = 'Indeterminate'
    }
    elseif ('Ineligible' -in @($subscription.Status, $category.Status)) {
        $status = 'Ineligible'
    }

    return New-PolicyFinding -Status $status -Reasons ($subscription.Reasons + $category.Reasons) -Evidence @{
        Subscription = $subscription
        Category = $category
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
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        [Parameter(Mandatory = $true)]
        $Subscription,
        [string]$WsusServer = 'localhost',
        [int]$Port = 8530,
        [switch]$UseSSL,
        [switch]$SkipStart,
        [timespan]$Timeout = ([timespan]::FromHours(2)),
        [int]$PollingSeconds = 10
    )

    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $status = [string]$Subscription.GetSynchronizationStatus()
    Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout

    if ($status -eq 'NotProcessing' -and $SkipStart) {
        Log 'Skipped operation (NoSync): no synchronization is running and no new synchronization was requested.'
        return
    }

    if ($status -notin @('NotProcessing', 'Running', 'Stopping')) {
        throw (New-ExitCodeException -ExitCode 40 -Message ('Unrecognized synchronization status: {0}.' -f $status))
    }

    $startedHere = $false
    $startWasAuthorized = $false

    if ($status -eq 'NotProcessing') {
        $target = 'WSUS server {0}:{1} (SSL={2})' -f $WsusServer, $Port, $UseSSL.IsPresent
        $action = 'Start WSUS synchronization'
        Log ('Proposed operation: {0} on {1}.' -f $action, $target) -ForegroundColor Cyan

        $startWasAuthorized = $PSCmdlet.ShouldProcess($target, $action)
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout

        if (-not $startWasAuthorized) {
            if ($WhatIfPreference) {
                Log ('Skipped operation (WhatIf): {0} on {1} was not performed.' -f $action, $target) -ForegroundColor Yellow
            }
            else {
                Log ('Skipped operation (confirmation declined): {0} on {1} was not performed.' -f $action, $target) -ForegroundColor Yellow
            }

            return
        }

        Log ('Authorized operation: {0} on {1}.' -f $action, $target) -ForegroundColor Cyan

        # Capture history after authorization and before the write. Rechecking
        # status after the prompt catches a synchronization started meanwhile.
        $previous = $Subscription.GetLastSynchronizationInfo()
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
        $previousId = if ($null -ne $previous) { [string]$previous.Id } else { '' }
        $previousResult = if ($null -ne $previous) { [string]$previous.Result } else { '' }

        $status = [string]$Subscription.GetSynchronizationStatus()
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
        if ($status -eq 'NotProcessing') {
            Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
            Log ('Attempting operation: {0} on {1}.' -f $action, $target) -ForegroundColor Cyan
            Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
            $null = $Subscription.StartSynchronization()
            Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
            $startedHere = $true
        }
        elseif ($status -in @('Running', 'Stopping')) {
            Log ('Synchronization became {0} before the authorized start; it will be left untouched.' -f $status) -ForegroundColor Yellow
        }
        else {
            throw (New-ExitCodeException -ExitCode 40 -Message ('Unrecognized synchronization status after authorization: {0}.' -f $status))
        }
    }
    else {
        # Capture the active synchronization's prior result before waiting so
        # an old successful record cannot be mistaken for the current run.
        $previous = $Subscription.GetLastSynchronizationInfo()
        Assert-SynchronizationDeadline -Timer $timer -Timeout $Timeout
        $previousId = if ($null -ne $previous) { [string]$previous.Id } else { '' }
        $previousResult = if ($null -ne $previous) { [string]$previous.Result } else { '' }
    }

    if (-not $startedHere) {
        if ($status -notin @('Running', 'Stopping')) {
            throw (New-ExitCodeException -ExitCode 40 -Message ('Unrecognized synchronization status: {0}.' -f $status))
        }

        if ($SkipStart) {
            Log ('Skipped operation (NoSync): synchronization is already {0}; waiting without starting another.' -f $status) -ForegroundColor Yellow
        }
        elseif ($startWasAuthorized) {
            Log ('Synchronization is now {0}; waiting without starting another.' -f $status)
        }
        else {
            Log ('Synchronization is already {0}; waiting without starting another.' -f $status)
        }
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
                    if ($startedHere) {
                        Log ('Synchronization completed successfully (history ID {0}).' -f $result.Id) -ForegroundColor Green
                    }
                    else {
                        Log ('Observed synchronization completed successfully (history ID {0}).' -f $result.Id) -ForegroundColor Green
                    }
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
        if ($WhatIfPreference) {
            Log 'WhatIf is enabled: no WSUS mutation will be performed by this run. Diagnostic logging and local log retention continue.'
            Log 'Any future policy simulation will use the current WSUS catalogue, not hypothetical updates from a synchronization this run did not start. Policy simulation is not implemented.'
        }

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
        Invoke-WsusSynchronization -Subscription $subscription -WsusServer $WsusServer -Port $Port `
            -UseSSL:$UseSSL -SkipStart:$NoSync

        $script:currentStage = 'processing'
        $selection = Get-WsusSubscriptionSelection -Wsus $wsus
        Log ('Read subscription selections: {0} product categories and {1} classifications. No update policy was run.' -f
            $selection.CategoryTypes.Count, $selection.ClassificationIds.Count)
        throw (New-ExitCodeException -ExitCode 50 -Message 'Policy-based update processing and policy simulation are not implemented; no updates were declined, approved, restored, or deleted.')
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