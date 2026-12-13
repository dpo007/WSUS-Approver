<#
.SYNOPSIS
    Synchronizes WSUS and conservatively filters updates.

.DESCRIPTION
    Synchronizes WSUS by default, then declines clearly excluded active updates
    only when existing approvals, reported client need and incomplete evidence
    do not veto the action, except for explicitly authorized retirement of
    qualifying deselected-product installation approvals. Automatic approval is
    opt-in and targets only an explicitly named group. Expired, superseded, declined and infrastructure
    updates are preserved. Native WSUS handles client applicability and
    maintenance; this script never deletes updates or restores declined ones.
    Reported client status can be incomplete or stale; no reported need is not
    proof of future inapplicability. Title-based exclusions can miss localized
    or unrecognized titles. Read-only real-catalogue acceptance was completed
    under issue #11; live writes and production deployment were not tested.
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
    Host architecture is distinct from a package's binary architecture.
    Neutral and mixed hosts are not excluded by architecture; materially
    ambiguous packages are preserved for review. Missing labels are not proof
    of client applicability.

.PARAMETER AllowedLanguages
    Allowed WSUS language codes, defaulting to en-us and en-gb. Codes are
    trimmed, normalized and validated. A generic code such as en matches
    regional English codes; a regional code such as en-us matches that region
    and the generic en code, but not en-gb. WSUS updates marked All pass.
    Filtering uses native supported-language metadata, not title guessing.
    Missing or unclear update language metadata requires review. An explicitly
    empty array allows all languages and skips language metadata reads.

.PARAMETER NoSync
    Do not start a new synchronization. An existing synchronization is still awaited.

.PARAMETER RetireDeselectedProducts
    Explicitly permit consideration of declining active published updates
    with a valid specific revision and definitively deselected products.
    Product identities and required ancestry must be resolved, and no policy
    finding may require review. Current approvals must be valid installation
    decisions; stale, unclear or non-installation decisions are preserved.
    Bundle, local and downstream client-status safeguards remain unchanged,
    including unknown or unavailable status. Native ShouldProcess still
    authorizes each decline. Decline removes approvals across all revisions.
    This switch does not authorize approval or license acceptance.

.PARAMETER WhatIf
    Report proposed WSUS mutations without performing them. Existing
    synchronizations are still awaited; simulation uses the current catalogue.

.PARAMETER Confirm
    Request native PowerShell confirmation before WSUS mutations.

.PARAMETER AutoApprove
    Enable automatic installation approval for eligible updates in ApprovalGroup.
    Existing administrative approvals and uncertain updates are preserved.

.PARAMETER ApprovalGroup
    Explicit WSUS computer group name. Required with AutoApprove; must resolve
    uniquely and may not be specified without AutoApprove. WSUS inheritance
    can extend the approval's effective deployment to descendant groups.

.PARAMETER IncludeUpgrades
    Permit eligible upgrades to be approved; requires AutoApprove and an
    explicit ApprovalGroup. Subscription and all policy checks still apply.

.NOTES
    The script logs its actions to a uniquely named log file in the 'logs' directory under its root.
    Its wsus-updatemanager_*.log per-execution logs older than 30 days are removed
    on a best-effort basis at startup. Previous wsus-approver logs are left untouched.
    Synchronization is enabled by default and is a WSUS write. -WhatIf prevents
    a new synchronization and all update mutations; local diagnostics
    and log retention still run. If synchronization is already active, it is
    not started or stopped, and the script waits for it to finish.
    Policy simulation uses the current WSUS catalogue, not
    hypothetical updates from a synchronization this run did not start.
    The wait is limited to two hours, polling every ten seconds to limit API load.
    Native -Confirm requests confirmation; the default ConfirmPreference does
    not prompt for this medium-impact operation during ordinary unattended runs.
    A lower ConfirmPreference can prompt even when -Confirm is not specified.
    DryRun is obsolete; use -WhatIf to suppress WSUS writes.
    Legacy switches are rejected. Replace Decline* booleans with the allowed
    category list and RestrictToLanguages with AllowedLanguages. Previously
    declined updates must be reinstated manually; restoration is deferred.
    Categories are trimmed and deduplicated case-insensitively; empty entries
    and unsupported names return code 20. Languages are trimmed, lowercased
    and deduplicated; invalid codes return code 20. An empty AllowedLanguages
    array bypasses language metadata. IncludeUpgrades requires AutoApprove.
    Use WSUS maintenance tools separately; no update deletion or cleanup is performed.
    Review retirement proposals with NoSync and WhatIf before authorizing any
    retirement. Do not schedule unattended retirement before that review.
    Restoring a script or task does not undo WSUS changes.
    Unsupported runtimes are rejected; the script never relaunches itself.
    Invalid or obsolete parameter names are rejected by PowerShell's native
    parameter binder before the script body runs, so those errors are not
    logged and do not receive a standardized exit code. This includes DryRun.
    Exit codes: 0 success; 1 unexpected; 10 OS; 11 edition; 12 version; 13 architecture;
    14 missing WSUS module; 15 module load; 20 parameter configuration; 30 connection;
    31 permissions; 40 synchronization failure; 41 synchronization timeout;
    50 processing failure before an update mutation; 51 processing failure
    after an update mutation was attempted, which may have changed server state.
    A summary reports evaluated and preserved updates and mutation outcomes.
    PowerShell parameter-binding errors occur before the script body and are not logged or
    assigned the script's standardized exit codes.
    Repository: https://github.com/dpo007/WSUS-UpdateManager
    Formerly WSUS-Approver; review migration instructions before deployment.


.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64

    Starts synchronization if idle, then conservatively declines excluded updates.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64 -WhatIf

    Simulates synchronization and update actions using the existing catalogue.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64 -Confirm

    Requests native confirmation before each WSUS mutation.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64, Beta -NoSync

    Configures X64 host and Beta permissions, not Preview, without starting sync.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64 -AllowedLanguages en -NoSync

    Allows generic English and its regional variants.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64 -AllowedLanguages @() -NoSync

    Disables language filtering and skips update-language metadata reads.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64 -AutoApprove -ApprovalGroup 'Pilot'

    Enables eligible installation approvals for the explicitly selected group.

.EXAMPLE
    .\WSUS-UpdateManager.ps1 -AllowedCategories X64 -RetireDeselectedProducts -NoSync -WhatIf

    Reviews proposed retirement without starting synchronization or changing WSUS.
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
    [string]$ApprovalGroup,
    [switch]$RetireDeselectedProducts
)

# All runtime and WSUS work is gated behind the preflight below. Keep this bootstrap
# parseable in both Windows PowerShell 5.1 and PowerShell 7.
$ErrorActionPreference = 'Stop'

# The timestamp makes logs easy to find; the GUID prevents simultaneous runs
# from overwriting one another.
$script:logFolder = Join-Path $PSScriptRoot 'logs'
$script:logFile = Join-Path $script:logFolder (
    'wsus-updatemanager_{0}_{1}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss_fff'), [guid]::NewGuid().ToString('N')
)
$script:diagnosticsLogAvailable = $false
$script:currentStage = 'startup'
$script:mutationAttempted = $false
$script:approvalGroupSpecified = $PSBoundParameters.ContainsKey('ApprovalGroup')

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
                ('WSUS-UpdateManager could not continue writing its diagnostic log at "{0}": {1}' -f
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
        return @{ ExitCode = 10; Message = 'WSUS-UpdateManager requires Windows.' }
    }

    if ($Runtime.Edition -ne 'Desktop') {
        return @{ ExitCode = 11; Message = 'WSUS-UpdateManager requires Windows PowerShell Desktop edition.' }
    }

    if ($Runtime.Version.Major -ne 5 -or $Runtime.Version.Minor -ne 1) {
        return @{ ExitCode = 12; Message = 'WSUS-UpdateManager requires Windows PowerShell 5.1.' }
    }

    if (-not $Runtime.Is64Bit) {
        return @{ ExitCode = 13; Message = 'WSUS-UpdateManager requires a 64-bit PowerShell process.' }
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
            ('WSUS-UpdateManager could not initialize its diagnostic log at "{0}": {1}' -f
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
        $logFiles = Get-ChildItem -LiteralPath $script:logFolder -Filter 'wsus-updatemanager_*.log' -File -ErrorAction Stop

        foreach ($file in $logFiles) {
            # Match only this script's current log filename format. Leave
            # unrelated files, legacy logs, and the active log untouched.
            if ($file.Name -match '^wsus-updatemanager_\d{8}_\d{6}_\d{3}_[0-9a-f]{32}\.log$' -and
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
    Write-Error -Message $message -ErrorId 'WSUSUpdateManager.Failure' -ErrorAction Continue
    Log ('Exception type: {0}' -f $ErrorRecord.Exception.GetType().FullName) -ForegroundColor Red
    Log ('Exception details: {0}' -f $ErrorRecord.Exception.ToString()) -ForegroundColor Red
    Log ('Remediation: {0}' -f (Get-ExitCodeRemediation -ExitCode $ExitCode)) -ForegroundColor Yellow
}

function Test-WsusLanguageCode {
    param (
        [Parameter(Mandatory = $true)]
        [string]$Language
    )

    if ($Language -cnotmatch '^[a-z]{2,3}(?:-[a-z]{2})?$') {
        return $false
    }

    # Use platform culture names rather than accepting unknown language-region pairs.
    if ($null -eq $script:wsusLanguageCodes) {
        $script:wsusLanguageCodes = @{}
        foreach ($culture in [System.Globalization.CultureInfo]::GetCultures(
                [System.Globalization.CultureTypes]::AllCultures
            )) {
            if (-not [string]::IsNullOrWhiteSpace($culture.Name)) {
                $script:wsusLanguageCodes[$culture.Name.ToLowerInvariant()] = $true
            }
        }
    }

    return $script:wsusLanguageCodes.ContainsKey($Language)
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
        if (-not (Test-WsusLanguageCode -Language $name)) {
            throw (New-ExitCodeException -ExitCode 20 -Message (
                'Unsupported AllowedLanguages value: "{0}". Use a recognized language code such as "en" or "en-us".' -f
                    $language.Trim()
            ))
        }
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

function New-PolicyFinding {
    param (
        [ValidateSet('Excluded', 'NoExclusion', 'Review')]
        [string]$Status,
        [string[]]$Reasons,
        [switch]$DeselectedProduct
    )

    return [pscustomobject]@{
        Status = $Status
        Reasons = @($Reasons)
        DeselectedProduct = $DeselectedProduct.IsPresent
    }
}

function Get-SubscriptionPolicyFinding {
    param ($Update, [hashtable]$Selection)

    $reasons = @()
    $uncertain = $false
    $classification = $Update.GetUpdateClassification()
    $classificationId = $classification.Id
    $classificationSelected = $false

    if ($classificationId -isnot [guid] -or $classificationId -eq [guid]::Empty) {
        $reasons += 'Classification identity is missing or unresolved.'
        $uncertain = $true
    }
    elseif ($Selection.ClassificationIds.ContainsKey($classificationId)) {
        $classificationSelected = $true
    }
    else {
        $reasons += 'Classification is not selected.'
    }

    $products = $Update.GetUpdateCategories()
    $productSelected = $false
    $productUncertain = $false
    if ($null -eq $products -or $products.Count -eq 0) {
        $productUncertain = $true
    }

    foreach ($product in $products) {
        $category = $product
        foreach ($expectedType in $Selection.ProductPathTypes) {
            if ($null -eq $category -or $category.Id -isnot [guid] -or
                $category.Id -eq [guid]::Empty -or [string]$category.Type -ne $expectedType) {
                $productUncertain = $true
                break
            }

            if ($Selection.CategoryTypes.ContainsKey($category.Id)) {
                if ($Selection.CategoryTypes[$category.Id] -ne $expectedType) {
                    $productUncertain = $true
                    break
                }

                $productSelected = $true
                break
            }

            if ($expectedType -ne $Selection.ProductPathTypes[-1]) {
                $category = $category.GetParentUpdateCategory()
            }
        }

        # A known selected association is enough for a shared update.
        if ($productSelected) {
            break
        }
    }

    if (-not $productSelected) {
        if ($productUncertain) {
            $reasons += 'Product associations or required ancestry are unresolved.'
            $uncertain = $true
        }
        else {
            $reasons += 'No associated product is selected.'
        }
    }

    if ($uncertain) {
        return New-PolicyFinding -Status Review -Reasons $reasons
    }
    if (-not $classificationSelected -or -not $productSelected) {
        return New-PolicyFinding -Status Excluded -Reasons $reasons -DeselectedProduct:(-not $productSelected)
    }

    return New-PolicyFinding -Status NoExclusion -Reasons 'Classification and an associated product are selected.'
}

function Get-CategoryPolicyFinding {
    param ($Update, [hashtable]$Policy)

    $architectures = @('X64', 'X86', 'ARM64', 'IA64')
    $allowedArchitectures = @($Policy.Categories | Where-Object { $_ -in $architectures })
    if ($allowedArchitectures.Count -eq 0) {
        throw 'Category policy requires at least one supported architecture.'
    }

    $title = [string]$Update.Title
    $legacyName = [string]$Update.LegacyName
    $reasons = @()
    $excluded = $false
    $uncertain = [string]::IsNullOrWhiteSpace($title)
    if ($uncertain) {
        $reasons += 'Update title is unavailable; preserve for review.'
    }

    foreach ($permission in @('Preview', 'Beta')) {
        $label = [regex]::Escape($permission)
        $pattern = '(?i)(?<![\p{L}\p{Nd}_])(?:update[ \t]+' + $label +
            '[ \t]+for\b|' + $label + '[ \t]+channel\b|\(' + $label + '\))'
        if ($permission -eq 'Preview') {
            $pattern += '|(?<![\p{L}\p{Nd}_])preview[ \t]+of[ \t]+monthly[ \t]+quality[ \t]+rollup(?![\p{L}\p{Nd}_])'
        }
        if (($title -match $pattern -or $legacyName -match $pattern) -and
            $permission -notin $Policy.Categories) {
            $reasons += ('{0} is not allowed by the release policy.' -f $permission)
            $excluded = $true
        }
    }

    # Only an explicit Windows OS servicing title is treated as a host label.
    # Application and .NET binary labels do not establish host applicability.
    $osTitle = '(?i)^(?:[0-9]{4}-(?:0[1-9]|1[0-2])[ \t]+)?' +
        '(?:Cumulative Update(?: Preview)?|Security Update|Security Only Quality Update|Update Rollup|Preview[ \t]+of[ \t]+Monthly[ \t]+Quality[ \t]+Rollup)[ \t]+for[ \t]+' +
        '(?:Windows(?:[ \t]+Server[ \t]+[0-9]{1,4}(?:\.[0-9]+)?(?:[ \t]+R2)?|[ \t]+[0-9]{1,4}(?:\.[0-9]+)?)?|Microsoft server operating system)' +
        '(?:,?[ \t]+Version[ \t]+(?:[0-9]{2}H[12]|[0-9]{4}))?[ \t]+for[ \t]+'
    $hostSuffix = '(?<Host>[a-z0-9]+)-based[ \t]+Systems' +
        '(?:[ \t]+(?:\(KB[0-9]{6,8}\)(?:[ \t]+\([0-9]{5}\.[0-9]{1,5}\))?|KB[0-9]{6,8}))?[ \t]*\z'
    $hostPattern = $osTitle + $hostSuffix
    $hosts = @()
    foreach ($name in @($title, $legacyName)) {
        if ($name -match $hostPattern) {
            $hosts += $Matches.Host.ToUpperInvariant()
        }
        elseif (($name -match $osTitle -and $name -match '(?i)(?<![\p{L}\p{Nd}_])[a-z0-9]+-based[ \t]+Systems\b') -or
            $name -match '(?i)\b(?:Windows(?:[ \t]+Server)?|Microsoft server operating system)\b.{0,100}(?<![\p{L}\p{Nd}_])(?:x64|x86|arm64|ia64|itanium)-based[ \t]+Systems\b') {
            $reasons += 'OS host labels are mixed, ambiguous or in an unrecognized title; preserve for review.'
            $uncertain = $true
        }
    }
    $hosts = @($hosts | Select-Object -Unique)

    if ($hosts.Count -gt 1 -or ($hosts.Count -eq 1 -and $hosts[0] -notin $architectures)) {
        $reasons += 'OS host labels conflict or name an unsupported architecture; preserve for review.'
        $uncertain = $true
    }
    elseif ($hosts.Count -eq 1 -and $hosts[0] -notin $allowedArchitectures) {
        if ($title -notmatch $hostPattern) {
            $reasons += 'A legacy-only OS host label is insufficient for exclusion; preserve for review.'
            $uncertain = $true
        }
        else {
            $reasons += ('OS host architecture {0} is not allowed.' -f $hosts[0])
            $excluded = $true
        }
    }

    if ($excluded -and -not $uncertain) {
        # A bundle can contain children with different host or release labels.
        $children = $Update.GetRelatedUpdates('UpdatesBundledByThisUpdate')
        if ($children -isnot [System.Collections.IList] -or $children.Count -gt 0) {
            $reasons += 'Bundled or unavailable child updates make the exclusion uncertain.'
            $uncertain = $true
        }
    }

    if ($uncertain) {
        return New-PolicyFinding -Status Review -Reasons $reasons
    }
    if ($excluded) {
        return New-PolicyFinding -Status Excluded -Reasons $reasons
    }

    return New-PolicyFinding -Status NoExclusion -Reasons 'No category exclusion was detected.'
}

function Get-LanguagePolicyFinding {
    param ($Update, [hashtable]$Policy)

    if ($Policy.Languages.Count -eq 0) {
        return New-PolicyFinding -Status NoExclusion -Reasons 'Language filtering is unrestricted.'
    }

    if ($null -eq $Update.PSObject.Methods['GetSupportedUpdateLanguages']) {
        return New-PolicyFinding -Status Review -Reasons (
            'Supported language metadata is unavailable; preserve for review.'
        )
    }

    $supportedLanguages = $Update.GetSupportedUpdateLanguages()
    if ($supportedLanguages -isnot [System.Collections.Specialized.StringCollection] -or
        $supportedLanguages.Count -eq 0) {
        return New-PolicyFinding -Status Review -Reasons (
            'Supported language metadata is missing or empty; preserve for review.'
        )
    }

    $allLanguages = [Microsoft.UpdateServices.Administration.UpdateLanguage]::All
    $uncertain = $false
    foreach ($supportedLanguage in $supportedLanguages) {
        if ([string]::IsNullOrWhiteSpace($supportedLanguage)) {
            $uncertain = $true
            continue
        }

        $code = $supportedLanguage.Trim().ToLowerInvariant()
        if ($code -ieq $allLanguages) {
            return New-PolicyFinding -Status NoExclusion -Reasons (
                'WSUS reports that the update applies to all languages.'
            )
        }
        if (-not (Test-WsusLanguageCode -Language $code)) {
            $uncertain = $true
            continue
        }

        $supportedBase = ($code -split '-', 2)[0]
        foreach ($allowedLanguage in $Policy.Languages) {
            if ($code -eq $allowedLanguage) {
                return New-PolicyFinding -Status NoExclusion -Reasons (
                    'Update supports allowed language {0}.' -f $allowedLanguage
                )
            }

            $allowedBase = ($allowedLanguage -split '-', 2)[0]
            # Generic codes overlap regional variants; distinct regions do not.
            if ($supportedBase -eq $allowedBase -and
                ($code -notmatch '-' -or $allowedLanguage -notmatch '-')) {
                return New-PolicyFinding -Status NoExclusion -Reasons (
                    'Update supports allowed language {0}.' -f $allowedLanguage
                )
            }
        }
    }

    if ($uncertain) {
        return New-PolicyFinding -Status Review -Reasons (
            'Supported language metadata contains an unrecognized or ambiguous code; preserve for review.'
        )
    }

    return New-PolicyFinding -Status Excluded -Reasons (
        'Update supports only languages outside the allowed-language policy.'
    )
}

function Get-LifecyclePolicyFinding {
    param ($Update)

    # A finding blocks ordinary policy evaluation; $null lets an active update continue.
    $metadata = @{}
    $requiredProperties = @(
        'PublicationState',
        'IsSuperseded',
        'IsDeclined',
        'IsWsusInfrastructureUpdate'
    )
    foreach ($propertyName in $requiredProperties) {
        $property = $Update.PSObject.Properties[$propertyName]
        if ($null -eq $property) {
            return New-PolicyFinding -Status Review -Reasons (
                'Lifecycle metadata {0} is missing; preserve for review.' -f $propertyName
            )
        }
        $metadata[$propertyName] = $property.Value
    }

    $publicationState = $metadata.PublicationState
    if ($null -eq $publicationState) {
        return New-PolicyFinding -Status Review -Reasons (
            'Publication state is missing or invalid; preserve for review.'
        )
    }

    $publicationStateType = $publicationState.GetType()
    # Require the API enum itself so strings or look-alike values are not treated as published.
    if (-not $publicationStateType.IsEnum -or
        $publicationStateType.FullName -ne 'Microsoft.UpdateServices.Administration.PublicationState' -or
        $publicationState.ToString() -notin @('Published', 'Expired')) {
        return New-PolicyFinding -Status Review -Reasons (
            'Publication state is missing or invalid; preserve for review.'
        )
    }

    foreach ($propertyName in @('IsSuperseded', 'IsDeclined', 'IsWsusInfrastructureUpdate')) {
        if ($metadata[$propertyName] -isnot [bool]) {
            return New-PolicyFinding -Status Review -Reasons (
                'Lifecycle metadata {0} is invalid; preserve for review.' -f $propertyName
            )
        }
    }

    $reasons = @()
    if ($publicationState -eq 'Expired') {
        $reasons += 'Update is expired; preserve for native WSUS lifecycle handling.'
    }
    if ($metadata.IsSuperseded) {
        $reasons += 'Update is superseded; supersedence alone does not justify automated declination.'
    }
    if ($metadata.IsDeclined) {
        $reasons += 'Update is already declined; no restoration is attempted.'
    }
    if ($metadata.IsWsusInfrastructureUpdate) {
        $reasons += 'WSUS infrastructure update; protect from ordinary policy filtering.'
    }

    if ($reasons.Count -gt 0) {
        return New-PolicyFinding -Status Review -Reasons $reasons
    }

    return $null
}

function Get-UpdatePolicyFinding {
    param ($Update, [hashtable]$Selection, [hashtable]$Policy)

    $subscription = $null
    $category = $null
    $language = $null
    try {
        $lifecycle = Get-LifecyclePolicyFinding -Update $Update
        if ($null -ne $lifecycle) {
            return $lifecycle
        }

        $subscription = Get-SubscriptionPolicyFinding -Update $Update -Selection $Selection
        $category = Get-CategoryPolicyFinding -Update $Update -Policy $Policy
        $language = Get-LanguagePolicyFinding -Update $Update -Policy $Policy

        if ($category.Status -eq 'NoExclusion' -and
            'Review' -notin @($subscription.Status, $language.Status) -and
            'Excluded' -in @($subscription.Status, $language.Status)) {
            # A bundled child can match subscription or language policy even
            # when the parent does not; the parent's mismatch is not enough.
            $children = $Update.GetRelatedUpdates('UpdatesBundledByThisUpdate')
            if ($children -isnot [System.Collections.IList] -or $children.Count -gt 0) {
                return New-PolicyFinding -Status Review -Reasons (
                    $subscription.Reasons + $category.Reasons + $language.Reasons +
                    'Bundled or unavailable child updates make the subscription or language exclusion uncertain.'
                )
            }
        }
    }
    catch {
        $cause = $_.Exception.GetBaseException()
        if ($cause.GetType().FullName -ne 'Microsoft.UpdateServices.Administration.WsusObjectNotFoundException') {
            throw
        }

        $reasons = @()
        if ($null -ne $subscription) {
            $reasons += $subscription.Reasons
        }
        if ($null -ne $category) {
            $reasons += $category.Reasons
        }
        if ($null -ne $language) {
            $reasons += $language.Reasons
        }
        $reasons += (
            'A WSUS object was not found while reading update metadata: {0}' -f $cause.Message
        )
        return New-PolicyFinding -Status Review -Reasons $reasons
    }

    $status = 'NoExclusion'
    if ('Review' -in @($subscription.Status, $category.Status, $language.Status)) {
        $status = 'Review'
    }
    elseif ('Excluded' -in @($subscription.Status, $category.Status, $language.Status)) {
        $status = 'Excluded'
    }

    return New-PolicyFinding -Status $status -DeselectedProduct:$subscription.DeselectedProduct -Reasons (
        $subscription.Reasons + $category.Reasons + $language.Reasons
    )
}

function Get-ApprovalTarget {
    param ($Wsus, [string]$Name)

    $groups = $Wsus.GetComputerTargetGroups()
    if ($null -eq $groups) {
        throw (New-ExitCodeException -ExitCode 20 -Message 'WSUS did not return the approval groups.')
    }
    $matchingGroups = @($groups | Where-Object { $_.Name -ieq $Name.Trim() })
    if ($matchingGroups.Count -ne 1 -or $matchingGroups[0].Id -isnot [guid] -or $matchingGroups[0].Id -eq [guid]::Empty) {
        throw (New-ExitCodeException -ExitCode 20 -Message (
            'ApprovalGroup "{0}" is missing, ambiguous or has an invalid identity.' -f $Name
        ))
    }
    return $matchingGroups[0]
}

function Get-UpdateApprovalSafety {
    param ($Update, [switch]$PermitInstallationRetirement)

    foreach ($name in @('IsApproved', 'HasStaleUpdateApprovals')) {
        $property = $Update.PSObject.Properties[$name]
        if ($null -eq $property -or $property.Value -isnot [bool]) {
            return 'Approval information is incomplete.'
        }
        if ($property.Value -and -not ($name -eq 'IsApproved' -and $PermitInstallationRetirement)) {
            return 'An existing current or older-revision approval must be preserved.'
        }
    }

    $approvals = $Update.GetUpdateApprovals()
    if ($approvals -isnot [System.Collections.IList]) {
        return 'The approval collection is unavailable.'
    }
    if ($PermitInstallationRetirement -and $Update.IsApproved) {
        if ($approvals.Count -eq 0) {
            return 'Current approval is reported but its approval decisions are unavailable.'
        }

        foreach ($approval in $approvals) {
            if ($null -eq $approval -or $approval.Id -isnot [guid] -or $approval.Id -eq [guid]::Empty -or
                $approval.ComputerTargetGroupId -isnot [guid] -or $approval.ComputerTargetGroupId -eq [guid]::Empty -or
                $null -eq $approval.UpdateId -or $approval.UpdateId.UpdateId -isnot [guid] -or
                $approval.UpdateId.UpdateId -ne $Update.Id.UpdateId -or
                $approval.UpdateId.RevisionNumber -isnot [int] -or
                $approval.UpdateId.RevisionNumber -ne $Update.Id.RevisionNumber) {
                return 'Approval identity or revision is missing, invalid or does not match the current revision.'
            }

            $action = $approval.Action
            $state = $approval.State
            if ($null -eq $action -or -not $action.GetType().IsEnum -or
                $action.GetType().FullName -ne 'Microsoft.UpdateServices.Administration.UpdateApprovalAction' -or
                $action.ToString() -ne 'Install') {
                return 'An approval action is unavailable, invalid or not installation; preserve the administrative decision.'
            }
            if ($null -eq $state -or -not $state.GetType().IsEnum -or
                $state.GetType().FullName -ne 'Microsoft.UpdateServices.Administration.UpdateApprovalState' -or
                $state.ToString() -notin @('Active', 'Pending')) {
                return 'Approval state is unavailable or invalid.'
            }
        }
        return $null
    }
    if ($approvals.Count -gt 0) {
        return 'Existing administrative approval decisions must be preserved.'
    }
    return $null
}

function Get-ClientStatusSafety {
    param ($Update)

    # Check local and reported downstream clients; neither result predicts
    # future applicability or captures clients that have not reported.
    foreach ($downstream in @($false, $true)) {
        $scope = New-Object Microsoft.UpdateServices.Administration.ComputerTargetScope
        $scope.IncludeDownstreamComputerTargets = $downstream
        $summary = $Update.GetSummary($scope)
        if ($null -eq $summary) {
            return 'Client status summary is unavailable.'
        }
        foreach ($name in @('NotInstalledCount', 'DownloadedCount', 'FailedCount', 'InstalledPendingRebootCount', 'UnknownCount')) {
            $property = $summary.PSObject.Properties[$name]
            if ($null -eq $property -or $property.Value -isnot [int] -or $property.Value -lt 0) {
                return ('Client status {0} is unavailable or invalid.' -f $name)
            }
            if ($property.Value -gt 0) {
                return ('Client status {0} is {1}; preserve reported need or uncertainty.' -f $name, $property.Value)
            }
        }
    }
    return $null
}

function Invoke-UpdateMutation {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        $Update,
        $Group,
        [ValidateSet('Decline', 'AcceptLicense', 'Approve')]
        [string]$Action,
        [switch]$RetiringApprovals,
        [hashtable]$Counts
    )

    $updateId = $Update.Id
    if ($null -eq $updateId -or $updateId.UpdateId -isnot [guid] -or
        $updateId.UpdateId -eq [guid]::Empty -or $updateId.RevisionNumber -isnot [int] -or
        $updateId.RevisionNumber -le 0) {
        throw ('WSUS update "{0}" does not have a valid GUID and specific revision number.' -f $Update.Title)
    }

    $target = '{0} [{1}, revision {2}]' -f $Update.Title, $updateId.UpdateId, $updateId.RevisionNumber
    $description = switch ($Action) {
        'Decline' {
            if ($RetiringApprovals) {
                'Decline update and remove existing approvals across all revisions'
            }
            else {
                'Decline update'
            }
        }
        'AcceptLicense' { 'Accept update license agreement' }
        'Approve' { 'Approve update for installation in group {0}' -f $Group.Name }
    }
    Log ('Proposed operation: {0} on {1}.' -f $description, $target) -ForegroundColor Cyan
    if (-not $PSCmdlet.ShouldProcess($target, $description)) {
        if ($WhatIfPreference) {
            $Counts.Simulated++
            Log ('Simulated operation (WhatIf): {0} on {1}; no change was made.' -f $description, $target) -ForegroundColor Yellow
            return 'Simulated'
        }
        $Counts.Skipped++
        Log ('Skipped operation (confirmation declined): {0} on {1}.' -f $description, $target) -ForegroundColor Yellow
        return 'Skipped'
    }

    Log ('Attempting operation: {0} on {1}.' -f $description, $target) -ForegroundColor Cyan
    $Counts.Attempted++
    $script:mutationAttempted = $true
    try {
        switch ($Action) {
            'Decline' { $null = $Update.Decline() }
            'AcceptLicense' { $null = $Update.AcceptLicenseAgreement() }
            'Approve' { $null = $Update.Approve('Install', $Group) }
        }
    }
    catch {
        $Counts.Failed++
        Log ('Failed operation: {0} on {1}; server state may have changed: {2}' -f
            $description, $target, $_.Exception.Message) -ForegroundColor Red
        throw
    }

    switch ($Action) {
        'Decline' { $Counts.Declined++ }
        'AcceptLicense' { $Counts.Accepted++ }
        'Approve' { $Counts.Approved++ }
    }
    Log ('Completed operation: {0} on {1}.' -f $description, $target) -ForegroundColor Green
    return 'Completed'
}

function Invoke-WsusUpdateProcessing {
    param ($Wsus, [hashtable]$Selection, [hashtable]$Policy, $Group, [switch]$Approve, [switch]$Upgrades,
        [switch]$RetireProducts, [hashtable]$Counts)

    # These are the original supported classifications, identified by WSUS GUID.
    $permitted = @(
        'e6cf1350-c01b-414d-a61f-263d14d133b4', 'e0789628-ce08-4437-be74-2495b842f43b',
        'ebfc1fc5-71a4-4f7b-9aca-3b9a503104a0', 'b54e7d24-7add-428f-8b75-90a396fa584f',
        '0fa1201d-4330-4fa8-8ae9-b877473b6441', '68c5b0a3-d1a6-4553-ae49-01d3a7827828',
        'b4832bd8-e735-4761-8daf-37f882276dab', '28bc880e-0592-4cbf-8f95-c79b17911d5f',
        'cd5ffd1e-e932-4e3a-bf74-18bf0b1bbd83'
    )
    if ($Upgrades) {
        $permitted += '3689bdc8-b205-4af4-8d4a-a63924c5e9d5'
    }

    $updates = $Wsus.GetUpdates()
    if ($null -eq $updates) {
        throw 'WSUS did not return an update collection.'
    }

    foreach ($update in $updates) {
        $Counts.Evaluated++
        $updateId = $update.Id
        if ($null -eq $updateId -or $updateId.UpdateId -isnot [guid] -or
            $updateId.UpdateId -eq [guid]::Empty -or $updateId.RevisionNumber -isnot [int] -or
            $updateId.RevisionNumber -le 0) {
            throw ('WSUS update "{0}" does not have a valid GUID and specific revision number.' -f $update.Title)
        }

        $identity = '{0} [{1}, revision {2}]' -f $update.Title, $updateId.UpdateId, $updateId.RevisionNumber
        $finding = Get-UpdatePolicyFinding -Update $update -Selection $Selection -Policy $Policy
        if ($null -eq $finding -or $finding.Status -notin @('Excluded', 'NoExclusion', 'Review')) {
            throw ('Invalid policy finding for update {0}.' -f $identity)
        }
        $reason = $finding.Reasons -join ' '
        if ($finding.Status -eq 'Review' -or ($finding.Status -eq 'NoExclusion' -and -not $Approve)) {
            $Counts.Preserved++
            Log ('Preserved {0}: {1}' -f $identity, $reason)
            continue
        }

        $attemptsBeforeUpdate = $Counts.Attempted
        try {
            $retirement = $RetireProducts -and $finding.Status -eq 'Excluded' -and $finding.DeselectedProduct
            if ($retirement -and $update.IsApproved -is [bool] -and $update.IsApproved) {
                Log ('Retirement consideration {0}: confirmed deselected-product exclusion and existing current approval; RetireDeselectedProducts explicitly permits consideration of installation approval retirement. Policy: {1}' -f
                    $identity, $reason) -ForegroundColor Yellow
            }
            $approvalReason = Get-UpdateApprovalSafety -Update $update -PermitInstallationRetirement:$retirement
            if ($approvalReason) {
                $Counts.Preserved++
                Log ('Preserved {0}: {1} Policy: {2}' -f $identity, $approvalReason, $reason) -ForegroundColor Yellow
                continue
            }

            if ($finding.Status -eq 'Excluded') {
                $retiringApprovals = $retirement -and $update.IsApproved
                if ($retiringApprovals) {
                    Log ('Confirmed existing installation approvals for retirement consideration: {0}.' -f $identity) -ForegroundColor Yellow
                }
                $clientReason = Get-ClientStatusSafety -Update $update
                if ($clientReason) {
                    $Counts.Preserved++
                    Log ('Preserved {0}: {1} Policy: {2}' -f $identity, $clientReason, $reason) -ForegroundColor Yellow
                    continue
                }
                Log ('Decline candidate {0}: {1}' -f $identity, $reason)
                $null = Invoke-UpdateMutation -Update $update -Action Decline -RetiringApprovals:$retiringApprovals -Counts $Counts
                continue
            }

            $classification = $update.GetUpdateClassification()
            if ($null -eq $classification -or $classification.Id -isnot [guid] -or
                $classification.Id.ToString() -notin $permitted) {
                $Counts.Preserved++
                Log ('Preserved {0}: classification is not permitted for automatic approval.' -f $identity)
                continue
            }

            # Approving a bundle also approves its children, whose policy may differ.
            $children = $update.GetRelatedUpdates('UpdatesBundledByThisUpdate')
            if ($children -isnot [System.Collections.IList] -or $children.Count -gt 0) {
                $Counts.Preserved++
                Log ('Preserved {0}: bundled or unavailable child updates require review.' -f $identity)
                continue
            }

            $license = $update.PSObject.Properties['RequiresLicenseAgreementAcceptance']
            if ($null -eq $license -or $license.Value -isnot [bool]) {
                $Counts.Preserved++
                Log ('Preserved {0}: license acceptance requirement is unavailable.' -f $identity) -ForegroundColor Yellow
                continue
            }
            Log ('Approval candidate {0}: {1}' -f $identity, $reason)
            if ($license.Value) {
                $result = Invoke-UpdateMutation -Update $update -Action AcceptLicense -Counts $Counts
                if ($result -eq 'Skipped') {
                    $Counts.Preserved++
                    continue
                }
                if ($result -eq 'Completed') {
                    $null = $update.Refresh()
                    if ($update.RequiresLicenseAgreementAcceptance -isnot [bool] -or $update.RequiresLicenseAgreementAcceptance) {
                        $Counts.Failed++
                        throw 'License acceptance could not be confirmed after refreshing the update.'
                    }

                    $refreshedFinding = Get-UpdatePolicyFinding -Update $update -Selection $Selection -Policy $Policy
                    if ($null -eq $refreshedFinding -or $refreshedFinding.Status -notin @('Excluded', 'NoExclusion', 'Review')) {
                        throw ('Invalid policy finding for update {0} after license acceptance.' -f $identity)
                    }
                    if ($refreshedFinding.Status -ne 'NoExclusion') {
                        $Counts.Preserved++
                        $refreshedReason = $refreshedFinding.Reasons -join ' '
                        Log ('Preserved {0} after license acceptance: {1}' -f $identity, $refreshedReason) -ForegroundColor Yellow
                        continue
                    }

                    $approvalReason = Get-UpdateApprovalSafety -Update $update
                    if ($approvalReason) {
                        $Counts.Preserved++
                        Log ('Preserved {0} after license acceptance: {1}' -f $identity, $approvalReason) -ForegroundColor Yellow
                        continue
                    }

                    $classification = $update.GetUpdateClassification()
                    if ($null -eq $classification -or $classification.Id -isnot [guid] -or
                        $classification.Id.ToString() -notin $permitted) {
                        $Counts.Preserved++
                        Log ('Preserved {0} after license acceptance: classification is not permitted for automatic approval.' -f $identity) -ForegroundColor Yellow
                        continue
                    }

                    $children = $update.GetRelatedUpdates('UpdatesBundledByThisUpdate')
                    if ($children -isnot [System.Collections.IList] -or $children.Count -gt 0) {
                        $Counts.Preserved++
                        Log ('Preserved {0} after license acceptance: bundled or unavailable child updates require review.' -f $identity) -ForegroundColor Yellow
                        continue
                    }
                }
                else {
                    Log ('Approval simulation for {0} assumes the separately simulated license acceptance.' -f $identity)
                }
            }
            $null = Invoke-UpdateMutation -Update $update -Group $Group -Action Approve -Counts $Counts
        }
        catch {
            $cause = $_.Exception.GetBaseException()
            if ($Counts.Attempted -eq $attemptsBeforeUpdate -and
                $cause.GetType().FullName -eq 'Microsoft.UpdateServices.Administration.WsusObjectNotFoundException') {
                $Counts.Preserved++
                Log ('Preserved {0}: WSUS object was not found: {1} Policy: {2}' -f $identity, $cause.Message, $reason) -ForegroundColor Yellow
                continue
            }
            throw
        }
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
function Invoke-WSUSUpdateManager {
    $exitCode = 0
    $script:currentStage = 'startup'
    $script:mutationAttempted = $false
    $counts = @{
        Evaluated = 0; Preserved = 0; Attempted = 0; Declined = 0
        Approved = 0; Accepted = 0; Simulated = 0; Skipped = 0; Failed = 0
    }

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
        if ($AutoApprove -and [string]::IsNullOrWhiteSpace($ApprovalGroup)) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'AutoApprove requires a nonempty ApprovalGroup.')
        }
        if (-not $AutoApprove -and $script:approvalGroupSpecified) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'ApprovalGroup requires AutoApprove.')
        }
        $languageSummary = if ($policy.Languages.Count -eq 0) { 'all languages' } else { $policy.Languages -join ', ' }
        Log ('Effective configuration: server={0}; port={1}; SSL={2}; categories={3}; languages={4}' -f
            $WsusServer, $Port, $UseSSL.IsPresent, ($policy.Categories -join ', '), $languageSummary)
        Log ('Policy: synchronization={0}; policy declination=enabled; auto-approval={1}; upgrades={2}; approval group={3}; retire deselected products={4}' -f
            (-not $NoSync), $AutoApprove.IsPresent, $IncludeUpgrades.IsPresent, $ApprovalGroup, $RetireDeselectedProducts.IsPresent)
        if ($WhatIfPreference) {
            Log 'WhatIf is enabled: no WSUS mutation will be performed by this run. Diagnostic logging and local log retention continue.'
            Log 'Policy simulation uses the current WSUS catalogue, not hypothetical updates from a synchronization this run did not start.'
        }

        $runtimeResult = Test-RuntimePrerequisites -Runtime $runtime
        if ($runtimeResult.ExitCode -ne 0) {
            throw (New-ExitCodeException -ExitCode $runtimeResult.ExitCode -Message $runtimeResult.Message)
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

        $configuration = $wsus.GetConfiguration()
        if ($null -eq $configuration -or $configuration.IsReplicaServer -isnot [bool]) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'WSUS replica configuration is unavailable.')
        }
        if ($configuration.IsReplicaServer) {
            throw (New-ExitCodeException -ExitCode 20 -Message 'Update processing is unavailable on a replica WSUS server.')
        }

        $group = $null
        if ($AutoApprove) {
            $group = Get-ApprovalTarget -Wsus $wsus -Name $ApprovalGroup
            Log ('Explicit approval group: {0} [{1}].' -f $group.Name, $group.Id)
        }

        $script:currentStage = 'synchronization'
        Invoke-WsusSynchronization -Subscription $subscription -WsusServer $WsusServer -Port $Port `
            -UseSSL:$UseSSL -SkipStart:$NoSync

        $script:currentStage = 'processing'
        $selection = Get-WsusSubscriptionSelection -Wsus $wsus
        Log ('Read subscription selections: {0} product categories and {1} classifications.' -f
            $selection.CategoryTypes.Count, $selection.ClassificationIds.Count)
        Invoke-WsusUpdateProcessing -Wsus $wsus -Selection $selection -Policy $policy -Group $group `
            -Approve:$AutoApprove -Upgrades:$IncludeUpgrades -RetireProducts:$RetireDeselectedProducts -Counts $counts
    }
    catch {
        $errorRecord = $_

        if ($script:currentStage -eq 'processing' -and $counts.Failed -eq 0) {
            $counts.Failed++
        }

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
        Log ('Summary: evaluated={0}; preserved={1}; attempted={2}; declined={3}; approved={4}; licenses accepted={5}; simulated={6}; skipped={7}; failed={8}.' -f
            $counts.Evaluated, $counts.Preserved, $counts.Attempted, $counts.Declined, $counts.Approved,
            $counts.Accepted, $counts.Simulated, $counts.Skipped, $counts.Failed)
        Log ('Exit code: {0}' -f $exitCode)
    }

    return $exitCode
}

# Dot-sourcing defines the functions without running the script, which lets
# tests exercise them directly. A normal invocation exits with the result.
if ($MyInvocation.InvocationName -ne '.') {
    exit (Invoke-WSUSUpdateManager)
}