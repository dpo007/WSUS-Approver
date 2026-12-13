BeforeAll {
    $scriptPath = Join-Path $PSScriptRoot '..\WSUS-UpdateManager.ps1'
    $tokens = $null
    $parseErrors = $null
    $scriptAst = [System.Management.Automation.Language.Parser]::ParseFile(
        $scriptPath,
        [ref]$tokens,
        [ref]$parseErrors
    )

    $script:fixtureRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
        'WSUS-UpdateManager.Tests-{0}' -f [guid]::NewGuid().ToString('N')
    )
    $script:fixtureScript = Join-Path $script:fixtureRoot 'WSUS-UpdateManager.ps1'
    $script:fixtureModuleRoot = Join-Path $script:fixtureRoot 'Modules'
    $script:emptyModuleRoot = Join-Path $script:fixtureRoot 'NoModules'
    $script:fixtureModulePath = Join-Path $script:fixtureModuleRoot 'UpdateServices'
    $script:windowsPowerShellPath = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:powerShell7Path = (Get-Command pwsh.exe -ErrorAction SilentlyContinue).Source

    New-Item -ItemType Directory -Path $script:fixtureRoot, $script:fixtureModulePath, $script:emptyModuleRoot -Force | Out-Null
    Copy-Item -LiteralPath $scriptPath -Destination $script:fixtureScript

    @'
if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'importFailure') {
    throw [System.Exception]::new('Test module import failure')
}

$script:statusCalls = 0
$script:historyCalls = 0

if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like 'op*') {
    Add-Type -TypeDefinition 'namespace Microsoft.UpdateServices.Administration {
        public enum PublicationState { Published, Expired }
        public enum UpdateApprovalAction { Install, Uninstall, NotApproved, All }
        public enum UpdateApprovalState { Pending, Active }
        public class UpdateLanguage { public const string All = "all"; }
        public class ComputerTargetScope { public bool IncludeDownstreamComputerTargets { get; set; } }
    }'
    $script:product = [pscustomobject]@{
        Id = [guid]'11111111-2222-3333-4444-555555555555'
        Type = 'Product'
    }
    $classificationId = if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like '*Upgrade*') {
        '3689bdc8-b205-4af4-8d4a-a63924c5e9d5'
    }
    else {
        '0fa1201d-4330-4fa8-8ae9-b877473b6441'
    }
    $script:classification = [pscustomobject]@{ Id = [guid]$classificationId }
}

function Write-TestOperation {
    param([string]$Name)
    [System.IO.File]::AppendAllText(
        $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS,
        ($Name + [Environment]::NewLine),
        [System.Text.Encoding]::UTF8
    )
}

function Start-Sleep {
    param([int]$Milliseconds)
    Write-TestOperation 'sleep'
}

function Get-WsusServer {
    param (
        [string]$Name,
        [int]$PortNumber,
        [switch]$UseSsl
    )

    if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('appendFailureSuccess', 'appendFailureConnection')) {
        $log = Get-ChildItem -LiteralPath $env:WSUS_UPDATEMANAGER_TEST_LOG_FOLDER -Filter 'wsus-updatemanager_*.log' -File | Select-Object -First 1
        $script:logLock = [System.IO.File]::Open($log.FullName, 'Open', 'ReadWrite', 'None')
    }

    switch ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO) {
        { $_ -in @('connectionFailure', 'appendFailureConnection') } {
            throw [System.Exception]::new('Test WSUS endpoint unavailable')
        }
        'permissionFailure' {
            throw [System.UnauthorizedAccessException]::new('Test WSUS access denied')
        }
    }

    $script:testSubscription = New-Object PSObject
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetSynchronizationStatus -Value {
        Write-TestOperation 'status'
        $script:statusCalls++
        if (($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'deadlineInitialStatus' -and $script:statusCalls -eq 1) -or
            ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'deadlineStartStatus' -and $script:statusCalls -eq 2) -or
            ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'deadlinePollStatus' -and $script:statusCalls -eq 3)) {
            # Simulate the deadline passing during this API call, without waiting.
            $env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED = '1'
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'syncFailure') {
            throw [System.Exception]::new('Test synchronization status failure')
        }

        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('alreadyRunning', 'alreadyStopping', 'staleCanceled') -and $script:statusCalls -eq 1) {
            if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('alreadyStopping', 'staleCanceled')) {
                return 'Stopping'
            }
            return 'Running'
        }

        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'raceDuringAuthorization' -and $script:statusCalls -eq 2) {
            return 'Running'
        }

        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'syncPoll') {
            if ($script:statusCalls -eq 3) {
                return 'Running'
            }
            if ($script:statusCalls -eq 4) {
                return 'Stopping'
            }
        }

        return 'NotProcessing'
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name StartSynchronization -Value {
        Write-TestOperation 'start'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'deadlineStartCall') {
            $env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED = '1'
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'startFailure') {
            throw [System.Exception]::new('Test synchronization start failure')
        }
        return [pscustomobject]@{ Result = 'synchronization started' }
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetLastSynchronizationInfo -Value {
        Write-TestOperation 'history'
        $script:historyCalls++
        if (($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'deadlineBaselineHistory' -and $script:historyCalls -eq 1) -or
            ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'deadlineResultHistory' -and $script:historyCalls -eq 2)) {
            $env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED = '1'
        }
        $id = '11111111-1111-1111-1111-111111111111'
        $result = 'Succeeded'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'staleCanceled') {
            $result = 'Canceled'
        }
        if ($script:historyCalls -gt 1) {
            if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -ne 'staleCanceled') {
                $id = '22222222-2222-2222-2222-222222222222'
            }
            switch ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO) {
                'syncFailed' { $result = 'Failed' }
                'alreadyStopping' { $result = 'Canceled' }
                'syncCanceled' { $result = 'Canceled' }
                'syncUnknown' { $result = 'Unknown' }
            }
        }
        return [pscustomobject]@{ Id = $id; Result = $result; Error = 'TestError'; ErrorText = 'Test synchronization detail' }
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetUpdateCategories -Value {
        Write-TestOperation 'selectedCategories'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like 'op*') {
            if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireUnresolvedAncestry') {
                return ,@([pscustomobject]@{
                    Id = [guid]'33333333-4444-5555-6666-777777777777'
                    Type = 'ProductFamily'
                })
            }
            return ,@($script:product)
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'categoryReadFailure') {
            throw [System.Exception]::new('Test selected category read failure')
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'nullSelections') {
            return $null
        }
        # The documented API returns a collection, including when empty.
        return ,@()
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetUpdateClassifications -Value {
        Write-TestOperation 'selectedClassifications'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like 'op*') {
            if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicenseClassificationAfterRefresh') {
                return ,@($script:classification, [pscustomobject]@{ Id = [guid]'5c9376ab-8ce6-464a-b136-22113dd69801' })
            }
            return ,@($script:classification)
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'classificationPermissionFailure') {
            throw [System.UnauthorizedAccessException]::new('Test classification access denied')
        }
        return ,@()
    }

    $server = New-Object PSObject
    $server | Add-Member -MemberType ScriptMethod -Name GetSubscription -Value {
        Write-TestOperation 'subscription'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'readPermissionFailure') {
            throw [System.UnauthorizedAccessException]::new('Test WSUS subscription-read permission denied')
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'readConnectionFailure') {
            throw [System.Exception]::new('Test WSUS subscription-read connection failure')
        }

        return $script:testSubscription
    }
    $server | Add-Member -MemberType ScriptMethod -Name GetUpdates -Value {
        Write-TestOperation 'GetUpdates'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opEnumerationFailure') {
            throw 'Test update enumeration failure'
        }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like 'op*') {
            $scenario = $env:WSUS_UPDATEMANAGER_TEST_SCENARIO
            if ($scenario -like 'opRerun*' -and $null -ne $script:fixtureUpdate) {
                return ,@($script:fixtureUpdate)
            }
            $title = if ($scenario -notlike 'opLicense*' -and
                ($scenario -match 'Decline|Needed|Unknown|Approved|MissingStatus|Stale|Expired|Review|Superseded|Infrastructure' -or
                $scenario -in @('opRetireCategory', 'opRetireCategoryBundle', 'opRetireCombined'))) {
                'Update Preview for Windows 11'
            }
            else {
                'Security Update for Windows 11'
            }
            if ($scenario -eq 'opRetireArchitecture') {
                $title = 'Security Update for Windows 11 for x86-based Systems (KB1234567)'
            }
            if ($scenario -eq 'opRetireBeta') {
                $title = 'Microsoft Edge-Beta Channel Version 155'
            }
            $update = [pscustomobject]@{
                Id = [pscustomobject]@{
                    UpdateId = [guid]'aaaaaaaa-1111-2222-3333-444444444444'
                    RevisionNumber = [int]1
                }
                Title = $title
                LegacyName = ''
                PublicationState = [Microsoft.UpdateServices.Administration.PublicationState]::Published
                IsSuperseded = ($scenario -in @('opSuperseded', 'opRetireSuperseded'))
                IsDeclined = ($scenario -in @('opAlreadyDeclined', 'opRetireAlreadyDeclined'))
                IsWsusInfrastructureUpdate = ($scenario -in @('opInfrastructure', 'opRetireInfrastructure'))
                IsApproved = ($scenario -eq 'opApproved' -or
                    ($scenario -like 'opRetire*' -and $scenario -ne 'opRetireNoApprovalFlag'))
                HasStaleUpdateApprovals = ($scenario -in @('opStale', 'opRetireStale'))
                RequiresLicenseAgreementAcceptance = ($scenario -match 'License')
                WasRefreshed = $false
            }
            if ($scenario -in @('opExpired', 'opRetireExpired')) {
                $update.PublicationState = [Microsoft.UpdateServices.Administration.PublicationState]::Expired
            }
            if ($scenario -eq 'opReview') {
                $update.Title = ''
            }
            if ($scenario -eq 'opRetireInvalidFlag') {
                $update.HasStaleUpdateApprovals = 'unknown'
            }
            $update | Add-Member ScriptMethod GetUpdateClassification {
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireClassification') {
                    return [pscustomobject]@{ Id = [guid]'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' }
                }
                if ($this.WasRefreshed -and $env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicenseClassificationAfterRefresh') {
                    return [pscustomobject]@{ Id = [guid]'5c9376ab-8ce6-464a-b136-22113dd69801' }
                }
                return $script:classification
            }
            $update | Add-Member ScriptMethod GetUpdateCategories {
                $scenario = $env:WSUS_UPDATEMANAGER_TEST_SCENARIO
                if ($scenario -like 'opRetire*' -and
                    $scenario -notin @('opRetireSelected', 'opRetireClassification', 'opRetireCategory',
                        'opRetireLanguage', 'opRetireArchitecture', 'opRetireBeta')) {
                    $other = [pscustomobject]@{
                        Id = [guid]'22222222-3333-4444-5555-666666666666'
                        Type = 'Product'
                    }
                    if ($scenario -eq 'opRetireUnresolvedProduct') { $other.Id = [guid]::Empty }
                    $other | Add-Member ScriptMethod GetParentUpdateCategory { return $null }
                    if ($scenario -eq 'opRetireShared') { return ,@($other, $script:product) }
                    return ,@($other)
                }
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opUpgradeUnselected') {
                    return ,@([pscustomobject]@{
                        Id = [guid]'22222222-3333-4444-5555-666666666666'
                        Type = 'Product'
                    })
                }
                return ,@($script:product)
            }
            $update | Add-Member ScriptMethod GetRelatedUpdates {
                param($relationship)
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('opRetireBundle', 'opRetireCategoryBundle')) {
                    return ,@([pscustomobject]@{ Title = 'Bundled child' })
                }
                if ($this.WasRefreshed -and $env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicenseBundleAfterRefresh') {
                    return ,@([pscustomobject]@{
                        Id = [pscustomobject]@{
                            UpdateId = [guid]'cccccccc-1111-2222-3333-444444444444'
                            RevisionNumber = [int]1
                        }
                    })
                }
                return ,@()
            }
            $update | Add-Member ScriptMethod GetSupportedUpdateLanguages {
                $languages = New-Object System.Collections.Specialized.StringCollection
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireLanguage') {
                    $null = $languages.Add('fr-fr')
                }
                elseif ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireUncertainLanguage') {
                    $null = $languages.Add('invalid language')
                }
                else {
                    $null = $languages.Add('en-us')
                }
                return ,$languages
            }
            $update | Add-Member ScriptMethod GetUpdateApprovals {
                Write-TestOperation 'approvals'
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like '*MissingApproval') { return $null }
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like 'opRetire*') {
                    if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireEmptyApproval') { return ,@() }
                    $approval = [pscustomobject]@{
                        Id = [guid]'44444444-5555-6666-7777-888888888888'
                        ComputerTargetGroupId = [guid]'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
                        UpdateId = [pscustomobject]@{
                            UpdateId = $this.Id.UpdateId
                            RevisionNumber = $this.Id.RevisionNumber
                        }
                        Action = [Microsoft.UpdateServices.Administration.UpdateApprovalAction]::Install
                        State = [Microsoft.UpdateServices.Administration.UpdateApprovalState]::Active
                    }
                    switch ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO) {
                        'opRetireInvalidApproval' { $approval.Action = 'Install' }
                        'opRetireRemoval' { $approval.Action = [Microsoft.UpdateServices.Administration.UpdateApprovalAction]::Uninstall }
                        'opRetireOtherDecision' { $approval.Action = [Microsoft.UpdateServices.Administration.UpdateApprovalAction]::NotApproved }
                        'opRetireRevision' { $approval.UpdateId.RevisionNumber = 2 }
                        'opRetireWrongIdentity' { $approval.UpdateId.UpdateId = [guid]::NewGuid() }
                        'opRetireInvalidState' { $approval.State = 'Active' }
                        'opRetireMissingGroupId' { $approval.ComputerTargetGroupId = [guid]::Empty }
                        'opRetirePending' { $approval.State = [Microsoft.UpdateServices.Administration.UpdateApprovalState]::Pending }
                    }
                    if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireMixed') {
                        $otherApproval = $approval.PSObject.Copy()
                        $otherApproval.Action = [Microsoft.UpdateServices.Administration.UpdateApprovalAction]::Uninstall
                        return ,@($approval, $otherApproval)
                    }
                    return ,@($approval)
                }
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -like '*OtherGroupApproval') { return ,@('existing decision') }
                if ($this.WasRefreshed -and $env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicenseApprovalAfterRefresh') {
                    return ,@('new administrative decision')
                }
                return ,@()
            }
            $update | Add-Member ScriptMethod GetSummary {
                param($scope)
                Write-TestOperation ('summary-{0}' -f $scope.IncludeDownstreamComputerTargets)
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('opMissingStatus', 'opRetireMissingStatus')) { return $null }
                return [pscustomobject]@{
                    NotInstalledCount = [int](
                        $env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('opNeeded', 'opRetireNeeded') -or
                        ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('opDownstreamNeeded', 'opRetireDownstreamNeeded') -and $scope.IncludeDownstreamComputerTargets)
                    )
                    DownloadedCount = [int]($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireDownloaded')
                    FailedCount = [int]($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireFailed')
                    InstalledPendingRebootCount = [int]($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetirePendingReboot')
                    UnknownCount = if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opRetireInvalidStatus') {
                        'unknown'
                    }
                    else {
                        [int]($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('opUnknown', 'opRetireUnknown'))
                    }
                }
            }
            $update | Add-Member ScriptMethod Decline {
                Write-TestOperation 'decline'
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -in @('opFailDecline', 'opRetireFailDecline')) { throw 'Test decline failure' }
                $this.IsDeclined = $true
            }
            $update | Add-Member ScriptMethod AcceptLicenseAgreement {
                Write-TestOperation 'license'
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opFailLicense') { throw 'Test license failure' }
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -ne 'opUnconfirmedLicense') {
                    $this.RequiresLicenseAgreementAcceptance = $false
                }
            }
            $update | Add-Member ScriptMethod Refresh {
                Write-TestOperation 'refresh'
                $this.WasRefreshed = $true
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicenseExpiredAfterRefresh') {
                    $this.PublicationState = [Microsoft.UpdateServices.Administration.PublicationState]::Expired
                }
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicensePolicyAfterRefresh') {
                    $this.Title = 'Update Preview for Windows 11'
                }
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opLicenseIdentityAfterRefresh') {
                    $this.Id.RevisionNumber = 0
                }
            }
            $update | Add-Member ScriptMethod Approve {
                param($action, $group)
                Write-TestOperation ('approve-{0}-{1}' -f $action, $group.Name)
                if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -match 'FailApprove') { throw 'Test approval failure' }
                $this.IsApproved = $true
            }
            switch ($scenario) {
                'opIdentityNullDecline' { $update.Id = $null }
                'opIdentityEmptyGuidDecline' { $update.Id.UpdateId = [guid]::Empty }
                'opIdentityMissingRevisionDecline' { $update.Id.PSObject.Properties.Remove('RevisionNumber') }
                'opIdentityZeroRevisionDecline' { $update.Id.RevisionNumber = 0 }
                'opIdentityNegativeRevisionDecline' { $update.Id.RevisionNumber = -1 }
                'opIdentityWrongTypeDecline' { $update.Id.UpdateId = 'not-a-guid' }
                'opRetireIdentity' { $update.Id.RevisionNumber = 0 }
                'opDistinctDeclineIdentities' {
                    $otherRevision = $update.PSObject.Copy()
                    $otherRevision.Id = [pscustomobject]@{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = [int]2
                    }
                    $otherUpdate = $update.PSObject.Copy()
                    $otherUpdate.Id = [pscustomobject]@{
                        UpdateId = [guid]'bbbbbbbb-1111-2222-3333-444444444444'
                        RevisionNumber = [int]1
                    }
                    return ,@($update, $otherRevision, $otherUpdate)
                }
            }
            $script:fixtureUpdate = $update
            return ,@($update)
        }
        return ,@()
    }
    $server | Add-Member ScriptMethod GetConfiguration {
        Write-TestOperation 'configuration'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opReplicaConfigMissing') { return $null }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opReplicaConfigInvalid') {
            return [pscustomobject]@{ IsReplicaServer = 'unknown' }
        }
        return [pscustomobject]@{ IsReplicaServer = ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opReplica') }
    }
    $server | Add-Member ScriptMethod GetComputerTargetGroups {
        Write-TestOperation 'groups'
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opMissingGroup') { return ,@() }
        $group = [pscustomobject]@{ Name = 'Pilot'; Id = [guid]'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' }
        if ($env:WSUS_UPDATEMANAGER_TEST_SCENARIO -eq 'opAmbiguousGroup') {
            return ,@($group, $group)
        }
        return ,@($group)
    }

    return $server
}

Export-ModuleMember -Function Get-WsusServer, Start-Sleep
'@ | Set-Content -LiteralPath (Join-Path $script:fixtureModulePath 'UpdateServices.psm1') -Encoding ASCII

    function Invoke-WSUSUpdateManagerProcess {
        param (
            [Parameter(Mandatory = $true)]
            [string]$PowerShellPath,
            [Parameter(Mandatory = $true)]
            [string]$Scenario,
            [Parameter(Mandatory = $true)]
            [string]$ModulePath,
            [switch]$BlockLogInitialization,
            [switch]$KeepLogs,
            [switch]$CheckOutputShape,
            [switch]$CheckEmptyLanguages,
            [switch]$CheckTimeout,
            [switch]$CheckSimulatedDeadline,
            [switch]$CheckWhatIfOutput,
            [switch]$CheckAuthorizationDeadline,
            [switch]$CheckDeadlineDuringAttemptLog,
            [switch]$CheckConfirmPreference,
            [switch]$NoSyncForDeadline,
            [switch]$CheckPartialFailure,
            [switch]$CheckRepeat,
            [string[]]$Responses = @(),
            [string[]]$Arguments = @('-WsusServer', 'wsus.invalid', '-Port', '8530', '-AllowedCategories', 'X64', '-NoSync')
        )

        $previousModulePath = $env:PSModulePath
        $previousScenario = $env:WSUS_UPDATEMANAGER_TEST_SCENARIO
        $previousLogFolder = $env:WSUS_UPDATEMANAGER_TEST_LOG_FOLDER
        $previousOperations = $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS
        $previousErrorActionPreference = $ErrorActionPreference
        try {
            $logsPath = Join-Path $script:fixtureRoot 'logs'
            if (-not $KeepLogs -and (Test-Path -LiteralPath $logsPath)) {
                Remove-Item -LiteralPath $logsPath -Recurse -Force
            }
            if ($BlockLogInitialization) {
                Set-Content -LiteralPath $logsPath -Value 'not a directory' -Encoding ASCII
            }

            $env:PSModulePath = $ModulePath
            $env:WSUS_UPDATEMANAGER_TEST_SCENARIO = $Scenario
            $env:WSUS_UPDATEMANAGER_TEST_LOG_FOLDER = $logsPath
            $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS = Join-Path $script:fixtureRoot 'operations.txt'
            if (Test-Path -LiteralPath $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS) {
                Remove-Item -LiteralPath $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS -Force
            }
            $ErrorActionPreference = 'Continue'
            $stderrPath = Join-Path $script:fixtureRoot 'stderr.txt'
            $launchPath = $script:fixtureScript
            $launchArguments = $Arguments
            if ($CheckOutputShape -or $CheckEmptyLanguages -or $CheckTimeout -or $CheckSimulatedDeadline -or
                $CheckWhatIfOutput -or $CheckAuthorizationDeadline -or $CheckDeadlineDuringAttemptLog -or
                $CheckConfirmPreference -or $CheckPartialFailure -or $CheckRepeat) {
                $wrapperPath = Join-Path $script:fixtureRoot 'CheckOutputShape.ps1'
                @'
param([string]$Target, [string]$Mode)
if ($Mode -eq 'emptyLanguages') {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64 -AllowedLanguages @() -NoSync
}
elseif ($Mode -eq 'deadlineNoSync') {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64 -NoSync
}
elseif ($Mode -eq 'whatIfOutput') {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64 -WhatIf
    $WhatIfPreference = $true
}
elseif ($Mode -eq 'confirmPreference') {
    $ConfirmPreference = 'Low'
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64
}
elseif ($Mode -eq 'authorizationDeadline') {
    $ConfirmPreference = 'Low'
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64
}
elseif ($Mode -eq 'deadlineDuringAttemptLog') {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64
}
elseif ($Mode -eq 'repeatDecline') {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64 -NoSync
}
elseif ($Mode -eq 'repeatApprove') {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64 -NoSync -AutoApprove -ApprovalGroup Pilot
}
else {
    . $Target -WsusServer 'wsus.invalid' -Port 8530 -AllowedCategories X64
}
if ($Mode -eq 'timeout') {
    $syncImplementation = ${function:Invoke-WsusSynchronization}
    function Invoke-WsusSynchronization {
        param($Subscription, [string]$WsusServer, [int]$Port, [switch]$UseSSL, [switch]$SkipStart)
        & $syncImplementation -Subscription $Subscription -WsusServer $WsusServer -Port $Port `
            -UseSSL:$UseSSL -SkipStart:$SkipStart -Timeout ([timespan]::Zero)
    }
}
if ($Mode -eq 'authorizationDeadline') {
    $deadlineImplementation = ${function:Assert-SynchronizationDeadline}
    $script:deadlineCheckCalls = 0
    function Assert-SynchronizationDeadline {
        param($Timer, [timespan]$Timeout)
        $script:deadlineCheckCalls++
        if ($script:deadlineCheckCalls -eq 2) {
            # Simulate the deadline expiring during confirmation without a real-time wait.
            $Timeout = [timespan]::Zero
        }
        & $deadlineImplementation -Timer $Timer -Timeout $Timeout
    }
}
if ($Mode -eq 'deadlineDuringAttemptLog') {
    $env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED = '0'
    $deadlineImplementation = ${function:Assert-SynchronizationDeadline}
    function Assert-SynchronizationDeadline {
        param($Timer, [timespan]$Timeout)
        if ($env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED -eq '1') {
            $Timeout = [timespan]::Zero
        }
        & $deadlineImplementation -Timer $Timer -Timeout $Timeout
    }

    $logImplementation = ${function:Log}
    function Log {
        param (
            [string]$Message,
            [System.ConsoleColor]$ForegroundColor = [System.ConsoleColor]::Gray
        )

        & $logImplementation -Message $Message -ForegroundColor $ForegroundColor
        if ($Message -like 'Attempting operation: Start WSUS synchronization*') {
            # Simulate the deadline expiring while the diagnostic entry is written.
            $env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED = '1'
        }
    }
}
if ($Mode -in @('deadline', 'deadlineNoSync')) {
    $env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED = '0'
    $deadlineImplementation = ${function:Assert-SynchronizationDeadline}
    function Assert-SynchronizationDeadline {
        param($Timer, [timespan]$Timeout)
        if ($env:WSUS_UPDATEMANAGER_TEST_DEADLINE_EXPIRED -eq '1') {
            $Timeout = [timespan]::Zero
        }
        & $deadlineImplementation -Timer $Timer -Timeout $Timeout
    }
}
if ($Mode -eq 'partialFailure') {
    function Invoke-WsusSynchronization {
        param($Subscription, [string]$WsusServer, [int]$Port, [switch]$UseSSL, [switch]$SkipStart)
        $script:currentStage = 'processing'
        $script:mutationAttempted = $true
        throw [System.UnauthorizedAccessException]::new('Simulated permission failure after a mutation attempt')
    }
}
if ($Mode -in @('repeatDecline', 'repeatApprove')) {
    $first = @(Invoke-WSUSUpdateManager)
    if ($first.Count -ne 1 -or $first[0] -ne 0) { exit 97 }
}
$result = @(Invoke-WSUSUpdateManager)
if ($result.Count -ne 1 -or $result[0] -isnot [int]) {
    [Console]::Error.WriteLine(('Unexpected success stream: count={0}; values={1}' -f $result.Count, ($result -join ',')))
    exit 98
}
exit $result[0]
'@ | Set-Content -LiteralPath $wrapperPath -Encoding ASCII
                if ($CheckEmptyLanguages) {
                    $mode = 'emptyLanguages'
                }
                elseif ($CheckTimeout) {
                    $mode = 'timeout'
                }
                elseif ($CheckSimulatedDeadline -and $NoSyncForDeadline) {
                    $mode = 'deadlineNoSync'
                }
                elseif ($CheckSimulatedDeadline) {
                    $mode = 'deadline'
                }
                elseif ($CheckWhatIfOutput) {
                    $mode = 'whatIfOutput'
                }
                elseif ($CheckAuthorizationDeadline) {
                    $mode = 'authorizationDeadline'
                }
                elseif ($CheckDeadlineDuringAttemptLog) {
                    $mode = 'deadlineDuringAttemptLog'
                }
                elseif ($CheckConfirmPreference) {
                    $mode = 'confirmPreference'
                }
                elseif ($CheckPartialFailure) {
                    $mode = 'partialFailure'
                }
                elseif ($CheckRepeat) {
                    $mode = if ($Scenario -eq 'opRerunApprove') { 'repeatApprove' } else { 'repeatDecline' }
                }
                else {
                    $mode = 'shape'
                }
                $launchPath = $wrapperPath
                $launchArguments = @($script:fixtureScript, $mode)
            }

            $processArguments = @('-NoLogo', '-NoProfile', '-File', $launchPath) + $launchArguments
            $quotedArguments = foreach ($argument in $processArguments) {
                $quotedArgument = [regex]::Replace([string]$argument, '(\\*)"', '$1$1\"')
                $quotedArgument = [regex]::Replace($quotedArgument, '(\\+)$', '$1$1')
                '"{0}"' -f $quotedArgument
            }

            $startInfo = New-Object System.Diagnostics.ProcessStartInfo
            $startInfo.FileName = $PowerShellPath
            $startInfo.Arguments = $quotedArguments -join ' '
            $startInfo.UseShellExecute = $false
            $startInfo.CreateNoWindow = $true
            $startInfo.RedirectStandardInput = $true
            $startInfo.RedirectStandardOutput = $true
            $startInfo.RedirectStandardError = $true

            $childProcess = New-Object System.Diagnostics.Process
            $childProcess.StartInfo = $startInfo
            $processStarted = $false
            try {
                $processStarted = $childProcess.Start()
                if (-not $processStarted) {
                    throw ('Could not start PowerShell process "{0}".' -f $PowerShellPath)
                }

                $standardOutputTask = $childProcess.StandardOutput.ReadToEndAsync()
                $standardErrorTask = $childProcess.StandardError.ReadToEndAsync()

                foreach ($response in $Responses) {
                    $childProcess.StandardInput.WriteLine($response)
                }
                $childProcess.StandardInput.Close()

                $processTimeoutSeconds = 15
                if (-not $childProcess.WaitForExit($processTimeoutSeconds * 1000)) {
                    $childProcessId = $childProcess.Id
                    Stop-Process -Id $childProcessId -Force -ErrorAction SilentlyContinue
                    if (-not $childProcess.WaitForExit(5000)) {
                        throw ('PowerShell subprocess {0} did not exit after termination.' -f $childProcessId)
                    }

                    $standardOutput = $standardOutputTask.Result
                    $standardError = $standardErrorTask.Result
                    throw ('PowerShell subprocess {0} exceeded its {1}-second test timeout. Output: {2}{3}' -f
                        $childProcessId, $processTimeoutSeconds, $standardOutput, $standardError)
                }

                $standardOutput = $standardOutputTask.Result
                $standardError = $standardErrorTask.Result
                $processExitCode = $childProcess.ExitCode
            }
            finally {
                if ($processStarted) {
                    if (-not $childProcess.HasExited) {
                        Stop-Process -Id $childProcess.Id -Force -ErrorAction SilentlyContinue
                        $null = $childProcess.WaitForExit(5000)
                    }
                    $childProcess.Dispose()
                }
            }

            [System.IO.File]::WriteAllText($stderrPath, $standardError)
            $stderr = $standardError
            $output = $standardOutput -split '\r?\n'
            return [pscustomobject]@{
                ExitCode = $processExitCode
                Output = ((@($output | ForEach-Object { $_.ToString() }) -join "`n") + "`n" + $stderr)
                StandardError = $stderr
                Operations = @(Get-Content -LiteralPath $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS -ErrorAction SilentlyContinue)
                LogFiles = @(Get-ChildItem -LiteralPath $logsPath -File -ErrorAction SilentlyContinue)
            }
        }
        finally {
            $env:PSModulePath = $previousModulePath
            $env:WSUS_UPDATEMANAGER_TEST_SCENARIO = $previousScenario
            $env:WSUS_UPDATEMANAGER_TEST_LOG_FOLDER = $previousLogFolder
            $env:WSUS_UPDATEMANAGER_TEST_OPERATIONS = $previousOperations
            $ErrorActionPreference = $previousErrorActionPreference
        }
    }

    . $scriptPath
}

AfterAll {
    if (Test-Path -LiteralPath $script:fixtureRoot) {
        Remove-Item -LiteralPath $script:fixtureRoot -Recurse -Force
    }
}

Describe 'WSUS-UpdateManager update deletion safety' {
    It 'parses without errors' {
        $scriptAst | Should -Not -BeNullOrEmpty
        $parseErrors | Should -BeNullOrEmpty
    }

    It 'does not use a Requires directive that prevents unsupported-runtime diagnostics' {
        $requiresDirectives = $tokens | Where-Object {
            $_.Kind -eq [System.Management.Automation.Language.TokenKind]::Comment -and
            $_.Text -match '(?i)^#requires\b'
        }

        $requiresDirectives | Should -BeNullOrEmpty
    }

    It 'does not invoke the WSUS permanent update deletion API in any run mode' {
        $deleteCalls = $scriptAst.FindAll({
            param($node)

            $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                $node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and
                $node.Member.Value -ieq 'DeleteUpdate'
        }, $true)

        $deleteCalls | Should -BeNullOrEmpty
    }

}

Describe 'WSUS-UpdateManager prerequisite validation and diagnostics' {
    It 'reports the correct code for each unsupported runtime prerequisite' -TestCases @(
        @{ Runtime = @{ IsWindows = $false; Edition = 'Desktop'; Version = [version]'5.1'; Is64Bit = $true }; ExpectedCode = 10 },
        @{ Runtime = @{ IsWindows = $true; Edition = 'Core'; Version = [version]'7.0'; Is64Bit = $true }; ExpectedCode = 11 },
        @{ Runtime = @{ IsWindows = $true; Edition = 'Desktop'; Version = [version]'5.0'; Is64Bit = $true }; ExpectedCode = 12 },
        @{ Runtime = @{ IsWindows = $true; Edition = 'Desktop'; Version = [version]'5.1'; Is64Bit = $false }; ExpectedCode = 13 }
    ) {
        param($Runtime, $ExpectedCode)

        (Test-RuntimePrerequisites -Runtime $Runtime).ExitCode | Should -Be $ExpectedCode
    }

    Describe 'WSUS-UpdateManager parameter policy' {
        It 'accepts architecture <Architecture>' -TestCases @(
            @{ Architecture = 'X64' },
            @{ Architecture = 'X86' },
            @{ Architecture = 'ARM64' },
            @{ Architecture = 'IA64' }
        ) {
            param($Architecture)

            $policy = Get-EffectivePolicy -Categories @($Architecture) -Languages @('en-us')
            $policy.Categories | Should -Contain $Architecture
        }

        It 'normalizes and deduplicates multiple independent architecture and release permissions' {
            $policy = Get-EffectivePolicy -Categories @(' x64 ', 'X86', 'x64', 'pReView', 'BETA', 'beta') `
                -Languages @(' EN-US ', 'en-us', 'En-GB')

            ($policy.Categories -join ',') | Should -Be 'X64,X86,Preview,Beta'
            ($policy.Languages -join ',') | Should -Be 'en-us,en-gb'
            $policy.Categories | Should -Not -Contain 'ARM64'
            $policy.Categories | Should -Not -Contain 'IA64'
        }

        It 'rejects invalid category input <Case>' -TestCases @(
            @{ Case = 'missing'; Categories = @() },
            @{ Case = 'empty item'; Categories = @('X64', '') },
            @{ Case = 'whitespace item'; Categories = @('X64', '   ') },
            @{ Case = 'unsupported item'; Categories = @('X64', 'MIPS') },
            @{ Case = 'preview only'; Categories = @('Preview') },
            @{ Case = 'beta only'; Categories = @('Beta') },
            @{ Case = 'both release types without architecture'; Categories = @('Preview', 'Beta') }
        ) {
            param($Case, $Categories)

            { Get-EffectivePolicy -Categories $Categories -Languages @('en-us') } | Should -Throw
        }

        It 'allows an explicitly empty language list and rejects an empty item' {
            $policy = Get-EffectivePolicy -Categories @('X64') -Languages @()
            $policy.Languages.Count | Should -Be 0
            { Get-EffectivePolicy -Categories @('X64') -Languages @('en-us', ' ') } | Should -Throw
        }

        It 'rejects invalid language code <Language>' -TestCases @(
            @{ Language = 'en_US' },
            @{ Language = 'xx-zz' },
            @{ Language = 'en-gb-extra' },
            @{ Language = 'all' }
        ) {
            param($Language)

            { Get-EffectivePolicy -Categories @('X64') -Languages @($Language) } |
                Should -Throw '*Unsupported AllowedLanguages value*'
        }

        It 'rejects upgrade authorization without auto-approval' {
            { Get-EffectivePolicy -Categories @('X64') -Languages @() -Upgrades } | Should -Throw '*requires AutoApprove*'
        }

        It 'fails a no-argument invocation noninteractively before WSUS calls' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -Arguments @()

            $result.ExitCode | Should -Be 20
            $result.Output | Should -Match 'must include at least one architecture'
            $result.Output | Should -Not -Match 'Supply values for the following parameters'
            $result.Operations.Count | Should -Be 0
        }

        It 'reports code 20 for invalid category <Category> before synchronization' -TestCases @(
            @{ Category = 'Preview' },
            @{ Category = 'Beta' },
            @{ Category = 'MIPS' }
        ) {
            param($Category)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', $Category)

            $result.ExitCode | Should -Be 20
            $result.Operations.Count | Should -Be 0
        }

        It 'reports code 20 for an invalid language before synchronization' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-AllowedLanguages', 'xx-zz')

            $result.ExitCode | Should -Be 20
            $result.Output | Should -Match 'Unsupported AllowedLanguages value'
            $result.Operations.Count | Should -Be 0
        }

        It 'rejects incompatible upgrade options before WSUS calls' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-IncludeUpgrades')

            $result.ExitCode | Should -Be 20
            $result.Output | Should -Match 'IncludeUpgrades requires AutoApprove'
            $result.Operations.Count | Should -Be 0
        }

        It 'accepts port boundary <Port>' -TestCases @(
            @{ Port = '1' },
            @{ Port = '65535' }
        ) {
            param($Port)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-Port', $Port, '-NoSync')

            $result.ExitCode | Should -Be 0
            $result.Output | Should -Match ('port={0};' -f $Port)
        }

        It 'rejects ports above the valid range before WSUS calls' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-Port', '65536')

            $result.ExitCode | Should -Be 20
            $result.Operations.Count | Should -Be 0
        }

        It 'rejects obsolete or unsupported parameter <Parameter> through native parameter binding' -TestCases @(
            @{ Parameter = '-DryRun' },
            @{ Parameter = '-DeclineOnly' },
            @{ Parameter = '-ReevaluateDeclined' },
            @{ Parameter = '-UnknownOption' }
        ) {
            param($Parameter)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', $Parameter)

            $result.ExitCode | Should -Be 1
            $result.Output | Should -Match ('parameter cannot be found that matches parameter name ''{0}''' -f $Parameter.TrimStart('-'))
            $result.Operations.Count | Should -Be 0
            $result.LogFiles.Count | Should -Be 0
        }

        It 'rejects a non-numeric port through native parameter binding before diagnostics initialize' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-Port', 'not-a-port')

            $result.ExitCode | Should -Be 1
            $result.Output | Should -Match 'ParameterArgumentTransformationError'
            $result.Output | Should -Match 'Port'
            $result.Operations.Count | Should -Be 0
            $result.LogFiles.Count | Should -Be 0
        }

        It 'uses native abbreviation rules for common and public parameters' {
            $whatIfResult = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatI')

            $whatIfResult.ExitCode | Should -Be 0
            $whatIfResult.Operations | Should -Not -Contain 'start'
            $whatIfResult.Output | Should -Match 'Skipped operation \(WhatIf\)'

            $serverAbbreviationResult = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-W', 'wsus.invalid', '-NoSync')

            $serverAbbreviationResult.ExitCode | Should -Be 0
            $serverAbbreviationResult.Output | Should -Match 'server=wsus.invalid'
        }

        It 'logs normalized effective configuration and defaults' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'x64', '-AllowedLanguages', 'EN-US', '-NoSync')

            $result.ExitCode | Should -Be 0
            $result.Output | Should -Match 'categories=X64; languages=en-us'
            $result.Output | Should -Match 'synchronization=False; policy declination=enabled; auto-approval=False; upgrades=False'
            Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'categories=X64; languages=en-us'
        }

        It 'logs the default languages and explicitly empty language policy distinctly' {
            $default = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot
            $default.Output | Should -Match 'languages=en-us, en-gb'

            $unrestricted = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckEmptyLanguages
            $unrestricted.ExitCode | Should -Be 0
            $unrestricted.Output | Should -Match 'languages=all languages'
        }

        It 'rejects <Option> without an approval group before synchronization' -TestCases @(
            @{ Option = '-AutoApprove'; Options = @('-AutoApprove') },
            @{ Option = '-AutoApprove -IncludeUpgrades'; Options = @('-AutoApprove', '-IncludeUpgrades') }
        ) {
            param($Option, $Options)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments (@('-AllowedCategories', 'X64') + $Options)

            $result.ExitCode | Should -Be 20
            $result.Output | Should -Match 'requires a nonempty ApprovalGroup'
            $result.Operations.Count | Should -Be 0
        }
    }

    Describe 'WSUS-UpdateManager synchronization workflow' {
        It 'starts synchronization by default and checks a new successful result before processing' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Contain 'start'
            $result.Operations | Should -Contain 'GetUpdates'
            $result.Output | Should -Match 'Proposed operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Authorized operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Attempting operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Synchronization completed successfully'
            $result.Output | Should -Not -Match 'Are you sure'
            $result.Output | Should -Match 'policy declination=enabled'
            ($result.Operations -join ',') | Should -Be 'subscription,configuration,status,history,status,start,status,history,subscription,selectedCategories,selectedClassifications,GetUpdates'
        }

        It 'supports native WhatIf, reports the existing-catalogue limitation, and never starts synchronization' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf')

            $result.ExitCode | Should -Be 0
            $result.Output | Should -Match 'What if: Performing the operation'
            $result.Output | Should -Match 'Skipped operation \(WhatIf\)'
            $result.Output | Should -Match 'current WSUS catalogue'
            $result.Output | Should -Match 'Policy simulation uses the current WSUS catalogue'
            $result.Output | Should -Not -Match 'Synchronization completed successfully'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
            $result.Operations | Should -Contain 'GetUpdates'

            $log = Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw
            $log | Should -Match 'Proposed operation: Start WSUS synchronization'
            $log | Should -Match 'Skipped operation \(WhatIf\)'
            $log | Should -Not -Match 'Attempting operation: Start WSUS synchronization'
        }

        It 'continues local diagnostic logging and retention under WhatIf' {
            $logsPath = Join-Path $script:fixtureRoot 'logs'
            $null = New-Item -ItemType Directory -Path $logsPath -Force
            $expiredLogPath = Join-Path $logsPath (
                'wsus-updatemanager_20200101_000000_000_{0}.log' -f [guid]::Empty.ToString('N')
            )
            [System.IO.File]::WriteAllText($expiredLogPath, 'expired')
            [System.IO.File]::SetLastWriteTimeUtc($expiredLogPath, [DateTime]::UtcNow.AddDays(-31))

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -KeepLogs `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf', '-NoSync')

            $result.ExitCode | Should -Be 0
            (Test-Path -LiteralPath $expiredLogPath) | Should -BeFalse
            @($result.LogFiles | Where-Object { $_.Length -gt 0 }).Count | Should -BeGreaterThan 0
            $result.Output | Should -Not -Match 'What if: Performing the operation'
        }

        It 'does not request synchronization when WhatIf is combined with NoSync' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf', '-NoSync')

            $result.ExitCode | Should -Be 0
            $result.Output | Should -Match 'Skipped operation \(NoSync\)'
            $result.Output | Should -Not -Match 'What if: Performing the operation'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'history'
        }

        It 'does not prompt for a synchronization that NoSync did not request' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-Confirm')

            $result.ExitCode | Should -Be 0
            $result.Output | Should -Match 'Skipped operation \(NoSync\)'
            $result.Output | Should -Not -Match 'Are you sure'
            $result.Output | Should -Not -Match 'What if: Performing the operation'
            $result.Operations | Should -Not -Contain 'start'
        }

        It 'does not start or stop an already-running synchronization under WhatIf' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'alreadyRunning' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf')

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Not -Contain 'start'
            $result.Output | Should -Match 'Synchronization is already Running; waiting without starting another'
            $result.Output | Should -Match 'Observed synchronization completed successfully'
            $result.Output | Should -Not -Match 'Skipped operation \(WhatIf\)'
        }

        It 'starts synchronization after native confirmation is accepted' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Responses @('Y') `
                -Arguments @('-AllowedCategories', 'X64', '-Confirm')

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Contain 'start'
            $result.Output | Should -Match 'Authorized operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Synchronization completed successfully'
        }

        It 'logs a declined native confirmation as skipped and never waits for a sync that was not started' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Responses @('N') `
                -Arguments @('-AllowedCategories', 'X64', '-Confirm')

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
            $result.Output | Should -Match 'Skipped operation \(confirmation declined\)'
            $result.Output | Should -Not -Match 'Attempting operation: Start WSUS synchronization'
            $result.Output | Should -Not -Match 'Synchronization completed successfully'
        }

        It 'honors a lower ConfirmPreference without requiring the Confirm switch' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -CheckConfirmPreference -Responses @('Y')

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Contain 'start'
            $result.Output | Should -Match 'Authorized operation: Start WSUS synchronization'
            $result.Output | Should -Not -Match 'Unexpected success stream'
        }

        It 'keeps native WhatIf messages out of the function integer return value' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckWhatIfOutput

            $result.ExitCode | Should -Be 0
            $result.Output | Should -Not -Match 'Unexpected success stream'
            $result.Operations | Should -Not -Contain 'start'
        }

        It 'enforces the synchronization deadline if it expires during confirmation' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -CheckAuthorizationDeadline -Responses @('Y')

            $result.ExitCode | Should -Be 41
            $result.Output | Should -Match 'Synchronization did not complete within two hours'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
        }

        It 'rechecks the deadline after attempt logging and before the synchronization write' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -CheckDeadlineDuringAttemptLog

            $result.ExitCode | Should -Be 41 -Because $result.Output
            $result.Output | Should -Match 'Attempting operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Synchronization did not complete within two hours'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
            $result.Output | Should -Not -Match 'Synchronization completed successfully'
        }

        It 'polls running and stopping states before accepting the result' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'syncPoll' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 0
            @($result.Operations | Where-Object { $_ -eq 'sleep' }).Count | Should -Be 2
            $result.Output | Should -Match 'Synchronization completed successfully'
        }

        It 'waits for an existing synchronization without starting another when NoSync is <Skip>' -TestCases @(
            @{ Skip = $false; Arguments = @('-AllowedCategories', 'X64') },
            @{ Skip = $true; Arguments = @('-AllowedCategories', 'X64', '-NoSync') }
        ) {
            param($Skip, $Arguments)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'alreadyRunning' -ModulePath $script:fixtureModuleRoot -Arguments $Arguments

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Not -Contain 'start'
            $result.Output | Should -Match 'already Running'
            $result.Output | Should -Match 'Observed synchronization completed successfully'
            if ($Skip) {
                $result.Output | Should -Match 'Skipped operation \(NoSync\)'
            }
        }

        It 'does not start a sync that begins while native confirmation is pending' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'raceDuringAuthorization' -ModulePath $script:fixtureModuleRoot `
                -Responses @('Y') `
                -Arguments @('-AllowedCategories', 'X64', '-Confirm')

            $result.ExitCode | Should -Be 0
            $result.Operations | Should -Not -Contain 'start'
            $result.Output | Should -Match 'Synchronization became Running before the authorized start'
            $result.Output | Should -Match 'Synchronization is now Running'
            $result.Output | Should -Match 'Observed synchronization completed successfully'
        }

        It 'returns code 40 for <Scenario> and never processes updates' -TestCases @(
            @{ Scenario = 'syncFailed'; Expected = 'Failed' },
            @{ Scenario = 'syncCanceled'; Expected = 'Canceled' },
            @{ Scenario = 'alreadyStopping'; Expected = 'Canceled' },
            @{ Scenario = 'syncUnknown'; Expected = 'Unknown' }
        ) {
            param($Scenario, $Expected)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 40
            $result.Output | Should -Match ('result {0}' -f $Expected)
            $result.Output | Should -Match 'Test synchronization detail'
            $result.Output | Should -Match 'Failed synchronization operation'
            $result.Operations | Should -Not -Contain 'GetUpdates'
            $result.Operations | Should -Not -Contain 'selectedCategories'
        }

        It 'returns code 41 on timeout without update processing' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckTimeout

            $result.ExitCode | Should -Be 41
            $result.Output | Should -Match 'Synchronization did not complete'
            $result.Operations | Should -Not -Contain 'GetUpdates'
        }

        It 'returns code 41 when <Scenario> finishes after the deadline' -TestCases @(
            @{ Scenario = 'deadlineInitialStatus'; NoSync = $true; StatusCalls = 1; HistoryCalls = 0; Starts = 0 },
            @{ Scenario = 'deadlineBaselineHistory'; NoSync = $false; StatusCalls = 1; HistoryCalls = 1; Starts = 0 },
            @{ Scenario = 'deadlineStartStatus'; NoSync = $false; StatusCalls = 2; HistoryCalls = 1; Starts = 0 },
            @{ Scenario = 'deadlineStartCall'; NoSync = $false; StatusCalls = 2; HistoryCalls = 1; Starts = 1 },
            @{ Scenario = 'deadlinePollStatus'; NoSync = $false; StatusCalls = 3; HistoryCalls = 1; Starts = 1 },
            @{ Scenario = 'deadlineResultHistory'; NoSync = $false; StatusCalls = 3; HistoryCalls = 2; Starts = 1 }
        ) {
            param($Scenario, $NoSync, $StatusCalls, $HistoryCalls, $Starts)

            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -CheckSimulatedDeadline -NoSyncForDeadline:$NoSync

            $result.ExitCode | Should -Be 41
            $result.Output | Should -Not -Match 'Synchronization completed successfully'
            $result.Operations | Should -Not -Contain 'GetUpdates'
            @($result.Operations | Where-Object { $_ -eq 'status' }).Count | Should -Be $StatusCalls
            @($result.Operations | Where-Object { $_ -eq 'history' }).Count | Should -Be $HistoryCalls
            @($result.Operations | Where-Object { $_ -eq 'start' }).Count | Should -Be $Starts
        }

        It 'fails safely when an existing stopped sync has only ambiguous canceled history' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'staleCanceled' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync')

            $result.ExitCode | Should -Be 40
            $result.Output | Should -Match 'Could not verify the observed synchronization'
            $result.Output | Should -Match 'history result is Canceled'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'GetUpdates'
        }

        It 'preserves a synchronization start exception and never processes updates' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'startFailure' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 40
            $result.Output | Should -Match 'Test synchronization start failure'
            $result.Operations | Should -Not -Contain 'GetUpdates'
        }

        It 'accepts a completed active history record whose identity remains the same' {
            $subscription = New-Object PSObject
            $subscription | Add-Member NoteProperty HistoryCalls 0
            $subscription | Add-Member NoteProperty StatusCalls 0
            $subscription | Add-Member ScriptMethod GetSynchronizationStatus {
                $this.StatusCalls++
                if ($this.StatusCalls -eq 1) { return 'Running' }
                return 'NotProcessing'
            }
            $subscription | Add-Member ScriptMethod GetLastSynchronizationInfo {
                $this.HistoryCalls++
                $result = if ($this.HistoryCalls -eq 1) { 'Unknown' } else { 'Succeeded' }
                [pscustomobject]@{ Id = '11111111-1111-1111-1111-111111111111'; Result = $result }
            }

            { Invoke-WsusSynchronization -Subscription $subscription -SkipStart } | Should -Not -Throw
        }

        It 'reports a canceled active synchronization even when its history ID is unchanged' {
            $subscription = New-Object PSObject
            $subscription | Add-Member NoteProperty HistoryCalls 0
            $subscription | Add-Member NoteProperty StatusCalls 0
            $subscription | Add-Member ScriptMethod GetSynchronizationStatus {
                $this.StatusCalls++
                if ($this.StatusCalls -eq 1) { return 'Stopping' }
                return 'NotProcessing'
            }
            $subscription | Add-Member ScriptMethod GetLastSynchronizationInfo {
                $this.HistoryCalls++
                $result = if ($this.HistoryCalls -eq 1) { 'Unknown' } else { 'Canceled' }
                [pscustomobject]@{
                    Id = '11111111-1111-1111-1111-111111111111'
                    Result = $result
                    Error = 'Stopped'
                    ErrorText = 'Stopped by administrator'
                }
            }

            { Invoke-WsusSynchronization -Subscription $subscription -SkipStart } | Should -Throw '*result Canceled*Stopped by administrator*'
        }

        It 'does not accept an unchanged prior successful history record' {
            $subscription = New-Object PSObject
            $subscription | Add-Member ScriptMethod GetSynchronizationStatus { 'NotProcessing' }
            $subscription | Add-Member ScriptMethod StartSynchronization { }
            $subscription | Add-Member ScriptMethod GetLastSynchronizationInfo {
                [pscustomobject]@{ Id = '11111111-1111-1111-1111-111111111111'; Result = 'Succeeded' }
            }
            Mock Start-Sleep {
                param([int]$Milliseconds)
                $script:observedPollMilliseconds = $Milliseconds
                throw 'still waiting for a fresh result'
            }

            { Invoke-WsusSynchronization -Subscription $subscription } | Should -Throw '*still waiting for a fresh result*'
            $script:observedPollMilliseconds | Should -Be 10000

            { Invoke-WsusSynchronization -Subscription $subscription -Timeout ([timespan]::FromSeconds(5)) } |
                Should -Throw '*still waiting for a fresh result*'
            ($script:observedPollMilliseconds -le 5000) | Should -BeTrue
        }

    }

    It 'rejects PowerShell 7 with an actionable diagnostic and exit code 11' {
        $script:powerShell7Path | Should -Not -BeNullOrEmpty
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:powerShell7Path `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot

        $result.ExitCode | Should -Be 11
        $result.Output | Should -Match 'Windows PowerShell Desktop edition'
        $result.Output | Should -Match 'will not relaunch itself'
        $result.LogFiles.Count | Should -Be 1
        $result.LogFiles[0].Length | Should -BeGreaterThan 0
    }

    It 'returns code 14 and remediation when the WSUS module is missing' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot

        $result.ExitCode | Should -Be 14
        $result.Output | Should -Match 'UpdateServices PowerShell module is not installed'
        $result.LogFiles[0].Length | Should -BeGreaterThan 0
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Install the WSUS Administration Console'
    }

    It 'returns code 15 and preserves module import details' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'importFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 15
        $result.Output | Should -Match 'Test module import failure'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Exception details'
    }

    It 'returns code 30 and preserves failed connection details' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'connectionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 30
        $result.Output | Should -Match 'Test WSUS endpoint unavailable'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Test WSUS endpoint unavailable'
    }

    It 'returns code 31 for a verifiable WSUS permission failure' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'permissionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 31
        $result.Output | Should -Match 'Test WSUS access denied'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'no write was used as a permission test'
    }

    It 'returns code 31 when a read-only WSUS permission check is denied' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'readPermissionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 31
        $result.Output | Should -Match 'Test WSUS subscription-read permission denied'
    }

    It 'returns code 30 when a read-only WSUS connectivity check fails' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'readConnectionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 30
        $result.Output | Should -Match 'Test WSUS subscription-read connection failure'
    }

    It 'returns code 40 when synchronization fails' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'syncFailure' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530', '-AllowedCategories', 'X64')

        $result.ExitCode | Should -Be 40
        $result.Output | Should -Match 'Test synchronization status failure'
        $result.Operations | Should -Not -Contain 'GetUpdates'
    }

    It 'processes an empty catalogue successfully after reading subscription selections' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'Read subscription selections: 0 product categories and 0 classifications'
        $result.Output | Should -Match 'Summary: evaluated=0'
        $result.Operations | Should -Contain 'GetUpdates'
        $result.Operations | Should -Not -Contain 'start'
        $result.Operations | Should -Not -Contain 'history'
    }

    It 'reports subscription metadata problem <Scenario> without processing updates' -TestCases @(
        @{ Scenario = 'categoryReadFailure'; Code = 50; Message = 'Test selected category read failure' },
        @{ Scenario = 'classificationPermissionFailure'; Code = 31; Message = 'Test classification access denied' },
        @{ Scenario = 'nullSelections'; Code = 50; Message = 'did not return both subscription selection collections' }
    ) {
        param($Scenario, $Code, $Message)

        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario $Scenario -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be $Code
        $result.Output | Should -Match $Message
        $result.Output | Should -Not -Match 'Read subscription selections:'
        $result.Operations | Should -Not -Contain 'GetUpdates'
        $result.Operations | Should -Not -Contain 'start'
    }

    It 'returns exactly one integer even when synchronization returns an object' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckOutputShape

        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'Proposed operation: Start WSUS synchronization'
        $result.Output | Should -Not -Match 'Unexpected success stream'
    }

    Describe 'Subscription and category policy findings' {
        BeforeAll {
            if (-not ('Microsoft.UpdateServices.Administration.PublicationState' -as [type])) {
                Add-Type -TypeDefinition @'
namespace Microsoft.UpdateServices.Administration {
    public enum PublicationState {
        Expired,
        Published
    }
}
'@
            }

            if (-not ('Microsoft.UpdateServices.Administration.WsusObjectNotFoundException' -as [type])) {
                Add-Type -TypeDefinition @'
namespace Microsoft.UpdateServices.Administration {
    public class WsusObjectNotFoundException : System.Exception {
        public WsusObjectNotFoundException(string message) : base(message) { }
    }
}
'@
            }

            if (-not ('Microsoft.UpdateServices.Administration.UpdateLanguage' -as [type])) {
                Add-Type -TypeDefinition @'
namespace Microsoft.UpdateServices.Administration {
    public static class UpdateLanguage {
        public const string All = "all";
    }
}
'@
            }

            function New-TestCategory {
                param([guid]$Id, [string]$Type = 'Product', $Parent)
                $category = [pscustomobject]@{ Id = $Id; Type = $Type; Parent = $Parent }
                $category | Add-Member ScriptMethod GetParentUpdateCategory { return $this.Parent }
                return $category
            }

            function New-TestSelection {
                param([object[]]$Categories = @(), [object[]]$Classifications = @())
                $subscription = [pscustomobject]@{ Categories = $Categories; Classifications = $Classifications }
                $subscription | Add-Member ScriptMethod GetUpdateCategories { return ,$this.Categories }
                $subscription | Add-Member ScriptMethod GetUpdateClassifications { return ,$this.Classifications }
                $server = [pscustomobject]@{ Subscription = $subscription }
                $server | Add-Member ScriptMethod GetSubscription { return $this.Subscription }
                return Get-WsusSubscriptionSelection -Wsus $server
            }

            function New-TestUpdate {
                param(
                    $Classification,
                    [object[]]$Products = @(),
                    $Infrastructure = $false,
                    [string]$Title = 'Ordinary update',
                    [string]$LegacyName = '',
                    $Children = @(),
                    [object[]]$SupportedLanguages = @('en-us'),
                    $PublicationState = 'Published',
                    $Superseded = $false,
                    $Declined = $false
                )
                if ($PublicationState -is [string]) {
                    $publicationStateType = 'Microsoft.UpdateServices.Administration.PublicationState' -as [type]
                    $PublicationState = [System.Enum]::Parse($publicationStateType, $PublicationState)
                }
                $update = [pscustomobject]@{
                    Classification = $Classification
                    Products = $Products
                    IsWsusInfrastructureUpdate = $Infrastructure
                    PublicationState = $PublicationState
                    IsSuperseded = $Superseded
                    IsDeclined = $Declined
                    Title = $Title
                    LegacyName = $LegacyName
                    Children = $Children
                    SupportedLanguages = $null
                    LanguageFailure = $null
                    LanguageCalls = 0
                    BundleCalls = 0
                }
                if ($null -ne $SupportedLanguages) {
                    $languageCollection = New-Object System.Collections.Specialized.StringCollection
                    foreach ($language in $SupportedLanguages) {
                        $null = $languageCollection.Add([string]$language)
                    }
                    $update.SupportedLanguages = $languageCollection
                }
                $update | Add-Member ScriptMethod GetUpdateClassification { return $this.Classification }
                $update | Add-Member ScriptMethod GetUpdateCategories { return ,$this.Products }
                $update | Add-Member ScriptMethod GetSupportedUpdateLanguages {
                    $this.LanguageCalls++
                    if ($null -ne $this.LanguageFailure) {
                        throw $this.LanguageFailure
                    }
                    return ,$this.SupportedLanguages
                }
                $update | Add-Member ScriptMethod GetRelatedUpdates {
                    param($Relationship)
                    if ($Relationship -ne 'UpdatesBundledByThisUpdate') {
                        throw 'Unexpected relationship'
                    }
                    $this.BundleCalls++
                    return ,$this.Children
                }
                return $update
            }

            $company = New-TestCategory -Id '50000000-0000-0000-0000-000000000001' -Type Company
            $family = New-TestCategory -Id '50000000-0000-0000-0000-000000000002' -Type ProductFamily -Parent $company
            $otherFamily = New-TestCategory -Id '50000000-0000-0000-0000-000000000003' -Type ProductFamily -Parent $company
            $product = New-TestCategory -Id '50000000-0000-0000-0000-000000000004' -Parent $family
            $otherProduct = New-TestCategory -Id '50000000-0000-0000-0000-000000000005' -Parent $otherFamily
            $security = [pscustomobject]@{ Id = [guid]'50000000-0000-0000-0000-000000000007' }
            $otherClassification = [pscustomobject]@{ Id = [guid]'50000000-0000-0000-0000-000000000008' }
            $selection = New-TestSelection -Categories $product -Classifications $security
            $policy = Get-EffectivePolicy -Categories X64
        }

        It 'requires selected classification AND product (classification=<ClassSelected>, product=<ProductSelected>)' -TestCases @(
            @{ ClassSelected = $true; ProductSelected = $true; Expected = 'NoExclusion' },
            @{ ClassSelected = $false; ProductSelected = $true; Expected = 'Excluded' },
            @{ ClassSelected = $true; ProductSelected = $false; Expected = 'Excluded' },
            @{ ClassSelected = $false; ProductSelected = $false; Expected = 'Excluded' }
        ) {
            param($ClassSelected, $ProductSelected, $Expected)
            $classification = if ($ClassSelected) { $security } else { $otherClassification }
            $associated = if ($ProductSelected) { $product } else { $otherProduct }
            $update = New-TestUpdate -Classification $classification -Products $associated
            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status | Should -Be $Expected
        }

        It 'matches shared products and does not qualify historical unselected products' {
            $shared = New-TestUpdate -Classification $security -Products @($otherProduct, $product)
            $historical = New-TestUpdate -Classification $security -Products $otherProduct
            (Get-UpdatePolicyFinding -Update $shared -Selection $selection -Policy $policy).Status | Should -Be 'NoExclusion'
            (Get-UpdatePolicyFinding -Update $historical -Selection $selection -Policy $policy).Status | Should -Be 'Excluded'
        }

        It 'excludes an update when the subscription selection is empty' {
            $emptySelection = New-TestSelection
            $update = New-TestUpdate -Classification $security -Products $product
            (Get-UpdatePolicyFinding -Update $update -Selection $emptySelection -Policy $policy).Status | Should -Be 'Excluded'
        }

        It 'preserves a subscription mismatch when bundled children are <Case>' -TestCases @(
            @{ Case = 'present'; Children = @('child') },
            @{ Case = 'unavailable'; Children = $null }
        ) {
            param($Children)
            $update = New-TestUpdate -Classification $security -Products $otherProduct -Children $Children
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'No associated product is selected'
        }

        It 'matches selected family and company ancestors, but not a different family' {
            $familySelection = New-TestSelection -Categories $family -Classifications $security
            $companySelection = New-TestSelection -Categories $company -Classifications $security
            $update = New-TestUpdate -Classification $security -Products $product
            (Get-SubscriptionPolicyFinding -Update $update -Selection $familySelection).Status | Should -Be 'NoExclusion'
            (Get-SubscriptionPolicyFinding -Update $update -Selection $companySelection).Status | Should -Be 'NoExclusion'
            $update.Products = @($otherProduct)
            (Get-SubscriptionPolicyFinding -Update $update -Selection $familySelection).Status | Should -Be 'Excluded'
        }

        It 'stops ancestry reads when a product is directly selected' {
            $direct = New-TestCategory -Id $product.Id
            $direct | Add-Member ScriptMethod GetParentUpdateCategory { throw 'Unnecessary ancestry read' } -Force
            $mixedSelection = New-TestSelection -Categories @($direct, $company) -Classifications $security
            $update = New-TestUpdate -Classification $security -Products $direct
            (Get-SubscriptionPolicyFinding -Update $update -Selection $mixedSelection).Status | Should -Be 'NoExclusion'
        }

        It 'preserves missing classification, associations or required ancestry' {
            $familySelection = New-TestSelection -Categories $family -Classifications $security
            $orphan = New-TestCategory -Id $product.Id
            $updates = @(
                (New-TestUpdate -Classification $null -Products $product),
                (New-TestUpdate -Classification $security),
                (New-TestUpdate -Classification $otherClassification -Products $orphan)
            )
            foreach ($update in $updates) {
                (Get-UpdatePolicyFinding -Update $update -Selection $familySelection -Policy $policy).Status | Should -Be 'Review'
            }
        }

        It 'preserves a conflicting category type rather than matching its GUID' {
            $familySelection = New-TestSelection -Categories $family -Classifications $security
            $conflicting = New-TestCategory -Id $family.Id -Type Product
            $update = New-TestUpdate -Classification $security -Products $conflicting
            (Get-SubscriptionPolicyFinding -Update $update -Selection $familySelection).Status | Should -Be 'Review'
        }

        It 'rejects malformed selected identities instead of silently ignoring them' {
            $invalid = New-TestCategory -Id ([guid]::Empty)
            { New-TestSelection -Categories $invalid -Classifications $security } | Should -Throw '*invalid selected product category*'
        }

        It 'preserves infrastructure status <Case>' -TestCases @(
            @{ Case = 'infrastructure'; Value = $true },
            @{ Case = 'unknown'; Value = $null },
            @{ Case = 'invalid'; Value = 'False' }
        ) {
            param($Value)
            $update = New-TestUpdate -Classification $otherClassification -Products $product -Infrastructure $Value
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'infrastructure'
        }

        It 'preserves a missing WSUS object and propagates transport failures' {
            $update = New-TestUpdate -Classification $security -Products $product
            $update | Add-Member NoteProperty Failure ([Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture missing'))
            $update | Add-Member ScriptMethod GetUpdateClassification { throw $this.Failure } -Force
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'Fixture missing'
            $update.Failure = [System.Net.WebException]::new('Fixture connection failed')
            { Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy } | Should -Throw '*Fixture connection failed*'
        }

        It 'preserves a missing bundled update and propagates permission failures' {
            $update = New-TestUpdate -Classification $otherClassification -Products $product -Title 'Update (Beta)'
            $update | Add-Member NoteProperty Failure ([Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture bundle missing'))
            $update | Add-Member ScriptMethod GetRelatedUpdates { param($Relationship) throw $this.Failure } -Force
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'Fixture bundle missing'
            ($finding.Reasons -join ' ') | Should -Match 'Classification is not selected'
            $update.Failure = [UnauthorizedAccessException]::new('Fixture access denied')
            { Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy } | Should -Throw '*Fixture access denied*'
        }

        It 'protects lifecycle states from subscription and category exclusions: <Case>' -TestCases @(
            @{ Case = 'expired'; PublicationState = 'Expired'; Superseded = $false; Declined = $false; Infrastructure = $false; Reason = 'expired' },
            @{ Case = 'superseded'; PublicationState = 'Published'; Superseded = $true; Declined = $false; Infrastructure = $false; Reason = 'superseded' },
            @{ Case = 'already declined'; PublicationState = 'Published'; Superseded = $false; Declined = $true; Infrastructure = $false; Reason = 'already declined' },
            @{ Case = 'WSUS infrastructure'; PublicationState = 'Published'; Superseded = $false; Declined = $false; Infrastructure = $true; Reason = 'infrastructure' }
        ) {
            param($Case, $PublicationState, $Superseded, $Declined, $Infrastructure, $Reason)
            $update = New-TestUpdate -Classification $otherClassification -Products $otherProduct `
                -Title 'Security Update for Windows 11 for x86-based Systems (KB1234567)' `
                -PublicationState $PublicationState -Superseded $Superseded `
                -Declined $Declined -Infrastructure $Infrastructure

            $subscriptionFinding = Get-SubscriptionPolicyFinding -Update $update -Selection $selection
            $subscriptionFinding.Status | Should -Be 'Excluded'
            (Get-CategoryPolicyFinding -Update $update -Policy $policy).Status | Should -Be 'Excluded'

            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match $Reason
        }

        It 'allows active published updates to continue through ordinary policy evaluation' {
            $active = New-TestUpdate -Classification $security -Products $product
            (Get-UpdatePolicyFinding -Update $active -Selection $selection -Policy $policy).Status |
                Should -Be 'NoExclusion'

            $excluded = New-TestUpdate -Classification $otherClassification -Products $otherProduct `
                -Title 'Security Update for Windows 11 for x86-based Systems (KB1234567)'
            (Get-UpdatePolicyFinding -Update $excluded -Selection $selection -Policy $policy).Status |
                Should -Be 'Excluded'
        }

        It 'preserves missing or inconsistent lifecycle metadata: <Case>' -TestCases @(
            @{ Case = 'missing publication state'; Property = 'PublicationState'; Remove = $true; Value = $null },
            @{ Case = 'null publication state'; Property = 'PublicationState'; Remove = $false; Value = $null },
            @{ Case = 'wrong publication state type'; Property = 'PublicationState'; Remove = $false; Value = 'Published' },
            @{ Case = 'unknown publication state'; Property = 'PublicationState'; Remove = $false; Value = 42 },
            @{ Case = 'missing decline flag'; Property = 'IsDeclined'; Remove = $true; Value = $null },
            @{ Case = 'invalid supersedence flag'; Property = 'IsSuperseded'; Remove = $false; Value = 'False' },
            @{ Case = 'missing infrastructure flag'; Property = 'IsWsusInfrastructureUpdate'; Remove = $true; Value = $null }
        ) {
            param($Case, $Property, $Remove, $Value)
            $update = New-TestUpdate -Classification $security -Products $product
            if ($Remove) {
                $update.PSObject.Properties.Remove($Property)
            }
            elseif ($Property -eq 'PublicationState' -and $Value -eq 42) {
                $publicationStateType = 'Microsoft.UpdateServices.Administration.PublicationState' -as [type]
                $update.$Property = [System.Enum]::ToObject($publicationStateType, $Value)
            }
            else {
                $update.$Property = $Value
            }

            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'lifecycle|publication state'
        }

        It 'matches supported language codes using generic and regional semantics' -TestCases @(
            @{ Allowed = @('en'); Supported = @('en-us'); Expected = 'NoExclusion' },
            @{ Allowed = @('en-us'); Supported = @('en'); Expected = 'NoExclusion' },
            @{ Allowed = @('en-us'); Supported = @('en-us'); Expected = 'NoExclusion' },
            @{ Allowed = @(' EN-US ', 'en-us'); Supported = @('EN-US'); Expected = 'NoExclusion' },
            @{ Allowed = @('en-us'); Supported = @('en-gb'); Expected = 'Excluded' },
            @{ Allowed = @('en'); Supported = @('fr-fr'); Expected = 'Excluded' }
        ) {
            param($Allowed, $Supported, $Expected)

            $policy = Get-EffectivePolicy -Categories X64 -Languages $Allowed
            $update = New-TestUpdate -Classification $security -Products $product `
                -SupportedLanguages $Supported
            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status |
                Should -Be $Expected
        }

        It 'preserves an update marked with the native all-languages value' {
            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-us')
            $update = New-TestUpdate -Classification $security -Products $product `
                -SupportedLanguages @([Microsoft.UpdateServices.Administration.UpdateLanguage]::All)

            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'NoExclusion'
            ($finding.Reasons -join ' ') | Should -Match 'all languages'
        }

        It 'preserves a multilingual update that includes an allowed language' {
            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-gb')
            $update = New-TestUpdate -Classification $security -Products $product `
                -SupportedLanguages @('fr-fr', 'en-gb')

            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status |
                Should -Be 'NoExclusion'
            $update.LanguageCalls | Should -Be 1
        }

        It 'reviews missing or ambiguous supported-language metadata: <Case>' -TestCases @(
            @{ Case = 'missing collection'; Mode = 'null' },
            @{ Case = 'empty collection'; Mode = 'empty' },
            @{ Case = 'unrecognized language code'; Mode = 'invalid' },
            @{ Case = 'unavailable API method'; Mode = 'unavailable' }
        ) {
            param($Mode)

            $supportedLanguages = @('en-us')
            if ($Mode -eq 'null') {
                $supportedLanguages = $null
            }
            elseif ($Mode -eq 'empty') {
                $supportedLanguages = @()
            }
            elseif ($Mode -eq 'invalid') {
                $supportedLanguages = @('xx-zz')
            }

            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-us')
            $update = New-TestUpdate -Classification $security -Products $product `
                -SupportedLanguages $supportedLanguages
            if ($Mode -eq 'unavailable') {
                $update.PSObject.Methods.Remove('GetSupportedUpdateLanguages')
            }

            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'language metadata'
        }

        It 'reviews a missing language object and propagates systemic language-read failures' {
            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-us')
            $update = New-TestUpdate -Classification $security -Products $product
            $update.LanguageFailure = [Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new(
                'Fixture language object missing'
            )

            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'Fixture language object missing'

            $update.LanguageFailure = [System.UnauthorizedAccessException]::new('Fixture language access denied')
            {
                Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            } | Should -Throw '*Fixture language access denied*'
        }

        It 'bypasses language metadata reads for unrestricted configuration' {
            $policy = Get-EffectivePolicy -Categories X64 -Languages @()
            $update = New-TestUpdate -Classification $security -Products $product
            $update.PSObject.Methods.Remove('GetSupportedUpdateLanguages')

            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'NoExclusion'
            $update.LanguageCalls | Should -Be 0
        }

        It 'does not let language matches bypass subscription, category or lifecycle findings' {
            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-us')
            $subscriptionMismatch = New-TestUpdate -Classification $otherClassification `
                -Products $otherProduct -SupportedLanguages @('en-us')
            $subscriptionFinding = Get-UpdatePolicyFinding -Update $subscriptionMismatch `
                -Selection $selection -Policy $policy
            $subscriptionFinding.Status | Should -Be 'Excluded'
            ($subscriptionFinding.Reasons -join ' ') | Should -Match 'Classification is not selected'

            $categoryMismatch = New-TestUpdate -Classification $security -Products $product `
                -Title 'Security Update for Windows 11 for x86-based Systems (KB1234567)' `
                -SupportedLanguages @('en-us')
            $categoryFinding = Get-UpdatePolicyFinding -Update $categoryMismatch `
                -Selection $selection -Policy $policy
            $categoryFinding.Status | Should -Be 'Excluded'
            ($categoryFinding.Reasons -join ' ') | Should -Match 'OS host architecture X86 is not allowed'

            $expired = New-TestUpdate -Classification $otherClassification -Products $otherProduct `
                -PublicationState 'Expired' -SupportedLanguages @('fr-fr')
            $lifecycleFinding = Get-UpdatePolicyFinding -Update $expired -Selection $selection -Policy $policy
            $lifecycleFinding.Status | Should -Be 'Review'
            ($lifecycleFinding.Reasons -join ' ') | Should -Match 'expired'
            $expired.LanguageCalls | Should -Be 0

            $unresolvedSubscription = New-TestUpdate -Classification $null -Products $product `
                -Children @('child') -SupportedLanguages @('fr-fr')
            $uncertainFinding = Get-UpdatePolicyFinding -Update $unresolvedSubscription `
                -Selection $selection -Policy $policy
            $uncertainFinding.Status | Should -Be 'Review'
            $unresolvedSubscription.BundleCalls | Should -Be 0
        }

        It 'preserves language exclusions for bundled or unresolved updates without duplicate bundle reads' -TestCases @(
            @{ Case = 'bundle with children'; Children = @('child'); Expected = 'Review' },
            @{ Case = 'unavailable bundle'; Children = $null; Expected = 'Review' },
            @{ Case = 'empty bundle'; Children = @(); Expected = 'Excluded' }
        ) {
            param($Children, $Expected)

            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-us')
            $update = New-TestUpdate -Classification $security -Products $product `
                -Children $Children -SupportedLanguages @('fr-fr')

            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status |
                Should -Be $Expected
            $update.BundleCalls | Should -Be 1
        }

        It 'does not repeat bundle reads when category filtering already protects a bundle' {
            $policy = Get-EffectivePolicy -Categories X64 -Languages @('en-us')
            $update = New-TestUpdate -Classification $security -Products $product `
                -Title 'Security Update for Windows 11 for x86-based Systems (KB1234567)' `
                -Children @('child') -SupportedLanguages @('fr-fr')

            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status |
                Should -Be 'Review'
            $update.BundleCalls | Should -Be 1
        }

        It 'checks independent Preview and Beta permissions: <Title> with <Categories>' -TestCases @(
            @{ Title = 'Cumulative Update Preview for Windows 11'; Categories = @('X64'); Expected = 'Excluded' },
            @{ Title = 'Cumulative Update Preview for Windows 11'; Categories = @('X64', 'Preview'); Expected = 'NoExclusion' },
            @{ Title = 'Microsoft Edge-Beta Channel Version 155'; Categories = @('X64'); Expected = 'Excluded' },
            @{ Title = 'Microsoft Edge-Beta Channel Version 155'; Categories = @('X64', 'Beta'); Expected = 'NoExclusion' },
            @{ Title = 'Update Preview for Windows (Beta)'; Categories = @('X64', 'Preview'); Expected = 'Excluded' },
            @{ Title = 'Update Preview for Windows (Beta)'; Categories = @('X64', 'Preview', 'Beta'); Expected = 'NoExclusion' }
        ) {
            param($Title, $Categories, $Expected)
            $update = New-TestUpdate -Title $Title
            $finding = Get-CategoryPolicyFinding -Update $update -Policy (Get-EffectivePolicy -Categories $Categories)
            $finding.Status | Should -Be $Expected
        }

        It 'checks monthly rollup Preview and host permissions: <Title>' -TestCases @(
            @{ Title = '2020-02 Preview of Monthly Quality Rollup for Windows Server 2012 for x64-based Systems (KB4537807)'; Architecture = 'X64' },
            @{ Title = '2018-07 Preview of Monthly Quality Rollup for Windows Server 2012 R2 for x64-based Systems (KB4338831)'; Architecture = 'X64' },
            @{ Title = '2018-07 Preview of Monthly Quality Rollup for Windows 8.1 for x86-based Systems (KB4338831)'; Architecture = 'X86' }
        ) {
            param($Title, $Architecture)
            $update = New-TestUpdate -Classification $security -Products $product -Title $Title
            $withoutPreview = Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories $Architecture)
            $withPreview = Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories $Architecture, Preview)
            $withoutPreview.Status | Should -Be 'Excluded'
            ($withoutPreview.Reasons -join ' ') | Should -Match 'Preview is not allowed'
            $withPreview.Status | Should -Be 'NoExclusion'
            if ($Architecture -eq 'X86') {
                $wrongHost = Get-UpdatePolicyFinding -Update $update -Selection $selection `
                    -Policy (Get-EffectivePolicy -Categories X64, Preview)
                $wrongHost.Status | Should -Be 'Excluded'
                ($wrongHost.Reasons -join ' ') | Should -Match 'OS host architecture X86 is not allowed'
            }
        }

        It 'checks monthly rollup labels in legacy names and keeps Beta independent' {
            $update = New-TestUpdate -Classification $security -Products $product `
                -Title 'Ordinary update' -LegacyName 'Preview of Monthly Quality Rollup'
            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status | Should -Be 'Excluded'
            (Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories X64, Preview)).Status | Should -Be 'NoExclusion'

            $update.Title = '2020-02 Preview of Monthly Quality Rollup for Windows Server 2012 for x64-based Systems (KB4537807)'
            $update.LegacyName = 'Update (Beta)'
            (Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories X64, Preview)).Status | Should -Be 'Excluded'
            (Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories X64, Preview, Beta)).Status | Should -Be 'NoExclusion'

            $update.Classification = $otherClassification
            (Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories X64, Preview, Beta)).Status | Should -Be 'Excluded'
        }

        It 'preserves a monthly rollup bundle when Preview is disallowed' {
            $update = New-TestUpdate -Classification $security -Products $product `
                -Title '2020-02 Preview of Monthly Quality Rollup for Windows Server 2012 for x64-based Systems (KB4537807)' `
                -Children @('child')
            (Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy).Status | Should -Be 'Review'
        }

        It 'does not bypass architecture filtering when Beta is allowed' {
            $update = New-TestUpdate -Classification $security -Products $product `
                -Title 'Security Update for Windows 11 for arm64-based Systems (KB1234567) (Beta)'
            # A combined host and release suffix is ambiguous rather than an exclusion.
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories X64, Beta)
            $finding.Status | Should -Be 'Review'

            $update.Title = 'Security Update for Windows 11 for arm64-based Systems (KB1234567)'
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection `
                -Policy (Get-EffectivePolicy -Categories X64, Beta)
            $finding.Status | Should -Be 'Excluded'
        }

        It 'rejects a category policy without a supported architecture' {
            { Get-CategoryPolicyFinding -Update (New-TestUpdate) -Policy @{ Categories = @('Beta') } } |
                Should -Throw '*requires at least one supported architecture*'
        }

        It 'detects explicit Windows OS host exclusions for <Architecture>' -TestCases @(
            @{ Architecture = 'x86' },
            @{ Architecture = 'arm64' },
            @{ Architecture = 'ia64' }
        ) {
            param($Architecture)
            $title = "2025-10 Cumulative Update for Windows 10 Version 22H2 for $Architecture-based Systems (KB5066791)"
            $update = New-TestUpdate -Title $title
            (Get-CategoryPolicyFinding -Update $update -Policy $policy).Status | Should -Be 'Excluded'
            (Get-CategoryPolicyFinding -Update $update -Policy (Get-EffectivePolicy -Categories X64, $Architecture)).Status |
                Should -Be 'NoExclusion'
        }

        It 'does not treat ordinary, application or neutral labels as OS host exclusions: <Title>' -TestCases @(
            @{ Title = 'Windows Malicious Software Removal Tool (KB890830)' },
            @{ Title = 'Microsoft Visual C++ Redistributable (x86)' },
            @{ Title = 'Microsoft Edge-Beta Channel Version 155 Update for x86 based Editions'; Beta = $true },
            @{ Title = 'Cumulative Update for .NET Framework 4.8 for Windows 11 for x86 (KB1234567)' },
            @{ Title = 'Fix for Preview Pane on Betaware 64 (KB640086)' },
            @{ Title = 'Fix for Preview of Monthly Quality RollupTools' },
            @{ Title = 'Update for Windows for X64Tools-based Systems Utility (KB1234567)' }
        ) {
            param($Title, $Beta)
            $categories = if ($Beta) { @('X64', 'Beta') } else { @('X64') }
            $finding = Get-CategoryPolicyFinding -Update (New-TestUpdate -Title $Title) `
                -Policy (Get-EffectivePolicy -Categories $categories)
            $finding.Status | Should -Be 'NoExclusion'
        }

        It 'preserves ambiguous, mixed, legacy-only and bundled host restrictions: <Case>' -TestCases @(
            @{ Case = 'mixed title'; Title = 'Cumulative Update for Windows 11 for x64 and arm64-based Systems (KB1234567)' },
            @{ Case = 'unrecognized OS host title'; Title = 'Feature Update for Windows 11 for arm64-based Systems' },
            @{ Case = 'unsupported host'; Title = 'Security Update for Windows 11 for mips-based Systems (KB1234567)' },
            @{ Case = 'conflicting names'; Title = 'Security Update for Windows 11 for arm64-based Systems (KB1234567)'; Legacy = 'Security Update for Windows 11 for x64-based Systems (KB1234567)' },
            @{ Case = 'legacy only'; Title = 'Ordinary update'; Legacy = 'Security Update for Windows 11 for arm64-based Systems (KB1234567)' },
            @{ Case = 'bundled child'; Title = 'Security Update for Windows 11 for arm64-based Systems (KB1234567)'; Children = @('child') },
            @{ Case = 'bundled beta'; Title = 'Update (Beta)'; Children = @('child') },
            @{ Case = 'unknown children'; Title = 'Security Update for Windows 11 for arm64-based Systems (KB1234567)'; Children = $null },
            @{ Case = 'missing title'; Title = '' }
        ) {
            param($Case, $Title, $Legacy, $Children)
            if ($Case -notin @('bundled child', 'bundled beta', 'unknown children')) { $Children = @() }
            $update = New-TestUpdate -Title $Title -LegacyName $Legacy -Children $Children
            (Get-CategoryPolicyFinding -Update $update -Policy $policy).Status | Should -Be 'Review'
        }

        It 'retains a known release exclusion when a host conflict requires review' {
            $update = New-TestUpdate -Classification $security -Products $product `
                -Title 'Cumulative Update Preview for Windows 11 for arm64-based Systems (KB1234567)' `
                -LegacyName 'Security Update for Windows 11 for x64-based Systems (KB1234567)'
            $finding = Get-UpdatePolicyFinding -Update $update -Selection $selection -Policy $policy
            $finding.Status | Should -Be 'Review'
            ($finding.Reasons -join ' ') | Should -Match 'Preview is not allowed'
        }
    }

    It 'retains code 51 and one integer for a simulated partial permission failure' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckPartialFailure

        $result.ExitCode | Should -Be 51
        $result.Output | Should -Match 'Simulated permission failure after a mutation attempt'
        $result.Output | Should -Match 'Some update changes may have completed'
        $result.Operations | Should -Not -Contain 'GetUpdates'
    }

    It 'returns code 20 for configuration errors that reach the script body' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '0')

        $result.ExitCode | Should -Be 20
        $result.Output | Should -Match 'WSUS server and port configuration is invalid'
    }

    It 'logs the environment, successful preflight, and processing summary' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'Summary: evaluated=0'
        $result.LogFiles.Count | Should -Be 1
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Environment: OS=Microsoft Windows .+; Edition=Desktop; PowerShell=5.1'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Exit code: 0'
    }

    It 'falls back to stderr when persistent log initialization fails' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot -BlockLogInitialization

        $result.ExitCode | Should -Be 14
        $result.Output | Should -Match 'could not initialize its diagnostic log'
        $result.Output | Should -Match 'Exit code: 14'
    }

    It 'continues on stderr and preserves exit code <ExpectedCode> when an initialized log becomes unwritable' -TestCases @(
        @{ Scenario = 'appendFailureSuccess'; ExpectedCode = 0; ExpectedMessage = 'Summary: evaluated=0' },
        @{ Scenario = 'appendFailureConnection'; ExpectedCode = 30; ExpectedMessage = 'Test WSUS endpoint unavailable' }
    ) {
        param($Scenario, $ExpectedCode, $ExpectedMessage)

        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario $Scenario -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be $ExpectedCode
        $result.StandardError | Should -Match 'could not continue writing its diagnostic log'
        $result.StandardError | Should -Match $ExpectedMessage
        $result.StandardError | Should -Match ('Exit code: {0}' -f $ExpectedCode)
    }

    It 'removes only matching per-execution logs older than 30 days' {
        $logsPath = Join-Path $script:fixtureRoot 'logs'
        New-Item -ItemType Directory -Path $logsPath -Force | Out-Null
        $old = Join-Path $logsPath 'wsus-updatemanager_20200101_010203_123_0123456789abcdef0123456789abcdef.log'
        $recent = Join-Path $logsPath 'wsus-updatemanager_20200101_010203_123_1123456789abcdef0123456789abcdef.log'
        $unrelated = Join-Path $logsPath 'wsus-updatemanager_notes.log'
        $legacy = Join-Path $logsPath 'wsus-approver_Monday_1AM.Log'
        $previousBrand = Join-Path $logsPath 'wsus-approver_20200101_010203_123_3123456789abcdef0123456789abcdef.log'
        foreach ($path in @($old, $recent, $unrelated, $legacy, $previousBrand)) {
            Set-Content -LiteralPath $path -Value 'test'
            (Get-Item -LiteralPath $path).LastWriteTimeUtc = [DateTime]::UtcNow.AddDays(-31)
        }
        (Get-Item -LiteralPath $recent).LastWriteTimeUtc = [DateTime]::UtcNow.AddDays(-29)

        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot -KeepLogs

        $result.ExitCode | Should -Be 0
        Test-Path -LiteralPath $old | Should -BeFalse
        Test-Path -LiteralPath $recent | Should -BeTrue
        Test-Path -LiteralPath $unrelated | Should -BeTrue
        Test-Path -LiteralPath $legacy | Should -BeTrue
        Test-Path -LiteralPath $previousBrand | Should -BeTrue
    }

    It 'reports cleanup failures without replacing the primary failure or exit code' {
        $logsPath = Join-Path $script:fixtureRoot 'logs'
        New-Item -ItemType Directory -Path $logsPath -Force | Out-Null
        $lockedLog = Join-Path $logsPath 'wsus-updatemanager_20200101_010203_123_2123456789abcdef0123456789abcdef.log'
        Set-Content -LiteralPath $lockedLog -Value 'test'
        (Get-Item -LiteralPath $lockedLog).LastWriteTimeUtc = [DateTime]::UtcNow.AddDays(-31)
        $lock = [System.IO.File]::Open($lockedLog, 'Open', 'Read', 'Read')
        try {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:emptyModuleRoot -KeepLogs

            $result.ExitCode | Should -Be 14
            $result.Output | Should -Match 'Could not remove expired diagnostic log'
            $result.Output | Should -Match 'UpdateServices PowerShell module is not installed'
            Test-Path -LiteralPath $lockedLog | Should -BeTrue
        }
        finally {
            $lock.Dispose()
        }
    }

    Describe 'Operational update processing' {
        It 'preserves an approved deselected product by default with the policy and veto in the log' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireValid' -ModulePath $script:fixtureModuleRoot

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'decline'
            $result.Output | Should -Match 'existing current or older-revision approval.*Policy:.*No associated product is selected'
            $result.Output | Should -Match 'retire deselected products=False'
        }

        It 'declines an approved deselected product only with explicit retirement and valid safeguards' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireValid' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'decline'
            $result.Operations | Should -Contain 'summary-False'
            $result.Operations | Should -Contain 'summary-True'
            $result.Output | Should -Match 'confirmed deselected-product exclusion.*existing current approval.*RetireDeselectedProducts'
            $result.Output | Should -Match 'Confirmed existing installation approvals'
            $result.Output | Should -Match 'Completed operation: Decline update and remove existing approvals across all revisions'
            $result.Output | Should -Match 'retire deselected products=True'
        }

        It 'permits retirement with <Scenario> when all other safeguards pass' -TestCases @(
            @{ Scenario = 'opRetirePending' },
            @{ Scenario = 'opRetireCombined' }
        ) {
            param($Scenario)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'decline'
            if ($Scenario -eq 'opRetireCombined') {
                $result.Output | Should -Match 'No associated product is selected.*Preview'
            }
        }

        It 'simulates retirement and warns in the native WhatIf target without mutations' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireValid' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts', '-WhatIf')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'decline'
            $result.Output | Should -Match 'What if: Performing the operation "Decline update and remove existing approvals across all revisions"'
            $result.Output | Should -Match 'aaaaaaaa-1111-2222-3333-444444444444, revision 1'
            $result.Output | Should -Match 'simulated=1'
        }

        It 'respects <Response> confirmation for retirement' -TestCases @(
            @{ Response = 'Y'; Expected = $true },
            @{ Response = 'N'; Expected = $false }
        ) {
            param($Response, $Expected)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireValid' -ModulePath $script:fixtureModuleRoot -Responses @($Response) `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts', '-Confirm')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Output | Should -Match 'Decline update and remove existing approvals across all revisions'
            ($result.Operations -contains 'decline') | Should -Be $Expected
        }

        It 'preserves <Scenario> with retirement enabled: <Reason>' -TestCases @(
            @{ Scenario = 'opRetireSelected'; Reason = 'Classification and an associated product are selected' },
            @{ Scenario = 'opRetireShared'; Reason = 'Classification and an associated product are selected' },
            @{ Scenario = 'opRetireClassification'; Reason = 'Classification is not selected' },
            @{ Scenario = 'opRetireCategory'; Reason = 'Preview' },
            @{ Scenario = 'opRetireArchitecture'; Reason = 'OS host architecture X86 is not allowed' },
            @{ Scenario = 'opRetireBeta'; Reason = 'Beta is not allowed' },
            @{ Scenario = 'opRetireLanguage'; Reason = 'languages outside' },
            @{ Scenario = 'opRetireUnresolvedProduct'; Reason = 'Product associations or required ancestry are unresolved' },
            @{ Scenario = 'opRetireUnresolvedAncestry'; Reason = 'Product associations or required ancestry are unresolved' },
            @{ Scenario = 'opRetireUncertainLanguage'; Reason = 'unrecognized or ambiguous code' },
            @{ Scenario = 'opRetireMissingApproval'; Reason = 'approval collection is unavailable' },
            @{ Scenario = 'opRetireEmptyApproval'; Reason = 'approval decisions are unavailable' },
            @{ Scenario = 'opRetireInvalidApproval'; Reason = 'approval action is unavailable, invalid or not installation' },
            @{ Scenario = 'opRetireRemoval'; Reason = 'approval action is unavailable, invalid or not installation' },
            @{ Scenario = 'opRetireOtherDecision'; Reason = 'approval action is unavailable, invalid or not installation' },
            @{ Scenario = 'opRetireInvalidState'; Reason = 'Approval state is unavailable or invalid' },
            @{ Scenario = 'opRetireMissingGroupId'; Reason = 'Approval identity or revision is missing' },
            @{ Scenario = 'opRetireInvalidFlag'; Reason = 'Approval information is incomplete' },
            @{ Scenario = 'opRetireMixed'; Reason = 'approval action is unavailable, invalid or not installation' },
            @{ Scenario = 'opRetireNoApprovalFlag'; Reason = 'Existing administrative approval decisions' },
            @{ Scenario = 'opRetireStale'; Reason = 'older-revision approval' },
            @{ Scenario = 'opRetireRevision'; Reason = 'does not match the current revision' },
            @{ Scenario = 'opRetireWrongIdentity'; Reason = 'does not match the current revision' },
            @{ Scenario = 'opRetireNeeded'; Reason = 'NotInstalledCount' },
            @{ Scenario = 'opRetireDownstreamNeeded'; Reason = 'NotInstalledCount' },
            @{ Scenario = 'opRetireDownloaded'; Reason = 'DownloadedCount' },
            @{ Scenario = 'opRetireFailed'; Reason = 'FailedCount' },
            @{ Scenario = 'opRetirePendingReboot'; Reason = 'InstalledPendingRebootCount' },
            @{ Scenario = 'opRetireUnknown'; Reason = 'UnknownCount' },
            @{ Scenario = 'opRetireMissingStatus'; Reason = 'Client status summary is unavailable' },
            @{ Scenario = 'opRetireInvalidStatus'; Reason = 'UnknownCount is unavailable or invalid' },
            @{ Scenario = 'opRetireBundle'; Reason = 'Bundled or unavailable child updates' },
            @{ Scenario = 'opRetireCategoryBundle'; Reason = 'bundled or unavailable child updates' },
            @{ Scenario = 'opRetireExpired'; Reason = 'expired' },
            @{ Scenario = 'opRetireSuperseded'; Reason = 'superseded' },
            @{ Scenario = 'opRetireAlreadyDeclined'; Reason = 'already declined' },
            @{ Scenario = 'opRetireInfrastructure'; Reason = 'infrastructure update' }
        ) {
            param($Scenario, $Reason)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'decline'
            $result.Operations | Should -Not -Contain 'license'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match $Reason
            $result.Output | Should -Match 'preserved=1'
            if ($Scenario -in @('opRetireMissingApproval', 'opRetireRemoval', 'opRetireStale', 'opRetireNeeded', 'opRetireUnknown')) {
                $result.Output | Should -Match 'Retirement consideration.*confirmed deselected-product exclusion.*RetireDeselectedProducts'
                $result.Output | Should -Match 'Policy:.*No associated product is selected'
            }
        }

        It 'does not approve a retirement candidate when AutoApprove is also enabled' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireValid' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'decline'
            $result.Operations | Should -Not -Contain 'license'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
        }

        It 'still requires an explicit approval group when retirement and AutoApprove are combined' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireValid' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts', '-AutoApprove')

            $result.ExitCode | Should -Be 20 -Because $result.Output
            $result.Operations | Should -Not -Contain 'GetUpdates'
            $result.Operations | Should -Not -Contain 'decline'
        }

        It 'rejects invalid update identity before retirement is proposed' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireIdentity' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts')

            $result.ExitCode | Should -Be 50 -Because $result.Output
            $result.Operations | Should -Not -Contain 'decline'
            $result.Output | Should -Match 'valid GUID and specific revision number'
        }

        It 'reports possible partial completion when retirement decline fails' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opRetireFailDecline' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-RetireDeselectedProducts')

            $result.ExitCode | Should -Be 51 -Because $result.Output
            $result.Operations | Should -Contain 'decline'
            $result.Output | Should -Match 'Test decline failure'
            $result.Output | Should -Match 'server state may have changed'
        }

        It 'distinguishes identical titles by update GUID and revision in logs and WhatIf targets' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opDistinctDeclineIdentities' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-WhatIf')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'decline'
            $log = Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw
            foreach ($identity in @(
                'Update Preview for Windows 11 [aaaaaaaa-1111-2222-3333-444444444444, revision 1]',
                'Update Preview for Windows 11 [aaaaaaaa-1111-2222-3333-444444444444, revision 2]',
                'Update Preview for Windows 11 [bbbbbbbb-1111-2222-3333-444444444444, revision 1]'
            )) {
                $escapedIdentity = [regex]::Escape($identity)
                $log | Should -Match ('Decline candidate {0}:' -f $escapedIdentity)
                $log | Should -Match ('Proposed operation: Decline update on {0}' -f $escapedIdentity)
                $result.Output | Should -Match ('on target "{0}"' -f $escapedIdentity)
            }
            $result.Output | Should -Match 'simulated=3'
        }

        It 'fails before update processing when identity is invalid: <Scenario>' -TestCases @(
            @{ Scenario = 'opIdentityNullDecline' },
            @{ Scenario = 'opIdentityEmptyGuidDecline' },
            @{ Scenario = 'opIdentityMissingRevisionDecline' },
            @{ Scenario = 'opIdentityZeroRevisionDecline' },
            @{ Scenario = 'opIdentityNegativeRevisionDecline' },
            @{ Scenario = 'opIdentityWrongTypeDecline' }
        ) {
            param($Scenario)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot

            $result.ExitCode | Should -Be 50 -Because $result.Output
            $result.Output | Should -Match 'valid GUID and specific revision number'
            $result.Output | Should -Not -Match 'Proposed operation: Decline update'
            $result.Operations | Should -Not -Contain 'decline'
        }

        It 'includes GUID and revision when preserving an update' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opUnknown' -ModulePath $script:fixtureModuleRoot

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Output | Should -Match (
                'Preserved Update Preview for Windows 11 \[aaaaaaaa-1111-2222-3333-444444444444, revision 1\]:'
            )
            $result.Operations | Should -Not -Contain 'decline'
        }

        It 'rejects invalid identity before authorizing <Action>' -TestCases @(
            @{ Action = 'Decline' },
            @{ Action = 'AcceptLicense' },
            @{ Action = 'Approve' }
        ) {
            param($Action)
            $update = [pscustomobject]@{
                Title = 'Incomplete update'
                Id = [pscustomobject]@{
                    UpdateId = [guid]'aaaaaaaa-1111-2222-3333-444444444444'
                    RevisionNumber = 0
                }
            }
            $counts = @{ Attempted = 0; Simulated = 0 }
            $group = [pscustomobject]@{ Name = 'Pilot' }

            foreach ($simulate in @($true, $false)) {
                { Invoke-UpdateMutation -Update $update -Group $group -Action $Action -Counts $counts `
                    -WhatIf:$simulate -Confirm:$false } |
                    Should -Throw '*valid GUID and specific revision number*'
            }
            $counts.Attempted | Should -Be 0
            $counts.Simulated | Should -Be 0
        }

        It 'synchronizes and declines a clearly excluded update with no safety veto' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opDecline' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'start'
            $result.Operations | Should -Contain 'decline'
            $result.Operations | Should -Contain 'summary-False'
            $result.Operations | Should -Contain 'summary-True'
            $result.Output | Should -Match 'Attempting operation: Decline update'
            $result.Output | Should -Match 'evaluated=1; preserved=0; attempted=1; declined=1'
        }

        It 'preserves <Scenario> without an update mutation' -TestCases @(
            @{ Scenario = 'opNeeded' },
            @{ Scenario = 'opDownstreamNeeded' },
            @{ Scenario = 'opUnknown' },
            @{ Scenario = 'opApproved' },
            @{ Scenario = 'opStale' },
            @{ Scenario = 'opMissingStatus' },
            @{ Scenario = 'opDeclineMissingApproval' },
            @{ Scenario = 'opDeclineOtherGroupApproval' },
            @{ Scenario = 'opExpired' },
            @{ Scenario = 'opSuperseded' },
            @{ Scenario = 'opAlreadyDeclined' },
            @{ Scenario = 'opInfrastructure' },
            @{ Scenario = 'opReview' }
        ) {
            param($Scenario)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'decline'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'evaluated=1; preserved=1'
        }

        It 'does not approve or accept a license unless opted in' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicense' -ModulePath $script:fixtureModuleRoot

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'license'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
        }

        It 'approves only the explicit group when opted in' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opApprove' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'approve-Install-Pilot'
            $result.Operations | Should -Not -Contain 'start'
            $result.Output | Should -Match 'Approval candidate.*Classification and an associated product are selected'
            $result.Output | Should -Match 'approved=1'
        }

        It 'preserves <Scenario> for approval' -TestCases @(
            @{ Scenario = 'opMissingApproval' },
            @{ Scenario = 'opOtherGroupApproval' },
            @{ Scenario = 'opUpgrade' }
        ) {
            param($Scenario)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'preserved=1'
        }

        It 'permits an upgrade only when explicitly enabled' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opUpgrade' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-IncludeUpgrades')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'approve-Install-Pilot'
        }

        It 'does not approve an explicitly enabled upgrade outside the subscription' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opUpgradeUnselected' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-IncludeUpgrades')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Operations | Should -Contain 'decline'
        }

        It 'rejects <Scenario> before synchronization' -TestCases @(
            @{ Scenario = 'opMissingGroup' },
            @{ Scenario = 'opAmbiguousGroup' },
            @{ Scenario = 'opReplica' },
            @{ Scenario = 'opReplicaConfigMissing' },
            @{ Scenario = 'opReplicaConfigInvalid' }
        ) {
            param($Scenario)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 20 -Because $result.Output
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'GetUpdates'
        }

        It 'rejects <Scenario> before decline-only processing' -TestCases @(
            @{ Scenario = 'opReplica' },
            @{ Scenario = 'opReplicaConfigMissing' },
            @{ Scenario = 'opReplicaConfigInvalid' }
        ) {
            param($Scenario)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 20 -Because $result.Output
            @($result.Operations | Where-Object { $_ -eq 'configuration' }).Count | Should -Be 1
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'GetUpdates'
            $result.Operations | Should -Not -Contain 'decline'
            $result.Operations | Should -Not -Contain 'groups'
        }

        It 'rejects ApprovalGroup without AutoApprove before contacting WSUS' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opApprove' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 20 -Because $result.Output
            $result.Operations.Count | Should -Be 0
        }

        It 'simulates decline and synchronization without writes' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opDecline' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'decline'
            $result.Output | Should -Not -Match 'Attempting operation: Decline update'
            $result.Output | Should -Match 'simulated=1'
        }

        It 'simulates license acceptance and approval independently without writes' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicense' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-WhatIf')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain 'license'
            $result.Operations | Should -Not -Contain 'refresh'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'simulated=2'
            $result.Output | Should -Match 'separately simulated license acceptance'
        }

        It 'accepts a required license before approval' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicense' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            ($result.Operations -join ',') | Should -Match 'license,refresh,approvals,approve-Install-Pilot'
        }

        It 'preserves <Scenario> after accepting a license when refreshed approval eligibility changes' -TestCases @(
            @{ Scenario = 'opLicenseExpiredAfterRefresh'; Reason = 'expired' },
            @{ Scenario = 'opLicensePolicyAfterRefresh'; Reason = 'Preview' },
            @{ Scenario = 'opLicenseApprovalAfterRefresh'; Reason = 'Existing administrative approval decisions' },
            @{ Scenario = 'opLicenseClassificationAfterRefresh'; Reason = 'classification is not permitted' },
            @{ Scenario = 'opLicenseBundleAfterRefresh'; Reason = 'bundled or unavailable child updates' }
        ) {
            param($Scenario, $Reason)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'license'
            $result.Operations | Should -Contain 'refresh'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match ('Preserved .* after license acceptance: .*{0}' -f $Reason)
            $result.Output | Should -Match 'evaluated=1; preserved=1; attempted=1; declined=0; approved=0; licenses accepted=1'
        }

        It 'does not approve when license acceptance remains unconfirmed' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opUnconfirmedLicense' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 51 -Because $result.Output
            $result.Operations | Should -Contain 'license'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'License acceptance could not be confirmed'
        }

        It 'does not approve if the update identity becomes invalid after license acceptance' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicenseIdentityAfterRefresh' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 51 -Because $result.Output
            $result.Operations | Should -Contain 'license'
            $result.Operations | Should -Contain 'refresh'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'valid GUID and specific revision number'
            $result.Output | Should -Match 'licenses accepted=1'
        }

        It 'confirms and performs each required license and approval mutation separately' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicense' -ModulePath $script:fixtureModuleRoot -Responses @('Y', 'Y') `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-Confirm')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            ($result.Operations -join ',') | Should -Match 'license,refresh,approvals,approve-Install-Pilot'
        }

        It 'does not approve when approval confirmation is declined after license acceptance' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicense' -ModulePath $script:fixtureModuleRoot -Responses @('Y', 'N') `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-Confirm')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'license'
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'confirmation declined'
        }

        It 'confirms and performs a decline' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opDecline' -ModulePath $script:fixtureModuleRoot -Responses @('Y') `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-Confirm')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Contain 'decline'
        }

        It 'does not repeat a completed <Scenario> mutation on rerun' -TestCases @(
            @{ Scenario = 'opRerunDecline'; Operation = 'decline' },
            @{ Scenario = 'opRerunApprove'; Operation = 'approve-Install-Pilot' }
        ) {
            param($Scenario, $Operation)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot -CheckRepeat

            $result.ExitCode | Should -Be 0 -Because $result.Output
            @($result.Operations | Where-Object { $_ -eq $Operation }).Count | Should -Be 1
            @($result.Operations | Where-Object { $_ -eq 'GetUpdates' }).Count | Should -Be 2
        }

        It 'reports processing failure after successful synchronization' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opEnumerationFailure' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 50 -Because $result.Output
            $result.Output | Should -Match 'Synchronization completed successfully'
            $result.Output | Should -Match 'Test update enumeration failure'
            $result.Output | Should -Match 'failed=1'
        }

        It 'reports partial completion if approval fails after accepting a license' {
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'opLicenseFailApprove' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot')

            $result.ExitCode | Should -Be 51 -Because $result.Output
            ($result.Operations -join ',') | Should -Match 'license,refresh,approvals,approve-Install-Pilot'
            $result.Output | Should -Match 'licenses accepted=1; simulated=0; skipped=0; failed=1'
        }

        It 'respects denied confirmation for <Scenario>' -TestCases @(
            @{ Scenario = 'opDecline'; Arguments = @('-AllowedCategories', 'X64', '-NoSync', '-Confirm'); Operation = 'decline' },
            @{ Scenario = 'opApprove'; Arguments = @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-Confirm'); Operation = 'approve-Install-Pilot' },
            @{ Scenario = 'opLicense'; Arguments = @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot', '-Confirm'); Operation = 'license' }
        ) {
            param($Scenario, $Arguments, $Operation)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot -Arguments $Arguments -Responses @('N')

            $result.ExitCode | Should -Be 0 -Because $result.Output
            $result.Operations | Should -Not -Contain $Operation
            $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            $result.Output | Should -Match 'confirmation declined'
        }

        It 'reports a possibly partial mutation failure for <Scenario>' -TestCases @(
            @{ Scenario = 'opFailDecline'; Arguments = @('-AllowedCategories', 'X64', '-NoSync'); Error = 'Test decline failure' },
            @{ Scenario = 'opFailApprove'; Arguments = @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot'); Error = 'Test approval failure' },
            @{ Scenario = 'opFailLicense'; Arguments = @('-AllowedCategories', 'X64', '-NoSync', '-AutoApprove', '-ApprovalGroup', 'Pilot'); Error = 'Test license failure' }
        ) {
            param($Scenario, $Arguments, $Error)
            $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario $Scenario -ModulePath $script:fixtureModuleRoot -Arguments $Arguments

            $result.ExitCode | Should -Be 51 -Because $result.Output
            $result.Output | Should -Match $Error
            $result.Output | Should -Match 'failed=1'
            if ($Scenario -eq 'opFailLicense') {
                $result.Operations | Should -Not -Contain 'approve-Install-Pilot'
            }
        }
    }

    It 'distinguishes native parameter binding errors that happen before logging' {
        $result = Invoke-WSUSUpdateManagerProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', 'not-a-port')

        $result.ExitCode | Should -Not -Be 0
        $result.Output | Should -Match 'ParameterArgumentTransformationError'
        $result.LogFiles.Count | Should -Be 0
    }
}
