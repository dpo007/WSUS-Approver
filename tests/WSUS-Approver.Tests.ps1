BeforeAll {
    $scriptPath = Join-Path $PSScriptRoot '..\WSUS-Approver.ps1'
    $tokens = $null
    $parseErrors = $null
    $scriptAst = [System.Management.Automation.Language.Parser]::ParseFile(
        $scriptPath,
        [ref]$tokens,
        [ref]$parseErrors
    )

    $script:fixtureRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
        'WSUS-Approver.Tests-{0}' -f [guid]::NewGuid().ToString('N')
    )
    $script:fixtureScript = Join-Path $script:fixtureRoot 'WSUS-Approver.ps1'
    $script:fixtureModuleRoot = Join-Path $script:fixtureRoot 'Modules'
    $script:emptyModuleRoot = Join-Path $script:fixtureRoot 'NoModules'
    $script:fixtureModulePath = Join-Path $script:fixtureModuleRoot 'UpdateServices'
    $script:windowsPowerShellPath = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:powerShell7Path = (Get-Command pwsh.exe -ErrorAction SilentlyContinue).Source

    New-Item -ItemType Directory -Path $script:fixtureRoot, $script:fixtureModulePath, $script:emptyModuleRoot -Force | Out-Null
    Copy-Item -LiteralPath $scriptPath -Destination $script:fixtureScript

    @'
if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'importFailure') {
    throw [System.Exception]::new('Test module import failure')
}

$script:getUpdatesCallCount = 0

function Get-WsusServer {
    param (
        [string]$Name,
        [int]$PortNumber,
        [switch]$UseSsl
    )

    if ($env:WSUS_APPROVER_TEST_SCENARIO -in @('appendFailureSuccess', 'appendFailureConnection')) {
        $log = Get-ChildItem -LiteralPath $env:WSUS_APPROVER_TEST_LOG_FOLDER -Filter 'wsus-approver_*.log' -File | Select-Object -First 1
        $script:logLock = [System.IO.File]::Open($log.FullName, 'Open', 'ReadWrite', 'None')
    }

    switch ($env:WSUS_APPROVER_TEST_SCENARIO) {
        { $_ -in @('connectionFailure', 'appendFailureConnection') } {
            throw [System.Exception]::new('Test WSUS endpoint unavailable')
        }
        'permissionFailure' {
            throw [System.UnauthorizedAccessException]::new('Test WSUS access denied')
        }
    }

    $script:testSubscription = New-Object PSObject
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetSynchronizationStatus -Value {
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'syncFailure') {
            throw [System.Exception]::new('Test synchronization status failure')
        }

        return 'NotProcessing'
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name StartSynchronization -Value {
        return [pscustomobject]@{ Result = 'synchronization started' }
    }

    $server = New-Object PSObject
    $server | Add-Member -MemberType ScriptMethod -Name GetComputerTargetGroups -Value {
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'readPermissionFailure') {
            throw [System.UnauthorizedAccessException]::new('Test WSUS group-read permission denied')
        }
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'readConnectionFailure') {
            throw [System.Exception]::new('Test WSUS group-read connection failure')
        }

        return @([pscustomobject]@{ Name = 'All Computers' })
    }
    $server | Add-Member -MemberType ScriptMethod -Name GetSubscription -Value {
        return $script:testSubscription
    }
    $server | Add-Member -MemberType ScriptMethod -Name GetUpdates -Value {
        $script:getUpdatesCallCount++
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'processingFailure' -and $script:getUpdatesCallCount -eq 1) {
            throw [System.Exception]::new('Test update retrieval failure')
        }

        if ($env:WSUS_APPROVER_TEST_SCENARIO -in @('approvalSuccess', 'approvalFailure') -and $script:getUpdatesCallCount -eq 1) {
            $update = [pscustomobject]@{ Title = 'Test security update'; LegacyName = ''; IsBeta = $false; IsSuperseded = $false; PublicationState = 'Published'; IsApproved = $false; IsWsusInfrastructureUpdate = $false; UpdateClassificationTitle = 'Security Updates'; RequiresLicenseAgreementAcceptance = $true; IsDeclined = $false }
            $update | Add-Member -MemberType ScriptMethod -Name AcceptLicenseAgreement -Value {
                return [pscustomobject]@{ Result = 'license accepted' }
            }
            $update | Add-Member -MemberType ScriptMethod -Name Approve -Value {
                param($action, $group)
                return [pscustomobject]@{ Action = $action; Group = $group }
            }
            return @($update)
        }
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'approvalFailure' -and $script:getUpdatesCallCount -eq 2) {
            throw [System.Exception]::new('Test failure after successful approval')
        }

        if ($env:WSUS_APPROVER_TEST_SCENARIO -in @('partialFailure', 'partialPermissionFailure', 'declineSuccess') -and $script:getUpdatesCallCount -eq 1) {
            $firstUpdate = [pscustomobject]@{ Title = 'Test IA64 first'; LegacyName = ''; IsBeta = $false; IsSuperseded = $false; PublicationState = 'Published'; IsApproved = $false; IsWsusInfrastructureUpdate = $false; UpdateClassificationTitle = ''; RequiresLicenseAgreementAcceptance = $false; IsDeclined = $false }
            $firstUpdate | Add-Member -MemberType ScriptMethod -Name Decline -Value {
                $this.IsDeclined = $true
                return [pscustomobject]@{ Result = 'declined' }
            }
            if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'declineSuccess') {
                return @($firstUpdate)
            }
            $secondUpdate = [pscustomobject]@{ Title = 'Test IA64 second'; LegacyName = ''; IsBeta = $false; IsSuperseded = $false; PublicationState = 'Published'; IsApproved = $false; IsWsusInfrastructureUpdate = $false; UpdateClassificationTitle = ''; RequiresLicenseAgreementAcceptance = $false; IsDeclined = $false }
            $secondUpdate | Add-Member -MemberType ScriptMethod -Name Decline -Value {
                if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'partialPermissionFailure') {
                    throw [System.UnauthorizedAccessException]::new('Test permission denied during second update mutation')
                }

                throw [System.Exception]::new('Test second update mutation failed')
            }
            return @($firstUpdate, $secondUpdate)
        }

        return @()
    }

    return $server
}

Export-ModuleMember -Function Get-WsusServer
'@ | Set-Content -LiteralPath (Join-Path $script:fixtureModulePath 'UpdateServices.psm1') -Encoding ASCII

    function Invoke-WSUSApproverProcess {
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
            [string[]]$Arguments = @('-WsusServer', 'wsus.invalid', '-Port', '8530', '-NoSync', '-DryRun')
        )

        $previousModulePath = $env:PSModulePath
        $previousScenario = $env:WSUS_APPROVER_TEST_SCENARIO
        $previousLogFolder = $env:WSUS_APPROVER_TEST_LOG_FOLDER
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
            $env:WSUS_APPROVER_TEST_SCENARIO = $Scenario
            $env:WSUS_APPROVER_TEST_LOG_FOLDER = $logsPath
            $ErrorActionPreference = 'Continue'
            $stderrPath = Join-Path $script:fixtureRoot 'stderr.txt'
            if ($CheckOutputShape) {
                $wrapperPath = Join-Path $script:fixtureRoot 'CheckOutputShape.ps1'
                @'
param([string]$Target)
. $Target -WsusServer 'wsus.invalid' -Port 8530
$result = @(Invoke-WSUSApprover)
if ($result.Count -ne 1 -or $result[0] -isnot [int]) {
    [Console]::Error.WriteLine(('Unexpected success stream: count={0}; values={1}' -f $result.Count, ($result -join ',')))
    exit 98
}
exit $result[0]
'@ | Set-Content -LiteralPath $wrapperPath -Encoding ASCII
                $output = & $PowerShellPath -NoLogo -NoProfile -File $wrapperPath $script:fixtureScript 2> $stderrPath
            }
            else {
                $output = & $PowerShellPath -NoLogo -NoProfile -File $script:fixtureScript @Arguments 2> $stderrPath
            }
            $processExitCode = $LASTEXITCODE
            $stderr = Get-Content -LiteralPath $stderrPath -Raw -ErrorAction SilentlyContinue
            return [pscustomobject]@{
                ExitCode = $processExitCode
                Output = ((@($output | ForEach-Object { $_.ToString() }) -join "`n") + "`n" + $stderr)
                StandardError = $stderr
                LogFiles = @(Get-ChildItem -LiteralPath $logsPath -File -ErrorAction SilentlyContinue)
            }
        }
        finally {
            $env:PSModulePath = $previousModulePath
            $env:WSUS_APPROVER_TEST_SCENARIO = $previousScenario
            $env:WSUS_APPROVER_TEST_LOG_FOLDER = $previousLogFolder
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

Describe 'WSUS-Approver update deletion safety' {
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

Describe 'WSUS-Approver prerequisite validation and diagnostics' {
    It 'reports the correct code for each unsupported runtime prerequisite' -TestCases @(
        @{ Runtime = @{ IsWindows = $false; Edition = 'Desktop'; Version = [version]'5.1'; Is64Bit = $true }; ExpectedCode = 10 },
        @{ Runtime = @{ IsWindows = $true; Edition = 'Core'; Version = [version]'7.0'; Is64Bit = $true }; ExpectedCode = 11 },
        @{ Runtime = @{ IsWindows = $true; Edition = 'Desktop'; Version = [version]'5.0'; Is64Bit = $true }; ExpectedCode = 12 },
        @{ Runtime = @{ IsWindows = $true; Edition = 'Desktop'; Version = [version]'5.1'; Is64Bit = $false }; ExpectedCode = 13 }
    ) {
        param($Runtime, $ExpectedCode)

        (Test-RuntimePrerequisites -Runtime $Runtime).ExitCode | Should -Be $ExpectedCode
    }

    It 'rejects PowerShell 7 with an actionable diagnostic and exit code 11' {
        $script:powerShell7Path | Should -Not -BeNullOrEmpty
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:powerShell7Path `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot

        $result.ExitCode | Should -Be 11
        $result.Output | Should -Match 'Windows PowerShell Desktop edition'
        $result.Output | Should -Match 'will not relaunch itself'
        $result.LogFiles.Count | Should -Be 1
        $result.LogFiles[0].Length | Should -BeGreaterThan 0
    }

    It 'returns code 14 and remediation when the WSUS module is missing' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot

        $result.ExitCode | Should -Be 14
        $result.Output | Should -Match 'UpdateServices PowerShell module is not installed'
        $result.LogFiles[0].Length | Should -BeGreaterThan 0
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Install the WSUS Administration Console'
    }

    It 'returns code 15 and preserves module import details' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'importFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 15
        $result.Output | Should -Match 'Test module import failure'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Exception details'
    }

    It 'returns code 30 and preserves failed connection details' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'connectionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 30
        $result.Output | Should -Match 'Test WSUS endpoint unavailable'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Test WSUS endpoint unavailable'
    }

    It 'returns code 31 for a verifiable WSUS permission failure' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'permissionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 31
        $result.Output | Should -Match 'Test WSUS access denied'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'no write was used as a permission test'
    }

    It 'returns code 31 when a read-only WSUS permission check is denied' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'readPermissionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 31
        $result.Output | Should -Match 'Test WSUS group-read permission denied'
    }

    It 'returns code 30 when a read-only WSUS connectivity check fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'readConnectionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 30
        $result.Output | Should -Match 'Test WSUS group-read connection failure'
    }

    It 'returns code 40 when synchronization fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'syncFailure' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530')

        $result.ExitCode | Should -Be 40
        $result.Output | Should -Match 'Test synchronization status failure'
    }

    It 'returns code 50 when processing fails before any mutation' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'processingFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 50
        $result.Output | Should -Match 'Test update retrieval failure'
    }

    It 'returns code 51 when processing fails after a mutation was attempted' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'partialFailure' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530')

        $result.ExitCode | Should -Be 51
        $result.Output | Should -Match 'Test second update mutation failed'
        $result.Output | Should -Match 'Some update changes may have completed'
    }

    It 'returns exactly one integer and exits 0 after an approval returns an object' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'approvalSuccess' -ModulePath $script:fixtureModuleRoot -CheckOutputShape

        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'Approving Test security update'
        $result.Output | Should -Match 'Processing complete'

        $process = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'approvalSuccess' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530')
        $process.ExitCode | Should -Be 0
        $process.Output | Should -Match 'Approving Test security update'
    }

    It 'returns exactly one integer and exits 51 when processing fails after an approval' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'approvalFailure' -ModulePath $script:fixtureModuleRoot -CheckOutputShape

        $result.ExitCode | Should -Be 51
        $result.Output | Should -Match 'Approving Test security update'
        $result.Output | Should -Match 'Test failure after successful approval'

        $process = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'approvalFailure' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530')
        $process.ExitCode | Should -Be 51
        $process.Output | Should -Match 'Test failure after successful approval'
    }

    It 'returns exactly one integer when synchronization and declination return objects' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'declineSuccess' -ModulePath $script:fixtureModuleRoot -CheckOutputShape

        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'Starting synchronization'
        $result.Output | Should -Match 'Declining Test IA64 first'
    }

    It 'retains the partial-processing code when a later mutation is denied' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'partialPermissionFailure' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530')

        $result.ExitCode | Should -Be 51
        $result.Output | Should -Match 'Test permission denied during second update mutation'
    }

    It 'returns code 20 for configuration errors that reach the script body' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '0')

        $result.ExitCode | Should -Be 20
        $result.Output | Should -Match 'WSUS server and port configuration is invalid'
    }

    It 'returns code 0 and logs the environment and successful preflight' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 0
        $result.Output | Should -Match 'Processing complete'
        $result.LogFiles.Count | Should -Be 1
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Environment: OS=Microsoft Windows .+; Edition=Desktop; PowerShell=5.1'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Exit code: 0'
    }

    It 'falls back to stderr when persistent log initialization fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot -BlockLogInitialization

        $result.ExitCode | Should -Be 14
        $result.Output | Should -Match 'could not initialize its diagnostic log'
        $result.Output | Should -Match 'Exit code: 14'
    }

    It 'continues on stderr and preserves exit code <ExpectedCode> when an initialized log becomes unwritable' -TestCases @(
        @{ Scenario = 'appendFailureSuccess'; ExpectedCode = 0; ExpectedMessage = 'Processing complete' },
        @{ Scenario = 'appendFailureConnection'; ExpectedCode = 30; ExpectedMessage = 'Test WSUS endpoint unavailable' }
    ) {
        param($Scenario, $ExpectedCode, $ExpectedMessage)

        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario $Scenario -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be $ExpectedCode
        $result.StandardError | Should -Match 'could not continue writing its diagnostic log'
        $result.StandardError | Should -Match $ExpectedMessage
        $result.StandardError | Should -Match ('Exit code: {0}' -f $ExpectedCode)
    }

    It 'removes only matching per-execution logs older than 30 days' {
        $logsPath = Join-Path $script:fixtureRoot 'logs'
        New-Item -ItemType Directory -Path $logsPath -Force | Out-Null
        $old = Join-Path $logsPath 'wsus-approver_20200101_010203_123_0123456789abcdef0123456789abcdef.log'
        $recent = Join-Path $logsPath 'wsus-approver_20200101_010203_123_1123456789abcdef0123456789abcdef.log'
        $unrelated = Join-Path $logsPath 'wsus-approver_notes.log'
        $legacy = Join-Path $logsPath 'wsus-approver_Monday_1AM.Log'
        foreach ($path in @($old, $recent, $unrelated, $legacy)) {
            Set-Content -LiteralPath $path -Value 'test'
            (Get-Item -LiteralPath $path).LastWriteTimeUtc = [DateTime]::UtcNow.AddDays(-31)
        }
        (Get-Item -LiteralPath $recent).LastWriteTimeUtc = [DateTime]::UtcNow.AddDays(-29)

        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot -KeepLogs

        $result.ExitCode | Should -Be 0
        Test-Path -LiteralPath $old | Should -BeFalse
        Test-Path -LiteralPath $recent | Should -BeTrue
        Test-Path -LiteralPath $unrelated | Should -BeTrue
        Test-Path -LiteralPath $legacy | Should -BeTrue
    }

    It 'reports cleanup failures without replacing the primary failure or exit code' {
        $logsPath = Join-Path $script:fixtureRoot 'logs'
        New-Item -ItemType Directory -Path $logsPath -Force | Out-Null
        $lockedLog = Join-Path $logsPath 'wsus-approver_20200101_010203_123_2123456789abcdef0123456789abcdef.log'
        Set-Content -LiteralPath $lockedLog -Value 'test'
        (Get-Item -LiteralPath $lockedLog).LastWriteTimeUtc = [DateTime]::UtcNow.AddDays(-31)
        $lock = [System.IO.File]::Open($lockedLog, 'Open', 'Read', 'Read')
        try {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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

    It 'distinguishes native parameter binding errors that happen before logging' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', 'not-a-port')

        $result.ExitCode | Should -Not -Be 0
        $result.Output | Should -Match 'ParameterArgumentTransformationError'
        $result.LogFiles.Count | Should -Be 0
    }
}
