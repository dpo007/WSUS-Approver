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

    switch ($env:WSUS_APPROVER_TEST_SCENARIO) {
        'connectionFailure' {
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
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name StartSynchronization -Value {}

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

        if ($env:WSUS_APPROVER_TEST_SCENARIO -in @('partialFailure', 'partialPermissionFailure') -and $script:getUpdatesCallCount -eq 1) {
            $firstUpdate = [pscustomobject]@{ Title = 'Test IA64 first'; LegacyName = ''; IsBeta = $false; IsSuperseded = $false; PublicationState = 'Published'; IsApproved = $false; IsWsusInfrastructureUpdate = $false; UpdateClassificationTitle = ''; RequiresLicenseAgreementAcceptance = $false; IsDeclined = $false }
            $firstUpdate | Add-Member -MemberType ScriptMethod -Name Decline -Value { $this.IsDeclined = $true }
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
            [string[]]$Arguments = @('-WsusServer', 'wsus.invalid', '-Port', '8530', '-NoSync', '-DryRun')
        )

        $previousModulePath = $env:PSModulePath
        $previousScenario = $env:WSUS_APPROVER_TEST_SCENARIO
        $previousErrorActionPreference = $ErrorActionPreference
        try {
            $logsPath = Join-Path $script:fixtureRoot 'logs'
            if (Test-Path -LiteralPath $logsPath) {
                Remove-Item -LiteralPath $logsPath -Recurse -Force
            }
            if ($BlockLogInitialization) {
                Set-Content -LiteralPath $logsPath -Value 'not a directory' -Encoding ASCII
            }

            $env:PSModulePath = $ModulePath
            $env:WSUS_APPROVER_TEST_SCENARIO = $Scenario
            $ErrorActionPreference = 'Continue'
            $output = & $PowerShellPath -NoLogo -NoProfile -File $script:fixtureScript @Arguments 2>&1
            $processExitCode = $LASTEXITCODE
            return [pscustomobject]@{
                ExitCode = $processExitCode
                Output = @($output | ForEach-Object { $_.ToString() }) -join "`n"
                LogFiles = @(Get-ChildItem -LiteralPath $logsPath -File -ErrorAction SilentlyContinue)
            }
        }
        finally {
            $env:PSModulePath = $previousModulePath
            $env:WSUS_APPROVER_TEST_SCENARIO = $previousScenario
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

    It 'does not query unused subscription categories or classifications' {
        $unusedQueries = $scriptAst.FindAll({
            param($node)

            $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                $node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and
                $node.Member.Value -in @('GetUpdateCategories', 'GetUpdateClassifications')
        }, $true)

        $unusedQueries | Should -BeNullOrEmpty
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
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Environment: OS=True; Edition=Desktop; PowerShell=5.1'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Exit code: 0'
    }

    It 'falls back to stderr when persistent log initialization fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot -BlockLogInitialization

        $result.ExitCode | Should -Be 14
        $result.Output | Should -Match 'could not initialize its diagnostic log'
        $result.Output | Should -Match 'Exit code: 14'
    }

    It 'distinguishes native parameter binding errors that happen before logging' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', 'not-a-port')

        $result.ExitCode | Should -Not -Be 0
        $result.Output | Should -Match 'Cannot\s+process argument transformation'
        $result.LogFiles.Count | Should -Be 0
    }
}
