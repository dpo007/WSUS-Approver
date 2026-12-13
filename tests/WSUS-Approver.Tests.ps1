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

$script:statusCalls = 0
$script:historyCalls = 0

function Write-TestOperation {
    param([string]$Name)
    [System.IO.File]::AppendAllText(
        $env:WSUS_APPROVER_TEST_OPERATIONS,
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
        Write-TestOperation 'status'
        $script:statusCalls++
        if (($env:WSUS_APPROVER_TEST_SCENARIO -eq 'deadlineInitialStatus' -and $script:statusCalls -eq 1) -or
            ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'deadlineStartStatus' -and $script:statusCalls -eq 2) -or
            ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'deadlinePollStatus' -and $script:statusCalls -eq 3)) {
            # Simulate the deadline passing during this API call, without waiting.
            $env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED = '1'
        }
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'syncFailure') {
            throw [System.Exception]::new('Test synchronization status failure')
        }

        if ($env:WSUS_APPROVER_TEST_SCENARIO -in @('alreadyRunning', 'alreadyStopping', 'staleCanceled') -and $script:statusCalls -eq 1) {
            if ($env:WSUS_APPROVER_TEST_SCENARIO -in @('alreadyStopping', 'staleCanceled')) {
                return 'Stopping'
            }
            return 'Running'
        }

        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'raceDuringAuthorization' -and $script:statusCalls -eq 2) {
            return 'Running'
        }

        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'syncPoll') {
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
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'deadlineStartCall') {
            $env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED = '1'
        }
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'startFailure') {
            throw [System.Exception]::new('Test synchronization start failure')
        }
        return [pscustomobject]@{ Result = 'synchronization started' }
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetLastSynchronizationInfo -Value {
        Write-TestOperation 'history'
        $script:historyCalls++
        if (($env:WSUS_APPROVER_TEST_SCENARIO -eq 'deadlineBaselineHistory' -and $script:historyCalls -eq 1) -or
            ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'deadlineResultHistory' -and $script:historyCalls -eq 2)) {
            $env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED = '1'
        }
        $id = '11111111-1111-1111-1111-111111111111'
        $result = 'Succeeded'
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'staleCanceled') {
            $result = 'Canceled'
        }
        if ($script:historyCalls -gt 1) {
            if ($env:WSUS_APPROVER_TEST_SCENARIO -ne 'staleCanceled') {
                $id = '22222222-2222-2222-2222-222222222222'
            }
            switch ($env:WSUS_APPROVER_TEST_SCENARIO) {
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
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'categoryReadFailure') {
            throw [System.Exception]::new('Test selected category read failure')
        }
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'nullSelections') {
            return $null
        }
        # The documented API returns a collection, including when empty.
        return ,@()
    }
    $script:testSubscription | Add-Member -MemberType ScriptMethod -Name GetUpdateClassifications -Value {
        Write-TestOperation 'selectedClassifications'
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'classificationPermissionFailure') {
            throw [System.UnauthorizedAccessException]::new('Test classification access denied')
        }
        return ,@()
    }

    $server = New-Object PSObject
    $server | Add-Member -MemberType ScriptMethod -Name GetSubscription -Value {
        Write-TestOperation 'subscription'
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'readPermissionFailure') {
            throw [System.UnauthorizedAccessException]::new('Test WSUS subscription-read permission denied')
        }
        if ($env:WSUS_APPROVER_TEST_SCENARIO -eq 'readConnectionFailure') {
            throw [System.Exception]::new('Test WSUS subscription-read connection failure')
        }

        return $script:testSubscription
    }
    $server | Add-Member -MemberType ScriptMethod -Name GetUpdates -Value {
        Write-TestOperation 'GetUpdates'
        throw 'Update processing must remain gated'
    }

    return $server
}

Export-ModuleMember -Function Get-WsusServer, Start-Sleep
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
            [switch]$CheckEmptyLanguages,
            [switch]$CheckTimeout,
            [switch]$CheckSimulatedDeadline,
            [switch]$CheckWhatIfOutput,
            [switch]$CheckAuthorizationDeadline,
            [switch]$CheckDeadlineDuringAttemptLog,
            [switch]$CheckConfirmPreference,
            [switch]$NoSyncForDeadline,
            [switch]$CheckPartialFailure,
            [string[]]$Responses = @(),
            [string[]]$Arguments = @('-WsusServer', 'wsus.invalid', '-Port', '8530', '-AllowedCategories', 'X64', '-NoSync')
        )

        $previousModulePath = $env:PSModulePath
        $previousScenario = $env:WSUS_APPROVER_TEST_SCENARIO
        $previousLogFolder = $env:WSUS_APPROVER_TEST_LOG_FOLDER
        $previousOperations = $env:WSUS_APPROVER_TEST_OPERATIONS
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
            $env:WSUS_APPROVER_TEST_OPERATIONS = Join-Path $script:fixtureRoot 'operations.txt'
            if (Test-Path -LiteralPath $env:WSUS_APPROVER_TEST_OPERATIONS) {
                Remove-Item -LiteralPath $env:WSUS_APPROVER_TEST_OPERATIONS -Force
            }
            $ErrorActionPreference = 'Continue'
            $stderrPath = Join-Path $script:fixtureRoot 'stderr.txt'
            $launchPath = $script:fixtureScript
            $launchArguments = $Arguments
            if ($CheckOutputShape -or $CheckEmptyLanguages -or $CheckTimeout -or $CheckSimulatedDeadline -or
                $CheckWhatIfOutput -or $CheckAuthorizationDeadline -or $CheckDeadlineDuringAttemptLog -or
                $CheckConfirmPreference -or $CheckPartialFailure) {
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
    $env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED = '0'
    $deadlineImplementation = ${function:Assert-SynchronizationDeadline}
    function Assert-SynchronizationDeadline {
        param($Timer, [timespan]$Timeout)
        if ($env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED -eq '1') {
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
            $env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED = '1'
        }
    }
}
if ($Mode -in @('deadline', 'deadlineNoSync')) {
    $env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED = '0'
    $deadlineImplementation = ${function:Assert-SynchronizationDeadline}
    function Assert-SynchronizationDeadline {
        param($Timer, [timespan]$Timeout)
        if ($env:WSUS_APPROVER_TEST_DEADLINE_EXPIRED -eq '1') {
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
$result = @(Invoke-WSUSApprover)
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
                Operations = @(Get-Content -LiteralPath $env:WSUS_APPROVER_TEST_OPERATIONS -ErrorAction SilentlyContinue)
                LogFiles = @(Get-ChildItem -LiteralPath $logsPath -File -ErrorAction SilentlyContinue)
            }
        }
        finally {
            $env:PSModulePath = $previousModulePath
            $env:WSUS_APPROVER_TEST_SCENARIO = $previousScenario
            $env:WSUS_APPROVER_TEST_LOG_FOLDER = $previousLogFolder
            $env:WSUS_APPROVER_TEST_OPERATIONS = $previousOperations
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

    Describe 'WSUS-Approver parameter policy' {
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

        It 'rejects upgrade authorization without auto-approval' {
            { Get-EffectivePolicy -Categories @('X64') -Languages @() -Upgrades } | Should -Throw '*requires AutoApprove*'
        }

        It 'fails a no-argument invocation noninteractively before WSUS calls' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', $Category)

            $result.ExitCode | Should -Be 20
            $result.Operations.Count | Should -Be 0
        }

        It 'rejects incompatible upgrade options before WSUS calls' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-Port', $Port, '-NoSync')

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Match ('port={0};' -f $Port)
        }

        It 'rejects ports above the valid range before WSUS calls' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-Port', '65536')

            $result.ExitCode | Should -Be 20
            $result.Operations.Count | Should -Be 0
        }

        It 'rejects obsolete or unsupported parameter <Parameter> through native parameter binding' -TestCases @(
            @{ Parameter = '-DryRun' },
            @{ Parameter = '-DeclineOnly' },
            @{ Parameter = '-UnknownOption' }
        ) {
            param($Parameter)

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', $Parameter)

            $result.ExitCode | Should -Be 1
            $result.Output | Should -Match ('parameter cannot be found that matches parameter name ''{0}''' -f $Parameter.TrimStart('-'))
            $result.Operations.Count | Should -Be 0
            $result.LogFiles.Count | Should -Be 0
        }

        It 'rejects a non-numeric port through native parameter binding before diagnostics initialize' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-Port', 'not-a-port')

            $result.ExitCode | Should -Be 1
            $result.Output | Should -Match 'ParameterArgumentTransformationError'
            $result.Output | Should -Match 'Port'
            $result.Operations.Count | Should -Be 0
            $result.LogFiles.Count | Should -Be 0
        }

        It 'uses native abbreviation rules for common and public parameters' {
            $whatIfResult = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatI')

            $whatIfResult.ExitCode | Should -Be 50
            $whatIfResult.Operations | Should -Not -Contain 'start'
            $whatIfResult.Output | Should -Match 'Skipped operation \(WhatIf\)'

            $serverAbbreviationResult = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-W', 'wsus.invalid', '-NoSync')

            $serverAbbreviationResult.ExitCode | Should -Be 50
            $serverAbbreviationResult.Output | Should -Match 'server=wsus.invalid'
        }

        It 'logs normalized effective configuration and defaults' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'x64', '-AllowedLanguages', 'EN-US', '-NoSync')

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Match 'categories=X64; languages=en-us'
            $result.Output | Should -Match 'synchronization=False; policy declination=enabled but unavailable; auto-approval=False; upgrades=False; reevaluation=False'
            Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'categories=X64; languages=en-us'
        }

        It 'logs the default languages and explicitly empty language policy distinctly' {
            $default = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot
            $default.Output | Should -Match 'languages=en-us, en-gb'

            $unrestricted = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckEmptyLanguages
            $unrestricted.ExitCode | Should -Be 50
            $unrestricted.Output | Should -Match 'languages=all languages'
        }

        It 'rejects unimplemented operation <Option> without starting synchronization' -TestCases @(
            @{ Option = '-AutoApprove'; Options = @('-AutoApprove') },
            @{ Option = '-AutoApprove -IncludeUpgrades'; Options = @('-AutoApprove', '-IncludeUpgrades') },
            @{ Option = '-ReevaluateDeclined'; Options = @('-ReevaluateDeclined') }
        ) {
            param($Option, $Options)

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments (@('-AllowedCategories', 'X64') + $Options)

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Match 'not implemented'
            $result.Operations.Count | Should -Be 0
        }
    }

    Describe 'WSUS-Approver synchronization workflow' {
        It 'starts synchronization by default and checks a new successful result before the policy gate' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 50
            $result.Operations | Should -Contain 'start'
            $result.Operations | Should -Not -Contain 'GetUpdates'
            $result.Output | Should -Match 'Proposed operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Authorized operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Attempting operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Synchronization completed successfully'
            $result.Output | Should -Not -Match 'Are you sure'
            $result.Output | Should -Match 'policy declination=enabled but unavailable'
            ($result.Operations -join ',') | Should -Be 'subscription,status,history,status,start,status,history,subscription,selectedCategories,selectedClassifications'
        }

        It 'supports native WhatIf, reports the existing-catalogue limitation, and never starts synchronization' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf')

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Match 'What if: Performing the operation'
            $result.Output | Should -Match 'Skipped operation \(WhatIf\)'
            $result.Output | Should -Match 'current WSUS catalogue'
            $result.Output | Should -Match 'Policy simulation is not implemented'
            $result.Output | Should -Not -Match 'Synchronization completed successfully'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
            $result.Operations | Should -Not -Contain 'GetUpdates'

            $log = Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw
            $log | Should -Match 'Proposed operation: Start WSUS synchronization'
            $log | Should -Match 'Skipped operation \(WhatIf\)'
            $log | Should -Not -Match 'Attempting operation: Start WSUS synchronization'
        }

        It 'continues local diagnostic logging and retention under WhatIf' {
            $logsPath = Join-Path $script:fixtureRoot 'logs'
            $null = New-Item -ItemType Directory -Path $logsPath -Force
            $expiredLogPath = Join-Path $logsPath (
                'wsus-approver_20200101_000000_000_{0}.log' -f [guid]::Empty.ToString('N')
            )
            [System.IO.File]::WriteAllText($expiredLogPath, 'expired')
            [System.IO.File]::SetLastWriteTimeUtc($expiredLogPath, [DateTime]::UtcNow.AddDays(-31))

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -KeepLogs `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf', '-NoSync')

            $result.ExitCode | Should -Be 50
            (Test-Path -LiteralPath $expiredLogPath) | Should -BeFalse
            @($result.LogFiles | Where-Object { $_.Length -gt 0 }).Count | Should -BeGreaterThan 0
            $result.Output | Should -Not -Match 'What if: Performing the operation'
        }

        It 'does not request synchronization when WhatIf is combined with NoSync' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf', '-NoSync')

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Match 'Skipped operation \(NoSync\)'
            $result.Output | Should -Not -Match 'What if: Performing the operation'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'history'
        }

        It 'does not prompt for a synchronization that NoSync did not request' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync', '-Confirm')

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Match 'Skipped operation \(NoSync\)'
            $result.Output | Should -Not -Match 'Are you sure'
            $result.Output | Should -Not -Match 'What if: Performing the operation'
            $result.Operations | Should -Not -Contain 'start'
        }

        It 'does not start or stop an already-running synchronization under WhatIf' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'alreadyRunning' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-WhatIf')

            $result.ExitCode | Should -Be 50
            $result.Operations | Should -Not -Contain 'start'
            $result.Output | Should -Match 'Synchronization is already Running; waiting without starting another'
            $result.Output | Should -Match 'Observed synchronization completed successfully'
            $result.Output | Should -Not -Match 'Skipped operation \(WhatIf\)'
        }

        It 'starts synchronization after native confirmation is accepted' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Responses @('Y') `
                -Arguments @('-AllowedCategories', 'X64', '-Confirm')

            $result.ExitCode | Should -Be 50
            $result.Operations | Should -Contain 'start'
            $result.Output | Should -Match 'Authorized operation: Start WSUS synchronization'
            $result.Output | Should -Match 'Synchronization completed successfully'
        }

        It 'logs a declined native confirmation as skipped and never waits for a sync that was not started' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -Responses @('N') `
                -Arguments @('-AllowedCategories', 'X64', '-Confirm')

            $result.ExitCode | Should -Be 50
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
            $result.Output | Should -Match 'Skipped operation \(confirmation declined\)'
            $result.Output | Should -Not -Match 'Attempting operation: Start WSUS synchronization'
            $result.Output | Should -Not -Match 'Synchronization completed successfully'
        }

        It 'honors a lower ConfirmPreference without requiring the Confirm switch' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -CheckConfirmPreference -Responses @('Y')

            $result.ExitCode | Should -Be 50
            $result.Operations | Should -Contain 'start'
            $result.Output | Should -Match 'Authorized operation: Start WSUS synchronization'
            $result.Output | Should -Not -Match 'Unexpected success stream'
        }

        It 'keeps native WhatIf messages out of the function integer return value' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckWhatIfOutput

            $result.ExitCode | Should -Be 50
            $result.Output | Should -Not -Match 'Unexpected success stream'
            $result.Operations | Should -Not -Contain 'start'
        }

        It 'enforces the synchronization deadline if it expires during confirmation' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
                -CheckAuthorizationDeadline -Responses @('Y')

            $result.ExitCode | Should -Be 41
            $result.Output | Should -Match 'Synchronization did not complete within two hours'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'sleep'
        }

        It 'rechecks the deadline after attempt logging and before the synchronization write' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'syncPoll' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64')

            $result.ExitCode | Should -Be 50
            @($result.Operations | Where-Object { $_ -eq 'sleep' }).Count | Should -Be 2
            $result.Output | Should -Match 'Synchronization completed successfully'
        }

        It 'waits for an existing synchronization without starting another when NoSync is <Skip>' -TestCases @(
            @{ Skip = $false; Arguments = @('-AllowedCategories', 'X64') },
            @{ Skip = $true; Arguments = @('-AllowedCategories', 'X64', '-NoSync') }
        ) {
            param($Skip, $Arguments)

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'alreadyRunning' -ModulePath $script:fixtureModuleRoot -Arguments $Arguments

            $result.ExitCode | Should -Be 50
            $result.Operations | Should -Not -Contain 'start'
            $result.Output | Should -Match 'already Running'
            $result.Output | Should -Match 'Observed synchronization completed successfully'
            if ($Skip) {
                $result.Output | Should -Match 'Skipped operation \(NoSync\)'
            }
        }

        It 'does not start a sync that begins while native confirmation is pending' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'raceDuringAuthorization' -ModulePath $script:fixtureModuleRoot `
                -Responses @('Y') `
                -Arguments @('-AllowedCategories', 'X64', '-Confirm')

            $result.ExitCode | Should -Be 50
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

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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

            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
                -Scenario 'staleCanceled' -ModulePath $script:fixtureModuleRoot `
                -Arguments @('-AllowedCategories', 'X64', '-NoSync')

            $result.ExitCode | Should -Be 40
            $result.Output | Should -Match 'Could not verify the observed synchronization'
            $result.Output | Should -Match 'history result is Canceled'
            $result.Operations | Should -Not -Contain 'start'
            $result.Operations | Should -Not -Contain 'GetUpdates'
        }

        It 'preserves a synchronization start exception and never processes updates' {
            $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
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

        It 'temporarily prohibits update mutation calls during the transition' {
            # Replace this blanket guard with authorization tests when legitimate
            # update writes are implemented. The separate deletion guard remains.
            $mutationCalls = $scriptAst.FindAll({
                param($node)

                $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                    $node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and
                    $node.Member.Value -in @('Decline', 'Approve', 'AcceptLicenseAgreement', 'DeleteUpdate')
            }, $true)

            $mutationCalls | Should -BeNullOrEmpty
        }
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
        $result.Output | Should -Match 'Test WSUS subscription-read permission denied'
    }

    It 'returns code 30 when a read-only WSUS connectivity check fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'readConnectionFailure' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 30
        $result.Output | Should -Match 'Test WSUS subscription-read connection failure'
    }

    It 'returns code 40 when synchronization fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'syncFailure' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '8530', '-AllowedCategories', 'X64')

        $result.ExitCode | Should -Be 40
        $result.Output | Should -Match 'Test synchronization status failure'
        $result.Operations | Should -Not -Contain 'GetUpdates'
    }

    It 'returns code 50 when policy processing is unavailable' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 50
        $result.Output | Should -Match 'Read subscription selections: 0 product categories and 0 classifications'
        $result.Output | Should -Match 'Policy-based update processing and policy simulation are not implemented'
        $result.Operations | Should -Not -Contain 'GetUpdates'
        $result.Operations | Should -Not -Contain 'start'
        $result.Operations | Should -Not -Contain 'history'
    }

    It 'reports subscription metadata problem <Scenario> without processing updates' -TestCases @(
        @{ Scenario = 'categoryReadFailure'; Code = 50; Message = 'Test selected category read failure' },
        @{ Scenario = 'classificationPermissionFailure'; Code = 31; Message = 'Test classification access denied' },
        @{ Scenario = 'nullSelections'; Code = 50; Message = 'did not return both subscription selection collections' }
    ) {
        param($Scenario, $Code, $Message)

        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario $Scenario -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be $Code
        $result.Output | Should -Match $Message
        $result.Output | Should -Not -Match 'Read subscription selections:'
        $result.Operations | Should -Not -Contain 'GetUpdates'
        $result.Operations | Should -Not -Contain 'start'
    }

    It 'returns exactly one integer even when synchronization returns an object' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckOutputShape

        $result.ExitCode | Should -Be 50
        $result.Output | Should -Match 'Proposed operation: Start WSUS synchronization'
        $result.Output | Should -Not -Match 'Unexpected success stream'
    }

    Describe 'Subscription eligibility' {
        BeforeAll {
            if (-not ('Microsoft.UpdateServices.Administration.WsusObjectNotFoundException' -as [type])) {
                # Exercise the documented exception type without requiring the WSUS assembly.
                Add-Type -TypeDefinition @'
namespace Microsoft.UpdateServices.Administration {
    public class WsusObjectNotFoundException : System.Exception {
        public WsusObjectNotFoundException(string message) : base(message) { }
        public WsusObjectNotFoundException(string message, System.Exception cause) : base(message, cause) { }
    }
}
'@
            }

            function New-TestCategory {
                param([guid]$Id, [string]$Type = 'Product', [string]$Title = 'Shared title', $Parent)

                $category = [pscustomobject]@{ Id = $Id; Type = $Type; Title = $Title; Parent = $Parent }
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
                    [string]$Title,
                    [string]$LegacyName,
                    [string]$Source = 'MicrosoftUpdate',
                    [string[]]$Articles = @()
                )

                $knowledgeBase = New-Object System.Collections.Specialized.StringCollection
                $knowledgeBase.AddRange($Articles)
                $update = [pscustomobject]@{
                    Id = [pscustomobject]@{ UpdateId = [guid]'50000000-0000-0000-0000-000000000009'; RevisionNumber = 201 }
                    Categories = $Products
                    Classification = $Classification
                    IsWsusInfrastructureUpdate = $Infrastructure
                    Title = $Title
                    LegacyName = $LegacyName
                    UpdateSource = $Source
                    KnowledgebaseArticles = $knowledgeBase
                    BundledUpdates = @()
                }
                $update | Add-Member ScriptMethod GetUpdateCategories { return ,$this.Categories }
                $update | Add-Member ScriptMethod GetUpdateClassification { return $this.Classification }
                $update | Add-Member ScriptMethod GetRelatedUpdates {
                    param($Relationship)

                    if ($Relationship -ne 'UpdatesBundledByThisUpdate') {
                        throw "Unexpected fixture relationship: $Relationship"
                    }
                    return ,$this.BundledUpdates
                }
                return $update
            }

            function Get-TestSubscriptionFinding {
                param($Selection, $Classification, [object[]]$Products = @(), $Infrastructure = $false)

                $update = New-TestUpdate -Classification $Classification -Products $Products -Infrastructure $Infrastructure
                $metadata = Get-WsusUpdateSubscriptionMetadata -Update $update -Selection $Selection
                return Get-SubscriptionEligibility -Selection $Selection -Metadata $metadata
            }

            function New-TestFailingUpdate {
                param([string]$Read, [System.Exception]$Failure)

                $category = New-TestCategory -Id $product.Id -Parent $family
                $update = New-TestUpdate -Classification $security -Products $category
                if ($Read -eq 'classification') {
                    $update | Add-Member NoteProperty ReadError $Failure
                    $update | Add-Member ScriptMethod GetUpdateClassification { throw $this.ReadError } -Force
                }
                elseif ($Read -eq 'product associations') {
                    $update | Add-Member NoteProperty ReadError $Failure
                    $update | Add-Member ScriptMethod GetUpdateCategories { throw $this.ReadError } -Force
                }
                else {
                    $category | Add-Member NoteProperty ReadError $Failure
                    $category | Add-Member ScriptMethod GetParentUpdateCategory { throw $this.ReadError } -Force
                }

                return $update
            }

            $company = New-TestCategory -Id '50000000-0000-0000-0000-000000000001' -Type Company
            $family = New-TestCategory -Id '50000000-0000-0000-0000-000000000002' -Type ProductFamily -Parent $company
            $otherFamily = New-TestCategory -Id '50000000-0000-0000-0000-000000000003' -Type ProductFamily -Parent $company
            $product = New-TestCategory -Id '50000000-0000-0000-0000-000000000004' -Parent $family
            $otherProduct = New-TestCategory -Id '50000000-0000-0000-0000-000000000005' -Parent $otherFamily
            $thirdProduct = New-TestCategory -Id '50000000-0000-0000-0000-000000000006' -Parent $otherFamily
            $security = [pscustomobject]@{ Id = [guid]'50000000-0000-0000-0000-000000000007'; Title = 'Security Updates' }
            $otherClassification = [pscustomobject]@{ Id = [guid]'50000000-0000-0000-0000-000000000008'; Title = 'Security Updates' }
            $selected = New-TestSelection -Categories $product -Classifications $security
        }

        It 'requires both selections (product selected=<ProductSelected>, classification selected=<ClassSelected>)' -TestCases @(
            @{ ProductSelected = $true; ClassSelected = $true; Status = 'Eligible' },
            @{ ProductSelected = $true; ClassSelected = $false; Status = 'Ineligible' },
            @{ ProductSelected = $false; ClassSelected = $true; Status = 'Ineligible' },
            @{ ProductSelected = $false; ClassSelected = $false; Status = 'Ineligible' }
        ) {
            param($ProductSelected, $ClassSelected, $Status)

            $associated = if ($ProductSelected) { $product } else { $otherProduct }
            $classification = if ($ClassSelected) { $security } else { $otherClassification }
            $finding = Get-TestSubscriptionFinding -Selection $selected -Classification $classification -Products $associated

            $finding.Status | Should -Be $Status
            $finding.Evidence.ClassificationId | Should -Be $classification.Id
            $finding.Evidence.MatchedCategoryIds.Count | Should -Be ([int]$ProductSelected)
        }

        It 'matches a shared update if at least one associated product is selected' {
            $finding = Get-TestSubscriptionFinding -Selection $selected -Classification $security -Products @($otherProduct, $product)

            $finding.Status | Should -Be 'Eligible'
            $finding.Evidence.MatchedCategoryIds | Should -Be $product.Id
            $finding.Evidence.ProductPaths.Count | Should -Be 2
        }

        It 'excludes a historical shared update when neither associated product is still selected' {
            $finding = Get-TestSubscriptionFinding -Selection $selected -Classification $security -Products @($otherProduct, $thirdProduct)

            $finding.Status | Should -Be 'Ineligible'
            $finding.Reasons | Should -Contain 'No selected product match was established.'
        }

        It 'matches legitimate descendants but not a different family with the same title' {
            $selection = New-TestSelection -Categories $family -Classifications $security

            $matched = Get-TestSubscriptionFinding -Selection $selection -Classification $security -Products $product
            $matched.Status | Should -Be 'Eligible'
            $matched.Evidence.MatchedCategoryIds | Should -Be $family.Id
            (Get-TestSubscriptionFinding -Selection $selection -Classification $security -Products $otherProduct).Status |
                Should -Be 'Ineligible'
        }

        It 'matches a selected company through its product family' {
            $selection = New-TestSelection -Categories $company -Classifications $security
            $finding = Get-TestSubscriptionFinding -Selection $selection -Classification $security -Products $product

            $finding.Status | Should -Be 'Eligible'
            $finding.Evidence.MatchedCategoryIds | Should -Be $company.Id
        }

        It 'preserves conflicting ancestors for the same product identity even with a known classification mismatch' {
            $selection = New-TestSelection -Categories $family -Classifications $security
            $conflicting = New-TestCategory -Id $product.Id -Parent $otherFamily
            $finding = Get-TestSubscriptionFinding -Selection $selection -Classification $otherClassification `
                -Products @($product, $conflicting)

            $finding.Status | Should -Be 'Indeterminate'
            $finding.Reasons | Should -Contain 'Classification is not selected.'
            $finding.Reasons | Should -Contain ('Product hierarchy conflicts for category {0}.' -f $product.Id)
        }

        It 'preserves an association lacking required ancestry alongside a known product match' {
            $selection = New-TestSelection -Categories $family -Classifications $security
            $orphan = New-TestCategory -Id $otherProduct.Id
            $finding = Get-TestSubscriptionFinding -Selection $selection -Classification $security -Products @($product, $orphan)

            $finding.Status | Should -Be 'Indeterminate'
            $finding.Evidence.MatchedCategoryIds | Should -Be $family.Id
            $finding.Reasons | Should -Contain 'A product association has missing or contradictory category identity or ancestry.'
        }

        It 'does not mistake a product with the selected family GUID for a family match' {
            $selection = New-TestSelection -Categories $family -Classifications $security
            $contradiction = New-TestCategory -Id $family.Id -Parent $family

            (Get-TestSubscriptionFinding -Selection $selection -Classification $security -Products $contradiction).Status |
                Should -Be 'Indeterminate'
        }

        It 'distinguishes a verified empty selection from unavailable associations' {
            $emptySelection = New-TestSelection
            $finding = Get-TestSubscriptionFinding -Selection $emptySelection -Classification $security -Products $product
            $finding.Status | Should -Be 'Ineligible'

            $noProducts = Get-TestSubscriptionFinding -Selection $emptySelection -Classification $security
            $noProducts.Status | Should -Be 'Indeterminate'
            $noProducts.Reasons | Should -Contain 'No product associations were resolved.'
        }

        It 'preserves missing or unresolved classification and product identities' {
            $productWithoutId = New-TestCategory -Id ([guid]::Empty)
            $finding = Get-TestSubscriptionFinding -Selection $selected -Classification $null -Products $productWithoutId

            $finding.Status | Should -Be 'Indeterminate'
            $finding.Reasons | Should -Contain 'Classification identity is missing or unresolved.'
            $finding.Reasons | Should -Contain 'A product association has missing or contradictory category identity or ancestry.'
            $finding.Evidence.MissingObject | Should -BeNullOrEmpty
        }

        It 'preserves a confirmed missing object while reading <Read>' -TestCases @(
            @{ Read = 'classification' },
            @{ Read = 'product associations' },
            @{ Read = 'product category ancestry' }
        ) {
            param($Read)

            $failure = [Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture object no longer exists')
            $selection = New-TestSelection -Categories $family -Classifications $security
            $update = New-TestFailingUpdate -Read $Read -Failure $failure
            $metadata = Get-WsusUpdateSubscriptionMetadata -Update $update -Selection $selection
            $finding = Get-SubscriptionEligibility -Selection $selection -Metadata $metadata

            $finding.Status | Should -Be 'Indeterminate'
            $finding.Reasons | Should -Contain ('A WSUS object was not found while reading {0}; preserve for review.' -f $Read)
            $finding.Evidence.MissingObject.Read | Should -Be $Read
            $finding.Evidence.MissingObject.Message | Should -Be $failure.Message
        }

        It 'propagates systemic or unrelated failures while reading <Read>' -TestCases @(
            @{ Read = 'classification'; Kind = 'permission' },
            @{ Read = 'product associations'; Kind = 'transport' },
            @{ Read = 'product category ancestry'; Kind = 'unrelated' },
            @{ Read = 'product category ancestry'; Kind = 'wrapped transport' }
        ) {
            param($Read, $Kind)

            $failure = switch ($Kind) {
                'permission' { [UnauthorizedAccessException]::new('Fixture access denied') }
                'transport' { [System.Net.WebException]::new('Fixture connection failed') }
                'unrelated' { [InvalidOperationException]::new('Object not found is only message text') }
                'wrapped transport' {
                    [Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new(
                        'Fixture misleading outer exception', [System.Net.WebException]::new('Fixture connection failed')
                    )
                }
            }
            $selection = New-TestSelection -Categories $family -Classifications $security
            $update = New-TestFailingUpdate -Read $Read -Failure $failure
            $caught = try {
                Get-WsusUpdateSubscriptionMetadata -Update $update -Selection $selection
            }
            catch {
                $_
            }

            [object]::ReferenceEquals($caught.Exception.GetBaseException(), $failure.GetBaseException()) | Should -BeTrue
        }

        It 'does not silently discard an invalid entry in a subscription selection' {
            $category = New-TestCategory -Id ([guid]::Empty)
            { New-TestSelection -Categories $category -Classifications $security } | Should -Throw '*invalid selected product category*'
        }

        It 'preserves infrastructure status <Case> rather than granting an exception' -TestCases @(
            @{ Case = 'confirmed'; Infrastructure = $true; Reason = 'WSUS infrastructure update; preserve for review.' },
            @{ Case = 'unknown'; Infrastructure = $null; Reason = 'WSUS infrastructure status is unknown; preserve for review.' },
            @{ Case = 'unexpectedly string-valued'; Infrastructure = 'False'; Reason = 'WSUS infrastructure status is unknown; preserve for review.' }
        ) {
            param($Case, $Infrastructure, $Reason)

            $finding = @(Get-TestSubscriptionFinding -Selection $selected -Classification $security `
                -Products $product -Infrastructure $Infrastructure)

            $finding.Count | Should -Be 1
            $finding[0].Status | Should -Be 'Indeterminate'
            $finding[0].Reasons | Should -Contain $Reason
            $finding[0].Reasons | Should -Contain 'Classification is selected.'
        }

        Describe 'Combined category eligibility' {
            It 'composes subscription <Subscription> and category <Category> as <Expected>' -TestCases @(
                @{ Subscription = 'Eligible'; Category = 'Eligible'; Expected = 'Eligible' },
                @{ Subscription = 'Ineligible'; Category = 'Eligible'; Expected = 'Ineligible' },
                @{ Subscription = 'Eligible'; Category = 'Ineligible'; Expected = 'Ineligible' },
                @{ Subscription = 'Ineligible'; Category = 'Ineligible'; Expected = 'Ineligible' },
                @{ Subscription = 'Eligible'; Category = 'Indeterminate'; Expected = 'Indeterminate' },
                @{ Subscription = 'Indeterminate'; Category = 'Eligible'; Expected = 'Indeterminate' },
                @{ Subscription = 'Ineligible'; Category = 'Indeterminate'; Expected = 'Indeterminate' },
                @{ Subscription = 'Indeterminate'; Category = 'Ineligible'; Expected = 'Indeterminate' },
                @{ Subscription = 'Indeterminate'; Category = 'Indeterminate'; Expected = 'Indeterminate' }
            ) {
                param($Subscription, $Category, $Expected)

                $policy = Get-EffectivePolicy -Categories X64
                $classification = switch ($Subscription) {
                    'Eligible' { $security }
                    'Ineligible' { $otherClassification }
                    'Indeterminate' { $null }
                }
                $update = New-TestUpdate -Classification $classification -Products $product
                $metadata = switch ($Category) {
                    'Eligible' { @{ ReleaseTypes = 'Production'; HostArchitectures = 'X64' } }
                    'Ineligible' { @{ ReleaseTypes = 'Beta'; HostArchitectures = 'X64' } }
                    'Indeterminate' { @{ ReleaseTypes = 'Production' } }
                }
                $metadata.UpdateId = $update.Id.UpdateId
                $metadata.RevisionNumber = $update.Id.RevisionNumber

                $findings = @(Get-UpdatePolicyEligibility -Update $update -Selection $selected -Policy $policy `
                    -VerifiedCategoryMetadata $metadata)
                $findings.Count | Should -Be 1
                $finding = $findings[0]
                $finding.Status | Should -Be $Expected
                $finding.Evidence.Subscription.Status | Should -Be $Subscription
                $finding.Evidence.Category.Status | Should -Be $Category
                foreach ($reason in $finding.Evidence.Subscription.Reasons + $finding.Evidence.Category.Reasons) {
                    $finding.Reasons | Should -Contain $reason
                }
            }

            It 'does not promote an update based on a host title without verified release metadata' {
                $policy = Get-EffectivePolicy -Categories X64, Preview, Beta
                $update = New-TestUpdate -Classification $security -Products $product `
                    -Title 'Cumulative Update for Windows for x64-based Systems (KB1234567)'

                $finding = Get-UpdatePolicyEligibility -Update $update -Selection $selected -Policy $policy

                $finding.Status | Should -Be 'Indeterminate'
                $finding.Evidence.Category.Evidence.NameHints.HostArchitectures | Should -Be 'X64'
                $finding.Reasons | Should -Contain 'Release type is unverified; update names do not establish production or a complete release classification.'
            }

            Describe 'Catalogue metadata and revision binding' {
                BeforeAll {
                    $catalogueSecurity = [pscustomobject]@{ Id = [guid]'0fa1201d-4330-4fa8-8ae9-b877473b6441'; Title = 'Security Updates' }
                    $catalogueUpdates = [pscustomobject]@{ Id = [guid]'cd5ffd1e-e932-4e3a-bf74-18bf0b1bbd83'; Title = 'Updates' }
                    $catalogueSelection = New-TestSelection -Categories $product -Classifications @($catalogueSecurity, $catalogueUpdates)
                }

                It 'infers production and host applicability from a corroborated <ProductName> security release' -TestCases @(
                    @{ ProductName = 'Windows client'; Title = '2025-02 Cumulative Update for Windows 11 Version 24H2 for x64-based Systems (KB5051987)'; KB = '5051987' },
                    @{ ProductName = 'Windows client with OS build'; Title = '2026-12 Cumulative Update for Windows 11, version 26H1 for x64-based Systems (KB5143578) (28000.3782)'; KB = '5143578' },
                    @{ ProductName = 'Windows Server'; Title = '2025-02 Cumulative Update for Microsoft server operating system, version 22H2 for x64-based Systems (KB5051979)'; KB = '5051979' },
                    @{ ProductName = 'Windows security-only package'; Title = '2023-01 Security Only Quality Update for Windows Server 2012 for x64-based Systems (KB5022343)'; KB = '5022343' },
                    @{ ProductName = '.NET Framework for Windows'; Title = '2026-05 Cumulative Update for .NET Framework 3.5 and 4.8.1 for Windows 11, version 25H2 for x64 (KB5087051)'; KB = '5087051' }
                ) {
                    param($Title, $KB)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Title $Title -Articles $KB
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64)

                    $finding.Status | Should -Be 'Eligible'
                    $evidence = $finding.Evidence.Category.Evidence
                    $evidence.ReleaseTypes | Should -Be 'Production'
                    $evidence.ReleaseSource | Should -Be 'CatalogueInference'
                    $evidence.HostSource | Should -Be 'CatalogueInference'
                    $evidence.Catalogue.KnowledgeBaseArticles | Should -Be $KB
                    $evidence.Catalogue.UpdateId | Should -Be $update.Id.UpdateId
                    $evidence.Catalogue.RevisionNumber | Should -Be $update.Id.RevisionNumber
                }

                It 'excludes a corroborated Windows <Architecture> servicing package under an X64-only policy' -TestCases @(
                    @{ Architecture = 'X86'; Title = '2025-10 Cumulative Update for Windows 10 Version 22H2 for x86-based Systems (KB5066791)'; KB = '5066791' },
                    @{ Architecture = 'ARM64'; Title = '2026-12 Cumulative Update for Windows 11, version 25H2 for arm64-based Systems (KB5135566) (26200.10248)'; KB = '5135566' }
                ) {
                    param($Architecture, $Title, $KB)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Title $Title -Articles $KB
                    $outsidePolicy = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64)
                    $insidePolicy = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64, $Architecture)

                    $outsidePolicy.Status | Should -Be 'Ineligible'
                    $outsidePolicy.Evidence.Category.Evidence.BundleStatus | Should -Be 'NoChildren'
                    $outsidePolicy.Evidence.Category.Evidence.HostSource | Should -Be 'CatalogueInference'
                    $outsidePolicy.Evidence.Category.Evidence.MatchingArchitectures | Should -BeNullOrEmpty
                    $outsidePolicy.Reasons | Should -Contain "Corroborated Windows OS servicing host $Architecture is not allowed by the architecture policy."
                    $insidePolicy.Status | Should -Be 'Eligible'
                    $insidePolicy.Evidence.Category.Evidence.BundleStatus | Should -Be 'NotChecked'
                }

                It 'retains uncertainty for a nonmatching OS title with <Case>' -TestCases @(
                    @{ Case = 'bundled children'; Children = @('child'); Status = 'HasChildren' },
                    @{ Case = 'an unavailable bundle collection'; Children = $null; Status = 'Unresolved' },
                    @{ Case = 'a conflicting legacy host'; Children = @(); Status = 'NoChildren'; Legacy = '2025-10 Cumulative Update for Windows 10 Version 22H2 for x64-based Systems (KB5066791)' }
                ) {
                    param($Children, $Status, $Legacy)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Articles '5066791' `
                        -Title '2025-10 Cumulative Update for Windows 10 Version 22H2 for x86-based Systems (KB5066791)' -LegacyName $Legacy
                    $update.BundledUpdates = $Children
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64)

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Category.Evidence.BundleStatus | Should -Be $Status
                    $finding.Evidence.Category.Evidence.HostSource | Should -Be 'Unresolved'
                }

                It 'preserves a missing bundle object but propagates systemic errors during the same read' {
                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Articles '5066791' `
                        -Title '2025-10 Cumulative Update for Windows 10 Version 22H2 for x86-based Systems (KB5066791)'
                    $update | Add-Member NoteProperty BundleError ([Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture revision disappeared'))
                    $update | Add-Member ScriptMethod GetRelatedUpdates { throw $this.BundleError } -Force
                    $policy = Get-EffectivePolicy -Categories X64
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection -Policy $policy

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Category.Evidence.MissingObject.Message | Should -Be 'Fixture revision disappeared'

                    $update.BundleError = [System.Net.WebException]::new('Fixture connection failed')
                    { Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection -Policy $policy } |
                        Should -Throw '*Fixture connection failed*'
                }

                It 'does not treat <Case> as an architecture-specific servicing title' -TestCases @(
                    @{ Case = 'a simplified client title'; Title = '2026-12 Security Update (KB5143578) (28000.3782)' },
                    @{ Case = 'an extra architecture qualifier'; Title = '2026-12 Cumulative Update for Windows 11, version 26H1 for arm64-based Systems (KB5143578) (28000.3782) or x64' },
                    @{ Case = 'a non-build suffix'; Title = '2026-12 Cumulative Update for Windows 11, version 26H1 for arm64-based Systems (KB5143578) (28000.preview)' }
                ) {
                    param($Title)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Title $Title -Articles '5143578'
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64)

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Category.Evidence.NameHints.HostArchitectures | Should -BeNullOrEmpty
                }

                It 'accepts corroborated <ProductName> previews only with Preview and a compatible host' -TestCases @(
                    @{ ProductName = 'Windows Server'; Title = '2025-05 Cumulative Update Preview for Microsoft server operating system version 21H2 for x64-based Systems (KB5061906)'; KB = '5061906'; HostMismatch = 'Ineligible' },
                    @{ ProductName = '.NET Framework'; Title = '2026-01 Cumulative Update Preview for .NET Framework 3.5 and 4.8.1 for Windows 11, version 25H2 for x64 (KB5074828)'; KB = '5074828'; HostMismatch = 'Indeterminate' }
                ) {
                    param($Title, $KB, $HostMismatch)

                    $update = New-TestUpdate -Classification $catalogueUpdates -Products $product -Title $Title -Articles $KB
                    $previewPolicy = Get-EffectivePolicy -Categories X64, Preview
                    $betaPolicy = Get-EffectivePolicy -Categories X64, Beta
                    $wrongHostPolicy = Get-EffectivePolicy -Categories ARM64, Preview

                    $allowed = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection -Policy $previewPolicy
                    $denied = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection -Policy $betaPolicy
                    $wrongHost = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection -Policy $wrongHostPolicy

                    $allowed.Status | Should -Be 'Eligible'
                    $allowed.Evidence.Category.Evidence.ReleaseTypes | Should -Be 'Preview'
                    $denied.Status | Should -Be 'Ineligible'
                    $wrongHost.Status | Should -Be $HostMismatch
                }

                It 'recognizes the Edge Beta channel but does not equate its x86 edition with an x86 host' {
                    $update = New-TestUpdate -Classification $catalogueUpdates -Products $product `
                        -Title 'Microsoft Edge-Beta Channel Version 155 Update for x86 based Editions (Build 155.0.4283.24)'
                    $policy = Get-EffectivePolicy -Categories X64, Beta
                    $verifiedHost = @{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = $update.Id.RevisionNumber
                        HostArchitectures = @('X86', 'X64')
                    }

                    $unknownHost = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection -Policy $policy
                    $supportedHost = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy $policy -VerifiedCategoryMetadata $verifiedHost

                    $unknownHost.Status | Should -Be 'Indeterminate'
                    $unknownHost.Evidence.Category.Evidence.ReleaseTypes | Should -Be 'Beta'
                    $supportedHost.Status | Should -Be 'Eligible'
                    $supportedHost.Evidence.Category.Evidence.HostSource | Should -Be 'Verified'
                }

                It 'infers the <ProductName> security release without assuming host architecture' -TestCases @(
                    @{ ProductName = 'Office'; Title = 'Security Update for Microsoft Office 2016 (KB5002887) 32-Bit Edition'; KB = '5002887' },
                    @{ ProductName = 'Visual C++'; Title = 'Security Update for Microsoft Visual C++ 2005 Service Pack 1 Redistributable Package (KB2538242)'; KB = '2538242' }
                ) {
                    param($Title, $KB)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Title $Title -Articles $KB
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64)

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Category.Evidence.ReleaseTypes | Should -Be 'Production'
                    $finding.Evidence.Category.Evidence.HostSource | Should -Be 'Unresolved'
                }

                It 'preserves insufficient or contradictory catalogue evidence: <Case>' -TestCases @(
                    @{ Case = 'KB mismatch'; Source = 'MicrosoftUpdate'; Articles = @('5051988') },
                    @{ Case = 'KB absent'; Source = 'MicrosoftUpdate'; Articles = @() },
                    @{ Case = 'unknown classification for this release'; Source = 'MicrosoftUpdate'; Articles = @('5051987'); OtherClassification = $true },
                    @{ Case = 'unlabeled Windows Server cumulative update'; Source = 'MicrosoftUpdate'; Articles = @('5136487'); OtherClassification = $true; Title = '2026-11 Cumulative Update for Microsoft server operating system version 21H2 for x64-based Systems (KB5136487)' },
                    @{ Case = 'non-Microsoft source'; Source = 'Other'; Articles = @('5051987') },
                    @{ Case = 'conflicting legacy release label'; Source = 'MicrosoftUpdate'; Articles = @('5051987'); Legacy = 'Update (Beta)' }
                ) {
                    param($Source, $Articles, $OtherClassification, $Legacy, $Title)

                    if (-not $Title) {
                        $Title = '2025-02 Cumulative Update for Windows 11 Version 24H2 for x64-based Systems (KB5051987)'
                    }
                    $classification = if ($OtherClassification) { $catalogueUpdates } else { $catalogueSecurity }
                    $update = New-TestUpdate -Classification $classification -Products $product -Source $Source -Articles $Articles `
                        -Title $Title -LegacyName $Legacy
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64, Beta)

                    $finding.Status | Should -Be 'Indeterminate'
                }

                It 'does not infer host applicability from a <Case> architecture label even with a verified release' -TestCases @(
                    @{ Case = 'missing'; Title = 'Windows Malicious Software Removal Tool - v5.145 (KB890830)'; KB = '890830' },
                    @{ Case = 'bundled'; Title = 'Cumulative Update for Windows 11 Version 24H2 for x64 and ARM64-based Systems (KB5051987)'; KB = '5051987' }
                ) {
                    param($Title, $KB)

                    $update = New-TestUpdate -Classification $catalogueUpdates -Products $product -Title $Title -Articles $KB
                    $verified = @{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = $update.Id.RevisionNumber
                        ReleaseTypes = 'Production'
                    }
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64) -VerifiedCategoryMetadata $verified

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Category.Evidence.ReleaseSource | Should -Be 'Verified'
                    $finding.Evidence.Category.Evidence.HostSource | Should -Be 'Unresolved'
                }

                It 'does not accept a host hint when the update evidence is <Case>' -TestCases @(
                    @{ Case = 'legacy-only'; Source = 'MicrosoftUpdate'; UseLegacy = $true; Articles = @('5051987') },
                    @{ Case = 'non-Microsoft'; Source = 'Other'; Articles = @('5051987') },
                    @{ Case = 'missing KB metadata'; Source = 'MicrosoftUpdate'; Articles = @() },
                    @{ Case = 'conflicting KB metadata'; Source = 'MicrosoftUpdate'; Articles = @('5051988') }
                ) {
                    param($Source, $UseLegacy, $Articles)

                    $name = '2025-02 Cumulative Update for Windows 11 Version 24H2 for x64-based Systems (KB5051987)'
                    $current = if (-not $UseLegacy) { $name }
                    $legacy = if ($UseLegacy) { $name }
                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Articles $Articles `
                        -Title $current -LegacyName $legacy -Source $Source
                    $verified = @{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = $update.Id.RevisionNumber
                        ReleaseTypes = 'Production'
                    }
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64) -VerifiedCategoryMetadata $verified

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Category.Evidence.NameHints.HostArchitectures | Should -Be 'X64'
                    $finding.Evidence.Category.Evidence.HostSource | Should -Be 'Unresolved'
                }

                It 'skips category reads when subscription metadata reports a missing WSUS object' {
                    Mock Get-WsusUpdateCategoryMetadata { throw 'This update should not have further metadata reads' }
                    $failure = [Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture revision disappeared')
                    $update = New-TestFailingUpdate -Read 'classification' -Failure $failure
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64)

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Evidence.Subscription.Evidence.MissingObject.Message | Should -Be $failure.Message
                    $finding.Evidence.Category.Reasons | Should -Contain 'Category reads were skipped because a WSUS object was missing.'
                }

                It 'accepts exact revision evidence for verified <Case> applicability' -TestCases @(
                    @{ Case = 'neutral'; Hosts = @('Neutral') },
                    @{ Case = 'multi-host'; Hosts = @('X64', 'ARM64') }
                ) {
                    param($Hosts)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product `
                        -Title 'Security Update for Microsoft Office 2016 (KB5002887) 32-Bit Edition' -Articles '5002887'
                    $verified = @{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = $update.Id.RevisionNumber
                        HostArchitectures = $Hosts
                    }
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64) -VerifiedCategoryMetadata $verified

                    $finding.Status | Should -Be 'Eligible'
                    $finding.Evidence.Category.Evidence.HostSource | Should -Be 'Verified'
                }

                It 'rejects supplied category facts with <Case> update identity' -TestCases @(
                    @{ Case = 'missing WSUS identity'; Target = 'WSUS'; Id = $null; Revision = 201; Reason = '*WSUS update GUID or concrete revision is unavailable*' },
                    @{ Case = 'zero WSUS revision'; Target = 'WSUS'; Id = '50000000-0000-0000-0000-000000000009'; Revision = 0; Reason = '*WSUS update GUID or concrete revision is unavailable*' },
                    @{ Case = 'missing external GUID'; Target = 'External'; Id = $null; Revision = 201; Reason = '*has no valid update GUID and concrete revision*' },
                    @{ Case = 'missing external revision'; Target = 'External'; Id = '50000000-0000-0000-0000-000000000009'; Revision = $null; Reason = '*has no valid update GUID and concrete revision*' },
                    @{ Case = 'mismatched external GUID'; Target = 'External'; Id = '50000000-0000-0000-0000-000000000011'; Revision = 201; Reason = '*does not match the WSUS update GUID and revision*' },
                    @{ Case = 'stale external revision'; Target = 'External'; Id = '50000000-0000-0000-0000-000000000009'; Revision = 200; Reason = '*does not match the WSUS update GUID and revision*' }
                ) {
                    param($Target, $Id, $Revision, $Reason)

                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product `
                        -Title 'Security Update for Microsoft Office 2016 (KB5002887) 32-Bit Edition' -Articles '5002887'
                    $verified = @{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = $update.Id.RevisionNumber
                        ReleaseTypes = 'Production'
                        HostArchitectures = 'Neutral'
                    }
                    $changedId = if ($Id) { [guid]$Id }
                    if ($Target -eq 'WSUS') {
                        $update.Id.UpdateId = $changedId
                        $update.Id.RevisionNumber = $Revision
                    }
                    else {
                        $verified.UpdateId = $changedId
                        $verified.RevisionNumber = $Revision
                    }
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64) -VerifiedCategoryMetadata $verified

                    $finding.Status | Should -Be 'Indeterminate'
                    ($finding.Reasons -join ' ') | Should -BeLike $Reason
                    $finding.Evidence.Category.Evidence.HostArchitectures | Should -BeNullOrEmpty
                }

                It 'preserves a conflict between catalogue release inference and facts for the exact revision' {
                    $update = New-TestUpdate -Classification $catalogueSecurity -Products $product -Articles '5051987' `
                        -Title '2025-02 Cumulative Update for Windows 11 Version 24H2 for x64-based Systems (KB5051987)'
                    $verified = @{
                        UpdateId = $update.Id.UpdateId
                        RevisionNumber = $update.Id.RevisionNumber
                        ReleaseTypes = 'Beta'
                        HostArchitectures = 'X64'
                    }
                    $finding = Get-UpdatePolicyEligibility -Update $update -Selection $catalogueSelection `
                        -Policy (Get-EffectivePolicy -Categories X64, Beta) -VerifiedCategoryMetadata $verified

                    $finding.Status | Should -Be 'Indeterminate'
                    $finding.Reasons | Should -Contain 'Catalogue release inference conflicts with the verified release types.'
                }
            }
        }
    }

    It 'retains code 51 and one integer for a simulated partial permission failure' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot -CheckPartialFailure

        $result.ExitCode | Should -Be 51
        $result.Output | Should -Match 'Simulated permission failure after a mutation attempt'
        $result.Output | Should -Match 'Some update changes may have completed'
        $result.Operations | Should -Not -Contain 'GetUpdates'
    }

    It 'returns code 20 for configuration errors that reach the script body' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot `
            -Arguments @('-WsusServer', 'wsus.invalid', '-Port', '0')

        $result.ExitCode | Should -Be 20
        $result.Output | Should -Match 'WSUS server and port configuration is invalid'
    }

    It 'logs the environment, successful preflight, and processing gate' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:fixtureModuleRoot

        $result.ExitCode | Should -Be 50
        $result.Output | Should -Match 'Policy-based update processing and policy simulation are not implemented'
        $result.LogFiles.Count | Should -Be 1
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Environment: OS=Microsoft Windows .+; Edition=Desktop; PowerShell=5.1'
        Get-Content -LiteralPath $result.LogFiles[0].FullName -Raw | Should -Match 'Exit code: 50'
    }

    It 'falls back to stderr when persistent log initialization fails' {
        $result = Invoke-WSUSApproverProcess -PowerShellPath $script:windowsPowerShellPath `
            -Scenario 'success' -ModulePath $script:emptyModuleRoot -BlockLogInitialization

        $result.ExitCode | Should -Be 14
        $result.Output | Should -Match 'could not initialize its diagnostic log'
        $result.Output | Should -Match 'Exit code: 14'
    }

    It 'continues on stderr and preserves exit code <ExpectedCode> when an initialized log becomes unwritable' -TestCases @(
        @{ Scenario = 'appendFailureSuccess'; ExpectedCode = 50; ExpectedMessage = 'exit code 50' },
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

        $result.ExitCode | Should -Be 50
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

Describe 'Category eligibility' {
    BeforeDiscovery {
        $releaseCases = foreach ($release in @(
            @{ Name = 'Production'; Types = @('Production'); Outcomes = @('Eligible', 'Eligible', 'Eligible', 'Eligible') },
            @{ Name = 'Preview'; Types = @('Preview'); Outcomes = @('Ineligible', 'Eligible', 'Ineligible', 'Eligible') },
            @{ Name = 'Beta'; Types = @('Beta'); Outcomes = @('Ineligible', 'Ineligible', 'Eligible', 'Eligible') },
            @{ Name = 'Preview and Beta'; Types = @('Preview', 'Beta'); Outcomes = @('Ineligible', 'Ineligible', 'Ineligible', 'Eligible') }
        )) {
            $permissions = @(
                @{ Name = 'neither'; Categories = @('X64') },
                @{ Name = 'Preview'; Categories = @('X64', 'Preview') },
                @{ Name = 'Beta'; Categories = @('X64', 'Beta') },
                @{ Name = 'both'; Categories = @('X64', 'Preview', 'Beta') }
            )
            for ($index = 0; $index -lt $permissions.Count; $index++) {
                @{
                    Release = $release.Name
                    Types = $release.Types
                    Permission = $permissions[$index].Name
                    Categories = $permissions[$index].Categories
                    Expected = $release.Outcomes[$index]
                }
            }
        }
    }

    It 'evaluates <Release> with permissions <Permission>' -TestCases $releaseCases {
        param($Types, $Categories, $Expected)

        $policy = Get-EffectivePolicy -Categories $Categories
        $finding = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{
            ReleaseTypes = $Types
            HostArchitectures = @('X64')
        }

        $finding.Status | Should -Be $Expected
        $finding.Evidence.MatchingArchitectures | Should -Be 'X64'
    }

    It 'allows production on each selected host architecture: <Architecture>' -TestCases @(
        @{ Architecture = 'X64' },
        @{ Architecture = 'X86' },
        @{ Architecture = 'ARM64' },
        @{ Architecture = 'IA64' }
    ) {
        param($Architecture)

        $policy = Get-EffectivePolicy -Categories $Architecture
        $finding = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{
            ReleaseTypes = 'Production'
            HostArchitectures = $Architecture
        }

        $finding.Status | Should -Be 'Eligible'
    }

    It 'evaluates denied release type before architecture and never bypasses architecture' {
        $metadata = @{ ReleaseTypes = 'Beta'; HostArchitectures = 'ARM64' }
        $withoutBeta = Get-CategoryEligibility -Policy (Get-EffectivePolicy -Categories X64) -VerifiedMetadata $metadata
        $withBeta = Get-CategoryEligibility -Policy (Get-EffectivePolicy -Categories X64, Beta) -VerifiedMetadata $metadata

        $withoutBeta.Status | Should -Be 'Ineligible'
        $withoutBeta.Reasons[0] | Should -Match 'Beta permission is not allowed'
        $withoutBeta.Reasons[1] | Should -Be 'No verified supported host architecture is allowed.'
        $withBeta.Status | Should -Be 'Ineligible'
        $withBeta.Reasons | Should -Be 'No verified supported host architecture is allowed.'
    }

    It 'intersects a verified multi-host package with normalized and deduplicated permissions' {
        $policy = Get-EffectivePolicy -Categories ' x64 ', 'X64', 'arm64', ' aRm64 ', ' bEtA ', 'BETA'
        $finding = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{
            ReleaseTypes = 'Beta'
            HostArchitectures = @('X86', 'arm64', 'x64')
        }

        $finding.Status | Should -Be 'Eligible'
        ($finding.Evidence.MatchingArchitectures -join ',') | Should -Be 'X64,ARM64'
    }

    It 'allows a verified neutral package but still checks its release type' {
        $policy = Get-EffectivePolicy -Categories IA64
        $production = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{
            ReleaseTypes = 'Production'
            HostArchitectures = 'Neutral'
        }
        $preview = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{
            ReleaseTypes = 'Preview'
            HostArchitectures = 'Neutral'
        }

        $production.Status | Should -Be 'Eligible'
        $production.Reasons | Should -Contain 'Verified architecture-neutral package.'
        $preview.Status | Should -Be 'Ineligible'
    }

    It 'uses host applicability rather than the x86 binary architecture for <Title>' -TestCases @(
        @{ Title = 'Application security update (x86)' },
        @{ Title = 'Microsoft Visual C++ Redistributable (x86)' }
    ) {
        param($Title)

        $policy = Get-EffectivePolicy -Categories X64
        $verified = Get-CategoryEligibility -Policy $policy -Title $Title -VerifiedMetadata @{
            ReleaseTypes = 'Production'
            HostArchitectures = @('X86', 'X64')
            PackageArchitectures = @('X86')
        }
        $unknownHost = Get-CategoryEligibility -Policy $policy -Title $Title -VerifiedMetadata @{
            ReleaseTypes = 'Production'
            PackageArchitectures = @('X86')
        }

        $verified.Status | Should -Be 'Eligible'
        $verified.Evidence.PackageArchitectures | Should -Be 'X86'
        $verified.Evidence.MatchingArchitectures | Should -Be 'X64'
        $unknownHost.Status | Should -Be 'Indeterminate'
    }

    It 'preserves <Case> evidence instead of treating it as production or neutral' -TestCases @(
        @{ Case = 'missing release'; Metadata = @{ HostArchitectures = 'X64' }; Reason = '*Release type is unverified*' },
        @{ Case = 'unknown release'; Metadata = @{ ReleaseTypes = @('Production', 'Insider'); HostArchitectures = 'X64' }; Reason = '*unknown or conflicting release*' },
        @{ Case = 'null release entry'; Metadata = @{ ReleaseTypes = @('Production', $null); HostArchitectures = 'X64' }; Reason = '*unknown or conflicting release*' },
        @{ Case = 'contradictory release'; Metadata = @{ ReleaseTypes = @('Production', 'Beta'); HostArchitectures = 'X64' }; Reason = '*unknown or conflicting release*' },
        @{ Case = 'missing host'; Metadata = @{ ReleaseTypes = 'Production' }; Reason = '*Host applicability is unresolved*' },
        @{ Case = 'unknown host'; Metadata = @{ ReleaseTypes = 'Production'; HostArchitectures = @('X64', 'MIPS') }; Reason = '*unknown or conflicting architectures*' },
        @{ Case = 'contradictory host'; Metadata = @{ ReleaseTypes = 'Production'; HostArchitectures = @('Neutral', 'X64') }; Reason = '*unknown or conflicting architectures*' }
    ) {
        param($Metadata, $Reason)

        $finding = Get-CategoryEligibility -Policy (Get-EffectivePolicy -Categories X64, Beta, Preview) `
            -VerifiedMetadata $Metadata

        $finding.Status | Should -Be 'Indeterminate'
        ($finding.Reasons -join ' ') | Should -BeLike $Reason
    }

    It 'records both flagged release hints and a release mismatch without assuming the hints are complete' {
        $finding = Get-CategoryEligibility -Policy (Get-EffectivePolicy -Categories X64, Beta) `
            -Title 'Cumulative Update Preview for Windows for x64-based Systems (KB1234567)' `
            -LegacyName 'Update (Beta)'

        $finding.Status | Should -Be 'Indeterminate'
        ($finding.Evidence.NameHints.ReleaseTypes -join ',') | Should -Be 'Preview,Beta'
        $finding.Reasons | Should -Contain 'Release evidence indicates Preview, but Preview permission is not allowed.'
        $finding.Reasons | Should -Not -Contain 'Release evidence indicates Beta, but Beta permission is not allowed.'
    }

    It 'accepts an explicit host qualifier with a verified release type but does not exclude based on a different title host alone' {
        $policy = Get-EffectivePolicy -Categories X64
        $matched = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{ ReleaseTypes = 'Production' } `
            -LegacyName '2026-01 Cumulative Update for Windows 11 Version 23H2 for x64-based Systems (KB1234567)'
        $unproven = Get-CategoryEligibility -Policy $policy -VerifiedMetadata @{ ReleaseTypes = 'Production' } `
            -Title 'Security Update for Windows for x86-based Systems (KB1234567)'

        $matched.Status | Should -Be 'Eligible'
        $matched.Evidence.MatchingArchitectures | Should -Be 'X64'
        $unproven.Status | Should -Be 'Indeterminate'
        $unproven.Evidence.NameHints.HostArchitectures | Should -Be 'X86'
    }

    It 'does not conflate substrings, feature names or unrelated numbers with host or release evidence' -TestCases @(
        @{ Name = 'Fix for Preview Pane on Betaware 64 (KB640086)' },
        @{ Name = 'Update for Windows for X64Tools-based Systems Utility (KB1234567)' },
        @{ Name = 'Cumulative Update Previews for Windows for xx64-based Systems (KB1234567)' },
        @{ Name = 'Security Update for Windows not for x64-based Systems (KB1234567)' }
    ) {
        param($Name)

        $finding = Get-CategoryEligibility -Policy (Get-EffectivePolicy -Categories X64) -Title $Name `
            -VerifiedMetadata @{ ReleaseTypes = 'Production' }

        $finding.Status | Should -Be 'Indeterminate'
        $finding.Evidence.NameHints.ReleaseTypes.Count | Should -Be 0
        $finding.Evidence.NameHints.HostArchitectures.Count | Should -Be 0
        $finding.Evidence.MatchingArchitectures.Count | Should -Be 0
    }

    It 'preserves a host disagreement between title and legacy name unless verified as multi-host' {
        $policy = Get-EffectivePolicy -Categories X64
        $names = @{
            Title = 'Security Update for Windows for x64-based Systems (KB1234567)'
            LegacyName = 'Security Update for Windows for arm64-based Systems (KB1234567)'
        }
        $unverified = Get-CategoryEligibility -Policy $policy @names -VerifiedMetadata @{ ReleaseTypes = 'Production' }
        $verified = Get-CategoryEligibility -Policy $policy @names -VerifiedMetadata @{
            ReleaseTypes = 'Production'
            HostArchitectures = @('ARM64', 'X64')
        }

        $unverified.Status | Should -Be 'Indeterminate'
        $verified.Status | Should -Be 'Eligible'
    }

    It 'keeps a release denial alongside conflicting host and release evidence' {
        $finding = Get-CategoryEligibility -Policy (Get-EffectivePolicy -Categories X64) `
            -Title 'Cumulative Update Preview for Windows for x64-based Systems (KB1234567)' `
            -VerifiedMetadata @{ ReleaseTypes = 'Production'; HostArchitectures = 'X86' }

        $finding.Status | Should -Be 'Indeterminate'
        $finding.Reasons | Should -Contain 'A release-type name hint conflicts with the release evidence.'
        $finding.Reasons | Should -Contain 'Release evidence indicates Preview, but Preview permission is not allowed.'
        $finding.Reasons | Should -Contain 'A host architecture name hint conflicts with the verified host applicability.'
        $finding.Reasons | Should -Contain 'No verified supported host architecture is allowed.'
    }
}

Describe 'WSUS lifecycle and replacement safety' {
    BeforeAll {
        if (-not ('Microsoft.UpdateServices.Administration.WsusObjectNotFoundException' -as [type])) {
            Add-Type -TypeDefinition @'
namespace Microsoft.UpdateServices.Administration {
    public class WsusObjectNotFoundException : System.Exception {
        public WsusObjectNotFoundException(string message) : base(message) { }
        public WsusObjectNotFoundException(string message, System.Exception cause) : base(message, cause) { }
    }
}
'@
        }

        $script:lifecycleUpdateId = [guid]'70000000-0000-0000-0000-000000000001'
        $script:lifecycleReplacementId = [guid]'70000000-0000-0000-0000-000000000002'
        $script:lifecycleClientId = [guid]'70000000-0000-0000-0000-000000000003'
        $script:lifecycleGroupId = [guid]'70000000-0000-0000-0000-000000000004'
        $script:lifecycleOtherGroupId = [guid]'70000000-0000-0000-0000-000000000005'
        $script:lifecycleEvaluationTime = [datetime]::Parse('2026-12-01T12:00:00Z').ToUniversalTime()
        $script:lifecycleFreshnessCutoff = [datetime]::Parse('2026-11-30T12:00:00Z').ToUniversalTime()
        $script:lifecycleReportTime = [datetime]::Parse('2026-12-01T10:00:00Z').ToUniversalTime()

        function New-TestLifecycleUpdate {
            param (
                [guid]$UpdateId = $script:lifecycleUpdateId,
                [int]$RevisionNumber = 1,
                [string]$PublicationState = 'Published',
                $IsDeclined = $false,
                $IsSuperseded = $false,
                $IsLatestRevision = $true,
                [object[]]$RelatedUpdates = @()
            )

            $update = [pscustomobject]@{
                Id = [pscustomobject]@{
                    UpdateId = $UpdateId
                    RevisionNumber = $RevisionNumber
                }
                IsLatestRevision = $IsLatestRevision
                PublicationState = $PublicationState
                IsDeclined = $IsDeclined
                IsSuperseded = $IsSuperseded
                RelatedUpdates = $RelatedUpdates
                RelationshipCalls = @()
            }
            $update | Add-Member ScriptMethod GetRelatedUpdates {
                param($Relationship)

                $this.RelationshipCalls += [string]$Relationship
                if ($Relationship -ne 'UpdatesThatSupersedeThisUpdate') {
                    throw ('Unexpected relationship direction: {0}' -f $Relationship)
                }

                return ,$this.RelatedUpdates
            }
            return $update
        }

        function New-TestLifecycleReport {
            param (
                [guid]$ComputerTargetId = $script:lifecycleClientId,
                [string]$InstallationState = 'NotInstalled',
                [string]$EffectiveApprovalAction = 'NotApproved',
                $EffectiveApprovalGroupId = [guid]::Empty,
                [datetime]$LastReportedStatusTime = $script:lifecycleReportTime,
                [guid[]]$ComputerTargetGroupIds = @($script:lifecycleGroupId)
            )

            return [pscustomobject]@{
                ComputerTargetId = $ComputerTargetId
                LastReportedStatusTime = $LastReportedStatusTime
                ComputerTargetGroupIds = $ComputerTargetGroupIds
                InstallationState = $InstallationState
                EffectiveApprovalAction = $EffectiveApprovalAction
                EffectiveApprovalGroupId = $EffectiveApprovalGroupId
            }
        }

        function New-TestLifecycleApproval {
            param (
                $RevisionIdentity,
                [guid]$GroupId = $script:lifecycleGroupId,
                [string]$Action = 'Install',
                [string]$State = 'Active',
                [bool]$IsOptional = $false
            )

            return [pscustomobject]@{
                RevisionIdentity = $RevisionIdentity
                ComputerTargetGroupId = $GroupId
                Action = $Action
                State = $State
                IsOptional = $IsOptional
            }
        }

        function New-TestLifecycleMetadata {
            param (
                [guid]$UpdateId = $script:lifecycleUpdateId,
                [int]$RevisionNumber = 1,
                [string]$PublicationState = 'Published',
                $IsDeclined = $false,
                $IsSuperseded = $false,
                $IsLatestRevision = $true,
                [object[]]$SupersedingUpdates = @(),
                [object[]]$Issues = @(),
                $MissingObject = $null
            )

            return [pscustomobject]@{
                Identity = [pscustomobject]@{
                    UpdateId = $UpdateId
                    RevisionNumber = $RevisionNumber
                }
                IsLatestRevision = $IsLatestRevision
                PublicationState = $PublicationState
                IsDeclined = $IsDeclined
                IsSuperseded = $IsSuperseded
                SupersedingUpdates = $SupersedingUpdates
                Issues = $Issues
                MissingObject = $MissingObject
            }
        }

        function New-TestLifecycleEvidence {
            param (
                [object[]]$Reports,
                [object[]]$ApprovalRecords = @(),
                [bool]$Complete = $true,
                $RevisionIdentity = [pscustomobject]@{
                    UpdateId = $script:lifecycleUpdateId
                    RevisionNumber = 1
                },
                [object[]]$Issues = @()
            )

            return [pscustomobject]@{
                Complete = $Complete
                RevisionIdentity = $RevisionIdentity
                Reports = $Reports
                ApprovalRecords = $ApprovalRecords
                Issues = $Issues
            }
        }

        function New-TestReplacementEvaluation {
            param (
                [guid]$UpdateId = $script:lifecycleReplacementId,
                [int]$RevisionNumber = 3,
                [object[]]$Reports,
                [object[]]$ApprovalRecords,
                [string]$PolicyStatus = 'Eligible',
                [string]$PublicationState = 'Published',
                $IsDeclined = $false,
                $IsLatestRevision = $true,
                [bool]$ClientEvidenceComplete = $true,
                [object[]]$Issues = @()
            )

            return [pscustomobject]@{
                Metadata = New-TestLifecycleMetadata -UpdateId $UpdateId -RevisionNumber $RevisionNumber `
                    -PublicationState $PublicationState -IsDeclined $IsDeclined -IsLatestRevision $IsLatestRevision
                PolicyFinding = [pscustomobject]@{
                    Status = $PolicyStatus
                    Reasons = @('Fixture subscription and category result.')
                }
                ClientEvidence = New-TestLifecycleEvidence -Reports $Reports -ApprovalRecords $ApprovalRecords `
                    -Complete $ClientEvidenceComplete -RevisionIdentity ([pscustomobject]@{
                        UpdateId = $UpdateId
                        RevisionNumber = $RevisionNumber
                    }) -Issues $Issues
            }
        }

        function New-TestCoveredReplacement {
            param (
                [guid]$UpdateId = $script:lifecycleReplacementId,
                [int]$RevisionNumber = 3,
                [guid]$ComputerTargetId = $script:lifecycleClientId,
                [guid[]]$ComputerTargetGroupIds = @($script:lifecycleGroupId),
                [string]$InstallationState = 'Installed',
                [string]$EffectiveApprovalAction = 'Install',
                [guid]$EffectiveApprovalGroupId = $script:lifecycleGroupId,
                [guid]$ApprovalGroupId = $script:lifecycleGroupId,
                [string]$ApprovalState = 'Active',
                [bool]$IsOptional = $false,
                [string]$PolicyStatus = 'Eligible',
                [string]$PublicationState = 'Published',
                [bool]$IsDeclined = $false,
                [bool]$IsLatestRevision = $true,
                [datetime]$LastReportedStatusTime = $script:lifecycleReportTime
            )

            $identity = [pscustomobject]@{
                UpdateId = $UpdateId
                RevisionNumber = $RevisionNumber
            }
            $report = New-TestLifecycleReport -ComputerTargetId $ComputerTargetId `
                -ComputerTargetGroupIds $ComputerTargetGroupIds -InstallationState $InstallationState `
                -EffectiveApprovalAction $EffectiveApprovalAction `
                -EffectiveApprovalGroupId $EffectiveApprovalGroupId -LastReportedStatusTime $LastReportedStatusTime
            $approval = New-TestLifecycleApproval -RevisionIdentity $identity -GroupId $ApprovalGroupId `
                -State $ApprovalState -IsOptional:$IsOptional

            return New-TestReplacementEvaluation -UpdateId $UpdateId -RevisionNumber $RevisionNumber `
                -Reports @($report) -ApprovalRecords @($approval) -PolicyStatus $PolicyStatus `
                -PublicationState $PublicationState -IsDeclined $IsDeclined -IsLatestRevision $IsLatestRevision
        }

        function New-TestSupersedenceGraph {
            param (
                [Parameter(Mandatory = $true)]
                $OriginalEvidence,
                [object[]]$ReplacementEvaluations = @(),
                [bool]$Complete = $true,
                [bool]$IsSuperseded = $true
            )

            $nodes = @($ReplacementEvaluations | ForEach-Object {
                [pscustomobject]@{
                    Identity = $_.Metadata.Identity
                    Metadata = $_.Metadata
                    ParentRevision = '{0}:{1}' -f
                        $OriginalEvidence.RevisionIdentity.UpdateId,
                        $OriginalEvidence.RevisionIdentity.RevisionNumber
                }
            })

            return [pscustomobject]@{
                Complete = $Complete
                Root = [pscustomobject]@{
                    Identity = $OriginalEvidence.RevisionIdentity
                    IsSuperseded = $IsSuperseded
                }
                Nodes = $nodes
            }
        }

        function New-TestVerifiedCoverageFinding {
            param (
                [guid]$ReplacementId = $script:lifecycleReplacementId,
                [int]$RevisionNumber = 3
            )

            $revisionKey = '{0}:{1}' -f $ReplacementId, $RevisionNumber
            $identity = [pscustomobject]@{
                UpdateId = $ReplacementId
                RevisionNumber = $RevisionNumber
            }

            return [pscustomobject]@{
                Status = 'Verified'
                ReplacementCoverageRequested = $true
                ReplacementCoverageVerified = $true
                Evidence = @{
                    SupersedenceGraphComplete = $true
                    SupersedenceGraphRootIdentity = [pscustomobject]@{
                        UpdateId = $script:lifecycleUpdateId
                        RevisionNumber = 1
                    }
                    SupersedingRevisionKeys = @($revisionKey)
                    ReplacementRevisionIdentities = @($identity)
                    ClientAssessments = @(
                        [pscustomobject]@{
                            ReplacementCoverageRequired = $true
                            CoveringReplacementRevisions = @($revisionKey)
                        }
                    )
                }
            }
        }
    }

    It 'uses the WSUS relationship that finds updates superseding the current update and de-duplicates repeated revisions' {
        $replacement = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId `
            -RevisionNumber 3 -IsSuperseded $false
        $update = New-TestLifecycleUpdate -IsSuperseded $true -RelatedUpdates @($replacement, $replacement)

        $metadata = Get-WsusUpdateLifecycleMetadata -Update $update

        $update.RelationshipCalls | Should -Be 'UpdatesThatSupersedeThisUpdate'
        $metadata.SupersedingUpdates.Count | Should -Be 1
        $metadata.DuplicateRelationshipCount | Should -Be 1
        $metadata.Issues | Should -BeNullOrEmpty
    }

    It 'traverses a supersedence chain once and records exact revisions' {
        $latest = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $middle = New-TestLifecycleUpdate -UpdateId ([guid]'70000000-0000-0000-0000-000000000006') `
            -RevisionNumber 2 -IsSuperseded $true -RelatedUpdates @($latest)
        $root = New-TestLifecycleUpdate -IsSuperseded $true -RelatedUpdates @($middle)

        $graph = Get-WsusSupersedenceGraph -Update $root

        $graph.Complete | Should -BeTrue
        $graph.Nodes.Count | Should -Be 2
        $graph.Nodes.Identity.RevisionNumber | Should -Be @(2, 3)
        $graph.CycleDetected | Should -BeFalse
    }

    It 'detects a supersedence cycle without recursing indefinitely' {
        $first = New-TestLifecycleUpdate -IsSuperseded $true
        $second = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3 -IsSuperseded $true
        $first.RelatedUpdates = @($second)
        $second.RelatedUpdates = @($first)

        $graph = Get-WsusSupersedenceGraph -Update $first

        $graph.CycleDetected | Should -BeTrue
        $graph.Complete | Should -BeFalse
        $graph.Issues | Should -Contain ('A supersedence cycle was detected at revision {0}:1.' -f $script:lifecycleUpdateId)
    }

    It 'bounds queued supersedence relationships and marks truncated traversal unresolved' {
        $first = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $secondId = [guid]'70000000-0000-0000-0000-000000000013'
        $second = New-TestLifecycleUpdate -UpdateId $secondId -RevisionNumber 4
        $root = New-TestLifecycleUpdate -IsSuperseded $true -RelatedUpdates @($first, $second)

        $graph = Get-WsusSupersedenceGraph -Update $root -MaximumUpdates 1

        $graph.Nodes.Count | Should -Be 1
        $graph.TraversalLimitReached | Should -BeTrue
        $graph.Complete | Should -BeFalse
    }

    It 'marks contradictory, stale, and unresolved relationship evidence rather than treating it as deployable' {
        $staleReplacement = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId `
            -RevisionNumber 2 -IsLatestRevision $false
        $update = New-TestLifecycleUpdate -RelatedUpdates @($staleReplacement)
        $metadata = Get-WsusUpdateLifecycleMetadata -Update $update

        $metadata.Issues | Should -Contain 'Superseding relationship 70000000-0000-0000-0000-000000000002:2 does not identify a confirmed latest revision.'
        $metadata.Issues | Should -Contain 'WSUS returned superseding relationships for an update not marked superseded.'

        $missingReplacement = New-TestLifecycleUpdate -IsSuperseded $true
        $missingMetadata = Get-WsusUpdateLifecycleMetadata -Update $missingReplacement
        $missingMetadata.Issues | Should -Contain 'WSUS marks the update superseded but no superseding relationship was resolved.'
    }

    It 'converts a missing WSUS relationship object to unresolved evidence and propagates transport failures' {
        $missingUpdate = New-TestLifecycleUpdate -IsSuperseded $true
        $missingUpdate | Add-Member NoteProperty ReadFailure (
            [Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture revision disappeared')
        )
        $missingUpdate | Add-Member ScriptMethod GetRelatedUpdates { throw $this.ReadFailure } -Force

        $metadata = Get-WsusUpdateLifecycleMetadata -Update $missingUpdate
        $metadata.MissingObject.Read | Should -Be 'updates that supersede this update'
        $metadata.MissingObject.Message | Should -Be 'Fixture revision disappeared'

        $missingUpdate.ReadFailure = [System.Net.WebException]::new('Fixture connection failed')
        { Get-WsusUpdateLifecycleMetadata -Update $missingUpdate } | Should -Throw '*Fixture connection failed*'
    }

    It 'distinguishes confirmed expiration already declined by WSUS from inconsistent expiration metadata' {
        $expired = New-TestLifecycleMetadata -PublicationState 'Expired' -IsDeclined $true
        $alreadyDeclined = Get-WsusUpdateLifecycleFinding -Metadata $expired -ApprovalEvidenceComplete $true
        $inconsistent = Get-WsusUpdateLifecycleFinding -Metadata (
            New-TestLifecycleMetadata -PublicationState 'Expired' -IsDeclined $false
        ) -ApprovalEvidenceComplete $true

        $alreadyDeclined.LifecycleState | Should -Be 'Expired'
        $alreadyDeclined.AlreadyDeclined | Should -BeTrue
        $alreadyDeclined.RetirementCandidate | Should -BeFalse
        $alreadyDeclined.MutationAuthorized | Should -BeFalse
        $alreadyDeclined.Reasons | Should -Contain 'WSUS reports an expired update and has already declined it; do not recommend another decline or restoration.'
        $inconsistent.LifecycleState | Should -Be 'Unresolved'
        $inconsistent.RequiresPreservation | Should -BeTrue
    }

    It 'retains supersedence evidence when expiration and supersedence occur together' {
        $replacement = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $expired = New-TestLifecycleUpdate -PublicationState 'Expired' -IsDeclined $true `
            -IsSuperseded $true -RelatedUpdates @($replacement)
        $metadata = Get-WsusUpdateLifecycleMetadata -Update $expired
        $finding = Get-WsusUpdateLifecycleFinding -Metadata $metadata -ApprovalEvidenceComplete $true

        $finding.LifecycleState | Should -Be 'Expired'
        $finding.Evidence.Metadata.IsSuperseded | Should -BeTrue
        $finding.Evidence.Metadata.SupersedingUpdates[0].Id.UpdateId | Should -Be $script:lifecycleReplacementId
        $finding.Reasons | Should -Contain 'The expired update is also marked superseded; supersedence does not override expiration or authorize retirement.'
        $finding.RetirementCandidate | Should -BeFalse
    }

    It 'preserves diagnostic evidence when expired state conflicts with approval records' {
        $expired = New-TestLifecycleMetadata -PublicationState 'Expired' -IsDeclined $true
        $approval = New-TestLifecycleApproval -RevisionIdentity $expired.Identity
        $finding = Get-WsusUpdateLifecycleFinding -Metadata $expired -ApprovalRecords @($approval) `
            -ApprovalEvidenceComplete $true

        $finding.LifecycleState | Should -Be 'Unresolved'
        $finding.Evidence.ApprovalRecords.Count | Should -Be 1
        $finding.Reasons | Should -Contain 'Expired publication state conflicts with declined state or revision-specific approval records; preserve for review.'
    }

    It 'does not confirm an expired update as already declined when approval evidence was not acquired' {
        $finding = Get-WsusUpdateLifecycleFinding -Metadata (
            New-TestLifecycleMetadata -PublicationState 'Expired' -IsDeclined $true
        )

        $finding.LifecycleState | Should -Be 'Unresolved'
        $finding.AlreadyDeclined | Should -BeFalse
        $finding.RetirementCandidate | Should -BeFalse
        $finding.Reasons | Should -Contain 'Expired publication state is confirmed, but revision-specific approval evidence is incomplete; preserve for review.'
    }

    It 'does not treat unknown publication state as an active update or restore a previously declined update' {
        $unknown = Get-WsusUpdateLifecycleFinding -Metadata (
            New-TestLifecycleMetadata -PublicationState 'Unknown' -IsDeclined $false
        )
        $declined = Get-WsusUpdateLifecycleFinding -Metadata (
            New-TestLifecycleMetadata -PublicationState 'Published' -IsDeclined $true
        )

        $unknown.LifecycleState | Should -Be 'Unresolved'
        $unknown.RequiresPreservation | Should -BeTrue
        $declined.LifecycleState | Should -Be 'PreviouslyDeclined'
        $declined.AlreadyDeclined | Should -BeTrue
        $declined.RetirementCandidate | Should -BeFalse
    }

    It 'requires explicit UTC evaluation time and freshness cutoff and never treats an empty report as no client need' {
        $empty = New-TestLifecycleEvidence -Reports @()
        $withoutCutoff = Get-WsusClientCoverageFinding -OriginalEvidence $empty `
            -EvaluationTime $script:lifecycleEvaluationTime -RequireReplacementCoverage
        $emptyResult = Get-WsusClientCoverageFinding -OriginalEvidence (
            New-TestLifecycleEvidence -Reports @()
        ) -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff

        $withoutCutoff.Status | Should -Be 'Unresolved'
        $withoutCutoff.Reasons | Should -Contain 'A valid explicit UTC report-freshness cutoff is required; no default age is assumed.'
        $emptyResult.Status | Should -Be 'Unresolved'
        $emptyResult.Reasons | Should -Contain 'No client reports were returned; an empty report does not prove that no client needs the update.'
    }

    It 'preserves stale, never-reported, and future-dated client reports' -TestCases @(
        @{ Case = 'stale'; ReportTime = [datetime]::Parse('2026-11-01T00:00:00Z').ToUniversalTime() },
        @{ Case = 'never reported'; ReportTime = [datetime]::MinValue },
        @{ Case = 'future dated'; ReportTime = [datetime]::Parse('2026-12-02T00:00:00Z').ToUniversalTime() }
    ) {
        param($ReportTime)

        $evidence = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -LastReportedStatusTime $ReportTime)
        )
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $evidence `
            -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff

        $finding.Status | Should -Be 'Unresolved'
        $finding.RequiresPreservation | Should -BeTrue
    }

    It 'preserves an original update still needed by a client even when no replacement is assessed' -TestCases @(
        @{ State = 'NotInstalled' },
        @{ State = 'Downloaded' },
        @{ State = 'Failed' },
        @{ State = 'InstalledPendingReboot' }
    ) {
        param($State)

        $evidence = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState $State)
        )
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $evidence `
            -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff

        $finding.Status | Should -Be 'Preserve'
        $finding.RequiresPreservation | Should -BeTrue
        if ($State -eq 'InstalledPendingReboot') {
            ($finding.Reasons -join ' ') | Should -Match 'original update pending reboot'
        }
        else {
            ($finding.Reasons -join ' ') | Should -Match ('Client {0} still needs the original update \(reported state: {1}\)' -f
                $script:lifecycleClientId, $State)
        }
    }

    It 'treats unknown and unrecognized original installation states as unresolved' -TestCases @(
        @{ State = 'Unknown' },
        @{ State = 'UnexpectedState' }
    ) {
        param($State)

        $evidence = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState $State)
        )
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $evidence `
            -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff

        $finding.Status | Should -Be 'Unresolved'
        $finding.RequiresPreservation | Should -BeTrue
    }

    It 'accepts a complete replacement only when each client has installed it under an effective current install approval' {
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $replacement = New-TestCoveredReplacement
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $finding.Status | Should -Be 'Verified'
        $finding.ReplacementCoverageVerified | Should -BeTrue
        $finding.Evidence.ClientAssessments[0].CoveringReplacementRevisions |
            Should -Contain ('{0}:3' -f $script:lifecycleReplacementId)
    }

    It 'allows multiple individually valid replacements to collectively cover different clients' {
        $secondClientId = [guid]'70000000-0000-0000-0000-000000000007'
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -ComputerTargetId $script:lifecycleClientId -InstallationState 'NotInstalled'),
            (New-TestLifecycleReport -ComputerTargetId $secondClientId -InstallationState 'NotInstalled')
        )
        $firstId = $script:lifecycleReplacementId
        $secondId = [guid]'70000000-0000-0000-0000-000000000008'
        $firstIdentity = [pscustomobject]@{ UpdateId = $firstId; RevisionNumber = 3 }
        $secondIdentity = [pscustomobject]@{ UpdateId = $secondId; RevisionNumber = 4 }
        $first = New-TestReplacementEvaluation -UpdateId $firstId -RevisionNumber 3 `
            -Reports @(
                (New-TestLifecycleReport -ComputerTargetId $script:lifecycleClientId -InstallationState 'Installed' `
                    -EffectiveApprovalAction 'Install' -EffectiveApprovalGroupId $script:lifecycleGroupId),
                (New-TestLifecycleReport -ComputerTargetId $secondClientId -InstallationState 'NotApplicable')
            ) -ApprovalRecords @(
                (New-TestLifecycleApproval -RevisionIdentity $firstIdentity)
            )
        $second = New-TestReplacementEvaluation -UpdateId $secondId -RevisionNumber 4 `
            -Reports @(
                (New-TestLifecycleReport -ComputerTargetId $script:lifecycleClientId -InstallationState 'NotApplicable'),
                (New-TestLifecycleReport -ComputerTargetId $secondClientId -InstallationState 'Installed' `
                    -EffectiveApprovalAction 'Install' -EffectiveApprovalGroupId $script:lifecycleGroupId)
            ) -ApprovalRecords @(
                (New-TestLifecycleApproval -RevisionIdentity $secondIdentity)
            )

        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($first, $second) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($first, $second)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $finding.Status | Should -Be 'Verified'
        $finding.Evidence.ClientAssessments.Count | Should -Be 2
        $finding.Evidence.ClientAssessments[0].CoveringReplacementRevisions.Count | Should -Be 1
        $finding.Evidence.ClientAssessments[1].CoveringReplacementRevisions.Count | Should -Be 1
    }

    It 'does not count missing, partial, unrelated-group, optional, pending, stale-revision, or unapproved replacement coverage' -TestCases @(
        @{ Case = 'unapproved'; EffectiveAction = 'NotApproved'; EffectiveGroup = [guid]::Empty; ApprovalGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalState = 'Active'; Optional = $false; Revision = 3 },
        @{ Case = 'unrelated group'; EffectiveAction = 'Install'; EffectiveGroup = [guid]'60000000-0000-0000-0000-000000000009'; ApprovalGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalState = 'Active'; Optional = $false; Revision = 3 },
        @{ Case = 'optional'; EffectiveAction = 'Install'; EffectiveGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalState = 'Active'; Optional = $true; Revision = 3 },
        @{ Case = 'pending approval'; EffectiveAction = 'Install'; EffectiveGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalState = 'Pending'; Optional = $false; Revision = 3 },
        @{ Case = 'wrong revision'; EffectiveAction = 'Install'; EffectiveGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalGroup = [guid]'60000000-0000-0000-0000-000000000006'; ApprovalState = 'Active'; Optional = $false; Revision = 2 }
    ) {
        param($EffectiveAction, $EffectiveGroup, $ApprovalGroup, $ApprovalState, $Optional, $Revision)

        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $replacement = New-TestCoveredReplacement -EffectiveApprovalAction $EffectiveAction `
            -EffectiveApprovalGroupId $EffectiveGroup -ApprovalGroupId $ApprovalGroup `
            -ApprovalState $ApprovalState -IsOptional:$Optional -RevisionNumber 3
        if ($Revision -ne 3) {
            $replacement.ClientEvidence.ApprovalRecords[0].RevisionIdentity.RevisionNumber = $Revision
        }

        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $finding.Status | Should -Be 'Preserve'
        $finding.ReplacementCoverageVerified | Should -BeFalse
    }

    It 'does not use an expired, declined, non-latest, or policy-ineligible replacement' -TestCases @(
        @{ Case = 'expired'; State = 'Expired'; Declined = $true; Latest = $true; Policy = 'Eligible' },
        @{ Case = 'declined'; State = 'Published'; Declined = $true; Latest = $true; Policy = 'Eligible' },
        @{ Case = 'stale revision'; State = 'Published'; Declined = $false; Latest = $false; Policy = 'Eligible' },
        @{ Case = 'subscription/category mismatch'; State = 'Published'; Declined = $false; Latest = $true; Policy = 'Ineligible' },
        @{ Case = 'indeterminate replacement policy'; State = 'Published'; Declined = $false; Latest = $true; Policy = 'Indeterminate' }
    ) {
        param($State, $Declined, $Latest, $Policy)

        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $replacement = New-TestCoveredReplacement -PublicationState $State -IsDeclined $Declined `
            -IsLatestRevision $Latest -PolicyStatus $Policy
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $finding.Status | Should -Be 'Preserve'
        $finding.ReplacementCoverageVerified | Should -BeFalse
    }

    It 'does not let an earlier policy mismatch bypass client-need preservation' {
        $policy = New-PolicyFinding -Status 'Ineligible' -Reasons @('Architecture mismatch.') -Evidence @{}
        $clientEvidence = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $coverage = Get-WsusClientCoverageFinding -OriginalEvidence $clientEvidence `
            -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff
        $lifecycle = Get-WsusUpdateLifecycleFinding -Metadata (
            New-TestLifecycleMetadata -IsSuperseded $false
        ) -ClientCoverageFinding $coverage
        $finding = Get-UpdatePolicyLifecycleFinding -PolicyFinding $policy -LifecycleFinding $lifecycle

        $finding.PolicyStatus | Should -Be 'Ineligible'
        $finding.RequiresPreservation | Should -BeTrue
        $finding.MutationAuthorized | Should -BeFalse
        $finding.Reasons | Should -Contain 'Client 70000000-0000-0000-0000-000000000003 still needs the original update (reported state: NotInstalled).'
    }

    It 'requires successful approval plus verified coverage for future AutoApprove dependency sequencing' -TestCases @(
        @{ Outcome = 'Proposed'; Expected = $false },
        @{ Outcome = 'Skipped'; Expected = $false },
        @{ Outcome = 'Failed'; Expected = $false },
        @{ Outcome = 'Partial'; Expected = $false },
        @{ Outcome = 'Succeeded'; Expected = $true }
    ) {
        param($Outcome, $Expected)

        $coverage = New-TestVerifiedCoverageFinding
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage `
            -AutoApprove -ApprovalOutcome $Outcome `
            -ApprovedReplacementRevisionIdentities @(
                [pscustomobject]@{
                    UpdateId = $script:lifecycleReplacementId
                    RevisionNumber = 3
                }
            )

        $dependency.Satisfied | Should -Be $Expected
    }

    It 'blocks a successful approval operation when per-client coverage remains partial' {
        $coverage = New-TestVerifiedCoverageFinding
        $coverage.Status = 'Preserve'
        $coverage.ReplacementCoverageVerified = $false

        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage `
            -AutoApprove -ApprovalOutcome Succeeded

        $dependency.Satisfied | Should -BeFalse
    }

    It 'verifies existing effective approvals in decline-only mode without creating an approval' {
        $coverage = New-TestVerifiedCoverageFinding
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage

        $dependency.Satisfied | Should -BeTrue
        $dependency.ApprovalOutcome | Should -Be 'NotAttempted'
        $dependency.Reasons | Should -Contain 'Existing effective replacement approvals and per-client coverage were verified; no approval was created.'
    }

    It 'does not accept successful AutoApprove evidence for a revision that did not establish coverage' {
        $coverage = New-TestVerifiedCoverageFinding
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage `
            -AutoApprove -ApprovalOutcome Succeeded -ApprovedReplacementRevisionIdentities @(
                [pscustomobject]@{
                    UpdateId = $script:lifecycleReplacementId
                    RevisionNumber = 2
                }
            )

        $dependency.Satisfied | Should -BeFalse
        $dependency.Reasons | Should -Contain 'Successful approval evidence does not cover every exact replacement revision used for client coverage.'
    }

    It 'does not establish coverage from an update outside the verified supersedence graph' {
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $unrelatedId = [guid]'70000000-0000-0000-0000-000000000010'
        $unrelated = New-TestCoveredReplacement -UpdateId $unrelatedId
        $related = New-TestCoveredReplacement -UpdateId ([guid]'70000000-0000-0000-0000-000000000012')
        $graph = New-TestSupersedenceGraph -OriginalEvidence $original `
            -ReplacementEvaluations @($related)
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($unrelated) -SupersedenceGraph $graph `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $finding.Status | Should -Be 'Preserve'
        $finding.ReplacementCoverageVerified | Should -BeFalse
        $finding.Reasons | Should -Contain ('Replacement {0}:3 is not present in the verified supersedence graph.' -f
            $unrelatedId)
    }

    It 'uses the effective install approval for a client with multiple group memberships' {
        $groups = [guid[]]@($script:lifecycleGroupId, $script:lifecycleOtherGroupId)
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled' -ComputerTargetGroupIds $groups)
        )
        $replacement = New-TestCoveredReplacement -ComputerTargetGroupIds $groups `
            -EffectiveApprovalGroupId $script:lifecycleOtherGroupId `
            -ApprovalGroupId $script:lifecycleOtherGroupId
        $finding = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $finding.Status | Should -Be 'Verified'
        $finding.Evidence.ClientAssessments[0].CoveringReplacementRevisions |
            Should -Contain ('{0}:3' -f $script:lifecycleReplacementId)
    }

    It 'does not produce a superseded retirement candidate when replacement coverage was not requested' {
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'Installed')
        )
        $coverage = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage
        $metadata = New-TestLifecycleMetadata -IsSuperseded $true -SupersedingUpdates @(
            (New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3)
        )
        $finding = Get-WsusUpdateLifecycleFinding -Metadata $metadata `
            -ClientCoverageFinding $coverage -ApprovalDependency $dependency

        $finding.RetirementCandidate | Should -BeFalse
        $finding.RequiresPreservation | Should -BeTrue
    }

    It 'does not produce replacement coverage when the graph root revision is stale or the graph is incomplete' {
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $replacement = New-TestCoveredReplacement
        $graph = New-TestSupersedenceGraph -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement)
        $graph.Root.Identity.RevisionNumber = 2
        $staleRoot = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) -SupersedenceGraph $graph `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $graph = New-TestSupersedenceGraph -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) -Complete $false
        $incomplete = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) -SupersedenceGraph $graph `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $staleRoot.Status | Should -Be 'Unresolved'
        $staleRoot.ReplacementCoverageVerified | Should -BeFalse
        $incomplete.Status | Should -Be 'Unresolved'
        $incomplete.ReplacementCoverageVerified | Should -BeFalse
    }

    It 'preserves a superseded update when lifecycle and client evidence disagree about its direct replacements' {
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $replacement = New-TestCoveredReplacement
        $coverage = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage
        $differentReplacement = New-TestLifecycleUpdate `
            -UpdateId ([guid]'70000000-0000-0000-0000-000000000011') -RevisionNumber 3
        $metadata = New-TestLifecycleMetadata -IsSuperseded $true `
            -SupersedingUpdates @($differentReplacement)
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage
        $finding = Get-WsusUpdateLifecycleFinding -Metadata $metadata `
            -ClientCoverageFinding $coverage -ApprovalDependency $dependency

        $finding.RetirementCandidate | Should -BeFalse
        $finding.RequiresPreservation | Should -BeTrue
        $finding.Reasons | Should -Contain 'Client coverage was evaluated against a different supersedence relationship set; preserve the update.'
    }

    It 'reads the complete client reporting roster once through the documented read-only WSUS API' {
        $server = [pscustomobject]@{
            Targets = @(
                [pscustomobject]@{
                    Id = $script:lifecycleClientId
                    LastReportedStatusTime = $script:lifecycleReportTime
                    ComputerTargetGroupIds = [guid[]]@(
                        $script:lifecycleGroupId, $script:lifecycleOtherGroupId
                    )
                }
            )
        }
        $server | Add-Member ScriptMethod GetComputerTargets {
            return ,$this.Targets
        }

        $roster = Get-WsusComputerReportingRoster -UpdateServer $server

        $roster.Complete | Should -BeTrue
        $roster.Targets.Count | Should -Be 1
        $roster.Targets[0].ComputerTargetId | Should -Be $script:lifecycleClientId
        $roster.Targets[0].ComputerTargetGroupIds.Count | Should -Be 2
    }

    It 'does not treat an empty client roster as complete and propagates systemic roster failures' {
        $emptyServer = [pscustomobject]@{ Targets = @() }
        $emptyServer | Add-Member ScriptMethod GetComputerTargets {
            return ,$this.Targets
        }
        $emptyRoster = Get-WsusComputerReportingRoster -UpdateServer $emptyServer
        $emptyRoster.Complete | Should -BeFalse
        $emptyRoster.Issues | Should -Contain 'The registered client roster is empty; it does not prove that no client needs an update.'

        $update = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $update | Add-Member ScriptMethod GetUpdateApprovals { return ,@() }
        $evidence = Get-WsusUpdateClientEvidence -Update $update `
            -AllComputersGroup 'All Computers' -ComputerRoster $emptyRoster
        $evidence.Complete | Should -BeFalse
        $evidence.ApprovalEvidenceComplete | Should -BeTrue

        $failingServer = [pscustomobject]@{
            ReadFailure = [UnauthorizedAccessException]::new('Fixture roster access denied')
        }
        $failingServer | Add-Member ScriptMethod GetComputerTargets {
            throw $this.ReadFailure
        }
        { Get-WsusComputerReportingRoster -UpdateServer $failingServer } |
            Should -Throw '*Fixture roster access denied*'
    }

    It 'does not create a retirement candidate without client, freshness, relationship, and approval evidence' {
        $metadata = New-TestLifecycleMetadata -IsSuperseded $true -SupersedingUpdates @(
            (New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3)
        )
        $coverage = Get-WsusClientCoverageFinding -OriginalEvidence (
            New-TestLifecycleEvidence -Reports @()
        ) -EvaluationTime $script:lifecycleEvaluationTime -FreshnessCutoff $script:lifecycleFreshnessCutoff `
            -RequireReplacementCoverage
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage
        $finding = Get-WsusUpdateLifecycleFinding -Metadata $metadata `
            -ClientCoverageFinding $coverage -ApprovalDependency $dependency

        $finding.RetirementCandidate | Should -BeFalse
        $finding.RequiresPreservation | Should -BeTrue
        $finding.MutationAuthorized | Should -BeFalse
    }

    It 'marks a superseded update only as a potential candidate after coverage and approval dependency pass' {
        $replacementMetadata = New-TestLifecycleMetadata -UpdateId $script:lifecycleReplacementId `
            -RevisionNumber 3 -IsLatestRevision $true
        $replacementEvaluation = New-TestCoveredReplacement
        $originalEvidence = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $coverage = Get-WsusClientCoverageFinding -OriginalEvidence $originalEvidence `
            -ReplacementEvaluations @($replacementEvaluation) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $originalEvidence `
                -ReplacementEvaluations @($replacementEvaluation)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage
        $dependency = Get-WsusReplacementApprovalDependency -CoverageFinding $coverage
        $metadata = New-TestLifecycleMetadata -IsSuperseded $true -SupersedingUpdates @(
            (New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3)
        )
        $finding = Get-WsusUpdateLifecycleFinding -Metadata $metadata `
            -ClientCoverageFinding $coverage -ApprovalDependency $dependency

        $replacementMetadata.Identity.UpdateId | Should -Be $script:lifecycleReplacementId
        $finding.LifecycleState | Should -Be 'Superseded'
        $finding.RetirementCandidate | Should -BeTrue
        $finding.MutationAuthorized | Should -BeFalse
    }

    It 'acquires client reports and revision-bound approval evidence through the documented read-only APIs' {
        $approvalUpdate = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $approval = [pscustomobject]@{
            ComputerTargetGroupId = $script:lifecycleGroupId
            Action = 'Install'
            State = 'Active'
            IsOptional = $false
            ApprovedUpdate = $approvalUpdate
        }
        $approval | Add-Member ScriptMethod GetUpdate { return $this.ApprovedUpdate }
        $installation = [pscustomobject]@{
            ComputerTargetId = $script:lifecycleClientId
            UpdateId = $script:lifecycleReplacementId
            AssociatedUpdate = $approvalUpdate
            UpdateInstallationState = 'Installed'
            UpdateApprovalAction = 'Install'
            UpdateApprovalTargetGroupId = $script:lifecycleGroupId
        }
        $installation | Add-Member ScriptMethod GetUpdate { return $this.AssociatedUpdate }
        $update = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $update | Add-Member NoteProperty InstallationInformation @($installation)
        $update | Add-Member NoteProperty Approvals @($approval)
        $update | Add-Member ScriptMethod GetUpdateInstallationInfoPerComputerTarget {
            param($TargetGroup)

            if ($TargetGroup -ne 'All Computers') {
                throw 'Unexpected target group.'
            }
            return ,$this.InstallationInformation
        }
        $update | Add-Member ScriptMethod GetUpdateApprovals {
            return ,$this.Approvals
        }
        $roster = [pscustomobject]@{
            Complete = $true
            Targets = @([pscustomobject]@{
                ComputerTargetId = $script:lifecycleClientId
                LastReportedStatusTime = $script:lifecycleReportTime
                ComputerTargetGroupIds = [guid[]]@($script:lifecycleGroupId, $script:lifecycleOtherGroupId)
            })
        }

        $evidence = Get-WsusUpdateClientEvidence -Update $update `
            -AllComputersGroup 'All Computers' -ComputerRoster $roster

        $evidence.Complete | Should -BeTrue
        $evidence.ApprovalEvidenceComplete | Should -BeTrue
        $evidence.Reports[0].EffectiveApprovalAction | Should -Be 'Install'
        $evidence.Reports[0].ComputerTargetGroupIds.Count | Should -Be 2
        $evidence.ApprovalRecords[0].RevisionIdentity.RevisionNumber | Should -Be 3
        $evidence.ApprovalRecords[0].State | Should -Be 'Active'
    }

    It 'rejects client installation evidence bound to a different revision and incomplete approval collections' {
        $wrongRevisionUpdate = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 2
        $installation = [pscustomobject]@{
            ComputerTargetId = $script:lifecycleClientId
            UpdateId = $script:lifecycleReplacementId
            AssociatedUpdate = $wrongRevisionUpdate
            UpdateInstallationState = 'Installed'
            UpdateApprovalAction = 'Install'
            UpdateApprovalTargetGroupId = $script:lifecycleGroupId
        }
        $installation | Add-Member ScriptMethod GetUpdate { return $this.AssociatedUpdate }
        $update = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $update | Add-Member ScriptMethod GetUpdateInstallationInfoPerComputerTarget {
            return ,@($this.InstallationInformation)
        }
        $update | Add-Member NoteProperty InstallationInformation @($installation)
        $update | Add-Member ScriptMethod GetUpdateApprovals { return ,@() }
        $roster = [pscustomobject]@{
            Complete = $true
            Targets = @([pscustomobject]@{
                ComputerTargetId = $script:lifecycleClientId
                LastReportedStatusTime = $script:lifecycleReportTime
                ComputerTargetGroupIds = [guid[]]@($script:lifecycleGroupId)
            })
        }

        $staleEvidence = Get-WsusUpdateClientEvidence -Update $update `
            -AllComputersGroup 'All Computers' -ComputerRoster $roster
        $staleEvidence.Complete | Should -BeFalse
        $staleEvidence.Issues | Should -Contain (
            'Installation evidence for client {0} is bound to a different update or revision.' -f
                $script:lifecycleClientId
        )

        $update | Add-Member ScriptMethod GetUpdateApprovals { return $null } -Force
        $missingApprovals = Get-WsusUpdateClientEvidence -Update $update `
            -AllComputersGroup 'All Computers' -ComputerRoster $roster
        $missingApprovals.ApprovalEvidenceComplete | Should -BeFalse
        $missingApprovals.ApprovalIssues |
            Should -Contain 'WSUS did not return an approval collection for the update revision.'
    }

    It 'returns missing client objects as incomplete evidence and propagates systemic client-report failures' {
        $update = New-TestLifecycleUpdate -UpdateId $script:lifecycleReplacementId -RevisionNumber 3
        $update | Add-Member NoteProperty ReadFailure (
            [Microsoft.UpdateServices.Administration.WsusObjectNotFoundException]::new('Fixture update disappeared')
        )
        $update | Add-Member ScriptMethod GetUpdateInstallationInfoPerComputerTarget {
            throw $this.ReadFailure
        }
        $update | Add-Member ScriptMethod GetUpdateApprovals { return ,@() }
        $roster = [pscustomobject]@{
            Complete = $true
            Targets = @([pscustomobject]@{
                ComputerTargetId = $script:lifecycleClientId
                LastReportedStatusTime = $script:lifecycleReportTime
                ComputerTargetGroupIds = [guid[]]@($script:lifecycleGroupId)
            })
        }

        $missing = Get-WsusUpdateClientEvidence -Update $update `
            -AllComputersGroup 'All Computers' -ComputerRoster $roster
        $missing.Complete | Should -BeFalse
        $missing.Issues | Should -Contain 'A WSUS object was not found while reading per-client installation information: Fixture update disappeared'

        $update.ReadFailure = [UnauthorizedAccessException]::new('Fixture access denied')
        { Get-WsusUpdateClientEvidence -Update $update -AllComputersGroup 'All Computers' -ComputerRoster $roster } |
            Should -Throw '*Fixture access denied*'
    }

    It 'produces idempotent findings on rerun with the same revision-bound evidence' {
        $original = New-TestLifecycleEvidence -Reports @(
            (New-TestLifecycleReport -InstallationState 'NotInstalled')
        )
        $replacement = New-TestCoveredReplacement

        $first = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage
        $second = Get-WsusClientCoverageFinding -OriginalEvidence $original `
            -ReplacementEvaluations @($replacement) `
            -SupersedenceGraph (New-TestSupersedenceGraph -OriginalEvidence $original `
                -ReplacementEvaluations @($replacement)) `
            -EvaluationTime $script:lifecycleEvaluationTime `
            -FreshnessCutoff $script:lifecycleFreshnessCutoff -RequireReplacementCoverage

        $first.Status | Should -Be $second.Status
        $first.Evidence.ClientAssessments.CoveringReplacementRevisions |
            Should -Be $second.Evidence.ClientAssessments.CoveringReplacementRevisions
    }
}
