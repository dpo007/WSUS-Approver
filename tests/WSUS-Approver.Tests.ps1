BeforeAll {
    $scriptPath = Join-Path $PSScriptRoot '..\WSUS-Approver.ps1'
    $tokens = $null
    $parseErrors = $null
    $scriptAst = [System.Management.Automation.Language.Parser]::ParseFile(
        $scriptPath,
        [ref]$tokens,
        [ref]$parseErrors
    )
}

Describe 'WSUS-Approver update deletion safety' {
    It 'parses without errors' {
        $scriptAst | Should -Not -BeNullOrEmpty
        $parseErrors | Should -BeNullOrEmpty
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
