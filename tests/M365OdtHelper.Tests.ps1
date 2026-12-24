BeforeAll {
    $script:ScriptPath = (Resolve-Path (Join-Path $PSScriptRoot '..\scripts\m365-odt-helper.ps1')).Path
    $tokens = $null
    $errors = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ScriptPath, [ref]$tokens, [ref]$errors)
    $script:ParseErrors = $errors

    # Carrega apenas funcoes e constantes necessarias sem executar o fluxo principal
    $script:AllowedExcludeApps = @('Access', 'Publisher', 'Groove', 'Lync', 'OneNote', 'Outlook', 'Teams')
    $script:Utf8NoBom = [System.Text.UTF8Encoding]::new($false)

    foreach ($fnName in @('Resolve-ExcludeApps', 'New-InstallXml', 'Write-Utf8NoBom')) {
        $fnAst = $script:Ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $fnName
        }, $true)
        if ($fnAst) {
            . ([scriptblock]::Create($fnAst.Extent.Text))
        }
    }
}

Describe 'm365-odt-helper.ps1 - Sintaxe e Contrato' {
    It 'nao possui erros de sintaxe AST' {
        $script:ParseErrors.Count | Should -Be 0
    }

    It 'suporta SupportsShouldProcess (-WhatIf/-Confirm)' {
        $script:ScriptPath | Should -FileContentMatch 'SupportsShouldProcess\s*=\s*\$true'
    }

    It 'nao apaga $env:TEMP inteiro' {
        $content = Get-Content -LiteralPath $script:ScriptPath -Raw
        $content | Should -Not -Match 'Remove-Item[^\r\n]*\$env:TEMP\\\*'
    }

    It 'valida assinatura Authenticode da Microsoft' {
        $script:ScriptPath | Should -FileContentMatch 'Get-AuthenticodeSignature'
        $script:ScriptPath | Should -FileContentMatch 'Microsoft Corporation'
    }
}

Describe 'Resolve-ExcludeApps' {
    It 'normaliza lista separada por virgula e case-insensitive' {
        $result = Resolve-ExcludeApps -InputApps @('access, publisher , GROOVE')
        $result | Should -Be @('Access', 'Publisher', 'Groove')
    }

    It 'remove duplicatas' {
        $result = Resolve-ExcludeApps -InputApps @('Lync', 'lync', 'Teams')
        $result | Should -Be @('Lync', 'Teams')
    }

    It 'rejeita aplicativos invalidos ou tentativa de injecao XML' {
        { Resolve-ExcludeApps -InputApps @('Access" /><Evil attr="1') } | Should -Throw
        { Resolve-ExcludeApps -InputApps @('FakeApp') } | Should -Throw
    }
}

Describe 'New-InstallXml e Write-Utf8NoBom' {
    It 'gera XML valido com arquitetura 64 bits, Visio e Project' {
        $xmlText = New-InstallXml -ProductId 'O365ProPlusRetail' -LangId 'pt-br' -UpdateChannel 'MonthlyEnterprise' -Edition '64' -Excluded @('Access', 'Publisher') -IncludeVisio $true -IncludeProject $true -IsSilent $true
        $xml = [xml]$xmlText
        $xml.Configuration.Add.OfficeClientEdition | Should -Be '64'
        $xml.Configuration.Add.Channel | Should -Be 'MonthlyEnterprise'
        $xml.Configuration.Display.Level | Should -Be 'None'
        $xml.Configuration.Add.Product.ID | Should -Contain 'O365ProPlusRetail'
        $xml.Configuration.Add.Product.ID | Should -Contain 'VisioProRetail'
        $xml.Configuration.Add.Product.ID | Should -Contain 'ProjectProRetail'
    }

    It 'gera XML valido para 32 bits' {
        $xmlText = New-InstallXml -ProductId 'O365BusinessRetail' -LangId 'es-es' -UpdateChannel 'Current' -Edition '32'
        $xml = [xml]$xmlText
        $xml.Configuration.Add.OfficeClientEdition | Should -Be '32'
        $xml.Configuration.Add.Product.Language.ID | Should -Be 'es-es'
    }

    It 'grava XML em UTF-8 sem BOM' {
        $tmpFile = Join-Path $TestDrive 'sample.xml'
        Write-Utf8NoBom -Path $tmpFile -Content '<Configuration />'
        $bytes = [System.IO.File]::ReadAllBytes($tmpFile)
        # UTF-8 BOM e EF BB BF
        ($bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -Be $false
    }
}
