# Verificacao ativa de Administrador (compativel com execucao via irm | iex)
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host "[ERRO] Abra o PowerShell como Administrador para executar este script." -ForegroundColor Red
    return
}

$Host.UI.RawUI.WindowTitle = "M365 ODT Helper"
$OdtDir = "C:\ODT"
$OdtDirectUrl = "https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe"

function Ensure-ODT {
    Write-Host "`n[*] Verificando Office Deployment Tool (ODT)..." -ForegroundColor Cyan

    if (-not (Test-Path $OdtDir)) {
        New-Item -ItemType Directory -Path $OdtDir -Force | Out-Null
    }

    if (Test-Path "$OdtDir\setup.exe") {
        Write-Host "[OK] setup.exe encontrado em $OdtDir." -ForegroundColor Green
        return $true
    }

    if (Test-Path "$env:ProgramFiles\OfficeDeploymentTool\setup.exe") {
        Copy-Item "$env:ProgramFiles\OfficeDeploymentTool\setup.exe" "$OdtDir\" -Force
        Write-Host "[OK] setup.exe copiado de Program Files." -ForegroundColor Green
        return $true
    }

    Write-Host "[*] Baixando ODT diretamente da Microsoft..." -ForegroundColor Yellow
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $installerPath = "$OdtDir\odt.exe"
        Invoke-WebRequest -Uri $OdtDirectUrl -OutFile $installerPath -UseBasicParsing -ErrorAction Stop
        Start-Process -FilePath $installerPath -ArgumentList "/extract:$OdtDir /quiet" -Wait
        Remove-Item $installerPath -Force -ErrorAction SilentlyContinue
    }
    catch {
        Write-Host "[!] Download direto falhou. Tentando via winget..." -ForegroundColor Yellow
        winget source reset --force | Out-Null
        winget source update | Out-Null
        winget install --id Microsoft.OfficeDeploymentTool --source winget --accept-source-agreements --accept-package-agreements --silent
        if (Test-Path "$env:ProgramFiles\OfficeDeploymentTool\setup.exe") {
            Copy-Item "$env:ProgramFiles\OfficeDeploymentTool\setup.exe" "$OdtDir\" -Force
        }
    }

    if (Test-Path "$OdtDir\setup.exe") {
        Write-Host "[OK] ODT pronto em $OdtDir." -ForegroundColor Green
        return $true
    } else {
        Write-Host "[ERRO] Nao foi possivel obter o setup.exe. Verifique a conexao com a internet." -ForegroundColor Red
        return $false
    }
}

function Remove-OfficeClean {
    Write-Host "`n[*] Encerrando processos do Office..." -ForegroundColor Cyan
    $procs = "winword","excel","powerpnt","outlook","onenote","teams","msaccess","mspub","OfficeClickToRun","setup"
    foreach ($p in $procs) {
        Get-Process -Name $p -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }

    $removeXml = @"
<Configuration>
  <Remove All="TRUE" />
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
</Configuration>
"@
    $removeXmlPath = "$OdtDir\remover-office.xml"
    $removeXml | Set-Content -Path $removeXmlPath -Encoding UTF8

    Write-Host "[*] Executando desinstalacao via ODT (aguarde alguns minutos)..." -ForegroundColor Yellow
    Start-Process -FilePath "$OdtDir\setup.exe" -ArgumentList "/configure $removeXmlPath" -Wait

    Write-Host "[*] Removendo servico ClickToRunSvc, chaves de registro e tarefas agendadas..." -ForegroundColor Cyan
    Stop-Service ClickToRunSvc -Force -ErrorAction SilentlyContinue
    sc.exe delete ClickToRunSvc | Out-Null

    $regPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun",
        "HKLM:\SOFTWARE\Microsoft\Office\16.0",
        "HKCU:\Software\Microsoft\Office\16.0"
    )
    foreach ($reg in $regPaths) {
        Remove-Item -Path $reg -Recurse -Force -ErrorAction SilentlyContinue
    }

    Get-ScheduledTask -TaskPath "\Microsoft\Office\" -ErrorAction SilentlyContinue |
        Unregister-ScheduledTask -Confirm:$false -ErrorAction SilentlyContinue

    Write-Host "[*] Limpando pastas residuais e cache temporario..." -ForegroundColor Cyan
    $residualPaths = @(
        "$env:ProgramFiles\Microsoft Office",
        "${env:ProgramFiles(x86)}\Microsoft Office",
        "$env:ProgramData\Microsoft\ClickToRun",
        "$env:LOCALAPPDATA\Microsoft\Office"
    )
    foreach ($path in $residualPaths) {
        if (Test-Path $path) {
            Remove-Item -Path $path -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
    Remove-Item -Path "$env:TEMP\*" -Recurse -Force -ErrorAction SilentlyContinue

    Write-Host "[OK] Limpeza profunda concluida." -ForegroundColor Green
}

function Install-Office {
    Write-Host "`nSelecione o tipo de licenca:" -ForegroundColor Cyan
    Write-Host "  [1] Microsoft 365 Apps for Business (O365BusinessRetail)"
    Write-Host "  [2] Microsoft 365 Apps for Enterprise - E3/E5 (O365ProPlusRetail)"
    $licChoice = Read-Host "Opcao [1]"
    $productId = if ($licChoice -eq "2") { "O365ProPlusRetail" } else { "O365BusinessRetail" }

    Write-Host "`nSelecione o idioma:" -ForegroundColor Cyan
    Write-Host "  [1] Portugues - Brasil (pt-br)"
    Write-Host "  [2] Ingles - EUA (en-us)"
    $langChoice = Read-Host "Opcao [1]"
    $langId = if ($langChoice -eq "2") { "en-us" } else { "pt-br" }

    $installXml = @"
<Configuration>
  <Add OfficeClientEdition="64" Channel="Current">
    <Product ID="$productId">
      <Language ID="$langId" />
    </Product>
  </Add>
  <Display Level="Full" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="1" />
</Configuration>
"@
    $installXmlPath = "$OdtDir\instalar-$langId.xml"
    $installXml | Set-Content -Path $installXmlPath -Encoding UTF8

    Write-Host "`n[*] Iniciando instalacao: $productId ($langId, 64 bits)..." -ForegroundColor Yellow
    Start-Process -FilePath "$OdtDir\setup.exe" -ArgumentList "/configure $installXmlPath" -Wait
    Write-Host "[OK] Processo de instalacao finalizado!" -ForegroundColor Green
}

# --- Menu Principal ---
Clear-Host
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "       M365 ODT Helper - Suporte & Deployment        " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "  [1] Instalacao limpa do zero (Maquina nova)"
Write-Host "  [2] Reparo completo (Remove tudo + Registro + Reinstala)"
Write-Host "  [3] Apenas desinstalar/limpar Office antigo"
Write-Host "  [0] Sair"
Write-Host "=====================================================" -ForegroundColor Cyan

$action = Read-Host "Escolha uma opcao"

switch ($action) {
    "1" {
        if (Ensure-ODT) { Install-Office }
    }
    "2" {
        if (Ensure-ODT) {
            Remove-OfficeClean
            Install-Office
            Write-Host "`n[DICA] Recomenda-se reiniciar o computador." -ForegroundColor Yellow
        }
    }
    "3" {
        if (Ensure-ODT) {
            Remove-OfficeClean
            Write-Host "`n[DICA] Recomenda-se reiniciar o computador." -ForegroundColor Yellow
        }
    }
    "0" {
        Write-Host "Saindo..." -ForegroundColor Gray
        exit 0
    }
    default {
        Write-Host "[ERRO] Opcao invalida." -ForegroundColor Red
    }
}

Write-Host ""
Read-Host "Pressione ENTER para fechar"
