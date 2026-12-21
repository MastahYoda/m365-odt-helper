<#
.SYNOPSIS
    M365 ODT Helper (Enterprise Edition) - Instalacao limpa, reparo profundo e remocao do Microsoft 365 via ODT.
.DESCRIPTION
    Alternativa corporativa ao SaRA (descontinuado) para equipes de TI, Field Service, Intune, GPO e RMM.
    - Download dinamico do ODT mais recente (Microsoft Download Center ID 49117) com fallbacks.
    - Backup preventivo de assinaturas e arquivos .PST do Outlook antes da limpeza.
    - Customizacao de ExcludeApp (Access, Publisher, Groove, Lync) e inclusao de VisioProRetail / ProjectProRetail.
    - Remocao profunda do servico ClickToRunSvc, chaves de registro e tarefas agendadas (corrige erro 30015-45 (1018)).
    - Suporte a modo interativo (irm | iex) e modo silencioso via parametros CLI.
.PARAMETER Action
    Acao a executar: Install, Repair ou Remove.
.PARAMETER License
    Licenca principal: Business (O365BusinessRetail) ou Enterprise (O365ProPlusRetail). Padrao: Business.
.PARAMETER Language
    Idioma de instalacao: pt-br ou en-us. Padrao: pt-br.
.PARAMETER Channel
    Canal de atualizacao do Microsoft 365 (ex: Current, MonthlyEnterprise, SemiAnnual). Padrao: Current.
.PARAMETER ExcludeApps
    Lista de apps a excluir (ex: Access, Publisher, Groove, Lync).
.PARAMETER AddVisio
    Inclui VisioProRetail no configuration.xml.
.PARAMETER AddProject
    Inclui ProjectProRetail no configuration.xml.
.PARAMETER SkipBackup
    Pula o backup preventivo de assinaturas e arquivos .PST do Outlook antes da remocao.
.PARAMETER Silent
    Executa sem menu interativo, com Display Level="None" e sem Read-Host no final.
#>

[CmdletBinding()]
param(
    [ValidateSet("Install", "Repair", "Remove")]
    [string]$Action,

    [ValidateSet("Business", "Enterprise")]
    [string]$License = "Business",

    [ValidateSet("pt-br", "en-us")]
    [string]$Language = "pt-br",

    [ValidateSet("Current", "MonthlyEnterprise", "SemiAnnual", "CurrentPreview")]
    [string]$Channel = "Current",

    [ValidateSet("Access", "Publisher", "Groove", "Lync", "OneNote", "Outlook", "Teams")]
    [string[]]$ExcludeApps = @(),

    [switch]$AddVisio,
    [switch]$AddProject,
    [switch]$SkipBackup,
    [switch]$Silent
)

# Verificacao ativa de Administrador (compativel com execucao via irm | iex)
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host "[ERRO] Abra o PowerShell como Administrador para executar este script." -ForegroundColor Red
    if (-not $Silent) { Read-Host "Pressione ENTER para fechar" }
    exit 1
}

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$Host.UI.RawUI.WindowTitle = "M365 ODT Helper"
$OdtDir = "C:\ODT"
$OdtDownloadPage = "https://www.microsoft.com/en-us/download/details.aspx?id=49117"
$OdtFallbackUrl = "https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe"

function Get-LatestOdtUrl {
    try {
        Write-Host "[*] Consultando versao mais recente do ODT na Microsoft (ID 49117)..." -ForegroundColor Cyan
        $page = Invoke-WebRequest -Uri $OdtDownloadPage -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
        $match = [regex]::Match($page.Content, 'https://download\.microsoft\.com/download/[^"''\s]+/officedeploymenttool_[0-9\-]+\.exe')
        if ($match.Success) {
            Write-Host "[OK] Link dinamico encontrado: $($match.Value)" -ForegroundColor Green
            return $match.Value
        }
    }
    catch {
        Write-Host "[!] Falha ao consultar pagina oficial (ID 49117): $($_.Exception.Message)" -ForegroundColor Yellow
    }
    return $null
}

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

    $installerPath = "$OdtDir\odt.exe"
    $downloaded = $false

    # 1. Tentativa dinamica (ID 49117)
    $dynamicUrl = Get-LatestOdtUrl
    if ($dynamicUrl) {
        try {
            Write-Host "[*] Baixando ODT mais recente..." -ForegroundColor Yellow
            Invoke-WebRequest -Uri $dynamicUrl -OutFile $installerPath -UseBasicParsing -ErrorAction Stop
            $downloaded = $true
        }
        catch {
            Write-Host "[!] Falha no download dinamico. Tentando URL de fallback..." -ForegroundColor Yellow
        }
    }

    # 2. Fallback para URL fixa validada
    if (-not $downloaded) {
        try {
            Write-Host "[*] Baixando ODT via fallback direto da Microsoft..." -ForegroundColor Yellow
            Invoke-WebRequest -Uri $OdtFallbackUrl -OutFile $installerPath -UseBasicParsing -ErrorAction Stop
            $downloaded = $true
        }
        catch {
            Write-Host "[!] Fallback direto falhou. Tentando via winget..." -ForegroundColor Yellow
        }
    }

    if ($downloaded -and (Test-Path $installerPath)) {
        Start-Process -FilePath $installerPath -ArgumentList "/extract:$OdtDir /quiet" -Wait
        Remove-Item $installerPath -Force -ErrorAction SilentlyContinue
    }

    # 3. Fallback via winget
    if (-not (Test-Path "$OdtDir\setup.exe")) {
        try {
            winget source reset --force | Out-Null
            winget source update | Out-Null
            winget install --id Microsoft.OfficeDeploymentTool --source winget --accept-source-agreements --accept-package-agreements --silent
            if (Test-Path "$env:ProgramFiles\OfficeDeploymentTool\setup.exe") {
                Copy-Item "$env:ProgramFiles\OfficeDeploymentTool\setup.exe" "$OdtDir\" -Force
            }
        }
        catch {
            Write-Host "[!] Fallback via winget falhou." -ForegroundColor Yellow
        }
    }

    if (Test-Path "$OdtDir\setup.exe") {
        Write-Host "[OK] ODT pronto em $OdtDir." -ForegroundColor Green
        return $true
    } else {
        Write-Host "[ERRO] Nao foi possivel obter o setup.exe. Verifique a conexao com a internet ou firewall." -ForegroundColor Red
        return $false
    }
}

function Backup-OutlookData {
    if ($SkipBackup) {
        Write-Host "[!] Backup preventivo do Outlook ignorado (-SkipBackup)." -ForegroundColor Yellow
        return
    }

    Write-Host "`n[*] Iniciando backup preventivo do Outlook..." -ForegroundColor Cyan
    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $backupRoot = Join-Path $OdtDir "Backup_Outlook_$timestamp"
    $sigSource = Join-Path $env:APPDATA "Microsoft\Signatures"
    $docPaths = @(
        [Environment]::GetFolderPath("MyDocuments"),
        "$env:USERPROFILE\Documents\Outlook Files",
        "$env:USERPROFILE\Documents\Arquivos do Outlook",
        "$env:OneDrive\Documents\Outlook Files",
        "$env:OneDrive\Documentos\Arquivos do Outlook"
    ) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique

    $hasData = $false

    if (Test-Path $sigSource) {
        $sigItems = Get-ChildItem -Path $sigSource -ErrorAction SilentlyContinue
        if ($sigItems) {
            $sigDest = Join-Path $backupRoot "Signatures"
            New-Item -ItemType Directory -Path $sigDest -Force | Out-Null
            Copy-Item -Path "$sigSource\*" -Destination $sigDest -Recurse -Force -ErrorAction SilentlyContinue
            Write-Host "[OK] Assinaturas do Outlook salvas em $sigDest" -ForegroundColor Green
            $hasData = $true
        }
    }

    $pstFiles = @()
    foreach ($dir in $docPaths) {
        $found = Get-ChildItem -Path $dir -Filter "*.pst" -Recurse -Depth 2 -ErrorAction SilentlyContinue
        if ($found) { $pstFiles += $found }
    }
    $pstFiles = $pstFiles | Sort-Object -Property FullName -Unique

    if ($pstFiles.Count -gt 0) {
        $pstDest = Join-Path $backupRoot "PST"
        New-Item -ItemType Directory -Path $pstDest -Force | Out-Null
        foreach ($pst in $pstFiles) {
            try {
                Copy-Item -Path $pst.FullName -Destination $pstDest -Force -ErrorAction Stop
                Write-Host "[OK] PST salvo: $($pst.Name)" -ForegroundColor Green
                $hasData = $true
            }
            catch {
                Write-Host "[!] Nao foi possivel copiar $($pst.Name): $($_.Exception.Message)" -ForegroundColor Yellow
            }
        }
    }

    if (-not $hasData) {
        Write-Host "[*] Nenhuma assinatura ou arquivo .PST encontrado para backup." -ForegroundColor Gray
    } else {
        Write-Host "[OK] Backup preventivo concluido em: $backupRoot" -ForegroundColor Green
    }
}

function Remove-OfficeClean {
    Write-Host "`n[*] Encerrando processos do Office..." -ForegroundColor Cyan
    $procs = "winword","excel","powerpnt","outlook","onenote","teams","msaccess","mspub","OfficeClickToRun","setup"
    foreach ($p in $procs) {
        Get-Process -Name $p -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }

    Backup-OutlookData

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

function Build-InstallXml {
    param(
        [string]$ProductId,
        [string]$LangId,
        [string]$UpdateChannel,
        [string[]]$Excluded,
        [bool]$IncludeVisio,
        [bool]$IncludeProject,
        [bool]$IsSilent
    )

    $excludeLines = ""
    if ($Excluded -and $Excluded.Count -gt 0) {
        foreach ($app in $Excluded) {
            $excludeLines += "`n      <ExcludeApp ID=`"$app`" />"
        }
    }

    $extraProducts = ""
    if ($IncludeVisio) {
        $extraProducts += @"

    <Product ID="VisioProRetail">
      <Language ID="$LangId" />
    </Product>
"@
    }
    if ($IncludeProject) {
        $extraProducts += @"

    <Product ID="ProjectProRetail">
      <Language ID="$LangId" />
    </Product>
"@
    }

    $displayLevel = if ($IsSilent) { "None" } else { "Full" }

    return @"
<Configuration>
  <Add OfficeClientEdition="64" Channel="$UpdateChannel">
    <Product ID="$ProductId">
      <Language ID="$LangId" />$excludeLines
    </Product>$extraProducts
  </Add>
  <Display Level="$displayLevel" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="1" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
</Configuration>
"@
}

function Install-Office {
    param(
        [string]$Lic,
        [string]$Lang,
        [string]$UpdateChannel,
        [string[]]$Excluded,
        [bool]$IncludeVisio,
        [bool]$IncludeProject,
        [bool]$IsSilent
    )

    $productId = if ($Lic -eq "Enterprise") { "O365ProPlusRetail" } else { "O365BusinessRetail" }
    $xmlContent = Build-InstallXml -ProductId $productId -LangId $Lang -UpdateChannel $UpdateChannel -Excluded $Excluded -IncludeVisio $IncludeVisio -IncludeProject $IncludeProject -IsSilent $IsSilent
    $installXmlPath = "$OdtDir\instalar-$Lang.xml"
    $xmlContent | Set-Content -Path $installXmlPath -Encoding UTF8

    Write-Host "`n[*] Iniciando instalacao: $productId ($Lang, 64 bits, Canal: $UpdateChannel)" -ForegroundColor Yellow
    if ($Excluded.Count -gt 0) { Write-Host "[*] Apps excluidos: $($Excluded -join ', ')" -ForegroundColor Cyan }
    if ($IncludeVisio) { Write-Host "[*] Adicional: VisioProRetail" -ForegroundColor Cyan }
    if ($IncludeProject) { Write-Host "[*] Adicional: ProjectProRetail" -ForegroundColor Cyan }

    Start-Process -FilePath "$OdtDir\setup.exe" -ArgumentList "/configure $installXmlPath" -Wait
    Write-Host "[OK] Processo de instalacao finalizado!" -ForegroundColor Green
}

# --- Fluxo Principal: CLI / Silencioso vs Interativo ---
if ($Action) {
    if (-not (Ensure-ODT)) { exit 1 }

    switch ($Action) {
        "Install" {
            Install-Office -Lic $License -Lang $Language -UpdateChannel $Channel -Excluded $ExcludeApps -IncludeVisio $AddVisio.IsPresent -IncludeProject $AddProject.IsPresent -IsSilent $Silent.IsPresent
        }
        "Repair" {
            Remove-OfficeClean
            Install-Office -Lic $License -Lang $Language -UpdateChannel $Channel -Excluded $ExcludeApps -IncludeVisio $AddVisio.IsPresent -IncludeProject $AddProject.IsPresent -IsSilent $Silent.IsPresent
        }
        "Remove" {
            Remove-OfficeClean
        }
    }

    if (-not $Silent) {
        Write-Host ""
        Read-Host "Pressione ENTER para fechar"
    }
    exit 0
}

# --- Menu Interativo ---
Clear-Host
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "   M365 ODT Helper (Enterprise) - Suporte & Deploy   " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "  [1] Instalacao limpa do zero (Maquina nova)"
Write-Host "  [2] Reparo completo (Backup Outlook + Limpa + Instala)"
Write-Host "  [3] Apenas desinstalar/limpar Office antigo"
Write-Host "  [0] Sair"
Write-Host "=====================================================" -ForegroundColor Cyan

$menuChoice = Read-Host "Escolha uma opcao"
if ($menuChoice -eq "0") {
    Write-Host "[*] Saindo..." -ForegroundColor Gray
    exit 0
}

if ($menuChoice -notin @("1", "2", "3")) {
    Write-Host "[ERRO] Opcao invalida." -ForegroundColor Red
    Read-Host "Pressione ENTER para fechar"
    exit 1
}

if (-not (Ensure-ODT)) {
    Read-Host "Pressione ENTER para fechar"
    exit 1
}

if ($menuChoice -in @("1", "2")) {
    Write-Host "`nSelecione o tipo de licenca:" -ForegroundColor Cyan
    Write-Host "  [1] Microsoft 365 Apps for Business (O365BusinessRetail)"
    Write-Host "  [2] Microsoft 365 Apps for Enterprise - E3/E5 (O365ProPlusRetail)"
    $licChoice = Read-Host "Opcao [1]"
    $selLicense = if ($licChoice -eq "2") { "Enterprise" } else { "Business" }

    Write-Host "`nSelecione o idioma:" -ForegroundColor Cyan
    Write-Host "  [1] Portugues - Brasil (pt-br)"
    Write-Host "  [2] Ingles - EUA (en-us)"
    $langChoice = Read-Host "Opcao [1]"
    $selLang = if ($langChoice -eq "2") { "en-us" } else { "pt-br" }

    Write-Host "`nExcluir aplicativos pouco usados? (ex: Access,Publisher,Groove,Lync)" -ForegroundColor Cyan
    Write-Host "  [1] Manter pacote completo"
    Write-Host "  [2] Excluir padrao corporativo (Access, Publisher, Groove, Lync)"
    Write-Host "  [3] Digitar manualmente"
    $exChoice = Read-Host "Opcao [1]"
    $selExclude = @()
    if ($exChoice -eq "2") {
        $selExclude = @("Access", "Publisher", "Groove", "Lync")
    } elseif ($exChoice -eq "3") {
        $manualEx = Read-Host "Informe os IDs separados por virgula (ex: Access,Publisher)"
        if ($manualEx) {
            $selExclude = $manualEx.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        }
    }

    $visioInput = Read-Host "`nIncluir VisioProRetail? (s/N)"
    $selVisio = $visioInput -match "^[sSyY]$"

    $projInput = Read-Host "Incluir ProjectProRetail? (s/N)"
    $selProject = $projInput -match "^[sSyY]$"
}

switch ($menuChoice) {
    "1" {
        Install-Office -Lic $selLicense -Lang $selLang -UpdateChannel $Channel -Excluded $selExclude -IncludeVisio $selVisio -IncludeProject $selProject -IsSilent $false
    }
    "2" {
        Remove-OfficeClean
        Install-Office -Lic $selLicense -Lang $selLang -UpdateChannel $Channel -Excluded $selExclude -IncludeVisio $selVisio -IncludeProject $selProject -IsSilent $false
        Write-Host "`n[!] Recomenda-se reiniciar o computador para concluir." -ForegroundColor Yellow
    }
    "3" {
        Remove-OfficeClean
        Write-Host "`n[!] Recomenda-se reiniciar o computador para concluir." -ForegroundColor Yellow
    }
}

Write-Host ""
Read-Host "Pressione ENTER para fechar"
