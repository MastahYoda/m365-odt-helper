<#
.SYNOPSIS
    M365 ODT Helper (Enterprise Edition) - Instalacao limpa, reparo profundo e remocao do Microsoft 365 via ODT.
.DESCRIPTION
    Alternativa corporativa ao SaRA (descontinuado) para equipes de TI, Field Service, Intune, GPO e RMM.
    - Download dinamico do ODT mais recente (Microsoft Download Center ID 49117) com fallbacks (winget e URL fixa) e validacao Authenticode.
    - Backup preventivo de assinaturas e arquivos .PST do Outlook com deteccao de perfil do usuario alvo e verificacao de espaco em disco.
    - Customizacao validada de ExcludeApp (Access, Publisher, Groove, Lync, OneNote, Outlook, Teams) e inclusao de VisioProRetail / ProjectProRetail.
    - Suporte a arquitetura 64 bits e 32 bits, multiplos canais e escape XML seguro sem BOM (compativel com PS 5.1 e PS 7+).
    - Remocao profunda do servico ClickToRunSvc, chaves de registro e tarefas agendadas (corrige erro 30015-45 (1018)) sem apagar $env:TEMP inteiro.
    - Suporte a -WhatIf / -Confirm, logging persistente em arquivo, codigos de saida padronizados (incluindo 3010) e execucao segura via irm | iex.
.PARAMETER Action
    Acao a executar: Install, Repair ou Remove. Se omitido, abre o menu interativo.
.PARAMETER License
    Licenca principal: Business (O365BusinessRetail) ou Enterprise (O365ProPlusRetail). Padrao: Business.
.PARAMETER Language
    Idioma de instalacao: pt-br, en-us ou es-es. Padrao: pt-br.
.PARAMETER Channel
    Canal de atualizacao do Microsoft 365: Current, MonthlyEnterprise, SemiAnnual ou CurrentPreview. Padrao: Current.
.PARAMETER Architecture
    Arquitetura do Office: 64 ou 32. Padrao: 64.
.PARAMETER ExcludeApps
    Lista de apps a excluir: Access, Publisher, Groove, Lync, OneNote, Outlook, Teams. Aceita array ou lista separada por virgula.
.PARAMETER AddVisio
    Inclui VisioProRetail no configuration.xml.
.PARAMETER AddProject
    Inclui ProjectProRetail no configuration.xml.
.PARAMETER SkipBackup
    Pula o backup preventivo de assinaturas e arquivos .PST do Outlook antes da remocao.
.PARAMETER Silent
    Executa sem menu interativo, com Display Level="None" e sem Read-Host no final.
.PARAMETER OdtDir
    Diretorio de trabalho do ODT e backups. Padrao: C:\ProgramData\M365-ODT-Helper.
.PARAMETER LogPath
    Caminho opcional do arquivo de log. Padrao: <OdtDir>\logs\m365-odt-helper_<timestamp>.log.
.PARAMETER TargetUser
    Nome de usuario (ex: DOMAIN\user ou user) ou caminho do perfil para backup/limpeza de HKCU quando executado como SYSTEM ou outro admin.
.EXAMPLE
    .\m365-odt-helper.ps1 -Action Repair -License Enterprise -Language pt-br -ExcludeApps Access,Publisher,Groove,Lync -Silent
.EXAMPLE
    .\m365-odt-helper.ps1 -Action Remove -WhatIf
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [ValidateSet('', 'Install', 'Repair', 'Remove')]
    [string]$Action = '',

    [ValidateSet('Business', 'Enterprise')]
    [string]$License = 'Business',

    [ValidateSet('pt-br', 'en-us', 'es-es')]
    [string]$Language = 'pt-br',

    [ValidateSet('Current', 'MonthlyEnterprise', 'SemiAnnual', 'CurrentPreview')]
    [string]$Channel = 'Current',

    [ValidateSet('64', '32')]
    [string]$Architecture = '64',

    [string[]]$ExcludeApps = @(),

    [switch]$AddVisio,
    [switch]$AddProject,
    [switch]$SkipBackup,
    [switch]$Silent,

    [string]$OdtDir = (Join-Path -Path $env:ProgramData -ChildPath 'M365-ODT-Helper'),
    [string]$LogPath,
    [string]$TargetUser
)

#region Configuracao Global e Constantes
$script:AllowedExcludeApps = @('Access', 'Publisher', 'Groove', 'Lync', 'OneNote', 'Outlook', 'Teams')
$script:OdtDownloadPage = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'
$script:OdtFallbackUrl = 'https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe'
$script:IsFileExecution = [bool]$MyInvocation.MyCommand.Path
$script:Utf8NoBom = [System.Text.UTF8Encoding]::new($false)
$script:LogFile = $null
$script:BackupRoot = $null

$script:ExitCodes = @{
    Success        = 0
    GeneralError   = 1
    OdtError       = 2
    RemoveError    = 3
    InstallError   = 4
    RebootRequired = 3010
}
#endregion

#region Helpers de Log, Encoding, Seguranca e Validacao
function Initialize-LogFile {
    [CmdletBinding()]
    param([string]$RequestedPath)

    try {
        if ($RequestedPath) {
            $script:LogFile = $RequestedPath
        }
        else {
            $logDir = Join-Path -Path $OdtDir -ChildPath 'logs'
            $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
            $script:LogFile = Join-Path -Path $logDir -ChildPath "m365-odt-helper_$stamp.log"
        }

        $parent = Split-Path -Path $script:LogFile -Parent
        if ($parent -and -not (Test-Path -LiteralPath $parent)) {
            New-Item -ItemType Directory -Path $parent -Force -ErrorAction Stop | Out-Null
        }

        $header = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [INFO] ==== M365 ODT Helper iniciado (PS $($PSVersionTable.PSVersion)) ===="
        [System.IO.File]::AppendAllText($script:LogFile, "$header`r`n", $script:Utf8NoBom)
    }
    catch {
        $script:LogFile = $null
        Write-Warning "Nao foi possivel inicializar arquivo de log: $($_.Exception.Message)"
    }
}

function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR')]
        [string]$Level = 'INFO'
    )

    $prefixMap = @{
        INFO  = '[*]'
        OK    = '[OK]'
        WARN  = '[!]'
        ERROR = '[ERRO]'
    }
    $colorMap = @{
        INFO  = 'Cyan'
        OK    = 'Green'
        WARN  = 'Yellow'
        ERROR = 'Red'
    }

    $consoleLine = "$($prefixMap[$Level]) $Message"
    Write-Host $consoleLine -ForegroundColor $colorMap[$Level]

    if ($script:LogFile) {
        try {
            $fileLine = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [$Level] $Message"
            [System.IO.File]::AppendAllText($script:LogFile, "$fileLine`r`n", $script:Utf8NoBom)
        }
        catch {
            # Evita interromper a execucao caso o log fique indisponivel
        }
    }
}

function Write-Utf8NoBom {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$Content
    )

    $parent = Split-Path -Path $Path -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force -ErrorAction Stop | Out-Null
    }
    [System.IO.File]::WriteAllText($Path, $Content, $script:Utf8NoBom)
}

function Enable-ModernTls {
    try {
        $protocols = [Net.SecurityProtocolType]::Tls12
        if ([Enum]::GetNames([Net.SecurityProtocolType]) -contains 'Tls13') {
            $protocols = $protocols -bor [Net.SecurityProtocolType]::Tls13
        }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor $protocols
    }
    catch {
        Write-Log -Message "Nao foi possivel ajustar TLS automaticamente: $($_.Exception.Message)" -Level 'WARN'
    }
}

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Resolve-ExcludeApps {
    [CmdletBinding()]
    param([string[]]$InputApps)

    $normalized = @()
    $invalid = @()

    foreach ($entry in @($InputApps)) {
        if ([string]::IsNullOrWhiteSpace($entry)) { continue }
        foreach ($token in $entry.Split(',')) {
            $trimmed = $token.Trim()
            if (-not $trimmed) { continue }
            $canonical = $script:AllowedExcludeApps | Where-Object { $_ -ieq $trimmed } | Select-Object -First 1
            if ($canonical) {
                $normalized += $canonical
            }
            else {
                $invalid += $trimmed
            }
        }
    }

    if ($invalid.Count -gt 0) {
        $allowedList = $script:AllowedExcludeApps -join ', '
        throw "Aplicativo(s) invalido(s) em -ExcludeApps: $($invalid -join ', '). Permitidos: $allowedList."
    }

    return @($normalized | Select-Object -Unique)
}

function Test-MicrosoftSignature {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath
    )

    if (-not (Test-Path -LiteralPath $FilePath)) {
        return $false
    }

    try {
        $sig = Get-AuthenticodeSignature -FilePath $FilePath -ErrorAction Stop
        if ($sig.Status -ne [System.Management.Automation.SignatureStatus]::Valid) {
            Write-Log -Message "Assinatura digital invalida em '$FilePath': $($sig.Status)" -Level 'ERROR'
            return $false
        }

        $subject = if ($sig.SignerCertificate) { $sig.SignerCertificate.Subject } else { '' }
        if ($subject -notmatch 'O=Microsoft Corporation') {
            Write-Log -Message "Arquivo '$FilePath' nao e assinado pela Microsoft Corporation (Subject: $subject)." -Level 'ERROR'
            return $false
        }

        return $true
    }
    catch {
        Write-Log -Message "Falha ao verificar assinatura digital de '$FilePath': $($_.Exception.Message)" -Level 'ERROR'
        return $false
    }
}

function Complete-Execution {
    param([int]$ExitCode)

    Write-Log -Message "Execucao encerrada com codigo de saida: $ExitCode" -Level $(if ($ExitCode -eq 0 -or $ExitCode -eq 3010) { 'INFO' } else { 'ERROR' })
    if ($script:LogFile) {
        Write-Host "    Log salvo em: $script:LogFile" -ForegroundColor Gray
    }

    if (-not $Silent) {
        Write-Host ''
        Read-Host 'Pressione ENTER para fechar' | Out-Null
    }

    $global:LASTEXITCODE = $ExitCode
    if ($script:IsFileExecution) {
        exit $ExitCode
    }
    return $ExitCode
}

function Resolve-TargetUserContext {
    [CmdletBinding()]
    param([string]$RequestedUser)

    $context = [ordered]@{
        UserName    = $env:USERNAME
        Sid         = ([Security.Principal.WindowsIdentity]::GetCurrent()).User.Value
        ProfilePath = $env:USERPROFILE
        AppData     = $env:APPDATA
        LocalAppData = $env:LOCALAPPDATA
        OneDrive    = [Environment]::GetEnvironmentVariable('OneDrive')
        RegistryRoot = 'HKCU:'
        IsSystem    = ([Security.Principal.WindowsIdentity]::GetCurrent()).IsSystem
    }

    $profileListKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'

    if ($RequestedUser) {
        if (Test-Path -LiteralPath $RequestedUser) {
            $resolvedProfile = (Resolve-Path -LiteralPath $RequestedUser).Path
            $matchKey = Get-ChildItem -Path $profileListKey -ErrorAction SilentlyContinue | Where-Object {
                (Get-ItemProperty -Path $_.PSPath -Name 'ProfileImagePath' -ErrorAction SilentlyContinue).ProfileImagePath -ieq $resolvedProfile
            } | Select-Object -First 1

            $context.ProfilePath = $resolvedProfile
            $context.UserName = Split-Path -Path $resolvedProfile -Leaf
            $context.AppData = Join-Path -Path $resolvedProfile -ChildPath 'AppData\Roaming'
            $context.LocalAppData = Join-Path -Path $resolvedProfile -ChildPath 'AppData\Local'
            $context.OneDrive = Join-Path -Path $resolvedProfile -ChildPath 'OneDrive'
            if ($matchKey) {
                $context.Sid = $matchKey.PSChildName
                $context.RegistryRoot = "Registry::HKEY_USERS\$($context.Sid)"
            }
            return [pscustomobject]$context
        }

        try {
            $ntAccount = [System.Security.Principal.NTAccount]::new($RequestedUser)
            $sid = $ntAccount.Translate([System.Security.Principal.SecurityIdentifier]).Value
            $regEntry = Get-ItemProperty -Path (Join-Path -Path $profileListKey -ChildPath $sid) -ErrorAction Stop
            $profilePath = $regEntry.ProfileImagePath
            $context.UserName = $RequestedUser
            $context.Sid = $sid
            $context.ProfilePath = $profilePath
            $context.AppData = Join-Path -Path $profilePath -ChildPath 'AppData\Roaming'
            $context.LocalAppData = Join-Path -Path $profilePath -ChildPath 'AppData\Local'
            $context.OneDrive = Join-Path -Path $profilePath -ChildPath 'OneDrive'
            $context.RegistryRoot = "Registry::HKEY_USERS\$sid"
            return [pscustomobject]$context
        }
        catch {
            Write-Log -Message "Nao foi possivel resolver -TargetUser '$RequestedUser': $($_.Exception.Message). Usando contexto atual." -Level 'WARN'
            return [pscustomobject]$context
        }
    }

    # Deteccao automatica quando executado como SYSTEM (ex.: Intune/RMM)
    if ($context.IsSystem) {
        try {
            $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
            if ($cs.UserName) {
                $ntAccount = [System.Security.Principal.NTAccount]::new($cs.UserName)
                $sid = $ntAccount.Translate([System.Security.Principal.SecurityIdentifier]).Value
                $regEntry = Get-ItemProperty -Path (Join-Path -Path $profileListKey -ChildPath $sid) -ErrorAction Stop
                $profilePath = $regEntry.ProfileImagePath
                $context.UserName = $cs.UserName
                $context.Sid = $sid
                $context.ProfilePath = $profilePath
                $context.AppData = Join-Path -Path $profilePath -ChildPath 'AppData\Roaming'
                $context.LocalAppData = Join-Path -Path $profilePath -ChildPath 'AppData\Local'
                $context.OneDrive = Join-Path -Path $profilePath -ChildPath 'OneDrive'
                $context.RegistryRoot = "Registry::HKEY_USERS\$sid"
                Write-Log -Message "Contexto SYSTEM detectado. Usuario interativo identificado: $($context.UserName) ($profilePath)" -Level 'INFO'
            }
            else {
                Write-Log -Message 'Contexto SYSTEM sem usuario interativo logado. Informe -TargetUser se precisar de backup do perfil.' -Level 'WARN'
            }
        }
        catch {
            Write-Log -Message "Nao foi possivel identificar o usuario interativo em contexto SYSTEM: $($_.Exception.Message)" -Level 'WARN'
        }
    }

    return [pscustomobject]$context
}
#endregion

#region ODT (Download, Validacao e Extracao)
function Get-LatestOdtUrl {
    [CmdletBinding()]
    param()

    try {
        Write-Log -Message 'Consultando versao mais recente do ODT na Microsoft (ID 49117)...' -Level 'INFO'
        $page = Invoke-WebRequest -Uri $script:OdtDownloadPage -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
        $match = [regex]::Match($page.Content, 'https://download\.microsoft\.com/download/[^"''\s]+/officedeploymenttool_[0-9\-]+\.exe')
        if ($match.Success) {
            $candidate = $match.Value
            $uri = [Uri]$candidate
            if ($uri.Scheme -eq 'https' -and $uri.Host -ieq 'download.microsoft.com') {
                Write-Log -Message "Link dinamico encontrado: $candidate" -Level 'OK'
                return $candidate
            }
        }
        Write-Log -Message 'Pagina oficial nao retornou link direto do instalador ODT.' -Level 'WARN'
    }
    catch {
        Write-Log -Message "Falha ao consultar pagina oficial (ID 49117): $($_.Exception.Message)" -Level 'WARN'
    }

    return $null
}

function Initialize-Odt {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()

    Write-Log -Message "Verificando Office Deployment Tool (ODT) em '$OdtDir'..." -Level 'INFO'
    $setupExe = Join-Path -Path $OdtDir -ChildPath 'setup.exe'
    $programFilesSetup = Join-Path -Path $env:ProgramFiles -ChildPath 'OfficeDeploymentTool\setup.exe'

    if (-not (Test-Path -LiteralPath $OdtDir)) {
        if ($PSCmdlet.ShouldProcess($OdtDir, 'Criar diretorio de trabalho do ODT')) {
            New-Item -ItemType Directory -Path $OdtDir -Force -ErrorAction Stop | Out-Null
        }
    }

    # 1. Reutiliza setup.exe existente apenas se a assinatura da Microsoft for valida
    if (Test-Path -LiteralPath $setupExe) {
        if (Test-MicrosoftSignature -FilePath $setupExe) {
            Write-Log -Message "setup.exe valido encontrado em $OdtDir." -Level 'OK'
            return $true
        }
        Write-Log -Message "setup.exe existente em $OdtDir falhou na validacao Authenticode e sera substituido." -Level 'WARN'
        if ($PSCmdlet.ShouldProcess($setupExe, 'Remover setup.exe com assinatura invalida')) {
            Remove-Item -LiteralPath $setupExe -Force -ErrorAction Stop
        }
    }

    # 2. Copia de Program Files se valido
    if (Test-Path -LiteralPath $programFilesSetup) {
        if (Test-MicrosoftSignature -FilePath $programFilesSetup) {
            if ($PSCmdlet.ShouldProcess($setupExe, "Copiar setup.exe de '$programFilesSetup'")) {
                Copy-Item -LiteralPath $programFilesSetup -Destination $setupExe -Force -ErrorAction Stop
            }
            Write-Log -Message 'setup.exe valido copiado de Program Files.' -Level 'OK'
            return $true
        }
    }

    if ($WhatIfPreference) {
        Write-Log -Message '[WhatIf] ODT seria baixado/extraido e validado via Authenticode.' -Level 'INFO'
        return $true
    }

    $installerPath = Join-Path -Path $OdtDir -ChildPath "odt_$([Guid]::NewGuid().ToString('N')).exe"

    try {
        # 3. Download dinamico (ID 49117)
        $dynamicUrl = Get-LatestOdtUrl
        $candidateUrls = @()
        if ($dynamicUrl) { $candidateUrls += @{ Url = $dynamicUrl; Label = 'dinamico (ID 49117)'; IsFallback = $false } }

        $downloaded = $false
        foreach ($entry in $candidateUrls) {
            try {
                Write-Log -Message "Baixando ODT via link $($entry.Label)..." -Level 'INFO'
                Invoke-WebRequest -Uri $entry.Url -OutFile $installerPath -UseBasicParsing -TimeoutSec 120 -ErrorAction Stop
                if (Test-MicrosoftSignature -FilePath $installerPath) {
                    $downloaded = $true
                    break
                }
                Remove-Item -LiteralPath $installerPath -Force -ErrorAction SilentlyContinue
            }
            catch {
                Write-Log -Message "Falha no download $($entry.Label): $($_.Exception.Message)" -Level 'WARN'
            }
        }

        if ($downloaded) {
            $extractProc = Start-Process -FilePath $installerPath -ArgumentList "/extract:`"$OdtDir`" /quiet" -Wait -PassThru -ErrorAction Stop
            if ($extractProc.ExitCode -ne 0) {
                Write-Log -Message "Extracao do ODT retornou exit code $($extractProc.ExitCode)." -Level 'WARN'
            }
        }

        # 4. Fallback via winget (antes da URL fixa, para preferir fonte oficial atualizada)
        if (-not (Test-Path -LiteralPath $setupExe) -and (Get-Command -Name 'winget' -ErrorAction SilentlyContinue)) {
            Write-Log -Message 'Tentando obter ODT via winget (Microsoft.OfficeDeploymentTool)...' -Level 'INFO'
            $null = & winget source update --disable-interactivity 2>&1
            $wingetOutput = & winget install --id Microsoft.OfficeDeploymentTool --source winget --accept-source-agreements --accept-package-agreements --silent --disable-interactivity 2>&1
            $wingetExit = $LASTEXITCODE
            if ($wingetExit -eq 0 -and (Test-Path -LiteralPath $programFilesSetup) -and (Test-MicrosoftSignature -FilePath $programFilesSetup)) {
                Copy-Item -LiteralPath $programFilesSetup -Destination $setupExe -Force -ErrorAction Stop
            }
            else {
                Write-Log -Message "Fallback via winget falhou (exit code: $wingetExit). Detalhe: $($wingetOutput -join ' ')" -Level 'WARN'
            }
        }

        # 5. Ultimo fallback: URL fixa com aviso explicito
        if (-not (Test-Path -LiteralPath $setupExe)) {
            Write-Log -Message "ATENCAO: usando URL fixa de fallback ($script:OdtFallbackUrl). Essa versao pode nao ser a mais recente." -Level 'WARN'
            try {
                Invoke-WebRequest -Uri $script:OdtFallbackUrl -OutFile $installerPath -UseBasicParsing -TimeoutSec 120 -ErrorAction Stop
                if (Test-MicrosoftSignature -FilePath $installerPath) {
                    $extractProc = Start-Process -FilePath $installerPath -ArgumentList "/extract:`"$OdtDir`" /quiet" -Wait -PassThru -ErrorAction Stop
                    if ($extractProc.ExitCode -ne 0) {
                        Write-Log -Message "Extracao do fallback ODT retornou exit code $($extractProc.ExitCode)." -Level 'ERROR'
                    }
                }
            }
            catch {
                Write-Log -Message "Fallback direto falhou: $($_.Exception.Message)" -Level 'ERROR'
            }
        }
    }
    finally {
        if (Test-Path -LiteralPath $installerPath) {
            Remove-Item -LiteralPath $installerPath -Force -ErrorAction SilentlyContinue
        }
    }

    if ((Test-Path -LiteralPath $setupExe) -and (Test-MicrosoftSignature -FilePath $setupExe)) {
        Write-Log -Message "ODT validado e pronto em $OdtDir." -Level 'OK'
        return $true
    }

    Write-Log -Message 'Nao foi possivel obter um setup.exe valido da Microsoft. Verifique conexao, proxy ou firewall.' -Level 'ERROR'
    return $false
}
#endregion

#region Backup Preventivo do Outlook
function Backup-OutlookData {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$UserContext
    )

    if ($SkipBackup) {
        Write-Log -Message 'Backup preventivo do Outlook ignorado (-SkipBackup).' -Level 'WARN'
        return
    }

    Write-Log -Message "Iniciando backup preventivo do Outlook para perfil '$($UserContext.ProfilePath)'..." -Level 'INFO'
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $backupRoot = Join-Path -Path $OdtDir -ChildPath "Backup_Outlook_$timestamp"
    $script:BackupRoot = $backupRoot

    $sigSource = if ($UserContext.AppData) { Join-Path -Path $UserContext.AppData -ChildPath 'Microsoft\Signatures' } else { $null }
    $docCandidates = @()
    if ($UserContext.ProfilePath) {
        $docCandidates += @(
            (Join-Path -Path $UserContext.ProfilePath -ChildPath 'Documents'),
            (Join-Path -Path $UserContext.ProfilePath -ChildPath 'Documents\Outlook Files'),
            (Join-Path -Path $UserContext.ProfilePath -ChildPath 'Documents\Arquivos do Outlook')
        )
    }
    if ($UserContext.OneDrive) {
        $docCandidates += @(
            (Join-Path -Path $UserContext.OneDrive -ChildPath 'Documents\Outlook Files'),
            (Join-Path -Path $UserContext.OneDrive -ChildPath 'Documentos\Arquivos do Outlook')
        )
    }
    $docPaths = @($docCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique)

    $hasData = $false

    if ($sigSource -and (Test-Path -LiteralPath $sigSource)) {
        $sigItems = Get-ChildItem -LiteralPath $sigSource -ErrorAction SilentlyContinue
        if ($sigItems) {
            $sigDest = Join-Path -Path $backupRoot -ChildPath 'Signatures'
            if ($PSCmdlet.ShouldProcess($sigDest, "Copiar assinaturas do Outlook de '$sigSource'")) {
                New-Item -ItemType Directory -Path $sigDest -Force -ErrorAction Stop | Out-Null
                Copy-Item -Path (Join-Path -Path $sigSource -ChildPath '*') -Destination $sigDest -Recurse -Force -ErrorAction Stop
                Write-Log -Message "Assinaturas do Outlook salvas em $sigDest" -Level 'OK'
            }
            $hasData = $true
        }
    }

    $pstFiles = @()
    foreach ($dir in $docPaths) {
        $found = Get-ChildItem -LiteralPath $dir -Filter '*.pst' -File -Recurse -Depth 2 -ErrorAction SilentlyContinue
        if ($found) { $pstFiles += $found }
    }
    $pstFiles = @($pstFiles | Sort-Object -Property FullName -Unique)

    if ($pstFiles.Count -gt 0) {
        $totalBytes = ($pstFiles | Measure-Object -Property Length -Sum).Sum
        $requiredBytes = [int64]($totalBytes * 1.1)
        $resolvedOdt = Resolve-Path -LiteralPath $OdtDir -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Path -First 1
        $pathForRoot = if ($resolvedOdt) { $resolvedOdt } else { $OdtDir }
        $driveRoot = [System.IO.Path]::GetPathRoot($pathForRoot)
        $driveName = if ($driveRoot) { $driveRoot.TrimEnd('\').TrimEnd(':') } else { $null }
        $psDrive = if ($driveName) { Get-PSDrive -Name $driveName -ErrorAction SilentlyContinue } else { $null }

        if ($psDrive -and $psDrive.Free -lt $requiredBytes) {
            $freeGb = [math]::Round($psDrive.Free / 1GB, 2)
            $reqGb = [math]::Round($requiredBytes / 1GB, 2)
            Write-Log -Message "Espaco livre insuficiente em ${driveName}: ($freeGb GB disponivel, $reqGb GB necessario para PSTs). Backup de PST ignorado." -Level 'WARN'
            return
        }

        $pstDest = Join-Path -Path $backupRoot -ChildPath 'PST'
        if ($PSCmdlet.ShouldProcess($pstDest, "Copiar $($pstFiles.Count) arquivo(s) .PST")) {
            New-Item -ItemType Directory -Path $pstDest -Force -ErrorAction Stop | Out-Null
            $index = 0
            foreach ($pst in $pstFiles) {
                $index++
                $destFile = Join-Path -Path $pstDest -ChildPath $pst.Name
                # Evita sobrescrita se existirem PSTs com o mesmo nome em pastas diferentes
                if (Test-Path -LiteralPath $destFile) {
                    $base = [System.IO.Path]::GetFileNameWithoutExtension($pst.Name)
                    $ext = [System.IO.Path]::GetExtension($pst.Name)
                    $destFile = Join-Path -Path $pstDest -ChildPath "${base}_$index$ext"
                }

                try {
                    Copy-Item -LiteralPath $pst.FullName -Destination $destFile -Force -ErrorAction Stop
                    $sizeMb = [math]::Round($pst.Length / 1MB, 1)
                    Write-Log -Message "PST salvo: $($pst.Name) ($sizeMb MB) -> $destFile" -Level 'OK'
                    $hasData = $true
                }
                catch {
                    Write-Log -Message "Nao foi possivel copiar '$($pst.FullName)': $($_.Exception.Message)" -Level 'WARN'
                }
            }
        }
        else {
            $hasData = $true
        }
    }

    if (-not $hasData) {
        Write-Log -Message 'Nenhuma assinatura ou arquivo .PST encontrado para backup.' -Level 'INFO'
    }
    else {
        Write-Log -Message "Backup preventivo concluido em: $backupRoot" -Level 'OK'
    }
}
#endregion

#region Remocao Profunda (Corrige erro 30015-45 (1018))
function Stop-OfficeProcesses {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$OdtDirectory)

    Write-Log -Message 'Encerrando processos do Microsoft 365...' -Level 'INFO'
    $officeProcessNames = @('winword', 'excel', 'powerpnt', 'outlook', 'onenote', 'teams', 'msaccess', 'mspub', 'OfficeClickToRun')
    foreach ($name in $officeProcessNames) {
        $running = Get-Process -Name $name -ErrorAction SilentlyContinue
        foreach ($proc in $running) {
            if ($PSCmdlet.ShouldProcess("$($proc.Name) (PID $($proc.Id))", 'Encerrar processo do Office')) {
                Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            }
        }
    }

    # Encerra setup.exe SOMENTE se estiver rodando a partir do diretorio do ODT
    $normalizedOdt = $OdtDirectory.TrimEnd('\')
    $setupProcs = Get-CimInstance -ClassName Win32_Process -Filter "Name = 'setup.exe'" -ErrorAction SilentlyContinue
    foreach ($sp in $setupProcs) {
        if ($sp.ExecutablePath -and $sp.ExecutablePath.StartsWith($normalizedOdt, [System.StringComparison]::OrdinalIgnoreCase)) {
            if ($PSCmdlet.ShouldProcess("setup.exe (PID $($sp.ProcessId), $($sp.ExecutablePath))", 'Encerrar setup.exe do ODT')) {
                Stop-Process -Id $sp.ProcessId -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

function Remove-OfficeClean {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$UserContext
    )

    try {
        Stop-OfficeProcesses -OdtDirectory $OdtDir
        Backup-OutlookData -UserContext $UserContext

        $setupExe = Join-Path -Path $OdtDir -ChildPath 'setup.exe'
        $removeXmlPath = Join-Path -Path $OdtDir -ChildPath 'remover-office.xml'
        $removeXml = @"
<Configuration>
  <Remove All="TRUE" />
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
</Configuration>
"@

        if ($PSCmdlet.ShouldProcess($removeXmlPath, 'Gerar XML de remocao e executar ODT /configure')) {
            Write-Utf8NoBom -Path $removeXmlPath -Content $removeXml

            if (-not (Test-MicrosoftSignature -FilePath $setupExe)) {
                Write-Log -Message 'Validacao de assinatura do setup.exe falhou antes da desinstalacao.' -Level 'ERROR'
                return $script:ExitCodes.OdtError
            }

            Write-Log -Message 'Executando desinstalacao via ODT (aguarde alguns minutos)...' -Level 'INFO'
            $proc = Start-Process -FilePath $setupExe -ArgumentList "/configure `"$removeXmlPath`"" -Wait -PassThru -ErrorAction Stop
            if ($proc.ExitCode -ne 0) {
                Write-Log -Message "ODT /configure (Remove) retornou exit code $($proc.ExitCode). Prosseguindo com limpeza residual." -Level 'WARN'
            }
        }

        Write-Log -Message 'Removendo servico ClickToRunSvc, chaves de registro e tarefas agendadas...' -Level 'INFO'
        $svc = Get-Service -Name 'ClickToRunSvc' -ErrorAction SilentlyContinue
        if ($svc) {
            if ($PSCmdlet.ShouldProcess('ClickToRunSvc', 'Parar e excluir servico ClickToRunSvc')) {
                Stop-Service -Name 'ClickToRunSvc' -Force -ErrorAction SilentlyContinue
                $null = & sc.exe delete ClickToRunSvc 2>&1
                if ($LASTEXITCODE -ne 0 -and $LASTEXITCODE -ne 1060) {
                    Write-Log -Message "sc.exe delete ClickToRunSvc retornou codigo $LASTEXITCODE." -Level 'WARN'
                }
            }
        }

        $regPaths = @(
            'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun',
            'HKLM:\SOFTWARE\Microsoft\Office\16.0'
        )
        if ($UserContext.RegistryRoot -and (Test-Path -LiteralPath $UserContext.RegistryRoot)) {
            $regPaths += (Join-Path -Path $UserContext.RegistryRoot -ChildPath 'Software\Microsoft\Office\16.0')
        }
        foreach ($reg in $regPaths) {
            if (Test-Path -LiteralPath $reg) {
                if ($PSCmdlet.ShouldProcess($reg, 'Remover chave de registro residual do Office')) {
                    Remove-Item -LiteralPath $reg -Recurse -Force -ErrorAction SilentlyContinue
                }
            }
        }

        $tasks = Get-ScheduledTask -TaskPath '\Microsoft\Office\' -ErrorAction SilentlyContinue
        foreach ($task in $tasks) {
            if ($PSCmdlet.ShouldProcess("$($task.TaskPath)$($task.TaskName)", 'Remover tarefa agendada do Office')) {
                Unregister-ScheduledTask -TaskName $task.TaskName -TaskPath $task.TaskPath -Confirm:$false -ErrorAction SilentlyContinue
            }
        }

        Write-Log -Message 'Limpando pastas residuais do Microsoft Office...' -Level 'INFO'
        $residualPaths = @(
            (Join-Path -Path $env:ProgramFiles -ChildPath 'Microsoft Office'),
            (Join-Path -Path ${env:ProgramFiles(x86)} -ChildPath 'Microsoft Office'),
            (Join-Path -Path $env:ProgramData -ChildPath 'Microsoft\ClickToRun')
        )
        if ($UserContext.LocalAppData) {
            $residualPaths += (Join-Path -Path $UserContext.LocalAppData -ChildPath 'Microsoft\Office')
        }
        foreach ($path in ($residualPaths | Where-Object { $_ } | Select-Object -Unique)) {
            if (Test-Path -LiteralPath $path) {
                if ($PSCmdlet.ShouldProcess($path, 'Remover diretorio residual do Office')) {
                    Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction SilentlyContinue
                }
            }
        }

        # Limpeza restrita apenas aos XMLs temporarios gerados pelo proprio script (sem tocar em $env:TEMP)
        if (Test-Path -LiteralPath $removeXmlPath) {
            if ($PSCmdlet.ShouldProcess($removeXmlPath, 'Remover XML temporario de desinstalacao')) {
                Remove-Item -LiteralPath $removeXmlPath -Force -ErrorAction SilentlyContinue
            }
        }

        Write-Log -Message 'Limpeza profunda concluida.' -Level 'OK'
        return $script:ExitCodes.Success
    }
    catch {
        Write-Log -Message "Erro durante a limpeza profunda do Office: $($_.Exception.Message)" -Level 'ERROR'
        return $script:ExitCodes.RemoveError
    }
}
#endregion

#region Geracao de XML e Instalacao
function New-InstallXml {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProductId,

        [Parameter(Mandatory = $true)]
        [string]$LangId,

        [Parameter(Mandatory = $true)]
        [string]$UpdateChannel,

        [ValidateSet('64', '32')]
        [string]$Edition = '64',

        [string[]]$Excluded = @(),
        [bool]$IncludeVisio = $false,
        [bool]$IncludeProject = $false,
        [bool]$IsSilent = $false
    )

    $esc = { param([string]$v) [System.Security.SecurityElement]::Escape($v) }
    $safeProduct = & $esc $ProductId
    $safeLang = & $esc $LangId
    $safeChannel = & $esc $UpdateChannel
    $safeEdition = & $esc $Edition

    $excludeLines = ''
    foreach ($app in (Resolve-ExcludeApps -InputApps $Excluded)) {
        $safeApp = & $esc $app
        $excludeLines += "`r`n      <ExcludeApp ID=`"$safeApp`" />"
    }

    $extraProducts = ''
    if ($IncludeVisio) {
        $extraProducts += @"

    <Product ID="VisioProRetail">
      <Language ID="$safeLang" />
    </Product>
"@
    }
    if ($IncludeProject) {
        $extraProducts += @"

    <Product ID="ProjectProRetail">
      <Language ID="$safeLang" />
    </Product>
"@
    }

    $displayLevel = if ($IsSilent) { 'None' } else { 'Full' }

    return @"
<Configuration>
  <Add OfficeClientEdition="$safeEdition" Channel="$safeChannel">
    <Product ID="$safeProduct">
      <Language ID="$safeLang" />$excludeLines
    </Product>$extraProducts
  </Add>
  <Display Level="$displayLevel" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="1" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
</Configuration>
"@
}

function Install-Office {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Lic,

        [Parameter(Mandatory = $true)]
        [string]$Lang,

        [Parameter(Mandatory = $true)]
        [string]$UpdateChannel,

        [ValidateSet('64', '32')]
        [string]$Edition = '64',

        [string[]]$Excluded = @(),
        [bool]$IncludeVisio = $false,
        [bool]$IncludeProject = $false,
        [bool]$IsSilent = $false
    )

    try {
        $productId = if ($Lic -eq 'Enterprise') { 'O365ProPlusRetail' } else { 'O365BusinessRetail' }
        $validatedExcluded = Resolve-ExcludeApps -InputApps $Excluded
        $xmlContent = New-InstallXml -ProductId $productId -LangId $Lang -UpdateChannel $UpdateChannel -Edition $Edition -Excluded $validatedExcluded -IncludeVisio $IncludeVisio -IncludeProject $IncludeProject -IsSilent $IsSilent
        $installXmlPath = Join-Path -Path $OdtDir -ChildPath "instalar-$Lang-$Edition.xml"
        $setupExe = Join-Path -Path $OdtDir -ChildPath 'setup.exe'

        Write-Log -Message "Iniciando instalacao: $productId ($Lang, ${Edition} bits, Canal: $UpdateChannel)" -Level 'INFO'
        if ($validatedExcluded.Count -gt 0) { Write-Log -Message "Apps excluidos: $($validatedExcluded -join ', ')" -Level 'INFO' }
        if ($IncludeVisio) { Write-Log -Message 'Adicional: VisioProRetail' -Level 'INFO' }
        if ($IncludeProject) { Write-Log -Message 'Adicional: ProjectProRetail' -Level 'INFO' }

        if (-not $PSCmdlet.ShouldProcess($installXmlPath, "Gerar XML e executar instalacao via ODT ($productId)")) {
            return $script:ExitCodes.Success
        }

        Write-Utf8NoBom -Path $installXmlPath -Content $xmlContent

        if (-not (Test-MicrosoftSignature -FilePath $setupExe)) {
            Write-Log -Message 'Validacao de assinatura do setup.exe falhou antes da instalacao.' -Level 'ERROR'
            return $script:ExitCodes.OdtError
        }

        $proc = Start-Process -FilePath $setupExe -ArgumentList "/configure `"$installXmlPath`"" -Wait -PassThru -ErrorAction Stop
        $exitCode = $proc.ExitCode
        if ($exitCode -eq 0) {
            Write-Log -Message 'Instalacao concluida com sucesso!' -Level 'OK'
            return $script:ExitCodes.Success
        }
        if ($exitCode -eq 3010) {
            Write-Log -Message 'Instalacao concluida. Reinicializacao necessaria (exit code 3010).' -Level 'WARN'
            return $script:ExitCodes.RebootRequired
        }

        Write-Log -Message "Instalacao via ODT falhou com exit code $exitCode. Consulte o log do ODT em %TEMP%." -Level 'ERROR'
        return $script:ExitCodes.InstallError
    }
    catch {
        Write-Log -Message "Erro durante a instalacao do Office: $($_.Exception.Message)" -Level 'ERROR'
        return $script:ExitCodes.InstallError
    }
}
#endregion

#region Fluxo Principal
function Invoke-M365OdtHelper {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()

    if (-not (Test-IsAdministrator)) {
        Write-Host '[ERRO] Abra o PowerShell como Administrador para executar este script.' -ForegroundColor Red
        return $script:ExitCodes.GeneralError
    }

    Enable-ModernTls
    Initialize-LogFile -RequestedPath $LogPath

    try {
        $Host.UI.RawUI.WindowTitle = 'M365 ODT Helper'
    }
    catch {
        # Em hosts nao interativos (ex.: Intune/RMM), WindowTitle pode nao existir
    }

    try {
        $normalizedExclude = Resolve-ExcludeApps -InputApps $ExcludeApps
    }
    catch {
        Write-Log -Message $_.Exception.Message -Level 'ERROR'
        return $script:ExitCodes.GeneralError
    }

    $userContext = Resolve-TargetUserContext -RequestedUser $TargetUser

    # --- Fluxo CLI / Silencioso ---
    if ($Action) {
        if (-not (Initialize-Odt)) {
            return $script:ExitCodes.OdtError
        }

        switch ($Action) {
            'Install' {
                return (Install-Office -Lic $License -Lang $Language -UpdateChannel $Channel -Edition $Architecture -Excluded $normalizedExclude -IncludeVisio $AddVisio.IsPresent -IncludeProject $AddProject.IsPresent -IsSilent $Silent.IsPresent)
            }
            'Repair' {
                $rmCode = Remove-OfficeClean -UserContext $userContext
                if ($rmCode -ne 0) {
                    Write-Log -Message "Remocao retornou codigo $rmCode. Abortando reinstalacao." -Level 'ERROR'
                    return $rmCode
                }
                $instCode = Install-Office -Lic $License -Lang $Language -UpdateChannel $Channel -Edition $Architecture -Excluded $normalizedExclude -IncludeVisio $AddVisio.IsPresent -IncludeProject $AddProject.IsPresent -IsSilent $Silent.IsPresent
                if ($instCode -eq 0) {
                    Write-Log -Message 'Reparo concluido. Recomenda-se reiniciar o computador.' -Level 'WARN'
                    return $script:ExitCodes.RebootRequired
                }
                return $instCode
            }
            'Remove' {
                return (Remove-OfficeClean -UserContext $userContext)
            }
        }
    }

    # --- Menu Interativo ---
    Clear-Host
    Write-Host '=====================================================' -ForegroundColor Cyan
    Write-Host '   M365 ODT Helper (Enterprise) - Suporte & Deploy   ' -ForegroundColor Cyan
    Write-Host '=====================================================' -ForegroundColor Cyan
    Write-Host '  [1] Instalacao limpa do zero (Maquina nova)'
    Write-Host '  [2] Reparo completo (Backup Outlook + Limpa + Instala)'
    Write-Host '  [3] Apenas desinstalar/limpar Office antigo'
    Write-Host '  [0] Sair'
    Write-Host '=====================================================' -ForegroundColor Cyan

    $menuChoice = Read-Host 'Escolha uma opcao'
    if ($menuChoice -eq '0') {
        Write-Log -Message 'Saindo por solicitacao do usuario.' -Level 'INFO'
        return $script:ExitCodes.Success
    }

    if ($menuChoice -notin @('1', '2', '3')) {
        Write-Log -Message "Opcao invalida: $menuChoice" -Level 'ERROR'
        return $script:ExitCodes.GeneralError
    }

    if (-not (Initialize-Odt)) {
        return $script:ExitCodes.OdtError
    }

    $selLicense = $License
    $selLang = $Language
    $selChannel = $Channel
    $selArch = $Architecture
    $selExclude = @()
    $selVisio = $false
    $selProject = $false

    if ($menuChoice -in @('1', '2')) {
        Write-Host "`nSelecione o tipo de licenca:" -ForegroundColor Cyan
        Write-Host '  [1] Microsoft 365 Apps for Business (O365BusinessRetail)'
        Write-Host '  [2] Microsoft 365 Apps for Enterprise - E3/E5 (O365ProPlusRetail)'
        $licChoice = Read-Host 'Opcao [1]'
        $selLicense = if ($licChoice -eq '2') { 'Enterprise' } else { 'Business' }

        Write-Host "`nSelecione o idioma:" -ForegroundColor Cyan
        Write-Host '  [1] Portugues - Brasil (pt-br)'
        Write-Host '  [2] Ingles - EUA (en-us)'
        Write-Host '  [3] Espanhol - Espanha (es-es)'
        $langChoice = Read-Host 'Opcao [1]'
        $selLang = switch ($langChoice) {
            '2' { 'en-us' }
            '3' { 'es-es' }
            default { 'pt-br' }
        }

        Write-Host "`nSelecione o canal de atualizacao:" -ForegroundColor Cyan
        Write-Host '  [1] Current (Padrao)'
        Write-Host '  [2] MonthlyEnterprise'
        Write-Host '  [3] SemiAnnual'
        Write-Host '  [4] CurrentPreview'
        $chChoice = Read-Host 'Opcao [1]'
        $selChannel = switch ($chChoice) {
            '2' { 'MonthlyEnterprise' }
            '3' { 'SemiAnnual' }
            '4' { 'CurrentPreview' }
            default { 'Current' }
        }

        Write-Host "`nSelecione a arquitetura:" -ForegroundColor Cyan
        Write-Host '  [1] 64 bits (Recomendado)'
        Write-Host '  [2] 32 bits (Legado)'
        $archChoice = Read-Host 'Opcao [1]'
        $selArch = if ($archChoice -eq '2') { '32' } else { '64' }

        Write-Host "`nExcluir aplicativos pouco usados? (permitidos: $($script:AllowedExcludeApps -join ', '))" -ForegroundColor Cyan
        Write-Host '  [1] Manter pacote completo'
        Write-Host '  [2] Excluir padrao corporativo (Access, Publisher, Groove, Lync)'
        Write-Host '  [3] Digitar manualmente'
        $exChoice = Read-Host 'Opcao [1]'
        if ($exChoice -eq '2') {
            $selExclude = @('Access', 'Publisher', 'Groove', 'Lync')
        }
        elseif ($exChoice -eq '3') {
            $manualEx = Read-Host 'Informe os IDs separados por virgula (ex: Access,Publisher)'
            try {
                $selExclude = Resolve-ExcludeApps -InputApps @($manualEx)
            }
            catch {
                Write-Log -Message $_.Exception.Message -Level 'ERROR'
                return $script:ExitCodes.GeneralError
            }
        }

        $visioInput = Read-Host "`nIncluir VisioProRetail? (s/N)"
        $selVisio = $visioInput -match '^[sSyY]$'

        $projInput = Read-Host 'Incluir ProjectProRetail? (s/N)'
        $selProject = $projInput -match '^[sSyY]$'
    }

    switch ($menuChoice) {
        '1' {
            return (Install-Office -Lic $selLicense -Lang $selLang -UpdateChannel $selChannel -Edition $selArch -Excluded $selExclude -IncludeVisio $selVisio -IncludeProject $selProject -IsSilent $false)
        }
        '2' {
            $rmCode = Remove-OfficeClean -UserContext $userContext
            if ($rmCode -ne 0) {
                return $rmCode
            }
            $instCode = Install-Office -Lic $selLicense -Lang $selLang -UpdateChannel $selChannel -Edition $selArch -Excluded $selExclude -IncludeVisio $selVisio -IncludeProject $selProject -IsSilent $false
            Write-Log -Message 'Recomenda-se reiniciar o computador para concluir.' -Level 'WARN'
            if ($instCode -eq 0) { return $script:ExitCodes.RebootRequired }
            return $instCode
        }
        '3' {
            $rmCode = Remove-OfficeClean -UserContext $userContext
            Write-Log -Message 'Recomenda-se reiniciar o computador para concluir.' -Level 'WARN'
            return $rmCode
        }
    }
}

$scriptExitCode = Invoke-M365OdtHelper
Complete-Execution -ExitCode $scriptExitCode
#endregion
