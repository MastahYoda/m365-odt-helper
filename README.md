# M365 ODT Helper

Scripts em **PowerShell** e **Batch** para instalação limpa, reparo profundo e remoção completa do **Microsoft 365 (64 e 32 bits)** via **Office Deployment Tool (ODT)** — uma alternativa prática e corporativa após a descontinuação do aplicativo autônomo **SaRA** (*Support and Recovery Assistant*).

🌐 **Site / Gerador CLI:** https://mastahyoda.github.io/m365-odt-helper/

> ⚠️ **Aviso importante:** os modos `Repair` e `Remove` encerram processos do Microsoft 365, removem o serviço `ClickToRunSvc`, apagam chaves residuais de registro (`HKLM` e `HKCU`/usuário alvo), tarefas agendadas em `\Microsoft\Office\` e pastas residuais do Office. Antes de executar em produção, teste com `-WhatIf` e verifique se o backup do Outlook foi concluído.

---

## Segurança por padrão

- **Validação Authenticode obrigatória:** tanto o instalador baixado (`odt.exe`) quanto `setup.exe` (inclusive cópias já existentes) são validados via `Get-AuthenticodeSignature` exigindo assinatura `Valid` da **Microsoft Corporation**.
- **Diretório de trabalho protegido:** por padrão usa `C:\ProgramData\M365-ODT-Helper` (configurável via `-OdtDir`), evitando reuso cego de pastas não protegidas.
- **Limpeza cirúrgica:** encerra apenas `setup.exe` iniciado a partir do diretório do ODT e **não** apaga `$env:TEMP\*`.
- **Contexto de usuário alvo (`SYSTEM` / RMM):** ao rodar como `SYSTEM` (Intune/RMM), detecta automaticamente o usuário interativo para backup de assinaturas/`.PST` e limpeza de `HKCU` (ou use `-TargetUser`).
- **Encoding e XML seguros:** gera XMLs em UTF-8 **sem BOM** (compatível com Windows PowerShell 5.1 e PowerShell 7+) com escape XML e validação estrita de `-ExcludeApps`.
- **TLS moderno:** habilita TLS 1.2 (e TLS 1.3 quando suportado) sem desabilitar protocolos mais recentes.
- **Logging persistente:** grava logs com timestamp em `<OdtDir>\logs\m365-odt-helper_<timestamp>.log` (ou caminho definido em `-LogPath`).
- **Compatível com `irm | iex`:** ao rodar em memória, não fecha sua janela do PowerShell com `exit`.

---

## Uso rápido

### Opção 1 — Baixar, revisar e executar localmente (Recomendado)

```powershell
# Baixe os arquivos scripts/m365-odt-helper.ps1 e scripts/m365-odt-helper.bat
# Abra o PowerShell como Administrador na pasta do script:
.\m365-odt-helper.ps1
```

Ou dê clique direito em `scripts\m365-odt-helper.bat` → **Executar como administrador** (ele repassa qualquer parâmetro CLI para o `.ps1` e propaga o código de saída).

### Opção 2 — Execução remota com versão fixa (`v2.1.0`)

Abra o **PowerShell como Administrador**:

```powershell
irm https://raw.githubusercontent.com/MastahYoda/m365-odt-helper/v2.1.0/scripts/m365-odt-helper.ps1 | iex
```

*(Para testar a branch `main`, substitua `v2.1.0` por `main`.)*

> 💡 Prefira fixar a **tag de release** em scripts de automação e sempre revisar o código antes de executá-lo via `iex`.

---

## Parâmetros CLI

| Parâmetro | Valores / Tipo | Padrão | Descrição |
| :--- | :--- | :--- | :--- |
| `-Action` | `Install`, `Repair`, `Remove` | *(Interativo)* | Define a ação e pula o menu interativo. |
| `-License` | `Business`, `Enterprise` | `Business` | `O365BusinessRetail` ou `O365ProPlusRetail`. |
| `-Language` | `pt-br`, `en-us`, `es-es` | `pt-br` | Idioma de instalação do Microsoft 365. |
| `-Channel` | `Current`, `MonthlyEnterprise`, `SemiAnnual`, `CurrentPreview` | `Current` | Canal de atualização do Microsoft 365 Apps. |
| `-Architecture` | `64`, `32` | `64` | Arquitetura do Office (64 bits recomendado). |
| `-ExcludeApps` | `Access`, `Publisher`, `Groove`, `Lync`, `OneNote`, `Outlook`, `Teams` | `@()` | Apps a excluir (aceita array ou string separada por vírgula). |
| `-AddVisio` | `switch` | `false` | Inclui `VisioProRetail` no XML de instalação. |
| `-AddProject` | `switch` | `false` | Inclui `ProjectProRetail` no XML de instalação. |
| `-SkipBackup` | `switch` | `false` | Ignora o backup preventivo de assinaturas e `.PST`. |
| `-Silent` | `switch` | `false` | Usa `Display Level="None"` e encerra sem `Read-Host`. |
| `-OdtDir` | `string` | `C:\ProgramData\M365-ODT-Helper` | Diretório de trabalho do ODT, XMLs e backups. |
| `-LogPath` | `string` | `<OdtDir>\logs\m365-odt-helper_<data>.log` | Caminho customizado para o log de execução. |
| `-TargetUser` | `string` | *(Auto em `SYSTEM`)* | Usuário (`DOMINIO\user` ou caminho do perfil) para backup e limpeza de `HKCU`. |
| `-WhatIf` | `switch` | `false` | Simula todas as ações sem alterar o sistema. |
| `-Confirm` | `switch` | `false` | Solicita confirmação antes de cada etapa destrutiva. |

---

## Exemplos de automação (Intune / GPO / RMM)

**Simular remoção completa sem alterar a máquina:**
```powershell
.\scripts\m365-odt-helper.ps1 -Action Remove -WhatIf
```

**Instalação limpa corporativa silenciosa (64 bits, pt-br, Enterprise, sem bloat):**
```powershell
.\scripts\m365-odt-helper.ps1 -Action Install -License Enterprise -Language pt-br -Channel MonthlyEnterprise -ExcludeApps Access,Publisher,Groove,Lync -Silent
```

**Reparo completo via Intune / Batch wrapper (como `SYSTEM`):**
```cmd
m365-odt-helper.bat -Action Repair -License Business -Language pt-br -ExcludeApps Access,Publisher,Groove,Lync -Silent
```

**Reparo com Visio, Project e usuário alvo explícito:**
```powershell
.\scripts\m365-odt-helper.ps1 -Action Repair -License Enterprise -AddVisio -AddProject -TargetUser "CORP\maria.silva" -Silent
```

---

## Códigos de saída (Exit Codes)

| Código | Significado |
| :---: | :--- |
| `0` | Concluído com sucesso. |
| `1` | Erro geral, falta de privilégio de Administrador ou parâmetro inválido. |
| `2` | Falha ao obter ou validar a assinatura digital (Authenticode) do ODT. |
| `3` | Erro durante a etapa de remoção/limpeza profunda. |
| `4` | Erro durante a instalação via ODT (`setup.exe /configure`). |
| `3010` | Concluído com sucesso — reinicialização recomendada/necessária (padrão Intune/SCCM). |

---

## Backup preventivo do Outlook

Antes de remover o Office, o script salva em `<OdtDir>\Backup_Outlook_<yyyyMMdd_HHmmss>\`:
- **Assinaturas:** `%APPDATA%\Microsoft\Signatures` → `Signatures\`
- **Arquivos `.PST`:** buscados em `Documents`, `Outlook Files`, `Arquivos do Outlook` e equivalentes no `OneDrive` → `PST\`

O script verifica o **espaço livre em disco** (tamanho total dos `.PST` + 10% de margem) e renomeia automaticamente duplicatas para evitar sobrescrita. Para restaurar, basta copiar as pastas/arquivos de volta após abrir o Outlook pela primeira vez.

---

## Solução de problemas (Troubleshooting)

- **Erro `30015-45 (1018)`:** causado por resquícios do serviço `ClickToRunSvc`, tarefas agendadas ou chaves antigas. Execute `-Action Repair`, reinicie o computador ao final (código `3010`) e confira o log em `<OdtDir>\logs\`.
- **Erro `winget` `0x8a15000f`:** o script tenta primeiro o download direto oficial da Microsoft (ID `49117`), depois `winget`, e por último URL de fallback com aviso explícito no log.
- **Proxy / Firewall corporativo:** libere acesso HTTPS para `www.microsoft.com` e `download.microsoft.com`, ou pré-posicione um `setup.exe` assinado pela Microsoft em `<OdtDir>\setup.exe`.
- **Falha ao copiar `.PST`:** feche o Outlook ou verifique se o arquivo está em uso/bloqueado por sincronização.

---

## Estrutura do repositório

```text
├── .github/workflows/ci.yml    # Sintaxe PS 5.1, PSScriptAnalyzer e testes Pester
├── .gitattributes              # Classificação correta como PowerShell e EOL
├── scripts/
│   ├── m365-odt-helper.ps1     # Script principal (interativo + CLI)
│   └── m365-odt-helper.bat     # Wrapper Batch com checagem de admin e exit code
├── tests/
│   └── M365OdtHelper.Tests.ps1 # Testes unitários (AST, ExcludeApps, XML sem BOM)
├── index.html                  # Landing page e gerador interativo CLI (GitHub Pages)
├── LICENSE                     # Licença MIT
└── README.md
```

---

## Aviso legal e licença

Nenhum binário da Microsoft é redistribuído neste repositório. Todos os instaladores são obtidos diretamente dos servidores oficiais da Microsoft durante a execução e validados por assinatura digital. *Microsoft 365* e *Office Deployment Tool* são marcas registradas da Microsoft Corporation.

Licenciado sob a [Licença MIT](LICENSE).
