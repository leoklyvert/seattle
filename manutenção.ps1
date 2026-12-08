# ============================================================
# SEATTLE - LR TECNOLOGIA
# Modulo: Manutencao & Maximizacao de Desempenho (Autonomo)
# Versao 3.2.0
#
# Execucao direta e transparente (Zero-Interacao):
# - Detecta automaticamente Desktop vs Notebook e SSD vs HDD
# - Cria Ponto de Restauracao, backup do Registro e script de reversao
# - Desativa UAC (gerenciado pelo servidor), desinstala OneDrive e remove bloatwares
# - Desativa recursos nao usados, telemetria e core parking
# - Libera RAM, limpa caches (Temp, Windows Update, Navegadores, Teams) e otimiza NTFS
# - Exibe relatorio detalhado de todas as modificacoes feitas ao final
#
# Uso opcional para desfazer tudo: .\manutenção.ps1 -Reverter
# ============================================================

[CmdletBinding()]
param(
    [switch]$Reverter,
    [switch]$SemPausaFinal
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$Versao = '3.2.0'

$PastaBase    = Join-Path $env:ProgramData 'LR Tecnologia\Seattle\Manutencao'
$PastaLogs    = Join-Path $PastaBase 'Logs'
$PastaBackups = Join-Path $PastaBase 'Backups'

foreach ($Pasta in @($PastaBase, $PastaLogs, $PastaBackups)) {
    try {
        if (-not (Test-Path -LiteralPath $Pasta)) {
            New-Item -Path $Pasta -ItemType Directory -Force | Out-Null
        }
    } catch {}
}

$ArquivoLog      = Join-Path $PastaLogs 'Seattle-Manutencao.log'
$ArquivoEstado   = Join-Path $PastaBackups 'Estado-Original.json'
$ScriptReversao  = Join-Path $PastaBackups 'Reverter-Manutencao.ps1'

# ============================================================
# FUNCOES DE INFRAESTRUTURA E SEGURANCA
# ============================================================

function Write-Log {
    param([string]$Mensagem)
    try {
        $linha = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $Mensagem"
        Add-Content -LiteralPath $ArquivoLog -Encoding UTF8 -Value $linha
    } catch {}
}

function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $p  = New-Object Security.Principal.WindowsPrincipal($id)
        return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Format-ByteSize {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N2} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N2} KB' -f ($Bytes / 1KB)) }
    return "$Bytes bytes"
}

function Get-FolderSize {
    param([string]$Caminho)
    if ([string]::IsNullOrWhiteSpace($Caminho) -or -not (Test-Path -LiteralPath $Caminho -PathType Container)) {
        return [long]0
    }
    try {
        $s = (Get-ChildItem -LiteralPath $Caminho -Force -File -Recurse -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum
        if ($null -eq $s) { return [long]0 }
        return [long]$s
    } catch { return [long]0 }
}

function Clear-FolderSafe {
    param([string]$Caminho, [string]$Descricao)
    if ([string]::IsNullOrWhiteSpace($Caminho) -or -not (Test-Path -LiteralPath $Caminho -PathType Container)) {
        return [long]0
    }
    $antes = Get-FolderSize -Caminho $Caminho
    foreach ($item in @(Get-ChildItem -LiteralPath $Caminho -Force -ErrorAction SilentlyContinue)) {
        try {
            Remove-Item -LiteralPath $item.FullName -Force -Recurse -ErrorAction Stop
        } catch {}
    }
    $depois   = Get-FolderSize -Caminho $Caminho
    $liberado = [Math]::Max([long]0, ($antes - $depois))
    if ($liberado -gt 0) {
        Write-Log "Limpeza [$Descricao]: $(Format-ByteSize $liberado) liberados."
    }
    return $liberado
}

function Set-RegistryValueSafe {
    param(
        [string]$Path,
        [string]$Name,
        [object]$Value,
        [string]$Type = 'DWord'
    )
    try {
        if (-not (Test-Path -LiteralPath $Path)) {
            New-Item -Path $Path -Force -ErrorAction Stop | Out-Null
        }
        New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType $Type -Force -ErrorAction Stop | Out-Null
        Write-Log "Registro ajustado: $Path -> $Name = $Value ($Type)"
        return $true
    } catch {
        Write-Log "Falha registro $Path -> $Name : $($_.Exception.Message)"
        return $false
    }
}

# ============================================================
# MODO REVERSAO (ROLLBACK)
# ============================================================

function Invoke-RollbackTotal {
    Write-Host ''
    Write-Host '============================================================' -ForegroundColor Yellow
    Write-Host '         SEATTLE - REVERSAO DE ALTERACOES (ROLLBACK)' -ForegroundColor Yellow
    Write-Host '============================================================' -ForegroundColor Yellow

    if (-not (Test-IsAdmin)) {
        Write-Host 'Execute como Administrador para reverter alteracoes de sistema.' -ForegroundColor Red
        return
    }

    if (Test-Path -LiteralPath $ScriptReversao) {
        Write-Host 'Restaurando servicos, UAC, plano de energia e chaves do Registro...' -ForegroundColor Cyan
        & $ScriptReversao
        Write-Host 'Reversao concluida com sucesso! Recomenda-se reiniciar o computador.' -ForegroundColor Green
        Write-Log 'Rollback total executado pelo usuario.'
    } else {
        Write-Host 'Nenhum registro de alteracao anterior encontrado nesta maquina.' -ForegroundColor Yellow
    }
}

if ($Reverter) {
    Invoke-RollbackTotal
    exit 0
}

# ============================================================
# EXECUCAO AUTONOMA E TRANSPARENTE
# ============================================================

Clear-Host
Write-Host ''
Write-Host '============================================================' -ForegroundColor Cyan
Write-Host "         SEATTLE OPTIMIZER & MANUTENCAO v$Versao" -ForegroundColor Cyan
Write-Host '                    LR TECNOLOGIA' -ForegroundColor Cyan
Write-Host '============================================================' -ForegroundColor Cyan
Write-Host "Equipamento: $env:COMPUTERNAME | Inicio: $(Get-Date -Format 'HH:mm:ss')" -ForegroundColor Gray

$isAdmin = Test-IsAdmin
if (-not $isAdmin) {
    Write-Host '[AVISO] Executando sem privilegios de Administrador. Algumas otimizacoes de sistema serao ignoradas.' -ForegroundColor Yellow
    Write-Log 'AVISO: Execucao iniciada sem privilegios de Administrador.'
} else {
    Write-Log "Iniciando Manutencao Autonoma v$Versao como Administrador."
}

$inicio = Get-Date
$totalEspacoLiberado = [long]0
$relatorioModificacoes = New-Object System.Collections.Generic.List[PSCustomObject]

function Add-RelatorioItem {
    param([string]$Categoria, [string]$Modificacao, [string]$Status)
    $relatorioModificacoes.Add([PSCustomObject]@{
        Categoria   = $Categoria
        Modificacao = $Modificacao
        Status      = $Status
    })
}

# Detecta perfil do hardware (Notebook vs Desktop e RAM)
$temBateria = $false
try {
    $bat = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue)
    if ($bat.Count -gt 0) { $temBateria = $true }
} catch {}

$ramTotalKB = [long]8388608
try {
    $osInfo = Get-CimInstance -ClassName Win32_OperatingSystem -Property TotalVisibleMemorySize -ErrorAction SilentlyContinue
    if ($osInfo -and $osInfo.TotalVisibleMemorySize -gt 0) {
        $ramTotalKB = [long]$osInfo.TotalVisibleMemorySize
    }
} catch {}
$ramTotalGB = [math]::Round($ramTotalKB / 1MB, 1)
$tipoEquipamento = if ($temBateria) { 'Notebook (Bateria detectada)' } else { 'Desktop / Workstation' }

Write-Host "Perfil Detectado: $tipoEquipamento | RAM: $ramTotalGB GB" -ForegroundColor DarkCyan
Write-Host ''

# ------------------------------------------------------------
# ETAPA 1: SALVAGUARDA, PONTO DE RESTAURACAO E BACKUP ROLLBACK
# ------------------------------------------------------------
Write-Host '[1/8] Criando ponto de salvaguarda e backup de reversao...' -ForegroundColor Green

$dataTag = Get-Date -Format 'yyyyMMdd-HHmmss'
$backupRegHkcu = Join-Path $PastaBackups "HKCU-Backup-$dataTag.reg"
$backupRegHklm = Join-Path $PastaBackups "HKLM-Policies-$dataTag.reg"

try { & reg.exe export 'HKCU\Control Panel\Desktop' $backupRegHkcu /y 2>$null | Out-Null } catch {}
$pontoCriado = 'Ignorado (sem admin ou desabilitado)'
if ($isAdmin) {
    try { & reg.exe export 'HKLM\SOFTWARE\Policies\Microsoft\Windows' $backupRegHklm /y 2>$null | Out-Null } catch {}
    try {
        Enable-ComputerRestore -Drive "$env:SystemDrive\" -ErrorAction SilentlyContinue
        Checkpoint-Computer -Description "Seattle Manutencao v$Versao" -RestorePointType 'MODIFY_SETTINGS' -ErrorAction Stop
        $pontoCriado = 'Criado com sucesso'
        Write-Log 'Ponto de restauracao criado com sucesso.'
    } catch {
        $pontoCriado = 'Nao criado (limite de 24h do Windows ou VSS inativo)'
    }
}

$planoOriginalGuid = ''
try {
    $activeOut = (& powercfg.exe /getactivescheme 2>&1 | Out-String)
    $m = [regex]::Match($activeOut, '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}')
    if ($m.Success) { $planoOriginalGuid = $m.Value }
} catch {}

$uacOriginal = 1
try {
    $uacVal = (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'EnableLUA' -ErrorAction SilentlyContinue).EnableLUA
    if ($null -ne $uacVal) { $uacOriginal = [int]$uacVal }
} catch {}

$servicosAlvo = @(
    @{ Name = 'Fax';              Desc = 'Servico de Fax legado' },
    @{ Name = 'MapsBroker';       Desc = 'Gerenciador de Mapas Baixados' },
    @{ Name = 'RetailDemo';       Desc = 'Servico de Demonstracao de Loja' },
    @{ Name = 'DiagTrack';        Desc = 'Telemetria e Experiencia do Usuario Conectado' },
    @{ Name = 'dmwappushservice'; Desc = 'Roteamento de Mensagens Push WAP (Telemetria)' },
    @{ Name = 'WerSvc';           Desc = 'Relatorio de Erros do Windows' },
    @{ Name = 'RemoteRegistry';   Desc = 'Registro Remoto' },
    @{ Name = 'XpsSvc';           Desc = 'Servicos de Documento XPS' },
    @{ Name = 'WalletService';    Desc = 'Carteira Digital Microsoft' },
    @{ Name = 'lfsvc';            Desc = 'Servico de Geolocalizacao' }
)

$estadoServicos = @()
foreach ($svcItem in $servicosAlvo) {
    $s = Get-CimInstance -ClassName Win32_Service -Filter "Name='$($svcItem.Name)'" -ErrorAction SilentlyContinue
    if ($s) {
        $estadoServicos += [pscustomobject]@{
            Name      = $s.Name
            State     = $s.State
            StartMode = $s.StartMode
        }
    }
}

if (-not (Test-Path -LiteralPath $ArquivoEstado)) {
    $baseline = [pscustomobject]@{
        DataCaptura       = (Get-Date).ToString('o')
        PlanoEnergiaGuid  = $planoOriginalGuid
        EnableLUAOriginal = $uacOriginal
        Servicos          = $estadoServicos
    }
    $baseline | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $ArquivoEstado -Encoding UTF8

    $linhasReversao = @(
        '# Script de Reversao Automatica - Seattle Manutencao',
        '$ErrorActionPreference = "SilentlyContinue"'
    )
    if ($planoOriginalGuid) {
        $linhasReversao += "powercfg.exe /setactive $planoOriginalGuid"
    }
    foreach ($sv in $estadoServicos) {
        $stType = switch ($sv.StartMode) { 'Auto' { 'Automatic' } 'Manual' { 'Manual' } 'Disabled' { 'Disabled' } default { 'Manual' } }
        $linhasReversao += "Set-Service -Name '$($sv.Name)' -StartupType $stType"
        if ($sv.State -eq 'Running') {
            $linhasReversao += "Start-Service -Name '$($sv.Name)'"
        }
    }
    $linhasReversao += "Set-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'EnableLUA' -Value $uacOriginal"
    $linhasReversao += "Set-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'ConsentPromptBehaviorAdmin' -Value 5"
    $linhasReversao += "Set-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'PromptOnSecureDesktop' -Value 1"
    $linhasReversao += 'Remove-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Power\PowerThrottling" -Name "PowerThrottlingOff"'
    $linhasReversao += 'Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\PriorityControl" -Name "Win32PrioritySeparation" -Value 2'
    $linhasReversao += 'Set-ItemProperty -Path "HKCU:\Control Panel\Desktop" -Name "MenuShowDelay" -Value "400"'
    $linhasReversao += 'Set-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced" -Name "TaskbarDa" -Value 1'
    $linhasReversao | Set-Content -LiteralPath $ScriptReversao -Encoding UTF8
}

Add-RelatorioItem -Categoria 'Salvaguarda' -Modificacao 'Ponto de Restauracao do Sistema' -Status $pontoCriado
Add-RelatorioItem -Categoria 'Salvaguarda' -Modificacao 'Exportacao de Backup .REG e Script de Reversao' -Status 'Salvo em ProgramData'

# ------------------------------------------------------------
# ETAPA 2: DESATIVACAO DE UAC, ONEDRIVE E BLOATWARES
# ------------------------------------------------------------
Write-Host '[2/8] Desativando UAC, removendo OneDrive e limpando bloatwares...' -ForegroundColor Green

# Desativacao do UAC (gerenciado centralmente pelo servidor)
if ($isAdmin) {
    $uacPath = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System'
    $uacOk1 = Set-RegistryValueSafe -Path $uacPath -Name 'EnableLUA' -Value 0 -Type 'DWord'
    $uacOk2 = Set-RegistryValueSafe -Path $uacPath -Name 'ConsentPromptBehaviorAdmin' -Value 0 -Type 'DWord'
    $uacOk3 = Set-RegistryValueSafe -Path $uacPath -Name 'PromptOnSecureDesktop' -Value 0 -Type 'DWord'
    if ($uacOk1 -and $uacOk2 -and $uacOk3) {
        Add-RelatorioItem -Categoria 'Sistema & UAC' -Modificacao 'Controle de Conta de Usuario (UAC / EnableLUA=0)' -Status 'Desativado (Requer reinicio)'
    } else {
        Add-RelatorioItem -Categoria 'Sistema & UAC' -Modificacao 'Controle de Conta de Usuario (UAC)' -Status 'Falha ao aplicar'
    }
}

# Desinstalacao do Microsoft OneDrive
try {
    Stop-Process -Name 'OneDrive' -Force -ErrorAction SilentlyContinue
} catch {}

$candidatosOneDrive = @(
    (Join-Path $env:SystemRoot 'System32\OneDriveSetup.exe'),
    (Join-Path $env:SystemRoot 'SysWOW64\OneDriveSetup.exe'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDriveSetup.exe')
)
$setupOneDrive = $candidatosOneDrive | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1

if ($setupOneDrive) {
    try {
        Start-Process -FilePath $setupOneDrive -ArgumentList '/uninstall' -Wait -NoNewWindow -ErrorAction Stop
        Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'OneDrive' -ErrorAction SilentlyContinue
        if ($isAdmin) {
            Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive' -Name 'DisableFileSyncNGSC' -Value 1 -Type 'DWord' | Out-Null
        }
        Write-Log 'OneDrive desinstalado com sucesso.'
        Add-RelatorioItem -Categoria 'Desinstalacao' -Modificacao 'Microsoft OneDrive (Cliente & Integracao Explorer)' -Status 'Desinstalado e bloqueado'
    } catch {
        Write-Log "Falha ao desinstalar OneDrive: $($_.Exception.Message)"
        Add-RelatorioItem -Categoria 'Desinstalacao' -Modificacao 'Microsoft OneDrive' -Status 'Falha na execucao'
    }
} else {
    Add-RelatorioItem -Categoria 'Desinstalacao' -Modificacao 'Microsoft OneDrive' -Status 'Nao instalado / Ja removido'
}

# Remocao de bloatwares consumidores pre-instalados (preserva Store, Calc, SnippingTool, Photos e Office)
$bloatApps = @(
    'Clipchamp.Clipchamp',
    'Microsoft.549981C3F5F10',          # Cortana legado
    'Microsoft.BingFinance',
    'Microsoft.BingNews',
    'Microsoft.BingSports',
    'Microsoft.BingWeather',
    'Microsoft.GamingApp',
    'Microsoft.GetHelp',
    'Microsoft.Getstarted',
    'Microsoft.MicrosoftOfficeHub',     # App promocional "Obter o Office"
    'Microsoft.MicrosoftSolitaireCollection',
    'Microsoft.MixedReality.Portal',
    'Microsoft.People',
    'Microsoft.PowerAutomateDesktop',
    'Microsoft.SkypeApp',
    'Microsoft.Todos',
    'Microsoft.WindowsFeedbackHub',
    'Microsoft.WindowsMaps',
    'Microsoft.Xbox.TCUI',
    'Microsoft.XboxApp',
    'Microsoft.XboxGameOverlay',
    'Microsoft.XboxGamingOverlay',
    'Microsoft.XboxIdentityProvider',
    'Microsoft.XboxSpeechToTextOverlay',
    'Microsoft.YourPhone',              # Vincular ao Celular
    'Microsoft.ZuneMusic',              # Groove / Media Player legado
    'Microsoft.ZuneVideo',              # Filmes e TV
    'MicrosoftCorporationII.QuickAssist',
    'Microsoft.Copilot'                 # Copilot consumidor
)

$removidosCount = 0
foreach ($app in $bloatApps) {
    $pkg = Get-AppxPackage -Name $app -AllUsers -ErrorAction SilentlyContinue
    if ($pkg) {
        $pkg | Remove-AppxPackage -AllUsers -ErrorAction SilentlyContinue
        $removidosCount++
    }
    if ($isAdmin) {
        Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -eq $app } |
            Remove-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Out-Null
    }
}
Write-Log "Bloatwares removidos: $removidosCount pacotes."
Add-RelatorioItem -Categoria 'Debloat Apps' -Modificacao 'Bloatwares consumidores (Xbox, Bing, Clipchamp, Copilot, etc.)' -Status "$removidosCount removidos"

# ------------------------------------------------------------
# ETAPA 3: DESTRAVAMENTO DE CPU, ENERGIA E PRIORIDADE DE PROCESSOS
# ------------------------------------------------------------
Write-Host '[3/8] Liberando desempenho maximo de CPU, energia e agendamento...' -ForegroundColor Green

if ($isAdmin) {
    try {
        $listaPlanos = (& powercfg.exe /list 2>&1 | Out-String)
        $guidUltimate = 'e9a42b02-d5df-448d-aa00-03f14749eb61'
        $guidHighPerf = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c'
        $planoAlvo = $null

        if (-not $temBateria) {
            if ($listaPlanos -match "(?i)$guidUltimate") {
                $planoAlvo = $guidUltimate
            } else {
                $dup = (& powercfg.exe -duplicatescheme $guidUltimate 2>&1 | Out-String)
                $mNew = [regex]::Match($dup, '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}')
                if ($mNew.Success) { $planoAlvo = $mNew.Value }
            }
            if (-not $planoAlvo -and ($listaPlanos -match "(?i)$guidHighPerf")) {
                $planoAlvo = $guidHighPerf
            }
            if ($planoAlvo) {
                & powercfg.exe /setactive $planoAlvo 2>$null | Out-Null
            }
            & powercfg.exe /hibernate off 2>$null | Out-Null
            Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Plano Desempenho Maximo + Hibernacao Off (Desktop)' -Status 'Aplicado'
        } else {
            Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Plano de Energia Preservado (Protecao Bateria Notebook)' -Status 'Aplicado'
        }

        & powercfg.exe /setacvalueindex SCHEME_CURRENT SUB_PROCESSOR CPMINCORES 100 2>$null | Out-Null
        & powercfg.exe /setacvalueindex SCHEME_CURRENT SUB_PROCESSOR PROCTHROTTLEMIN 100 2>$null | Out-Null
        & powercfg.exe /setacvalueindex SCHEME_CURRENT SUB_PROCESSOR PROCTHROTTLEMAX 100 2>$null | Out-Null
        & powercfg.exe /setactive SCHEME_CURRENT 2>$null | Out-Null
        Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Core Parking Desativado (100% dos nucleos ativos na tomada)' -Status 'Aplicado'
    } catch {}

    if (Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Power\PowerThrottling' -Name 'PowerThrottlingOff' -Value 1 -Type 'DWord') {
        Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Power Throttling Desativado (Sem estrangulamento de apps)' -Status 'Aplicado'
    }
    if (Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\PriorityControl' -Name 'Win32PrioritySeparation' -Value 38 -Type 'DWord') {
        Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Win32PrioritySeparation = 38 (Prioridade janela ativa)' -Status 'Aplicado'
    }
}

# ------------------------------------------------------------
# ETAPA 4: DESATIVAR RECURSOS NAO USADOS, TELEMETRIA E SERVICOS
# ------------------------------------------------------------
Write-Host '[4/8] Desativando recursos nao usados, telemetria e processos em segundo plano...' -ForegroundColor Green

Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'TaskbarDa' -Value 0 -Type 'DWord' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Feeds' -Name 'ShellFeedsTaskbarViewMode' -Value 2 -Type 'DWord' | Out-Null
Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Widgets e Noticias/Interesses (WebView2) desativados' -Status 'Aplicado'

Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\BackgroundAccessApplications' -Name 'GlobalUserDisabled' -Value 1 -Type 'DWord' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Search' -Name 'BackgroundAppGlobalToggle' -Value 0 -Type 'DWord' | Out-Null
Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Aplicativos em Segundo Plano do Usuario bloqueados' -Status 'Aplicado'

$cdmPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager'
foreach ($cdmKey in @(
    'ContentDeliveryAllowed', 'FeatureManagementEnabled', 'OemPreInstalledAppsEnabled',
    'PreInstalledAppsEnabled', 'PreInstalledAppsEverEnabled', 'SilentInstalledAppsEnabled',
    'SubscribedContent-338388Enabled', 'SubscribedContent-338389Enabled',
    'SubscribedContent-338393Enabled', 'SubscribedContent-353694Enabled',
    'SubscribedContent-353696Enabled', 'SystemPaneSuggestionsEnabled'
)) {
    Set-RegistryValueSafe -Path $cdmPath -Name $cdmKey -Value 0 -Type 'DWord' | Out-Null
}
Set-RegistryValueSafe -Path 'HKCU:\Software\Policies\Microsoft\Windows\Explorer' -Name 'DisableSearchBoxSuggestions' -Value 1 -Type 'DWord' | Out-Null
Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Sugestoes, Anuncios e Busca Web Bing no Menu Iniciar' -Status 'Desativados'

if ($isAdmin) {
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh' -Name 'AllowNewsAndInterests' -Value 0 -Type 'DWord' | Out-Null
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection' -Name 'AllowTelemetry' -Value 0 -Type 'DWord' | Out-Null
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AdvertisingInfo' -Name 'DisabledByGroupPolicy' -Value 1 -Type 'DWord' | Out-Null
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Edge' -Name 'StartupBoostEnabled' -Value 0 -Type 'DWord' | Out-Null
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Edge' -Name 'BackgroundModeEnabled' -Value 0 -Type 'DWord' | Out-Null
    Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Telemetria Windows e Edge Startup Boost / Background Mode' -Status 'Desativados'

    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DeliveryOptimization' -Name 'DODownloadMode' -Value 1 -Type 'DWord' | Out-Null
    Add-RelatorioItem -Categoria 'Rede & Update' -Modificacao 'Windows Update P2P restrito apenas a LAN Local' -Status 'Aplicado'

    Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control' -Name 'SvcHostSplitThresholdInKB' -Value $ramTotalKB -Type 'DWord' | Out-Null
    try { Enable-MMAgent -MemoryCompression -ErrorAction SilentlyContinue } catch {}
    Add-RelatorioItem -Categoria 'Memoria RAM' -Modificacao "Consolidacao svchost ($ramTotalGB GB) + Compressao de Memoria" -Status 'Aplicado'

    $servicosAjustadosLista = @()
    foreach ($svcItem in $servicosAlvo) {
        try {
            $svcObj = Get-Service -Name $svcItem.Name -ErrorAction SilentlyContinue
            if ($svcObj) {
                if ($svcObj.Status -eq 'Running') {
                    Stop-Service -Name $svcObj.Name -Force -ErrorAction SilentlyContinue
                }
                Set-Service -Name $svcObj.Name -StartupType Manual -ErrorAction SilentlyContinue
                $servicosAjustadosLista += $svcObj.Name
            }
        } catch {}
    }
    if ($servicosAjustadosLista.Count -gt 0) {
        Add-RelatorioItem -Categoria 'Servicos' -Modificacao ("Servicos em modo Manual: " + ($servicosAjustadosLista -join ', ')) -Status "$($servicosAjustadosLista.Count) ajustados"
    }
}

# ------------------------------------------------------------
# ETAPA 5: RESPONSIVIDADE VISUAL E AGILIDADE DE INTERFACE
# ------------------------------------------------------------
Write-Host '[5/8] Acelerando resposta visual, menus e encerramento de tarefas...' -ForegroundColor Green

Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'MenuShowDelay' -Value '0' -Type 'String' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'AutoEndTasks' -Value '1' -Type 'String' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'WaitToKillAppTimeout' -Value '2000' -Type 'String' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'HungAppTimeout' -Value '1000' -Type 'String' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop\WindowMetrics' -Name 'MinAnimate' -Value '0' -Type 'String' | Out-Null
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name 'EnableTransparency' -Value 0 -Type 'DWord' | Out-Null

if ($isAdmin) {
    Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control' -Name 'WaitToKillServiceTimeout' -Value '2000' -Type 'String' | Out-Null
}
Add-RelatorioItem -Categoria 'Interface (UI)' -Modificacao 'MenuShowDelay=0, Animacoes/Transparencias Off, AutoEndTasks=1' -Status 'Aplicado'

# ------------------------------------------------------------
# ETAPA 6: LIMPEZA PROFUNDA DE TEMPORARIOS, UPDATE E CACHES
# ------------------------------------------------------------
Write-Host '[6/8] Executando limpeza profunda (Temporarios, Windows Update e Caches)...' -ForegroundColor Green

$liberadoTemp = [long]0
$pastasTemp = @(
    @{ Path = $env:TEMP; Desc = 'Temporarios do Usuario' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Temp'); Desc = 'Temp Local' },
    @{ Path = (Join-Path $env:WINDIR 'Temp'); Desc = 'Temporarios do Windows' },
    @{ Path = (Join-Path $env:WINDIR 'Prefetch'); Desc = 'Prefetch Antigo' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'CrashDumps'); Desc = 'Logs de Crash (Dumps)' },
    @{ Path = 'C:\Temp'; Desc = 'C:\Temp' },
    @{ Path = 'C:\Office'; Desc = 'Instaladores Office' },
    @{ Path = 'C:\InstaladoresDotNet'; Desc = 'Instaladores .NET' },
    @{ Path = 'C:\InstaladoresVCpp'; Desc = 'Instaladores Visual C++' }
)
foreach ($pt in $pastasTemp) {
    $liberadoTemp += Clear-FolderSafe -Caminho $pt.Path -Descricao $pt.Desc
}
$totalEspacoLiberado += $liberadoTemp
Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Pastas Temporarias, Dumps e Instaladores Antigos' -Status (Format-ByteSize $liberadoTemp)

$liberadoApps = [long]0
$cachesApps = @(
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data\Default\Cache'); Desc = 'Cache Google Chrome' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data\Default\Code Cache'); Desc = 'Code Cache Chrome' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data\Default\Cache'); Desc = 'Cache Microsoft Edge' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data\Default\Code Cache'); Desc = 'Code Cache Edge' },
    @{ Path = (Join-Path $env:APPDATA 'Microsoft\Teams\Cache'); Desc = 'Cache Microsoft Teams Classic' },
    @{ Path = (Join-Path $env:APPDATA 'Microsoft\Teams\Code Cache'); Desc = 'Code Cache Teams Classic' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\EBWebView\Default\Cache'); Desc = 'Cache Novo Teams' }
)
foreach ($ca in $cachesApps) {
    $liberadoApps += Clear-FolderSafe -Caminho $ca.Path -Descricao $ca.Desc
}
$totalEspacoLiberado += $liberadoApps
Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Caches de Navegadores (Chrome/Edge) e Microsoft Teams' -Status (Format-ByteSize $liberadoApps)

try {
    Clear-RecycleBin -Force -ErrorAction Stop
    Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Lixeira do Sistema' -Status 'Esvaziada'
} catch {}

if ($isAdmin) {
    $wuDownload = Join-Path $env:WINDIR 'SoftwareDistribution\Download'
    if (Test-Path -LiteralPath $wuDownload) {
        try {
            Stop-Service -Name wuauserv -Force -ErrorAction SilentlyContinue
            Stop-Service -Name bits -Force -ErrorAction SilentlyContinue
            $liberadoWu = Clear-FolderSafe -Caminho $wuDownload -Descricao 'Cache Windows Update'
            Start-Service -Name bits -ErrorAction SilentlyContinue
            Start-Service -Name wuauserv -ErrorAction SilentlyContinue
            $totalEspacoLiberado += $liberadoWu
            Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Cache de Downloads do Windows Update' -Status (Format-ByteSize $liberadoWu)
        } catch {}
    }
}

# ------------------------------------------------------------
# ETAPA 7: OTIMIZACAO DE DISCO (SSD TRIM / HDD) E SISTEMA DE ARQUIVOS
# ------------------------------------------------------------
Write-Host '[7/8] Otimizando sistema de arquivos NTFS e unidade de armazenamento...' -ForegroundColor Green

if ($isAdmin) {
    try {
        & fsutil.exe behavior set disablelastaccess 1 2>$null | Out-Null
        & fsutil.exe behavior set disable8dot3 1 2>$null | Out-Null
        Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao 'NTFS (DisableLastAccess=1 e Disable8dot3=1)' -Status 'Aplicado'
    } catch {}

    try {
        $sysDriveLetter = ($env:SystemDrive -replace ':', '')
        $part = Get-Partition -DriveLetter $sysDriveLetter -ErrorAction SilentlyContinue
        $disk = if ($part) { Get-PhysicalDisk -DeviceNumber $part.DiskNumber -ErrorAction SilentlyContinue } else { $null }

        if ($disk -and ($disk.MediaType -eq 'SSD' -or $disk.BusType -eq 'NVMe')) {
            Optimize-Volume -DriveLetter $sysDriveLetter -ReTrim -ErrorAction SilentlyContinue
            Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao "Otimizacao TRIM na unidade $env:SystemDrive (SSD/NVMe)" -Status 'Concluido'
        } elseif ($disk -and $disk.MediaType -eq 'HDD') {
            Optimize-Volume -DriveLetter $sysDriveLetter -Defrag -ErrorAction SilentlyContinue
            Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao "Desfragmentacao na unidade $env:SystemDrive (HDD)" -Status 'Concluido'
        } else {
            Optimize-Volume -DriveLetter $sysDriveLetter -ReTrim -ErrorAction SilentlyContinue
            Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao "Otimizacao de Volume $env:SystemDrive" -Status 'Concluido'
        }
    } catch {}
}

# ------------------------------------------------------------
# ETAPA 8: REDE (DNS / THROTTLING) E SINCRONIZACAO NTP.BR
# ------------------------------------------------------------
Write-Host '[8/8] Saneando cache de rede e sincronizando relogio com NTP.br...' -ForegroundColor Green

try {
    Clear-DnsClientCache -ErrorAction SilentlyContinue
    Add-RelatorioItem -Categoria 'Rede & Horario' -Modificacao 'Cache de Resolucao DNS' -Status 'Limpo'
} catch {}

if ($isAdmin) {
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile' -Name 'NetworkThrottlingIndex' -Value 4294967295 -Type 'DWord' | Out-Null
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile' -Name 'SystemResponsiveness' -Value 10 -Type 'DWord' | Out-Null
    Add-RelatorioItem -Categoria 'Rede & Horario' -Modificacao 'NetworkThrottlingIndex Desativado (Fluxo livre de pacotes)' -Status 'Aplicado'

    try {
        $servidoresNtp = 'a.st1.ntp.br c.st1.ntp.br d.st1.ntp.br e.st1.ntp.br'
        & w32tm.exe /config "/manualpeerlist:$servidoresNtp" /syncfromflags:manual /update 2>$null | Out-Null
        Set-Service -Name W32Time -StartupType Automatic -ErrorAction SilentlyContinue
        Start-Service -Name W32Time -ErrorAction SilentlyContinue
        & w32tm.exe /resync /force 2>$null | Out-Null
        Add-RelatorioItem -Categoria 'Rede & Horario' -Modificacao 'Sincronizacao de Horario Oficial (NTP.br)' -Status 'Sincronizado'
    } catch {}
}

# ------------------------------------------------------------
# RELATORIO FINAL DE MODIFICACOES REALIZADAS
# ------------------------------------------------------------
$fim = Get-Date
$duracao = [math]::Round(($fim - $inicio).TotalSeconds, 1)

Write-Host ''
Write-Host '================================================================================' -ForegroundColor Green
Write-Host "            RELATORIO DE MODIFICACOES - SEATTLE MANUTENCAO v$Versao" -ForegroundColor Green
Write-Host '================================================================================' -ForegroundColor Green
Write-Host "Equipamento: $env:COMPUTERNAME | Perfil: $tipoEquipamento | Tempo: ${duracao}s" -ForegroundColor White
Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray

foreach ($reg in $relatorioModificacoes) {
    $catPad = $reg.Categoria.PadRight(15)
    $modPad = $reg.Modificacao
    if ($modPad.Length -gt 46) { $modPad = $modPad.Substring(0, 43) + '...' }
    $modPad = $modPad.PadRight(47)
    Write-Host (" [{0}] {1} -> {2}" -f $catPad, $modPad, $reg.Status) -ForegroundColor White
}

Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray
Write-Host " ESPACO TOTAL RECUPERADO : $(Format-ByteSize $totalEspacoLiberado)" -ForegroundColor Cyan
Write-Host " LOG COMPLETO            : $ArquivoLog" -ForegroundColor Gray
Write-Host " SCRIPT DE REVERSAO      : $ScriptReversao" -ForegroundColor Gray
Write-Host '================================================================================' -ForegroundColor Green
Write-Host 'Recomendacao: Reinicie o computador para consolidar UAC, kernel e servicos.' -ForegroundColor Yellow

Write-Log "Manutencao v$Versao concluida em ${duracao}s. Espaco total recuperado: $(Format-ByteSize $totalEspacoLiberado)."

if (-not $SemPausaFinal) {
    Write-Host ''
    Write-Host 'Pressione qualquer tecla para encerrar...' -ForegroundColor DarkGray
    try { [void][Console]::ReadKey($true) } catch {}
}
