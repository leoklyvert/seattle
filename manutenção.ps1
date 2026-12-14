# ============================================================
# ROBO LR TECNOLOGIA
# Modulo: Diagnostico Primario & Manutencao Inteligente (Autonomo)
# Versao 4.2.2
# ============================================================

[CmdletBinding()]
param(
    [switch]$Reverter,
    [switch]$SemPausaFinal,
    [switch]$NaoAbrirRelatorio
)

$ErrorActionPreference = 'Continue';
$ProgressPreference = 'SilentlyContinue';
$Versao = '4.2.2';
$LogoUrlGitHub = 'https://raw.githubusercontent.com/leoklyvert/seattle/main/Logomarca/Nova%20Logomarca.png';

$PastaBase       = Join-Path $env:ProgramData 'LR Tecnologia\Robo\Manutencao';
$PastaLogs       = Join-Path $PastaBase 'Logs';
$PastaBackups    = Join-Path $PastaBase 'Backups';
$PastaRelatorios = Join-Path $PastaBase 'Relatorios';

$pastasCriar = @($PastaBase, $PastaLogs, $PastaBackups, $PastaRelatorios);
for ($idx = 0; $idx -lt $pastasCriar.Count; $idx++) {
    $Pasta = $pastasCriar[$idx];
    try {
        if (-not (Test-Path -LiteralPath $Pasta)) {
            New-Item -Path $Pasta -ItemType Directory -Force | Out-Null;
        }
    } catch {}
}

$ArquivoLog     = Join-Path $PastaLogs 'Robo-LR-Manutencao.log';
$ArquivoEstado  = Join-Path $PastaBackups 'Estado-Original.json';
$ScriptReversao = Join-Path $PastaBackups 'Reverter-Manutencao.ps1';

# ============================================================
# FUNCOES AUXILIARES
# ============================================================

function Write-Log {
    param([string]$Mensagem)
    try {
        $linha = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $Mensagem";
        Add-Content -LiteralPath $ArquivoLog -Encoding UTF8 -Value $linha;
    } catch {}
}

function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent();
        $p  = New-Object Security.Principal.WindowsPrincipal($id);
        return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator);
    } catch { return $false }
}

function Format-ByteSize {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N2} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N2} KB' -f ($Bytes / 1KB)) }
    return "$Bytes bytes";
}

function Get-HtmlEncoded {
    param([string]$Texto)
    if ([string]::IsNullOrEmpty($Texto)) { return '' }
    return [System.Net.WebUtility]::HtmlEncode($Texto);
}

function Get-LogoDataUri {
    param([string]$Url)
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;
        $wc = New-Object System.Net.WebClient;
        $bytes = $wc.DownloadData($Url);
        if ($bytes -and $bytes.Length -gt 0) {
            $b64 = [Convert]::ToBase64String($bytes);
            return "data:image/png;base64,$b64";
        }
    } catch {}
    return $Url;
}

function Get-FolderSize {
    param([string]$Caminho)
    if ([string]::IsNullOrWhiteSpace($Caminho) -or -not (Test-Path -LiteralPath $Caminho -PathType Container)) {
        return [long]0;
    }
    try {
        $s = (Get-ChildItem -LiteralPath $Caminho -Force -File -Recurse -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum;
        if ($null -eq $s) { return [long]0 }
        return [long]$s;
    } catch { return [long]0 }
}

function Clear-FolderSafe {
    param([string]$Caminho, [string]$Descricao)
    if ([string]::IsNullOrWhiteSpace($Caminho) -or -not (Test-Path -LiteralPath $Caminho -PathType Container)) {
        return [long]0;
    }
    $antes = Get-FolderSize -Caminho $Caminho;
    $itens = @(Get-ChildItem -LiteralPath $Caminho -Force -ErrorAction SilentlyContinue);
    for ($i = 0; $i -lt $itens.Count; $i++) {
        try {
            Remove-Item -LiteralPath $itens[$i].FullName -Force -Recurse -ErrorAction Stop;
        } catch {}
    }
    $depois   = Get-FolderSize -Caminho $Caminho;
    $liberado = [Math]::Max([long]0, ($antes - $depois));
    if ($liberado -gt 0) {
        Write-Log "Limpeza [$Descricao]: $(Format-ByteSize $liberado) liberados.";
    }
    return $liberado;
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
            New-Item -Path $Path -Force -ErrorAction Stop | Out-Null;
        }
        New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType $Type -Force -ErrorAction Stop | Out-Null;
        Write-Log "Registro ajustado: $Path -> $Name = $Value ($Type)";
        return $true;
    } catch {
        Write-Log "Falha registro $Path -> $Name : $($_.Exception.Message)";
        return $false;
    }
}

# ============================================================
# MODO REVERSAO (ROLLBACK)
# ============================================================

function Invoke-RollbackTotal {
    Write-Host '';
    Write-Host '============================================================' -ForegroundColor Yellow;
    Write-Host '     ROBO LR TECNOLOGIA - REVERSAO DE ALTERACOES (ROLLBACK)' -ForegroundColor Yellow;
    Write-Host '============================================================' -ForegroundColor Yellow;

    if (-not (Test-IsAdmin)) {
        Write-Host 'Execute como Administrador para reverter alteracoes de sistema.' -ForegroundColor Red;
        return;
    }

    if (Test-Path -LiteralPath $ScriptReversao) {
        Write-Host 'Restaurando servicos, UAC, plano de energia, DNS e chaves do Registro...' -ForegroundColor Cyan;
        & $ScriptReversao;
        Write-Host 'Reversao concluida com sucesso! Recomenda-se reiniciar o computador.' -ForegroundColor Green;
        Write-Log 'Rollback total executado pelo usuario.';
    } else {
        Write-Host 'Nenhum registro de alteracao anterior encontrado nesta maquina.' -ForegroundColor Yellow;
    }
}

if ($Reverter) {
    Invoke-RollbackTotal;
    exit 0;
}

# ============================================================
# INICIO DA EXECUCAO
# ============================================================

Clear-Host;
Write-Host '';
Write-Host '================================================================================' -ForegroundColor Cyan;
Write-Host "      ROBO LR TECNOLOGIA - DIAGNOSTICO & MANUTENCAO INTELIGENTE v$Versao" -ForegroundColor Cyan;
Write-Host '================================================================================' -ForegroundColor Cyan;

$isAdmin = Test-IsAdmin;
$inicio = Get-Date;
Write-Log "Iniciando Diagnostico e Manutencao v$Versao (Admin=$isAdmin).";

# ============================================================
# FASE 1: DIAGNOSTICO PRIMARIO DE PERFORMANCE E GARGALOS
# ============================================================
Write-Host '';
Write-Host '>>> FASE 1: EXECUTANDO DIAGNOSTICO PRIMARIO DO COMPUTADOR...' -ForegroundColor Yellow;

$diagnosticoItens = New-Object System.Collections.Generic.List[PSCustomObject];
function Add-DiagItem {
    param([string]$Severidade, [string]$Item, [string]$Detalhes)
    $diagnosticoItens.Add([PSCustomObject]@{
        Severidade = $Severidade;
        Item       = $Item;
        Detalhes   = $Detalhes
    });
}

# 1.1 Tipo de Equipamento (Notebook vs Desktop)
$temBateria = $false;
try {
    $bat = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue);
    if ($bat.Count -gt 0) { $temBateria = $true; }
} catch {}
$tipoEquipamento = if ($temBateria) { 'Notebook' } else { 'Desktop' };

# 1.2 Armazenamento Principal (HDD Mecanico vs SSD/NVMe e Espaco Livre)
$tipoDiscoPrincipal = 'Desconhecido';
$isHddMecanico = $false;
$espacoLivrePct = 100;
$espacoLivreGB = 0;
$espacoTotalGB = 0;

try {
    $sysDriveLetter = ($env:SystemDrive -replace ':', '');
    $vol = Get-Volume -DriveLetter $sysDriveLetter -ErrorAction SilentlyContinue;
    if ($vol -and $vol.Size -gt 0) {
        $espacoLivreGB = [math]::Round($vol.SizeRemaining / 1GB, 1);
        $espacoTotalGB = [math]::Round($vol.Size / 1GB, 1);
        $espacoLivrePct = [math]::Round(($vol.SizeRemaining / $vol.Size) * 100, 1);
    }
    $part = Get-Partition -DriveLetter $sysDriveLetter -ErrorAction SilentlyContinue;
    $disk = if ($part) { Get-PhysicalDisk -DeviceNumber $part.DiskNumber -ErrorAction SilentlyContinue } else { $null };
    if ($disk) {
        if ($disk.BusType -eq 'NVMe') { $tipoDiscoPrincipal = 'SSD NVMe'; }
        elseif ($disk.MediaType -eq 'SSD') { $tipoDiscoPrincipal = 'SSD'; }
        elseif ($disk.MediaType -eq 'HDD') {
            $tipoDiscoPrincipal = 'HDD Mecanico';
            $isHddMecanico = $true;
        } else {
            $tipoDiscoPrincipal = "$($disk.MediaType) ($($disk.BusType))";
        }
    }
} catch {}

if ($isHddMecanico) {
    Add-DiagItem -Severidade 'CRITICO' -Item 'Disco Principal (HDD Mecanico)' -Detalhes 'HD mecanico causa lentidao severa no Windows 10/11. Recomendar upgrade para SSD.';
} else {
    Add-DiagItem -Severidade 'OK' -Item "Disco Principal ($tipoDiscoPrincipal)" -Detalhes 'Armazenamento rapido adequado para o sistema.';
}

if ($espacoLivrePct -lt 10) {
    Add-DiagItem -Severidade 'CRITICO' -Item 'Espaco em Disco Critico' -Detalhes "Apenas $espacoLivreGB GB livres ($espacoLivrePct% de $espacoTotalGB GB). Risco de travamento.";
} elseif ($espacoLivrePct -lt 20) {
    Add-DiagItem -Severidade 'ATENCAO' -Item 'Espaco em Disco Baixo' -Detalhes "$espacoLivreGB GB livres ($espacoLivrePct% de $espacoTotalGB GB).";
} else {
    Add-DiagItem -Severidade 'OK' -Item 'Espaco em Disco' -Detalhes "$espacoLivreGB GB livres ($espacoLivrePct% disponivel).";
}

# 1.3 Memoria RAM Instalada e Consumo Atual
$ramTotalKB = [long]8388608;
$ramLivreKB = [long]4194304;
try {
    $osInfo = Get-CimInstance -ClassName Win32_OperatingSystem -Property TotalVisibleMemorySize,FreePhysicalMemory,LastBootUpTime -ErrorAction SilentlyContinue;
    if ($osInfo) {
        $ramTotalKB = [long]$osInfo.TotalVisibleMemorySize;
        $ramLivreKB = [long]$osInfo.FreePhysicalMemory;
    }
} catch {}
$ramTotalGB = [math]::Round($ramTotalKB / 1MB, 1);
$ramUsadaGB = [math]::Round(($ramTotalKB - $ramLivreKB) / 1MB, 1);
$ramUsoPct  = [math]::Round((($ramTotalKB - $ramLivreKB) / $ramTotalKB) * 100, 0);
$poucaRam   = ($ramTotalGB -le 8.2);

if ($ramTotalGB -le 4.2) {
    Add-DiagItem -Severidade 'CRITICO' -Item "Pouca RAM Instalada ($ramTotalGB GB)" -Detalhes 'Capacidade insuficiente para Windows 10/11 moderno. Recomendar upgrade.';
} elseif ($poucaRam) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "RAM Limitrofe ($ramTotalGB GB)" -Detalhes '8 GB exige otimizacao agressiva de processos em segundo plano.';
} else {
    Add-DiagItem -Severidade 'OK' -Item "RAM Instalada ($ramTotalGB GB)" -Detalhes 'Capacidade fisica adequada.';
}

if ($ramUsoPct -ge 85) {
    Add-DiagItem -Severidade 'CRITICO' -Item "Consumo Alto de RAM ($ramUsoPct%)" -Detalhes "$ramUsadaGB GB de $ramTotalGB GB em uso no momento.";
} elseif ($ramUsoPct -ge 70) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "Consumo Elevado de RAM ($ramUsoPct%)" -Detalhes "$ramUsadaGB GB de $ramTotalGB GB em uso no momento.";
} else {
    Add-DiagItem -Severidade 'OK' -Item "Consumo de RAM ($ramUsoPct%)" -Detalhes "$ramUsadaGB GB de $ramTotalGB GB em uso.";
}

# 1.4 Carga de CPU e Uptime (Tempo sem reiniciar)
$cpuCargaPct = 0;
$uptimeDias = 0;
try {
    $cpuSamples = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction SilentlyContinue | Select-Object -ExpandProperty LoadPercentage);
    if ($cpuSamples.Count -gt 0) {
        $cpuCargaPct = [math]::Round(($cpuSamples | Measure-Object -Average).Average, 0);
    }
    if ($osInfo -and $osInfo.LastBootUpTime) {
        $uptimeDias = [math]::Round(((Get-Date) - $osInfo.LastBootUpTime).TotalDays, 1);
    }
} catch {}

if ($cpuCargaPct -ge 80) {
    Add-DiagItem -Severidade 'CRITICO' -Item "Processamento Elevado ($cpuCargaPct%)" -Detalhes 'CPU sobrecarregada no momento da analise.';
} elseif ($cpuCargaPct -ge 50) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "Processamento Moderado/Alto ($cpuCargaPct%)" -Detalhes 'Carga acima do normal em repouso.';
} else {
    Add-DiagItem -Severidade 'OK' -Item "Carga Atual da CPU ($cpuCargaPct%)" -Detalhes 'Processador operando dentro da normalidade.';
}

if ($uptimeDias -ge 7) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "Tempo Ligado ($uptimeDias dias)" -Detalhes 'Computador ha muito tempo sem reiniciar (acumulo de cache/kernel).';
} else {
    Add-DiagItem -Severidade 'OK' -Item "Tempo Ligado ($uptimeDias dias)" -Detalhes 'Tempo de atividade dentro do recomendado.';
}

# 1.5 Top Processos Consumidores de RAM e CPU
$topRam = @(Get-Process -ErrorAction SilentlyContinue | Sort-Object WorkingSet64 -Descending | Select-Object -First 3);
$topRamTexto = ($topRam | ForEach-Object { "$($_.ProcessName) ($([math]::Round($_.WorkingSet64 / 1MB, 0)) MB)" }) -join ', ';

$topCpu = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -ne 'Idle' } | Sort-Object CPU -Descending | Select-Object -First 3);
$topCpuTexto = ($topCpu | ForEach-Object { "$($_.ProcessName) ($([math]::Round($_.CPU, 0))s)" }) -join ', ';

# 1.6 Calculo Previo de Arquivos Temporarios e Caches Acumulados
$pastasDiag = @(
    $env:TEMP,
    (Join-Path $env:LOCALAPPDATA 'Temp'),
    (Join-Path $env:WINDIR 'Temp'),
    (Join-Path $env:WINDIR 'SoftwareDistribution\Download'),
    (Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data\Default\Cache'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data\Default\Cache'),
    (Join-Path $env:APPDATA 'Microsoft\Teams\Cache'),
    (Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\EBWebView\Default\Cache')
);
$lixoEstimado = [long]0;
for ($i = 0; $i -lt $pastasDiag.Count; $i++) {
    $lixoEstimado += Get-FolderSize -Caminho $pastasDiag[$i];
}

if ($lixoEstimado -ge 2GB) {
    Add-DiagItem -Severidade 'CRITICO' -Item 'Acumulo Alto de Temporarios/Cache' -Detalhes "$(Format-ByteSize $lixoEstimado) de arquivos temporarios e caches acumulados.";
} elseif ($lixoEstimado -ge 500MB) {
    Add-DiagItem -Severidade 'ATENCAO' -Item 'Acumulo de Temporarios/Cache' -Detalhes "$(Format-ByteSize $lixoEstimado) detectados para limpeza.";
} else {
    Add-DiagItem -Severidade 'OK' -Item 'Arquivos Temporarios/Cache' -Detalhes "$(Format-ByteSize $lixoEstimado) acumulados.";
}

# 1.7 Diagnostico Detalhado de Wi-Fi (Banda, Canal e Sinal)
$wifiDiagInfo = 'Conexao Cabeada (Ethernet) ou sem Wi-Fi ativo';
try {
    $netshWlan = netsh wlan show interfaces 2>$null;
    if ($netshWlan) {
        $estadoWlan = ($netshWlan | Select-String '^\s*Estado\s*:|^\s*State\s*:').ToString();
        if ($estadoWlan -match 'conectado|connected') {
            $wSsid  = (($netshWlan | Select-String '^\s*SSID\s*:').ToString() -split ':', 2)[1].Trim();
            $wRadio = (($netshWlan | Select-String 'Tipo de r|Radio type').ToString() -split ':', 2)[1].Trim();
            $wCanal = (($netshWlan | Select-String '^\s*Canal\s*:|^\s*Channel\s*:').ToString() -split ':', 2)[1].Trim();
            $wSinal = (($netshWlan | Select-String '^\s*Sinal\s*:|^\s*Signal\s*:').ToString() -split ':', 2)[1].Trim();
            $wRx    = (($netshWlan | Select-String 'Taxa de recep|Receive rate').ToString() -split ':', 2)[1].Trim();
            $wTx    = (($netshWlan | Select-String 'Taxa de transm|Transmit rate').ToString() -split ':', 2)[1].Trim();

            $sinalNum = 0;
            [int]::TryParse(($wSinal -replace '%', ''), [ref]$sinalNum) | Out-Null;
            $canalNum = 0;
            [int]::TryParse($wCanal, [ref]$canalNum) | Out-Null;
            $bandaLabel = if ($canalNum -ge 1 -and $canalNum -le 14) { '2.4 GHz' } elseif ($canalNum -ge 32) { '5 GHz / 6 GHz' } else { $wRadio };

            $wifiDiagInfo = "Rede '$wSsid' | Banda: $bandaLabel (Canal $wCanal) | Sinal: $wSinal | Rx/Tx: $wRx/$wTx Mbps";

            if ($sinalNum -gt 0 -and $sinalNum -lt 55) {
                Add-DiagItem -Severidade 'CRITICO' -Item "Sinal Wi-Fi Fraco ($wSinal)" -Detalhes "$wifiDiagInfo. Distancia/barreiras reduzem a velocidade.";
            } elseif ($canalNum -ge 1 -and $canalNum -le 14) {
                Add-DiagItem -Severidade 'ATENCAO' -Item 'Wi-Fi em Frequencia 2.4 GHz' -Detalhes "$wifiDiagInfo. Se disponivel, preferir rede 5 GHz para maior velocidade.";
            } else {
                Add-DiagItem -Severidade 'OK' -Item "Conexao Wi-Fi ($bandaLabel)" -Detalhes $wifiDiagInfo;
            }
        }
    }
} catch {}

# Exibe Quadro de Diagnostico Primario
Write-Host '';
Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray;
Write-Host " DIAGNOSTICO INICIAL | $env:COMPUTERNAME ($tipoEquipamento) | Uptime: ${uptimeDias}d" -ForegroundColor White;
Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray;
for ($i = 0; $i -lt $diagnosticoItens.Count; $i++) {
    $d = $diagnosticoItens[$i];
    $cor = switch ($d.Severidade) { 'CRITICO' { 'Red' } 'ATENCAO' { 'Yellow' } default { 'Green' } };
    $sevPad = $d.Severidade.PadRight(7);
    Write-Host (" [{0}] {1}: {2}" -f $sevPad, $d.Item, $d.Detalhes) -ForegroundColor $cor;
    Write-Log "Diagnostico [$($d.Severidade)] $($d.Item): $($d.Detalhes)";
}
Write-Host " [INFO   ] Maiores consumidores de RAM : $topRamTexto" -ForegroundColor Gray;
Write-Host " [INFO   ] Processos com mais tempo CPU: $topCpuTexto" -ForegroundColor Gray;
Write-Host " [INFO   ] Status Wi-Fi / Rede         : $wifiDiagInfo" -ForegroundColor Gray;
Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray;

# ============================================================
# FASE 2: MANUTENCAO AUTONOMA ADAPTADA AO DIAGNOSTICO
# ============================================================
Write-Host '';
Write-Host '>>> FASE 2: EXECUTANDO MANUTENCAO E OTIMIZACAO ADAPTATIVA...' -ForegroundColor Cyan;

if (-not $isAdmin) {
    Write-Host '[AVISO] Executando sem Administrador. Ajustes de sistema, servicos e DNS serao limitados.' -ForegroundColor Yellow;
}

$totalEspacoLiberado = [long]0;
$relatorioModificacoes = New-Object System.Collections.Generic.List[PSCustomObject];
function Add-RelatorioItem {
    param([string]$Categoria, [string]$Modificacao, [string]$Status)
    $relatorioModificacoes.Add([PSCustomObject]@{
        Categoria   = $Categoria;
        Modificacao = $Modificacao;
        Status      = $Status
    });
}

# ------------------------------------------------------------
# ETAPA 1: SALVAGUARDA, PONTO DE RESTAURACAO E BACKUP ROLLBACK
# ------------------------------------------------------------
Write-Host '[1/8] Criando ponto de salvaguarda e backup de reversao...' -ForegroundColor Green;

$dataTag = Get-Date -Format 'yyyyMMdd-HHmmss';
$backupRegHkcu = Join-Path $PastaBackups "HKCU-Backup-$dataTag.reg";
$backupRegHklm = Join-Path $PastaBackups "HKLM-Policies-$dataTag.reg";

try { & reg.exe export 'HKCU\Control Panel\Desktop' $backupRegHkcu /y 2>$null | Out-Null } catch {}
$pontoCriado = 'Ignorado (sem admin ou desabilitado)';
if ($isAdmin) {
    try { & reg.exe export 'HKLM\SOFTWARE\Policies\Microsoft\Windows' $backupRegHklm /y 2>$null | Out-Null } catch {}
    try {
        Enable-ComputerRestore -Drive "$env:SystemDrive\" -ErrorAction SilentlyContinue;
        Checkpoint-Computer -Description "Robo LR Tecnologia Manutencao v$Versao" -RestorePointType 'MODIFY_SETTINGS' -ErrorAction Stop;
        $pontoCriado = 'Criado com sucesso';
    } catch {
        $pontoCriado = 'Nao criado (limite 24h Windows ou VSS inativo)';
    }
}

$planoOriginalGuid = '';
try {
    $activeOut = (& powercfg.exe /getactivescheme 2>&1 | Out-String);
    $m = [regex]::Match($activeOut, '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}');
    if ($m.Success) { $planoOriginalGuid = $m.Value; }
} catch {}

$uacOriginal = 1;
try {
    $uacVal = (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'EnableLUA' -ErrorAction SilentlyContinue).EnableLUA;
    if ($null -ne $uacVal) { $uacOriginal = [int]$uacVal; }
} catch {}

# Captura DNS original dos adaptadores fisicos para rollback
$dnsOriginalLista = @();
try {
    $adsBackup = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object {
        $_.Status -eq 'Up' -and
        $_.Name -notmatch 'VPN|WireGuard|OpenVPN|TAP|TUN|Wintun|Forti|AnyConnect|GlobalProtect|Tailscale|ZeroTier|Hamachi|Radmin|vEthernet|Bluetooth' -and
        $_.InterfaceDescription -notmatch 'VPN|WireGuard|OpenVPN|TAP-Windows|Wintun|Fortinet|Cisco|Virtual|Miniport'
    });
    for ($i = 0; $i -lt $adsBackup.Count; $i++) {
        $adb = $adsBackup[$i];
        $dnsCfg = Get-DnsClientServerAddress -InterfaceIndex $adb.ifIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue;
        $dnsOriginalLista += [pscustomobject]@{
            InterfaceIndex  = $adb.ifIndex;
            Name            = $adb.Name;
            ServerAddresses = if ($dnsCfg) { @($dnsCfg.ServerAddresses) } else { @() }
        };
    }
} catch {}

# Define lista de servicos conforme o diagnostico de hardware
$servicosAlvo = @(
    'Fax', 'MapsBroker', 'RetailDemo', 'DiagTrack', 'dmwappushservice',
    'WerSvc', 'RemoteRegistry', 'XpsSvc', 'WalletService', 'lfsvc'
);
if ($isHddMecanico -or $poucaRam) {
    $servicosAlvo += @('SysMain', 'WSearch');
}

$estadoServicos = @();
for ($i = 0; $i -lt $servicosAlvo.Count; $i++) {
    $svcName = $servicosAlvo[$i];
    $s = Get-CimInstance -ClassName Win32_Service -Filter "Name='$svcName'" -ErrorAction SilentlyContinue;
    if ($s) {
        $estadoServicos += [pscustomobject]@{
            Name      = $s.Name;
            State     = $s.State;
            StartMode = $s.StartMode
        };
    }
}

if (-not (Test-Path -LiteralPath $ArquivoEstado)) {
    $baseline = [pscustomobject]@{
        DataCaptura       = (Get-Date).ToString('o');
        PlanoEnergiaGuid  = $planoOriginalGuid;
        EnableLUAOriginal = $uacOriginal;
        Servicos          = $estadoServicos;
        DnsOriginal       = $dnsOriginalLista
    };
    $baseline | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $ArquivoEstado -Encoding UTF8;

    $linhasReversao = @(
        '# Script de Reversao Automatica - Robo LR Tecnologia',
        '$ErrorActionPreference = "SilentlyContinue"'
    );
    if ($planoOriginalGuid) {
        $linhasReversao += "powercfg.exe /setactive $planoOriginalGuid";
    }
    for ($i = 0; $i -lt $estadoServicos.Count; $i++) {
        $sv = $estadoServicos[$i];
        $stType = switch ($sv.StartMode) { 'Auto' { 'Automatic' } 'Manual' { 'Manual' } 'Disabled' { 'Disabled' } default { 'Manual' } };
        $linhasReversao += "Set-Service -Name '$($sv.Name)' -StartupType $stType";
        if ($sv.State -eq 'Running') {
            $linhasReversao += "Start-Service -Name '$($sv.Name)'";
        }
    }
    for ($i = 0; $i -lt $dnsOriginalLista.Count; $i++) {
        $dnsItem = $dnsOriginalLista[$i];
        if ($dnsItem.ServerAddresses.Count -gt 0) {
            $joinedDns = ($dnsItem.ServerAddresses | ForEach-Object { "'$_'" }) -join ', ';
            $linhasReversao += "Set-DnsClientServerAddress -InterfaceIndex $($dnsItem.InterfaceIndex) -ServerAddresses @($joinedDns)";
        } else {
            $linhasReversao += "Set-DnsClientServerAddress -InterfaceIndex $($dnsItem.InterfaceIndex) -ResetServerAddresses";
        }
    }
    $linhasReversao += "Set-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'EnableLUA' -Value $uacOriginal";
    $linhasReversao += "Set-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'ConsentPromptBehaviorAdmin' -Value 5";
    $linhasReversao += "Set-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'PromptOnSecureDesktop' -Value 1";
    $linhasReversao += 'Remove-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Power\PowerThrottling" -Name "PowerThrottlingOff"';
    $linhasReversao += 'Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\PriorityControl" -Name "Win32PrioritySeparation" -Value 2';
    $linhasReversao += 'Set-ItemProperty -Path "HKCU:\Control Panel\Desktop" -Name "MenuShowDelay" -Value "400"';
    $linhasReversao += 'Set-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced" -Name "TaskbarDa" -Value 1';
    $linhasReversao | Set-Content -LiteralPath $ScriptReversao -Encoding UTF8;
}

Add-RelatorioItem -Categoria 'Salvaguarda' -Modificacao 'Ponto de Restauracao e Script de Reversao (com DNS)' -Status $pontoCriado;

# ------------------------------------------------------------
# ETAPA 2: DESATIVACAO DE UAC, ONEDRIVE E BLOATWARES
# ------------------------------------------------------------
Write-Host '[2/8] Desativando UAC, removendo OneDrive e limpando bloatwares...' -ForegroundColor Green;

if ($isAdmin) {
    $uacPath = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System';
    $uacOk1 = Set-RegistryValueSafe -Path $uacPath -Name 'EnableLUA' -Value 0 -Type 'DWord';
    $uacOk2 = Set-RegistryValueSafe -Path $uacPath -Name 'ConsentPromptBehaviorAdmin' -Value 0 -Type 'DWord';
    $uacOk3 = Set-RegistryValueSafe -Path $uacPath -Name 'PromptOnSecureDesktop' -Value 0 -Type 'DWord';
    if ($uacOk1 -and $uacOk2 -and $uacOk3) {
        Add-RelatorioItem -Categoria 'Sistema & UAC' -Modificacao 'Controle de Conta de Usuario (UAC / EnableLUA=0)' -Status 'Desativado';
    }
}

try { Stop-Process -Name 'OneDrive' -Force -ErrorAction SilentlyContinue } catch {}
$candidatosOneDrive = @(
    (Join-Path $env:SystemRoot 'System32\OneDriveSetup.exe'),
    (Join-Path $env:SystemRoot 'SysWOW64\OneDriveSetup.exe'),
    (Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDriveSetup.exe')
);
$setupOneDrive = $candidatosOneDrive | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1;

if ($setupOneDrive) {
    try {
        Start-Process -FilePath $setupOneDrive -ArgumentList '/uninstall' -Wait -NoNewWindow -ErrorAction Stop;
        Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'OneDrive' -ErrorAction SilentlyContinue;
        if ($isAdmin) {
            Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive' -Name 'DisableFileSyncNGSC' -Value 1 -Type 'DWord' | Out-Null;
        }
        Add-RelatorioItem -Categoria 'Desinstalacao' -Modificacao 'Microsoft OneDrive (Cliente & Integracao Explorer)' -Status 'Desinstalado';
    } catch {
        Add-RelatorioItem -Categoria 'Desinstalacao' -Modificacao 'Microsoft OneDrive' -Status 'Falha';
    }
} else {
    Add-RelatorioItem -Categoria 'Desinstalacao' -Modificacao 'Microsoft OneDrive' -Status 'Nao instalado';
}

$bloatApps = @(
    'Clipchamp.Clipchamp', 'Microsoft.549981C3F5F10', 'Microsoft.BingFinance',
    'Microsoft.BingNews', 'Microsoft.BingSports', 'Microsoft.BingWeather',
    'Microsoft.GamingApp', 'Microsoft.GetHelp', 'Microsoft.Getstarted',
    'Microsoft.MicrosoftOfficeHub', 'Microsoft.MicrosoftSolitaireCollection',
    'Microsoft.MixedReality.Portal', 'Microsoft.People', 'Microsoft.PowerAutomateDesktop',
    'Microsoft.SkypeApp', 'Microsoft.Todos', 'Microsoft.WindowsFeedbackHub',
    'Microsoft.WindowsMaps', 'Microsoft.Xbox.TCUI', 'Microsoft.XboxApp',
    'Microsoft.XboxGameOverlay', 'Microsoft.XboxGamingOverlay',
    'Microsoft.XboxIdentityProvider', 'Microsoft.XboxSpeechToTextOverlay',
    'Microsoft.YourPhone', 'Microsoft.ZuneMusic', 'Microsoft.ZuneVideo',
    'MicrosoftCorporationII.QuickAssist', 'Microsoft.Copilot'
);

$removidosCount = 0;
for ($i = 0; $i -lt $bloatApps.Count; $i++) {
    $app = $bloatApps[$i];
    $pkg = Get-AppxPackage -Name $app -AllUsers -ErrorAction SilentlyContinue;
    if ($pkg) {
        $pkg | Remove-AppxPackage -AllUsers -ErrorAction SilentlyContinue;
        $removidosCount++;
    }
    if ($isAdmin) {
        Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -eq $app } |
            Remove-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Out-Null;
    }
}
Add-RelatorioItem -Categoria 'Debloat Apps' -Modificacao 'Bloatwares consumidores (Xbox, Bing, Clipchamp, Copilot, etc.)' -Status "$removidosCount removidos";

# ------------------------------------------------------------
# ETAPA 3: DESTRAVAMENTO DE CPU, ENERGIA E PRIORIDADE DE PROCESSOS
# ------------------------------------------------------------
Write-Host '[3/8] Liberando desempenho maximo de CPU, energia e agendamento...' -ForegroundColor Green;

if ($isAdmin) {
    try {
        $listaPlanos = (& powercfg.exe /list 2>&1 | Out-String);
        $guidUltimate = 'e9a42b02-d5df-448d-aa00-03f14749eb61';
        $guidHighPerf = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c';
        $planoAlvo = $null;

        if (-not $temBateria) {
            if ($listaPlanos -match "(?i)$guidUltimate") {
                $planoAlvo = $guidUltimate;
            } else {
                $dup = (& powercfg.exe -duplicatescheme $guidUltimate 2>&1 | Out-String);
                $mNew = [regex]::Match($dup, '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}');
                if ($mNew.Success) { $planoAlvo = $mNew.Value; }
            }
            if (-not $planoAlvo -and ($listaPlanos -match "(?i)$guidHighPerf")) {
                $planoAlvo = $guidHighPerf;
            }
            if ($planoAlvo) { & powercfg.exe /setactive $planoAlvo 2>$null | Out-Null; }
            & powercfg.exe /hibernate off 2>$null | Out-Null;
            Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Plano Desempenho Maximo + Hibernacao Off (Desktop)' -Status 'Aplicado';
        } else {
            Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Plano de Energia Preservado (Protecao Bateria Notebook)' -Status 'Aplicado';
        }

        & powercfg.exe /setacvalueindex SCHEME_CURRENT SUB_PROCESSOR CPMINCORES 100 2>$null | Out-Null;
        & powercfg.exe /setacvalueindex SCHEME_CURRENT SUB_PROCESSOR PROCTHROTTLEMIN 100 2>$null | Out-Null;
        & powercfg.exe /setacvalueindex SCHEME_CURRENT SUB_PROCESSOR PROCTHROTTLEMAX 100 2>$null | Out-Null;
        & powercfg.exe /setactive SCHEME_CURRENT 2>$null | Out-Null;
        Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Core Parking Desativado (100% nucleos ativos na tomada)' -Status 'Aplicado';
    } catch {}

    Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Power\PowerThrottling' -Name 'PowerThrottlingOff' -Value 1 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\PriorityControl' -Name 'Win32PrioritySeparation' -Value 38 -Type 'DWord' | Out-Null;
    Add-RelatorioItem -Categoria 'Energia & CPU' -Modificacao 'Power Throttling Off + Prioridade Janela Ativa (38)' -Status 'Aplicado';
}

# ------------------------------------------------------------
# ETAPA 4: DESATIVAR RECURSOS NAO USADOS, TELEMETRIA E SERVICOS
# ------------------------------------------------------------
Write-Host '[4/8] Desativando recursos nao usados, telemetria e processos em segundo plano...' -ForegroundColor Green;

Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'TaskbarDa' -Value 0 -Type 'DWord' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Feeds' -Name 'ShellFeedsTaskbarViewMode' -Value 2 -Type 'DWord' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\BackgroundAccessApplications' -Name 'GlobalUserDisabled' -Value 1 -Type 'DWord' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Search' -Name 'BackgroundAppGlobalToggle' -Value 0 -Type 'DWord' | Out-Null;
Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Widgets, WebView2 e Apps em Segundo Plano bloqueados' -Status 'Aplicado';

$cdmPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager';
$cdmKeys = @(
    'ContentDeliveryAllowed', 'FeatureManagementEnabled', 'OemPreInstalledAppsEnabled',
    'PreInstalledAppsEnabled', 'PreInstalledAppsEverEnabled', 'SilentInstalledAppsEnabled',
    'SubscribedContent-338388Enabled', 'SubscribedContent-338389Enabled',
    'SubscribedContent-338393Enabled', 'SubscribedContent-353694Enabled',
    'SubscribedContent-353696Enabled', 'SystemPaneSuggestionsEnabled'
);
for ($i = 0; $i -lt $cdmKeys.Count; $i++) {
    Set-RegistryValueSafe -Path $cdmPath -Name $cdmKeys[$i] -Value 0 -Type 'DWord' | Out-Null;
}
Set-RegistryValueSafe -Path 'HKCU:\Software\Policies\Microsoft\Windows\Explorer' -Name 'DisableSearchBoxSuggestions' -Value 1 -Type 'DWord' | Out-Null;
Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Sugestoes, Anuncios e Busca Web Bing no Menu Iniciar' -Status 'Desativados';

if ($isAdmin) {
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh' -Name 'AllowNewsAndInterests' -Value 0 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection' -Name 'AllowTelemetry' -Value 0 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AdvertisingInfo' -Name 'DisabledByGroupPolicy' -Value 1 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Edge' -Name 'StartupBoostEnabled' -Value 0 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Edge' -Name 'BackgroundModeEnabled' -Value 0 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DeliveryOptimization' -Name 'DODownloadMode' -Value 1 -Type 'DWord' | Out-Null;
    Add-RelatorioItem -Categoria 'Recursos & RAM' -Modificacao 'Telemetria, Edge Background e Update P2P restrito a LAN' -Status 'Aplicado';

    Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control' -Name 'SvcHostSplitThresholdInKB' -Value $ramTotalKB -Type 'DWord' | Out-Null;
    try { Enable-MMAgent -MemoryCompression -ErrorAction SilentlyContinue } catch {}
    Add-RelatorioItem -Categoria 'Memoria RAM' -Modificacao "Consolidacao svchost ($ramTotalGB GB) + Compressao RAM" -Status 'Aplicado';

    $servicosAjustadosLista = @();
    for ($i = 0; $i -lt $servicosAlvo.Count; $i++) {
        $svcName = $servicosAlvo[$i];
        try {
            $svcObj = Get-Service -Name $svcName -ErrorAction SilentlyContinue;
            if ($svcObj) {
                if ($svcObj.Status -eq 'Running') {
                    Stop-Service -Name $svcObj.Name -Force -ErrorAction SilentlyContinue;
                }
                Set-Service -Name $svcObj.Name -StartupType Manual -ErrorAction SilentlyContinue;
                $servicosAjustadosLista += $svcObj.Name;
            }
        } catch {}
    }
    if ($servicosAjustadosLista.Count -gt 0) {
        $perfilSvc = if ($isHddMecanico -or $poucaRam) { 'Perfil HDD/RAM Baixa' } else { 'Perfil Padrao' };
        Add-RelatorioItem -Categoria 'Servicos' -Modificacao "Servicos em Manual ($perfilSvc): $($servicosAjustadosLista -join ', ')" -Status "$($servicosAjustadosLista.Count) ajustados";
    }
}

# ------------------------------------------------------------
# ETAPA 5: RESPONSIVIDADE VISUAL E AGILIDADE DE INTERFACE
# ------------------------------------------------------------
Write-Host '[5/8] Acelerando resposta visual, menus e encerramento de tarefas...' -ForegroundColor Green;

Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'MenuShowDelay' -Value '0' -Type 'String' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'AutoEndTasks' -Value '1' -Type 'String' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'WaitToKillAppTimeout' -Value '2000' -Type 'String' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop' -Name 'HungAppTimeout' -Value '1000' -Type 'String' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Control Panel\Desktop\WindowMetrics' -Name 'MinAnimate' -Value '0' -Type 'String' | Out-Null;
Set-RegistryValueSafe -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name 'EnableTransparency' -Value 0 -Type 'DWord' | Out-Null;

if ($isAdmin) {
    Set-RegistryValueSafe -Path 'HKLM:\SYSTEM\CurrentControlSet\Control' -Name 'WaitToKillServiceTimeout' -Value '2000' -Type 'String' | Out-Null;
}
Add-RelatorioItem -Categoria 'Interface (UI)' -Modificacao 'MenuShowDelay=0, Animacoes/Transparencias Off, AutoEndTasks=1' -Status 'Aplicado';

# ------------------------------------------------------------
# ETAPA 6: LIMPEZA PROFUNDA DE TEMPORARIOS, UPDATE E CACHES
# ------------------------------------------------------------
Write-Host '[6/8] Executando limpeza profunda (Temporarios, Windows Update e Caches)...' -ForegroundColor Green;

$liberadoTemp = [long]0;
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
);
for ($i = 0; $i -lt $pastasTemp.Count; $i++) {
    $pt = $pastasTemp[$i];
    $liberadoTemp += Clear-FolderSafe -Caminho $pt.Path -Descricao $pt.Desc;
}
$totalEspacoLiberado += $liberadoTemp;
Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Pastas Temporarias, Dumps e Instaladores Antigos' -Status (Format-ByteSize $liberadoTemp);

$liberadoApps = [long]0;
$cachesApps = @(
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data\Default\Cache'); Desc = 'Cache Google Chrome' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data\Default\Code Cache'); Desc = 'Code Cache Chrome' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data\Default\Cache'); Desc = 'Cache Microsoft Edge' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data\Default\Code Cache'); Desc = 'Code Cache Edge' },
    @{ Path = (Join-Path $env:APPDATA 'Microsoft\Teams\Cache'); Desc = 'Cache Microsoft Teams Classic' },
    @{ Path = (Join-Path $env:APPDATA 'Microsoft\Teams\Code Cache'); Desc = 'Code Cache Teams Classic' },
    @{ Path = (Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\EBWebView\Default\Cache'); Desc = 'Cache Novo Teams' }
);
for ($i = 0; $i -lt $cachesApps.Count; $i++) {
    $ca = $cachesApps[$i];
    $liberadoApps += Clear-FolderSafe -Caminho $ca.Path -Descricao $ca.Desc;
}
$totalEspacoLiberado += $liberadoApps;
Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Caches de Navegadores (Chrome/Edge) e Microsoft Teams' -Status (Format-ByteSize $liberadoApps);

try {
    Clear-RecycleBin -Force -ErrorAction Stop;
    Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Lixeira do Sistema' -Status 'Esvaziada';
} catch {}

if ($isAdmin) {
    $wuDownload = Join-Path $env:WINDIR 'SoftwareDistribution\Download';
    if (Test-Path -LiteralPath $wuDownload) {
        try {
            Stop-Service -Name wuauserv -Force -ErrorAction SilentlyContinue;
            Stop-Service -Name bits -Force -ErrorAction SilentlyContinue;
            $liberadoWu = Clear-FolderSafe -Caminho $wuDownload -Descricao 'Cache Windows Update';
            Start-Service -Name bits -ErrorAction SilentlyContinue;
            Start-Service -Name wuauserv -ErrorAction SilentlyContinue;
            $totalEspacoLiberado += $liberadoWu;
            Add-RelatorioItem -Categoria 'Limpeza Disco' -Modificacao 'Cache de Downloads do Windows Update' -Status (Format-ByteSize $liberadoWu);
        } catch {}
    }
}

# ------------------------------------------------------------
# ETAPA 7: OTIMIZACAO DE DISCO (SSD TRIM / HDD) E SISTEMA DE ARQUIVOS
# ------------------------------------------------------------
Write-Host '[7/8] Otimizando sistema de arquivos NTFS e unidade de armazenamento...' -ForegroundColor Green;

if ($isAdmin) {
    try {
        & fsutil.exe behavior set disablelastaccess 1 2>$null | Out-Null;
        & fsutil.exe behavior set disable8dot3 1 2>$null | Out-Null;
        Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao 'NTFS (DisableLastAccess=1 e Disable8dot3=1)' -Status 'Aplicado';
    } catch {}

    try {
        $sysDriveLetter = ($env:SystemDrive -replace ':', '');
        if ($isHddMecanico) {
            Optimize-Volume -DriveLetter $sysDriveLetter -Defrag -ErrorAction SilentlyContinue;
            Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao "Desfragmentacao na unidade $env:SystemDrive (HDD)" -Status 'Concluido';
        } else {
            Optimize-Volume -DriveLetter $sysDriveLetter -ReTrim -ErrorAction SilentlyContinue;
            Add-RelatorioItem -Categoria 'Armazenamento' -Modificacao "Otimizacao TRIM na unidade $env:SystemDrive ($tipoDiscoPrincipal)" -Status 'Concluido';
        }
    } catch {}
}

# ------------------------------------------------------------
# ETAPA 8: REPARO COMPLETO DE REDE (DNS CLOUDFLARE, TCP/IP, WI-FI & NTP.BR)
# ------------------------------------------------------------
Write-Host '[8/8] Executando reparo de rede, aplicando DNS Cloudflare (1.1.1.1) e sincronizando NTP.br...' -ForegroundColor Green;

try {
    Clear-DnsClientCache -ErrorAction SilentlyContinue;
    & ipconfig.exe /flushdns 2>$null | Out-Null;
    & arp.exe -d * 2>$null | Out-Null;
    Add-RelatorioItem -Categoria 'Rede & Wi-Fi' -Modificacao 'Limpeza de Cache DNS e Tabela ARP' -Status 'Limpo';
} catch {}

if ($isAdmin) {
    $adaptadoresFisicos = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object {
        $_.Status -eq 'Up' -and
        $_.Name -notmatch 'VPN|WireGuard|OpenVPN|TAP|TUN|Wintun|Forti|AnyConnect|GlobalProtect|Tailscale|ZeroTier|Hamachi|Radmin|vEthernet|Bluetooth' -and
        $_.InterfaceDescription -notmatch 'VPN|WireGuard|OpenVPN|TAP-Windows|Wintun|Fortinet|Cisco|Virtual|Miniport'
    });

    $nomesDnsAplicados = @();
    $eeeDesativadosCount = 0;

    for ($i = 0; $i -lt $adaptadoresFisicos.Count; $i++) {
        $ad = $adaptadoresFisicos[$i];
        try {
            Set-DnsClientServerAddress -InterfaceIndex $ad.ifIndex -ServerAddresses @('1.1.1.1', '1.0.0.1') -ErrorAction Stop;
            $nomesDnsAplicados += $ad.Name;
            Write-Log "DNS Cloudflare aplicado em: $($ad.Name)";
        } catch {
            Write-Log "Falha ao definir DNS em $($ad.Name): $($_.Exception.Message)";
        }

        try {
            $eeeProps = @(Get-NetAdapterAdvancedProperty -Name $ad.Name -ErrorAction SilentlyContinue |
                Where-Object { $_.RegistryKeyword -match 'EEE|GreenEthernet|PowerSavingMode' });
            for ($j = 0; $j -lt $eeeProps.Count; $j++) {
                $prop = $eeeProps[$j];
                Set-NetAdapterAdvancedProperty -Name $ad.Name -RegistryKeyword $prop.RegistryKeyword -RegistryValue 0 -ErrorAction SilentlyContinue;
                $eeeDesativadosCount++;
            }
        } catch {}
    }

    if ($nomesDnsAplicados.Count -gt 0) {
        Add-RelatorioItem -Categoria 'Rede & Wi-Fi' -Modificacao "DNS Cloudflare (1.1.1.1 / 1.0.0.1) em: $($nomesDnsAplicados -join ', ')" -Status 'Aplicado';
    }
    if ($eeeDesativadosCount -gt 0) {
        Add-RelatorioItem -Categoria 'Rede & Wi-Fi' -Modificacao 'Modo Economia de Energia da Placa de Rede (Green Ethernet)' -Status 'Desativado';
    }

    try {
        & netsh.exe int tcp set global autotuninglevel=normal 2>$null | Out-Null;
        & netsh.exe winsock reset 2>$null | Out-Null;
        & netsh.exe int ip reset 2>$null | Out-Null;
        Add-RelatorioItem -Categoria 'Rede & Wi-Fi' -Modificacao 'TCP Auto-Tuning Normal + Reset Pilha Winsock e TCP/IP' -Status 'Redefinido';
    } catch {}

    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile' -Name 'NetworkThrottlingIndex' -Value 4294967295 -Type 'DWord' | Out-Null;
    Set-RegistryValueSafe -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile' -Name 'SystemResponsiveness' -Value 10 -Type 'DWord' | Out-Null;
    Add-RelatorioItem -Categoria 'Rede & Wi-Fi' -Modificacao 'NetworkThrottlingIndex Desativado (Fluxo livre de pacotes)' -Status 'Aplicado';

    try {
        $servidoresNtp = 'a.st1.ntp.br c.st1.ntp.br d.st1.ntp.br e.st1.ntp.br';
        & w32tm.exe /config "/manualpeerlist:$servidoresNtp" /syncfromflags:manual /update 2>$null | Out-Null;
        Set-Service -Name W32Time -StartupType Automatic -ErrorAction SilentlyContinue;
        Start-Service -Name W32Time -ErrorAction SilentlyContinue;
        & w32tm.exe /resync /force 2>$null | Out-Null;
        Add-RelatorioItem -Categoria 'Rede & Horario' -Modificacao 'Sincronizacao de Horario Oficial (NTP.br)' -Status 'Sincronizado';
    } catch {}
}

# ------------------------------------------------------------
# GERACAO DO RELATORIO VISUAL EM HTML (COM LOGOMARCA LR TECNOLOGIA)
# ------------------------------------------------------------
$fim = Get-Date;
$duracao = [math]::Round(($fim - $inicio).TotalSeconds, 1);
$dataRelatorioFmt = Get-Date -Format 'dd/MM/yyyy HH:mm:ss';
$arquivoHtml = Join-Path $PastaRelatorios "Robo-LR-Manutencao-$env:COMPUTERNAME-$(Get-Date -Format 'yyyyMMdd-HHmmss').html";
$logoSrc = Get-LogoDataUri -Url $LogoUrlGitHub;

$criticosCount = @($diagnosticoItens | Where-Object { $_.Severidade -eq 'CRITICO' }).Count;
$atencaoCount  = @($diagnosticoItens | Where-Object { $_.Severidade -eq 'ATENCAO' }).Count;

$linhasDiagHtml = for ($i = 0; $i -lt $diagnosticoItens.Count; $i++) {
    $d = $diagnosticoItens[$i];
    $badgeClass = switch ($d.Severidade) {
        'CRITICO' { 'badge-crit' }
        'ATENCAO' { 'badge-warn' }
        default   { 'badge-ok' }
    };
    "<tr><td><span class='badge $badgeClass'>$(Get-HtmlEncoded $d.Severidade)</span></td><td><strong>$(Get-HtmlEncoded $d.Item)</strong></td><td>$(Get-HtmlEncoded $d.Detalhes)</td></tr>";
}

$linhasModHtml = for ($i = 0; $i -lt $relatorioModificacoes.Count; $i++) {
    $reg = $relatorioModificacoes[$i];
    "<tr><td><span class='cat-pill'>$(Get-HtmlEncoded $reg.Categoria)</span></td><td>$(Get-HtmlEncoded $reg.Modificacao)</td><td><strong class='status-ok'>$(Get-HtmlEncoded $reg.Status)</strong></td></tr>";
}

$alertaHardwareHtml = '';
if ($isHddMecanico -or $ramTotalGB -le 4.2) {
    $alertaHardwareHtml = @"
    <div class='alert-hardware'>
        <strong>&#9888; RECOMENDA&Ccedil;&Atilde;O T&Eacute;CNICA DE HARDWARE:</strong>
        Foi identificado um gargalo f&iacute;sico neste equipamento (<strong>$(Get-HtmlEncoded $tipoDiscoPrincipal)</strong> / <strong>$ramTotalGB GB RAM</strong>).
        Mesmo com todas as otimiza&ccedil;&otilde;es de software aplicadas, recomenda-se o upgrade f&iacute;sico (SSD e/ou expans&atilde;o de mem&oacute;ria RAM) para desempenho definitivo.
    </div>
"@
}

$htmlContent = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Laudo de Manuten&ccedil;&atilde;o - $(Get-HtmlEncoded $env:COMPUTERNAME)</title>
<style>
    :root {
        --primary: #0f2942;
        --accent: #0284c7;
        --bg: #f1f5f9;
        --card: #ffffff;
        --text: #1e293b;
        --muted: #64748b;
        --border: #e2e8f0;
        --ok-bg: #dcfce7; --ok-txt: #166534;
        --warn-bg: #fef3c7; --warn-txt: #92400e;
        --crit-bg: #fee2e2; --crit-txt: #991b1b;
    }
    * { box-sizing: border-box; font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; }
    body { background: var(--bg); color: var(--text); margin: 0; padding: 24px; }
    .container { max-width: 1050px; margin: 0 auto; }
    .header {
        background: linear-gradient(135deg, var(--primary) 0%, #1e40af 100%);
        color: #fff; padding: 22px 28px; border-radius: 12px;
        display: flex; justify-content: space-between; align-items: center; gap: 20px;
        box-shadow: 0 4px 14px rgba(15, 41, 66, 0.15);
    }
    .header-brand { display: flex; align-items: center; gap: 18px; }
    .logo-box {
        background: #ffffff; padding: 8px 12px; border-radius: 10px;
        display: flex; align-items: center; justify-content: center;
        box-shadow: 0 2px 6px rgba(0,0,0,0.12);
    }
    .logo-box img { max-height: 48px; max-width: 160px; width: auto; height: auto; display: block; object-fit: contain; }
    .header h1 { margin: 0 0 5px 0; font-size: 20px; letter-spacing: 0.3px; }
    .header p { margin: 0; font-size: 13px; color: #cbd5e1; }
    .btn-print {
        background: rgba(255,255,255,0.15); color: #fff; border: 1px solid rgba(255,255,255,0.3);
        padding: 9px 16px; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px;
        white-space: nowrap;
    }
    .btn-print:hover { background: rgba(255,255,255,0.25); }
    .kpi-grid {
        display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
        gap: 16px; margin: 20px 0;
    }
    .kpi-card {
        background: var(--card); padding: 18px 20px; border-radius: 10px;
        border: 1px solid var(--border); box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    }
    .kpi-label { font-size: 12px; text-transform: uppercase; color: var(--muted); font-weight: 600; }
    .kpi-value { font-size: 22px; font-weight: 700; color: var(--primary); margin-top: 6px; }
    .kpi-sub { font-size: 12px; color: var(--muted); margin-top: 4px; }
    .section {
        background: var(--card); border-radius: 10px; padding: 22px 24px;
        border: 1px solid var(--border); margin-bottom: 20px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    }
    .section h2 {
        margin: 0 0 14px 0; font-size: 16px; color: var(--primary);
        border-bottom: 2px solid var(--bg); padding-bottom: 10px;
    }
    table { width: 100%; border-collapse: collapse; font-size: 13.5px; }
    th { text-align: left; padding: 10px 12px; background: #f8fafc; color: var(--muted); font-weight: 600; border-bottom: 1px solid var(--border); }
    td { padding: 10px 12px; border-bottom: 1px solid var(--border); vertical-align: middle; }
    tr:last-child td { border-bottom: none; }
    .badge { padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; display: inline-block; }
    .badge-ok { background: var(--ok-bg); color: var(--ok-txt); }
    .badge-warn { background: var(--warn-bg); color: var(--warn-txt); }
    .badge-crit { background: var(--crit-bg); color: var(--crit-txt); }
    .cat-pill { background: #e0f2fe; color: #0369a1; padding: 3px 8px; border-radius: 6px; font-size: 12px; font-weight: 600; }
    .status-ok { color: #15803d; }
    .proc-box {
        background: #f8fafc; border: 1px solid var(--border); border-radius: 8px;
        padding: 12px 16px; margin-top: 14px; font-size: 13px; line-height: 1.6;
    }
    .alert-hardware {
        background: var(--crit-bg); border-left: 5px solid #dc2626; color: var(--crit-txt);
        padding: 16px 20px; border-radius: 8px; margin-bottom: 20px; font-size: 14px; line-height: 1.5;
    }
    .footer { text-align: center; font-size: 12px; color: var(--muted); margin-top: 24px; }
    @media print {
        body { background: #fff; padding: 0; }
        .btn-print { display: none; }
        .section, .kpi-card { box-shadow: none; }
    }
</style>
</head>
<body>
<div class="container">
    <div class="header">
        <div class="header-brand">
            <div class="logo-box">
                <img src="$logoSrc" alt="LR Tecnologia" onerror="this.parentElement.style.display='none'">
            </div>
            <div>
                <h1>ROB&Ocirc; LR TECNOLOGIA &bull; LAUDO DE MANUTEN&Ccedil;&Atilde;O</h1>
                <p>Equipamento: <strong>$(Get-HtmlEncoded $env:COMPUTERNAME)</strong> &bull; Usu&aacute;rio: <strong>$(Get-HtmlEncoded $env:USERNAME)</strong> &bull; Data: $dataRelatorioFmt</p>
            </div>
        </div>
        <button class="btn-print" onclick="window.print()">Imprimir / Salvar PDF</button>
    </div>

    <div class="kpi-grid">
        <div class="kpi-card">
            <div class="kpi-label">Espa&ccedil;o Recuperado</div>
            <div class="kpi-value">$(Format-ByteSize $totalEspacoLiberado)</div>
            <div class="kpi-sub">Tempor&aacute;rios, Update &amp; Caches</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Perfil de Hardware</div>
            <div class="kpi-value">$tipoEquipamento</div>
            <div class="kpi-sub">$(Get-HtmlEncoded $tipoDiscoPrincipal) &bull; $ramTotalGB GB RAM</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Diagn&oacute;stico Inicial</div>
            <div class="kpi-value">$criticosCount Cr&iacute;tico(s) / $atencaoCount Aten&ccedil;&atilde;o</div>
            <div class="kpi-sub">Uptime registrado: ${uptimeDias} dia(s)</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-label">Otimiza&ccedil;&otilde;es Aplicadas</div>
            <div class="kpi-value">$($relatorioModificacoes.Count) A&ccedil;&otilde;es</div>
            <div class="kpi-sub">Conclu&iacute;do em ${duracao}s</div>
        </div>
    </div>

    $alertaHardwareHtml

    <div class="section">
        <h2>1. Diagn&oacute;stico Prim&aacute;rio de Performance (Antes da Manuten&ccedil;&atilde;o)</h2>
        <table>
            <thead>
                <tr><th style="width:110px;">Status</th><th style="width:260px;">Componente / Indicador</th><th>An&aacute;lise T&eacute;cnica</th></tr>
            </thead>
            <tbody>
                $($linhasDiagHtml -join "`n")
            </tbody>
        </table>
        <div class="proc-box">
            <strong>Maiores consumidores de Mem&oacute;ria RAM:</strong> $(Get-HtmlEncoded $topRamTexto)<br>
            <strong>Processos com maior tempo de CPU:</strong> $(Get-HtmlEncoded $topCpuTexto)<br>
            <strong>Status Wi-Fi / Conectividade:</strong> $(Get-HtmlEncoded $wifiDiagInfo)
        </div>
    </div>

    <div class="section">
        <h2>2. Modifica&ccedil;&otilde;es e Otimiza&ccedil;&otilde;es Executadas</h2>
        <table>
            <thead>
                <tr><th style="width:160px;">Categoria</th><th>A&ccedil;&atilde;o Executada</th><th style="width:190px;">Resultado</th></tr>
            </thead>
            <tbody>
                $($linhasModHtml -join "`n")
            </tbody>
        </table>
    </div>

    <div class="footer">
        Rob&ocirc; LR Tecnologia v$Versao &bull; Diagn&oacute;stico &amp; Manuten&ccedil;&atilde;o Inteligente<br>
        Log t&eacute;cnico: $(Get-HtmlEncoded $ArquivoLog) &bull; Revers&atilde;o: $(Get-HtmlEncoded $ScriptReversao)
    </div>
</div>
</body>
</html>
"@

try {
    Set-Content -LiteralPath $arquivoHtml -Value $htmlContent -Encoding UTF8 -ErrorAction Stop;
    Write-Log "Relatorio HTML gerado: $arquivoHtml";
} catch {
    Write-Log "Falha ao salvar relatorio HTML: $($_.Exception.Message)";
}

# ------------------------------------------------------------
# RELATORIO FINAL NO CONSOLE
# ------------------------------------------------------------
Write-Host '';
Write-Host '================================================================================' -ForegroundColor Green;
Write-Host "          RELATORIO DE MODIFICACOES - ROBO LR TECNOLOGIA v$Versao" -ForegroundColor Green;
Write-Host '================================================================================' -ForegroundColor Green;
Write-Host "Equipamento: $env:COMPUTERNAME | Hardware: $tipoEquipamento / $tipoDiscoPrincipal / $ramTotalGB GB RAM | Tempo: ${duracao}s" -ForegroundColor White;
Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray;

for ($i = 0; $i -lt $relatorioModificacoes.Count; $i++) {
    $reg = $relatorioModificacoes[$i];
    $catPad = $reg.Categoria.PadRight(15);
    $modPad = $reg.Modificacao;
    if ($modPad.Length -gt 46) { $modPad = $modPad.Substring(0, 43) + '...'; }
    $modPad = $modPad.PadRight(47);
    Write-Host (" [{0}] {1} -> {2}" -f $catPad, $modPad, $reg.Status) -ForegroundColor White;
}

Write-Host '--------------------------------------------------------------------------------' -ForegroundColor DarkGray;
Write-Host " ESPACO TOTAL RECUPERADO : $(Format-ByteSize $totalEspacoLiberado)" -ForegroundColor Cyan;
Write-Host " RELATORIO VISUAL HTML   : $arquivoHtml" -ForegroundColor Cyan;
Write-Host " LOG COMPLETO            : $ArquivoLog" -ForegroundColor Gray;
Write-Host " SCRIPT DE REVERSAO      : $ScriptReversao" -ForegroundColor Gray;
Write-Host '================================================================================' -ForegroundColor Green;

if ($isHddMecanico -or $ramTotalGB -le 4.2) {
    Write-Host 'ALERTA DE HARDWARE: Gargalo fisico detectado no diagnostico (HDD Mecanico ou RAM <= 4GB).' -ForegroundColor Red;
    Write-Host 'Recomende ao cliente o upgrade fisico para ganho definitivo de velocidade.' -ForegroundColor Red;
}
Write-Host 'Recomendacao: Reinicie o computador para consolidar UAC, Winsock/TCP, DNS e servicos.' -ForegroundColor Yellow;

Write-Log "Manutencao v$Versao concluida em ${duracao}s. Espaco total recuperado: $(Format-ByteSize $totalEspacoLiberado).";

if (-not $NaoAbrirRelatorio -and (Test-Path -LiteralPath $arquivoHtml)) {
    try { Start-Process -FilePath $arquivoHtml; } catch {}
}

if (-not $SemPausaFinal) {
    Write-Host '';
    Write-Host 'Pressione qualquer tecla para encerrar...' -ForegroundColor DarkGray;
    try { [void][Console]::ReadKey($true); } catch {}
}

# FIM DO SCRIPT ROBO LR TECNOLOGIA v4.2.2
