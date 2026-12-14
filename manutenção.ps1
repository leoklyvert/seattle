# ============================================================
# ROBO LR TECNOLOGIA
# Modulo: Diagnostico Primario & Manutencao Inteligente (Autonomo)
# Versao 4.2.1
#
# Fluxo em 3 Fases (Zero-Interacao):
# - FASE 1 (Diagnostico): Analisa HDD vs SSD, espaco livre, RAM instalada/uso,
#   carga de CPU, uptime, Top processos, Wi-Fi (banda/sinal) e volume de lixo.
# - FASE 2 (Manutencao): Aplica backup/rollback, desativa UAC, remove OneDrive
#   e bloatwares, destrava CPU/RAM, ajusta servicos conforme o hardware,
#   limpa caches, otimiza disco e executa reparo completo de rede/DNS/Wi-Fi.
# - FASE 3 (Relatorio): Exibe resumo no console e gera Laudo Visual HTML
#   com a logomarca oficial da LR Tecnologia.
#
# Uso opcional para desfazer tudo: .\manutenção.ps1 -Reverter
# ============================================================

[CmdletBinding()]
param(
    [switch]$Reverter,
    [switch]$SemPausaFinal,
    [switch]$NaoAbrirRelatorio
)

$ErrorActionPreference = 'Continue';
$ProgressPreference = 'SilentlyContinue';$Versao = '4.2.1';
$LogoUrlGitHub = 'https://raw.githubusercontent.com/leoklyvert/seattle/main/Logomarca/Nova%20Logomarca.png';

$PastaBase       = Join-Path$env:ProgramData 'LR Tecnologia\Robo\Manutencao';
$PastaLogs       = Join-Path$PastaBase 'Logs';
$PastaBackups    = Join-Path$PastaBase 'Backups';
$PastaRelatorios = Join-Path$PastaBase 'Relatorios';

$pastasCriar = @($PastaBase,$PastaLogs, $PastaBackups,$PastaRelatorios);
for ($idx = 0; $idx -lt$pastasCriar.Count; $idx++) {$Pasta = $pastasCriar[$idx];
    try {
        if (-not (Test-Path -LiteralPath $Pasta)) {
            New-Item -Path $Pasta -ItemType Directory -Force | Out-Null;
        }
    } catch {}
}

$ArquivoLog     = Join-Path$PastaLogs 'Robo-LR-Manutencao.log';
$ArquivoEstado  = Join-Path$PastaBackups 'Estado-Original.json';
$ScriptReversao = Join-Path$PastaBackups 'Reverter-Manutencao.ps1';

# ============================================================
# FUNCOES AUXILIARES
# ============================================================

function Write-Log {
    param([string]$Mensagem)
    try {
        $linha = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -$Mensagem";
        Add-Content -LiteralPath $ArquivoLog -Encoding UTF8 -Value$linha;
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
        if ($bytes -and$bytes.Length -gt 0) {
            $b64 = [Convert]::ToBase64String($bytes);
            return "data:image/png;base64,$b64";
        }
    } catch {}
    return $Url;
}

function Get-FolderSize {
    param([string]$Caminho)
    if ([string]::IsNullOrWhiteSpace($Caminho) -or -not (Test-Path -LiteralPath$Caminho -PathType Container)) {
        return [long]0;
    }
    try {
        $s = (Get-ChildItem -LiteralPath$Caminho -Force -File -Recurse -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum;
        if ($null -eq$s) { return [long]0 }
        return [long]$s;
    } catch { return [long]0 }
}

function Clear-FolderSafe {
    param([string]$Caminho, [string]$Descricao)
    if ([string]::IsNullOrWhiteSpace($Caminho) -or -not (Test-Path -LiteralPath$Caminho -PathType Container)) {
        return [long]0;
    }
    $antes = Get-FolderSize -Caminho$Caminho;
    $itens = @(Get-ChildItem -LiteralPath$Caminho -Force -ErrorAction SilentlyContinue);
    for ($i = 0; $i -lt $itens.Count; $i++) {
        try {
            Remove-Item -LiteralPath $itens[$i].FullName -Force -Recurse -ErrorAction Stop;
        } catch {}
    }
    $depois   = Get-FolderSize -Caminho$Caminho;
    $liberado = [Math]::Max([long]0, ($antes -$depois));
    if ($liberado -gt 0) {
        Write-Log "Limpeza [$Descricao]: $(Format-ByteSize$liberado) liberados.";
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
        New-ItemProperty -Path $Path -Name$Name -Value $Value -PropertyType$Type -Force -ErrorAction Stop | Out-Null;
        Write-Log "Registro ajustado: $Path ->$Name = $Value ($Type)";
        return $true;
    } catch {
        Write-Log "Falha registro $Path ->$Name : $($_.Exception.Message)";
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
    param([string]$Severidade, [string]$Item, [string]$Detalhes)$diagnosticoItens.Add([PSCustomObject]@{
        Severidade = $Severidade;
        Item       = $Item;
        Detalhes   = $Detalhes
    });
}

# 1.1 Tipo de Equipamento (Notebook vs Desktop)
$temBateria =$false;
try {
    $bat = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue);
    if ($bat.Count -gt 0) { $temBateria =$true; }
} catch {}
$tipoEquipamento = if ($temBateria) { 'Notebook' } else { 'Desktop' };

# 1.2 Armazenamento Principal (HDD Mecanico vs SSD/NVMe e Espaco Livre)
$tipoDiscoPrincipal = 'Desconhecido';
$isHddMecanico =$false;
$espacoLivrePct = 100;
$espacoLivreGB = 0;
$espacoTotalGB = 0;

try {
    $sysDriveLetter = ($env:SystemDrive -replace ':', '');
    $vol = Get-Volume -DriveLetter$sysDriveLetter -ErrorAction SilentlyContinue;
    if ($vol -and $vol.Size -gt 0) {$espacoLivreGB = [math]::Round($vol.SizeRemaining / 1GB, 1);$espacoTotalGB = [math]::Round($vol.Size / 1GB, 1);$espacoLivrePct = [math]::Round(($vol.SizeRemaining / $vol.Size) * 100, 1);
    }
    $part = Get-Partition -DriveLetter$sysDriveLetter -ErrorAction SilentlyContinue;
    $disk = if ($part) { Get-PhysicalDisk -DeviceNumber $part.DiskNumber -ErrorAction SilentlyContinue } else {$null };
    if ($disk) {
        if ($disk.BusType -eq 'NVMe') {$tipoDiscoPrincipal = 'SSD NVMe'; }
        elseif ($disk.MediaType -eq 'SSD') {$tipoDiscoPrincipal = 'SSD'; }
        elseif ($disk.MediaType -eq 'HDD') {$tipoDiscoPrincipal = 'HDD Mecanico';
            $isHddMecanico =$true;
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
    Add-DiagItem -Severidade 'CRITICO' -Item 'Espaco em Disco Critico' -Detalhes "Apenas $espacoLivreGB GB livres ($espacoLivrePct\% de$espacoTotalGB GB). Risco de travamento.";
} elseif ($espacoLivrePct -lt 20) {
    Add-DiagItem -Severidade 'ATENCAO' -Item 'Espaco em Disco Baixo' -Detalhes "$espacoLivreGB GB livres ($espacoLivrePct\% de$espacoTotalGB GB).";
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
$ramTotalGB = [math]::Round($ramTotalKB / 1MB, 1);$ramUsadaGB = [math]::Round(($ramTotalKB -$ramLivreKB) / 1MB, 1);
$ramUsoPct  = [math]::Round((($ramTotalKB - $ramLivreKB) /$ramTotalKB) * 100, 0);
$poucaRam   = ($ramTotalGB -le 8.2);

if ($ramTotalGB -le 4.2) {
    Add-DiagItem -Severidade 'CRITICO' -Item "Pouca RAM Instalada ($ramTotalGB GB)" -Detalhes 'Capacidade insuficiente para Windows 10/11 moderno. Recomendar upgrade.';
} elseif ($poucaRam) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "RAM Limitrofe ($ramTotalGB GB)" -Detalhes '8 GB exige otimizacao agressiva de processos em segundo plano.';
} else {
    Add-DiagItem -Severidade 'OK' -Item "RAM Instalada ($ramTotalGB GB)" -Detalhes 'Capacidade fisica adequada.';
}

if ($ramUsoPct -ge 85) {
    Add-DiagItem -Severidade 'CRITICO' -Item "Consumo Alto de RAM ($ramUsoPct%)" -Detalhes "$ramUsadaGB GB de$ramTotalGB GB em uso no momento.";
} elseif ($ramUsoPct -ge 70) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "Consumo Elevado de RAM ($ramUsoPct%)" -Detalhes "$ramUsadaGB GB de$ramTotalGB GB em uso no momento.";
} else {
    Add-DiagItem -Severidade 'OK' -Item "Consumo de RAM ($ramUsoPct%)" -Detalhes "$ramUsadaGB GB de$ramTotalGB GB em uso.";
}

# 1.4 Carga de CPU e Uptime (Tempo sem reiniciar)
$cpuCargaPct = 0;
$uptimeDias = 0;
try {
    $cpuSamples = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction SilentlyContinue | Select-Object -ExpandProperty LoadPercentage);
    if ($cpuSamples.Count -gt 0) {
        $cpuCargaPct = [math]::Round(($cpuSamples | Measure-Object -Average).Average, 0);
    }
    if ($osInfo -and$osInfo.LastBootUpTime) {
        $uptimeDias = [math]::Round(((Get-Date) -$osInfo.LastBootUpTime).TotalDays, 1);
    }
} catch {}

if ($cpuCargaPct -ge 80) {
    Add-DiagItem -Severidade 'CRITICO' -Item "Processamento Elevado ($cpuCargaPct%)" -Detalhes 'CPU sobrecarregada no momento da analise.';
} elseif ($cpuCargaPct -ge 50) {
    Add-DiagItem -Severidade 'ATENCAO' -Item "Processamento Moderado/Alto ($cpuCargaPct%)" -Detalhes 'Carga acima do normal em repouso.';
} else {
    Add-DiagItem -Severidade 'OK'
