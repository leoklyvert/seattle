# ============================================================
# ROBO LR TECNOLOGIA
# Modulo: Diagnostico de Bancada, SMART & Auditoria de Ativos
# Versao 2.3.1 (Compatibilidade Total: Home, Pro, LTSC e Server)
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$SemPausaFinal,
    [switch]$NaoAbrirRelatorio
)

$ErrorActionPreference = 'Continue';
$ProgressPreference = 'SilentlyContinue';$Versao = '2.3.1';
$LogoUrlFallback = 'https://raw.githubusercontent.com/leoklyvert/seattle/main/Logomarca/Nova%20Logomarca.png';

$PastaBase = Join-Path $env:ProgramData 'LR Tecnologia\Robo\Inventario';$PastaRelatorios = if (-not [string]::IsNullOrWhiteSpace($OutputDirectory)) {$OutputDirectory
} else {
    Join-Path $PastaBase 'Relatorios'
};

foreach ($p in @($PastaBase,$PastaRelatorios)) {
    if (-not (Test-Path -LiteralPath $p)) { New-Item -Path$p -ItemType Directory -Force | Out-Null; }
}

# Importa biblioteca visual Robo-UI.ps1 se existir na mesma pasta
$UiLibPath = Join-Path$PSScriptRoot 'Robo-UI.ps1';
if (Test-Path -LiteralPath $UiLibPath) { .$UiLibPath; }

function Get-HtmlEnc {
    param([string]$T)
    if ([string]::IsNullOrEmpty($T)) { return '' }
    return [System.Net.WebUtility]::HtmlEncode($T);
}

function Get-LogoUri {
    if (Get-Command Get-RoboLogoDataUri -ErrorAction SilentlyContinue) {
        return Get-RoboLogoDataUri;
    }
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;
        $resp = Invoke-WebRequest -Uri$LogoUrlFallback -UseBasicParsing -TimeoutSec 5 -ErrorAction Stop;
        if ($resp.Content -and$resp.Content.Length -gt 0) {
            return "data:image/png;base64,$([Convert]::ToBase64String($resp.Content))";
        }
    } catch {}
    return $LogoUrlFallback;
}

# Verifica privilegio de Administrador
$ehAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator);

Clear-Host;
Write-Host '';
Write-Host '================================================================================' -ForegroundColor Cyan;
Write-Host "      ROBO LR TECNOLOGIA - DIAGNOSTICO DE BANCADA & AUDITORIA v$Versao" -ForegroundColor Cyan;
Write-Host '================================================================================' -ForegroundColor Cyan;
if (-not $ehAdmin) {
    Write-Host '[AVISO] Executando sem privilegios de Administrador. Alguns dados SMART podem ficar limitados.' -ForegroundColor DarkYellow;
}
Write-Host '[1/6] Analisando hardware, chassi (Notebook/Desktop) e sensores...' -ForegroundColor Yellow;

# Lista de Diagnosticos Ocultos, Pontuacao e Plano de Correcao (Base 100 pontos - Somente Leitura)
$scoreGeral = 100;
$achadosOcultos = New-Object System.Collections.Generic.List[PSObject];

function Add-Achado {
    param(
        [string]$Categoria,
        [string]$Severidade, # Critico, Alerta, Otimizacao
        [int]$Penalidade,
        [string]$Titulo,
        [string]$CausaRaiz,
        [string]$CorrecaoSugerida
    )
    $script:scoreGeral = [math]::Max(0, ($script:scoreGeral - $Penalidade));$script:achadosOcultos.Add([PSCustomObject]@{
        Categoria        = $Categoria
        Severidade       = $Severidade
        Penalidade       = $Penalidade
        Titulo           = $Titulo
        CausaRaiz        = $CausaRaiz
        CorrecaoSugerida = $CorrecaoSugerida
    });
}

# ============================================================
# 1. Hardware, Tipo de Equipamento (Notebook vs Desktop) e Bateria
# ============================================================
$cs       = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue;
$bios     = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue;
$bb       = Get-CimInstance Win32_BaseBoard -ErrorAction SilentlyContinue;
$os       = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue;
$encl     = @(Get-CimInstance Win32_SystemEnclosure -ErrorAction SilentlyContinue);
$cpus     = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue);$mems     = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue);
$gpus     = @(Get-CimInstance Win32_VideoController -ErrorAction SilentlyContinue);$baterias = @(Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue);

$chassisTypes = @();
foreach ($e in$encl) { if ($e.ChassisTypes) {$chassisTypes += $e.ChassisTypes; } }$tiposNotebook = @(8, 9, 10, 11, 12, 14, 18, 21, 30, 31, 32);
$ehNotebook =$false;
foreach ($ct in$chassisTypes) {
    if ($tiposNotebook -contains [int]$ct) { $ehNotebook =$true; break; }
}
if ($baterias.Count -gt 0) { $ehNotebook =$true; }
$tipoEquipamento = if ($ehNotebook) { 'Notebook / Portatil' } else { 'Desktop / Workstation' };

$fabricante = if ($cs.Manufacturer) { $cs.Manufacturer } else { 'N/D' };$modelo     = if ($cs.Model) {$cs.Model } else { 'N/D' };
$serial     = if ($bios.SerialNumber) { $bios.SerialNumber } else { 'N/D' };$placaMae   = "$($bb.Manufacturer) $($bb.Product)".Trim();
$biosVer    = "$($bios.SMBIOSBIOSVersion)".Trim();

# Tempo ligado (Uptime)
$uptimeTexto = 'N/D';
if ($os.LastBootUpTime) {
    $span = (Get-Date) -$os.LastBootUpTime;
    $uptimeTexto = "$($span.Days)d $($span.Hours)h $($span.Minutes)m";
    if ($span.TotalDays -ge 15) {
        Add-Achado -Categoria 'Sistema' -Severidade 'Alerta' -Penalidade 5 `
            -Titulo "Equipamento ha $([math]::Floor($span.TotalDays)) dias sem reiniciar" `
            -CausaRaiz "O Fast Startup (Inicializacao Rapida) do Windows mantem o kernel em hibernacao parcial, acumulando vazamentos de memoria." `
            -CorrecaoSugerida "Reiniciar o sistema pelo menu Iniciar > Reiniciar (nao apenas Desligar) para limpar o kernel e aplicar updates pendentes.";
    }
}

# Processadores
if ($cpus.Count -gt 0) {
    $totalCores   = ($cpus | Measure-Object -Property NumberOfCores -Sum).Sum;
    $totalThreads = ($cpus | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum;
    $cpuPrefix    = if ($cpus.Count -gt 1) { "$($cpus.Count)x " } else { "" };
    $cpuNome      = "$cpuPrefix$($cpus[0].Name.Trim())";
    $cpuCores     = "$totalCores Nucleos / $totalThreads Threads";
} else {
    $cpuNome  = 'N/D';
    $cpuCores = 'N/D';
}

# Temperatura CPU (ACPI ThermalZone)
$tempCpuTexto = 'Nao exposta pelo sensor ACPI';
try {
    $tz = @(Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction SilentlyContinue);
    if ($tz.Count -gt 0) {
        $maxKelvin = ($tz | Measure-Object -Property CurrentTemperature -Maximum).Maximum;
        if ($maxKelvin -gt 2000) {
            $tempC = [math]::Round(($maxKelvin / 10) - 273.15, 1);
            $tempCpuTexto = "$tempC C";
            if ($tempC -ge 85) {
                Add-Achado -Categoria 'Termica' -Severidade 'Critico' -Penalidade 18 `
                    -Titulo "Superaquecimento critico na placa/CPU ($tempC C)" `
                    -CausaRaiz "Pasta termica ressecada, dissipador obstruido por poeira ou cooler travado/com baixa rotacao." `
                    -CorrecaoSugerida "Abrir o equipamento, limpar o dissipador/ventoinha com pincel antiestatico e substituir a pasta termica por composto de alta condutividade.";
            } elseif ($tempC -ge 72) {
                Add-Achado -Categoria 'Termica' -Severidade 'Alerta' -Penalidade 8 `
                    -Titulo "Temperatura elevada na placa/CPU ($tempC C)" `
                    -CausaRaiz "Fluxo de ar restrito ou inicio de saturacao termica no sistema de arrefecimento." `
                    -CorrecaoSugerida "Verificar rotacao dos coolers, organizar cabos internos e programar limpeza preventiva.";
            }
        }
    }
} catch {}

# Memoria RAM e analise de Single/Dual Channel + Capacidade
$ramTotalGB = [math]::Round($cs.TotalPhysicalMemory / 1GB, 1);
if ($ramTotalGB -lt 8) {
    Add-Achado -Categoria 'Memoria RAM' -Severidade 'Alerta' -Penalidade 10 `
        -Titulo "Memoria RAM insuficiente ($ramTotalGB GB)" `
        -CausaRaiz "Windows 10/11 com navegadores modernos consome acima de 6 GB facilmente, forcando uso intenso de arquivo de paginacao no disco." `
        -CorrecaoSugerida "Recomendar upgrade de memoria para no minimo 8 GB (ideal 16 GB) respeitando a frequencia suportada pela placa-mae.";
}
if ($mems.Count -eq 1 -and$ramTotalGB -ge 8) {
    Add-Achado -Categoria 'Memoria RAM' -Severidade 'Otimizacao' -Penalidade 4 `
        -Titulo "Memoria operando em Single-Channel (apenas 1 pente instalado)" `
        -CausaRaiz "Com apenas um modulo instalado, o controlador opera em 64 bits em vez de 128 bits, reduzindo ate 30% do desempenho grafico integrado." `
        -CorrecaoSugerida "Sugerir instalacao de um segundo modulo de mesma capacidade e frequencia para ativar o modo Dual-Channel.";
}

$pentesRamHtml = foreach ($m in $mems) {
    $cap = [math]::Round($m.Capacity / 1GB, 0);
    $vel = if ($m.ConfiguredClockSpeed) { "$($m.ConfiguredClockSpeed) MHz" } else { "$($m.Speed) MHz" };
    "<tr><td>$(Get-HtmlEnc $m.DeviceLocator)</td><td>${cap} GB</td><td>$vel</td><td>$(Get-HtmlEnc $m.Manufacturer)</td><td>$(Get-HtmlEnc $m.PartNumber)</td></tr>";
}

# Saude da Bateria (exclusivo para Notebook)
$bateriaHtml = '';
if ($ehNotebook) {
    $batStatic = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction SilentlyContinue);
    $batFull   = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction SilentlyContinue);
    $batCycles = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryCycleCount -ErrorAction SilentlyContinue);

    if ($batStatic.Count -gt 0 -and $batFull.Count -gt 0 -and $batStatic[0].DesignedCapacity -gt 0) {
        $capProjeto  = $batStatic[0].DesignedCapacity;
        $capAtual    = $batFull[0].FullChargedCapacity;
        $saudeBatPct = [math]::Round(($capAtual / $capProjeto) * 100, 1);
        $ciclosVal   = if ($batCycles.Count -gt 0 -and $batCycles[0].CycleCount -gt 0) { "$($batCycles[0].CycleCount) ciclos" } else { 'N/D' };

        if ($saudeBatPct -lt 50) {
            $badgeBat = "<span class='badge badge-crit'>Cr&iacute;tica ($saudeBatPct% da capacidade)</span>";
            Add-Achado -Categoria 'Bateria' -Severidade 'Critico' -Penalidade 15 `
                -Titulo "Bateria do notebook severamente degradada ($saudeBatPct%)" `
                -CausaRaiz "Celulas de litio desgastadas (retencao de apenas $capAtual mWh de $capProjeto mWh originais)." `
                -CorrecaoSugerida "Inspecionar fisicamente se ha estufamento (risco a carcaca/touchpad) e orcar substituicao por bateria nova.";
        } elseif ($saudeBatPct -lt 75) {$badgeBat = "<span class='badge badge-warn'>Desgaste Moderado ($saudeBatPct% da capacidade)</span>";
            Add-Achado -Categoria 'Bateria' -Severidade 'Alerta' -Penalidade 7 `
                -Titulo "Desgaste moderado na bateria ($saudeBatPct%)" `
                -CausaRaiz "Perda natural de capacidade de carga apos ciclos de uso ($capAtual / $capProjeto mWh)." `
                -CorrecaoSugerida "Orientar o cliente sobre autonomia reduzida fora da tomada e verificar calibracao de energia.";
        } else {
            $badgeBat = "<span class='badge badge-ok'>Saud&aacute;vel ($saudeBatPct% da capacidade)</span>";
        }
        $bateriaHtml = "<tr><td><strong>Bateria Principal (Notebook)</strong></td><td>$badgeBat &bull; Ciclos: $(Get-HtmlEnc $ciclosVal) ($capAtual / $capProjeto mWh)</td></tr>";
    } elseif ($baterias.Count -gt 0) {
        $bateriaHtml = "<tr><td><strong>Bateria Principal (Notebook)</strong></td><td>Detectada (Status: $(Get-HtmlEnc $baterias[0].Status))</td></tr>";
    } else {
        $bateriaHtml = "<tr><td><strong>Bateria Principal (Notebook)</strong></td><td><span class='badge badge-warn'>N&atilde;o detectada / Removida</span></td></tr>";
        Add-Achado -Categoria 'Bateria' -Severidade 'Alerta' -Penalidade 8 `
            -Titulo "Notebook operando sem bateria detectada" `
            -CausaRaiz "Bateria removida fisicamente, cabo flat desconectado ou circuito BMS queimado." `
            -CorrecaoSugerida "Verificar se a bateria foi retirada intencionalmente ou testar conector/circuito de carga na placa-mae.";
    }
}

$gpuNome = ($gpus \vert{} ForEach-Object {$_.Name }) -join ' | ';

# ============================================================
# 2. Saude Avancada de SSD / HDD (Padrao CrystalDiskInfo)
# ============================================================
Write-Host '[2/6] Executando auditoria SMART de SSD/HDD (Padrao CrystalDiskInfo)...' -ForegroundColor Yellow;

$disks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue);$vols  = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and$_.DriveType -eq 'Fixed' });
$smartPredict = @(Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction SilentlyContinue);$temCmdStorageRel = [bool](Get-Command Get-StorageReliabilityCounter -ErrorAction SilentlyContinue);

$temSsdNoSistema =$false;
$discosHtml = foreach ($d in$disks) {
    if ($d.MediaType -eq 'SSD') { $temSsdNoSistema =$true; }
    $tam = [math]::Round($d.Size / 1GB, 0);
    $rel = if ($temCmdStorageRel) { $d \vert{} Get-StorageReliabilityCounter -ErrorAction SilentlyContinue } else {$null };

    $vidaRestanteTexto = 'N/D';
    $vidaRestantePct   =$null;
    if ($rel -and $null -ne$rel.Wear -and $rel.Wear -ge 0 -and$rel.Wear -le 100) {
        $vidaRestantePct = 100 - [int]$rel.Wear;
        $vidaRestanteTexto = "$vidaRestantePct% restante";
    }

    $tempDiscoTexto = 'N/D';
    if ($rel -and $null -ne$rel.Temperature -and $rel.Temperature -gt 0) {$tempDiscoTexto = "$($rel.Temperature) &deg;C";
        if ($rel.Temperature -ge 60) {
            Add-Achado -Categoria 'Armazenamento' -Severidade 'Critico' -Penalidade 15 `
                -Titulo "Temperatura critica no disco $($d.FriendlyName) ($($rel.Temperature) C)" `
                -CausaRaiz "Controladora NVMe/SATA operando acima do limite termico, causando Thermal Throttling (lentidao brusca)." `
                -CorrecaoSugerida "Instalar dissipador termico (heatsink) no SSD M.2 e melhorar a ventilacao do gabinete.";
        } elseif ($rel.Temperature -ge 50) {
            Add-Achado -Categoria 'Armazenamento' -Severidade 'Alerta' -Penalidade 6 `
                -Titulo "Disco $($d.FriendlyName) operando quente ($($rel.Temperature) C)" `
                -CausaRaiz "Dissipacao termica insuficiente proximo ao slot M.2 ou baia de disco." `
                -CorrecaoSugerida "Verificar fluxo de ar sobre a unidade de armazenamento.";
        }
    }

    $horasTexto    = if ($rel -and$null -ne $rel.PowerOnHours -and$rel.PowerOnHours -gt 0) { "$($rel.PowerOnHours) h" } else { 'N/D' };
    $errosLeitura  = if ($rel -and$null -ne $rel.ReadErrorsUncorrected) { [int]$rel.ReadErrorsUncorrected } else { 0 };
    $errosEscrita  = if ($rel -and $null -ne$rel.WriteErrorsUncorrected) { [int]$rel.WriteErrorsUncorrected } else { 0 };$totalErros    = $errosLeitura +$errosEscrita;

    $falhaPrevista =$false;
    foreach ($sp in$smartPredict) {
        if ($sp.PredictFailure -eq$true) { $falhaPrevista =$true; }
    }

    if ($falhaPrevista -or $d.HealthStatus -ne 'Healthy' -or ($null -ne $vidaRestantePct -and$vidaRestantePct -le 10) -or $totalErros -gt 0) {$statusCdi = "<span class='badge badge-crit'>Cr&iacute;tico / Risco</span>";
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Critico' -Penalidade 30 `
            -Titulo "Risco iminente de falha no disco $($d.FriendlyName)" `
            -CausaRaiz "SMART reportou falha prevista, setores defeituosos ($totalErros erros) ou fim da vida util ($vidaRestanteTexto)." `
            -CorrecaoSugerida "PRIORIDADE MAXIMA: Realizar backup imediato dos dados do cliente e substituir a unidade antes de clonar ou formatar.";
    } elseif ($null -ne $vidaRestantePct -and $vidaRestantePct -le 30) {
        $statusCdi = "<span class='badge badge-warn'>Alerta ($vidaRestantePct%)</span>";
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Alerta' -Penalidade 12 `
            -Titulo "Desgaste avancado no SSD $($d.FriendlyName) ($vidaRestantePct% restante)" `
            -CausaRaiz "Celulas de memoria flash atingiram mais de 70% do limite de gravacao (TBW)." `
            -CorrecaoSugerida "Alertar o cliente sobre desgaste natural e orcar substituicao preventiva do SSD.";
    } else {
        $labelOk = if ($null -ne $vidaRestantePct) { "Saud&aacute;vel ($vidaRestantePct%)" } else { "Saud&aacute;vel" };
        $statusCdi = "<span class='badge badge-ok'>$labelOk</span>";
    }

    "<tr><td><strong>$(Get-HtmlEnc$d.FriendlyName)</strong><br><small style='color:#64748b;'>S/N: $(Get-HtmlEnc $d.SerialNumber)</small></td><td>$(Get-HtmlEnc $d.MediaType) ($(Get-HtmlEnc $d.BusType))</td><td>${tam} GB</td><td>$tempDiscoTexto</td><td>$horasTexto</td><td>$totalErros</td><td>$statusCdi</td></tr>";
}

if ($disks.Count -gt 0 -and -not$temSsdNoSistema) {
    Add-Achado -Categoria 'Desempenho' -Severidade 'Alerta' -Penalidade 14 `
        -Titulo "Sistema operacional rodando em HD mecanico (Sem SSD detectado)" `
        -CausaRaiz "Discos mecanicos (HDD) atingem 100% de uso facilmente no Windows 10/11, causando lentidao extrema na inicializacao e abertura de programas." `
        -CorrecaoSugerida "Orcar instalacao de SSD (NVMe ou SATA) para o sistema operacional, mantendo o HD atual apenas para backup de arquivos.";
}

$volsHtml = foreach ($v in $vols) {
    $tot = [math]::Round($v.Size / 1GB, 1);
    $liv = [math]::Round($v.SizeRemaining / 1GB, 1);
    $pct = if ($v.Size -gt 0) { [math]::Round(($v.SizeRemaining / $v.Size) * 100, 1) } else { 0 };
    if ($pct -lt 12 -and $v.DriveLetter -eq 'C') {
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Alerta' -Penalidade 10 `
            -Titulo "Unidade C: quase cheia ($pct\% livre / $liv GB restantes)" `
            -CausaRaiz "SSDs precisam de pelo menos 15% de espaco livre para nivelamento de desgaste (TRIM/Wear Leveling) e paginacao do Windows." `
            -CorrecaoSugerida "Executar limpeza de arquivos temporarios, cache do Windows Update (SoftwareDistribution) e mover arquivos pessoais grandes.";
    }
    "<tr><td><strong>$($v.DriveLetter):</strong></td><td>$(Get-HtmlEnc $v.FileSystemLabel)</td><td>${tot} GB</td><td>${liv} GB ($pct% livre)</td></tr>";
}

# ============================================================
# 3. Auditoria Profunda de Bancada (BSOD, Drivers, Energia, Boot)
# ============================================================
Write-Host '[3/6] Inspecionando logs de Tela Azul (BSOD), drivers e gargalos do Windows...' -ForegroundColor Yellow;

$dataLimiteLogs = (Get-Date).AddDays(-30);$qtdKernelPower = 0;
$qtdBsod = 0;
try {
    $evKp = @(Get-WinEvent -FilterHashtable @{ LogName='System'; ProviderName='Microsoft-Windows-Kernel-Power'; Id=41; StartTime=$dataLimiteLogs } -ErrorAction SilentlyContinue);
    $qtdKernelPower =$evKp.Count;
} catch {}
try {
    $evBsod = @(Get-WinEvent -FilterHashtable @{ LogName='System'; Id=1001; StartTime=$dataLimiteLogs } -ErrorAction SilentlyContinue \vert{} Where-Object {$_.ProviderName -match 'BugCheck|WER-SystemErrorReporting' });
    $qtdBsod =$evBsod.Count;
} catch {}

if ($qtdBsod -gt 0) {
    Add-Achado -Categoria 'Estabilidade' -Severidade 'Critico' -Penalidade 16 `
        -Titulo "$qtdBsod registro(s) de Tela Azul (BSOD) nos ultimos 30 dias" `
        -CausaRaiz "Falha critica de kernel causada por driver corrompido, modulo de memoria RAM com defeito ou erro de leitura no SSD." `
        -CorrecaoSugerida "Analisar os arquivos .dmp em C:\Windows\Minidump (via BlueScreenView/WinDbg), rodar Diagnostico de Memoria do Windows e atualizar drivers de chipset/video.";
} elseif ($qtdKernelPower -ge 2) {
    Add-Achado -Categoria 'Estabilidade' -Severidade 'Alerta' -Penalidade 8 `
        -Titulo "$qtdKernelPower desligamentos inesperados (Kernel-Power 41) em 30 dias" `
        -CausaRaiz "Quedas bruscas de energia, fonte de alimentacao instavel, travamento total forcando desligamento no botao ou bateria desconectando." `
        -CorrecaoSugerida "Testar tensoes da fonte de alimentacao (Desktop) ou encaixe/saude da bateria (Notebook) e verificar uso de nobreak/filtro de linha.";
}

$dispComErro = @(Get-CimInstance Win32_PnPEntity -ErrorAction SilentlyContinue \vert{} Where-Object {$_.ConfigManagerErrorCode -and $_.ConfigManagerErrorCode -ne 0 -and$_.ConfigManagerErrorCode -ne 22 });
if ($dispComErro.Count -gt 0) {
    $nomesDisp = ($dispComErro | Select-Object -First 3 | ForEach-Object { "$($_.Name) (Cod. $($_.ConfigManagerErrorCode))" }) -join '; ';
    Add-Achado -Categoria 'Drivers' -Severidade 'Alerta' -Penalidade 8 `
        -Titulo "$($dispComErro.Count) dispositivo(s) com falha de driver no Gerenciador" `
        -CausaRaiz "Drivers ausentes, genericos incompativeis ou falha de comunicacao hardware: $nomesDisp." `
        -CorrecaoSugerida "Abrir o Gerenciador de Dispositivos (devmgmt.msc), identificar os itens com alerta amarelo e instalar os drivers oficiais do fabricante da placa-mae/notebook.";
}

$planoAtivoTexto = 'N/D';
try {
    $pOut = powercfg /getactivescheme 2>$null;
    if ($pOut -match '\((.+)\)') {
        $planoAtivoTexto = $matches[1].Trim();
        if (-not $ehNotebook -and $planoAtivoTexto -match 'Economia|Power saver') {
            Add-Achado -Categoria 'Desempenho' -Severidade 'Otimizacao' -Penalidade 6 `
                -Titulo "Desktop configurado no plano 'Economia de Energia'" `
                -CausaRaiz "O Windows esta limitando o clock maximo do processador (CPU Throttling por software), deixando o computador lento sem necessidade." `
                -CorrecaoSugerida "Alterar o plano de energia em Painel de Controle > Opcoes de Energia para 'Equilibrado' ou 'Alto Desempenho'.";
        }
    }
} catch {}

$startupItens = @(Get-CimInstance Win32_StartupCommand -ErrorAction SilentlyContinue);
if ($startupItens.Count -ge 12) {
    Add-Achado -Categoria 'Desempenho' -Severidade 'Otimizacao' -Penalidade 6 `
        -Titulo "Excesso de programas na inicializacao ($($startupItens.Count) itens)" `
        -CausaRaiz "Muitos aplicativos abrindo junto com o Windows disputam CPU e leitura de disco logo apos o login." `
        -CorrecaoSugerida "Abrir Gerenciador de Tarefas > Inicializar e desabilitar aplicativos nao essenciais (updaters, launchers, mensageiros secundarios).";
}

$tempTamanhoGB = 0;
try {
    $tempFiles = Get-ChildItem -Path $env:TEMP -Recurse -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum;
    if ($tempFiles.Sum) {
        $tempTamanhoGB = [math]::Round($tempFiles.Sum / 1GB, 2);
        if ($tempTamanhoGB -ge 4) {
            Add-Achado -Categoria 'Manutencao' -Severidade 'Otimizacao' -Penalidade 4 `
                -Titulo "Acumulo de $tempTamanhoGB GB de arquivos temporarios em %TEMP%" `
                -CausaRaiz "Instaladores antigos e caches nao removidos ocupando espaco util do disco." `
                -CorrecaoSugerida "Executar a Limpeza de Disco do Windows (cleanmgr) marcando arquivos temporarios e caches antigos.";
        }
    }
} catch {}

# ============================================================
# 4. Seguranca, Licenciamento e Atualizacoes (Blindado contra edicoes sem Defender/TPM)
# ============================================================
Write-Host '[4/6] Verificando seguranca, ativacao, BitLocker e TPM...' -ForegroundColor Yellow;

$licencaWin = Get-CimInstance SoftwareLicensingProduct -ErrorAction SilentlyContinue |
    Where-Object { $_.ApplicationID -eq '55c92734-d682-4d71-983e-d6ec3f16059f' -and$_.PartialProductKey } |
    Select-Object -First 1;
$badgeAtivacao = if ($licencaWin -and$licencaWin.LicenseStatus -eq 1) {
    "<span class='badge badge-ok'>Ativado (Final $($licencaWin.PartialProductKey))</span>"
} elseif ($licencaWin) {
    Add-Achado -Categoria 'Sistema' -Severidade 'Alerta' -Penalidade 6 `
        -Titulo "Windows com pendencia de ativacao" `
        -CausaRaiz "Licenca digital nao vinculada ou chave expirada (Codigo $($licencaWin.LicenseStatus))." `
        -CorrecaoSugerida "Verificar chave OEM gravada na BIOS/UEFI ou regularizar licenciamento junto ao cliente.";
    "<span class='badge badge-warn'>N&atilde;o Ativado (Status $($licencaWin.LicenseStatus))</span>"
} else {
    "<span class='badge badge-warn'>N&atilde;o Identificado</span>"
};

# Deteccao segura de Antivirus (SecurityCenter2 -> Get-MpComputerStatus se existir -> Servico WinDefend)
$avProdutos = @(Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction SilentlyContinue);
if ($avProdutos.Count -gt 0) {
    $nomesAv = ($avProdutos | ForEach-Object { $_.displayName }) -join ', ';
    $badgeAv = "<span class='badge badge-ok'>$(Get-HtmlEnc $nomesAv)</span>";
} else {
    $defenderAtivo = $false;
    if (Get-Command Get-MpComputerStatus -ErrorAction SilentlyContinue) {
        try {
            $mp = Get-MpComputerStatus -ErrorAction SilentlyContinue;
            if ($mp -and $mp.AntivirusEnabled) { $defenderAtivo = $true; }
        } catch {}
    } else {
        $svcDef = Get-Service -Name 'WinDefend' -ErrorAction SilentlyContinue;
        if ($svcDef -and $svcDef.Status -eq 'Running') { $defenderAtivo = $true; }
    }

    if ($defenderAtivo) {
        $badgeAv = "<span class='badge badge-ok'>Windows Defender Ativo</span>";
    } else {
        Add-Achado -Categoria 'Seguranca' -Severidade 'Critico' -Penalidade 15 `
            -Titulo "Nenhum antivirus ativo detectado" `
            -CausaRaiz "Protecao em tempo real desativada, removida (Windows Lite/LTSC) ou sem antivirus de terceiros." `
            -CorrecaoSugerida "Ativar a Protecao contra Virus e Ameacas na Seguranca do Windows ou instalar solucao antivirus homologada.";
        $badgeAv = "<span class='badge badge-crit'>N&atilde;o Detectado / Inativo</span>";
    }
}

# Deteccao segura de TPM
$tpm =$null;
if (Get-Command Get-Tpm -ErrorAction SilentlyContinue) {
    try { $tpm = Get-Tpm -ErrorAction SilentlyContinue; } catch {}
}
$badgeTpm = if ($tpm -and $tpm.TpmPresent -and$tpm.TpmReady) {
    "<span class='badge badge-ok'>Presente e Pronto</span>"
} elseif ($tpm -and$tpm.TpmPresent) {
    "<span class='badge badge-warn'>Presente (N&atilde;o Inicializado)</span>"
} else {
    "<span class='badge badge-warn'>Ausente / Desativado na BIOS</span>"
};

# Deteccao segura de BitLocker
$blVol =$null;
if (Get-Command Get-BitLockerVolume -ErrorAction SilentlyContinue) {
    try { $blVol = Get-BitLockerVolume -MountPoint$env:SystemDrive -ErrorAction SilentlyContinue; } catch {}
}
$badgeBitLocker = if ($blVol -and$blVol.ProtectionStatus -eq 'On') {
    "<span class='badge badge-ok'>Ativo ($($blVol.EncryptionMethod))</span>"
} elseif ($blVol) {
    "<span class='badge badge-warn'>Desativado ($($blVol.VolumeStatus))</span>"
} else {
    "<span class='badge badge-warn'>Indispon&iacute;vel / N&atilde;o Suportado</span>"
};

$ultimoKb = Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 1;
$textoUpdate = if ($ultimoKb -and$ultimoKb.InstalledOn) {
    "$($ultimoKb.HotFixID) em $($ultimoKb.InstalledOn.ToString('dd/MM/yyyy'))"
} else {
    'N/D'
};

# ============================================================
# 5. Placas de Rede, Sinal Wi-Fi e Testes de 3 Provedores no Brasil
# ============================================================
Write-Host '[5/6] Analisando Wi-Fi e testando 3 provedores de internet no Brasil...' -ForegroundColor Yellow;

$wifiDetectado =$false;
$wifiSsid      = '';$wifiSinalPct  = 0;
$wifiBanda     = '';
$wifiCanal     = '';$wifiTaxa      = '';

try {
    $netshWlan = netsh wlan show interfaces 2>$null;
    if ($netshWlan) {
        $estadoLine = ($netshWlan | Select-String '^\s*Estado\s*:|^\s*State\s*:').ToString();
        if ($estadoLine -match 'conectado|connected') {
            $wifiDetectado =$true;
            $ssidLine  = ($netshWlan | Select-String '^\s*SSID\s*:').ToString();
            $sinalLine = ($netshWlan | Select-String '^\s*Sinal\s*:|^\s*Signal\s*:').ToString();
            $radioLine = ($netshWlan | Select-String 'Tipo de r|Radio type').ToString();
            $canalLine = ($netshWlan | Select-String '^\s*Canal\s*:|^\s*Channel\s*:').ToString();
            $rxLine    = ($netshWlan | Select-String 'Taxa de recep|Receive rate').ToString();

            if ($ssidLine)  { $wifiSsid  = ($ssidLine -split ':', 2)[1].Trim(); }
            if ($radioLine) { $wifiBanda = ($radioLine -split ':', 2
