$codigo = @'
# ============================================================
# ROBO LR TECNOLOGIA
# Modulo: Diagnostico de Bancada, SMART & Auditoria de Ativos
# Versao 2.4.0 (SMART Bruto WMI + Logs de Bad Block + CIM/WMI)
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$SemPausaFinal,
    [switch]$NaoAbrirRelatorio
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$Versao = '2.4.0'
$LogoUrlFallback = 'https://raw.githubusercontent.com/leoklyvert/seattle/main/Logomarca/Nova%20Logomarca.png'

$PastaBase = Join-Path $env:ProgramData 'LR Tecnologia\Robo\Inventario'
$PastaRelatorios = if (-not [string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory
} else {
    Join-Path $PastaBase 'Relatorios'
}

$pastasCriar = @($PastaBase, $PastaRelatorios)
for ($idx = 0; $idx -lt $pastasCriar.Count; $idx++) {
    $p = $pastasCriar[$idx]
    if (-not (Test-Path -LiteralPath $p)) {
        New-Item -Path $p -ItemType Directory -Force | Out-Null
    }
}

$UiLibPath = Join-Path $PSScriptRoot 'Robo-UI.ps1'
if (Test-Path -LiteralPath $UiLibPath) {
    . $UiLibPath
}

function Get-HtmlEnc {
    param([string]$T)
    if ([string]::IsNullOrEmpty($T)) { return '' }
    return [System.Net.WebUtility]::HtmlEncode($T)
}

function Get-LogoUri {
    if (Get-Command Get-RoboLogoDataUri -ErrorAction SilentlyContinue) {
        return Get-RoboLogoDataUri
    }
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $resp = Invoke-WebRequest -Uri $LogoUrlFallback -UseBasicParsing -TimeoutSec 5 -ErrorAction Stop
        if ($resp.Content -and $resp.Content.Length -gt 0) {
            return "data:image/png;base64,$([Convert]::ToBase64String($resp.Content))"
        }
    } catch {}
    return $LogoUrlFallback
}

$ehAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

Clear-Host
Write-Host ''
Write-Host '================================================================================' -ForegroundColor Cyan
Write-Host "      ROBO LR TECNOLOGIA - DIAGNOSTICO DE BANCADA & AUDITORIA v$Versao" -ForegroundColor Cyan
Write-Host '================================================================================' -ForegroundColor Cyan
if (-not $ehAdmin) {
    Write-Host '[AVISO] Executando sem privilegios de Administrador. A leitura de SMART bruto (WMI) exige Admin.' -ForegroundColor DarkYellow
}
Write-Host '[1/6] Analisando hardware, chassi (Notebook/Desktop) e sensores...' -ForegroundColor Yellow

$scoreGeral = 100
$achadosOcultos = New-Object System.Collections.Generic.List[PSObject]

function Add-Achado {
    param(
        [string]$Categoria,
        [string]$Severidade,
        [int]$Penalidade,
        [string]$Titulo,
        [string]$CausaRaiz,
        [string]$CorrecaoSugerida
    )
    $script:scoreGeral = [math]::Max(0, ($script:scoreGeral - $Penalidade))
    $script:achadosOcultos.Add([PSCustomObject]@{
        Categoria        = $Categoria
        Severidade       = $Severidade
        Penalidade       = $Penalidade
        Titulo           = $Titulo
        CausaRaiz        = $CausaRaiz
        CorrecaoSugerida = $CorrecaoSugerida
    })
}

# ============================================================
# 1. Hardware, Chassi e Bateria
# ============================================================
$cs       = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
$bios     = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue
$bb       = Get-CimInstance Win32_BaseBoard -ErrorAction SilentlyContinue
$os       = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
$encl     = @(Get-CimInstance Win32_SystemEnclosure -ErrorAction SilentlyContinue)
$cpus     = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue)
$mems     = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue)
$gpus     = @(Get-CimInstance Win32_VideoController -ErrorAction SilentlyContinue)
$baterias = @(Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue)

$chassisTypes = @()
for ($i = 0; $i -lt $encl.Count; $i++) {
    if ($encl[$i].ChassisTypes) {
        $chassisTypes += $encl[$i].ChassisTypes
    }
}

$tiposNotebook = @(8, 9, 10, 11, 12, 14, 18, 21, 30, 31, 32)
$ehNotebook = $false
for ($i = 0; $i -lt $chassisTypes.Count; $i++) {
    if ($tiposNotebook -contains [int]$chassisTypes[$i]) {
        $ehNotebook = $true
        break
    }
}
if ($baterias.Count -gt 0) { $ehNotebook = $true }
$tipoEquipamento = if ($ehNotebook) { 'Notebook / Portatil' } else { 'Desktop / Workstation' }

$fabricante = if ($cs.Manufacturer) { $cs.Manufacturer } else { 'N/D' }
$modelo     = if ($cs.Model) { $cs.Model } else { 'N/D' }
$serial     = if ($bios.SerialNumber) { $bios.SerialNumber } else { 'N/D' }
$placaMae   = "$($bb.Manufacturer) $($bb.Product)".Trim()
$biosVer    = "$($bios.SMBIOSBIOSVersion)".Trim()

$uptimeTexto = 'N/D'
if ($os.LastBootUpTime) {
    $span = (Get-Date) - $os.LastBootUpTime
    $uptimeTexto = "$($span.Days)d $($span.Hours)h $($span.Minutes)m"
    if ($span.TotalDays -ge 15) {
        Add-Achado -Categoria 'Sistema' -Severidade 'Alerta' -Penalidade 5 `
            -Titulo "Equipamento ha $([math]::Floor($span.TotalDays)) dias sem reiniciar" `
            -CausaRaiz "O Fast Startup (Inicializacao Rapida) do Windows mantem o kernel em hibernacao parcial, acumulando vazamentos de memoria." `
            -CorrecaoSugerida "Reiniciar o sistema pelo menu Iniciar > Reiniciar (nao apenas Desligar) para limpar o kernel e aplicar updates pendentes."
    }
}

if ($cpus.Count -gt 0) {
    $totalCores   = ($cpus | Measure-Object -Property NumberOfCores -Sum).Sum
    $totalThreads = ($cpus | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum
    $cpuPrefix    = if ($cpus.Count -gt 1) { "$($cpus.Count)x " } else { "" }
    $cpuNome      = "$cpuPrefix$($cpus[0].Name.Trim())"
    $cpuCores     = "$totalCores Nucleos / $totalThreads Threads"
} else {
    $cpuNome  = 'N/D'
    $cpuCores = 'N/D'
}

$tempCpuTexto = 'Nao exposta pelo sensor ACPI'
try {
    $tz = @(Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction SilentlyContinue)
    if ($tz.Count -gt 0) {
        $maxKelvin = ($tz | Measure-Object -Property CurrentTemperature -Maximum).Maximum
        if ($maxKelvin -gt 2000) {
            $tempC = [math]::Round(($maxKelvin / 10) - 273.15, 1)
            $tempCpuTexto = "$tempC C"
            if ($tempC -ge 85) {
                Add-Achado -Categoria 'Termica' -Severidade 'Critico' -Penalidade 18 `
                    -Titulo "Superaquecimento critico na placa/CPU ($tempC C)" `
                    -CausaRaiz "Pasta termica ressecada, dissipador obstruido por poeira ou cooler travado/com baixa rotacao." `
                    -CorrecaoSugerida "Abrir o equipamento, limpar o dissipador/ventoinha com pincel antiestatico e substituir a pasta termica por composto de alta condutividade."
            } elseif ($tempC -ge 72) {
                Add-Achado -Categoria 'Termica' -Severidade 'Alerta' -Penalidade 8 `
                    -Titulo "Temperatura elevada na placa/CPU ($tempC C)" `
                    -CausaRaiz "Fluxo de ar restrito ou inicio de saturacao termica no sistema de arrefecimento." `
                    -CorrecaoSugerida "Verificar rotacao dos coolers, organizar cabos internos e programar limpeza preventiva."
            }
        }
    }
} catch {}

$ramTotalGB = [math]::Round($cs.TotalPhysicalMemory / 1GB, 1)
if ($ramTotalGB -lt 8) {
    Add-Achado -Categoria 'Memoria RAM' -Severidade 'Alerta' -Penalidade 10 `
        -Titulo "Memoria RAM insuficiente ($ramTotalGB GB)" `
        -CausaRaiz "Windows 10/11 com navegadores modernos consome acima de 6 GB facilmente, forcando uso intenso de arquivo de paginacao no disco." `
        -CorrecaoSugerida "Recomendar upgrade de memoria para no minimo 8 GB (ideal 16 GB) respeitando a frequencia suportada pela placa-mae."
}
if ($mems.Count -eq 1 -and $ramTotalGB -ge 8) {
    Add-Achado -Categoria 'Memoria RAM' -Severidade 'Otimizacao' -Penalidade 4 `
        -Titulo "Memoria operando em Single-Channel (apenas 1 pente instalado)" `
        -CausaRaiz "Com apenas um modulo instalado, o controlador opera em 64 bits em vez de 128 bits, reduzindo ate 30% do desempenho grafico integrado." `
        -CorrecaoSugerida "Sugerir instalacao de um segundo modulo de mesma capacidade e frequencia para ativar o modo Dual-Channel."
}

$pentesRamHtml = for ($i = 0; $i -lt $mems.Count; $i++) {
    $m   = $mems[$i]
    $cap = [math]::Round($m.Capacity / 1GB, 0)
    $vel = if ($m.ConfiguredClockSpeed) { "$($m.ConfiguredClockSpeed) MHz" } else { "$($m.Speed) MHz" }
    "<tr><td>$(Get-HtmlEnc $m.DeviceLocator)</td><td>${cap} GB</td><td>$vel</td><td>$(Get-HtmlEnc $m.Manufacturer)</td><td>$(Get-HtmlEnc $m.PartNumber)</td></tr>"
}

$bateriaHtml = ''
if ($ehNotebook) {
    $batStatic = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction SilentlyContinue)
    $batFull   = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction SilentlyContinue)
    $batCycles = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryCycleCount -ErrorAction SilentlyContinue)

    if ($batStatic.Count -gt 0 -and $batFull.Count -gt 0 -and $batStatic[0].DesignedCapacity -gt 0) {
        $capProjeto  = $batStatic[0].DesignedCapacity
        $capAtual    = $batFull[0].FullChargedCapacity
        $saudeBatPct = [math]::Round(($capAtual / $capProjeto) * 100, 1)
        $ciclosVal   = if ($batCycles.Count -gt 0 -and $batCycles[0].CycleCount -gt 0) { "$($batCycles[0].CycleCount) ciclos" } else { 'N/D' }

        if ($saudeBatPct -lt 50) {
            $badgeBat = "<span class='badge badge-crit'>Cr&iacute;tica ($saudeBatPct% da capacidade)</span>"
            Add-Achado -Categoria 'Bateria' -Severidade 'Critico' -Penalidade 15 `
                -Titulo "Bateria do notebook severamente degradada ($saudeBatPct%)" `
                -CausaRaiz "Celulas de litio desgastadas (retencao de apenas $capAtual mWh de $capProjeto mWh originais)." `
                -CorrecaoSugerida "Inspecionar fisicamente se ha estufamento (risco a carcaca/touchpad) e orcar substituicao por bateria nova."
        } elseif ($saudeBatPct -lt 75) {
            $badgeBat = "<span class='badge badge-warn'>Desgaste Moderado ($saudeBatPct% da capacidade)</span>"
            Add-Achado -Categoria 'Bateria' -Severidade 'Alerta' -Penalidade 7 `
                -Titulo "Desgaste moderado na bateria ($saudeBatPct%)" `
                -CausaRaiz "Perda natural de capacidade de carga apos ciclos de uso ($capAtual / $capProjeto mWh)." `
                -CorrecaoSugerida "Orientar o cliente sobre autonomia reduzida fora da tomada e verificar calibracao de energia."
        } else {
            $badgeBat = "<span class='badge badge-ok'>Saud&aacute;vel ($saudeBatPct% da capacidade)</span>"
        }
        $bateriaHtml = "<tr><td><strong>Bateria Principal (Notebook)</strong></td><td>$badgeBat &bull; Ciclos: $(Get-HtmlEnc $ciclosVal) ($capAtual / $capProjeto mWh)</td></tr>"
    } elseif ($baterias.Count -gt 0) {
        $bateriaHtml = "<tr><td><strong>Bateria Principal (Notebook)</strong></td><td>Detectada (Status: $(Get-HtmlEnc $baterias[0].Status))</td></tr>"
    } else {
        $bateriaHtml = "<tr><td><strong>Bateria Principal (Notebook)</strong></td><td><span class='badge badge-warn'>N&atilde;o detectada / Removida</span></td></tr>"
        Add-Achado -Categoria 'Bateria' -Severidade 'Alerta' -Penalidade 8 `
            -Titulo "Notebook operando sem bateria detectada" `
            -CausaRaiz "Bateria removida fisicamente, cabo flat desconectado ou circuito BMS queimado." `
            -CorrecaoSugerida "Verificar se a bateria foi retirada intencionalmente ou testar conector/circuito de carga na placa-mae."
    }
}

$listaGpus = @()
for ($i = 0; $i -lt $gpus.Count; $i++) {
    if ($gpus[$i].Name) { $listaGpus += $gpus[$i].Name }
}
$gpuNome = $listaGpus -join ' / '

# ============================================================
# 2. Saude Profunda SMART (Atributos Brutos WMI + Logs Kernel + Storage)
# ============================================================
Write-Host '[2/6] Executando auditoria profunda SMART (Atributos Brutos + Logs de Disco)...' -ForegroundColor Yellow

$disks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue)
$vols  = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and $_.DriveType -eq 'Fixed' })
$temCmdStorageRel = [bool](Get-Command Get-StorageReliabilityCounter -ErrorAction SilentlyContinue)

# Decodificacao dos registros SMART brutos (MSStorageDriver_ATAPISmartData)
$smartBrutoPorInstancia = @{}
try {
    $rawSmartList = @(Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_ATAPISmartData -ErrorAction SilentlyContinue)
    for ($r = 0; $r -lt $rawSmartList.Count; $r++) {
        $item = $rawSmartList[$r]
        $vs = $item.VendorSpecific
        if ($vs -and $vs.Length -ge 362) {
            $attrs = @{}
            for ($offset = 2; $offset -le 350; $offset += 12) {
                $attrId = [int]$vs[$offset]
                if ($attrId -eq 0) { continue }
                # Valor bruto (6 bytes little-endian a partir de offset + 5)
                [uint64]$rawVal = [uint64]$vs[$offset + 5] +
                                  ([uint64]$vs[$offset + 6] * 256) +
                                  ([uint64]$vs[$offset + 7] * 65536) +
                                  ([uint64]$vs[$offset + 8] * 16777216)
                $attrs[$attrId] = [PSCustomObject]@{
                    Id      = $attrId
                    Current = [int]$vs[$offset + 3]
                    Worst   = [int]$vs[$offset + 4]
                    Raw     = $rawVal
                    TempLow = [int]$vs[$offset + 5]
                }
            }
            $smartBrutoPorInstancia[$item.InstanceName.ToUpper()] = $attrs
        }
    }
} catch {}

# Mapeamento de status de falha prevista por InstanceName
$predictPorInstancia = @{}
try {
    $predList = @(Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction SilentlyContinue)
    for ($p = 0; $p -lt $predList.Count; $p++) {
        $predictPorInstancia[$predList[$p].InstanceName.ToUpper()] = [bool]$predList[$p].PredictFailure
    }
} catch {}

# Mapeamento Win32_DiskDrive (Index -> PNPDeviceID e Serial)
$win32Drives = @(Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue)

# Verificacao de erros reais de Bad Block / I/O no log do Kernel (ultimos 30 dias)
$dataLimiteLogs = (Get-Date).AddDays(-30)
$errosBadBlockPorDisco = @{}
try {
    $evDisk = @(Get-WinEvent -FilterHashtable @{ LogName='System'; ProviderName='disk'; StartTime=$dataLimiteLogs } -ErrorAction SilentlyContinue |
        Where-Object { $_.Id -in @(7, 11, 51, 153) })
    for ($e = 0; $e -lt $evDisk.Count; $e++) {
        $msg = $evDisk[$e].Message
        if ($msg -match 'Harddisk(\d+)|DR(\d+)') {
            $numD = if ($matches[1]) { $matches[1] } else { $matches[2] }
            if (-not $errosBadBlockPorDisco.ContainsKey($numD)) { $errosBadBlockPorDisco[$numD] = 0 }
            $errosBadBlockPorDisco[$numD]++
        }
    }
} catch {}

$temSsdNoSistema = $false
$discosHtml = for ($i = 0; $i -lt $disks.Count; $i++) {
    $d = $disks[$i]
    if ($d.MediaType -eq 'SSD') { $temSsdNoSistema = $true }
    $tam = [math]::Round($d.Size / 1GB, 0)
    $rel = if ($temCmdStorageRel) { $d | Get-StorageReliabilityCounter -ErrorAction SilentlyContinue } else { $null }

    # Vincula o Win32_DiskDrive correspondente para achar a InstanceName exata do WMI SMART
    $w32Match = $null
    for ($w = 0; $w -lt $win32Drives.Count; $w++) {
        if ([string]$win32Drives[$w].Index -eq [string]$d.DeviceId) {
            $w32Match = $win32Drives[$w]
            break
        }
    }

    $attrsDisco = $null
    $falhaPrevistaDisco = $false
    if ($w32Match -and $w32Match.PNPDeviceID) {
        $pnpPrefix = $w32Match.PNPDeviceID.ToUpper()
        foreach ($k in $smartBrutoPorInstancia.Keys) {
            if ($k.StartsWith($pnpPrefix)) {
                $attrsDisco = $smartBrutoPorInstancia[$k]
                break
            }
        }
        foreach ($k in $predictPorInstancia.Keys) {
            if ($k.StartsWith($pnpPrefix) -and $predictPorInstancia[$k]) {
                $falhaPrevistaDisco = $true
            }
        }
    }

    # Extrai atributos SMART criticos (05, C5, C6, C7, 09, C2)
    $setoresRealocados = 0   # ID 05
    $setoresPendentes  = 0   # ID C5 (197)
    $setoresIncorrig   = 0   # ID C6 (198)
    $errosCrcCabo      = 0   # ID C7 (199)
    $horasSmartBruto   = 0   # ID 09 (9)
    $tempSmartBruto    = 0   # ID C2 (194) ou BE (190)

    if ($attrsDisco) {
        if ($attrsDisco.ContainsKey(5))   { $setoresRealocados = [int]$attrsDisco[5].Raw }
        if ($attrsDisco.ContainsKey(197)) { $setoresPendentes  = [int]$attrsDisco[197].Raw }
        if ($attrsDisco.ContainsKey(198)) { $setoresIncorrig   = [int]$attrsDisco[198].Raw }
        if ($attrsDisco.ContainsKey(199)) { $errosCrcCabo      = [int]$attrsDisco[199].Raw }
        if ($attrsDisco.ContainsKey(9))   { $horasSmartBruto   = [int]$attrsDisco[9].Raw }
        if ($attrsDisco.ContainsKey(194) -and $attrsDisco[194].TempLow -gt 0 -and $attrsDisco[194].TempLow -lt 100) {
            $tempSmartBruto = $attrsDisco[194].TempLow
        } elseif ($attrsDisco.ContainsKey(190) -and $attrsDisco[190].TempLow -gt 0 -and $attrsDisco[190].TempLow -lt 100) {
            $tempSmartBruto = $attrsDisco[190].TempLow
        }
    }

    $errosKernelDisco = 0
    if ($errosBadBlockPorDisco.ContainsKey([string]$d.DeviceId)) {
        $errosKernelDisco = $errosBadBlockPorDisco[[string]$d.DeviceId]
    }

    # Horas de uso (prioriza StorageReliability, senao usa atributo 09 do SMART)
    $horasFinal = if ($rel -and $null -ne $rel.PowerOnHours -and $rel.PowerOnHours -gt 0) {
        [int]$rel.PowerOnHours
    } elseif ($horasSmartBruto -gt 0) {
        $horasSmartBruto
    } else {
        0
    }
    $horasTexto = if ($horasFinal -gt 0) { "$horasFinal h" } else { 'N/D' }

    # Temperatura (prioriza StorageReliability, senao usa atributo C2/BE do SMART)
    $tempFinal = if ($rel -and $null -ne $rel.Temperature -and $rel.Temperature -gt 0) {
        [int]$rel.Temperature
    } elseif ($tempSmartBruto -gt 0) {
        $tempSmartBruto
    } else {
        0
    }
    $tempDiscoTexto = if ($tempFinal -gt 0) { "$tempFinal &deg;C" } else { 'N/D' }

    if ($tempFinal -ge 60) {
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Critico' -Penalidade 15 `
            -Titulo "Temperatura critica no disco $($d.FriendlyName) ($tempFinal C)" `
            -CausaRaiz "Controladora NVMe/SATA operando acima do limite termico, causando Thermal Throttling." `
            -CorrecaoSugerida "Instalar dissipador termico (heatsink) no SSD M.2 e melhorar a ventilacao do gabinete."
    } elseif ($tempFinal -ge 50) {
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Alerta' -Penalidade 6 `
            -Titulo "Disco $($d.FriendlyName) operando quente ($tempFinal C)" `
            -CausaRaiz "Dissipacao termica insuficiente proximo ao slot M.2 ou baia de disco." `
            -CorrecaoSugerida "Verificar fluxo de ar sobre a unidade de armazenamento."
    }

    # Vida util (Somente valida % para SSDs internos com telemetria real; nunca assume 100% em HDD ou USB cego)
    $vidaRestanteTexto = 'N/D'
    $vidaRestantePct   = $null
    $ehUsb = ($d.BusType -eq 'USB')
    $temTelemetriaSsd = ($d.MediaType -eq 'SSD' -and -not $ehUsb -and $rel -and $null -ne $rel.Wear -and $rel.Wear -ge 0 -and $rel.Wear -le 100 -and ($rel.Wear -gt 0 -or $horasFinal -gt 0))
    if ($temTelemetriaSsd) {
        $vidaRestantePct = 100 - [int]$rel.Wear
        $vidaRestanteTexto = "$vidaRestantePct% restante"
    }

    $errosLeitura = if ($rel -and $null -ne $rel.ReadErrorsUncorrected) { [int]$rel.ReadErrorsUncorrected } else { 0 }
    $errosEscrita = if ($rel -and $null -ne $rel.WriteErrorsUncorrected) { [int]$rel.WriteErrorsUncorrected } else { 0 }
    $totalSetoresRuins = $setoresRealocados + $setoresPendentes + $setoresIncorrig
    $totalErros = $errosLeitura + $errosEscrita + $totalSetoresRuins + $errosKernelDisco

    # Detalhes tecnicos dos erros encontrados
    $detalhesSmartLista = @()
    if ($setoresPendentes -gt 0)  { $detalhesSmartLista += "Pendentes (C5): $setoresPendentes" }
    if ($setoresRealocados -gt 0) { $detalhesSmartLista += "Realocados (05): $setoresRealocados" }
    if ($setoresIncorrig -gt 0)   { $detalhesSmartLista += "Incorrigiveis (C6): $setoresIncorrig" }
    if ($errosCrcCabo -gt 0)      { $detalhesSmartLista += "Erros Cabo CRC (C7): $errosCrcCabo" }
    if ($errosKernelDisco -gt 0)  { $detalhesSmartLista += "Eventos I/O Windows: $errosKernelDisco" }
    $detalheSmartHtml = if ($detalhesSmartLista.Count -gt 0) {
        "<br><small style='color:#dc2626;font-weight:600;'>$(Get-HtmlEnc ($detalhesSmartLista -join ' | '))</small>"
    } elseif ($ehUsb) {
        "<br><small style='color:#64748b;'>Adaptador USB (SMART limitado pela ponte USB)</small>"
    } else {
        ""
    }

    # Classificacao rigorosa (estilo CrystalDiskInfo: Crítico / Alerta / Saudável)
    if ($falhaPrevistaDisco -or $d.HealthStatus -ne 'Healthy' -or $setoresPendentes -gt 0 -or $setoresIncorrig -gt 0 -or $setoresRealocados -ge 10 -or $errosKernelDisco -ge 3 -or ($null -ne $vidaRestantePct -and $vidaRestantePct -le 10)) {
        $statusCdi = "<span class='badge badge-crit'>Cr&iacute;tico / Risco</span>"
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Critico' -Penalidade 30 `
            -Titulo "Disco $($d.FriendlyName) com defeito fisico ou setores ruins" `
            -CausaRaiz "Detectados setores defeituosos/pendentes ($($detalhesSmartLista -join ', ')) ou falha SMART prevista." `
            -CorrecaoSugerida "PRIORIDADE MAXIMA: Realizar backup imediato dos dados do cliente e substituir o disco. Nao formatar nem reutilizar esta unidade."
    } elseif ($setoresRealocados -gt 0 -or $errosCrcCabo -ge 5 -or $errosKernelDisco -gt 0 -or ($null -ne $vidaRestantePct -and $vidaRestantePct -le 30)) {
        $motivoAlerta = if ($null -ne $vidaRestantePct -and $vidaRestantePct -le 30) { "$vidaRestantePct%" } else { "Aten&ccedil;&atilde;o SMART" }
        $statusCdi = "<span class='badge badge-warn'>Alerta ($motivoAlerta)</span>"
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Alerta' -Penalidade 14 `
            -Titulo "Alerta SMART no disco $($d.FriendlyName)" `
            -CausaRaiz "Anomalias detectadas na leitura SMART: $($detalhesSmartLista -join ', ') (Vida util: $vidaRestanteTexto)." `
            -CorrecaoSugerida "Verificar cabo SATA/alimentacao (se houver erro CRC C7), monitorar evolucao dos setores realocados e orcar substituicao preventiva."
    } else {
        $labelOk = if ($null -ne $vidaRestantePct) {
            "Saud&aacute;vel ($vidaRestantePct%)"
        } elseif ($ehUsb) {
            "OK (Via USB)"
        } elseif ($d.MediaType -eq 'HDD') {
            "Saud&aacute;vel (HDD)"
        } else {
            "Saud&aacute;vel"
        }
        $statusCdi = "<span class='badge badge-ok'>$labelOk</span>"
    }

    "<tr><td><strong>$(Get-HtmlEnc $d.FriendlyName)</strong><br><small style='color:#64748b;'>S/N: $(Get-HtmlEnc $d.SerialNumber)</small>$detalheSmartHtml</td><td>$(Get-HtmlEnc $d.MediaType) ($(Get-HtmlEnc $d.BusType))</td><td>${tam} GB</td><td>$tempDiscoTexto</td><td>$horasTexto</td><td>$totalErros</td><td>$statusCdi</td></tr>"
}

if ($disks.Count -gt 0 -and -not $temSsdNoSistema) {
    Add-Achado -Categoria 'Desempenho' -Severidade 'Alerta' -Penalidade 14 `
        -Titulo "Sistema operacional rodando em HD mecanico (Sem SSD detectado)" `
        -CausaRaiz "Discos mecanicos (HDD) atingem 100% de uso facilmente no Windows 10/11, causando lentidao extrema na inicializacao e abertura de programas." `
        -CorrecaoSugerida "Orcar instalacao de SSD (NVMe ou SATA) para o sistema operacional, mantendo o HD atual apenas para backup de arquivos."
}

$volsHtml = for ($i = 0; $i -lt $vols.Count; $i++) {
    $v   = $vols[$i]
    $tot = [math]::Round($v.Size / 1GB, 1)
    $liv = [math]::Round($v.SizeRemaining / 1GB, 1)
    $pct = if ($v.Size -gt 0) { [math]::Round(($v.SizeRemaining / $v.Size) * 100, 1) } else { 0 }
    if ($pct -lt 12 -and $v.DriveLetter -eq 'C') {
        Add-Achado -Categoria 'Armazenamento' -Severidade 'Alerta' -Penalidade 10 `
            -Titulo "Unidade C: quase cheia ($pct% livre / $liv GB restantes)" `
            -CausaRaiz "SSDs precisam de pelo menos 15% de espaco livre para nivelamento de desgaste (TRIM/Wear Leveling) e paginacao do Windows." `
            -CorrecaoSugerida "Executar limpeza de arquivos temporarios, cache do Windows Update (SoftwareDistribution) e mover arquivos pessoais grandes."
    }
    "<tr><td><strong>$($v.DriveLetter):</strong></td><td>$(Get-HtmlEnc $v.FileSystemLabel)</td><td>${tot} GB</td><td>${liv} GB ($pct% livre)</td></tr>"
}

# ============================================================
# 3. Auditoria de Bancada
# ============================================================
Write-Host '[3/6] Inspecionando logs de Tela Azul (BSOD), drivers e gargalos do Windows...' -ForegroundColor Yellow

$qtdKernelPower = 0
$qtdBsod = 0
try {
    $evKp = @(Get-WinEvent -FilterHashtable @{ LogName='System'; ProviderName='Microsoft-Windows-Kernel-Power'; Id=41; StartTime=$dataLimiteLogs } -ErrorAction SilentlyContinue)
    $qtdKernelPower = $evKp.Count
} catch {}
try {
    $evBsod = @(Get-WinEvent -FilterHashtable @{ LogName='System'; Id=1001; StartTime=$dataLimiteLogs } -ErrorAction SilentlyContinue | Where-Object { $_.ProviderName -match 'BugCheck|WER-SystemErrorReporting' })
    $qtdBsod = $evBsod.Count
} catch {}

if ($qtdBsod -gt 0) {
    Add-Achado -Categoria 'Estabilidade' -Severidade 'Critico' -Penalidade 16 `
        -Titulo "$qtdBsod registro(s) de Tela Azul (BSOD) nos ultimos 30 dias" `
        -CausaRaiz "Falha critica de kernel causada por driver corrompido, modulo de memoria RAM com defeito ou erro de leitura no SSD." `
        -CorrecaoSugerida "Analisar os arquivos .dmp em C:\Windows\Minidump (via BlueScreenView/WinDbg), rodar Diagnostico de Memoria do Windows e atualizar drivers de chipset/video."
} elseif ($qtdKernelPower -ge 2) {
    Add-Achado -Categoria 'Estabilidade' -Severidade 'Alerta' -Penalidade 8 `
        -Titulo "$qtdKernelPower desligamentos inesperados (Kernel-Power 41) em 30 dias" `
        -CausaRaiz "Quedas bruscas de energia, fonte de alimentacao instavel, travamento total forcando desligamento no botao ou bateria desconectando." `
        -CorrecaoSugerida "Testar tensoes da fonte de alimentacao (Desktop) ou encaixe/saude da bateria (Notebook) e verificar uso de nobreak/filtro de linha."
}

$dispComErro = @(Get-CimInstance Win32_PnPEntity -ErrorAction SilentlyContinue | Where-Object { $_.ConfigManagerErrorCode -and $_.ConfigManagerErrorCode -ne 0 -and $_.ConfigManagerErrorCode -ne 22 })
if ($dispComErro.Count -gt 0) {
    $listaDisp = @()
    $limiteDisp = [math]::Min(3, $dispComErro.Count)
    for ($i = 0; $i -lt $limiteDisp; $i++) {
        $listaDisp += "$($dispComErro[$i].Name) (Cod. $($dispComErro[$i].ConfigManagerErrorCode))"
    }
    $nomesDisp = $listaDisp -join '; '
    Add-Achado -Categoria 'Drivers' -Severidade 'Alerta' -Penalidade 8 `
        -Titulo "$($dispComErro.Count) dispositivo(s) com falha de driver no Gerenciador" `
        -CausaRaiz "Drivers ausentes, genericos incompativeis ou falha de comunicacao hardware: $nomesDisp." `
        -CorrecaoSugerida "Abrir o Gerenciador de Dispositivos (devmgmt.msc), identificar os itens com alerta amarelo e instalar os drivers oficiais do fabricante da placa-mae/notebook."
}

$planoAtivoTexto = 'N/D'
try {
    $pOut = powercfg /getactivescheme 2>$null
    if ($pOut -match '\((.+)\)') {
        $planoAtivoTexto = $matches[1].Trim()
        if (-not $ehNotebook -and $planoAtivoTexto -match 'Economia|Power saver') {
            Add-Achado -Categoria 'Desempenho' -Severidade 'Otimizacao' -Penalidade 6 `
                -Titulo "Desktop configurado no plano 'Economia de Energia'" `
                -CausaRaiz "O Windows esta limitando o clock maximo do processador (CPU Throttling por software), deixando o computador lento sem necessidade." `
                -CorrecaoSugerida "Alterar o plano de energia em Painel de Controle > Opcoes de Energia para 'Equilibrado' ou 'Alto Desempenho'."
        }
    }
} catch {}

$startupItens = @(Get-CimInstance Win32_StartupCommand -ErrorAction SilentlyContinue)
if ($startupItens.Count -ge 12) {
    Add-Achado -Categoria 'Desempenho' -Severidade 'Otimizacao' -Penalidade 6 `
        -Titulo "Excesso de programas na inicializacao ($($startupItens.Count) itens)" `
        -CausaRaiz "Muitos aplicativos abrindo junto com o Windows disputam CPU e leitura de disco logo apos o login." `
        -CorrecaoSugerida "Abrir Gerenciador de Tarefas > Inicializar e desabilitar aplicativos nao essenciais (updaters, launchers, mensageiros secundarios)."
}

$tempTamanhoGB = 0
try {
    $tempFiles = Get-ChildItem -Path $env:TEMP -Recurse -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum
    if ($tempFiles.Sum) {
        $tempTamanhoGB = [math]::Round($tempFiles.Sum / 1GB, 2)
        if ($tempTamanhoGB -ge 4) {
            Add-Achado -Categoria 'Manutencao' -Severidade 'Otimizacao' -Penalidade 4 `
                -Titulo "Acumulo de $tempTamanhoGB GB de arquivos temporarios em %TEMP%" `
                -CausaRaiz "Instaladores antigos e caches nao removidos ocupando espaco util do disco." `
                -CorrecaoSugerida "Executar a Limpeza de Disco do Windows (cleanmgr) marcando arquivos temporarios e caches antigos."
        }
    }
} catch {}

# ============================================================
# 4. Seguranca, Licenciamento e Atualizacoes (100% CIM/WMI)
# ============================================================
Write-Host '[4/6] Verificando seguranca, ativacao, BitLocker e TPM...' -ForegroundColor Yellow

$licencaWin = Get-CimInstance SoftwareLicensingProduct -ErrorAction SilentlyContinue |
    Where-Object { $_.ApplicationID -eq '55c92734-d682-4d71-983e-d6ec3f16059f' -and $_.PartialProductKey } |
    Select-Object -First 1
$badgeAtivacao = if ($licencaWin -and $licencaWin.LicenseStatus -eq 1) {
    "<span class='badge badge-ok'>Ativado (Final $($licencaWin.PartialProductKey))</span>"
} elseif ($licencaWin) {
    Add-Achado -Categoria 'Sistema' -Severidade 'Alerta' -Penalidade 6 `
        -Titulo "Windows com pendencia de ativacao" `
        -CausaRaiz "Licenca digital nao vinculada ou chave expirada (Codigo $($licencaWin.LicenseStatus))." `
        -CorrecaoSugerida "Verificar chave OEM gravada na BIOS/UEFI ou regularizar licenciamento junto ao cliente."
    "<span class='badge badge-warn'>N&atilde;o Ativado (Status $($licencaWin.LicenseStatus))</span>"
} else {
    "<span class='badge badge-warn'>N&atilde;o Identificado</span>"
}

$avProdutos = @(Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction SilentlyContinue)
if ($avProdutos.Count -gt 0) {
    $listaAv = @()
    for ($i = 0; $i -lt $avProdutos.Count; $i++) {
        if ($avProdutos[$i].displayName) { $listaAv += $avProdutos[$i].displayName }
    }
    $nomesAv = $listaAv -join ', '
    $badgeAv = "<span class='badge badge-ok'>$(Get-HtmlEnc $nomesAv)</span>"
} else {
    $defenderAtivo = $false
    $mpCim = Get-CimInstance -Namespace root\Microsoft\Windows\Defender -ClassName MSFT_MpComputerStatus -ErrorAction SilentlyContinue
    if ($mpCim -and $mpCim.AntivirusEnabled) {
        $defenderAtivo = $true
    } else {
        $svcDef = Get-Service -Name 'WinDefend' -ErrorAction SilentlyContinue
        if ($svcDef -and $svcDef.Status -eq 'Running') { $defenderAtivo = $true }
    }

    if ($defenderAtivo) {
        $badgeAv = "<span class='badge badge-ok'>Windows Defender Ativo</span>"
    } else {
        Add-Achado -Categoria 'Seguranca' -Severidade 'Critico' -Penalidade 15 `
            -Titulo "Nenhum antivirus ativo detectado" `
            -CausaRaiz "Protecao em tempo real desativada, removida (Windows Lite/LTSC) ou sem antivirus de terceiros." `
            -CorrecaoSugerida "Ativar a Protecao contra Virus e Ameacas na Seguranca do Windows ou instalar solucao antivirus homologada."
        $badgeAv = "<span class='badge badge-crit'>N&atilde;o Detectado / Inativo</span>"
    }
}

$tpmCim = Get-CimInstance -Namespace root\CIMV2\Security\MicrosoftTpm -ClassName Win32_Tpm -ErrorAction SilentlyContinue
$badgeTpm = if ($tpmCim -and $tpmCim.IsEnabled_InitialValue -and $tpmCim.IsActivated_InitialValue) {
    "<span class='badge badge-ok'>Presente e Pronto (Spec $($tpmCim.SpecVersion))</span>"
} elseif ($tpmCim) {
    "<span class='badge badge-warn'>Presente (N&atilde;o Inicializado)</span>"
} else {
    "<span class='badge badge-warn'>Ausente / Desativado na BIOS</span>"
}

$blCim = Get-CimInstance -Namespace root\CIMV2\Security\MicrosoftVolumeEncryption -ClassName Win32_EncryptableVolume -ErrorAction SilentlyContinue |
    Where-Object { $_.DriveLetter -eq $env:SystemDrive } | Select-Object -First 1
$badgeBitLocker = if ($blCim -and $blCim.ProtectionStatus -eq 1) {
    "<span class='badge badge-ok'>Ativo (Protegido)</span>"
} elseif ($blCim) {
    "<span class='badge badge-warn'>Desativado</span>"
} else {
    "<span class='badge badge-warn'>Indispon&iacute;vel / N&atilde;o Suportado</span>"
}

$ultimoKb = Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 1
$textoUpdate = if ($ultimoKb -and $ultimoKb.InstalledOn) {
    "$($ultimoKb.HotFixID) em $($ultimoKb.InstalledOn.ToString('dd/MM/yyyy'))"
} else {
    'N/D'
}

# ============================================================
# 5. Rede e 3 Provedores no Brasil
# ============================================================
Write-Host '[5/6] Analisando Wi-Fi e testando 3 provedores de internet no Brasil...' -ForegroundColor Yellow

$wifiDetectado = $false
$wifiSsid      = ''
$wifiSinalPct  = 0
$wifiBanda     = ''
$wifiCanal     = ''
$wifiTaxa      = ''

try {
    $netshWlan = netsh wlan show interfaces 2>$null
    if ($netshWlan) {
        $estadoLine = ($netshWlan | Select-String '^\s*Estado\s*:|^\s*State\s*:').ToString()
        if ($estadoLine -match 'conectado|connected') {
            $wifiDetectado = $true
            $ssidLine  = ($netshWlan | Select-String '^\s*SSID\s*:').ToString()
            $sinalLine = ($netshWlan | Select-String '^\s*Sinal\s*:|^\s*Signal\s*:').ToString()
            $radioLine = ($netshWlan | Select-String 'Tipo de r|Radio type').ToString()
            $canalLine = ($netshWlan | Select-String '^\s*Canal\s*:|^\s*Channel\s*:').ToString()
            $rxLine    = ($netshWlan | Select-String 'Taxa de recep|Receive rate').ToString()

            if ($ssidLine)  { $wifiSsid  = ($ssidLine -split ':', 2)[1].Trim() }
            if ($radioLine) { $wifiBanda = ($radioLine -split ':', 2)[1].Trim() }
            if ($canalLine) { $wifiCanal = ($canalLine -split ':', 2)[1].Trim() }
            if ($rxLine)    { $wifiTaxa  = ($rxLine -split ':', 2)[1].Trim() + ' Mbps' }
            if ($sinalLine) {
                $sinalStr = ($sinalLine -split ':', 2)[1].Trim() -replace '%', ''
                [int]::TryParse($sinalStr, [ref]$wifiSinalPct) | Out-Null
            }

            if ($wifiSinalPct -gt 0 -and $wifiSinalPct -lt 55) {
                Add-Achado -Categoria 'Rede / Wi-Fi' -Severidade 'Alerta' -Penalidade 8 `
                    -Titulo "Sinal Wi-Fi fraco na rede '$wifiSsid' ($wifiSinalPct%)" `
                    -CausaRaiz "Distancia excessiva do roteador, barreiras fisicas ou interferencia no canal $wifiCanal." `
                    -CorrecaoSugerida "Aproximar o roteador, conectar na rede 5 GHz (se perto) ou instalar cabo de rede/repetidor mesh."
            }
        }
    }
} catch {}

$adaptadores = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' })
if ($adaptadores.Count -eq 0) {
    $adaptadores = @(Get-NetAdapter -ErrorAction SilentlyContinue)
}

$gatewayPrincipal = $null
$redeHtml = for ($i = 0; $i -lt $adaptadores.Count; $i++) {
    $ad    = $adaptadores[$i]
    $ipCfg = Get-NetIPConfiguration -InterfaceIndex $ad.ifIndex -ErrorAction SilentlyContinue
    $ip    = if ($ipCfg.IPv4Address) { ($ipCfg.IPv4Address.IPAddress) -join ', ' } else { 'Sem IPv4' }
    $gw    = if ($ipCfg.IPv4DefaultGateway) { ($ipCfg.IPv4DefaultGateway.NextHop) -join ', ' } else { '-' }
    if (-not $gatewayPrincipal -and $ipCfg.IPv4DefaultGateway) {
        $gatewayPrincipal = $ipCfg.IPv4DefaultGateway[0].NextHop
    }
    $dns   = if ($ipCfg.DNSServer) {
        ($ipCfg.DNSServer | Where-Object { $_.AddressFamily -eq 2 } | Select-Object -ExpandProperty ServerAddresses) -join ', '
    } else { '-' }
    if ([string]::IsNullOrWhiteSpace($dns)) { $dns = '-' }

    $mac   = if ($ad.MacAddress) { $ad.MacAddress } else { 'N/D' }
    $link  = if ($ad.LinkSpeed) { $ad.LinkSpeed } else { 'N/D' }
    $desc  = if ($ad.InterfaceDescription) { $ad.InterfaceDescription } else { '' }

    if ($ad.Status -eq 'Up' -and $ad.Name -notmatch 'Wi-Fi|Wireless|Bluetooth|Virtual|vEthernet' -and $link -match '^100 Mbps') {
        Add-Achado -Categoria 'Rede / Cabo' -Severidade 'Otimizacao' -Penalidade 4 `
            -Titulo "Placa de rede cabeada limitada a 100 Mbps ($($ad.Name))" `
            -CausaRaiz "Cabo de rede Cat5 antigo, crimpagem com mau contato em um dos pares ou porta de switch FastEthernet." `
            -CorrecaoSugerida "Testar com cabo Cat5e/Cat6 certificado para liberar negociacao Gigabit (1 Gbps)."
    }

    $wifiHtmlBloco = ''
    if ($wifiDetectado -and ($ad.Name -match 'Wi-Fi|Wireless|WLAN' -or $ad.MediaType -match '802\.11')) {
        $corSinal = if ($wifiSinalPct -ge 75) { '#16a34a' } elseif ($wifiSinalPct -ge 55) { '#d97706' } else { '#dc2626' }
        $wifiHtmlBloco = "<div style='margin-top:6px;padding:6px 8px;background:#f8fafc;border-radius:6px;border:1px solid #e2e8f0;font-size:12px;'>" +
            "<strong>Rede Wi-Fi:</strong> $(Get-HtmlEnc $wifiSsid) &bull; <strong>Sinal:</strong> <span style='color:$corSinal;font-weight:700;'>$wifiSinalPct%</span><br>" +
            "<strong>Padr&atilde;o:</strong> $(Get-HtmlEnc $wifiBanda) &bull; <strong>Canal:</strong> $(Get-HtmlEnc $wifiCanal) &bull; <strong>Link Rx:</strong> $(Get-HtmlEnc $wifiTaxa)" +
            "</div>"
    }

    $stBadge = if ($ad.Status -eq 'Up') {
        "<span class='badge badge-ok'>Conectado ($link)</span>"
    } else {
        "<span class='badge badge-crit'>$(Get-HtmlEnc $ad.Status)</span>"
    }

    "<tr><td><strong>$(Get-HtmlEnc $ad.Name)</strong><br><small style='color:#64748b;'>$(Get-HtmlEnc $desc)</small>$wifiHtmlBloco</td><td>$stBadge</td><td>$(Get-HtmlEnc $ip)<br><small style='color:#64748b;'>GW: $(Get-HtmlEnc $gw) / DNS: $(Get-HtmlEnc $dns)</small></td><td>$(Get-HtmlEnc $mac)</td></tr>"
}

if (-not $redeHtml) {
    $redeHtml = @("<tr><td colspan='4'>Nenhuma interface de rede identificada.</td></tr>")
}

$alvosBrasil = @()
if ($gatewayPrincipal) {
    $alvosBrasil += [PSCustomObject]@{ Provedor = 'Rede Local (Roteador / Gateway)'; Host = $gatewayPrincipal; Tipo = 'LAN / Wi-Fi Local' }
}
$alvosBrasil += [PSCustomObject]@{ Provedor = '1. NIC.br / Registro.br (Backbone IX.br)'; Host = 'a.dns.br'; Tipo = 'Infraestrutura Nacional BR' }
$alvosBrasil += [PSCustomObject]@{ Provedor = '2. Cloudflare Brasil (POP Sao Paulo)'; Host = '1.1.1.1'; Tipo = 'CDN / DNS Anycast BR' }
$alvosBrasil += [PSCustomObject]@{ Provedor = '3. Google Brasil / Embratel'; Host = 'google.com.br'; Tipo = 'Transito Internacional / BR' }

$provedoresFalhos = 0
$pingHtml = for ($i = 0; $i -lt $alvosBrasil.Count; $i++) {
    $alvo  = $alvosBrasil[$i]
    $pings = @(Test-Connection -ComputerName $alvo.Host -Count 3 -ErrorAction SilentlyContinue)
    if ($pings.Count -gt 0) {
        $tempos  = @()
        for ($k = 0; $k -lt $pings.Count; $k++) {
            $tempos += [double]$pings[$k].ResponseTime
        }
        $mediaMs = [math]::Round(($tempos | Measure-Object -Average).Average, 0)
        $minMs   = ($tempos | Measure-Object -Minimum).Minimum
        $maxMs   = ($tempos | Measure-Object -Maximum).Maximum
        $jitter  = [math]::Round($maxMs - $minMs, 0)
        $perda   = [math]::Round(((3 - $pings.Count) / 3) * 100, 0)

        $badgePing = if ($mediaMs -le 65 -and $perda -eq 0) {
            "<span class='badge badge-ok'>Excelente (${mediaMs} ms)</span>"
        } elseif ($mediaMs -le 150 -and $perda -eq 0) {
            "<span class='badge badge-warn'>Est&aacute;vel / Moderado (${mediaMs} ms)</span>"
        } else {
            "<span class='badge badge-crit'>Inst&aacute;vel (${mediaMs} ms / Perda ${perda}%)</span>"
        }
        "<tr><td><strong>$(Get-HtmlEnc $alvo.Provedor)</strong><br><small style='color:#64748b;'>$(Get-HtmlEnc $alvo.Tipo)</small></td><td>$(Get-HtmlEnc $alvo.Host)</td><td>${mediaMs} ms <small style='color:#64748b;'>(Jitter: ${jitter} ms / Perda: ${perda}%)</small></td><td>$badgePing</td></tr>"
    } else {
        if ($alvo.Tipo -ne 'LAN / Wi-Fi Local') { $provedoresFalhos++ }
        "<tr><td><strong>$(Get-HtmlEnc $alvo.Provedor)</strong><br><small style='color:#64748b;'>$(Get-HtmlEnc $alvo.Tipo)</small></td><td>$(Get-HtmlEnc $alvo.Host)</td><td>-</td><td><span class='badge badge-crit'>Sem Resposta / Bloqueado</span></td></tr>"
    }
}

if ($provedoresFalhos -ge 2) {
    Add-Achado -Categoria 'Rede / Internet' -Severidade 'Critico' -Penalidade 15 `
        -Titulo "Falha de conectividade em $provedoresFalhos de 3 provedores brasileiros" `
        -CausaRaiz "Sem rota para internet, DNS mal configurado ou bloqueio de firewall/operadora." `
        -CorrecaoSugerida "Testar DNS manual (1.1.1.1 / 8.8.8.8), reiniciar ONT/roteador e verificar status do link com a operadora."
}

$ipPublicoTexto  = 'Sem acesso externo'
$velocidadeTexto = 'N/D'
$mbpsMedido      = 0
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $ipInfo = Invoke-RestMethod -Uri 'https://ipinfo.io/json' -TimeoutSec 4 -ErrorAction Stop
    if ($ipInfo.ip) {
        $org = if ($ipInfo.org) { " ($($ipInfo.org))" } else { '' }
        $loc = if ($ipInfo.city) { " - $($ipInfo.city)/$($ipInfo.region)" } else { '' }
        $ipPublicoTexto = "$($ipInfo.ip)$org$loc"
    }
} catch {
    try {
        $ipSimples = (Invoke-WebRequest -Uri 'https://api.ipify.org' -UseBasicParsing -TimeoutSec 4 -ErrorAction Stop).Content.Trim()
        if ($ipSimples) { $ipPublicoTexto = $ipSimples }
    } catch {}
}

try {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $testeDl = Invoke-WebRequest -Uri 'https://speed.cloudflare.com/__down?bytes=5000000' -UseBasicParsing -TimeoutSec 6 -ErrorAction Stop
    $sw.Stop()
    if ($testeDl.Content.Length -gt 0 -and $sw.Elapsed.TotalSeconds -gt 0) {
        $megabits = ($testeDl.Content.Length * 8) / 1000000
        $mbpsMedido = [math]::Round($megabits / $sw.Elapsed.TotalSeconds, 1)
        $velocidadeTexto = "$mbpsMedido Mbps (amostra 5 MB via Cloudflare SP)"
    }
} catch {
    $velocidadeTexto = 'Indisponivel / Bloqueado pelo Firewall'
}

# ============================================================
# 6. Softwares e Relatorios
# ============================================================
Write-Host '[6/6] Consolidando plano de correcao, softwares e salvando HTML + JSON...' -ForegroundColor Yellow

$regPaths = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
)
$softwares = @(Get-ItemProperty $regPaths -ErrorAction SilentlyContinue |
    Where-Object { $_.DisplayName -and -not $_.SystemComponent } |
    Select-Object DisplayName, DisplayVersion, Publisher |
    Sort-Object DisplayName, DisplayVersion -Unique)

$softHtml = for ($i = 0; $i -lt $softwares.Count; $i++) {
    $s = $softwares[$i]
    "<tr><td><strong>$(Get-HtmlEnc $s.DisplayName)</strong></td><td>$(Get-HtmlEnc $s.DisplayVersion)</td><td>$(Get-HtmlEnc $s.Publisher)</td></tr>"
}

$corScore = if ($scoreGeral -ge 85) { '#16a34a' } elseif ($scoreGeral -ge 65) { '#d97706' } else { '#dc2626' }
$statusScoreTexto = if ($scoreGeral -ge 85) {
    'Excelente (Sem anomalias graves)'
} elseif ($scoreGeral -ge 65) {
    'Aten&ccedil;&atilde;o (Manuten&ccedil;&atilde;o preventiva recomendada)'
} else {
    'Cr&iacute;tico (Risco de parada ou perda de dados)'
}

$achadosHtml = if ($achadosOcultos.Count -gt 0) {
    for ($i = 0; $i -lt $achadosOcultos.Count; $i++) {
        $ac = $achadosOcultos[$i]
        $bClass = switch ($ac.Severidade) {
            'Critico'    { 'badge-crit' }
            'Alerta'     { 'badge-warn' }
            default      { 'badge-ok' }
        }
        "<tr>" +
        "<td><span class='badge $bClass'>$(Get-HtmlEnc $ac.Severidade) (-$($ac.Penalidade) pts)</span><br><small style='color:#64748b;font-weight:600;'>$(Get-HtmlEnc $ac.Categoria)</small></td>" +
        "<td><strong>$(Get-HtmlEnc $ac.Titulo)</strong><br><small style='color:#475569;'><strong>Causa prov&aacute;vel:</strong> $(Get-HtmlEnc $ac.CausaRaiz)</small></td>" +
        "<td style='background:#f8fafc;'><small style='color:#0f2942;'><strong>A&ccedil;&atilde;o sugerida:</strong> $(Get-HtmlEnc $ac.CorrecaoSugerida)</small></td>" +
        "</tr>"
    }
} else {
    @("<tr><td colspan='3'><span class='badge badge-ok'>100% Saud&aacute;vel</span> Nenhum problema oculto, gargalo ou falha de bancada detectada nos componentes auditados.</td></tr>")
}

$timestampArq = Get-Date -Format 'yyyyMMdd-HHmmss'
$dataFmt      = Get-Date -Format 'dd/MM/yyyy HH:mm:ss'
$compEnc      = Get-HtmlEnc $env:COMPUTERNAME
$arquivoHtml  = Join-Path $PastaRelatorios "Robo-LR-Diagnostico-$env:COMPUTERNAME-$timestampArq.html"
$arquivoJson  = Join-Path $PastaRelatorios "Robo-LR-Diagnostico-$env:COMPUTERNAME-$timestampArq.json"

try {
    $telemetriaObj = [PSCustomObject]@{
        VersaoModulo      = $Versao
        DataColeta        = (Get-Date).ToString('o')
        Equipamento       = $env:COMPUTERNAME
        TipoChassi        = $tipoEquipamento
        Fabricante        = $fabricante
        Modelo            = $modelo
        Serial            = $serial
        Sistema           = $os.Caption
        Build             = $os.BuildNumber
        Uptime            = $uptimeTexto
        Cpu               = $cpuNome
        RamTotalGB        = $ramTotalGB
        ModulosRam        = $mems.Count
        PlanoEnergia      = $planoAtivoTexto
        EventosBsod30d    = $qtdBsod
        EventosKernelPwr  = $qtdKernelPower
        DispositivosErro  = $dispComErro.Count
        ItensStartup      = $startupItens.Count
        TempPastaGB       = $tempTamanhoGB
        WifiConectado     = $wifiDetectado
        WifiSsid          = $wifiSsid
        WifiSinalPct      = $wifiSinalPct
        IpPublico         = $ipPublicoTexto
        VelocidadeMbps    = $mbpsMedido
        HealthScore       = $scoreGeral
        TotalSoftwares    = $softwares.Count
        Diagnosticos      = $achadosOcultos
    }
    $telemetriaObj | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $arquivoJson -Encoding UTF8
} catch {}

$kpiHtml = @"
    <div class="kpi-card">
        <div class="kpi-label">Health Score Geral</div>
        <div class="kpi-value" style="color:$corScore;">$scoreGeral / 100</div>
        <div class="kpi-sub">$statusScoreTexto</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">Ativo ($(Get-HtmlEnc $tipoEquipamento))</div>
        <div class="kpi-value">$compEnc</div>
        <div class="kpi-sub">S/N: $(Get-HtmlEnc $serial)</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">Processador &amp; RAM</div>
        <div class="kpi-value">$ramTotalGB GB RAM</div>
        <div class="kpi-sub">$cpuCores</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">Estabilidade (30 dias)</div>
        <div class="kpi-value">$qtdBsod BSOD / $($dispComErro.Count) Drivers</div>
        <div class="kpi-sub">Uptime: $(Get-HtmlEnc $uptimeTexto)</div>
    </div>
"@

$corpoHtml = @"
    <div class="section">
        <h2>1. Diagn&oacute;stico de Bancada &amp; Plano de Corre&ccedil;&atilde;o Sugerido ($scoreGeral/100)</h2>
        <p style="font-size:12.5px;color:#64748b;margin-top:-8px;margin-bottom:12px;">Modo Auditoria (Somente Leitura): nenhuma altera&ccedil;&atilde;o foi executada automaticamente no sistema.</p>
        <table>
            <thead><tr><th style="width:155px;">Severidade</th><th style="width:42%;">Problema &amp; Causa Prov&aacute;vel</th><th>Corre&ccedil;&atilde;o Recomendada ao T&eacute;cnico</th></tr></thead>
            <tbody>$($achadosHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>2. Identifica&ccedil;&atilde;o Geral, Chassi &amp; Sensores</h2>
        <table>
            <tbody>
                <tr><td style="width:230px;"><strong>Tipo de Equipamento</strong></td><td>$(Get-HtmlEnc $tipoEquipamento)</td></tr>
                <tr><td><strong>Fabricante / Modelo</strong></td><td>$(Get-HtmlEnc "$fabricante - $modelo")</td></tr>
                <tr><td><strong>N&uacute;mero de S&eacute;rie (Service Tag)</strong></td><td>$(Get-HtmlEnc $serial)</td></tr>
                <tr><td><strong>Placa-M&atilde;e / BIOS</strong></td><td>$(Get-HtmlEnc "$placaMae (BIOS: $biosVer)")</td></tr>
                <tr><td><strong>Processador (CPU)</strong></td><td>$(Get-HtmlEnc "$cpuNome ($cpuCores)")</td></tr>
                <tr><td><strong>Temperatura Sensor Placa/CPU</strong></td><td>$(Get-HtmlEnc $tempCpuTexto)</td></tr>
                $bateriaHtml
                <tr><td><strong>Plano de Energia Ativo</strong></td><td>$(Get-HtmlEnc $planoAtivoTexto) &bull; Startup: $($startupItens.Count) itens &bull; Temp: $tempTamanhoGB GB</td></tr>
                <tr><td><strong>Dom&iacute;nio / Usu&aacute;rio Logado</strong></td><td>$(Get-HtmlEnc $cs.Domain) &bull; $(Get-HtmlEnc $env:USERNAME)</td></tr>
                <tr><td><strong>Placa de V&iacute;deo (GPU)</strong></td><td>$(Get-HtmlEnc $gpuNome)</td></tr>
            </tbody>
        </table>
    </div>

    <div class="section">
        <h2>3. Sa&uacute;de de Armazenamento SMART (Atributos Brutos + Logs Kernel)</h2>
        <table>
            <thead><tr><th>Unidade F&iacute;sica</th><th>Tipo / Barramento</th><th>Capacidade</th><th>Temp.</th><th>Horas Uso</th><th>Erros / Setores</th><th>Status SMART</th></tr></thead>
            <tbody>$($discosHtml -join "`n")</tbody>
        </table>
        <br>
        <table>
            <thead><tr><th>Volume</th><th>R&oacute;tulo</th><th>Tamanho Total</th><th>Espa&ccedil;o Dispon&iacute;vel</th></tr></thead>
            <tbody>$($volsHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>4. Mem&oacute;ria RAM Instalada (Slots F&iacute;sicos)</h2>
        <table>
            <thead><tr><th>Slot</th><th>Capacidade</th><th>Frequ&ecirc;ncia</th><th>Fabricante</th><th>Part Number</th></tr></thead>
            <tbody>$($pentesRamHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>5. Placas de Rede, Sinal Wi-Fi &amp; Configura&ccedil;&atilde;o IP</h2>
        <table>
            <thead><tr><th>Adaptador / Detalhes Wi-Fi</th><th>Status / Link</th><th>Endere&ccedil;amento IP</th><th>Endere&ccedil;o MAC</th></tr></thead>
            <tbody>$($redeHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>6. Teste de Conectividade (3 Provedores no Brasil)</h2>
        <table>
            <tbody>
                <tr><td style="width:230px;"><strong>IP P&uacute;blico / Operadora</strong></td><td>$(Get-HtmlEnc $ipPublicoTexto)</td></tr>
                <tr><td><strong>Velocidade de Download (BR)</strong></td><td>$(Get-HtmlEnc $velocidadeTexto)</td></tr>
            </tbody>
        </table>
        <br>
        <table>
            <thead><tr><th>Provedor / Backbone Testado</th><th>Servidor</th><th>Lat&ecirc;ncia / Jitter / Perda</th><th>Status</th></tr></thead>
            <tbody>$($pingHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>7. Seguran&ccedil;a, Licenciamento &amp; Atualiza&ccedil;&otilde;es</h2>
        <table>
            <tbody>
                <tr><td style="width:230px;"><strong>Ativa&ccedil;&atilde;o do Windows</strong></td><td>$badgeAtivacao</td></tr>
                <tr><td><strong>Antiv&iacute;rus / Endpoint</strong></td><td>$badgeAv</td></tr>
                <tr><td><strong>Criptografia BitLocker (C:)</strong></td><td>$badgeBitLocker</td></tr>
                <tr><td><strong>Chip de Seguran&ccedil;a (TPM)</strong></td><td>$badgeTpm</td></tr>
                <tr><td><strong>&Uacute;ltimo Windows Update</strong></td><td>$(Get-HtmlEnc $textoUpdate)</td></tr>
            </tbody>
        </table>
    </div>

    <div class="section">
        <h2>8. Softwares Instalados ($($softwares.Count) programas)</h2>
        <table>
            <thead><tr><th>Programa</th><th style="width:150px;">Vers&atilde;o</th><th style="width:260px;">Fabricante</th></tr></thead>
            <tbody>$($softHtml -join "`n")</tbody>
        </table>
    </div>
"@

if (Get-Command Get-RoboHtmlShell -ErrorAction SilentlyContinue) {
    $tituloRel    = "ROBO LR TECNOLOGIA - DIAGNOSTICO DE BANCADA E AUDITORIA"
    $subtituloRel = "Ativo: <strong>$compEnc</strong> &bull; Health Score: <strong>$scoreGeral/100</strong> &bull; Coletado em: $dataFmt"
    $rodapeRel    = "Rob&ocirc; LR Tecnologia &bull; M&oacute;dulo de Diagn&oacute;stico &amp; Auditoria v$Versao"

    $htmlFinal = Get-RoboHtmlShell `
        -TituloRelatorio $tituloRel `
        -SubtituloRelatorio $subtituloRel `
        -KpiHtml $kpiHtml `
        -CorpoHtml $corpoHtml `
        -RodapeExtra $rodapeRel
} else {
    $logoSrc = Get-LogoUri
    $htmlFinal = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8"><title>Diagn&oacute;stico - $compEnc</title>
<style>
body{font-family:'Segoe UI',sans-serif;background:#f1f5f9;color:#1e293b;margin:0;padding:24px}
.container{max-width:1140px;margin:0 auto}
.header{background:linear-gradient(135deg,#0f2942 0%,#1e40af 100%);color:#fff;padding:22px 28px;border-radius:12px;display:flex;justify-content:space-between;align-items:center}
.header-brand{display:flex;align-items:center;gap:18px}
.logo-box{background:#fff;padding:8px 12px;border-radius:10px}
.logo-box img{max-height:48px;max-width:160px;display:block}
.kpi-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:16px;margin:20px 0}
.kpi-card,.section{background:#fff;padding:20px;border-radius:10px;border:1px solid #e2e8f0;margin-bottom:18px}
.kpi-label{font-size:12px;color:#64748b;font-weight:600;text-transform:uppercase}
.kpi-value{font-size:21px;font-weight:700;color:#0f2942;margin-top:6px}
.kpi-sub{font-size:12px;color:#64748b;margin-top:4px}
table{width:100%;border-collapse:collapse;font-size:13.5px}
th{text-align:left;padding:10px;background:#f8fafc;color:#64748b;border-bottom:1px solid #e2e8f0}
td{padding:10px;border-bottom:1px solid #e2e8f0;vertical-align:top}
.badge{display:inline-block;padding:3px 9px;border-radius:999px;font-size:11px;font-weight:700}
.badge-ok{background:#dcfce7;color:#166534}
.badge-warn{background:#fef3c7;color:#92400e}
.badge-crit{background:#fee2e2;color:#991b1b}
.btn-print{background:rgba(255,255,255,0.15);color:#fff;border:1px solid rgba(255,255,255,0.3);padding:9px 16px;border-radius:8px;cursor:pointer}
.footer{text-align:center;font-size:12px;color:#64748b;margin-top:24px}
@media print{.btn-print{display:none}}
</style></head><body><div class="container">
<div class="header"><div class="header-brand"><div class="logo-box"><img src="$logoSrc" alt="LR Tecnologia"></div>
<div><h1>ROB&Ocirc; LR TECNOLOGIA &bull; DIAGN&Oacute;STICO DE BANCADA E AUDITORIA</h1><p>Ativo: <strong>$compEnc</strong> &bull; Health Score: <strong>$scoreGeral/100</strong> &bull; Coletado em: $dataFmt</p></div></div>
<button class="btn-print" onclick="window.print()">Imprimir / Salvar PDF</button></div>
<div class="kpi-grid">$kpiHtml</div>$corpoHtml
<div class="footer">Rob&ocirc; LR Tecnologia &bull; M&oacute;dulo de Diagn&oacute;stico &amp; Auditoria v$Versao</div>
</div></body></html>
"@
}

Set-Content -LiteralPath $arquivoHtml -Value $htmlFinal -Encoding UTF8
Write-Host "Relatorio HTML salvo em: $arquivoHtml" -ForegroundColor Green
Write-Host "Telemetria JSON salva em: $arquivoJson" -ForegroundColor Cyan

if (-not $NaoAbrirRelatorio -and (Test-Path -LiteralPath $arquivoHtml)) {
    try { Start-Process -FilePath $arquivoHtml } catch {}
}

if (-not $SemPausaFinal) {
    Write-Host ''
    Write-Host 'Pressione qualquer tecla para voltar...' -ForegroundColor DarkGray
    try { [void][Console]::ReadKey($true) } catch {}
}
'@

$destino = "$env:USERPROFILE\Desktop\Inventario-Bancada.ps1"
Set-Content -LiteralPath $destino -Value $codigo -Encoding UTF8
Write-Host "Arquivo salvo limpo em: $destino" -ForegroundColor Green
