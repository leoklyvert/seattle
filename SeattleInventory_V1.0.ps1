# ============================================================
# ROBO LR TECNOLOGIA
# Modulo: Inventario Completo & Auditoria de Ativos
# Versao 2.1.0 (Identidade Visual Robo LR Tecnologia)
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$SemPausaFinal,
    [switch]$NaoAbrirRelatorio
)

$ErrorActionPreference = 'Continue';
$ProgressPreference = 'SilentlyContinue';
$Versao = '2.1.0';
$LogoUrlFallback = 'https://raw.githubusercontent.com/leoklyvert/seattle/main/Logomarca/Nova%20Logomarca.png';

$PastaBase = Join-Path $env:ProgramData 'LR Tecnologia\Robo\Inventario';
$PastaRelatorios = if (-not [string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory
} else {
    Join-Path $PastaBase 'Relatorios'
};

foreach ($p in @($PastaBase, $PastaRelatorios)) {
    if (-not (Test-Path -LiteralPath $p)) { New-Item -Path $p -ItemType Directory -Force | Out-Null; }
}

# Importa biblioteca visual Robo-UI.ps1 se existir na mesma pasta
$UiLibPath = Join-Path $PSScriptRoot 'Robo-UI.ps1';
if (Test-Path -LiteralPath $UiLibPath) { . $UiLibPath; }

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
        $resp = Invoke-WebRequest -Uri $LogoUrlFallback -UseBasicParsing -TimeoutSec 5 -ErrorAction Stop;
        if ($resp.Content -and $resp.Content.Length -gt 0) {
            return "data:image/png;base64,$([Convert]::ToBase64String($resp.Content))";
        }
    } catch {}
    return $LogoUrlFallback;
}

Clear-Host;
Write-Host '';
Write-Host '================================================================================' -ForegroundColor Cyan;
Write-Host "         ROBO LR TECNOLOGIA - INVENTARIO & AUDITORIA DE ATIVOS v$Versao" -ForegroundColor Cyan;
Write-Host '================================================================================' -ForegroundColor Cyan;
Write-Host '[1/4] Coletando hardware, armazenamento e perifericos...' -ForegroundColor Yellow;

# ============================================================
# 1. Hardware, Sistema e Perifericos
# ============================================================
$cs    = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue;
$bios  = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue;
$bb    = Get-CimInstance Win32_BaseBoard -ErrorAction SilentlyContinue;
$os    = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue;
$cpus  = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue);
$mems  = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue);
$gpus  = @(Get-CimInstance Win32_VideoController -ErrorAction SilentlyContinue);
$disks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue);
$vols  = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and $_.DriveType -eq 'Fixed' });

$fabricante = if ($cs.Manufacturer) { $cs.Manufacturer } else { 'N/D' };
$modelo     = if ($cs.Model) { $cs.Model } else { 'N/D' };
$serial     = if ($bios.SerialNumber) { $bios.SerialNumber } else { 'N/D' };
$placaMae   = "$($bb.Manufacturer) $($bb.Product)".Trim();
$biosVer    = "$($bios.SMBIOSBIOSVersion)".Trim();

# Tempo ligado (Uptime)
$uptimeTexto = 'N/D';
if ($os.LastBootUpTime) {
    $span = (Get-Date) - $os.LastBootUpTime;
    $uptimeTexto = "$($span.Days)d $($span.Hours)h $($span.Minutes)m";
}

# Processadores (suporte a 1 ou mais processadores fisicos)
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

$ramTotalGB = [math]::Round($cs.TotalPhysicalMemory / 1GB, 1);
$pentesRamHtml = foreach ($m in $mems) {
    $cap = [math]::Round($m.Capacity / 1GB, 0);
    $vel = if ($m.ConfiguredClockSpeed) { "$($m.ConfiguredClockSpeed) MHz" } else { "$($m.Speed) MHz" };
    "<tr><td>$(Get-HtmlEnc $m.DeviceLocator)</td><td>${cap} GB</td><td>$vel</td><td>$(Get-HtmlEnc $m.Manufacturer)</td><td>$(Get-HtmlEnc $m.PartNumber)</td></tr>";
}

$discosHtml = foreach ($d in $disks) {
    $tam = [math]::Round($d.Size / 1GB, 0);
    $saudeBadge = if ($d.HealthStatus -eq 'Healthy') { "<span class='badge badge-ok'>Saud&aacute;vel</span>" } else { "<span class='badge badge-crit'>$(Get-HtmlEnc $d.HealthStatus)</span>" };
    "<tr><td><strong>$(Get-HtmlEnc $d.FriendlyName)</strong></td><td>$(Get-HtmlEnc $d.MediaType) ($(Get-HtmlEnc $d.BusType))</td><td>${tam} GB</td><td>$saudeBadge</td></tr>";
}

$volsHtml = foreach ($v in $vols) {
    $tot = [math]::Round($v.Size / 1GB, 1);
    $liv = [math]::Round($v.SizeRemaining / 1GB, 1);
    $pct = if ($v.Size -gt 0) { [math]::Round(($v.SizeRemaining / $v.Size) * 100, 1) } else { 0 };
    "<tr><td><strong>$($v.DriveLetter):</strong></td><td>$(Get-HtmlEnc $v.FileSystemLabel)</td><td>${tot} GB</td><td>${liv} GB ($pct% livre)</td></tr>";
}

$gpuNome = ($gpus | ForEach-Object { $_.Name }) -join ' | ';

# Monitores Conectados (WMI MonitorID)
$monitoresWmi = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction SilentlyContinue);
$monitoresHtml = foreach ($mon in $monitoresWmi) {
    $mFab = if ($mon.ManufacturerName) { ([System.Text.Encoding]::ASCII.GetString($mon.ManufacturerName) -replace "`0", '').Trim() } else { 'N/D' };
    $mMod = if ($mon.UserFriendlyName) { ([System.Text.Encoding]::ASCII.GetString($mon.UserFriendlyName) -replace "`0", '').Trim() } else { 'Monitor Generico' };
    $mSer = if ($mon.SerialNumberID)   { ([System.Text.Encoding]::ASCII.GetString($mon.SerialNumberID) -replace "`0", '').Trim() } else { 'N/D' };
    "<tr><td><strong>$(Get-HtmlEnc $mMod)</strong></td><td>$(Get-HtmlEnc $mFab)</td><td>$(Get-HtmlEnc $mSer)</td></tr>";
}
if (-not $monitoresHtml) {
    $monitoresHtml = @("<tr><td colspan='3'>Nenhum monitor externo ou EDID detectado (acesso remoto/VM).</td></tr>");
}

# Impressoras Instaladas
$impressoras = @(Get-CimInstance Win32_Printer -ErrorAction SilentlyContinue);
$impHtml = foreach ($imp in $impressoras) {
    $padraoTag = if ($imp.Default) { " <span class='badge badge-ok'>Padr&atilde;o</span>" } else { "" };
    $porta = if ($imp.PortName) { $imp.PortName } else { 'N/D' };
    $drv   = if ($imp.DriverName) { $imp.DriverName } else { 'N/D' };
    "<tr><td><strong>$(Get-HtmlEnc $imp.Name)</strong>$padraoTag</td><td>$(Get-HtmlEnc $porta)</td><td>$(Get-HtmlEnc $drv)</td></tr>";
}
if (-not $impHtml) {
    $impHtml = @("<tr><td colspan='3'>Nenhuma impressora instalada.</td></tr>");
}

# ============================================================
# 2. Seguranca, Licenciamento e Atualizacoes
# ============================================================
Write-Host '[2/4] Verificando seguranca, ativacao, BitLocker e TPM...' -ForegroundColor Yellow;

# Ativacao do Windows
$licencaWin = Get-CimInstance SoftwareLicensingProduct -ErrorAction SilentlyContinue |
    Where-Object { $_.ApplicationID -eq '55c92734-d682-4d71-983e-d6ec3f16059f' -and $_.PartialProductKey } |
    Select-Object -First 1;
$badgeAtivacao = if ($licencaWin -and $licencaWin.LicenseStatus -eq 1) {
    "<span class='badge badge-ok'>Ativado (Final $($licencaWin.PartialProductKey))</span>"
} elseif ($licencaWin) {
    "<span class='badge badge-warn'>N&atilde;o Ativado (Status $($licencaWin.LicenseStatus))</span>"
} else {
    "<span class='badge badge-warn'>N&atilde;o Identificado</span>"
};

# Windows Defender / Antivirus
$avProdutos = @(Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction SilentlyContinue);
if ($avProdutos.Count -gt 0) {
    $nomesAv = ($avProdutos | ForEach-Object { $_.displayName }) -join ', ';
    $badgeAv = "<span class='badge badge-ok'>$(Get-HtmlEnc $nomesAv)</span>";
} else {
    $mp = Get-MpComputerStatus -ErrorAction SilentlyContinue;
    if ($mp -and $mp.AntivirusEnabled) {
        $badgeAv = "<span class='badge badge-ok'>Windows Defender Ativo</span>";
    } else {
        $badgeAv = "<span class='badge badge-warn'>N&atilde;o Detectado / Servidor</span>";
    }
}

# TPM
$tpm = Get-Tpm -ErrorAction SilentlyContinue;
$badgeTpm = if ($tpm -and $tpm.TpmPresent -and $tpm.TpmReady) {
    "<span class='badge badge-ok'>Presente e Pronto</span>"
} elseif ($tpm -and $tpm.TpmPresent) {
    "<span class='badge badge-warn'>Presente (N&atilde;o Inicializado)</span>"
} else {
    "<span class='badge badge-crit'>Ausente / Desativado</span>"
};

# BitLocker (Unidade C:)
$blVol = Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction SilentlyContinue;
$badgeBitLocker = if ($blVol -and $blVol.ProtectionStatus -eq 'On') {
    "<span class='badge badge-ok'>Ativo ($($blVol.EncryptionMethod))</span>"
} elseif ($blVol) {
    "<span class='badge badge-warn'>Desativado ($($blVol.VolumeStatus))</span>"
} else {
    "<span class='badge badge-warn'>Indispon&iacute;vel / Sem Permissão</span>"
};

# Ultimo Windows Update (HotFix)
$ultimoKb = Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 1;
$textoUpdate = if ($ultimoKb -and $ultimoKb.InstalledOn) {
    "$($ultimoKb.HotFixID) em $($ultimoKb.InstalledOn.ToString('dd/MM/yyyy'))"
} else {
    'N/D'
};

# ============================================================
# 3. Placas de Rede, Wi-Fi e Testes de Internet
# ============================================================
Write-Host '[3/4] Analisando placas de rede e executando testes de internet...' -ForegroundColor Yellow;

# Dados Wi-Fi (se houver conexao sem fio ativa)
$wifiInfoTexto = '';
try {
    $netshWlan = netsh wlan show interfaces 2>$null;
    if ($netshWlan) {
        $ssidLine  = ($netshWlan | Select-String '^\s*SSID\s*:').ToString();
        $sinalLine = ($netshWlan | Select-String '^\s*Sinal\s*:|^\s*Signal\s*:').ToString();
        if ($ssidLine) {
            $ssidVal  = ($ssidLine -split ':', 2)[1].Trim();
            $sinalVal = if ($sinalLine) { ($sinalLine -split ':', 2)[1].Trim() } else { '' };
            if ($ssidVal) {
                $wifiInfoTexto = " | Wi-Fi: $ssidVal ($sinalVal)";
            }
        }
    }
} catch {}

$adaptadores = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' });
if ($adaptadores.Count -eq 0) {
    $adaptadores = @(Get-NetAdapter -ErrorAction SilentlyContinue);
}

$gatewayPrincipal = $null;
$redeHtml = foreach ($ad in $adaptadores) {
    $ipCfg = Get-NetIPConfiguration -InterfaceIndex $ad.ifIndex -ErrorAction SilentlyContinue;
    $ip    = if ($ipCfg.IPv4Address) { ($ipCfg.IPv4Address.IPAddress) -join ', ' } else { 'Sem IPv4' };
    $gw    = if ($ipCfg.IPv4DefaultGateway) { ($ipCfg.IPv4DefaultGateway.NextHop) -join ', ' } else { '-' };
    if (-not $gatewayPrincipal -and $ipCfg.IPv4DefaultGateway) {
        $gatewayPrincipal = $ipCfg.IPv4DefaultGateway[0].NextHop;
    }
    $dns   = if ($ipCfg.DNSServer) {
        ($ipCfg.DNSServer | Where-Object { $_.AddressFamily -eq 2 } | Select-Object -ExpandProperty ServerAddresses) -join ', '
    } else { '-' };
    if ([string]::IsNullOrWhiteSpace($dns)) { $dns = '-'; }

    $mac   = if ($ad.MacAddress) { $ad.MacAddress } else { 'N/D' };
    $link  = if ($ad.LinkSpeed) { $ad.LinkSpeed } else { 'N/D' };
    $desc  = if ($ad.InterfaceDescription) { $ad.InterfaceDescription } else { '' };
    $extraWifi = if ($ad.Name -match 'Wi-Fi|Wireless' -and $wifiInfoTexto) { $wifiInfoTexto } else { '' };

    $stBadge = if ($ad.Status -eq 'Up') {
        "<span class='badge badge-ok'>Conectado ($link)</span>"
    } else {
        "<span class='badge badge-crit'>$(Get-HtmlEnc $ad.Status)</span>"
    };

    "<tr><td><strong>$(Get-HtmlEnc $ad.Name)</strong><br><small style='color:#64748b;'>$(Get-HtmlEnc "$desc$extraWifi")</small></td><td>$stBadge</td><td>$(Get-HtmlEnc $ip)<br><small style='color:#64748b;'>GW: $(Get-HtmlEnc $gw) | DNS: $(Get-HtmlEnc $dns)</small></td><td>$(Get-HtmlEnc $mac)</td></tr>";
}

if (-not $redeHtml) {
    $redeHtml = @("<tr><td colspan='4'>Nenhuma interface de rede identificada.</td></tr>");
}

# Testes de Ping
$alvosTeste = @();
if ($gatewayPrincipal) {
    $alvosTeste += [PSCustomObject]@{ Nome = 'Gateway Local (Roteador)'; Host = $gatewayPrincipal };
}
$alvosTeste += [PSCustomObject]@{ Nome = 'Cloudflare DNS'; Host = '1.1.1.1' };
$alvosTeste += [PSCustomObject]@{ Nome = 'Google DNS'; Host = '8.8.8.8' };
$alvosTeste += [PSCustomObject]@{ Nome = 'Resolucao DNS / Web (GitHub)'; Host = 'github.com' };

$pingHtml = foreach ($alvo in $alvosTeste) {
    $pings = @(Test-Connection -ComputerName $alvo.Host -Count 2 -ErrorAction SilentlyContinue);
    if ($pings.Count -gt 0) {
        $mediaMs = [math]::Round(($pings | Measure-Object -Property ResponseTime -Average).Average, 0);
        $badgePing = if ($mediaMs -le 80) {
            "<span class='badge badge-ok'>Online (${mediaMs} ms)</span>"
        } elseif ($mediaMs -le 200) {
            "<span class='badge badge-warn'>Lat&ecirc;ncia Alta (${mediaMs} ms)</span>"
        } else {
            "<span class='badge badge-crit'>Lento (${mediaMs} ms)</span>"
        };
        "<tr><td><strong>$(Get-HtmlEnc $alvo.Nome)</strong></td><td>$(Get-HtmlEnc $alvo.Host)</td><td>$badgePing</td></tr>";
    } else {
        "<tr><td><strong>$(Get-HtmlEnc $alvo.Nome)</strong></td><td>$(Get-HtmlEnc $alvo.Host)</td><td><span class='badge badge-crit'>Sem Resposta / Bloqueado</span></td></tr>";
    }
}

# IP Publico e Teste Rapido de Download
$ipPublicoTexto = 'Sem acesso externo';
$velocidadeTexto = 'N/D';
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;
    $ipInfo = Invoke-RestMethod -Uri 'https://ipinfo.io/json' -TimeoutSec 4 -ErrorAction Stop;
    if ($ipInfo.ip) {
        $org = if ($ipInfo.org) { " ($($ipInfo.org))" } else { '' };
        $loc = if ($ipInfo.city) { " - $($ipInfo.city)/$($ipInfo.region)" } else { '' };
        $ipPublicoTexto = "$($ipInfo.ip)$org$loc";
    }
} catch {
    try {
        $ipSimples = (Invoke-WebRequest -Uri 'https://api.ipify.org' -UseBasicParsing -TimeoutSec 4 -ErrorAction Stop).Content.Trim();
        if ($ipSimples) { $ipPublicoTexto = $ipSimples; }
    } catch {}
}

try {
    $sw = [System.Diagnostics.Stopwatch]::StartNew();
    $testeDl = Invoke-WebRequest -Uri 'https://speed.cloudflare.com/__down?bytes=5000000' -UseBasicParsing -TimeoutSec 6 -ErrorAction Stop;
    $sw.Stop();
    if ($testeDl.Content.Length -gt 0 -and $sw.Elapsed.TotalSeconds -gt 0) {
        $megabits = ($testeDl.Content.Length * 8) / 1000000;
        $mbps = [math]::Round($megabits / $sw.Elapsed.TotalSeconds, 1);
        $velocidadeTexto = "$mbps Mbps (amostra 5 MB)";
    }
} catch {
    $velocidadeTexto = 'Indisponivel / Bloqueado pelo Firewall';
}

# ============================================================
# 4. Softwares Instalados (64 bits, 32 bits e Usuario Atual)
# ============================================================
Write-Host '[4/4] Listando softwares instalados e montando relatorio...' -ForegroundColor Yellow;

$regPaths = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
);
$softwares = @(Get-ItemProperty $regPaths -ErrorAction SilentlyContinue |
    Where-Object { $_.DisplayName -and -not $_.SystemComponent } |
    Select-Object DisplayName, DisplayVersion, Publisher |
    Sort-Object DisplayName, DisplayVersion -Unique);

$softHtml = foreach ($s in $softwares) {
    "<tr><td><strong>$(Get-HtmlEnc $s.DisplayName)</strong></td><td>$(Get-HtmlEnc $s.DisplayVersion)</td><td>$(Get-HtmlEnc $s.Publisher)</td></tr>";
}

# Montagem HTML
$dataFmt = Get-Date -Format 'dd/MM/yyyy HH:mm:ss';
$compEnc = Get-HtmlEnc $env:COMPUTERNAME;
$arquivoHtml = Join-Path $PastaRelatorios "Robo-LR-Inventario-$env:COMPUTERNAME-$(Get-Date -Format 'yyyyMMdd-HHmmss').html";

$kpiHtml = @"
    <div class="kpi-card">
        <div class="kpi-label">Equipamento / Serial</div>
        <div class="kpi-value">$compEnc</div>
        <div class="kpi-sub">S/N: $(Get-HtmlEnc $serial)</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">Processador</div>
        <div class="kpi-value">$cpuCores</div>
        <div class="kpi-sub">$(Get-HtmlEnc $cpuNome)</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">Mem&oacute;ria RAM</div>
        <div class="kpi-value">$ramTotalGB GB</div>
        <div class="kpi-sub">$($mems.Count) m&oacute;dulo(s) instalado(s)</div>
    </div>
    <div class="kpi-card">
        <div class="kpi-label">Sistema Operacional</div>
        <div class="kpi-value">Build $($os.BuildNumber)</div>
        <div class="kpi-sub">$(Get-HtmlEnc $os.Caption)</div>
    </div>
"@;

$corpoHtml = @"
    <div class="section">
        <h2>1. Identifica&ccedil;&atilde;o Geral &amp; Placa-M&atilde;e</h2>
        <table>
            <tbody>
                <tr><td style="width:220px;"><strong>Fabricante / Modelo</strong></td><td>$(Get-HtmlEnc "$fabricante - $modelo")</td></tr>
                <tr><td><strong>N&uacute;mero de S&eacute;rie (Service Tag)</strong></td><td>$(Get-HtmlEnc $serial)</td></tr>
                <tr><td><strong>Placa-M&atilde;e / BIOS</strong></td><td>$(Get-HtmlEnc "$placaMae (BIOS: $biosVer)")</td></tr>
                <tr><td><strong>Dom&iacute;nio / Grupo de Trabalho</strong></td><td>$(Get-HtmlEnc $cs.Domain) &bull; Usu&aacute;rio logado: $(Get-HtmlEnc $env:USERNAME)</td></tr>
                <tr><td><strong>Tempo Ligado (Uptime)</strong></td><td>$(Get-HtmlEnc $uptimeTexto)</td></tr>
                <tr><td><strong>Placa de V&iacute;deo (GPU)</strong></td><td>$(Get-HtmlEnc $gpuNome)</td></tr>
            </tbody>
        </table>
    </div>

    <div class="section">
        <h2>2. Seguran&ccedil;a, Licenciamento &amp; Atualiza&ccedil;&otilde;es</h2>
        <table>
            <tbody>
                <tr><td style="width:220px;"><strong>Ativa&ccedil;&atilde;o do Windows</strong></td><td>$badgeAtivacao</td></tr>
                <tr><td><strong>Antiv&iacute;rus / Endpoint</strong></td><td>$badgeAv</td></tr>
                <tr><td><strong>Criptografia BitLocker (C:)</strong></td><td>$badgeBitLocker</td></tr>
                <tr><td><strong>Chip de Seguran&ccedil;a (TPM)</strong></td><td>$badgeTpm</td></tr>
                <tr><td><strong>&Uacute;ltimo Windows Update</strong></td><td>$(Get-HtmlEnc $textoUpdate)</td></tr>
            </tbody>
        </table>
    </div>

    <div class="section">
        <h2>3. Mem&oacute;ria RAM Instalada (Slots F&iacute;sicos)</h2>
        <table>
            <thead><tr><th>Slot</th><th>Capacidade</th><th>Frequ&ecirc;ncia</th><th>Fabricante</th><th>Part Number</th></tr></thead>
            <tbody>$($pentesRamHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>4. Unidades de Armazenamento &amp; Parti&ccedil;&otilde;es</h2>
        <table>
            <thead><tr><th>Unidade F&iacute;sica</th><th>Tecnologia / Barramento</th><th>Capacidade</th><th>Sa&uacute;de</th></tr></thead>
            <tbody>$($discosHtml -join "`n")</tbody>
        </table>
        <br>
        <table>
            <thead><tr><th>Volume</th><th>R&oacute;tulo</th><th>Tamanho Total</th><th>Espa&ccedil;o Dispon&iacute;vel</th></tr></thead>
            <tbody>$($volsHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>5. Perif&eacute;ricos (Monitores &amp; Impressoras)</h2>
        <table>
            <thead><tr><th>Monitor</th><th>Fabricante</th><th>N&uacute;mero de S&eacute;rie</th></tr></thead>
            <tbody>$($monitoresHtml -join "`n")</tbody>
        </table>
        <br>
        <table>
            <thead><tr><th>Impressora</th><th>Porta / IP</th><th>Driver</th></tr></thead>
            <tbody>$($impHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>6. Placas de Rede &amp; Configura&ccedil;&atilde;o IP</h2>
        <table>
            <thead><tr><th>Adaptador / Hardware</th><th>Status / Link</th><th>Endere&ccedil;amento IP</th><th>Endere&ccedil;o MAC</th></tr></thead>
            <tbody>$($redeHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>7. Diagn&oacute;stico de Conectividade &amp; Internet</h2>
        <table>
            <tbody>
                <tr><td style="width:220px;"><strong>IP P&uacute;blico / Provedor</strong></td><td>$(Get-HtmlEnc $ipPublicoTexto)</td></tr>
                <tr><td><strong>Velocidade Estimada (Download)</strong></td><td>$(Get-HtmlEnc $velocidadeTexto)</td></tr>
            </tbody>
        </table>
        <br>
        <table>
            <thead><tr><th>Destino</th><th>Endere&ccedil;o</th><th>Lat&ecirc;ncia / Status</th></tr></thead>
            <tbody>$($pingHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>8. Softwares Instalados ($($softwares.Count) programas)</h2>
        <table>
            <thead><tr><th>Programa</th><th style="width:150px;">Vers&atilde;o</th><th style="width:260px;">Fabricante</th></tr></thead>
            <tbody>$($softHtml -join "`n")</tbody>
        </table>
    </div>
"@;

if (Get-Command Get-RoboHtmlShell -ErrorAction SilentlyContinue) {
    $tituloRel    = "ROBO LR TECNOLOGIA - FICHA TECNICA E INVENTARIO";
    $subtituloRel = "Ativo: <strong>$compEnc</strong> &bull; Coletado em: $dataFmt";
    $rodapeRel    = "Rob&ocirc; LR Tecnologia &bull; M&oacute;dulo de Invent&aacute;rio v$Versao";

    $htmlFinal = Get-RoboHtmlShell `
        -TituloRelatorio $tituloRel `
        -SubtituloRelatorio $subtituloRel `
        -KpiHtml $kpiHtml `
        -CorpoHtml $corpoHtml `
        -RodapeExtra $rodapeRel;
} else {
    $logoSrc = Get-LogoUri;
    $htmlFinal = @"
<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8"><title>Invent&aacute;rio - $compEnc</title>
<style>
body{font-family:'Segoe UI',sans-serif;background:#f1f5f9;color:#1e293b;margin:0;padding:24px}
.container{max-width:1080px;margin:0 auto}
.header{background:linear-gradient(135deg,#0f2942 0%,#1e40af 100%);color:#fff;padding:22px 28px;border-radius:12px;display:flex;justify-content:space-between;align-items:center}
.header-brand{display:flex;align-items:center;gap:18px}
.logo-box{background:#fff;padding:8px 12px;border-radius:10px}
.logo-box img{max-height:48px;max-width:160px;display:block}
.kpi-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(215px,1fr));gap:16px;margin:20px 0}
.kpi-card,.section{background:#fff;padding:20px;border-radius:10px;border:1px solid #e2e8f0;margin-bottom:18px}
.kpi-label{font-size:12px;color:#64748b;font-weight:600;text-transform:uppercase}
.kpi-value{font-size:21px;font-weight:700;color:#0f2942;margin-top:6px}
.kpi-sub{font-size:12px;color:#64748b;margin-top:4px}
table{width:100%;border-collapse:collapse;font-size:13.5px}
th{text-align:left;padding:10px;background:#f8fafc;color:#64748b;border-bottom:1px solid #e2e8f0}
td{padding:10px;border-bottom:1px solid #e2e8f0}
.badge-ok{background:#dcfce7;color:#166534;padding:3px 9px;border-radius:999px;font-size:11px;font-weight:700}
.badge-warn{background:#fef3c7;color:#92400e;padding:3px 9px;border-radius:999px;font-size:11px;font-weight:700}
.badge-crit{background:#fee2e2;color:#991b1b;padding:3px 9px;border-radius:999px;font-size:11px;font-weight:700}
.btn-print{background:rgba(255,255,255,0.15);color:#fff;border:1px solid rgba(255,255,255,0.3);padding:9px 16px;border-radius:8px;cursor:pointer}
.footer{text-align:center;font-size:12px;color:#64748b;margin-top:24px}
@media print{.btn-print{display:none}}
</style></head><body><div class="container">
<div class="header"><div class="header-brand"><div class="logo-box"><img src="$logoSrc" alt="LR Tecnologia"></div>
<div><h1>ROB&Ocirc; LR TECNOLOGIA &bull; FICHA T&Eacute;CNICA E INVENT&Aacute;RIO</h1><p>Ativo: <strong>$compEnc</strong> &bull; Coletado em: $dataFmt</p></div></div>
<button class="btn-print" onclick="window.print()">Imprimir / Salvar PDF</button></div>
<div class="kpi-grid">$kpiHtml</div>$corpoHtml
<div class="footer">Rob&ocirc; LR Tecnologia &bull; M&oacute;dulo de Invent&aacute;rio v$Versao</div>
</div></body></html>
"@;
}

Set-Content -LiteralPath $arquivoHtml -Value $htmlFinal -Encoding UTF8;
Write-Host "Ficha Tecnica HTML salva em: $arquivoHtml" -ForegroundColor Green;

if (-not $NaoAbrirRelatorio -and (Test-Path -LiteralPath $arquivoHtml)) {
    try { Start-Process -FilePath $arquivoHtml; } catch {}
}

if (-not $SemPausaFinal) {
    Write-Host '';
    Write-Host 'Pressione qualquer tecla para voltar...' -ForegroundColor DarkGray;
    try { [void][Console]::ReadKey($true); } catch {}
}
