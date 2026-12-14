# ============================================================
# ROBO LR TECNOLOGIA
# Modulo: Inventario Completo & Auditoria de Ativos
# Versao 2.0.4 (Identidade Visual Robo LR Tecnologia)
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$SemPausaFinal,
    [switch]$NaoAbrirRelatorio
)

$ErrorActionPreference = 'Continue';
$ProgressPreference = 'SilentlyContinue';
$Versao = '2.0.4';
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
Write-Host 'Coletando especificacoes de hardware, rede, sistema e softwares...' -ForegroundColor Yellow;

# Coleta de Dados
$cs    = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue;
$bios  = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue;
$bb    = Get-CimInstance Win32_BaseBoard -ErrorAction SilentlyContinue;
$os    = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue;
$cpus  = @(Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue);
$mems  = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue);
$gpus  = @(Get-CimInstance Win32_VideoController -ErrorAction SilentlyContinue);
$disks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue);
$vols  = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and $_.DriveType -eq 'Fixed' });
$nets  = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue | Where-Object { $_.IPv4Address });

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
$redeHtml = foreach ($n in $nets) {
    $ip  = ($n.IPv4Address.IPAddress) -join ', ';
    $gw  = ($n.IPv4DefaultGateway.NextHop) -join ', ';
    $mac = if ($n.NetAdapter) { $n.NetAdapter.MacAddress } else { 'N/D' };
    "<tr><td><strong>$(Get-HtmlEnc $n.InterfaceAlias)</strong></td><td>$(Get-HtmlEnc $ip)</td><td>$(Get-HtmlEnc $gw)</td><td>$(Get-HtmlEnc $mac)</td></tr>";
}

# Softwares Instalados (Registro 64 bits, 32 bits e Usuario Atual)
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

# Montagem HTML (blindada contra problemas de acentuacao)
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
        <h2>2. Mem&oacute;ria RAM Instalada (Slots F&iacute;sicos)</h2>
        <table>
            <thead><tr><th>Slot</th><th>Capacidade</th><th>Frequ&ecirc;ncia</th><th>Fabricante</th><th>Part Number</th></tr></thead>
            <tbody>$($pentesRamHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>3. Unidades de Armazenamento &amp; Parti&ccedil;&otilde;es</h2>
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
        <h2>4. Interfaces de Rede Ativas</h2>
        <table>
            <thead><tr><th>Adaptador</th><th>Endere&ccedil;o IPv4</th><th>Gateway</th><th>Endere&ccedil;o MAC</th></tr></thead>
            <tbody>$($redeHtml -join "`n")</tbody>
        </table>
    </div>

    <div class="section">
        <h2>5. Softwares Instalados ($($softwares.Count) programas)</h2>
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
