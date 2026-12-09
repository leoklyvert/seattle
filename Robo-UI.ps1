# ============================================================
# ROBO LR TECNOLOGIA
# Biblioteca Compartilhada de Identidade Visual & Relatorios HTML
# Versao 1.0.1
# ============================================================

$Script:RoboLogoUrl = 'https://raw.githubusercontent.com/leoklyvert/seattle/main/Logomarca/Nova%20Logomarca.png';

function Get-RoboHtmlEncoded {
    param([string]$Texto)
    if ([string]::IsNullOrEmpty($Texto)) { return '' }
    return [System.Net.WebUtility]::HtmlEncode($Texto);
}

function Get-RoboLogoDataUri {
    param([string]$Url = $Script:RoboLogoUrl)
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

function Get-RoboHtmlShell {
    param(
        [string]$TituloRelatorio,
        [string]$SubtituloRelatorio,
        [string]$KpiHtml,
        [string]$CorpoHtml,
        [string]$RodapeExtra = ''
    )

    $logoSrc = Get-RoboLogoDataUri;
    $tituloEnc = Get-RoboHtmlEncoded $TituloRelatorio;

    return @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>$tituloEnc - Rob&ocirc; LR Tecnologia</title>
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
    .container { max-width: 1080px; margin: 0 auto; }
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
        display: grid; grid-template-columns: repeat(auto-fit, minmax(215px, 1fr));
        gap: 16px; margin: 20px 0;
    }
    .kpi-card {
        background: var(--card); padding: 18px 20px; border-radius: 10px;
        border: 1px solid var(--border); box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    }
    .kpi-label { font-size: 12px; text-transform: uppercase; color: var(--muted); font-weight: 600; }
    .kpi-value { font-size: 21px; font-weight: 700; color: var(--primary); margin-top: 6px; }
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
                <h1>$tituloEnc</h1>
                <p>$SubtituloRelatorio</p>
            </div>
        </div>
        <button class="btn-print" onclick="window.print()">Imprimir / Salvar PDF</button>
    </div>

    <div class="kpi-grid">
        $KpiHtml
    </div>

    $CorpoHtml

    <div class="footer">
        Rob&ocirc; LR Tecnologia &bull; Automa&ccedil;&atilde;o e Suporte Inteligente<br>
        $RodapeExtra
    </div>
</div>
</body>
</html>
"@;
}
