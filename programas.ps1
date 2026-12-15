# ============================================================
# LR TECNOLOGIA
# Instalação e Atualização de Programas
# Versao: 1.4.0 | Atualizado: 2026-12-15
# ============================================================

$VersaoScript = "1.4.0"

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "           LR TECNOLOGIA" -ForegroundColor Cyan
Write-Host "  INSTALAÇÃO DE PROGRAMAS (v$VersaoScript)" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

# ============================================================
# INSTALAÇÃO DOS PROGRAMAS
# ============================================================

Write-Host "Iniciando instalação dos programas..." -ForegroundColor Yellow
Write-Host ""

# WhatsApp Desktop
Write-Host "[1/15] Instalando WhatsApp Desktop..." -ForegroundColor White
winget install --id=9NKSQGP7F2NH --source=msstore --exact --accept-package-agreements --accept-source-agreements

# VLC Media Player
Write-Host "[2/15] Instalando VLC Media Player..." -ForegroundColor White
winget install --id=VideoLAN.VLC --source=winget --exact --silent --accept-package-agreements --accept-source-agreements

# CPUID HWMonitor
Write-Host "[3/15] Instalando CPUID HWMonitor..." -ForegroundColor White
winget install --id=CPUID.HWMonitor --source=winget --exact --silent --accept-package-agreements --accept-source-agreements

# AnyDesk
Write-Host "[4/15] Instalando AnyDesk..." -ForegroundColor White
winget install --id=AnyDesk.AnyDesk -e --silent

# 7-Zip
Write-Host "[5/15] Instalando 7-Zip..." -ForegroundColor White
winget install --id=7zip.7zip -e --silent

# Mozilla Firefox
Write-Host "[6/15] Instalando Mozilla Firefox..." -ForegroundColor White
winget install --id=Mozilla.Firefox -e --silent

# Google Chrome
Write-Host "[7/15] Instalando Google Chrome..." -ForegroundColor White
winget install --id=Google.Chrome -e --silent

# Adobe Acrobat Reader
Write-Host "[8/15] Instalando Adobe Acrobat Reader..." -ForegroundColor White
winget install --id=Adobe.Acrobat.Reader.64-bit -e --silent

# Java x86 (somente 32 bits)
Write-Host "[9/15] Instalando Java x86..." -ForegroundColor White
winget install --id=Oracle.JavaRuntimeEnvironment --architecture x86 -e --silent

# Visual C++ Redistributable AIO
Write-Host "[10/15] Instalando Visual C++ Redistributable AIO..." -ForegroundColor White
winget install --id=abbodi1406.vcredist -e --silent --accept-package-agreements --accept-source-agreements

# .NET Desktop Runtime 8
Write-Host "[11/15] Instalando .NET Desktop Runtime 8..." -ForegroundColor White
winget install --id=Microsoft.DotNet.DesktopRuntime.8 -e --silent --accept-package-agreements --accept-source-agreements

# Driver Booster
Write-Host "[12/15] Instalando Driver Booster..." -ForegroundColor White
winget install --id=IObit.DriverBooster -e --silent

# ShareX (Captura de tela)
Write-Host "[13/15] Instalando ShareX..." -ForegroundColor White
winget install --id=ShareX.ShareX -e --silent --accept-package-agreements --accept-source-agreements

# Lightshot
Write-Host "[14/15] Instalando Lightshot..." -ForegroundColor White
winget install --id=Skillbrains.Lightshot -e --silent

# Zoom
Write-Host "[15/15] Instalando Zoom..." -ForegroundColor White
winget install --id=Zoom.Zoom -e --silent --accept-package-agreements --accept-source-agreements


# ============================================================
# ATUALIZAÇÃO DOS APLICATIVOS INSTALADOS
# ============================================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "      ATUALIZAÇÃO DOS APLICATIVOS" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

Write-Host "Verificando atualizações disponíveis..." -ForegroundColor Yellow
Write-Host ""

winget upgrade --all --silent --accept-package-agreements --accept-source-agreements


# ============================================================
# SUGESTÕES DE SEGURANÇA (DEFENDER, UBLOCK E DNS)
# ============================================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "      AJUSTES DE SEGURANÇA E NAVEGAÇÃO" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

# 1. Reforço do Microsoft Defender
Write-Host "Configurando proteções nativas do Microsoft Defender..." -ForegroundColor White
Set-MpPreference -PUAProtection Enabled -ErrorAction SilentlyContinue
Set-MpPreference -EnableNetworkProtection Enabled -ErrorAction SilentlyContinue
Set-MpPreference -DisableIOAVProtection $false -ErrorAction SilentlyContinue

# 2. uBlock Origin Lite no Google Chrome e Microsoft Edge (via Política de Registro)
Write-Host "Configurando uBlock Origin Lite no Chrome e Edge..." -ForegroundColor White
$ChromeExtPath = "HKLM:\SOFTWARE\Policies\Google\Chrome\ExtensionInstallForcelist"
$EdgeExtPath   = "HKLM:\SOFTWARE\Policies\Microsoft\Edge\ExtensionInstallForcelist"
New-Item -Path $ChromeExtPath -Force | Out-Null
New-Item -Path $EdgeExtPath -Force | Out-Null
New-ItemProperty -Path $ChromeExtPath -Name "1" -Value "ddkjiahejlhfcafbddmgiahcphecmpfh;https://clients2.google.com/service/update2/crx" -PropertyType String -Force | Out-Null
New-ItemProperty -Path $EdgeExtPath -Name "1" -Value "ddkjiahejlhfcafbddmgiahcphecmpfh;https://clients2.google.com/service/update2/crx" -PropertyType String -Force | Out-Null

# 3. uBlock Origin no Mozilla Firefox (via policies.json)
Write-Host "Configurando uBlock Origin no Mozilla Firefox..." -ForegroundColor White
$FirefoxDistDir = "$env:ProgramFiles\Mozilla Firefox\distribution"
if (Test-Path "$env:ProgramFiles\Mozilla Firefox") {
    New-Item -Path $FirefoxDistDir -ItemType Directory -Force | Out-Null
    $FirefoxPolicy = @'
{
  "policies": {
    "ExtensionSettings": {
      "uBlock0@raymondhill.net": {
        "installation_mode": "force_installed",
        "install_url": "https://addons.mozilla.org/firefox/downloads/latest/ublock-origin/latest.xpi"
      }
    }
  }
}
'@
    Set-Content -Path "$FirefoxDistDir\policies.json" -Value $FirefoxPolicy -Encoding UTF8
}

# 4. DNS Cloudflare com bloqueio de malware (1.1.1.2 / 1.0.0.2) nas placas ativas
Write-Host "Configurando DNS seguro (Cloudflare Malware Blocking)..." -ForegroundColor White
Get-NetAdapter | Where-Object { $_.Status -eq 'Up' } | ForEach-Object {
    Set-DnsClientServerAddress -InterfaceIndex $_.InterfaceIndex -ServerAddresses ("1.1.1.2", "1.0.0.2") -ErrorAction SilentlyContinue
}

# 5. Criar Ponto de Restauração inicial limpo
Write-Host "Criando ponto de restauração inicial..." -ForegroundColor White
Enable-ComputerRestore -Drive "C:\" -ErrorAction SilentlyContinue
Checkpoint-Computer -Description "LR Tecnologia - Pos-Formatacao v$VersaoScript" -RestorePointType "MODIFY_SETTINGS" -ErrorAction SilentlyContinue


# ============================================================
# FINALIZAÇÃO
# ============================================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Green
Write-Host "       OPERAÇÃO CONCLUÍDA (v$VersaoScript)" -ForegroundColor Green
Write-Host "============================================" -ForegroundColor Green
Write-Host ""
