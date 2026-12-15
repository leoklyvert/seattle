# ============================================================
# HARDENING LOCAL VIA POWERSHELL / REGISTRO (SEM AD)
# ============================================================

Write-Host ""
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "      HARDENING LOCAL DO WINDOWS" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host ""

# 1. UAC: manter ativo com solicitação de consentimento (nível 5)
Write-Host "Configurando UAC (ConsentPromptBehaviorAdmin)..." -ForegroundColor White
$UacPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System"
New-Item -Path $UacPath -Force | Out-Null
Set-ItemProperty -Path $UacPath -Name "EnableLUA" -Type DWord -Value 1 -ErrorAction SilentlyContinue
Set-ItemProperty -Path $UacPath -Name "ConsentPromptBehaviorAdmin" -Type DWord -Value 5 -ErrorAction SilentlyContinue
Set-ItemProperty -Path $UacPath -Name "PromptOnSecureDesktop" -Type DWord -Value 1 -ErrorAction SilentlyContinue

# 2. Desativar AutoRun e AutoPlay em unidades removíveis / todas as unidades
Write-Host "Desativando AutoRun e AutoPlay..." -ForegroundColor White
$ExplorerPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer"
New-Item -Path $ExplorerPath -Force | Out-Null
Set-ItemProperty -Path $ExplorerPath -Name "NoDriveTypeAutoRun" -Type DWord -Value 255 -ErrorAction SilentlyContinue
Set-ItemProperty -Path $ExplorerPath -Name "NoAutorun" -Type DWord -Value 1 -ErrorAction SilentlyContinue

# 3. Bloquear enumeração anônima de contas SAM e compartilhamentos
Write-Host "Restringindo enumeração anônima (SAM / Lsa)..." -ForegroundColor White
$LsaPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa"
Set-ItemProperty -Path $LsaPath -Name "RestrictAnonymous" -Type DWord -Value 1 -ErrorAction SilentlyContinue
Set-ItemProperty -Path $LsaPath -Name "RestrictAnonymousSAM" -Type DWord -Value 1 -ErrorAction SilentlyContinue

# 4. Garantir Firewall ativo em todos os perfis
Write-Host "Garantindo Firewall do Windows ativo..." -ForegroundColor White
Set-NetFirewallProfile -Profile Domain,Private,Public -Enabled True -ErrorAction SilentlyContinue

# 5. Bloqueio automático de tela após 10 minutos de inatividade (600s)
Write-Host "Configurando tempo limite para bloqueio de tela (600s)..." -ForegroundColor White
$PowerPath = "HKLM:\SOFTWARE\Policies\Microsoft\Power\PowerSettings\0e796bdb-100d-47d6-a2d5-f7d2cda51f51"
New-Item -Path $PowerPath -Force | Out-Null
Set-ItemProperty -Path $PowerPath -Name "ACSettingIndex" -Type DWord -Value 600 -ErrorAction SilentlyContinue
Set-ItemProperty -Path $PowerPath -Name "DCSettingIndex" -Type DWord -Value 600 -ErrorAction SilentlyContinue
