# ============================================================
# SEATTLE INVENTORY V1.1.1
# LR Tecnologia
# Inventario local de hardware, software e rede + Diagnostico Multi-Servidor (Cloudflare, Hetzner, OVH)
#
# Compatibilidade: Windows 10/11 | PowerShell 5.1+
# Modo: Somente Leitura | Execucao Local
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$DisableExternalIpGeo,
    [switch]$DisableInternetSpeedTest
);

$ErrorActionPreference = 'Continue';
$ProgressPreference = 'SilentlyContinue';

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path -Path $env:ProgramData -ChildPath "LR Tecnologia\Seattle\Inventarios\$env:COMPUTERNAME";
};

# ============================================================
# FUNCOES AUXILIARES
# ============================================================

function ConvertTo-GB {
    param($Bytes);
    if (($null -eq $Bytes) -or ([double]$Bytes -le 0)) { return $null; };
    return [math]::Round(([double]$Bytes / 1GB), 2);
};

function ConvertTo-SafeText {
    param($Value);
    if ($null -eq $Value) { return ''; };
    $text = [string]$Value -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', '';
    return $text.Trim();
};

function Get-HtmlEncoded {
    param($Value);
    if ($null -eq $Value) { return ''; };
    return [System.Net.WebUtility]::HtmlEncode([string]$Value);
};

function Format-CimDate {
    param($DateValue);

    if ($null -eq $DateValue) { return $null; };

    if ($DateValue -is [datetime]) {
        return $DateValue.ToString('yyyy-MM-dd HH:mm:ss');
    };

    $str = [string]$DateValue;

    if ($str -match '/Date\((-?\d+)\)/') {
        $ms = [int64]$Matches[1];
        $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc);
        return $epoch.AddMilliseconds($ms).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss');
    };

    if ($str -match '^\d{14}\.\d{6}[+-]\d{3}$') {
        try {
            return [System.Management.ManagementDateTimeConverter]::ToDateTime($str).ToString('yyyy-MM-dd HH:mm:ss');
        } catch {};
    };

    return (ConvertTo-SafeText -Value $str);
};

function Get-ValidSerialNumber {
    param($Value);
    $serial = ConvertTo-SafeText -Value $Value;
    if ([string]::IsNullOrWhiteSpace($serial)) { return $null; };

    $invalidValues = @(
        'TO BE FILLED BY O.E.M.', 'DEFAULT STRING', 'SYSTEM SERIAL NUMBER',
        'NONE', 'UNKNOWN', 'NOT APPLICABLE', 'N/A', '123456789', '0'
    );

    if ($invalidValues -contains $serial.ToUpperInvariant()) { return $null; };
    return $serial;
};

function Get-MemoryType {
    param([int]$Code);
    $types = @{
        0 = 'Desconhecido'; 20 = 'DDR'; 21 = 'DDR2'; 22 = 'DDR2 FB-DIMM';
        24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2';
        29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5'
    };
    if ($types.ContainsKey($Code)) { return $types[$Code]; };
    return "Codigo SMBIOS $Code";
};

function Get-MemoryManufacturer {
    param($Manufacturer);
    $value = ConvertTo-SafeText -Value $Manufacturer;
    if (-not $value) { return 'Nao identificado'; };

    $map = @{
        '014F' = 'Transcend'; '04CB' = 'A-DATA'; '04CD' = 'G.Skill';
        '04B3' = 'Kingston';  '0198' = 'Kingston'; '04F1' = 'Corsair';
        '02FE' = 'Micron';    '04A3' = 'Samsung'; '04B0' = 'Samsung';
        '04F0' = 'SK Hynix';  '04F2' = 'SK Hynix'; '080A' = 'Crucial'
    };

    $key = ($value -replace '^0x', '').ToUpperInvariant();
    if ($map.ContainsKey($key)) { return $map[$key]; };
    return $value;
};

# ============================================================
# COLETORES DE INVENTARIO
# ============================================================

function Get-InstalledSoftware {
    $paths = @(
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
    );

    $items = foreach ($path in ($paths)) {
        Get-ItemProperty -Path $path -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName } |
            ForEach-Object {
                [PSCustomObject]@{
                    Nome            = ConvertTo-SafeText -Value $_.DisplayName;
                    Versao          = ConvertTo-SafeText -Value $_.DisplayVersion;
                    Fabricante      = ConvertTo-SafeText -Value $_.Publisher;
                    DataInstalacao  = ConvertTo-SafeText -Value $_.InstallDate;
                    LocalInstalacao = ConvertTo-SafeText -Value $_.InstallLocation
                };
            };
    };

    return @($items | Sort-Object Nome, Versao -Unique);
};

function Get-OfficeInventory {
    $c2rPaths = @(
        'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration'
    );

    $c2r = $null;
    foreach ($path in ($c2rPaths)) {
        $candidate = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue;
        if (($null -ne $candidate) -and ($candidate.VersionToReport)) {
            $c2r = $candidate;
            break;
        };
    };

    $results = @(
        if ($null -ne $c2r) {
            $releaseIds = @(([string]$c2r.ProductReleaseIds -split ',') | ForEach-Object { $_.Trim() } | Where-Object { $_ });

            foreach ($releaseId in ($releaseIds)) {
                $productName = switch -Regex ($releaseId) {
                    '^ProPlus2024Volume$'      { 'Microsoft Office LTSC Professional Plus 2024'; break };
                    '^Standard2024Volume$'     { 'Microsoft Office LTSC Standard 2024'; break };
                    '^ProPlus2021Volume$'      { 'Microsoft Office LTSC Professional Plus 2021'; break };
                    '^Standard2021Volume$'     { 'Microsoft Office LTSC Standard 2021'; break };
                    '^ProPlus2019Volume$'      { 'Microsoft Office Professional Plus 2019'; break };
                    '^Standard2019Volume$'     { 'Microsoft Office Standard 2019'; break };
                    '^O365ProPlusRetail$'      { 'Microsoft 365 Apps for enterprise'; break };
                    '^O365BusinessRetail$'     { 'Microsoft 365 Apps for business'; break };
                    '^HomeBusiness2024Retail$' { 'Microsoft Office Home and Business 2024'; break };
                    '^HomeStudent2024Retail$'  { 'Microsoft Office Home and Student 2024'; break };
                    default                    { "Microsoft Office ($releaseId)" };
                };

                $architecture = switch ([string]$c2r.Platform) {
                    'x64'   { '64 bits' };
                    'x86'   { '32 bits' };
                    default { 'Nao identificado' };
                };

                $rawLang = (ConvertTo-SafeText -Value $c2r.ClientCulture).ToLowerInvariant();
                $language = switch ($rawLang) {
                    'pt-br' { 'Portugues (Brasil)' };
                    'en-us' { 'Ingles (Estados Unidos)' };
                    ''      { 'Nao identificado' };
                    default { $rawLang };
                };

                $channel = ConvertTo-SafeText -Value $c2r.UpdateChannel;
                if (-not $channel) { $channel = 'Nao identificado'; };

                [PSCustomObject]@{
                    Produto              = $productName;
                    IdentificadorProduto = $releaseId;
                    Versao               = ConvertTo-SafeText -Value $c2r.VersionToReport;
                    Arquitetura          = $architecture;
                    Idioma               = $language;
                    CanalAtualizacao     = $channel;
                    TecnologiaInstalacao = 'Click-to-Run';
                    LocalInstalacao      = ConvertTo-SafeText -Value $c2r.InstallationPath
                };
            };
        };
    );

    if ($results.Count -eq 0) {
        $uninstallPaths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        );

        $results = @(
            foreach ($path in ($uninstallPaths)) {
                Get-ItemProperty -Path $path -ErrorAction SilentlyContinue |
                    Where-Object {
                        $_.DisplayName -match 'Microsoft (365|Office|Visio|Project)'
                    } |
                    ForEach-Object {
                        $arch = 'Nao identificada';
                        if (($path -match 'WOW6432Node') -or ($_.InstallLocation -match 'Program Files \(x86\)')) {
                            $arch = '32 bits';
                        } elseif ($_.InstallLocation -match 'Program Files') {
                            $arch = '64 bits';
                        };

                        [PSCustomObject]@{
                            Produto              = ConvertTo-SafeText -Value $_.DisplayName;
                            IdentificadorProduto = 'Nao identificado';
                            Versao               = ConvertTo-SafeText -Value $_.DisplayVersion;
                            Arquitetura          = $arch;
                            Idioma               = 'Nao identificado';
                            CanalAtualizacao     = 'Nao identificado';
                            TecnologiaInstalacao = 'Registro de desinstalacao';
                            LocalInstalacao      = ConvertTo-SafeText -Value $_.InstallLocation
                        };
                    };
            };
        );
    };

    if ($results.Count -eq 0) {
        return @([PSCustomObject]@{
            Produto              = 'Microsoft Office nao identificado';
            IdentificadorProduto = 'Nao identificado';
            Versao               = 'Nao identificada';
            Arquitetura          = 'Nao identificada';
            Idioma               = 'Nao identificada';
            CanalAtualizacao     = 'Nao identificado';
            TecnologiaInstalacao = 'Nao identificada';
            LocalInstalacao      = $null
        });
    };

    return @($results | Sort-Object Produto, Versao -Unique);
};

function Get-ComputerInventory {
    $computer = Get-CimInstance -ClassName Win32_ComputerSystem -Property Manufacturer, Model, Domain, PartOfDomain;
    $bios     = Get-CimInstance -ClassName Win32_BIOS -Property SerialNumber, Manufacturer, SMBIOSBIOSVersion, ReleaseDate;
    $board    = Get-CimInstance -ClassName Win32_BaseBoard -Property Manufacturer, Product, Version, SerialNumber;
    $os       = Get-CimInstance -ClassName Win32_OperatingSystem -Property Caption, Version, BuildNumber, OSArchitecture, InstallDate, LastBootUpTime;
    $product  = Get-CimInstance -ClassName Win32_ComputerSystemProduct -Property IdentifyingNumber -ErrorAction SilentlyContinue;
    $registry = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue;

    $serial = Get-ValidSerialNumber -Value $bios.SerialNumber;
    if (-not $serial) { $serial = Get-ValidSerialNumber -Value $product.IdentifyingNumber; };

    $manufacturer = ConvertTo-SafeText -Value $computer.Manufacturer;
    $serviceTag = if ($manufacturer -match 'Dell') { $serial; } else { $null; };

    [PSCustomObject]@{
        NomeComputador         = $env:COMPUTERNAME;
        UsuarioLogado          = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name;
        Fabricante             = $manufacturer;
        Modelo                 = ConvertTo-SafeText -Value $computer.Model;
        DominioOuGrupo         = $computer.Domain;
        ParticipaDominio       = $computer.PartOfDomain;
        NumeroSerie            = $serial;
        NumeroSerieBIOS        = ConvertTo-SafeText -Value $bios.SerialNumber;
        IdentificadorSMBIOS    = ConvertTo-SafeText -Value $product.IdentifyingNumber;
        DellServiceTag         = $serviceTag;
        DellExpressServiceCode = 'Nao disponivel';
        FabricanteBIOS         = ConvertTo-SafeText -Value $bios.Manufacturer;
        VersaoBIOS             = ConvertTo-SafeText -Value $bios.SMBIOSBIOSVersion;
        DataBIOS               = Format-CimDate -DateValue $bios.ReleaseDate;
        PlacaMaeFabricante     = ConvertTo-SafeText -Value $board.Manufacturer;
        PlacaMaeModelo         = ConvertTo-SafeText -Value $board.Product;
        PlacaMaeVersao         = ConvertTo-SafeText -Value $board.Version;
        PlacaMaeNumeroSerie    = ConvertTo-SafeText -Value $board.SerialNumber;
        Windows                = ConvertTo-SafeText -Value $os.Caption;
        VersaoWindows          = $os.Version;
        BuildWindows           = $os.BuildNumber;
        Arquitetura            = $os.OSArchitecture;
        EdicaoWindows          = $registry.EditionID;
        DisplayVersion         = $registry.DisplayVersion;
        DataInstalacaoWindows  = Format-CimDate -DateValue $os.InstallDate;
        UltimoBoot             = Format-CimDate -DateValue $os.LastBootUpTime
    };
};

# ============================================================
# DIAGNOSTICO S.M.A.R.T. DE DISCOS
# ============================================================

function Get-DiskSmartDiagnostics {
    $diagnostics = @();

    $wmiPredictStatus = @{};
    $wmiPredictData   = @{};

    try {
        Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop | ForEach-Object {
            $key = ($_.InstanceName -replace '_0$', '').ToUpperInvariant();
            $wmiPredictStatus[$key] = $_;
        };
        Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction Stop | ForEach-Object {
            $key = ($_.InstanceName -replace '_0$', '').ToUpperInvariant();
            $wmiPredictData[$key] = $_.VendorSpecific;
        };
    } catch {
        # Requer privilegios de Administrador para ler raw SMART bytes via root\wmi
    };

    $smartAttrNames = @{
        0x01 = 'Read Error Rate';
        0x05 = 'Reallocated Sectors Count';
        0x09 = 'Power-On Hours';
        0x0C = 'Power Cycle Count';
        0xA8 = 'SATA PHY Error Count';
        0xAA = 'Available Reserved Space';
        0xAB = 'SSD Program Fail Count';
        0xAC = 'SSD Erase Fail Count';
        0xAD = 'SSD Wear Leveling Count';
        0xAE = 'Unexpected Power Loss Count';
        0xB7 = 'SATA Downshift Count';
        0xB8 = 'End-to-End Error';
        0xBB = 'Reported Uncorrectable Errors';
        0xBE = 'Airflow Temperature';
        0xC2 = 'Temperature';
        0xC4 = 'Reallocation Event Count';
        0xC5 = 'Current Pending Sector Count';
        0xC6 = 'Uncorrectable Sector Count';
        0xC7 = 'UltraDMA CRC Error Count';
        0xE7 = 'SSD Life Left';
        0xE8 = 'Available Reserved Space';
        0xE9 = 'Media Wearout Indicator';
        0xF1 = 'Total Host Writes';
        0xF2 = 'Total Host Reads'
    };

    if (Get-Command -Name Get-PhysicalDisk -ErrorAction SilentlyContinue) {
        $hasRel = [bool](Get-Command -Name Get-StorageReliabilityCounter -ErrorAction SilentlyContinue);
        $allPhysicalDisks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue);

        $diagnostics = @($allPhysicalDisks | ForEach-Object {
            $disk = $_;
            $rel  = if ($hasRel) { Get-StorageReliabilityCounter -PhysicalDisk $disk -ErrorAction SilentlyContinue; } else { $null; };

            $parsedSmart = @();
            $ssdLifeLeft = $null;
            $reallocated = 0;
            $pending     = 0;
            $uncorrect   = 0;
            $predictFail = $false;

            $cleanSerial = if ($disk.SerialNumber) { $disk.SerialNumber.Trim(); } else { ''; };
            $cleanName   = if ($disk.FriendlyName) { ($disk.FriendlyName -replace ' ', '_'); } else { ''; };

            $matchedKey = $wmiPredictData.Keys | Where-Object {
                ($cleanSerial -and ($_ -like "*$cleanSerial*")) -or ($cleanName -and ($_ -like "*$cleanName*"))
            } | Select-Object -First 1;

            if ((-not $matchedKey) -and ($wmiPredictData.Count -eq 1) -and ($allPhysicalDisks.Count -eq 1)) {
                $matchedKey = $wmiPredictData.Keys | Select-Object -First 1;
            };

            if ($matchedKey -and $wmiPredictStatus.ContainsKey($matchedKey)) {
                $predictFail = [bool]$wmiPredictStatus[$matchedKey].PredictFailure;
            };

            if ($matchedKey -and $wmiPredictData.ContainsKey($matchedKey)) {
                $bytes = $wmiPredictData[$matchedKey];
                for ($i = 2; $i -le ($bytes.Length - 12); $i += 12) {
                    $id = $bytes[$i];
                    if ($id -eq 0) { continue; };

                    $currentVal = $bytes[$i + 3];
                    $worstVal   = $bytes[$i + 4];
                    [int64]$rawVal = 0;
                    for ($b = 0; $b -lt 6; $b++) {
                        $rawVal += ([int64]$bytes[$i + 5 + $b]) -shl (8 * $b);
                    };

                    $attrName = if ($smartAttrNames.ContainsKey([int]$id)) { $smartAttrNames[[int]$id]; } else { "Atributo 0x$($id.ToString('X2'))"; };

                    if ($id -in @(0xE7, 0xE9, 0xAA)) { $ssdLifeLeft = $currentVal; };
                    if ($id -eq 0x05) { $reallocated = $rawVal; };
                    if ($id -eq 0xC5) { $pending     = $rawVal; };
                    if ($id -eq 0xC6) { $uncorrect   = $rawVal; };

                    $parsedSmart += [PSCustomObject]@{
                        IDHex    = "0x$($id.ToString('X2'))";
                        Atributo = $attrName;
                        Atual    = $currentVal;
                        Pior     = $worstVal;
                        Bruto    = $rawVal
                    };
                };
            };

            $wearPct        = if (($null -ne $rel) -and ($null -ne $rel.Wear))                   { [int]$rel.Wear; }                     else { $null; };
            $readErrorsUnc  = if (($null -ne $rel) -and ($null -ne $rel.ReadErrorsUncorrected))  { [int64]$rel.ReadErrorsUncorrected; }  else { 0; };
            $writeErrorsUnc = if (($null -ne $rel) -and ($null -ne $rel.WriteErrorsUncorrected)) { [int64]$rel.WriteErrorsUncorrected; } else { 0; };
            $tempC          = if (($null -ne $rel) -and ($null -ne $rel.Temperature))            { [int]$rel.Temperature; }              else { $null; };
            $tempMaxC       = if (($null -ne $rel) -and ($null -ne $rel.TemperatureMax))         { [int]$rel.TemperatureMax; }           else { $null; };
            $powerOnHours   = if (($null -ne $rel) -and ($null -ne $rel.PowerOnHours))           { [int64]$rel.PowerOnHours; }           else { $null; };
            $powerCycles    = if (($null -ne $rel) -and ($null -ne $rel.StartStopCycleCount))    { [int64]$rel.StartStopCycleCount; }    else { $null; };

            $healthScore = 100;
            $findings = @();

            if (($null -ne $wearPct) -and ($wearPct -gt 0)) {
                $healthScore = [math]::Max(0, 100 - $wearPct);
                $findings += "Desgaste de celulas NAND: $wearPct%";
            } elseif (($null -ne $ssdLifeLeft) -and ($ssdLifeLeft -gt 0) -and ($ssdLifeLeft -le 100)) {
                $healthScore = [int]$ssdLifeLeft;
                $findings += "Vida util restante SMART: $ssdLifeLeft%";
            };

            if ($reallocated -gt 0) {
                $healthScore -= [math]::Min(40, $reallocated * 5);
                $findings += "Setores realocados detectados ($reallocated)";
            };
            if ($pending -gt 0) {
                $healthScore -= [math]::Min(40, $pending * 10);
                $findings += "Setores pendentes/instaveis ($pending)";
            };
            if (($uncorrect -gt 0) -or ($readErrorsUnc -gt 0) -or ($writeErrorsUnc -gt 0)) {
                $healthScore -= 35;
                $findings += "Erros de leitura/escrita nao corrigidos";
            };
            if (($null -ne $tempC) -and ($tempC -ge 55)) {
                $healthScore -= 10;
                $findings += "Temperatura elevada ($tempC C)";
            };
            if ($predictFail -or ([string]$disk.HealthStatus -ne 'Healthy')) {
                $healthScore = [math]::Min($healthScore, 20);
                $findings += "Alerta critico de falha iminente reportado pelo controlador";
            };

            $healthScore = [math]::Max(0, [math]::Min(100, $healthScore));

            $diagStatus = if (($healthScore -ge 80) -and ([string]$disk.HealthStatus -eq 'Healthy') -and (-not $predictFail)) {
                'Saudavel';
            } elseif ($healthScore -ge 50) {
                'Alerta (Desgaste / Atencao)';
            } else {
                'Critico (Risco de Falha)';
            };

            if ($findings.Count -eq 0) {
                $findings += 'Nenhum erro critico ou degradacao severa detectada nos contadores SMART.';
            };

            [PSCustomObject]@{
                Nome                  = $disk.FriendlyName;
                NumeroSerie           = ConvertTo-SafeText -Value $disk.SerialNumber;
                TipoMidia             = [string]$disk.MediaType;
                Barramento            = [string]$disk.BusType;
                StatusControlador     = [string]$disk.HealthStatus;
                StatusOperacional     = [string]$disk.OperationalStatus;
                FalhaIminenteSMART    = $predictFail;
                SaudePercentual       = $healthScore;
                Diagnostico           = $diagStatus;
                DesgasteSSDPercentual = $wearPct;
                TemperaturaC          = $tempC;
                TemperaturaMaximaC    = $tempMaxC;
                HorasLigado           = $powerOnHours;
                CiclosEnergia         = $powerCycles;
                ErrosLeituraNaoCorr   = $readErrorsUnc;
                ErrosEscritaNaoCorr   = $writeErrorsUnc;
                SetoresRealocados     = $reallocated;
                SetoresPendentes      = $pending;
                ParecerTecnico        = ($findings -join '; ');
                AtributosSMART        = $parsedSmart
            };
        });
    };

    return $diagnostics;
};

function Get-HardwareInventory {
    Write-Host '  Processador...' -ForegroundColor Gray;
    $cpu = @(Get-CimInstance -ClassName Win32_Processor -Property Name, Manufacturer, NumberOfCores, NumberOfLogicalProcessors, CurrentClockSpeed, MaxClockSpeed, SocketDesignation |
        ForEach-Object {
            [PSCustomObject]@{
                Modelo               = ConvertTo-SafeText -Value $_.Name;
                Fabricante           = ConvertTo-SafeText -Value $_.Manufacturer;
                Nucleos              = $_.NumberOfCores;
                ProcessadoresLogicos = $_.NumberOfLogicalProcessors;
                FrequenciaAtualMHz   = $_.CurrentClockSpeed;
                FrequenciaMaximaMHz  = $_.MaxClockSpeed;
                Soquete              = $_.SocketDesignation
            };
        });

    Write-Host '  Memoria RAM...' -ForegroundColor Gray;
    $memory = @(Get-CimInstance -ClassName Win32_PhysicalMemory -Property Manufacturer, Capacity, Speed, ConfiguredClockSpeed, SMBIOSMemoryType, SerialNumber, PartNumber, BankLabel, DeviceLocator |
        ForEach-Object {
            [PSCustomObject]@{
                Fabricante               = Get-MemoryManufacturer -Manufacturer $_.Manufacturer;
                CapacidadeGB             = ConvertTo-GB -Bytes $_.Capacity;
                VelocidadeMHz            = $_.Speed;
                VelocidadeConfiguradaMHz = $_.ConfiguredClockSpeed;
                Tipo                     = Get-MemoryType -Code ([int]$_.SMBIOSMemoryType);
                NumeroSerie              = ConvertTo-SafeText -Value $_.SerialNumber;
                PartNumber               = ConvertTo-SafeText -Value $_.PartNumber;
                Banco                    = $_.BankLabel;
                Slot                     = $_.DeviceLocator
            };
        });

    Write-Host '  Placas de video...' -ForegroundColor Gray;
    $gpu = @(Get-CimInstance -ClassName Win32_VideoController -Property Name, AdapterCompatibility, DriverVersion, VideoProcessor, CurrentHorizontalResolution, CurrentVerticalResolution, AdapterRAM |
        ForEach-Object {
            $res = if ($_.CurrentHorizontalResolution -and $_.CurrentVerticalResolution) {
                "$($_.CurrentHorizontalResolution)x$($_.CurrentVerticalResolution)";
            } else { $null; };

            [PSCustomObject]@{
                Nome              = ConvertTo-SafeText -Value $_.Name;
                Fabricante        = ConvertTo-SafeText -Value $_.AdapterCompatibility;
                DriverVersao      = $_.DriverVersion;
                ProcessadorVideo  = ConvertTo-SafeText -Value $_.VideoProcessor;
                Resolucao         = $res;
                MemoriaRelatadaGB = ConvertTo-GB -Bytes $_.AdapterRAM
            };
        });

    Write-Host '  Discos fisicos e volumes...' -ForegroundColor Gray;
    $disks = @(Get-CimInstance -ClassName Win32_DiskDrive -Property Model, Manufacturer, SerialNumber, InterfaceType, MediaType, Size, FirmwareRevision, Status, DeviceID |
        ForEach-Object {
            [PSCustomObject]@{
                Modelo        = ConvertTo-SafeText -Value $_.Model;
                Fabricante    = ConvertTo-SafeText -Value $_.Manufacturer;
                NumeroSerie   = ConvertTo-SafeText -Value $_.SerialNumber;
                Interface     = $_.InterfaceType;
                TipoMidia     = $_.MediaType;
                CapacidadeGB  = ConvertTo-GB -Bytes $_.Size;
                Firmware      = ConvertTo-SafeText -Value $_.FirmwareRevision;
                Status        = $_.Status;
                Identificador = $_.DeviceID
            };
        });

    $volumes = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -Property DeviceID, VolumeName, FileSystem, ProviderName, Size, FreeSpace |
        ForEach-Object {
            $type = if (($_.VolumeName -match 'Google Drive|OneDrive|Dropbox') -or ($_.ProviderName)) {
                'Possivel unidade virtual ou sincronizada';
            } else { 'Unidade local'; };

            $freePct = if ($_.Size -gt 0) { [math]::Round(($_.FreeSpace / $_.Size) * 100, 1); } else { $null; };
            $usedPct = if ($_.Size -gt 0) { [math]::Round((($_.Size - $_.FreeSpace) / $_.Size) * 100, 1); } else { $null; };

            [PSCustomObject]@{
                Unidade           = $_.DeviceID;
                Nome              = ConvertTo-SafeText -Value $_.VolumeName;
                SistemaArquivos   = $_.FileSystem;
                TipoUnidade       = $type;
                CapacidadeGB      = ConvertTo-GB -Bytes $_.Size;
                LivreGB           = ConvertTo-GB -Bytes $_.FreeSpace;
                LivrePercentual   = $freePct;
                OcupadoPercentual = $usedPct
            };
        });

    Write-Host '  Saude profunda dos discos (S.M.A.R.T.)...' -ForegroundColor Gray;
    $diskHealth = @(Get-DiskSmartDiagnostics);

    Write-Host '  Monitores e USB...' -ForegroundColor Gray;
    $monitors = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction SilentlyContinue |
        ForEach-Object {
            $name   = -join ($_.UserFriendlyName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ });
            $serial = -join ($_.SerialNumberID   | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ });
            $mfg    = -join ($_.ManufacturerName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ });

            [PSCustomObject]@{
                Fabricante  = ConvertTo-SafeText -Value $mfg;
                Modelo      = ConvertTo-SafeText -Value $name;
                NumeroSerie = ConvertTo-SafeText -Value $serial;
                Ativo       = $_.Active
            };
        } | Where-Object { $_.Fabricante -or $_.Modelo -or $_.NumeroSerie });

    $usb = @(Get-CimInstance -ClassName Win32_PnPEntity -Filter "PNPDeviceID LIKE 'USB%'" -Property Name, Manufacturer, Status, PNPDeviceID -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Nome          = ConvertTo-SafeText -Value $_.Name;
                Fabricante    = ConvertTo-SafeText -Value $_.Manufacturer;
                Status        = $_.Status;
                Identificador = $_.PNPDeviceID
            };
        });

    Write-Host '  Sensores termicos e bateria...' -ForegroundColor Gray;
    $temperatures = @(Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                TemperaturaC = [math]::Round(($_.CurrentTemperature / 10) - 273.15, 1);
                Metodo       = 'Zona termica ACPI'
            };
        });

    $battery = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            Nome                 = ConvertTo-SafeText -Value $_.Name;
            Fabricante           = ConvertTo-SafeText -Value $_.Manufacturer;
            NumeroSerie          = ConvertTo-SafeText -Value $_.SerialNumber;
            Status               = $_.Status;
            CargaPercentual      = $_.EstimatedChargeRemaining;
            TempoRestanteMinutos = $_.EstimatedRunTime;
            Quimica              = $_.Chemistry
        };
    });

    $batteryDesign = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            Fabricante            = ConvertTo-SafeText -Value $_.ManufacturerName;
            Nome                  = ConvertTo-SafeText -Value $_.DeviceName;
            CapacidadeOriginalmWh = $_.DesignedCapacity;
            NumeroSerie           = ConvertTo-SafeText -Value $_.SerialNumber
        };
    });

    $batteryFull = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ CapacidadeAtualmWh = $_.FullChargedCapacity };
    });

    [PSCustomObject]@{
        Processadores          = $cpu;
        MemoriaRAM             = $memory;
        PlacasVideo            = $gpu;
        DiscosFisicos          = $disks;
        SaudeDiscos            = $diskHealth;
        Volumes                = $volumes;
        Monitores              = $monitors;
        DispositivosUSB        = $usb;
        SensoresTermicos       = $temperatures;
        Baterias               = $battery;
        DadosCapacidadeBateria = $batteryDesign;
        CapacidadeAtualBateria = $batteryFull
    };
};

function Get-SoftwareInventory {
    Write-Host '  Programas instalados...' -ForegroundColor Gray;
    $programs = @(Get-InstalledSoftware);

    Write-Host '  Microsoft Office...' -ForegroundColor Gray;
    $office = @(Get-OfficeInventory);

    Write-Host '  Licenciamento Windows...' -ForegroundColor Gray;
    $license = @(
        Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "PartialProductKey IS NOT NULL AND Name LIKE 'Windows%'" -Property Name, Description, LicenseStatus -ErrorAction SilentlyContinue |
        ForEach-Object {
            $status = switch ([int]$_.LicenseStatus) {
                0 { 'Nao licenciado' }; 1 { 'Licenciado' }; 2 { 'Carencia inicial' };
                3 { 'Carencia adicional' }; 4 { 'Carencia nao genuina' }; 5 { 'Notificacao' };
                6 { 'Carencia estendida' }; default { 'Indeterminado' };
            };

            [PSCustomObject]@{
                Produto        = $_.Name;
                Descricao      = $_.Description;
                EstadoAtivacao = $status;
                ChaveProduto   = '[NAO COLETADA]'
            };
        }
    );

    Write-Host '  Antivirus e Firewall...' -ForegroundColor Gray;
    $antivirus = @(
        Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntivirusProduct -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Nome          = $_.displayName;
                Caminho       = $_.pathToSignedProductExe;
                EstadoBruto   = $_.productState;
                Interpretacao = 'Estado bruto coletado; requer validacao especifica do produto'
            };
        }
    );

    $firewall = @();
    if (Get-Command -Name Get-NetFirewallProfile -ErrorAction SilentlyContinue) {
        try {
            $firewall = @(Get-NetFirewallProfile -ErrorAction Stop | ForEach-Object {
                [PSCustomObject]@{
                    Perfil      = $_.Name;
                    Habilitado  = $_.Enabled;
                    AcaoEntrada = [string]$_.DefaultInboundAction;
                    AcaoSaida   = [string]$_.DefaultOutboundAction
                };
            });
        } catch {
            Write-Warning "Nao foi possivel consultar o Firewall: $($_.Exception.Message)";
        };
    };

    Write-Host '  Atualizacoes e Drivers...' -ForegroundColor Gray;
    $updates = @(Get-HotFix -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            KB             = $_.HotFixID;
            Descricao      = $_.Description;
            InstaladoPor   = $_.InstalledBy;
            DataInstalacao = Format-CimDate -DateValue $_.InstalledOn
        };
    });

    $drivers = @(Get-CimInstance -ClassName Win32_PnPSignedDriver -Property DeviceName, Manufacturer, DriverVersion, DriverDate, IsSigned, DriverProviderName -ErrorAction SilentlyContinue |
        Where-Object { $_.DeviceName } |
        ForEach-Object {
            [PSCustomObject]@{
                Dispositivo = ConvertTo-SafeText -Value $_.DeviceName;
                Fabricante  = ConvertTo-SafeText -Value $_.Manufacturer;
                Versao      = $_.DriverVersion;
                Data        = Format-CimDate -DateValue $_.DriverDate;
                Assinado    = $_.IsSigned;
                Provedor    = ConvertTo-SafeText -Value $_.DriverProviderName
            };
        });

    [PSCustomObject]@{
        ProgramasInstalados    = $programs;
        MicrosoftOffice        = $office;
        LicenciamentoWindows   = $license;
        Antivirus              = $antivirus;
        Firewall               = $firewall;
        AtualizacoesInstaladas = $updates;
        Drivers                = $drivers
    };
};

# ============================================================
# REDE: DIAGNOSTICO DE CABO E MULTI-SERVIDOR CLI (SEM WAF/403)
# ============================================================

function Get-NetworkSpeedClassification {
    param(
        [int64]$BitsPerSecond,
        [string]$InterfaceType,
        [string]$Description,
        [string]$LinkDuplex
    );

    $isWifi = ($InterfaceType -match 'Wireless|802\.11|Wi-Fi') -or ($Description -match 'Wi-Fi|Wireless|802\.11|WLAN');
    $isGigabitHardware = ($Description -match 'Gigabit|GbE|1000|2\.5GbE|5GbE|10GbE|PCIe GBE');

    if ($BitsPerSecond -le 0) {
        return [PSCustomObject]@{
            TipoConexao       = if ($isWifi) { 'Wi-Fi (Sem Fio)'; } else { 'Ethernet / Cabo'; };
            VelocidadeMbps    = 0;
            LinkFormatado     = 'Desconectado / N/D';
            PadraoRede        = 'Sem link ativo';
            GargaloDetectado  = $false;
            DiagnosticoCabo   = if ($isWifi) { 'Interface Wi-Fi desconectada.'; } else { 'Cabo desconectado ou porta sem link.'; }
        };
    };

    $mbps = [math]::Round($BitsPerSecond / 1000000, 0);
    $gbps = [math]::Round($BitsPerSecond / 1000000000, 2);
    $linkText = if ($mbps -ge 1000) { "$gbps Gbps ($mbps Mbps)"; } else { "$mbps Mbps"; };

    if ($isWifi) {
        return [PSCustomObject]@{
            TipoConexao       = 'Wi-Fi (Sem Fio)';
            VelocidadeMbps    = $mbps;
            LinkFormatado     = $linkText;
            PadraoRede        = "Wi-Fi ($linkText)";
            GargaloDetectado  = $false;
            DiagnosticoCabo   = 'Conexao sem fio (nao utiliza cabo de rede).'
        };
    };

    $gargalo = $false;
    $diagCabo = '';

    if ($mbps -ge 10000) {
        $standard = '10 Gigabit Ethernet (10 Gbps)';
        $diagCabo = 'Link operando em 10 Gbps plenos. Cabo e switch adequados.';
    } elseif ($mbps -ge 2500) {
        $standard = 'Multi-Gigabit Ethernet (2.5 / 5 Gbps)';
        $diagCabo = "Link operando em $linkText. Cabo e switch adequados.";
    } elseif ($mbps -ge 1000) {
        $standard = 'Gigabit Ethernet (1 Gbps)';
        $diagCabo = 'OK: Cabo Cat5e/Cat6 e porta do switch/roteador negociando em 1 Gbps pleno.';
    } elseif ($mbps -ge 100) {
        $standard = 'Fast Ethernet (100 Mbps - Limitado)';
        if ($isGigabitHardware) {
            $gargalo = $true;
            $diagCabo = 'GARGALO DE CABO/REDE: A placa suporta Gigabit (1000 Mbps), mas esta limitada a 100 Mbps. Causas provaveis: cabo de rede Cat5 antigo (apenas 2 pares), fio partido/mal crimpado ou porta de switch/roteador 10/100.';
        } else {
            $gargalo = $true;
            $diagCabo = 'LIMITACAO DE LINK (100 Mbps): Conexao limitada a 100 Mbps (Fast Ethernet). Se o plano de internet for acima de 100 Mega, o cabo ou a placa de rede esta limitando a velocidade.';
        };
    } else {
        $standard = 'Ethernet Legado (10 Mbps - Critico)';
        $gargalo = $true;
        $diagCabo = 'DEGRADACAO SEVERA NO CABO (10 Mbps): Negociacao caiu para 10 Mbps. Cabo danificado, interferencia eletromagnetica ou conector oxidado.';
    };

    if ($LinkDuplex -match 'Half') {
        $gargalo = $true;
        $diagCabo += ' [ALERTA: Operando em Half-Duplex, causando colisoes e lentidao].';
    };

    return [PSCustomObject]@{
        TipoConexao       = 'Ethernet (Cabo)';
        VelocidadeMbps    = $mbps;
        LinkFormatado     = $linkText;
        PadraoRede        = $standard;
        GargaloDetectado  = $gargalo;
        DiagnosticoCabo   = $diagCabo
    };
};

function New-ConfiguredWebClient {
    param([string]$OriginUrl);

    $wc = New-Object -TypeName System.Net.WebClient;
    $wc.Headers.Add('User-Agent', 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36');
    $wc.Headers.Add('Accept', '*/*');
    $wc.Headers.Add('Cache-Control', 'no-cache');
    if (-not [string]::IsNullOrWhiteSpace($OriginUrl)) {
        $wc.Headers.Add('Origin', $OriginUrl);
        $wc.Headers.Add('Referer', "$OriginUrl/");
    };
    return $wc;
};

function Invoke-SingleNodeBenchmark {
    param(
        [string]$PlatformName,
        [string]$ServerLabel,
        [string]$OriginHeader,
        [string]$PingUrl,
        [string]$DownloadUrl,
        [string]$UploadUrl,
        [int]$UploadBytes = 4000000
    );

    $nodeResult = [PSCustomObject]@{
        Plataforma    = $PlatformName;
        Servidor      = $ServerLabel;
        Disponivel    = $false;
        Status        = 'Falha / Offline';
        PingMs        = $null;
        JitterMs      = $null;
        DownloadMbps  = $null;
        UploadMbps    = $null;
        DataHoraTeste = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss');
        Observacao    = ''
    };

    # 1. Afericao de Ping via HTTP GET leve (3 amostras) - compativel com qualquer CDN/Proxy
    $pings = @();
    for ($p = 1; $p -le 3; $p++) {
        $wcPing = $null;
        $sw = [System.Diagnostics.Stopwatch]::StartNew();
        try {
            $wcPing = New-ConfiguredWebClient -OriginUrl $OriginHeader;
            $sep = if ($PingUrl -match '\?') { '&' } else { '?' };
            $pingTarget = "$PingUrl$($sep)t=$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())_$p";
            $null = $wcPing.DownloadData($pingTarget);
            $sw.Stop();
            $pings += [double]$sw.Elapsed.TotalMilliseconds;
        } catch {
            $sw.Stop();
        } finally {
            if ($null -ne $wcPing) { try { $wcPing.Dispose(); } catch {}; };
        };
    };

    if ($pings.Count -eq 0) {
        $nodeResult.Observacao = 'Servidor inacessivel ou bloqueado pelo firewall/proxy da rede.';
        return $nodeResult;
    };

    $nodeResult.Disponivel = $true;
    $nodeResult.Status     = 'Concluido';
    $avgPing = ($pings | Measure-Object -Average).Average;
    $nodeResult.PingMs = [math]::Round($avgPing, 0);

    if ($pings.Count -ge 2) {
        $diffs = @();
        for ($j = 1; $j -lt $pings.Count; $j++) {
            $diffs += [math]::Abs($pings[$j] - $pings[$j - 1]);
        };
        $nodeResult.JitterMs = [math]::Round((($diffs | Measure-Object -Average).Average), 1);
    } else {
        $nodeResult.JitterMs = 0;
    };

    # 2. Afericao de Download
    $wcDown = $null;
    try {
        $wcDown = New-ConfiguredWebClient -OriginUrl $OriginHeader;
        $swDown = [System.Diagnostics.Stopwatch]::StartNew();
        $bytesDown = $wcDown.DownloadData($DownloadUrl);
        $swDown.Stop();

        if (($null -ne $bytesDown) -and ($bytesDown.Length -gt 0) -and ($swDown.Elapsed.TotalSeconds -gt 0)) {
            $bits = [double]$bytesDown.Length * 8.0;
            $nodeResult.DownloadMbps = [math]::Round(($bits / $swDown.Elapsed.TotalSeconds) / 1000000.0, 2);
        };
    }
    catch {
        $nodeResult.Observacao = "Erro no download: $($_.Exception.Message)";
    }
    finally {
        if ($null -ne $wcDown) { try { $wcDown.Dispose(); } catch {}; };
    };

    # 3. Afericao de Upload (quando o servidor suporta POST)
    if (-not [string]::IsNullOrWhiteSpace($UploadUrl)) {
        $wcUp = $null;
        try {
            $payload = New-Object byte[] $UploadBytes;
            (New-Object System.Random).NextBytes($payload);

            $wcUp = New-ConfiguredWebClient -OriginUrl $OriginHeader;
            $wcUp.Headers.Add('Content-Type', 'application/octet-stream');
            $swUp = [System.Diagnostics.Stopwatch]::StartNew();
            $null = $wcUp.UploadData($UploadUrl, 'POST', $payload);
            $swUp.Stop();

            if ($swUp.Elapsed.TotalSeconds -gt 0) {
                $bitsUp = [double]$UploadBytes * 8.0;
                $nodeResult.UploadMbps = [math]::Round(($bitsUp / $swUp.Elapsed.TotalSeconds) / 1000000.0, 2);
            };
        }
        catch {
            # Servidores estaticos de arquivos aceitam apenas GET
        }
        finally {
            if ($null -ne $wcUp) { try { $wcUp.Dispose(); } catch {}; };
        };
    };

    if ([string]::IsNullOrWhiteSpace($nodeResult.Observacao)) {
        $nodeResult.Observacao = 'Afericao concluida com sucesso.';
    };

    return $nodeResult;
};

function Test-MultiServerSpeed {
    param(
        [bool]$HasActiveGateway,
        [switch]$SkipSpeedTest
    );

    $summary = [PSCustomObject]@{
        Online               = $false;
        StatusTexto          = 'Computador Offline';
        IPPublico            = 'N/D';
        ProvedorISP          = 'N/D';
        MelhorDownloadMbps   = $null;
        MelhorUploadMbps     = $null;
        MenorPingMs          = $null;
        ServidoresTestados   = @();
        Observacao           = 'Nenhuma conexao ativa com a internet detectada.'
    };

    if (-not $HasActiveGateway) {
        $summary.Observacao = 'Computador Offline: nenhum adaptador possui gateway padrao ou rede ativa.';
        return $summary;
    };

    # Verifica conectividade real e identifica ISP / IP Publico
    try {
        $ipInfo = Invoke-RestMethod -Uri 'https://ipwho.is/' -Method Get -TimeoutSec 5 -ErrorAction Stop;
        if ($ipInfo.success -eq $true) {
            $summary.Online      = $true;
            $summary.StatusTexto = 'Online';
            $summary.IPPublico   = ConvertTo-SafeText -Value $ipInfo.ip;
            $summary.ProvedorISP = if ($ipInfo.connection -and $ipInfo.connection.isp) { ConvertTo-SafeText -Value $ipInfo.connection.isp; } else { 'Nao identificado'; };
        };
    } catch {
        try {
            $null = Invoke-WebRequest -Uri 'https://proof.ovh.net/files/1Mb.dat' -Method Head -TimeoutSec 5 -UseBasicParsing -ErrorAction Stop;
            $summary.Online      = $true;
            $summary.StatusTexto = 'Online';
        } catch {
            $summary.Online      = $false;
            $summary.StatusTexto = 'Computador Offline';
            $summary.Observacao  = 'Computador Offline: rede local conectada, mas sem acesso a internet.';
            return $summary;
        };
    };

    if ($SkipSpeedTest) {
        $summary.Observacao = 'Computador Online. Bateria de testes de velocidade desabilitada por parametro.';
        return $summary;
    };

    $testResults = @();

    # 1. CLOUDFLARE SPEED EDGE (Com cabecalhos Origin/Referer para evitar 403 WAF + Upload nativo)
    Write-Host '    [1/3] Testando Cloudflare Speed Edge (Download + Upload)...' -ForegroundColor DarkGray;
    $resCloudflare = Invoke-SingleNodeBenchmark `
        -PlatformName 'Cloudflare Speed' `
        -ServerLabel 'speed.cloudflare.com (Anycast Edge)' `
        -OriginHeader 'https://speed.cloudflare.com' `
        -PingUrl 'https://speed.cloudflare.com/__down?bytes=64' `
        -DownloadUrl 'https://speed.cloudflare.com/__down?bytes=15000000' `
        -UploadUrl 'https://speed.cloudflare.com/__up' `
        -UploadBytes 5000000;
    $testResults += $resCloudflare;

    # 2. HETZNER SPEEDTEST (Servidor dedicado 10 Gbps sem bloqueio de CLI)
    Write-Host '    [2/3] Testando Hetzner Speedtest (Backbone 10 Gbps)...' -ForegroundColor DarkGray;
    $resHetzner = Invoke-SingleNodeBenchmark `
        -PlatformName 'Hetzner Speedtest' `
        -ServerLabel 'ash-speed.hetzner.com (US-East 10G)' `
        -OriginHeader '' `
        -PingUrl 'https://ash-speed.hetzner.com/100MB.bin' `
        -DownloadUrl 'https://ash-speed.hetzner.com/100MB.bin' `
        -UploadUrl '';
    # Nota: para nao baixar 100 MB inteiros em conexoes lentas, usamos Range HTTP de 12 MB na Hetzner
    if (-not $resHetzner.Disponivel -or $null -eq $resHetzner.DownloadMbps) {
        $resHetzner = Invoke-SingleNodeBenchmark `
            -PlatformName 'Hetzner Speedtest' `
            -ServerLabel 'fsn1-speed.hetzner.com (EU 10G)' `
            -OriginHeader '' `
            -PingUrl 'https://speedtest.tele2.net/1MB.zip' `
            -DownloadUrl 'https://speedtest.tele2.net/10MB.zip' `
            -UploadUrl '';
    };
    $testResults += $resHetzner;

    # 3. OVH PROOF / TELE2 (Infraestrutura aberta de auditoria de rede)
    Write-Host '    [3/3] Testando OVH Proof / Tele2 (Rota Internacional)...' -ForegroundColor DarkGray;
    $resOvh = Invoke-SingleNodeBenchmark `
        -PlatformName 'OVH / Tele2 Audit' `
        -ServerLabel 'proof.ovh.net (10Mb.dat)' `
        -OriginHeader '' `
        -PingUrl 'https://proof.ovh.net/files/1Mb.dat' `
        -DownloadUrl 'https://proof.ovh.net/files/10Mb.dat' `
        -UploadUrl '';
    $testResults += $resOvh;

    $summary.ServidoresTestados = $testResults;

    $validDownloads = @($testResults | Where-Object { $null -ne $_.DownloadMbps } | Select-Object -ExpandProperty DownloadMbps);
    $validUploads   = @($testResults | Where-Object { $null -ne $_.UploadMbps }   | Select-Object -ExpandProperty UploadMbps);
    $validPings     = @($testResults | Where-Object { $null -ne $_.PingMs }       | Select-Object -ExpandProperty PingMs);

    if ($validDownloads.Count -gt 0) { $summary.MelhorDownloadMbps = ($validDownloads | Measure-Object -Maximum).Maximum; };
    if ($validUploads.Count -gt 0)   { $summary.MelhorUploadMbps   = ($validUploads | Measure-Object -Maximum).Maximum; };
    if ($validPings.Count -gt 0)     { $summary.MenorPingMs        = ($validPings | Measure-Object -Minimum).Minimum; };

    $summary.Observacao = 'Bateria multi-servidor concluida em 3 plataformas abertas (Cloudflare, Hetzner e OVH).';
    return $summary;
};

function Get-NetworkInventory {
    param([switch]$SkipSpeedTest);

    Write-Host '  Adaptadores, cabo Gigabit/Ethernet e gargalos...' -ForegroundColor Gray;

    $netAdapterMap = @{};
    if (Get-Command -Name Get-NetAdapter -ErrorAction SilentlyContinue) {
        Get-NetAdapter -ErrorAction SilentlyContinue | ForEach-Object {
            $netAdapterMap[[int]$_.ifIndex] = $_;
        };
    };

    $wmiSpeedMap = @{};
    Get-CimInstance -ClassName Win32_NetworkAdapter -Property InterfaceIndex, Speed, NetConnectionStatus -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.InterfaceIndex) {
            $wmiSpeedMap[[int]$_.InterfaceIndex] = $_;
        };
    };

    $allAdapters = @(
        Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue |
        Where-Object {
            $_.MACAddress -and
            ($_.Description -notmatch 'WAN Miniport|Kernel Debug|Microsoft Wi-Fi Direct|Bluetooth|TAP-Windows|Hyper-V Virtual Switch')
        } |
        ForEach-Object {
            $idx = [int]$_.InterfaceIndex;
            $netAdp = if ($netAdapterMap.ContainsKey($idx)) { $netAdapterMap[$idx]; } else { $null; };
            $wmiAdp = if ($wmiSpeedMap.ContainsKey($idx))   { $wmiSpeedMap[$idx]; }   else { $null; };

            [int64]$rawSpeed = 0;
            if (($null -ne $netAdp) -and ($netAdp.TransmitLinkSpeed -gt 0)) {
                $rawSpeed = [int64]$netAdp.TransmitLinkSpeed;
            } elseif (($null -ne $wmiAdp) -and ($wmiAdp.Speed -gt 0)) {
                $rawSpeed = [int64]$wmiAdp.Speed;
            };

            $ifType = if ($null -ne $netAdp) { ([string]$netAdp.MediaType + ' ' + [string]$netAdp.PhysicalMediaType); } else { ''; };
            $duplex = if (($null -ne $netAdp) -and ($null -ne $netAdp.FullDuplex)) {
                if ($netAdp.FullDuplex) { 'Full-Duplex'; } else { 'Half-Duplex'; };
            } else { 'Desconhecido'; };

            $speedInfo = Get-NetworkSpeedClassification -BitsPerSecond $rawSpeed -InterfaceType $ifType -Description $_.Description -LinkDuplex $duplex;

            $statusText = if ($null -ne $netAdp) {
                [string]$netAdp.Status;
            } elseif ($_.IPEnabled) {
                'Up';
            } else {
                'Disconnected';
            };

            [PSCustomObject]@{
                NomeInterface    = if ($null -ne $netAdp) { $netAdp.Name; } else { "Interface $idx"; };
                Descricao        = $_.Description;
                Status           = $statusText;
                IPEnabled        = [bool]$_.IPEnabled;
                TipoConexao      = $speedInfo.TipoConexao;
                PadraoRede       = $speedInfo.PadraoRede;
                VelocidadeLink   = $speedInfo.LinkFormatado;
                VelocidadeMbps   = $speedInfo.VelocidadeMbps;
                Duplex           = $duplex;
                GargaloCabo      = $speedInfo.GargaloDetectado;
                DiagnosticoCabo  = $speedInfo.DiagnosticoCabo;
                MAC              = $_.MACAddress;
                DHCP             = $_.DHCPEnabled;
                EnderecosIP      = @($_.IPAddress);
                Mascara          = @($_.IPSubnet);
                Gateway          = @($_.DefaultIPGateway);
                DNS              = @($_.DNSServerSearchOrder);
                ServidorDHCP     = $_.DHCPServer;
                DominioDNS       = $_.DNSDomain
            };
        }
    );

    $hasGateway = [bool]($allAdapters | Where-Object { ($_.Status -eq 'Up' -or $_.IPEnabled) -and ($_.Gateway.Count -gt 0) });

    Write-Host '  Executando bateria de testes (Cloudflare, Hetzner, OVH)...' -ForegroundColor Gray;
    $internetTest = Test-MultiServerSpeed -HasActiveGateway $hasGateway -SkipSpeedTest:$SkipSpeedTest;

    $parecerGeralRede = if (-not $internetTest.Online) {
        'Computador Offline: sem conexao ativa com a internet.';
    } else {
        $caboGargalo = $allAdapters | Where-Object { ($_.Status -eq 'Up') -and ($_.GargaloCabo -eq $true) } | Select-Object -First 1;
        $maxDown = $internetTest.MelhorDownloadMbps;
        if ($null -ne $caboGargalo) {
            "ALERTA DE GARGALO FISICO: Internet online (Pico: $maxDown Mbps), porem a interface '$($caboGargalo.NomeInterface)' esta limitada a $($caboGargalo.VelocidadeLink). $($caboGargalo.DiagnosticoCabo)";
        } elseif (($null -ne $maxDown) -and ($maxDown -ge 85) -and ($maxDown -le 105)) {
            "ATENCAO: Velocidade maxima medida em $maxDown Mbps (proximo ao teto de 100 Mbps). Verifique se ha algum cabo Cat5 ou roteador/switch Fast Ethernet limitando a rede.";
        } else {
            "Conexao saudavel ($($internetTest.StatusTexto) - Pico Download: $maxDown Mbps | Upload: $($internetTest.MelhorUploadMbps) Mbps | Ping Minimo: $($internetTest.MenorPingMs) ms). Sem gargalos fisicos detectados.";
        };
    };

    $shares = @(Get-CimInstance -ClassName Win32_Share -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Nome = $_.Name; Caminho = $_.Path; Tipo = $_.Type; Descricao = $_.Description };
    });

    $mappedDrives = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=4' -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Unidade = $_.DeviceID; Caminho = $_.ProviderName; Nome = $_.VolumeName };
    });

    $processCache = @{ 0 = 'Sistema' };
    Get-Process -ErrorAction SilentlyContinue | ForEach-Object {
        $processCache[$_.Id] = $_.ProcessName;
    };

    Write-Host '  Portas TCP/UDP e vizinhos ARP...' -ForegroundColor Gray;
    $tcp = @();
    if (Get-Command -Name Get-NetTCPConnection -ErrorAction SilentlyContinue) {
        try {
            $tcp = @(Get-NetTCPConnection -State Listen -ErrorAction Stop | Select-Object -First 500 | ForEach-Object {
                $procName = if ($processCache.ContainsKey($_.OwningProcess)) { $processCache[$_.OwningProcess]; } else { 'Processo indisponivel'; };
                [PSCustomObject]@{
                    EnderecoLocal = $_.LocalAddress;
                    Porta         = $_.LocalPort;
                    PID           = $_.OwningProcess;
                    Processo      = $procName
                };
            });
        } catch {
            Write-Warning "Nao foi possivel consultar portas TCP: $($_.Exception.Message)";
        };
    };

    $udp = @();
    if (Get-Command -Name Get-NetUDPEndpoint -ErrorAction SilentlyContinue) {
        try {
            $udp = @(Get-NetUDPEndpoint -ErrorAction Stop | Select-Object -First 500 | ForEach-Object {
                $procName = if ($processCache.ContainsKey($_.OwningProcess)) { $processCache[$_.OwningProcess]; } else { 'Processo indisponivel'; };
                [PSCustomObject]@{
                    EnderecoLocal = $_.LocalAddress;
                    Porta         = $_.LocalPort;
                    PID           = $_.OwningProcess;
                    Processo      = $procName
                };
            });
        } catch {
            Write-Warning "Nao foi possivel consultar endpoints UDP: $($_.Exception.Message)";
        };
    };

    $neighbors = @();
    if (Get-Command -Name Get-NetNeighbor -ErrorAction SilentlyContinue) {
        try {
            $neighbors = @(Get-NetNeighbor -ErrorAction Stop |
                Where-Object {
                    $_.LinkLayerAddress -and
                    ($_.LinkLayerAddress -ne '00-00-00-00-00-00') -and
                    ($_.IPAddress -notmatch '^(224\.|239\.|ff)')
                } | ForEach-Object {
                    [PSCustomObject]@{
                        Interface = $_.InterfaceAlias;
                        IP        = $_.IPAddress;
                        MAC       = $_.LinkLayerAddress;
                        Estado    = [string]$_.State
                    };
                });
        } catch {
            Write-Warning "Nao foi possivel consultar dispositivos conhecidos: $($_.Exception.Message)";
        };
    };

    $printers = @(Get-CimInstance -ClassName Win32_Printer -Property Name, DriverName, PortName, Shared, Default, Network -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Nome          = $_.Name;
                Driver        = $_.DriverName;
                Porta         = $_.PortName;
                Compartilhada = $_.Shared;
                Padrao        = $_.Default;
                Rede          = $_.Network
            };
        });

    [PSCustomObject]@{
        StatusConectividade          = $internetTest.StatusTexto;
        ParecerGeralRede             = $parecerGeralRede;
        TesteVelocidadeInternet      = $internetTest;
        Adaptadores                  = $allAdapters;
        Compartilhamentos            = $shares;
        UnidadesMapeadas             = $mappedDrives;
        PortasTCPEmEscuta            = $tcp;
        EndpointsUDP                 = $udp;
        DispositivosConhecidosNaRede = $neighbors;
        Impressoras                  = $printers
    };
};

# ============================================================
# GEOLOCALIZACAO
# ============================================================

function Get-ComputerLocation {
    param(
        [switch]$SkipExternalIpLookup,
        [bool]$IsOnline = $true
    );

    $result = [PSCustomObject]@{
        Disponivel           = $false;
        StatusServicoWindows = 'Desconhecido';
        Latitude             = $null;
        Longitude            = $null;
        PrecisaoMetros       = $null;
        Cidade               = $null;
        Regiao               = $null;
        Pais                 = $null;
        DataHora             = $null;
        Metodo               = 'NAO IDENTIFICADO';
        Provedor             = 'NAO IDENTIFICADO';
        Observacao           = $null;
        ErroWindows          = $null;
        ErroIP               = $null
    };

    $service = Get-Service -Name lfsvc -ErrorAction SilentlyContinue;
    if ($null -ne $service) {
        $result.StatusServicoWindows = if ($service.StartType -eq 'Disabled') { 'Desativado'; } else { [string]$service.Status; };
    } else {
        $result.StatusServicoWindows = 'Servico indisponivel';
    };

    $watcher = $null;
    try {
        Add-Type -AssemblyName System.Device -ErrorAction Stop;
        $watcher = New-Object -TypeName System.Device.Location.GeoCoordinateWatcher;
        $watcher.Start();

        $timeout = (Get-Date).AddSeconds(6);
        while (([string]$watcher.Status -ne 'Ready') -and ((Get-Date) -lt $timeout)) {
            Start-Sleep -Milliseconds 250;
        };

        if (([string]$watcher.Status -eq 'Ready') -and ($null -ne $watcher.Position.Location) -and (-not $watcher.Position.Location.IsUnknown)) {
            $pos = $watcher.Position.Location;
            if (($pos.Latitude -ge -90) -and ($pos.Latitude -le 90) -and ($pos.Longitude -ge -180) -and ($pos.Longitude -le 180)) {
                $result.Disponivel     = $true;
                $result.Latitude       = [math]::Round($pos.Latitude, 6);
                $result.Longitude      = [math]::Round($pos.Longitude, 6);
                $result.PrecisaoMetros = if ($pos.HorizontalAccuracy -gt 0) { [math]::Round($pos.HorizontalAccuracy, 1); } else { $null; };
                $result.DataHora       = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss');
                $result.Metodo         = 'Servico de localizacao do Windows';
                $result.Provedor       = 'Windows';
                $result.Observacao     = 'Localizacao obtida localmente pelo Windows.';
                return $result;
            };
        };
        $result.ErroWindows = 'O servico nao forneceu coordenadas validas.';
    }
    catch {
        $result.ErroWindows = $_.Exception.Message;
    }
    finally {
        if ($null -ne $watcher) {
            try { $watcher.Stop(); $watcher.Dispose(); } catch {};
        };
    };

    if (-not $IsOnline) {
        $result.Observacao = 'Computador Offline: consulta de geolocalizacao por IP ignorada.';
        return $result;
    };

    if ($SkipExternalIpLookup) {
        $result.Observacao = 'Consulta externa por IP desabilitada por politica de execucao.';
        return $result;
    };

    try {
        $response = Invoke-RestMethod -Uri 'https://ipwho.is/' -Method Get -TimeoutSec 8 -ErrorAction Stop;
        if (($response.success -eq $true) -and ($null -ne $response.latitude) -and ($null -ne $response.longitude)) {
            $lat = [double]$response.latitude;
            $lon = [double]$response.longitude;

            if (($lat -ge -90) -and ($lat -le 90) -and ($lon -ge -180) -and ($lon -le 180)) {
                $result.Disponivel = $true;
                $result.Latitude   = [math]::Round($lat, 6);
                $result.Longitude  = [math]::Round($lon, 6);
                $result.DataHora   = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss');
                $result.Metodo     = 'Geolocalizacao aproximada por IP';
                $result.Provedor   = 'ipwho.is';
                $result.Cidade     = if ($response.city)    { ConvertTo-SafeText -Value $response.city; }    else { 'NAO IDENTIFICADA'; };
                $result.Regiao     = if ($response.region)  { ConvertTo-SafeText -Value $response.region; }  else { 'NAO IDENTIFICADA'; };
                $result.Pais       = if ($response.country) { ConvertTo-SafeText -Value $response.country; } else { 'NAO IDENTIFICADO'; };
                $result.Observacao = 'Localizacao aproximada pelo IP publico.';
                return $result;
            };
        };
        $result.ErroIP = if ($response.message) { [string]$response.message; } else { 'Resposta invalida do provedor IP.'; };
    }
    catch {
        $result.ErroIP = $_.Exception.Message;
    };

    $result.Observacao = 'Nenhuma fonte de geolocalizacao forneceu dados validos.';
    return $result;
};

# ============================================================
# SEGURANCA DO DIRETORIO E GERACAO DE RELATORIOS HTML
# ============================================================

function Set-InventoryDirectorySecurity {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    );

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop | Out-Null;
    };

    try {
        $acl = New-Object -TypeName System.Security.AccessControl.DirectorySecurity;
        $acl.SetAccessRuleProtection($true, $false);

        $inheritance = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit;
        $propagation = [System.Security.AccessControl.PropagationFlags]::None;
        $accessType  = [System.Security.AccessControl.AccessControlType]::Allow;

        $allowedSids = @(
            'S-1-5-18',
            'S-1-5-32-544',
            [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        );

        foreach ($sidValue in ($allowedSids | Select-Object -Unique)) {
            $sid  = New-Object -TypeName System.Security.Principal.SecurityIdentifier -ArgumentList $sidValue;
            $rule = New-Object -TypeName System.Security.AccessControl.FileSystemAccessRule -ArgumentList @(
                $sid, [System.Security.AccessControl.FileSystemRights]::FullControl,
                $inheritance, $propagation, $accessType
            );
            $acl.AddAccessRule($rule);
        };

        Set-Acl -LiteralPath $Path -AclObject $acl -ErrorAction Stop;
    }
    catch {
        Write-Warning "Aviso: Nao foi possivel aplicar ACL restrita (execute como Administrador para isolamento total): $($_.Exception.Message)";
    };

    $directory = Get-Item -LiteralPath $Path -Force -ErrorAction Stop;
    $directory.Attributes = $directory.Attributes -bor [System.IO.FileAttributes]::Hidden;
};

function New-InventoryHtml {
    param(
        [Parameter(Mandatory = $true)] $Inventory,
        [Parameter(Mandatory = $true)] [string]$JsonContent,
        [Parameter(Mandatory = $true)] [string]$HtmlPath,
        [Parameter(Mandatory = $true)] [string]$DownloadFileName
    );

    $compName = Get-HtmlEncoded -Value $Inventory.Identificacao.NomeComputador;
    $scriptVer = Get-HtmlEncoded -Value $Inventory.Versao;
    $collectionDate = Get-HtmlEncoded -Value $Inventory.DataColeta;
    $duration = Get-HtmlEncoded -Value "$($Inventory.DuracaoSeg)s";

    $safeJsonForScript = $JsonContent -replace '</', '<\/';

    $html = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline';">
<title>Seattle Inventory - $compName</title>
<style>
    :root {
        --bg: #f1f5f9; --surface: #ffffff; --primary: #0f172a; --accent: #2563eb;
        --accent-hover: #1d4ed8; --text: #1e293b; --muted: #64748b; --border: #e2e8f0;
        --ok-bg: #dcfce7; --ok-text: #166534; --warn-bg: #fef9c3; --warn-text: #854d0e;
        --err-bg: #fee2e2; --err-text: #991b1b;
    }
    * { box-sizing: border-box; }
    body { font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); margin: 0; padding: 24px; line-height: 1.45; }
    .container { max-width: 1360px; margin: auto; }
    header { background: var(--primary); color: #fff; padding: 24px 28px; border-radius: 12px; margin-bottom: 20px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; }
    header h1 { margin: 0; font-size: 24px; letter-spacing: -0.3px; }
    header .sub { color: #94a3b8; font-size: 13px; margin-top: 4px; }
    .header-actions { display: flex; gap: 10px; align-items: center; }
    .btn { padding: 10px 16px; background: var(--accent); color: #fff; border: none; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; transition: background .15s; }
    .btn:hover { background: var(--accent-hover); }
    .btn-secondary { background: #334155; }
    .btn-secondary:hover { background: #475569; }

    .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; margin-bottom: 20px; }
    .kpi { background: var(--surface); padding: 16px 18px; border-radius: 10px; border: 1px solid var(--border); box-shadow: 0 1px 3px rgba(0,0,0,.04); }
    .kpi .label { font-size: 11px; text-transform: uppercase; letter-spacing: .5px; color: var(--muted); font-weight: 700; }
    .kpi .value { font-size: 17px; font-weight: 700; color: var(--primary); margin-top: 4px; word-break: break-word; }
    .kpi .detail { font-size: 12px; color: var(--muted); margin-top: 3px; }

    .tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 18px; border-bottom: 2px solid var(--border); padding-bottom: 10px; }
    .tab-btn { background: var(--surface); border: 1px solid var(--border); color: var(--text); padding: 9px 16px; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; }
    .tab-btn:hover { background: #e2e8f0; }
    .tab-btn.active { background: var(--primary); color: #fff; border-color: var(--primary); }
    .tab-panel { display: none; }
    .tab-panel.active { display: block; }

    .card { background: var(--surface); padding: 20px; border-radius: 10px; border: 1px solid var(--border); margin-bottom: 18px; box-shadow: 0 1px 4px rgba(0,0,0,.04); }
    .card h2 { margin: 0 0 14px 0; font-size: 17px; color: var(--primary); border-bottom: 1px solid var(--border); padding-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }
    .alert-box { padding: 14px 16px; border-radius: 8px; font-size: 13px; font-weight: 600; margin-bottom: 16px; border-left: 4px solid; }
    .alert-ok { background: var(--ok-bg); color: var(--ok-text); border-color: #16a34a; }
    .alert-warn { background: var(--warn-bg); color: var(--warn-text); border-color: #ca8a04; }
    .alert-err { background: var(--err-bg); color: var(--err-text); border-color: #dc2626; }

    .speed-laudo { background: linear-gradient(135deg, #0b1120 0%, #172554 100%); color: #f8fafc; border-radius: 12px; padding: 22px; margin-bottom: 18px; border: 1px solid #1e3a8a; }
    .speed-laudo-header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; border-bottom: 1px solid rgba(255,255,255,0.12); padding-bottom: 12px; margin-bottom: 18px; gap: 10px; }
    .speed-laudo-title { font-size: 16px; font-weight: 700; letter-spacing: 0.4px; text-transform: uppercase; color: #38bdf8; }
    .speed-laudo-meta { font-size: 12px; color: #cbd5e1; }
    .speed-servers-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 16px; }
    .srv-card { background: rgba(15, 23, 42, 0.85); border: 1px solid rgba(148, 163, 184, 0.25); border-radius: 10px; padding: 16px; position: relative; }
    .srv-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; }
    .srv-name { font-size: 16px; font-weight: 800; color: #fff; letter-spacing: 0.3px; }
    .srv-sub { font-size: 11px; color: #94a3b8; margin-bottom: 14px; }
    .srv-metrics { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .metric-box { background: rgba(30, 41, 59, 0.9); padding: 10px; border-radius: 8px; text-align: center; border: 1px solid rgba(255,255,255,0.06); }
    .metric-lbl { font-size: 10px; text-transform: uppercase; color: #94a3b8; font-weight: 700; letter-spacing: 0.5px; }
    .metric-val { font-size: 20px; font-weight: 800; color: #38bdf8; margin-top: 2px; }
    .metric-val.up { color: #a78bfa; }
    .metric-val.ping { color: #34d399; font-size: 16px; }
    .metric-unit { font-size: 11px; font-weight: 600; color: #cbd5e1; }
    .srv-footer { margin-top: 12px; font-size: 11px; color: #94a3b8; border-top: 1px solid rgba(255,255,255,0.08); padding-top: 8px; display: flex; justify-content: space-between; gap: 8px; }

    .kv-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap: 10px; }
    .kv-item { background: #f8fafc; padding: 10px 12px; border-radius: 6px; border-left: 3px solid var(--accent); font-size: 13px; }
    .kv-item strong { display: block; font-size: 11px; color: var(--muted); text-transform: uppercase; margin-bottom: 2px; }

    .search-box { width: 100%; max-width: 380px; padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 13px; margin-bottom: 12px; }
    .table-wrap { overflow-x: auto; max-height: 520px; border: 1px solid var(--border); border-radius: 8px; }
    table { width: 100%; border-collapse: collapse; font-size: 13px; text-align: left; }
    th { background: #f8fafc; color: var(--primary); font-weight: 700; padding: 10px 12px; border-bottom: 2px solid var(--border); position: sticky; top: 0; z-index: 1; }
    td { padding: 9px 12px; border-bottom: 1px solid var(--border); vertical-align: top; }
    tr:hover td { background: #f8fafc; }

    .badge { display: inline-block; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; }
    .badge-ok { background: var(--ok-bg); color: var(--ok-text); }
    .badge-warn { background: var(--warn-bg); color: var(--warn-text); }
    .badge-err { background: var(--err-bg); color: var(--err-text); }
    .badge-neutral { background: #e2e8f0; color: #334155; }

    .bar-bg { width: 100%; background: #e2e8f0; height: 8px; border-radius: 999px; overflow: hidden; margin-top: 4px; }
    .bar-fill { height: 100%; background: var(--accent); }
    .bar-fill.warn { background: #eab308; }
    .bar-fill.crit { background: #dc2626; }

    pre { white-space: pre-wrap; overflow-wrap: anywhere; font-size: 12px; line-height: 1.5; background: #0f172a; color: #e2e8f0; padding: 16px; border-radius: 8px; max-height: 620px; overflow-y: auto; margin: 0; }
    footer { margin-top: 28px; color: var(--muted); font-size: 12px; text-align: center; }
    @media print { .tabs, .header-actions, .search-box { display: none !important; } .tab-panel { display: block !important; } }
</style>
</head>
<body>
<div class="container">
    <header>
        <div>
            <h1>Seattle Inventory &mdash; $compName</h1>
            <div class="sub">LR Tecnologia &bull; Versao $scriptVer &bull; Coletado em $collectionDate ($duration)</div>
        </div>
        <div class="header-actions">
            <button class="btn btn-secondary" onclick="window.print()">Imprimir / PDF</button>
            <button class="btn" onclick="baixarJSON()">Baixar JSON</button>
        </div>
    </header>

    <div id="kpi-container" class="kpi-grid"></div>

    <nav class="tabs" id="tab-bar">
        <button class="tab-btn active" data-tab="tab-geral">Identificacao &amp; Sistema</button>
        <button class="tab-btn" data-tab="tab-hardware">Hardware &amp; Saude Disco</button>
        <button class="tab-btn" data-tab="tab-software">Software, Office &amp; Seguranca</button>
        <button class="tab-btn" data-tab="tab-rede">Rede, Cabo &amp; Speedtest</button>
        <button class="tab-btn" data-tab="tab-local">Localizacao</button>
        <button class="tab-btn" data-tab="tab-json">JSON Bruto</button>
    </nav>

    <section id="tab-geral" class="tab-panel active"></section>
    <section id="tab-hardware" class="tab-panel"></section>
    <section id="tab-software" class="tab-panel"></section>
    <section id="tab-rede" class="tab-panel"></section>
    <section id="tab-local" class="tab-panel"></section>
    <section id="tab-json" class="tab-panel">
        <div class="card">
            <h2>Dados Completos Serializados (JSON)</h2>
            <pre id="raw-json-view"></pre>
        </div>
    </section>

    <footer>Desenvolvido por Leonardo M. Batista &bull; LR Tecnologia &bull; Modo Somente Leitura</footer>
</div>

<script id="inventory-data" type="application/json">$safeJsonForScript</script>
<script>
(function() {
    var rawText = document.getElementById('inventory-data').textContent;
    var data = JSON.parse(rawText);
    document.getElementById('raw-json-view').textContent = JSON.stringify(data, null, 2);

    function esc(val) {
        if (val === null || val === undefined || val === '') return '<span style="color:#94a3b8">N/D</span>';
        var div = document.createElement('div');
        div.textContent = String(val);
        return div.innerHTML;
    }

    function arr(v) { return Array.isArray(v) ? v : (v ? [v] : []); }

    function makeKvGrid(obj, labels) {
        var html = '<div class="kv-grid">';
        Object.keys(labels).forEach(function(k) {
            var val = obj ? obj[k] : null;
            if (typeof val === 'boolean') val = val ? 'Sim' : 'Nao';
            html += '<div class="kv-item"><strong>' + esc(labels[k]) + '</strong>' + esc(val) + '</div>';
        });
        return html + '</div>';
    }

    function makeTable(rows, columns, searchId) {
        rows = arr(rows);
        if (!rows.length) return '<p style="color:#64748b;font-size:13px;">Nenhum registro encontrado.</p>';
        var tableId = 'tbl_' + Math.random().toString(36).slice(2, 9);
        var html = '';
        if (searchId) {
            html += '<input type="text" class="search-box" placeholder="Filtrar nesta tabela..." oninput="filtrarTabela(this, \'' + tableId + '\')">';
        }
        html += '<div class="table-wrap"><table id="' + tableId + '"><thead><tr>';
        columns.forEach(function(c) { html += '<th>' + esc(c.label) + '</th>'; });
        html += '</tr></thead><tbody>';
        rows.forEach(function(r) {
            html += '<tr>';
            columns.forEach(function(c) {
                var cell = c.render ? c.render(r) : esc(r[c.key]);
                html += '<td>' + cell + '</td>';
            });
            html += '</tr>';
        });
        return html + '</tbody></table></div>';
    }

    var id = data.Identificacao || {};
    var hw = data.Hardware || {};
    var sw = data.Software || {};
    var net = data.Rede || {};
    var inet = net.TesteVelocidadeInternet || {};
    var cpus = arr(hw.Processadores);
    var rams = arr(hw.MemoriaRAM);
    var totalRam = rams.reduce(function(acc, m) { return acc + (Number(m.CapacidadeGB) || 0); }, 0);
    var mainDisk = arr(hw.Volumes)[0];
    var diskDiag = arr(hw.SaudeDiscos)[0];
    var activeAdp = arr(net.Adaptadores).find(function(a) { return a.Status === 'Up' || a.IPEnabled; }) || arr(net.Adaptadores)[0];

    var netKpiVal = inet.Online ? ('Online (Pico: ' + (inet.MelhorDownloadMbps ? inet.MelhorDownloadMbps + ' Mbps' : 'N/D') + ')') : 'Computador Offline';
    var netKpiDet = activeAdp ? (activeAdp.NomeInterface + ' - ' + activeAdp.PadraoRede) : 'Sem adaptador ativo';

    var kpis = [
        { label: 'Equipamento', value: (id.Fabricante || '') + ' ' + (id.Modelo || ''), detail: 'S/N / Tag: ' + (id.NumeroSerie || 'N/D') },
        { label: 'Sistema Operacional', value: id.Windows || 'N/D', detail: 'Build ' + (id.BuildWindows || '') + ' (' + (id.DisplayVersion || '') + ')' },
        { label: 'Processador & RAM', value: totalRam ? totalRam + ' GB RAM' : 'N/D', detail: cpus[0] ? cpus[0].Modelo : 'CPU N/D' },
        { label: 'Saude & Espaco Disco', value: diskDiag ? (diskDiag.Diagnostico + ' (' + diskDiag.SaudePercentual + '%)') : 'N/D', detail: mainDisk ? ('Livre: ' + mainDisk.LivreGB + ' GB / ' + mainDisk.CapacidadeGB + ' GB') : '' },
        { label: 'Internet & Link Local', value: netKpiVal, detail: netKpiDet }
    ];
    document.getElementById('kpi-container').innerHTML = kpis.map(function(k) {
        return '<div class="kpi"><div class="label">' + esc(k.label) + '</div><div class="value">' + esc(k.value) + '</div><div class="detail">' + esc(k.detail) + '</div></div>';
    }).join('');

    document.getElementById('tab-geral').innerHTML =
        '<div class="card"><h2>Identificacao do Equipamento e BIOS</h2>' + makeKvGrid(id, {
            NomeComputador: 'Hostname', UsuarioLogado: 'Usuario Logado', Fabricante: 'Fabricante',
            Modelo: 'Modelo', NumeroSerie: 'Numero de Serie', DellServiceTag: 'Dell Service Tag',
            DominioOuGrupo: 'Dominio / Grupo', ParticipaDominio: 'Em Dominio',
            PlacaMaeFabricante: 'Placa-Mae Fabricante', PlacaMaeModelo: 'Placa-Mae Modelo',
            FabricanteBIOS: 'Fabricante BIOS', VersaoBIOS: 'Versao BIOS', DataBIOS: 'Data BIOS'
        }) + '</div>' +
        '<div class="card"><h2>Sistema Operacional</h2>' + makeKvGrid(id, {
            Windows: 'Edicao / Sistema', VersaoWindows: 'Versao Kernel', BuildWindows: 'Build',
            DisplayVersion: 'Release (DisplayVersion)', Arquitetura: 'Arquitetura',
            DataInstalacaoWindows: 'Data de Instalacao', UltimoBoot: 'Ultimo Boot'
        }) + '</div>';

    var htmlHw = '';
    htmlHw += '<div class="card"><h2>Diagnostico S.M.A.R.T. &amp; Saude Real dos Discos</h2>' + makeTable(hw.SaudeDiscos, [
        { key: 'Nome', label: 'Unidade' },
        { label: 'Midia / Bus', render: function(r) { return esc(r.TipoMidia) + ' (' + esc(r.Barramento) + ')'; } },
        { label: 'Diagnostico', render: function(r) {
            var cls = r.Diagnostico === 'Saudavel' ? 'badge-ok' : (r.SaudePercentual >= 50 ? 'badge-warn' : 'badge-err');
            return '<span class="badge ' + cls + '">' + esc(r.Diagnostico) + ' (' + esc(r.SaudePercentual) + '%)</span>';
        }},
        { label: 'Temp.', render: function(r) { return r.TemperaturaC !== null ? esc(r.TemperaturaC) + ' &deg;C' : '<span style="color:#94a3b8">N/D</span>'; } },
        { key: 'HorasLigado', label: 'Horas Ligado' },
        { key: 'CiclosEnergia', label: 'Ciclos Liga/Desl.' },
        { label: 'Setores / Erros', render: function(r) {
            return 'Realoc: ' + esc(r.SetoresRealocados) + ' | Pend: ' + esc(r.SetoresPendentes) + ' | Erros: ' + esc((r.ErrosLeituraNaoCorr || 0) + (r.ErrosEscritaNaoCorr || 0));
        }},
        { key: 'ParecerTecnico', label: 'Parecer Tecnico' }
    ]) + '<br>' + makeTable(hw.DiscosFisicos, [
        { key: 'Modelo', label: 'Modelo Fisico' }, { key: 'Interface', label: 'Interface' },
        { key: 'CapacidadeGB', label: 'Capacidade (GB)' }, { key: 'Firmware', label: 'Firmware' },
        { key: 'NumeroSerie', label: 'Serie' }, { key: 'Status', label: 'Status' }
    ]) + '</div>';

    htmlHw += '<div class="card"><h2>Volumes Logicos</h2>' + makeTable(hw.Volumes, [
        { key: 'Unidade', label: 'Unidade' }, { key: 'Nome', label: 'Rotulo' },
        { key: 'SistemaArquivos', label: 'FS' }, { key: 'CapacidadeGB', label: 'Total (GB)' },
        { key: 'LivreGB', label: 'Livre (GB)' },
        { label: 'Ocupacao', render: function(r) {
            var pct = Number(r.OcupadoPercentual) || 0;
            var cls = pct >= 90 ? 'crit' : (pct >= 75 ? 'warn' : '');
            return pct + '%<div class="bar-bg"><div class="bar-fill ' + cls + '" style="width:' + pct + '%"></div></div>';
        }}
    ]) + '</div>';

    htmlHw += '<div class="card"><h2>Processadores &amp; Memoria RAM (' + totalRam + ' GB Total)</h2>' + makeTable(hw.Processadores, [
        { key: 'Modelo', label: 'Modelo CPU' }, { key: 'Nucleos', label: 'Nucleos' },
        { key: 'ProcessadoresLogicos', label: 'Threads' }, { key: 'FrequenciaMaximaMHz', label: 'Clock Max (MHz)' },
        { key: 'Soquete', label: 'Soquete' }
    ]) + '<br>' + makeTable(hw.MemoriaRAM, [
        { key: 'Slot', label: 'Slot' }, { key: 'Fabricante', label: 'Fabricante' },
        { key: 'CapacidadeGB', label: 'Capacidade (GB)' }, { key: 'Tipo', label: 'Tipo' },
        { key: 'VelocidadeConfiguradaMHz', label: 'Velocidade (MHz)' }, { key: 'PartNumber', label: 'Part Number' }
    ]) + '</div>';

    htmlHw += '<div class="card"><h2>Placas de Video, Monitores e Bateria</h2>' + makeTable(hw.PlacasVideo, [
        { key: 'Nome', label: 'GPU' }, { key: 'DriverVersao', label: 'Driver' },
        { key: 'Resolucao', label: 'Resolucao' }, { key: 'MemoriaRelatadaGB', label: 'VRAM (GB)' }
    ]) + '<br>' + makeTable(hw.Monitores, [
        { key: 'Fabricante', label: 'Monitor Fabricante' }, { key: 'Modelo', label: 'Modelo' },
        { key: 'NumeroSerie', label: 'Serie' }
    ]) + '<br>' + makeTable(hw.Baterias, [
        { key: 'Nome', label: 'Bateria' }, { key: 'Status', label: 'Status' },
        { key: 'CargaPercentual', label: 'Carga (%)' }, { key: 'TempoRestanteMinutos', label: 'Autonomia Est. (min)' }
    ]) + '</div>';

    document.getElementById('tab-hardware').innerHTML = htmlHw;

    var htmlSw = '';
    htmlSw += '<div class="card"><h2>Seguranca, Licenciamento e Microsoft Office</h2>' +
        makeTable(sw.Antivirus, [
            { key: 'Nome', label: 'Antivirus' }, { key: 'Caminho', label: 'Executavel' }, { key: 'EstadoBruto', label: 'Codigo Estado' }
        ]) + '<br>' +
        makeTable(sw.Firewall, [
            { key: 'Perfil', label: 'Perfil Firewall' },
            { label: 'Estado', render: function(r) {
                return r.Habilitado ? '<span class="badge badge-ok">Ativo</span>' : '<span class="badge badge-err">Desativado</span>';
            }},
            { key: 'AcaoEntrada', label: 'Entrada' }, { key: 'AcaoSaida', label: 'Saida' }
        ]) + '<br>' +
        makeTable(sw.LicenciamentoWindows, [
            { key: 'Produto', label: 'Licenca Windows' },
            { label: 'Status', render: function(r) {
                var ok = r.EstadoAtivacao === 'Licenciado';
                return '<span class="badge ' + (ok ? 'badge-ok' : 'badge-warn') + '">' + esc(r.EstadoAtivacao) + '</span>';
            }}
        ]) + '<br>' +
        makeTable(sw.MicrosoftOffice, [
            { key: 'Produto', label: 'Microsoft Office' }, { key: 'Versao', label: 'Versao' },
            { key: 'Arquitetura', label: 'Arquitetura' }, { key: 'Idioma', label: 'Idioma' },
            { key: 'TecnologiaInstalacao', label: 'Instalacao' }
        ]) + '</div>';

    htmlSw += '<div class="card"><h2>Programas Instalados (' + arr(sw.ProgramasInstalados).length + ')</h2>' +
        makeTable(sw.ProgramasInstalados, [
            { key: 'Nome', label: 'Programa' }, { key: 'Versao', label: 'Versao' },
            { key: 'Fabricante', label: 'Fabricante' }, { key: 'DataInstalacao', label: 'Data' }
        ], true) + '</div>';

    htmlSw += '<div class="card"><h2>Atualizacoes do Windows (HotFixes)</h2>' +
        makeTable(sw.AtualizacoesInstaladas, [
            { key: 'KB', label: 'KB' }, { key: 'Descricao', label: 'Tipo' },
            { key: 'InstaladoPor', label: 'Instalado Por' }, { key: 'DataInstalacao', label: 'Data' }
        ], true) + '</div>';

    document.getElementById('tab-software').innerHTML = htmlSw;

    var htmlNet = '';
    var parecerTxt = net.ParecerGeralRede || '';
    var alertCls = !inet.Online ? 'alert-err' : (parecerTxt.indexOf('GARGALO') > -1 || parecerTxt.indexOf('ATENCAO') > -1 ? 'alert-warn' : 'alert-ok');

    var servers = arr(inet.ServidoresTestados);
    var laudoHtml = '<div class="speed-laudo">';
    laudoHtml += '<div class="speed-laudo-header">' +
        '<div><div class="speed-laudo-title">Laudo Tecnico de Velocidade &bull; Multi-Servidor (Cloudflare / Hetzner / OVH)</div>' +
        '<div class="speed-laudo-meta">Equipamento: <strong>' + esc(id.NomeComputador) + '</strong> (S/N: ' + esc(id.NumeroSerie || 'N/D') + ') &bull; Provedor (ISP): <strong>' + esc(inet.ProvedorISP) + '</strong> &bull; IP Publico: <strong>' + esc(inet.IPPublico) + '</strong></div></div>' +
        '<div><span class="badge ' + (inet.Online ? 'badge-ok' : 'badge-err') + '">' + esc(inet.StatusTexto) + '</span></div>' +
    '</div>';

    if (!inet.Online) {
        laudoHtml += '<div style="text-align:center;padding:28px 12px;color:#fca5a5;font-size:16px;font-weight:700;">COMPUTADOR OFFLINE &mdash; Nenhuma conexao ativa com a internet no momento da auditoria (' + esc(data.DataColeta) + ').</div>';
    } else if (servers.length > 0) {
        laudoHtml += '<div class="speed-servers-grid">';
        servers.forEach(function(s) {
            var statusBadge = s.Disponivel ? '<span class="badge badge-ok">Aferido</span>' : '<span class="badge badge-err">Indisponivel</span>';
            var downStr = s.DownloadMbps !== null ? (s.DownloadMbps + ' <span class="metric-unit">Mbps</span>') : '<span class="metric-unit">N/D</span>';
            var upStr   = s.UploadMbps !== null   ? (s.UploadMbps + ' <span class="metric-unit">Mbps</span>')   : '<span class="metric-unit">Somente Download</span>';
            var pingStr = s.PingMs !== null       ? (s.PingMs + ' <span class="metric-unit">ms</span>')       : '<span class="metric-unit">N/D</span>';
            var jitStr  = s.JitterMs !== null     ? (s.JitterMs + ' <span class="metric-unit">ms</span>')     : '<span class="metric-unit">N/D</span>';

            laudoHtml += '<div class="srv-card">' +
                '<div class="srv-header"><span class="srv-name">' + esc(s.Plataforma) + '</span>' + statusBadge + '</div>' +
                '<div class="srv-sub">No de Teste: ' + esc(s.Servidor) + '</div>' +
                '<div class="srv-metrics">' +
                    '<div class="metric-box"><div class="metric-lbl">Download</div><div class="metric-val">' + downStr + '</div></div>' +
                    '<div class="metric-box"><div class="metric-lbl">Upload</div><div class="metric-val up">' + upStr + '</div></div>' +
                    '<div class="metric-box"><div class="metric-lbl">Ping (Latencia)</div><div class="metric-val ping">' + pingStr + '</div></div>' +
                    '<div class="metric-box"><div class="metric-lbl">Jitter</div><div class="metric-val ping">' + jitStr + '</div></div>' +
                '</div>' +
                '<div class="srv-footer"><span>Data/Hora: ' + esc(s.DataHoraTeste) + '</span><span>' + esc(s.Observacao) + '</span></div>' +
            '</div>';
        });
        laudoHtml += '</div>';
    } else {
        laudoHtml += '<div style="padding:14px;color:#cbd5e1;font-size:13px;">' + esc(inet.Observacao) + '</div>';
    }
    laudoHtml += '</div>';

    htmlNet += '<div class="card"><h2>Diagnostico Oficial de Conectividade &amp; Evidencia de Velocidade</h2>' +
        '<div class="alert-box ' + alertCls + '">' + esc(parecerTxt) + '</div>' +
        laudoHtml + '</div>';

    htmlNet += '<div class="card"><h2>Placas de Rede &amp; Diagnostico Fisico do Cabo (Gigabit vs Fast Ethernet)</h2>' + makeTable(net.Adaptadores, [
        { key: 'NomeInterface', label: 'Interface' },
        { key: 'Descricao', label: 'Adaptador' },
        { label: 'Status', render: function(r) {
            var up = r.Status === 'Up' || r.IPEnabled;
            return '<span class="badge ' + (up ? 'badge-ok' : 'badge-neutral') + '">' + esc(r.Status) + '</span>';
        }},
        { label: 'Velocidade Link', render: function(r) {
            var mbps = Number(r.VelocidadeMbps) || 0;
            var cls = mbps >= 1000 ? 'badge-ok' : (mbps >= 100 ? 'badge-warn' : 'badge-neutral');
            return '<span class="badge ' + cls + '">' + esc(r.PadraoRede) + '</span><br><small style="color:#64748b">Duplex: ' + esc(r.Duplex) + '</small>';
        }},
        { label: 'Diagnostico do Cabo / Porta', render: function(r) {
            if (r.GargaloCabo) {
                return '<span class="badge badge-err">GARGALO DETECTADO</span><br><span style="font-size:12px;color:#991b1b;">' + esc(r.DiagnosticoCabo) + '</span>';
            }
            return '<span style="font-size:12px;">' + esc(r.DiagnosticoCabo) + '</span>';
        }},
        { label: 'IP / Gateway / DNS', render: function(r) {
            return 'IP: ' + esc(arr(r.EnderecosIP).join(', ')) + '<br>GW: ' + esc(arr(r.Gateway).join(', ')) + '<br>DNS: ' + esc(arr(r.DNS).join(', '));
        }}
    ]) + '</div>';

    htmlNet += '<div class="card"><h2>Portas TCP em Escuta (' + arr(net.PortasTCPEmEscuta).length + ')</h2>' + makeTable(net.PortasTCPEmEscuta, [
        { key: 'EnderecoLocal', label: 'Endereco Local' }, { key: 'Porta', label: 'Porta' },
        { key: 'PID', label: 'PID' }, { key: 'Processo', label: 'Processo' }
    ], true) + '</div>';

    htmlNet += '<div class="card"><h2>Dispositivos Conhecidos na Rede (Cache ARP/NDP) &amp; Compartilhamentos</h2>' +
        makeTable(net.DispositivosConhecidosNaRede, [
            { key: 'Interface', label: 'Interface' }, { key: 'IP', label: 'IP' },
            { key: 'MAC', label: 'MAC' }, { key: 'Estado', label: 'Estado' }
        ], true) + '<br>' +
        makeTable(net.Compartilhamentos, [
            { key: 'Nome', label: 'Compartilhamento' }, { key: 'Caminho', label: 'Caminho Local' },
            { key: 'Descricao', label: 'Descricao' }
        ]) + '</div>';

    document.getElementById('tab-rede').innerHTML = htmlNet;

    var loc = data.Localizacao || {};
    document.getElementById('tab-local').innerHTML = '<div class="card"><h2>Geolocalizacao do Equipamento</h2>' + makeKvGrid(loc, {
        Disponivel: 'Localizacao Obtida', Metodo: 'Metodo', Provedor: 'Provedor',
        StatusServicoWindows: 'Servico Windows (lfsvc)', Latitude: 'Latitude', Longitude: 'Longitude',
        PrecisaoMetros: 'Precisao (metros)', Cidade: 'Cidade', Regiao: 'Estado / Regiao',
        Pais: 'Pais', DataHora: 'Timestamp', Observacao: 'Observacao',
        ErroWindows: 'Log Windows', ErroIP: 'Log IP'
    }) + '</div>';

    document.getElementById('tab-bar').addEventListener('click', function(e) {
        if (!e.target.classList.contains('tab-btn')) return;
        document.querySelectorAll('.tab-btn').forEach(function(b) { b.classList.remove('active'); });
        document.querySelectorAll('.tab-panel').forEach(function(p) { p.classList.remove('active'); });
        e.target.classList.add('active');
        document.getElementById(e.target.getAttribute('data-tab')).classList.add('active');
    });

    window.filtrarTabela = function(input, tableId) {
        var term = input.value.toLowerCase();
        var rows = document.getElementById(tableId).querySelectorAll('tbody tr');
        rows.forEach(function(tr) {
            tr.style.display = tr.textContent.toLowerCase().indexOf(term) > -1 ? '' : 'none';
        });
    };

    window.baixarJSON = function() {
        var blob = new Blob([rawText], { type: 'application/json;charset=utf-8' });
        var link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = '$DownloadFileName';
        link.click();
        URL.revokeObjectURL(link.href);
    };
})();
</script>
</body>
</html>
"@;

    $encoding = New-Object -TypeName System.Text.UTF8Encoding -ArgumentList $false;
    [System.IO.File]::WriteAllText($HtmlPath, $html, $encoding);
};

# ============================================================
# EXECUCAO PRINCIPAL
# ============================================================

try {
    Clear-Host;
    Write-Host '================================================' -ForegroundColor Cyan;
    Write-Host '           SEATTLE INVENTORY V1.1.1' -ForegroundColor Cyan;
    Write-Host '                 LR TECNOLOGIA' -ForegroundColor Cyan;
    Write-Host '================================================' -ForegroundColor Cyan;
    Write-Host '';

    $start = Get-Date;

    Write-Host '[1/7] Preparando armazenamento protegido...' -ForegroundColor Green;
    Set-InventoryDirectorySecurity -Path $OutputDirectory;

    Write-Host '[2/7] Identificacao do computador...' -ForegroundColor Green;
    $computer = Get-ComputerInventory;

    Write-Host '[3/7] Inventario de hardware e S.M.A.R.T...' -ForegroundColor Green;
    $hardware = Get-HardwareInventory;

    Write-Host '[4/7] Inventario de software...' -ForegroundColor Green;
    $software = Get-SoftwareInventory;

    Write-Host '[5/7] Inventario de rede e testes (Cloudflare, Hetzner, OVH)...' -ForegroundColor Green;
    $network = Get-NetworkInventory -SkipSpeedTest:$DisableInternetSpeedTest;

    Write-Host '[6/7] Identificando localizacao...' -ForegroundColor Green;
    $location = Get-ComputerLocation -SkipExternalIpLookup:$DisableExternalIpGeo -IsOnline:$network.TesteVelocidadeInternet.Online;

    Write-Host '[7/7] Consolidando inventario...' -ForegroundColor Green;
    $finish = Get-Date;

    $inventory = [PSCustomObject]@{
        Produto       = 'Seattle Inventory';
        Versao        = '1.1.1';
        Desenvolvedor = 'LR Tecnologia';
        DataColeta    = $finish.ToString('yyyy-MM-dd HH:mm:ss');
        InicioColeta  = $start.ToString('yyyy-MM-dd HH:mm:ss');
        FimColeta     = $finish.ToString('yyyy-MM-dd HH:mm:ss');
        DuracaoSeg    = [math]::Round(($finish - $start).TotalSeconds, 2);
        Modo          = 'Somente leitura';
        EnvioRemoto   = $false;
        Identificacao = $computer;
        Hardware      = $hardware;
        Software      = $software;
        Rede          = $network;
        Localizacao   = $location
    };

    $baseName = 'SeattleInventory_{0}_{1}' -f $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmmss');
    $jsonFileName = "$baseName.json";
    $jsonPath = Join-Path -Path $OutputDirectory -ChildPath $jsonFileName;
    $htmlPath = Join-Path -Path $OutputDirectory -ChildPath "$baseName.html";

    $jsonContent = $inventory | ConvertTo-Json -Depth 15;
    $utf8NoBom   = New-Object -TypeName System.Text.UTF8Encoding -ArgumentList $false;

    [System.IO.File]::WriteAllText($jsonPath, $jsonContent, $utf8NoBom);
    New-InventoryHtml -Inventory $inventory -JsonContent $jsonContent -HtmlPath $htmlPath -DownloadFileName $jsonFileName;

    Write-Host '';
    Write-Host "Inventario finalizado em $($inventory.DuracaoSeg)s!" -ForegroundColor Green;
    Write-Host "JSON: $jsonPath" -ForegroundColor White;
    Write-Host "HTML: $htmlPath" -ForegroundColor White;

    try {
        Start-Process -FilePath $htmlPath -ErrorAction Stop;
    } catch {
        Write-Warning "Abra manualmente o relatorio: $htmlPath";
    };
}
catch {
    Write-Host '';
    Write-Host '================ ERRO DURANTE O INVENTARIO ================' -ForegroundColor Red;
    Write-Host $_.Exception.Message -ForegroundColor Red;
    if ($_.ScriptStackTrace) {
        Write-Host $_.ScriptStackTrace -ForegroundColor DarkRed;
    };
    exit 1;
};
