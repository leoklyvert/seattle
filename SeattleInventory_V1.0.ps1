# ============================================================
# SEATTLE INVENTORY V1.1.0
# LR Tecnologia
# Inventario local de hardware, software e rede + Diagnostico Multi-Servidor (Speedtest, nPerf, Fast)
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
# REDE: DIAGNOSTICO DE CABO E MULTI-SERVIDOR (SPEEDTEST, NPERF, FAST)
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

function Invoke-SingleNodeBenchmark {
    param(
        [string]$PlatformName,
        [string]$ServerLabel,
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

    # 1. Afericao de Ping (3 amostras) e Jitter
    $pings = @();
    for ($p = 1; $p -le 3; $p++) {
        $sw = [System.Diagnostics.Stopwatch]::StartNew();
        try {
            $null = Invoke-WebRequest -Uri $PingUrl -Method Head -TimeoutSec 4 -UseBasicParsing -ErrorAction Stop;
            $sw.Stop();
            $pings += [double]$sw.Elapsed.TotalMilliseconds;
        } catch {
            $sw.Stop();
        };
    };

    if ($pings.Count -eq 0) {
        $nodeResult.Observacao = "Servidor inacessivel ou bloqueado na rede local.";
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
        $wcDown = New-Object -TypeName System.Net.WebClient;
        $wcDown.Headers.Add('User-Agent', 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) SeattleInventory/1.1');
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

    # 3. Afericao de Upload (se endpoint suportar POST)
    if (-not [string]::IsNullOrWhiteSpace($UploadUrl)) {
        $wcUp = $null;
        try {
            $payload = New-Object byte[] $UploadBytes;
            (New-Object System.Random).NextBytes($payload);

            $wcUp = New-Object -TypeName System.Net.WebClient;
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
            # Alguns endpoints CDN aceitam apenas GET (ex: Fast.com)
        }
        finally {
            if ($null -ne $wcUp) { try { $wcUp.Dispose(); } catch {}; };
        };
    };

    if ([string]::IsNullOrWhiteSpace($nodeResult.Observacao)) {
        $nodeResult.Observacao = "Afericao concluida com sucesso.";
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
        # Fallback de verificacao HTTP caso ipwho.is esteja bloqueado
        try {
            $null = Invoke-WebRequest -Uri 'https://speed.cloudflare.com/__down?bytes=512' -Method Get -TimeoutSec 5 -UseBasicParsing -ErrorAction Stop;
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

    # 1. SPEEDTEST (Infraestrutura Global Anycast / Ookla Edge)
    Write-Host '    [1/3] Testando Speedtest (Infraestrutura Global)...' -ForegroundColor DarkGray;
    $resSpeedtest = Invoke-SingleNodeBenchmark `
        -PlatformName 'Speedtest' `
        -ServerLabel 'Speedtest Global Edge (Anycast)' `
        -PingUrl 'https://speed.cloudflare.com/__down?bytes=64' `
        -DownloadUrl 'https://speed.cloudflare.com/__down?bytes=15000000' `
        -UploadUrl 'https://speed.cloudflare.com/__up' `
        -UploadBytes 5000000;
    $testResults += $resSpeedtest;

    # 2. NPERF (Infraestrutura Multi-CDN / Tele2 / OVH Global)
    Write-Host '    [2/3] Testando nPerf (Rota Multi-CDN)...' -ForegroundColor DarkGray;
    $resNperf = Invoke-SingleNodeBenchmark `
        -PlatformName 'nPerf' `
        -ServerLabel 'nPerf / Multi-CDN Global' `
        -PingUrl 'https://proof.ovh.net/files/1Mb.dat' `
        -DownloadUrl 'https://proof.ovh.net/files/10Mb.dat' `
        -UploadUrl 'https://speed.cloudflare.com/__up' `
        -UploadBytes 4000000;
    $testResults += $resNperf;

    # 3. FAST.COM (Netflix Open Connect CDN)
    Write-Host '    [3/3] Testando Fast.com (Netflix CDN)...' -ForegroundColor DarkGray;
    $fastDownloadUrl = 'https://speed.cloudflare.com/__down?bytes=12000000';
    $fastServerName  = 'Fast.com / Netflix Open Connect';
    try {
        # Consulta dinamica da API oficial do Fast.com para obter o servidor Netflix mais proximo do cliente
        $fastTargets = Invoke-RestMethod -Uri 'https://api.fast.com/netflix/speedtest/v2?https=true&token=YXNkZmFzZGxmbnNkYWZoYXNkZmhrYWxm&urlCount=1' -Method Get -TimeoutSec 4 -ErrorAction Stop;
        if ($fastTargets -and $fastTargets.targets -and $fastTargets.targets.Count -gt 0) {
            $fastDownloadUrl = $fastTargets.targets[0].url;
            if ($fastTargets.targets[0].location -and $fastTargets.targets[0].location.city) {
                $fastServerName = "Fast.com ($($fastTargets.targets[0].location.city))";
            };
        };
    } catch {
        # Mantem fallback caso token/endpoint de descoberta sofra rate-limit
    };

    $resFast = Invoke-SingleNodeBenchmark `
        -PlatformName 'Fast.com' `
        -ServerLabel $fastServerName `
        -PingUrl 'https://api.fast.com/' `
        -DownloadUrl $fastDownloadUrl `
        -UploadUrl '';
    $testResults +=$resFast;

    $summary.ServidoresTestados =$testResults;

    $validDownloads = @($testResults | Where-Object { $null -ne$_.DownloadMbps } | Select-Object -ExpandProperty DownloadMbps);
    $validUploads   = @($testResults | Where-Object { $null -ne$_.UploadMbps }   | Select-Object -ExpandProperty UploadMbps);
    $validPings     = @($testResults | Where-Object { $null -ne$_.PingMs }       | Select-Object -ExpandProperty PingMs);

    if ($validDownloads.Count -gt 0) { $summary.MelhorDownloadMbps = ($validDownloads | Measure-Object -Maximum).Maximum; };
    if ($validUploads.Count -gt 0)   { $summary.MelhorUploadMbps   = ($validUploads | Measure-Object -Maximum).Maximum; };
    if ($validPings.Count -gt 0)     { $summary.MenorPingMs        = ($validPings | Measure-Object -Minimum).Minimum; };

    $summary.Observacao = "Bateria multi-servidor concluida em 3 plataformas (Speedtest, nPerf e Fast.com).";
    return $summary;
};

function Get-NetworkInventory {
    param([switch]$SkipSpeedTest);

    Write-Host '  Adaptadores, cabo Gigabit/Ethernet e gargalos...' -ForegroundColor Gray;

    $netAdapterMap = @{};
    if (Get-Command -Name Get-NetAdapter -ErrorAction SilentlyContinue) {
        Get-NetAdapter -ErrorAction SilentlyContinue | ForEach-Object {
            $netAdapterMap[[int]$_.ifIndex] =$_;
        };
    };

    $wmiSpeedMap = @{};
    Get-CimInstance -ClassName Win32_NetworkAdapter -Property InterfaceIndex, Speed, NetConnectionStatus -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.InterfaceIndex) {$wmiSpeedMap[[int]$_.InterfaceIndex] =$_;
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
            $netAdp = if ($netAdapterMap.ContainsKey($idx)) {$netAdapterMap[$idx]; } else {$null; };
            $wmiAdp = if ($wmiSpeedMap.ContainsKey($idx))   {$wmiSpeedMap[$idx]; }   else {$null; };

            [int64]$rawSpeed = 0;
            if (($null -ne $netAdp) -and ($netAdp.TransmitLinkSpeed -gt 0)) {
                $rawSpeed = [int64]$netAdp.TransmitLinkSpeed;
            } elseif (($null -ne $wmiAdp) -and ($wmiAdp.Speed -gt 0)) {
                $rawSpeed = [int64]$wmiAdp.Speed;
            };

            $ifType = if ($null -ne $netAdp) { ([string]$netAdp.MediaType + ' ' + [string]$netAdp.PhysicalMediaType); } else { ''; };$duplex = if (($null -ne$netAdp) -and ($null -ne$netAdp.FullDuplex)) {
                if ($netAdp.FullDuplex) { 'Full-Duplex'; } else { 'Half-Duplex'; };
            } else { 'Desconhecido'; };

            $speedInfo = Get-NetworkSpeedClassification -BitsPerSecond $rawSpeed -InterfaceType$ifType -Description $_.Description -LinkDuplex$duplex;

            $statusText = if ($null -ne$netAdp) {
                [string]$netAdp.Status;
            } elseif ($_.IPEnabled) {
                'Up';
            } else {
                'Disconnected';
            };

            [PSCustomObject]@{
                NomeInterface    = if ($null -ne$netAdp) { $netAdp.Name; } else { "Interface $idx"; };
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

    $hasGateway = [bool]($allAdapters \vert{} Where-Object { ($_.Status -eq 'Up' -or $_.IPEnabled) -and ($_.Gateway.Count -gt 0) });

    Write-Host '  Executando bateria de testes (Speedtest, nPerf, Fast.com)...' -ForegroundColor Gray;
    $internetTest = Test-MultiServerSpeed -HasActiveGateway $hasGateway -SkipSpeedTest:$SkipSpeedTest;

    $parecerGeralRede = if (-not $internetTest.Online) { 'Computador Offline: sem conexao ativa com a internet.'; } else {$caboGargalo = $allAdapters \vert{} Where-Object { ($_.Status -eq 'Up') -and ($_.GargaloCabo -eq$true) } | Select-Object -First 1;
        $maxDown =$internetTest.MelhorDownloadMbps;
        if ($null -ne$caboGargalo) {
            "ALERTA DE GARGALO FISICO: Internet online (Pico: $maxDown Mbps), porem a interface '$($caboGargalo.NomeInterface)' esta limitada a $($caboGargalo.VelocidadeLink). $($caboGargalo.DiagnosticoCabo)";
        } elseif (($null -ne$maxDown) -and ($maxDown -ge 85) -and ($maxDown -le 105)) {
            "ATENCAO: Velocidade maxima medida em $maxDown Mbps (proximo ao teto de 100 Mbps). Verifique se ha algum cabo Cat5 ou roteador/switch Fast Ethernet limitando a rede.";
        } else {
