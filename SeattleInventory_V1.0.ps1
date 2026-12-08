# ============================================================
# SEATTLE INVENTORY V1.0.6
# LR Tecnologia
# Inventario local de hardware, software e rede
#
# Compatibilidade: Windows 10/11 | PowerShell 5.1+
# Modo: Somente Leitura | Execucao Local
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$DisableExternalIpGeo
)

$ErrorActionPreference = 'Continue'$ProgressPreference = 'SilentlyContinue'

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path$env:ProgramData "LR Tecnologia\Seattle\Inventarios\$env:COMPUTERNAME"
}

# ============================================================
# FUNCOES AUXILIARES
# ============================================================

function ConvertTo-GB {
    param($Bytes)
    if ($null -eq$Bytes -or [double]$Bytes -le 0) { return$null }
    return [math]::Round(([double]$Bytes / 1GB), 2)
}

function ConvertTo-SafeText {
    param($Value)
    if ($null -eq$Value) { return '' }
    $text = [string]$Value -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
    return $text.Trim()
}

function Get-HtmlEncoded {
    param($Value)
    if ($null -eq$Value) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Format-CimDate {
    param($DateValue)

    if ($null -eq $DateValue) { return$null }

    if ($DateValue -is [datetime]) {
        return $DateValue.ToString('yyyy-MM-dd HH:mm:ss')
    }

    $str = [string]$DateValue

    if ($str -match '/Date\((-?\d+)\)/') {
        $ms = [int64]$Matches[1]$epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
        return $epoch.AddMilliseconds($ms).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')
    }

    if ($str -match '^\d{14}\.\d{6}[+-]\d{3}$') {
        try {
            return [System.Management.ManagementDateTimeConverter]::ToDateTime($str).ToString('yyyy-MM-dd HH:mm:ss')
        } catch {}
    }

    return (ConvertTo-SafeText $str)
}

function Get-ValidSerialNumber {
    param($Value)
    $serial = ConvertTo-SafeText$Value
    if ([string]::IsNullOrWhiteSpace($serial)) { return$null }

    $invalidValues = @(
        'TO BE FILLED BY O.E.M.', 'DEFAULT STRING', 'SYSTEM SERIAL NUMBER',
        'NONE', 'UNKNOWN', 'NOT APPLICABLE', 'N/A', '123456789', '0'
    )

    if ($invalidValues -contains $serial.ToUpperInvariant()) { return$null }
    return $serial
}

function Get-MemoryType {
    param([int]$Code)$types = @{
        0 = 'Desconhecido'; 20 = 'DDR'; 21 = 'DDR2'; 22 = 'DDR2 FB-DIMM'
        24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2'
        29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5'
    }
    if ($types.ContainsKey($Code)) { return $types[$Code] }
    return "Codigo SMBIOS $Code"
}

function Get-MemoryManufacturer {
    param($Manufacturer)
    $value = ConvertTo-SafeText$Manufacturer
    if (-not $value) { return 'Nao identificado' }

    $map = @{
        '014F' = 'Transcend'; '04CB' = 'A-DATA'; '04CD' = 'G.Skill'
        '04B3' = 'Kingston';  '0198' = 'Kingston'; '04F1' = 'Corsair'
        '02FE' = 'Micron';    '04A3' = 'Samsung'; '04B0' = 'Samsung'
        '04F0' = 'SK Hynix';  '04F2' = 'SK Hynix'; '080A' = 'Crucial'
    }

    $key = ($value -replace '^0x', '').ToUpperInvariant()
    if ($map.ContainsKey($key)) { return $map[$key] }
    return $value
}

# ============================================================
# COLETORES DE INVENTARIO
# ============================================================

function Get-InstalledSoftware {
    $paths = @(
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )

    $items = foreach ($path in$paths) {
        Get-ItemProperty -Path $path -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName } |
            ForEach-Object {
                [PSCustomObject]@{
                    Nome            = ConvertTo-SafeText $_.DisplayName
                    Versao          = ConvertTo-SafeText $_.DisplayVersion
                    Fabricante      = ConvertTo-SafeText $_.Publisher
                    DataInstalacao  = ConvertTo-SafeText $_.InstallDate
                    LocalInstalacao = ConvertTo-SafeText $_.InstallLocation
                }
            }
    }

    return @($items | Sort-Object Nome, Versao -Unique)
}

function Get-OfficeInventory {
    $c2rPaths = @(
        'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration'
    )

    $c2r =$null
    foreach ($path in$c2rPaths) {
        $candidate = Get-ItemProperty -Path$path -ErrorAction SilentlyContinue
        if ($candidate -and$candidate.VersionToReport) {
            $c2r =$candidate
            break
        }
    }

    $results = @(
        if ($c2r) {
            $releaseIds = @(([string]$c2r.ProductReleaseIds -split ',') | ForEach-Object { $_.Trim() } \vert{} Where-Object {$_ })

            foreach ($releaseId in$releaseIds) {
                $productName = switch -Regex ($releaseId) {
                    '^ProPlus2024Volume$'      { 'Microsoft Office LTSC Professional Plus 2024'; break }
                    '^Standard2024Volume$'     { 'Microsoft Office LTSC Standard 2024'; break }
                    '^ProPlus2021Volume$'      { 'Microsoft Office LTSC Professional Plus 2021'; break }
                    '^Standard2021Volume$'     { 'Microsoft Office LTSC Standard 2021'; break }
                    '^ProPlus2019Volume$'      { 'Microsoft Office Professional Plus 2019'; break }
                    '^Standard2019Volume$'     { 'Microsoft Office Standard 2019'; break }
                    '^O365ProPlusRetail$'      { 'Microsoft 365 Apps for enterprise'; break }
                    '^O365BusinessRetail$'     { 'Microsoft 365 Apps for business'; break }
                    '^HomeBusiness2024Retail$' { 'Microsoft Office Home and Business 2024'; break }
                    '^HomeStudent2024Retail$'  { 'Microsoft Office Home and Student 2024'; break }
                    default                    { "Microsoft Office ($releaseId)" }
                }

                $architecture = switch ([string]$c2r.Platform) {
                    'x64'   { '64 bits' }
                    'x86'   { '32 bits' }
                    default { 'Nao identificado' }
                }

                $rawLang = (ConvertTo-SafeText$c2r.ClientCulture).ToLowerInvariant()
                $language = switch ($rawLang) {
                    'pt-br' { 'Portugues (Brasil)' }
                    'en-us' { 'Ingles (Estados Unidos)' }
                    ''      { 'Nao identificado' }
                    default { $rawLang }
                }

                $channel = ConvertTo-SafeText$c2r.UpdateChannel
                if (-not $channel) {$channel = 'Nao identificado' }

                [PSCustomObject]@{
                    Produto              = $productName
                    IdentificadorProduto = $releaseId
                    Versao               = ConvertTo-SafeText $c2r.VersionToReport
                    Arquitetura          = $architecture
                    Idioma               = $language
                    CanalAtualizacao     = $channel
                    TecnologiaInstalacao = 'Click-to-Run'
                    LocalInstalacao      = ConvertTo-SafeText $c2r.InstallationPath
                }
            }
        }
    )

    if ($results.Count -eq 0) {$uninstallPaths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        )

        $results = @(
            foreach ($path in$uninstallPaths) {
                Get-ItemProperty -Path $path -ErrorAction SilentlyContinue |
                    Where-Object {
                        $_.DisplayName -match 'Microsoft (365|Office|Visio|Project)'
                    } |
                    ForEach-Object {
                        $arch = 'Nao identificada'
                        if ($path -match 'WOW6432Node' -or$_.InstallLocation -match 'Program Files \(x86\)') {
                            $arch = '32 bits'
                        } elseif ($_.InstallLocation -match 'Program Files') {$arch = '64 bits'
                        }

                        [PSCustomObject]@{
                            Produto              = ConvertTo-SafeText $_.DisplayName
                            IdentificadorProduto = 'Nao identificado'
                            Versao               = ConvertTo-SafeText $_.DisplayVersion
                            Arquitetura          = $arch
                            Idioma               = 'Nao identificado'
                            CanalAtualizacao     = 'Nao identificado'
                            TecnologiaInstalacao = 'Registro de desinstalacao'
                            LocalInstalacao      = ConvertTo-SafeText $_.InstallLocation
                        }
                    }
            }
        )
    }

    if ($results.Count -eq 0) {
        return @([PSCustomObject]@{
            Produto              = 'Microsoft Office nao identificado'
            IdentificadorProduto = 'Nao identificado'
            Versao               = 'Nao identificada'
            Arquitetura          = 'Nao identificada'
            Idioma               = 'Nao identificada'
            CanalAtualizacao     = 'Nao identificado'
            TecnologiaInstalacao = 'Nao identificada'
            LocalInstalacao      = $null
        })
    }

    return @($results | Sort-Object Produto, Versao -Unique)
}

function Get-ComputerInventory {
    $computer = Get-CimInstance Win32_ComputerSystem -Property Manufacturer, Model, Domain, PartOfDomain$bios     = Get-CimInstance Win32_BIOS -Property SerialNumber, Manufacturer, SMBIOSBIOSVersion, ReleaseDate
    $board    = Get-CimInstance Win32_BaseBoard -Property Manufacturer, Product, Version, SerialNumber$os       = Get-CimInstance Win32_OperatingSystem -Property Caption, Version, BuildNumber, OSArchitecture, InstallDate, LastBootUpTime
    $product  = Get-CimInstance Win32_ComputerSystemProduct -Property IdentifyingNumber -ErrorAction SilentlyContinue$registry = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue

    $serial = Get-ValidSerialNumber$bios.SerialNumber
    if (-not $serial) { $serial = Get-ValidSerialNumber$product.IdentifyingNumber }

    $manufacturer = ConvertTo-SafeText$computer.Manufacturer
    $serviceTag = if ($manufacturer -match 'Dell') { $serial } else {$null }

    [PSCustomObject]@{
        NomeComputador         = $env:COMPUTERNAME
        UsuarioLogado          = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        Fabricante             = $manufacturer
        Modelo                 = ConvertTo-SafeText $computer.Model
        DominioOuGrupo         = $computer.Domain
        ParticipaDominio       = $computer.PartOfDomain
        NumeroSerie            = $serial
        NumeroSerieBIOS        = ConvertTo-SafeText $bios.SerialNumber
        IdentificadorSMBIOS    = ConvertTo-SafeText $product.IdentifyingNumber
        DellServiceTag         = $serviceTag
        DellExpressServiceCode = 'Nao disponivel'
        FabricanteBIOS         = ConvertTo-SafeText $bios.Manufacturer
        VersaoBIOS             = ConvertTo-SafeText $bios.SMBIOSBIOSVersion
        DataBIOS               = Format-CimDate $bios.ReleaseDate
        PlacaMaeFabricante     = ConvertTo-SafeText $board.Manufacturer
        PlacaMaeModelo         = ConvertTo-SafeText $board.Product
        PlacaMaeVersao         = ConvertTo-SafeText $board.Version
        PlacaMaeNumeroSerie    = ConvertTo-SafeText $board.SerialNumber
        Windows                = ConvertTo-SafeText $os.Caption
        VersaoWindows          = $os.Version
        BuildWindows           = $os.BuildNumber
        Arquitetura            = $os.OSArchitecture
        EdicaoWindows          = $registry.EditionID
        DisplayVersion         = $registry.DisplayVersion
        DataInstalacaoWindows  = Format-CimDate $os.InstallDate
        UltimoBoot             = Format-CimDate $os.LastBootUpTime
    }
}

# ============================================================
# DIAGNOSTICO S.M.A.R.T. DE DISCOS (ESTILO CRYSTALDISKINFO)
# ============================================================

function Get-DiskSmartDiagnostics {
    $diagnostics = @()

    $wmiPredictStatus = @{}
    $wmiPredictData   = @{}

    try {
        Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop | ForEach-Object {
            $key = ($_.InstanceName -replace '_0$', '').ToUpperInvariant()
            $wmiPredictStatus[$key] = $_
        }
        Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction Stop | ForEach-Object {
            $key = ($_.InstanceName -replace '_0$', '').ToUpperInvariant()
            $wmiPredictData[$key] = $_.VendorSpecific
        }
    } catch {
        # Requer privilegios de Administrador para ler raw SMART bytes via root\wmi
    }

    $smartAttrNames = @{
        0x01 = 'Read Error Rate'
        0x05 = 'Reallocated Sectors Count'
        0x09 = 'Power-On Hours'
        0x0C = 'Power Cycle Count'
        0xA8 = 'SATA PHY Error Count'
        0xAA = 'Available Reserved Space'
        0xAB = 'SSD Program Fail Count'
        0xAC = 'SSD Erase Fail Count'
        0xAD = 'SSD Wear Leveling Count'
        0xAE = 'Unexpected Power Loss Count'
        0xB7 = 'SATA Downshift Count'
        0xB8 = 'End-to-End Error'
        0xBB = 'Reported Uncorrectable Errors'
        0xBE = 'Airflow Temperature'
        0xC2 = 'Temperature'
        0xC4 = 'Reallocation Event Count'
        0xC5 = 'Current Pending Sector Count'
        0xC6 = 'Uncorrectable Sector Count'
        0xC7 = 'UltraDMA CRC Error Count'
        0xE7 = 'SSD Life Left'
        0xE8 = 'Available Reserved Space'
        0xE9 = 'Media Wearout Indicator'
        0xF1 = 'Total Host Writes'
        0xF2 = 'Total Host Reads'
    }

    if (Get-Command Get-PhysicalDisk -ErrorAction SilentlyContinue) {
        $hasRel = [bool](Get-Command Get-StorageReliabilityCounter -ErrorAction SilentlyContinue)
        $allPhysicalDisks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue)

        $diagnostics = @($allPhysicalDisks | ForEach-Object {
            $disk = $_
            $rel  = if ($hasRel) { Get-StorageReliabilityCounter -PhysicalDisk $disk -ErrorAction SilentlyContinue } else { $null }

            $parsedSmart = @()
            $ssdLifeLeft = $null
            $reallocated = 0
            $pending     = 0
            $uncorrect   = 0
            $predictFail = $false

            $cleanSerial = if ($disk.SerialNumber) { $disk.SerialNumber.Trim() } else { '' }
            $cleanName   = if ($disk.FriendlyName) { ($disk.FriendlyName -replace ' ', '_') } else { '' }

            $matchedKey = $wmiPredictData.Keys | Where-Object {
                ($cleanSerial -and $_ -like "*$cleanSerial*") -or ($cleanName -and $_ -like "*$cleanName*")
            } | Select-Object -First 1

            if (-not $matchedKey -and $wmiPredictData.Count -eq 1 -and $allPhysicalDisks.Count -eq 1) {
                $matchedKey = $wmiPredictData.Keys | Select-Object -First 1
            }

            if ($matchedKey -and $wmiPredictStatus.ContainsKey($matchedKey)) {
                $predictFail = [bool]$wmiPredictStatus[$matchedKey].PredictFailure
            }

            if ($matchedKey -and $wmiPredictData.ContainsKey($matchedKey)) {
                $bytes = $wmiPredictData[$matchedKey]
                for ($i = 2; $i -le ($bytes.Length - 12); $i += 12) {
                    $id = $bytes[$i]
                    if ($id -eq 0) { continue }

                    $currentVal = $bytes[$i + 3]
                    $worstVal   = $bytes[$i + 4]
                    [int64]$rawVal = 0
                    for ($b = 0; $b -lt 6; $b++) {
                        $rawVal += ([int64]$bytes[$i + 5 + $b]) -shl (8 * $b)
                    }

                    $attrName = if ($smartAttrNames.ContainsKey([int]$id)) { $smartAttrNames[[int]$id] } else { "Atributo 0x$($id.ToString('X2'))" }

                    if ($id -in @(0xE7, 0xE9, 0xAA)) { $ssdLifeLeft = $currentVal }
                    if ($id -eq 0x05) { $reallocated = $rawVal }
                    if ($id -eq 0xC5) { $pending     = $rawVal }
                    if ($id -eq 0xC6) { $uncorrect   = $rawVal }

                    $parsedSmart += [PSCustomObject]@{
                        IDHex    = "0x$($id.ToString('X2'))"
                        Atributo = $attrName
                        Atual    = $currentVal
                        Pior     = $worstVal
                        Bruto    = $rawVal
                    }
                }
            }

            $wearPct        = if ($rel -and $null -ne $rel.Wear)                   { [int]$rel.Wear }                     else { $null }
            $readErrorsUnc  = if ($rel -and $null -ne $rel.ReadErrorsUncorrected)  { [int64]$rel.ReadErrorsUncorrected }  else { 0 }
            $writeErrorsUnc = if ($rel -and $null -ne $rel.WriteErrorsUncorrected) { [int64]$rel.WriteErrorsUncorrected } else { 0 }
            $tempC          = if ($rel -and $null -ne $rel.Temperature)            { [int]$rel.Temperature }              else { $null }
            $tempMaxC       = if ($rel -and $null -ne $rel.TemperatureMax)         { [int]$rel.TemperatureMax }           else { $null }
            $powerOnHours   = if ($rel -and $null -ne $rel.PowerOnHours)           { [int64]$rel.PowerOnHours }           else { $null }
            $powerCycles    = if ($rel -and $null -ne $rel.StartStopCycleCount)    { [int64]$rel.StartStopCycleCount }    else { $null }

            $healthScore = 100
            $findings = @()

            if ($null -ne $wearPct -and $wearPct -gt 0) {
                $healthScore = [math]::Max(0, 100 - $wearPct)
                $findings += "Desgaste de celulas NAND: $wearPct%"
            } elseif ($null -ne $ssdLifeLeft -and $ssdLifeLeft -gt 0 -and $ssdLifeLeft -le 100) {
                $healthScore = [int]$ssdLifeLeft
                $findings += "Vida util restante SMART: $ssdLifeLeft%"
            }

            if ($reallocated -gt 0) {
                $healthScore -= [math]::Min(40, $reallocated * 5)
                $findings += "Setores realocados detectados ($reallocated)"
            }
            if ($pending -gt 0) {
                $healthScore -= [math]::Min(40, $pending * 10)
                $findings += "Setores pendentes/instaveis ($pending)"
            }
            if ($uncorrect -gt 0 -or $readErrorsUnc -gt 0 -or $writeErrorsUnc -gt 0) {
                $healthScore -= 35
                $findings += "Erros de leitura/escrita nao corrigidos"
            }
            if ($null -ne $tempC -and $tempC -ge 55) {
                $healthScore -= 10
                $findings += "Temperatura elevada ($tempC C)"
            }
            if ($predictFail -or [string]$disk.HealthStatus -ne 'Healthy') {
                $healthScore = [math]::Min($healthScore, 20)
                $findings += "Alerta critico de falha iminente reportado pelo controlador"
            }

            $healthScore = [math]::Max(0, [math]::Min(100, $healthScore))

            $diagStatus = if ($healthScore -ge 80 -and [string]$disk.HealthStatus -eq 'Healthy' -and -not $predictFail) {
                'Saudavel'
            } elseif ($healthScore -ge 50) {
                'Alerta (Desgaste / Atencao)'
            } else {
                'Critico (Risco de Falha)'
            }

            if ($findings.Count -eq 0) {
                $findings += 'Nenhum erro critico ou degradacao severa detectada nos contadores SMART.'
            }

            [PSCustomObject]@{
                Nome                  = $disk.FriendlyName
                NumeroSerie           = ConvertTo-SafeText $disk.SerialNumber
                TipoMidia             = [string]$disk.MediaType
                Barramento            = [string]$disk.BusType
                StatusControlador     = [string]$disk.HealthStatus
                StatusOperacional     = [string]$disk.OperationalStatus
                FalhaIminenteSMART    = $predictFail
                SaudePercentual       = $healthScore
                Diagnostico           = $diagStatus
                DesgasteSSDPercentual = $wearPct
                TemperaturaC          = $tempC
                TemperaturaMaximaC    = $tempMaxC
                HorasLigado           = $powerOnHours
                CiclosEnergia         = $powerCycles
                ErrosLeituraNaoCorr   = $readErrorsUnc
                ErrosEscritaNaoCorr   = $writeErrorsUnc
                SetoresRealocados     = $reallocated
                SetoresPendentes      = $pending
                ParecerTecnico        = ($findings -join '; ')
                AtributosSMART        = $parsedSmart
            }
        })
    }

    return $diagnostics
}

function Get-HardwareInventory {
    Write-Host '  Processador...' -ForegroundColor Gray
    $cpu = @(Get-CimInstance Win32_Processor -Property Name, Manufacturer, NumberOfCores, NumberOfLogicalProcessors, CurrentClockSpeed, MaxClockSpeed, SocketDesignation |
        ForEach-Object {
            [PSCustomObject]@{
                Modelo               = ConvertTo-SafeText $_.Name
                Fabricante           = ConvertTo-SafeText $_.Manufacturer
                Nucleos              = $_.NumberOfCores
                ProcessadoresLogicos = $_.NumberOfLogicalProcessors
                FrequenciaAtualMHz   = $_.CurrentClockSpeed
                FrequenciaMaximaMHz  = $_.MaxClockSpeed
                Soquete              = $_.SocketDesignation
            }
        })

    Write-Host '  Memoria RAM...' -ForegroundColor Gray
    $memory = @(Get-CimInstance Win32_PhysicalMemory -Property Manufacturer, Capacity, Speed, ConfiguredClockSpeed, SMBIOSMemoryType, SerialNumber, PartNumber, BankLabel, DeviceLocator |
        ForEach-Object {
            [PSCustomObject]@{
                Fabricante               = Get-MemoryManufacturer $_.Manufacturer
                CapacidadeGB             = ConvertTo-GB $_.Capacity
                VelocidadeMHz            = $_.Speed
                VelocidadeConfiguradaMHz = $_.ConfiguredClockSpeed
                Tipo                     = Get-MemoryType ([int]$_.SMBIOSMemoryType)
                NumeroSerie              = ConvertTo-SafeText $_.SerialNumber
                PartNumber               = ConvertTo-SafeText $_.PartNumber
                Banco                    = $_.BankLabel
                Slot                     = $_.DeviceLocator
            }
        })

    Write-Host '  Placas de video...' -ForegroundColor Gray
    $gpu = @(Get-CimInstance Win32_VideoController -Property Name, AdapterCompatibility, DriverVersion, VideoProcessor, CurrentHorizontalResolution, CurrentVerticalResolution, AdapterRAM |
        ForEach-Object {
            $res = if ($_.CurrentHorizontalResolution -and$_.CurrentVerticalResolution) {
                "$($_.CurrentHorizontalResolution)x$($_.CurrentVerticalResolution)"
            } else { $null }

            [PSCustomObject]@{
                Nome              = ConvertTo-SafeText $_.Name
                Fabricante        = ConvertTo-SafeText $_.AdapterCompatibility
                DriverVersao      = $_.DriverVersion
                ProcessadorVideo  = ConvertTo-SafeText $_.VideoProcessor
                Resolucao         = $res
                MemoriaRelatadaGB = ConvertTo-GB $_.AdapterRAM
            }
        })

    Write-Host '  Discos fisicos e volumes...' -ForegroundColor Gray
    $disks = @(Get-CimInstance Win32_DiskDrive -Property Model, Manufacturer, SerialNumber, InterfaceType, MediaType, Size, FirmwareRevision, Status, DeviceID |
        ForEach-Object {
            [PSCustomObject]@{
                Modelo        = ConvertTo-SafeText $_.Model
                Fabricante    = ConvertTo-SafeText $_.Manufacturer
                NumeroSerie   = ConvertTo-SafeText $_.SerialNumber
                Interface     = $_.InterfaceType
                TipoMidia     = $_.MediaType
                CapacidadeGB  = ConvertTo-GB $_.Size
                Firmware      = ConvertTo-SafeText $_.FirmwareRevision
                Status        = $_.Status
                Identificador = $_.DeviceID
            }
        })

    $volumes = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' -Property DeviceID, VolumeName, FileSystem, ProviderName, Size, FreeSpace |
        ForEach-Object {
            $type = if ($_.VolumeName -match 'Google Drive|OneDrive|Dropbox' -or$_.ProviderName) {
                'Possivel unidade virtual ou sincronizada'
            } else { 'Unidade local' }

            $freePct = if ($_.Size -gt 0) { [math]::Round(($_.FreeSpace / $_.Size) * 100, 1) } else {$null }
            $usedPct = if ($_.Size -gt 0) { [math]::Round((($_.Size -$_.FreeSpace) / $_.Size) * 100, 1) } else {$null }

            [PSCustomObject]@{
                Unidade           = $_.DeviceID
                Nome              = ConvertTo-SafeText $_.VolumeName
                SistemaArquivos   = $_.FileSystem
                TipoUnidade       = $type
                CapacidadeGB      = ConvertTo-GB $_.Size
                LivreGB           = ConvertTo-GB $_.FreeSpace
                LivrePercentual   = $freePct
                OcupadoPercentual = $usedPct
            }
        })

    Write-Host '  Saude profunda dos discos (S.M.A.R.T.)...' -ForegroundColor Gray
    $diskHealth = @(Get-DiskSmartDiagnostics)

    Write-Host '  Monitores e USB...' -ForegroundColor Gray
    $monitors = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID -ErrorAction SilentlyContinue |
        ForEach-Object {
            $name   = -join ($_.UserFriendlyName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ })
            $serial = -join ($_.SerialNumberID   | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ })
            $mfg    = -join ($_.ManufacturerName | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ })

            [PSCustomObject]@{
                Fabricante  = ConvertTo-SafeText $mfg
                Modelo      = ConvertTo-SafeText $name
                NumeroSerie = ConvertTo-SafeText $serial
                Ativo       = $_.Active
            }
        } | Where-Object { $_.Fabricante -or $_.Modelo -or$_.NumeroSerie })

    $usb = @(Get-CimInstance Win32_PnPEntity -Filter "PNPDeviceID LIKE 'USB%'" -Property Name, Manufacturer, Status, PNPDeviceID -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Nome          = ConvertTo-SafeText $_.Name
                Fabricante    = ConvertTo-SafeText $_.Manufacturer
                Status        = $_.Status
                Identificador = $_.PNPDeviceID
            }
        })

    Write-Host '  Sensores termicos e bateria...' -ForegroundColor Gray
    $temperatures = @(Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                TemperaturaC = [math]::Round(($_.CurrentTemperature / 10) - 273.15, 1)
                Metodo       = 'Zona termica ACPI'
            }
        })

    $battery = @(Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            Nome                 = ConvertTo-SafeText $_.Name
            Fabricante           = ConvertTo-SafeText $_.Manufacturer
            NumeroSerie          = ConvertTo-SafeText $_.SerialNumber
            Status               = $_.Status
            CargaPercentual      = $_.EstimatedChargeRemaining
            TempoRestanteMinutos = $_.EstimatedRunTime
            Quimica              = $_.Chemistry
        }
    })

    $batteryDesign = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            Fabricante            = ConvertTo-SafeText $_.ManufacturerName
            Nome                  = ConvertTo-SafeText $_.DeviceName
            CapacidadeOriginalmWh = $_.DesignedCapacity
            NumeroSerie           = ConvertTo-SafeText $_.SerialNumber
        }
    })

    $batteryFull = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ CapacidadeAtualmWh = $_.FullChargedCapacity }
    })

    [PSCustomObject]@{
        Processadores          = $cpu
        MemoriaRAM             = $memory
        PlacasVideo            = $gpu
        DiscosFisicos          = $disks
        SaudeDiscos            = $diskHealth
        Volumes                = $volumes
        Monitores              = $monitors
        DispositivosUSB        = $usb
        SensoresTermicos       = $temperatures
        Baterias               = $battery
        DadosCapacidadeBateria = $batteryDesign
        CapacidadeAtualBateria = $batteryFull
    }
}

function Get-SoftwareInventory {
    Write-Host '  Programas instalados...' -ForegroundColor Gray
    $programs = @(Get-InstalledSoftware)

    Write-Host '  Microsoft Office...' -ForegroundColor Gray
    $office = @(Get-OfficeInventory)

    Write-Host '  Licenciamento Windows...' -ForegroundColor Gray
    $license = @(
        Get-CimInstance SoftwareLicensingProduct -Filter "PartialProductKey IS NOT NULL AND Name LIKE 'Windows%'" -Property Name, Description, LicenseStatus -ErrorAction SilentlyContinue |
        ForEach-Object {
            $status = switch ([int]$_.LicenseStatus) {
                0 { 'Nao licenciado' }; 1 { 'Licenciado' }; 2 { 'Carencia inicial' }
                3 { 'Carencia adicional' }; 4 { 'Carencia nao genuina' }; 5 { 'Notificacao' }
                6 { 'Carencia estendida' }; default { 'Indeterminado' }
            }

            [PSCustomObject]@{
                Produto        = $_.Name
                Descricao      = $_.Description
                EstadoAtivacao = $status
                ChaveProduto   = '[NAO COLETADA]'
            }
        }
    )

    Write-Host '  Antivirus e Firewall...' -ForegroundColor Gray
    $antivirus = @(
        Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntivirusProduct -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Nome          = $_.displayName
                Caminho       = $_.pathToSignedProductExe
                EstadoBruto   = $_.productState
                Interpretacao = 'Estado bruto coletado; requer validacao especifica do produto'
            }
        }
    )

    $firewall = @()
    if (Get-Command Get-NetFirewallProfile -ErrorAction SilentlyContinue) {
        try {
            $firewall = @(Get-NetFirewallProfile -ErrorAction Stop | ForEach-Object {
                [PSCustomObject]@{
                    Perfil      = $_.Name
                    Habilitado  = $_.Enabled
                    AcaoEntrada = [string]$_.DefaultInboundAction
                    AcaoSaida   = [string]$_.DefaultOutboundAction
                }
            })
        } catch {
            Write-Warning "Nao foi possivel consultar o Firewall: $($_.Exception.Message)"
        }
    }

    Write-Host '  Atualizacoes e Drivers...' -ForegroundColor Gray
    $updates = @(Get-HotFix -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            KB             = $_.HotFixID
            Descricao      = $_.Description
            InstaladoPor   = $_.InstalledBy
            DataInstalacao = Format-CimDate $_.InstalledOn
        }
    })

    $drivers = @(Get-CimInstance Win32_PnPSignedDriver -Property DeviceName, Manufacturer, DriverVersion, DriverDate, IsSigned, DriverProviderName -ErrorAction SilentlyContinue |
        Where-Object { $_.DeviceName } |
        ForEach-Object {
            [PSCustomObject]@{
                Dispositivo = ConvertTo-SafeText $_.DeviceName
                Fabricante  = ConvertTo-SafeText $_.Manufacturer
                Versao      = $_.DriverVersion
                Data        = Format-CimDate $_.DriverDate
                Assinado    = $_.IsSigned
                Provedor    = ConvertTo-SafeText $_.DriverProviderName
            }
        })

    [PSCustomObject]@{
        ProgramasInstalados    = $programs
        MicrosoftOffice        = $office
        LicenciamentoWindows   = $license
        Antivirus              = $antivirus
        Firewall               = $firewall
        AtualizacoesInstaladas = $updates
        Drivers                = $drivers
    }
}

# ============================================================
# REDE E CLASSIFICACAO GIGABIT / FAST ETHERNET / WI-FI
# ============================================================

function Get-NetworkSpeedClassification {
    param(
        [int64]$BitsPerSecond,
        [string]$InterfaceType,
        [string]$Description
    )

    $isWifi = ($InterfaceType -match 'Wireless|802\.11|Wi-Fi') -or ($Description -match 'Wi-Fi|Wireless|802\.11|WLAN')

    if ($BitsPerSecond -le 0) {
        return [PSCustomObject]@{
            TipoConexao    = if ($isWifi) { 'Wi-Fi (Sem Fio)' } else { 'Ethernet / Cabo' }
            VelocidadeMbps = 0
            LinkFormatado  = 'Desconectado / N/D'
            PadraoRede     = 'Sem link ativo'
        }
    }

    $mbps = [math]::Round($BitsPerSecond / 1000000, 0)
    $gbps = [math]::Round($BitsPerSecond / 1000000000, 2)
    $linkText = if ($mbps -ge 1000) { "$gbps Gbps ($mbps Mbps)" } else { "$mbps Mbps" }

    if ($isWifi) {
        return [PSCustomObject]@{
            TipoConexao    = 'Wi-Fi (Sem Fio)'
            VelocidadeMbps = $mbps
            LinkFormatado  = $linkText
            PadraoRede     = "Wi-Fi ($linkText)"
        }
    }

    $standard = if ($mbps -ge 10000) {
        '10 Gigabit Ethernet (10 Gbps)'
    } elseif ($mbps -ge 2500) {
        'Multi-Gigabit Ethernet (2.5 / 5 Gbps)'
    } elseif ($mbps -ge 1000) {
        'Gigabit Ethernet (1 Gbps)'
    } elseif ($mbps -ge 100) {
        'Fast Ethernet (100 Mbps - Nao Gigabit)'
    } else {
        'Ethernet Legado (10 Mbps)'
    }

    return [PSCustomObject]@{
        TipoConexao    = 'Ethernet (Cabo)'
        VelocidadeMbps = $mbps
        LinkFormatado  = $linkText
        PadraoRede     = $standard
    }
}

function Get-NetworkInventory {
    Write-Host '  Adaptadores e classificacao Gigabit/Ethernet...' -ForegroundColor Gray

    $netAdapterMap = @{}
    if (Get-Command Get-NetAdapter -ErrorAction SilentlyContinue) {
        Get-NetAdapter -ErrorAction SilentlyContinue | ForEach-Object {
            $netAdapterMap[[int]$_.ifIndex] = $_
        }
    }

    $wmiSpeedMap = @{}
    Get-CimInstance Win32_NetworkAdapter -Property InterfaceIndex, Speed, NetConnectionStatus -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.InterfaceIndex) {
            $wmiSpeedMap[[int]$_.InterfaceIndex] = $_
        }
    }

    $allAdapters = @(
        Get-CimInstance Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue |
        Where-Object {
            $_.MACAddress -and
            $_.Description -notmatch 'WAN Miniport|Kernel Debug|Microsoft Wi-Fi Direct|Bluetooth|TAP-Windows|Hyper-V Virtual Switch'
        } |
        ForEach-Object {
            $idx = [int]$_.InterfaceIndex
            $netAdp = if ($netAdapterMap.ContainsKey($idx)) { $netAdapterMap[$idx] } else { $null }
            $wmiAdp = if ($wmiSpeedMap.ContainsKey($idx))   { $wmiSpeedMap[$idx] }   else { $null }

            [int64]$rawSpeed = 0
            if ($netAdp -and $netAdp.TransmitLinkSpeed -gt 0) {
                $rawSpeed = [int64]$netAdp.TransmitLinkSpeed
            } elseif ($wmiAdp -and $wmiAdp.Speed -gt 0) {
                $rawSpeed = [int64]$wmiAdp.Speed
            }

            $ifType = if ($netAdp) { [string]$netAdp.MediaType + ' ' + [string]$netAdp.PhysicalMediaType } else { '' }
            $speedInfo = Get-NetworkSpeedClassification -BitsPerSecond $rawSpeed -InterfaceType $ifType -Description $_.Description

            $statusText = if ($netAdp) {
                [string]$netAdp.Status
            } elseif ($_.IPEnabled) {
                'Up'
            } else {
                'Disconnected'
            }

            [PSCustomObject]@{
                NomeInterface  = if ($netAdp) { $netAdp.Name } else { "Interface $idx" }
                Descricao      = $_.Description
                Status         = $statusText
                IPEnabled      = [bool]$_.IPEnabled
                TipoConexao    = $speedInfo.TipoConexao
                PadraoRede     = $speedInfo.PadraoRede
                VelocidadeLink = $speedInfo.LinkFormatado
                VelocidadeMbps = $speedInfo.VelocidadeMbps
                MAC            = $_.MACAddress
                DHCP           = $_.DHCPEnabled
                EnderecosIP    = @($_.IPAddress)
                Mascara        = @($_.IPSubnet)
                Gateway        = @($_.DefaultIPGateway)
                DNS            = @($_.DNSServerSearchOrder)
                ServidorDHCP   = $_.DHCPServer
                DominioDNS     = $_.DNSDomain
            }
        }
    )

    $shares = @(Get-CimInstance Win32_Share -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Nome = $_.Name; Caminho = $_.Path; Tipo = $_.Type; Descricao = $_.Description }
    })

    $mappedDrives = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=4' -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Unidade = $_.DeviceID; Caminho = $_.ProviderName; Nome = $_.VolumeName }
    })

    $processCache = @{ 0 = 'Sistema' }
    Get-Process -ErrorAction SilentlyContinue | ForEach-Object {
        $processCache[$_.Id] = $_.ProcessName
    }

    Write-Host '  Portas TCP/UDP e vizinhos ARP...' -ForegroundColor Gray
    $tcp = @()
    if (Get-Command Get-NetTCPConnection -ErrorAction SilentlyContinue) {
        try {
            $tcp = @(Get-NetTCPConnection -State Listen -ErrorAction Stop | Select-Object -First 500 | ForEach-Object {
                $procName = if ($processCache.ContainsKey($_.OwningProcess)) { $processCache[$_.OwningProcess] } else { 'Processo indisponivel' }
                [PSCustomObject]@{
                    EnderecoLocal = $_.LocalAddress
                    Porta         = $_.LocalPort
                    PID           = $_.OwningProcess
                    Processo      = $procName
                }
            })
        } catch {
            Write-Warning "Nao foi possivel consultar portas TCP: $($_.Exception.Message)"
        }
    }

    $udp = @()
    if (Get-Command Get-NetUDPEndpoint -ErrorAction SilentlyContinue) {
        try {
            $udp = @(Get-NetUDPEndpoint -ErrorAction Stop | Select-Object -First 500 | ForEach-Object {
                $procName = if ($processCache.ContainsKey($_.OwningProcess)) { $processCache[$_.OwningProcess] } else { 'Processo indisponivel' }
                [PSCustomObject]@{
                    EnderecoLocal = $_.LocalAddress
                    Porta         = $_.LocalPort
                    PID           = $_.OwningProcess
                    Processo      = $procName
                }
            })
        } catch {
            Write-Warning "Nao foi possivel consultar endpoints UDP: $($_.Exception.Message)"
        }
    }

    $neighbors = @()
    if (Get-Command Get-NetNeighbor -ErrorAction SilentlyContinue) {
        try {
            $neighbors = @(Get-NetNeighbor -ErrorAction Stop |
                Where-Object {
                    $_.LinkLayerAddress -and
                    $_.LinkLayerAddress -ne '00-00-00-00-00-00' -and
                    $_.IPAddress -notmatch '^(224\.|239\.|ff)'
                } | ForEach-Object {
                    [PSCustomObject]@{
                        Interface = $_.InterfaceAlias
                        IP        = $_.IPAddress
                        MAC       = $_.LinkLayerAddress
                        Estado    = [string]$_.State
                    }
                })
        } catch {
            Write-Warning "Nao foi possivel consultar dispositivos conhecidos: $($_.Exception.Message)"
        }
    }

    $printers = @(Get-CimInstance Win32_Printer -Property Name, DriverName, PortName, Shared, Default, Network -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Nome          = $_.Name
                Driver        = $_.DriverName
                Porta         = $_.PortName
                Compartilhada = $_.Shared
                Padrao        = $_.Default
                Rede          = $_.Network
            }
        })

    [PSCustomObject]@{
        Adaptadores                  = $allAdapters
        Compartilhamentos            = $shares
        UnidadesMapeadas             = $mappedDrives
        PortasTCPEmEscuta            = $tcp
        EndpointsUDP                 = $udp
        DispositivosConhecidosNaRede = $neighbors
        Impressoras                  = $printers
    }
}

# ============================================================
# GEOLOCALIZACAO
# ============================================================

function Get-ComputerLocation {
    param([switch]$SkipExternalIpLookup)

    $result = [PSCustomObject]@{
        Disponivel           = $false
        StatusServicoWindows = 'Desconhecido'
        Latitude             = $null
        Longitude            = $null
        PrecisaoMetros       = $null
        Cidade               = $null
        Regiao               = $null
        Pais                 = $null
        DataHora             = $null
        Metodo               = 'NAO IDENTIFICADO'
        Provedor             = 'NAO IDENTIFICADO'
        Observacao           = $null
        ErroWindows          = $null
        ErroIP               = $null
    }

    $service = Get-Service -Name lfsvc -ErrorAction SilentlyContinue
    if ($service) {
        $result.StatusServicoWindows = if ($service.StartType -eq 'Disabled') { 'Desativado' } else { [string]$service.Status }
    } else {
        $result.StatusServicoWindows = 'Servico indisponivel'
    }

    $watcher = $null
    try {
        Add-Type -AssemblyName System.Device -ErrorAction Stop
        $watcher = New-Object System.Device.Location.GeoCoordinateWatcher
        $watcher.Start()

        $timeout = (Get-Date).AddSeconds(6)
        while ([string]$watcher.Status -ne 'Ready' -and (Get-Date) -lt $timeout) {
            Start-Sleep -Milliseconds 250
        }

        if ([string]$watcher.Status -eq 'Ready' -and $watcher.Position.Location -and -not $watcher.Position.Location.IsUnknown) {
            $pos = $watcher.Position.Location
            if ($pos.Latitude -ge -90 -and $pos.Latitude -le 90 -and $pos.Longitude -ge -180 -and $pos.Longitude -le 180) {
                $result.Disponivel     = $true
                $result.Latitude       = [math]::Round($pos.Latitude, 6)
                $result.Longitude      = [math]::Round($pos.Longitude, 6)
                $result.PrecisaoMetros = if ($pos.HorizontalAccuracy -gt 0) { [math]::Round($pos.HorizontalAccuracy, 1) } else { $null }
                $result.DataHora       = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                $result.Metodo         = 'Servico de localizacao do Windows'
                $result.Provedor       = 'Windows'
                $result.Observacao     = 'Localizacao obtida localmente pelo Windows.'
                return $result
            }
        }
        $result.ErroWindows = 'O servico nao forneceu coordenadas validas.'
    }
    catch {
        $result.ErroWindows = $_.Exception.Message
    }
    finally {
        if ($null -ne $watcher) {
            try { $watcher.Stop(); $watcher.Dispose() } catch {}
        }
    }

    if ($SkipExternalIpLookup) {
        $result.Observacao = 'Consulta externa por IP desabilitada por politica de execucao.'
        return $result
    }

    try {
        $response = Invoke-RestMethod -Uri 'https://ipwho.is/' -Method Get -TimeoutSec 8 -ErrorAction Stop
        if ($response.success -eq $true -and $null -ne $response.latitude -and $null -ne $response.longitude) {
            $lat = [double]$response.latitude
            $lon = [double]$response.longitude

            if ($lat -ge -90 -and $lat -le 90 -and $lon -ge -180 -and $lon -le 180) {
                $result.Disponivel = $true
                $result.Latitude   = [math]::Round($lat, 6)
                $result.Longitude  = [math]::Round($lon, 6)
                $result.DataHora   = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                $result.Metodo     = 'Geolocalizacao aproximada por IP'
                $result.Provedor   = 'ipwho.is'
                $result.Cidade     = if ($response.city)    { ConvertTo-SafeText $response.city }    else { 'NAO IDENTIFICADA' }
                $result.Regiao     = if ($response.region)  { ConvertTo-SafeText $response.region }  else { 'NAO IDENTIFICADA' }
                $result.Pais       = if ($response.country) { ConvertTo-SafeText $response.country } else { 'NAO IDENTIFICADO' }
                $result.Observacao = 'Localizacao aproximada pelo IP publico.'
                return $result
            }
        }
        $result.ErroIP = if ($response.message) { [string]$response.message } else { 'Resposta invalida do provedor IP.' }
    }
    catch {
        $result.ErroIP = $_.Exception.Message
    }

    $result.Observacao = 'Nenhuma fonte de geolocalizacao forneceu dados validos.'
    return $result
}

# ============================================================
# SEGURANCA DO DIRETORIO E GERACAO DE RELATORIOS
# ============================================================

function Set-InventoryDirectorySecurity {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop | Out-Null
    }

    try {
        $acl = New-Object System.Security.AccessControl.DirectorySecurity
        $acl.SetAccessRuleProtection($true, $false)

        $inheritance = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit
        $propagation = [System.Security.AccessControl.PropagationFlags]::None
        $accessType  = [System.Security.AccessControl.AccessControlType]::Allow

        $allowedSids = @(
            'S-1-5-18',
            'S-1-5-32-544',
            [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        )

        foreach ($sidValue in ($allowedSids | Select-Object -Unique)) {
            $sid  = New-Object System.Security.Principal.SecurityIdentifier($sidValue)
            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
                $sid, [System.Security.AccessControl.FileSystemRights]::FullControl,
                $inheritance, $propagation, $accessType
            )
            $acl.AddAccessRule($rule)
        }

        Set-Acl -LiteralPath $Path -AclObject $acl -ErrorAction Stop
    }
    catch {
        Write-Warning "Aviso: Nao foi possivel aplicar ACL restrita (execute como Administrador para isolamento total): $($_.Exception.Message)"
    }

    $directory = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    $directory.Attributes = $directory.Attributes -bor [System.IO.FileAttributes]::Hidden
}

function New-InventoryHtml {
    param(
        [Parameter(Mandatory = $true)] $Inventory,
        [Parameter(Mandatory = $true)] [string]$JsonContent,
        [Parameter(Mandatory = $true)] [string]$HtmlPath,
        [Parameter(Mandatory = $true)] [string]$DownloadFileName
    )

    $compName = Get-HtmlEncoded $Inventory.Identificacao.NomeComputador
    $scriptVer = Get-HtmlEncoded $Inventory.Versao
    $collectionDate = Get-HtmlEncoded $Inventory.DataColeta
    $duration = Get-HtmlEncoded "$($Inventory.DuracaoSeg)s"

    $safeJsonForScript = $JsonContent -replace '</', '<\/'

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
