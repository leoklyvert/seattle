# ============================================================
# SEATTLE INVENTORY V1.0.5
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

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'

# Garante TLS 1.2+ para chamadas HTTPS (Windows 10 / PS 5.1)
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $env:ProgramData "LR Tecnologia\Seattle\Inventarios\$env:COMPUTERNAME"
}

# ============================================================
# FUNCOES AUXILIARES
# ============================================================

function ConvertTo-GB {
    param($Bytes)
    if ($null -eq $Bytes -or [double]$Bytes -le 0) { return $null }
    return [math]::Round(([double]$Bytes / 1GB), 2)
}

function ConvertTo-SafeText {
    param($Value)
    if ($null -eq $Value) { return '' }
    $text = [string]$Value -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
    return $text.Trim()
}

function Get-HtmlEncoded {
    param($Value)
    if ($null -eq $Value) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Get-ValidSerialNumber {
    param($Value)
    $serial = ConvertTo-SafeText $Value
    if ([string]::IsNullOrWhiteSpace($serial)) { return $null }

    $invalidValues = @(
        'TO BE FILLED BY O.E.M.', 'DEFAULT STRING', 'SYSTEM SERIAL NUMBER',
        'NONE', 'UNKNOWN', 'NOT APPLICABLE', 'N/A', '123456789', '0'
    )

    if ($invalidValues -contains $serial.ToUpperInvariant()) { return $null }
    return $serial
}

function Get-MemoryType {
    param([int]$Code)
    $types = @{
        0 = 'Desconhecido'; 20 = 'DDR'; 21 = 'DDR2'; 22 = 'DDR2 FB-DIMM'
        24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2'
        29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5'
    }
    if ($types.ContainsKey($Code)) { return $types[$Code] }
    return "Codigo SMBIOS $Code"
}

function Get-MemoryManufacturer {
    param($Manufacturer)
    $value = ConvertTo-SafeText $Manufacturer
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

    $items = foreach ($path in $paths) {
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

    $c2r = $null
    foreach ($path in $c2rPaths) {
        $candidate = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
        if ($candidate -and $candidate.VersionToReport) {
            $c2r = $candidate
            break
        }
    }

    $results = @(
        if ($c2r) {
            $releaseIds = @(([string]$c2r.ProductReleaseIds -split ',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })

            foreach ($releaseId in $releaseIds) {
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

                $rawLang = (ConvertTo-SafeText $c2r.ClientCulture).ToLowerInvariant()
                $language = switch ($rawLang) {
                    'pt-br' { 'Portugues (Brasil)' }
                    'en-us' { 'Ingles (Estados Unidos)' }
                    ''      { 'Nao identificado' }
                    default { $rawLang }
                }

                $channel = ConvertTo-SafeText $c2r.UpdateChannel
                if (-not $channel) { $channel = 'Nao identificado' }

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

    if ($results.Count -eq 0) {
        $uninstallPaths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        )

        $results = @(
            foreach ($path in $uninstallPaths) {
                Get-ItemProperty -Path $path -ErrorAction SilentlyContinue |
                    Where-Object {
                        $_.DisplayName -match 'Microsoft (365|Office|Visio|Project)'
                    } |
                    ForEach-Object {
                        $arch = 'Nao identificada'
                        if ($path -match 'WOW6432Node' -or $_.InstallLocation -match 'Program Files \(x86\)') {
                            $arch = '32 bits'
                        } elseif ($_.InstallLocation -match 'Program Files') {
                            $arch = '64 bits'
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
            Idioma               = 'Nao identificado'
            CanalAtualizacao     = 'Nao identificado'
            TecnologiaInstalacao = 'Nao identificada'
            LocalInstalacao      = $null
        })
    }

    return @($results | Sort-Object Produto, Versao -Unique)
}

function Get-ComputerInventory {
    $computer = Get-CimInstance Win32_ComputerSystem -Property Manufacturer, Model, Domain, PartOfDomain
    $bios     = Get-CimInstance Win32_BIOS -Property SerialNumber, Manufacturer, SMBIOSBIOSVersion, ReleaseDate
    $board    = Get-CimInstance Win32_BaseBoard -Property Manufacturer, Product, Version, SerialNumber
    $os       = Get-CimInstance Win32_OperatingSystem -Property Caption, Version, BuildNumber, OSArchitecture, InstallDate, LastBootUpTime
    $product  = Get-CimInstance Win32_ComputerSystemProduct -Property IdentifyingNumber -ErrorAction SilentlyContinue
    $registry = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue

    $serial = Get-ValidSerialNumber $bios.SerialNumber
    if (-not $serial) { $serial = Get-ValidSerialNumber $product.IdentifyingNumber }

    $manufacturer = ConvertTo-SafeText $computer.Manufacturer
    $serviceTag = if ($manufacturer -match 'Dell') { $serial } else { $null }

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
        DataBIOS               = $bios.ReleaseDate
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
        DataInstalacaoWindows  = $os.InstallDate
        UltimoBoot             = $os.LastBootUpTime
    }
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
            $res = if ($_.CurrentHorizontalResolution -and $_.CurrentVerticalResolution) {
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
            $type = if ($_.VolumeName -match 'Google Drive|OneDrive|Dropbox' -or $_.ProviderName) {
                'Possivel unidade virtual ou sincronizada'
            } else { 'Unidade local' }

            $freePct = if ($_.Size -gt 0) { [math]::Round(($_.FreeSpace / $_.Size) * 100, 1) } else { $null }
            $usedPct = if ($_.Size -gt 0) { [math]::Round((($_.Size - $_.FreeSpace) / $_.Size) * 100, 1) } else { $null }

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

    Write-Host '  Saude dos discos...' -ForegroundColor Gray
    $diskHealth = @()
    if (Get-Command Get-PhysicalDisk -ErrorAction SilentlyContinue) {
        $hasReliability = [bool](Get-Command Get-StorageReliabilityCounter -ErrorAction SilentlyContinue)
        $diskHealth = @(Get-PhysicalDisk -ErrorAction SilentlyContinue | ForEach-Object {
            $rel = if ($hasReliability) { Get-StorageReliabilityCounter -PhysicalDisk $_ -ErrorAction SilentlyContinue } else { $null }
            [PSCustomObject]@{
                Nome         = $_.FriendlyName
                NumeroSerie  = ConvertTo-SafeText $_.SerialNumber
                TipoMidia    = [string]$_.MediaType
                Saude        = [string]$_.HealthStatus
                Status       = [string]$_.OperationalStatus
                TemperaturaC = if ($rel) { $rel.Temperature } else { $null }
                HorasLigado  = if ($rel) { $rel.PowerOnHours } else { $null }
            }
        })
    }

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
        } | Where-Object { $_.Fabricante -or $_.Modelo -or $_.NumeroSerie })

    # Filtro direto no WMI (-Filter) evita carregar milhares de dispositivos irrelevantes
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
        Processadores           = $cpu
        MemoriaRAM              = $memory
        PlacasVideo             = $gpu
        DiscosFisicos           = $disks
        SaudeDiscos             = $diskHealth
        Volumes                 = $volumes
        Monitores               = $monitors
        DispositivosUSB         = $usb
        SensoresTermicos        = $temperatures
        Baterias                = $battery
        DadosCapacidadeBateria  = $batteryDesign
        CapacidadeAtualBateria  = $batteryFull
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
            DataInstalacao = $_.InstalledOn
        }
    })

    $drivers = @(Get-CimInstance Win32_PnPSignedDriver -Property DeviceName, Manufacturer, DriverVersion, DriverDate, IsSigned, DriverProviderName -ErrorAction SilentlyContinue |
        Where-Object { $_.DeviceName } |
        ForEach-Object {
            [PSCustomObject]@{
                Dispositivo = ConvertTo-SafeText $_.DeviceName
                Fabricante  = ConvertTo-SafeText $_.Manufacturer
                Versao      = $_.DriverVersion
                Data        = $_.DriverDate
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

function Get-NetworkInventory {
    Write-Host '  Adaptadores, compartilhamentos e unidades...' -ForegroundColor Gray
    $adapters = @(
        Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=True' -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Descricao    = $_.Description
                MAC          = $_.MACAddress
                DHCP         = $_.DHCPEnabled
                EnderecosIP  = @($_.IPAddress)
                Mascara      = @($_.IPSubnet)
                Gateway      = @($_.DefaultIPGateway)
                DNS          = @($_.DNSServerSearchOrder)
                ServidorDHCP = $_.DHCPServer
                DominioDNS   = $_.DNSDomain
            }
        }
    )

    $shares = @(Get-CimInstance Win32_Share -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Nome = $_.Name; Caminho = $_.Path; Tipo = $_.Type; Descricao = $_.Description }
    })

    $mappedDrives = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=4' -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Unidade = $_.DeviceID; Caminho = $_.ProviderName; Nome = $_.VolumeName }
    })

    # Cache de processos em memoria (evita centenas de chamadas repetidas a Get-Process)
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
        Adaptadores                  = $adapters
        Compartilhamentos            = $shares
        UnidadesMapeadas             = $mappedDrives
        PortasTCPEmEscuta            = $tcp
        EndpointsUDP                 = $udp
        DispositivosConhecidosNaRede = $neighbors
        Impressoras                  = $printers
    }
}

# ============================================================
# GEOLOCALIZACAO (FUNCAO RESTAURADA)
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

    # 1. Servico de Localizacao do Windows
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
                $result.DataHora       = (Get-Date).ToString('o')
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

    # 2. Fallback por IP Publico (respeitando parametro de privacidade)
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
                $result.DataHora   = (Get-Date).ToString('o')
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
            'S-1-5-18',     # SYSTEM
            'S-1-5-32-544', # Administradores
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

    # Sanitizacao XSS em todos os campos renderizados no HTML
    $encodedJson    = Get-HtmlEncoded $JsonContent
    $compName       = Get-HtmlEncoded $Inventory.Identificacao.NomeComputador
    $manufacturer   = Get-HtmlEncoded $Inventory.Identificacao.Fabricante
    $model          = Get-HtmlEncoded $Inventory.Identificacao.Modelo
    $serial         = Get-HtmlEncoded $Inventory.Identificacao.NumeroSerie
    $windowsVer     = Get-HtmlEncoded $Inventory.Identificacao.Windows
    $scriptVer      = Get-HtmlEncoded $Inventory.Versao
    $collectionDate = Get-HtmlEncoded $Inventory.DataColeta

    $html = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline';">
<title>Seattle Inventory - $compName</title>
<style>
    body { font-family: 'Segoe UI', Arial, sans-serif; background: #f1f5f9; color: #1e293b; margin: 0; padding: 30px; }
    .container { max-width: 1200px; margin: auto; }
    header { background: #0f172a; color: white; padding: 25px; border-radius: 10px; margin-bottom: 20px; }
    h1 { margin: 0 0 6px 0; }
    header p { margin: 2px 0; color: #cbd5e1; }
    .card { background: white; padding: 20px; border-radius: 10px; margin-bottom: 20px; box-shadow: 0 2px 8px rgba(0,0,0,.06); }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 12px; }
    .field { background: #f8fafc; padding: 10px 14px; border-radius: 6px; border-left: 3px solid #2563eb; }
    pre { white-space: pre-wrap; overflow-wrap: anywhere; font-size: 13px; line-height: 1.5; background: #0f172a; color: #e2e8f0; padding: 16px; border-radius: 8px; max-height: 600px; overflow-y: auto; }
    button { padding: 10px 18px; background: #2563eb; color: white; border: none; border-radius: 6px; cursor: pointer; font-weight: 600; margin-bottom: 12px; }
    button:hover { background: #1d4ed8; }
    footer { margin-top: 30px; color: #64748b; font-size: 12px; text-align: center; }
</style>
</head>
<body>
<div class="container">
    <header>
        <h1>Seattle Inventory</h1>
        <p>LR Tecnologia &bull; Inventario Computacional</p>
    </header>

    <div class="card">
        <h2>Resumo do Equipamento</h2>
        <div class="grid">
            <div class="field"><strong>Computador:</strong><br>$compName</div>
            <div class="field"><strong>Fabricante:</strong><br>$manufacturer</div>
            <div class="field"><strong>Modelo:</strong><br>$model</div>
            <div class="field"><strong>Numero de Serie:</strong><br>$serial</div>
            <div class="field"><strong>Sistema Operacional:</strong><br>$windowsVer</div>
            <div class="field"><strong>Versao / Data:</strong><br>$scriptVer &bull; $collectionDate</div>
        </div>
    </div>

    <div class="card">
        <h2>Inventario Completo (JSON)</h2>
        <button onclick="baixarJSON()">Baixar Arquivo JSON</button>
        <pre id="dados">$encodedJson</pre>
    </div>

    <footer>
        Desenvolvido por Leonardo M. Batista &bull; LR Tecnologia
    </footer>
</div>
<script>
function baixarJSON() {
    var dados = document.getElementById('dados').textContent;
    var blob = new Blob([dados], { type: 'application/json;charset=utf-8' });
    var link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = '$DownloadFileName';
    link.click();
    URL.revokeObjectURL(link.href);
}
</script>
</body>
</html>
"@

    $encoding = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($HtmlPath, $html, $encoding)
}

# ============================================================
# EXECUCAO PRINCIPAL
# ============================================================

try {
    Clear-Host
    Write-Host '================================================' -ForegroundColor Cyan
    Write-Host '           SEATTLE INVENTORY V1.0.5' -ForegroundColor Cyan
    Write-Host '                 LR TECNOLOGIA' -ForegroundColor Cyan
    Write-Host '================================================' -ForegroundColor Cyan
    Write-Host ''

    $start = Get-Date

    Write-Host '[1/7] Preparando armazenamento protegido...' -ForegroundColor Green
    Set-InventoryDirectorySecurity -Path $OutputDirectory

    Write-Host '[2/7] Identificacao do computador...' -ForegroundColor Green
    $computer = Get-ComputerInventory

    Write-Host '[3/7] Inventario de hardware...' -ForegroundColor Green
    $hardware = Get-HardwareInventory

    Write-Host '[4/7] Inventario de software...' -ForegroundColor Green
    $software = Get-SoftwareInventory

    Write-Host '[5/7] Inventario de rede...' -ForegroundColor Green
    $network = Get-NetworkInventory

    Write-Host '[6/7] Identificando localizacao...' -ForegroundColor Green
    $location = Get-ComputerLocation -SkipExternalIpLookup:$DisableExternalIpGeo

    Write-Host '[7/7] Consolidando inventario...' -ForegroundColor Green
    $finish = Get-Date

    $inventory = [PSCustomObject]@{
        Produto       = 'Seattle Inventory'
        Versao        = '1.0.5'
        Desenvolvedor = 'LR Tecnologia'
        DataColeta    = $finish.ToString('o')
        InicioColeta  = $start.ToString('o')
        FimColeta     = $finish.ToString('o')
        DuracaoSeg    = [math]::Round(($finish - $start).TotalSeconds, 2)
        Modo          = 'Somente leitura'
        EnvioRemoto   = $false
        Identificacao = $computer
        Hardware      = $hardware
        Software      = $software
        Rede          = $network
        Localizacao   = $location
    }

    $baseName = 'SeattleInventory_{0}_{1}' -f $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmmss')
    $jsonFileName = "$baseName.json"
    $jsonPath = Join-Path $OutputDirectory $jsonFileName
    $htmlPath = Join-Path $OutputDirectory "$baseName.html"

    # Serializa o JSON uma unica vez
    $jsonContent = $inventory | ConvertTo-Json -Depth 15
    $utf8NoBom   = New-Object System.Text.UTF8Encoding($false)

    [System.IO.File]::WriteAllText($jsonPath, $jsonContent, $utf8NoBom)
    New-InventoryHtml -Inventory $inventory -JsonContent $jsonContent -HtmlPath $htmlPath -DownloadFileName $jsonFileName

    Write-Host ''
    Write-Host "Inventario finalizado em $($inventory.DuracaoSeg)s!" -ForegroundColor Green
    Write-Host "JSON: $jsonPath" -ForegroundColor White
    Write-Host "HTML: $htmlPath" -ForegroundColor White

    try {
        Start-Process -FilePath $htmlPath -ErrorAction Stop
    } catch {
        Write-Warning "Abra manualmente o relatorio: $htmlPath"
    }
}
catch {
    Write-Host ''
    Write-Host '================ ERRO DURANTE O INVENTARIO ================' -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    if ($_.ScriptStackTrace) {
        Write-Host $_.ScriptStackTrace -ForegroundColor DarkRed
    }
    exit 1
}
