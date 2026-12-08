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
function Format-CimDate {
    param($DateValue)

    if ($null -eq $DateValue) { return $null }

    # 1. Se ja for DateTime nativo
    if ($DateValue -is [datetime]) {
        return $DateValue.ToString('yyyy-MM-dd HH:mm:ss')
    }

    $str = [string]$DateValue

    # 2. Se vier no formato JSON Microsoft /Date(1796756374502)/
    if ($str -match '/Date\((-?\d+)\)/') {
        $ms = [int64]$Matches[1]
        $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
        return $epoch.AddMilliseconds($ms).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')
    }

    # 3. Se vier no formato DMTF WMI (ex: 20261208185005.000000-180)
    if ($str -match '^\d{14}\.\d{6}[+-]\d{3}$') {
        try {
            return [System.Management.ManagementDateTimeConverter]::ToDateTime($str).ToString('yyyy-MM-dd HH:mm:ss')
        } catch {}
    }

    return (ConvertTo-SafeText $str)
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

    $compName = Get-HtmlEncoded $Inventory.Identificacao.NomeComputador
    $scriptVer = Get-HtmlEncoded $Inventory.Versao
    $collectionDate = Get-HtmlEncoded $Inventory.DataColeta
    $duration = Get-HtmlEncoded "$($Inventory.DuracaoSeg)s"

    # Escapa apenas '</' para impedir fechamento prematuro da tag <script type="application/json">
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

    /* KPIs */
    .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; margin-bottom: 20px; }
    .kpi { background: var(--surface); padding: 16px 18px; border-radius: 10px; border: 1px solid var(--border); box-shadow: 0 1px 3px rgba(0,0,0,.04); }
    .kpi .label { font-size: 11px; text-transform: uppercase; letter-spacing: .5px; color: var(--muted); font-weight: 700; }
    .kpi .value { font-size: 17px; font-weight: 700; color: var(--primary); margin-top: 4px; word-break: break-word; }
    .kpi .detail { font-size: 12px; color: var(--muted); margin-top: 3px; }

    /* Abas */
    .tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 18px; border-bottom: 2px solid var(--border); padding-bottom: 10px; }
    .tab-btn { background: var(--surface); border: 1px solid var(--border); color: var(--text); padding: 9px 16px; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; }
    .tab-btn:hover { background: #e2e8f0; }
    .tab-btn.active { background: var(--primary); color: #fff; border-color: var(--primary); }
    .tab-panel { display: none; }
    .tab-panel.active { display: block; }

    /* Cards & Tabelas */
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

    .badge { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }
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
        <button class="tab-btn" data-tab="tab-hardware">Hardware &amp; Discos</button>
        <button class="tab-btn" data-tab="tab-software">Software, Office &amp; Seguranca</button>
        <button class="tab-btn" data-tab="tab-rede">Rede &amp; Portas</button>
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

    // KPIs Superiores
    var id = data.Identificacao || {};
    var hw = data.Hardware || {};
    var sw = data.Software || {};
    var net = data.Rede || {};
    var cpus = arr(hw.Processadores);
    var rams = arr(hw.MemoriaRAM);
    var totalRam = rams.reduce(function(acc, m) { return acc + (Number(m.CapacidadeGB) || 0); }, 0);
    var mainDisk = arr(hw.Volumes)[0];

    var kpis = [
        { label: 'Equipamento', value: (id.Fabricante || '') + ' ' + (id.Modelo || ''), detail: 'S/N / Tag: ' + (id.NumeroSerie || 'N/D') },
        { label: 'Sistema Operacional', value: id.Windows || 'N/D', detail: 'Build ' + (id.BuildWindows || '') + ' (' + (id.DisplayVersion || '') + ')' },
        { label: 'Processador & RAM', value: totalRam ? totalRam + ' GB RAM' : 'N/D', detail: cpus[0] ? cpus[0].Modelo : 'CPU N/D' },
        { label: 'Armazenamento Principal', value: mainDisk ? (mainDisk.LivreGB + ' GB livres / ' + mainDisk.CapacidadeGB + ' GB') : 'N/D', detail: mainDisk ? ('Unidade ' + mainDisk.Unidade + ' (' + mainDisk.OcupadoPercentual + '% usado)') : '' },
        { label: 'Software & Rede', value: arr(sw.ProgramasInstalados).length + ' programas', detail: arr(net.Adaptadores).length + ' adaptadores ativos' }
    ];
    document.getElementById('kpi-container').innerHTML = kpis.map(function(k) {
        return '<div class="kpi"><div class="label">' + esc(k.label) + '</div><div class="value">' + esc(k.value) + '</div><div class="detail">' + esc(k.detail) + '</div></div>';
    }).join('');

    // ABA 1: Identificacao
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

    // ABA 2: Hardware
    var htmlHw = '';
    htmlHw += '<div class="card"><h2>Processadores</h2>' + makeTable(hw.Processadores, [
        { key: 'Modelo', label: 'Modelo' }, { key: 'Nucleos', label: 'Nucleos' },
        { key: 'ProcessadoresLogicos', label: 'Threads' }, { key: 'FrequenciaMaximaMHz', label: 'Clock Max (MHz)' },
        { key: 'Soquete', label: 'Soquete' }
    ]) + '</div>';

    htmlHw += '<div class="card"><h2>Memoria RAM (' + totalRam + ' GB Total)</h2>' + makeTable(hw.MemoriaRAM, [
        { key: 'Slot', label: 'Slot' }, { key: 'Fabricante', label: 'Fabricante' },
        { key: 'CapacidadeGB', label: 'Capacidade (GB)' }, { key: 'Tipo', label: 'Tipo' },
        { key: 'VelocidadeConfiguradaMHz', label: 'Velocidade (MHz)' }, { key: 'PartNumber', label: 'Part Number' },
        { key: 'NumeroSerie', label: 'Serie' }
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

    htmlHw += '<div class="card"><h2>Discos Fisicos &amp; Saude SMART</h2>' + makeTable(hw.DiscosFisicos, [
        { key: 'Modelo', label: 'Modelo' }, { key: 'Interface', label: 'Interface' },
        { key: 'CapacidadeGB', label: 'Capacidade (GB)' }, { key: 'Firmware', label: 'Firmware' },
        { key: 'NumeroSerie', label: 'Serie' }, { key: 'Status', label: 'Status' }
    ]) + '<br>' + makeTable(hw.SaudeDiscos, [
        { key: 'Nome', label: 'Disco' }, { key: 'TipoMidia', label: 'Midia' },
        { label: 'Saude', render: function(r) {
            var ok = r.Saude === 'Healthy';
            return '<span class="badge ' + (ok ? 'badge-ok' : 'badge-warn') + '">' + esc(r.Saude) + '</span>';
        }},
        { key: 'TemperaturaC', label: 'Temp (C)' }, { key: 'HorasLigado', label: 'Horas Ligado' }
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

    // ABA 3: Software & Seguranca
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

    // ABA 4: Rede
    var htmlNet = '';
    htmlNet += '<div class="card"><h2>Adaptadores de Rede Ativos</h2>' + makeTable(net.Adaptadores, [
        { key: 'Descricao', label: 'Adaptador' }, { key: 'MAC', label: 'MAC' },
        { label: 'IPs', render: function(r) { return esc(arr(r.EnderecosIP).join(', ')); } },
        { label: 'Gateway', render: function(r) { return esc(arr(r.Gateway).join(', ')); } },
        { label: 'DNS', render: function(r) { return esc(arr(r.DNS).join(', ')); } },
        { label: 'DHCP', render: function(r) { return r.DHCP ? 'Sim (' + esc(r.ServidorDHCP) + ')' : 'Estatico'; } }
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

    // ABA 5: Localizacao
    var loc = data.Localizacao || {};
    document.getElementById('tab-local').innerHTML = '<div class="card"><h2>Geolocalizacao do Equipamento</h2>' + makeKvGrid(loc, {
        Disponivel: 'Localizacao Obtida', Metodo: 'Metodo', Provedor: 'Provedor',
        StatusServicoWindows: 'Servico Windows (lfsvc)', Latitude: 'Latitude', Longitude: 'Longitude',
        PrecisaoMetros: 'Precisao (metros)', Cidade: 'Cidade', Regiao: 'Estado / Regiao',
        Pais: 'Pais', DataHora: 'Timestamp', Observacao: 'Observacao',
        ErroWindows: 'Log Windows', ErroIP: 'Log IP'
    }) + '</div>';

    // Navegacao entre abas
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
