# ============================================================
# SEATTLE INVENTORY V2.2.2
# LR Tecnologia
# Auditoria Completa, Diagnostico Profundo de Memoria RAM, Leitura Nativa Wi-Fi (wlanapi), Speedtest Nacional e Motor de Saude
#
# Compatibilidade: Windows 10/11 | PowerShell 5.1+
# Modo: Somente Leitura | Execucao Local
# ============================================================

[CmdletBinding()]
param(
    [string]$OutputDirectory,
    [switch]$DisableExternalIpGeo,
    [switch]$DisableInternetSpeedTest,
    [switch]$DisableStorageBenchmark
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
    if ($DateValue -is [datetime]) { return $DateValue.ToString('yyyy-MM-dd HH:mm:ss'); };

    $str = [string]$DateValue;
    if ($str -match '/Date\((-?\d+)\)/') {
        $ms = [int64]$Matches[1];
        $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc);
        return $epoch.AddMilliseconds($ms).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss');
    };
    if ($str -match '^\d{14}\.\d{6}[+-]\d{3}$') {
        try { return [System.Management.ManagementDateTimeConverter]::ToDateTime($str).ToString('yyyy-MM-dd HH:mm:ss'); } catch {};
    };
    return (ConvertTo-SafeText -Value $str);
};

function Get-ValidSerialNumber {
    param($Value);
    $serial = ConvertTo-SafeText -Value $Value;
    if ([string]::IsNullOrWhiteSpace($serial)) { return $null; };
    $invalidValues = @('TO BE FILLED BY O.E.M.', 'DEFAULT STRING', 'SYSTEM SERIAL NUMBER', 'NONE', 'UNKNOWN', 'NOT APPLICABLE', 'N/A', '123456789', '0');
    if ($invalidValues -contains $serial.ToUpperInvariant()) { return $null; };
    return $serial;
};

function Get-MemoryType {
    param([int]$SmbiosCode, [int]$LegacyCode);
    $types = @{
        0  = 'Desconhecido'; 20 = 'DDR'; 21 = 'DDR2'; 22 = 'DDR2 FB-DIMM';
        24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2';
        29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5'
    };
    if ($SmbiosCode -gt 0 -and $types.ContainsKey($SmbiosCode)) { return $types[$SmbiosCode]; };
    if ($LegacyCode -gt 0 -and $types.ContainsKey($LegacyCode)) { return $types[$LegacyCode]; };
    if ($SmbiosCode -gt 0) { return "SMBIOS $SmbiosCode"; };
    return 'Nao identificado';
};

function Get-MemoryManufacturer {
    param($Manufacturer);
    $value = ConvertTo-SafeText -Value $Manufacturer;
    if (-not $value) { return 'Nao identificado'; };
    $map = @{
        '014F' = 'Transcend'; '04CB' = 'A-DATA'; '04CD' = 'G.Skill';
        '04B3' = 'Kingston';  '0198' = 'Kingston'; '04F1' = 'Corsair';
        '02FE' = 'Micron';    '04A3' = 'Samsung'; '04B0' = 'Samsung';
        '04F0' = 'SK Hynix';  '04F2' = 'SK Hynix'; '080A' = 'Crucial';
        '80CE' = 'Samsung';   '80AD' = 'SK Hynix'; '802C' = 'Micron';
        '859B' = 'Crucial';   '017A' = 'Apacer';   '059B' = 'Crucial';
        '830B' = 'Nanya';     '8551' = 'Qimonda';  '029E' = 'Corsair'
    };
    $key = ($value -replace '^0x', '').ToUpperInvariant();
    if ($map.ContainsKey($key)) { return $map[$key]; };
    return $value;
};

function Get-WifiFrequencyFromChannel {
    param([int]$Channel);
    if ($Channel -ge 1 -and $Channel -le 14) { return '2.4 GHz'; };
    if ($Channel -ge 32 -and $Channel -le 177) { return '5 GHz'; };
    if ($Channel -gt 177) { return '6 GHz'; };
    return 'N/D';
};

function Convert-FrequencyKhzToChannel {
    param([uint32]$FreqKhz);
    if ($FreqKhz -le 0) { return $null; };
    $mhz = [int]($FreqKhz / 1000);
    if ($mhz -eq 2484) { return 14; };
    if ($mhz -ge 2412 -and $mhz -le 2472) { return [int](($mhz - 2407) / 5); };
    if ($mhz -ge 5160 -and $mhz -le 5885) { return [int](($mhz - 5000) / 5); };
    if ($mhz -ge 5955 -and $mhz -le 7115) { return [int](($mhz - 5950) / 5); };
    return $null;
};

function Invoke-NetshOemLines {
    param([string]$Arguments);
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo;
        $psi.FileName = 'netsh.exe';
        $psi.Arguments = $Arguments;
        $psi.RedirectStandardOutput = $true;
        $psi.RedirectStandardError = $true;
        $psi.UseShellExecute = $false;
        $psi.CreateNoWindow = $true;
        try {
            $oemCp = [System.Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage;
            $psi.StandardOutputEncoding = [System.Text.Encoding]::GetEncoding($oemCp);
        } catch {
            $psi.StandardOutputEncoding = [System.Text.Encoding]::GetEncoding(850);
        };

        $proc = New-Object System.Diagnostics.Process;
        $proc.StartInfo = $psi;
        [void]$proc.Start();
        $stdout = $proc.StandardOutput.ReadToEnd();
        $proc.WaitForExit(5000);
        if (-not [string]::IsNullOrWhiteSpace($stdout)) {
            return @($stdout -split "`r?`n");
        };
    } catch {};
    return @();
};

function Get-NativeWlanApiData {
    $nativeCode = @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public class SeattleWlanReader {
    [DllImport("wlanapi.dll")]
    public static extern uint WlanOpenHandle(uint dwClientVersion, IntPtr pReserved, out uint pdwNegotiatedVersion, out IntPtr phClientHandle);

    [DllImport("wlanapi.dll")]
    public static extern uint WlanCloseHandle(IntPtr hClientHandle, IntPtr pReserved);

    [DllImport("wlanapi.dll")]
    public static extern uint WlanEnumInterfaces(IntPtr hClientHandle, IntPtr pReserved, out IntPtr ppInterfaceList);

    [DllImport("wlanapi.dll")]
    public static extern uint WlanQueryInterface(IntPtr hClientHandle, [MarshalAs(UnmanagedType.LPStruct)] Guid pInterfaceGuid, int OpCode, IntPtr pReserved, out uint pdwDataSize, out IntPtr ppData, out int pWlanOpcodeValueType);

    [DllImport("wlanapi.dll")]
    public static extern void WlanFreeMemory(IntPtr pMemory);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct WLAN_INTERFACE_INFO {
        public Guid InterfaceGuid;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
        public string strInterfaceDescription;
        public int isState;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct DOT11_SSID {
        public uint uSSIDLength;
        [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)]
        public byte[] ucSSID;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct WLAN_ASSOCIATION_ATTRIBUTES {
        public DOT11_SSID dot11Ssid;
        public int dot11BssType;
        [MarshalAs(UnmanagedType.ByValArray, SizeConst = 6)]
        public byte[] dot11Bssid;
        public int dot11PhyType;
        public uint uDot11PhyIndex;
        public uint wlanSignalQuality;
        public uint ulRxRate;
        public uint ulTxRate;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct WLAN_CONNECTION_ATTRIBUTES {
        public int isState;
        public int wlanConnectionMode;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
        public string strProfileName;
        public WLAN_ASSOCIATION_ATTRIBUTES wlanAssociationAttributes;
    }

    public static string GetActiveConnectionJson() {
        uint ver;
        IntPtr handle;
        if (WlanOpenHandle(2, IntPtr.Zero, out ver, out handle) != 0) return "";
        try {
            IntPtr pIfList;
            if (WlanEnumInterfaces(handle, IntPtr.Zero, out pIfList) != 0) return "";
            try {
                int count = Marshal.ReadInt32(pIfList, 0);
                IntPtr pItem = new IntPtr(pIfList.ToInt64() + 8);
                int itemSize = Marshal.SizeOf(typeof(WLAN_INTERFACE_INFO));
                for (int i = 0; i < count; i++) {
                    WLAN_INTERFACE_INFO info = (WLAN_INTERFACE_INFO)Marshal.PtrToStructure(pItem, typeof(WLAN_INTERFACE_INFO));
                    if (info.isState == 1) {
                        uint dataSize;
                        IntPtr pConnData;
                        int opcodeType;
                        if (WlanQueryInterface(handle, info.InterfaceGuid, 7, IntPtr.Zero, out dataSize, out pConnData, out opcodeType) == 0) {
                            try {
                                WLAN_CONNECTION_ATTRIBUTES conn = (WLAN_CONNECTION_ATTRIBUTES)Marshal.PtrToStructure(pConnData, typeof(WLAN_CONNECTION_ATTRIBUTES));
                                string ssid = "";
                                if (conn.wlanAssociationAttributes.dot11Ssid.uSSIDLength > 0 && conn.wlanAssociationAttributes.dot11Ssid.uSSIDLength <= 32) {
                                    ssid = Encoding.UTF8.GetString(conn.wlanAssociationAttributes.dot11Ssid.ucSSID, 0, (int)conn.wlanAssociationAttributes.dot11Ssid.uSSIDLength);
                                }
                                byte[] mac = conn.wlanAssociationAttributes.dot11Bssid;
                                string bssid = string.Format("{0:X2}:{1:X2}:{2:X2}:{3:X2}:{4:X2}:{5:X2}", mac[0], mac[1], mac[2], mac[3], mac[4], mac[5]);
                                uint sig = conn.wlanAssociationAttributes.wlanSignalQuality;
                                int phy = conn.wlanAssociationAttributes.dot11PhyType;
                                uint rxKbps = conn.wlanAssociationAttributes.ulRxRate;
                                uint txKbps = conn.wlanAssociationAttributes.ulTxRate;

                                uint freqKhz = 0;
                                uint freqSize;
                                IntPtr pFreqData;
                                int freqOpType;
                                if (WlanQueryInterface(handle, info.InterfaceGuid, 12, IntPtr.Zero, out freqSize, out pFreqData, out freqOpType) == 0) {
                                    try {
                                        freqKhz = (uint)Marshal.ReadInt32(pFreqData, 0);
                                    } finally {
                                        WlanFreeMemory(pFreqData);
                                    }
                                }

                                return ssid + "|" + bssid + "|" + sig + "|" + phy + "|" + rxKbps + "|" + txKbps + "|" + freqKhz;
                            } finally {
                                WlanFreeMemory(pConnData);
                            }
                        }
                    }
                    pItem = new IntPtr(pItem.ToInt64() + itemSize);
                }
            } finally {
                WlanFreeMemory(pIfList);
            }
        } finally {
            WlanCloseHandle(handle, IntPtr.Zero);
        }
        return "";
    }
}
"@;

    try {
        if (-not ([System.Management.Automation.PSTypeName]'SeattleWlanReader').Type) {
            Add-Type -TypeDefinition $nativeCode -ErrorAction Stop;
        };
        $raw = [SeattleWlanReader]::GetActiveConnectionJson();
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $parts = $raw -split '\|';
            if ($parts.Count -ge 7) {
                $phyMap = @{
                    4 = '802.11a (5 GHz)';
                    5 = '802.11b (2.4 GHz)';
                    6 = '802.11g (2.4 GHz)';
                    7 = '802.11n (Wi-Fi 4)';
                    8 = '802.11ac (Wi-Fi 5)';
                    9 = '802.11ad (WiGig)';
                    10 = '802.11ax (Wi-Fi 6 / 6E)';
                    11 = '802.11be (Wi-Fi 7)'
                };
                $phyCode = [int]$parts[3];
                $phyName = if ($phyMap.ContainsKey($phyCode)) { $phyMap[$phyCode]; } else { "802.11 (PHY $phyCode)"; };
                $freqKhz = [uint32]$parts[6];
                $ch = Convert-FrequencyKhzToChannel -FreqKhz $freqKhz;
                $banda = if ($ch) { Get-WifiFrequencyFromChannel -Channel $ch; }
                         elseif ($freqKhz -ge 5900000) { '6 GHz'; }
                         elseif ($freqKhz -ge 5000000) { '5 GHz'; }
                         elseif ($freqKhz -ge 2400000) { '2.4 GHz'; }
                         else { 'N/D'; };

                return [PSCustomObject]@{
                    Conectado        = $true;
                    SSID             = $parts[0];
                    BSSID            = $parts[1];
                    IntensidadeSinal = [int]$parts[2];
                    Canal            = $ch;
                    FrequenciaBanda  = $banda;
                    TipoRadio        = $phyName;
                    TaxaRxMbps       = [math]::Round(([double]$parts[4] / 1000.0), 1);
                    TaxaTxMbps       = [math]::Round(([double]$parts[5] / 1000.0), 1)
                };
            };
        };
    } catch {};
    return $null;
};

# ============================================================
# 1. IDENTIFICACAO E SISTEMA
# ============================================================

function Get-ComputerInventory {
    $computer = Get-CimInstance -ClassName Win32_ComputerSystem -Property Manufacturer, Model, Domain, PartOfDomain, TotalPhysicalMemory;
    $bios     = Get-CimInstance -ClassName Win32_BIOS -Property SerialNumber, Manufacturer, SMBIOSBIOSVersion, ReleaseDate;
    $board    = Get-CimInstance -ClassName Win32_BaseBoard -Property Manufacturer, Product, Version, SerialNumber;
    $os       = Get-CimInstance -ClassName Win32_OperatingSystem -Property Caption, Version, BuildNumber, OSArchitecture, InstallDate, LastBootUpTime, FreePhysicalMemory;
    $product  = Get-CimInstance -ClassName Win32_ComputerSystemProduct -Property IdentifyingNumber -ErrorAction SilentlyContinue;
    $registry = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue;

    $serial = Get-ValidSerialNumber -Value $bios.SerialNumber;
    if (-not $serial) { $serial = Get-ValidSerialNumber -Value $product.IdentifyingNumber; };

    $manufacturer = ConvertTo-SafeText -Value $computer.Manufacturer;
    $serviceTag = if ($manufacturer -match 'Dell') { $serial; } else { $null; };

    $uptimeStr = 'N/D';
    if ($os.LastBootUpTime -is [datetime]) {
        $span = (Get-Date) - $os.LastBootUpTime;
        $uptimeStr = "{0}d {1}h {2}m" -f [int]$span.TotalDays, $span.Hours, $span.Minutes;
    };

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
        UltimoBoot             = Format-CimDate -DateValue $os.LastBootUpTime;
        TempoAtividadeUptime   = $uptimeStr
    };
};

# ============================================================
# 2. DIAGNOSTICO PROFUNDO DE MEMORIA RAM (MODULOS, FREQUENCIAS, ERROS)
# ============================================================

function Get-MemoryDiagnosticsDetailed {
    $osMem = Get-CimInstance -ClassName Win32_OperatingSystem -Property TotalVisibleMemorySize, FreePhysicalMemory -ErrorAction SilentlyContinue;
    $ramTotalGB = if ($osMem.TotalVisibleMemorySize) { [math]::Round($osMem.TotalVisibleMemorySize / 1MB, 2); } else { $null; };
    $ramFreeGB  = if ($osMem.FreePhysicalMemory)     { [math]::Round($osMem.FreePhysicalMemory / 1MB, 2); }     else { $null; };
    $ramUsedPct = if ($ramTotalGB -gt 0) { [math]::Round((($ramTotalGB - $ramFreeGB) / $ramTotalGB) * 100, 1); } else { $null; };

    $memArrays = @(Get-CimInstance -ClassName Win32_PhysicalMemoryArray -ErrorAction SilentlyContinue);
    $totalSlotsPlaca = ($memArrays | Measure-Object -Property MemoryDevices -Sum).Sum;
    $maxCapacidadePlacaGB = if ($memArrays.Count -gt 0 -and $memArrays[0].MaxCapacity -gt 0) {
        [math]::Round(($memArrays | Measure-Object -Property MaxCapacity -Sum).Sum / 1MB, 0);
    } else { $null; };

    $xmpAlertCount = 0;
    $modules = @(Get-CimInstance -ClassName Win32_PhysicalMemory -Property Manufacturer, Capacity, Speed, ConfiguredClockSpeed, SMBIOSMemoryType, MemoryType, SerialNumber, PartNumber, BankLabel, DeviceLocator, FormFactor -ErrorAction SilentlyContinue |
        ForEach-Object {
            $nomMHz  = if ($_.Speed) { [int]$_.Speed; } else { $null; };
            $confMHz = if ($_.ConfiguredClockSpeed) { [int]$_.ConfiguredClockSpeed; } else { $nomMHz; };
            $memType = Get-MemoryType -SmbiosCode ([int]$_.SMBIOSMemoryType) -LegacyCode ([int]$_.MemoryType);
            $serial  = ConvertTo-SafeText -Value $_.SerialNumber;
            if (-not $serial) { $serial = 'Nao informado pelo SPD'; };

            $slotName = ConvertTo-SafeText -Value $_.DeviceLocator;
            $bankName = ConvertTo-SafeText -Value $_.BankLabel;
            $slotFull = if ($slotName -and $bankName -and ($slotName -ne $bankName)) { "$slotName ($bankName)"; }
                        elseif ($slotName) { $slotName; }
                        elseif ($bankName) { $bankName; }
                        else { 'Slot N/D'; };

            $freqStatus = 'Operando na frequencia nominal';
            if (($null -ne $nomMHz) -and ($null -ne $confMHz) -and ($confMHz -lt $nomMHz)) {
                $xmpAlertCount++;
                $freqStatus = "Abaixo da nominal ($confMHz MHz de $nomMHz MHz - verificar perfil XMP/DOCP no BIOS)";
            };

            [PSCustomObject]@{
                SlotUtilizado            = $slotFull;
                CapacidadeIndividualGB   = ConvertTo-GB -Bytes $_.Capacity;
                Tipo                     = $memType;
                FrequenciaNominalMHz     = $nomMHz;
                FrequenciaConfiguradaMHz = $confMHz;
                StatusFrequencia         = $freqStatus;
                Fabricante               = Get-MemoryManufacturer -Manufacturer $_.Manufacturer;
                NumeroSerie              = $serial;
                PartNumber               = ConvertTo-SafeText -Value $_.PartNumber
            };
        });

    $modulosInstalados = $modules.Count;
    $slotsLivres = if (($null -ne $totalSlotsPlaca) -and ($totalSlotsPlaca -ge $modulosInstalados)) {
        [int]($totalSlotsPlaca - $modulosInstalados);
    } else { $null; };

    $slotsResumo = if ($totalSlotsPlaca -gt 0) {
        "$modulosInstalados de $totalSlotsPlaca slots utilizados ($slotsLivres livres)";
    } else {
        "$modulosInstalados modulo(s) instalado(s)";
    };

    $errosEncontrados = @();
    $historicoTestes = @();
    try {
        $memEvents = Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-MemoryDiagnostics-Results' } -MaxEvents 10 -ErrorAction Stop;
        foreach ($ev in @($memEvents)) {
            $msgClean = ConvertTo-SafeText -Value ($ev.Message -split "`n")[0];
            $temErro = ($ev.Id -eq 1202) -or ($ev.Message -match 'erro|error|falha|hardware problems were detected');
            $historicoTestes += [PSCustomObject]@{
                DataHora = $ev.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss');
                Fonte    = 'Diagnostico de Memoria Windows (mdsched)';
                Status   = if ($temErro) { 'ERRO DETECTADO'; } else { 'Sem erros'; };
                Detalhes = $msgClean
            };
            if ($temErro) {
                $errosEncontrados += "[$($ev.TimeCreated.ToString('yyyy-MM-dd'))] Falha detectada pelo Diagnostico de Memoria do Windows: $msgClean";
            };
        };
    } catch {};

    try {
        $wheaEvents = Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WHEA-Logger'; StartTime = (Get-Date).AddDays(-30) } -MaxEvents 15 -ErrorAction Stop;
        foreach ($wev in @($wheaEvents)) {
            if ($wev.Message -match 'Memory|Mem.ria|DRAM|DIMM|ECC') {
                $wMsg = ConvertTo-SafeText -Value ($wev.Message -split "`n")[0];
                $errosEncontrados += "[$($wev.TimeCreated.ToString('yyyy-MM-dd'))] Erro de Hardware WHEA (ID $($wev.Id)): $wMsg";
            };
        };
    } catch {};

    $testeAtivoStatus = 'Aprovado (0 erros de leitura/escrita)';
    try {
        $testSize = 16 * 1024 * 1024;
        $arrTest = New-Object byte[] $testSize;
        for ($i = 0; $i -lt $testSize; $i += 4096) {
            $arrTest[$i] = 0xAA;
            $arrTest[$i + 1] = 0x55;
        };
        for ($i = 0; $i -lt $testSize; $i += 4096) {
            if (($arrTest[$i] -ne 0xAA) -or ($arrTest[$i + 1] -ne 0x55)) {
                $errosEncontrados += "Falha de integridade de bit durante teste ativo de alocacao RAM no offset $i.";
                $testeAtivoStatus = 'FALHA DE INTEGRIDADE DETECTADA';
                break;
            };
        };
        $arrTest = $null;
        [System.GC]::Collect();
    } catch {
        $testeAtivoStatus = "Nao executado: $($_.Exception.Message)";
    };

    $resumoErros = if ($errosEncontrados.Count -gt 0) {
        "$($errosEncontrados.Count) erro(s) encontrado(s) nos testes/logs de memoria.";
    } else {
        'Nenhum erro encontrado nos testes de integridade ou logs do sistema.';
    };

    return [PSCustomObject]@{
        QuantidadeModulosInstalados = $modulosInstalados;
        TotalSlotsPlacaMae          = $totalSlotsPlaca;
        SlotsUtilizadosResumo       = $slotsResumo;
        CapacidadeTotalInstaladaGB  = ($modules | Measure-Object -Property CapacidadeIndividualGB -Sum).Sum;
        CapacidadeMaximaPlacaGB     = $maxCapacidadePlacaGB;
        TotalVisivelWindowsGB       = $ramTotalGB;
        LivreGB                     = $ramFreeGB;
        UsoPercentual               = $ramUsedPct;
        AlertasFrequenciaXMP        = $xmpAlertCount;
        TesteAtivoIntegridade       = $testeAtivoStatus;
        ResumoErros                 = $resumoErros;
        ErrosEncontrados            = $errosEncontrados;
        HistoricoTestesWindows      = $historicoTestes;
        Modulos                     = $modules
    };
};

# ============================================================
# 3. DISCOS (S.M.A.R.T.), BENCHMARKS, GPU E SENSORES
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
    } catch {};

    $smartAttrNames = @{
        0x01 = 'Read Error Rate'; 0x05 = 'Reallocated Sectors Count'; 0x09 = 'Power-On Hours';
        0x0C = 'Power Cycle Count'; 0xA8 = 'SATA PHY Error Count'; 0xAA = 'Available Reserved Space';
        0xAB = 'SSD Program Fail Count'; 0xAC = 'SSD Erase Fail Count'; 0xAD = 'SSD Wear Leveling Count';
        0xAE = 'Unexpected Power Loss Count'; 0xB7 = 'SATA Downshift Count'; 0xB8 = 'End-to-End Error';
        0xBB = 'Reported Uncorrectable Errors'; 0xBE = 'Airflow Temperature'; 0xC2 = 'Temperature';
        0xC4 = 'Reallocation Event Count'; 0xC5 = 'Current Pending Sector Count'; 0xC6 = 'Uncorrectable Sector Count';
        0xC7 = 'UltraDMA CRC Error Count'; 0xE7 = 'SSD Life Left'; 0xE8 = 'Available Reserved Space';
        0xE9 = 'Media Wearout Indicator'; 0xF1 = 'Total Host Writes'; 0xF2 = 'Total Host Reads'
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
                        Unidade  = $disk.FriendlyName;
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
            $powerOnHours   = if (($null -ne $rel) -and ($null -ne $rel.PowerOnHours))           { [int64]$rel.PowerOnHours; }           else { $null; };
            $powerCycles    = if (($null -ne $rel) -and ($null -ne $rel.StartStopCycleCount))    { [int64]$rel.StartStopCycleCount; }    else { $null; };

            $healthScore = 100;
            $findings = @();

            if (($null -ne $wearPct) -and ($wearPct -gt 0)) {
                $healthScore = [math]::Max(0, 100 - $wearPct);
                $findings += "Desgaste SSD: $wearPct%";
            } elseif (($null -ne $ssdLifeLeft) -and ($ssdLifeLeft -gt 0) -and ($ssdLifeLeft -le 100)) {
                $healthScore = [int]$ssdLifeLeft;
                $findings += "Vida util restante SMART: $ssdLifeLeft%";
            };

            if ($reallocated -gt 0) { $healthScore -= [math]::Min(40, $reallocated * 5); $findings += "Setores realocados ($reallocated)"; };
            if ($pending -gt 0)     { $healthScore -= [math]::Min(40, $pending * 10); $findings += "Setores pendentes ($pending)"; };
            if (($uncorrect -gt 0) -or ($readErrorsUnc -gt 0) -or ($writeErrorsUnc -gt 0)) { $healthScore -= 35; $findings += "Erros de leitura/escrita nao corrigidos"; };
            if (($null -ne $tempC) -and ($tempC -ge 55)) { $healthScore -= 10; $findings += "Temperatura elevada ($tempC C)"; };
            if ($predictFail -or ([string]$disk.HealthStatus -ne 'Healthy')) { $healthScore = [math]::Min($healthScore, 20); $findings += "Falha iminente reportada pelo controlador"; };

            $healthScore = [math]::Max(0, [math]::Min(100, $healthScore));
            $diagStatus = if (($healthScore -ge 80) -and ([string]$disk.HealthStatus -eq 'Healthy') -and (-not $predictFail)) { 'Saudavel'; } elseif ($healthScore -ge 50) { 'Atencao'; } else { 'Critico'; };
            if ($findings.Count -eq 0) { $findings += 'Contadores SMART dentro dos parametros normais.'; };

            [PSCustomObject]@{
                Nome                  = $disk.FriendlyName;
                NumeroSerie           = ConvertTo-SafeText -Value $disk.SerialNumber;
                TipoMidia             = [string]$disk.MediaType;
                Barramento            = [string]$disk.BusType;
                Protocolo             = if ([string]$disk.BusType -eq 'NVMe') { 'NVMe PCIe'; } elseif ([string]$disk.BusType -eq 'SATA') { 'SATA AHCI'; } else { [string]$disk.BusType; };
                StatusControlador     = [string]$disk.HealthStatus;
                SaudePercentual       = $healthScore;
                Diagnostico           = $diagStatus;
                DesgasteSSDPercentual = $wearPct;
                TemperaturaC          = $tempC;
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

function Invoke-LocalBenchmarks {
    param([switch]$SkipStorage);

    $swCpu = [System.Diagnostics.Stopwatch]::StartNew();
    $acc = 0.0;
    for ($i = 1; $i -le 1500000; $i++) { $acc += [math]::Sqrt($i) * 0.12345; };
    $swCpu.Stop();
    $cpuSeconds = [math]::Max(0.01, $swCpu.Elapsed.TotalSeconds);
    $cpuScore = [math]::Round(1000.0 / $cpuSeconds, 0);

    $writeMBs = $null; $readMBs = $null; $storageClass = 'Nao executado';
    if (-not $SkipStorage) {
        $tempFile = Join-Path -Path $env:TEMP -ChildPath ("seattle_bench_{0}.tmp" -f [guid]::NewGuid().ToString('N'));
        try {
            $sizeBytes = 32 * 1024 * 1024;
            $buffer = New-Object byte[] $sizeBytes;
            (New-Object System.Random).NextBytes($buffer);

            $swWrite = [System.Diagnostics.Stopwatch]::StartNew();
            [System.IO.File]::WriteAllBytes($tempFile, $buffer);
            $swWrite.Stop();
            if ($swWrite.Elapsed.TotalSeconds -gt 0) { $writeMBs = [math]::Round((32.0 / $swWrite.Elapsed.TotalSeconds), 1); };

            $swRead = [System.Diagnostics.Stopwatch]::StartNew();
            $null = [System.IO.File]::ReadAllBytes($tempFile);
            $swRead.Stop();
            if ($swRead.Elapsed.TotalSeconds -gt 0) { $readMBs = [math]::Round((32.0 / $swRead.Elapsed.TotalSeconds), 1); };

            $storageClass = if ($writeMBs -ge 1200) { 'NVMe Alta Performance'; } elseif ($writeMBs -ge 300) { 'SSD SATA / NVMe Entrada'; } elseif ($writeMBs -ge 80) { 'HD Mecanico / SSD Saturado'; } else { 'Armazenamento Lento (Gargalo de I/O)'; };
        } catch {
            $storageClass = "Erro no teste: $($_.Exception.Message)";
        } finally {
            if (Test-Path -LiteralPath $tempFile) { Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue; };
        };
    };

    return [PSCustomObject]@{
        CPUScorePontos = $cpuScore; CPUTempoSegundos = [math]::Round($cpuSeconds, 3);
        DiscoEscritaSeqMBs = $writeMBs; DiscoLeituraSeqMBs = $readMBs; ClassificacaoDisco = $storageClass
    };
};

function Get-GpuSensorTelemetry {
    $gpus = @(Get-CimInstance -ClassName Win32_VideoController -Property Name, AdapterCompatibility, DriverVersion, VideoProcessor, CurrentHorizontalResolution, CurrentVerticalResolution, AdapterRAM |
        ForEach-Object {
            $res = if ($_.CurrentHorizontalResolution -and $_.CurrentVerticalResolution) { "$($_.CurrentHorizontalResolution)x$($_.CurrentVerticalResolution)"; } else { 'N/D'; };
            $vendor = if ($_.Name -match 'NVIDIA') { 'NVIDIA'; } elseif ($_.Name -match 'AMD|Radeon') { 'AMD'; } elseif ($_.Name -match 'Intel') { 'Intel'; } else { ConvertTo-SafeText -Value $_.AdapterCompatibility; };
            [PSCustomObject]@{
                Nome = ConvertTo-SafeText -Value $_.Name; FabricanteChip = $vendor; DriverVersao = $_.DriverVersion;
                Resolucao = $res; MemoriaRelatadaGB = ConvertTo-GB -Bytes $_.AdapterRAM;
                TemperaturaC = $null; UtilizacaoGPUPct = $null; FonteSensores = 'WMI / Driver Windows'
            };
        });

    $nvidiaSmi = Get-Command -Name 'nvidia-smi.exe' -ErrorAction SilentlyContinue;
    if (-not $nvidiaSmi -and (Test-Path 'C:\Windows\System32\nvidia-smi.exe')) { $nvidiaSmi = Get-Item 'C:\Windows\System32\nvidia-smi.exe'; };
    if ($null -ne $nvidiaSmi) {
        try {
            $smiOut = & $nvidiaSmi.FullName --query-gpu=name,temperature.gpu,utilization.gpu --format=csv,noheader,nounits 2>$null;
            foreach ($line in @($smiOut)) {
                $parts = $line -split ',';
                if ($parts.Count -ge 3) {
                    $gName = $parts[0].Trim(); $gTemp = [int]$parts[1].Trim(); $gUtil = [int]$parts[2].Trim();
                    foreach ($g in $gpus) {
                        if ($g.FabricanteChip -eq 'NVIDIA' -or $g.Nome -like "*$gName*") {
                            $g.TemperaturaC = $gTemp; $g.UtilizacaoGPUPct = $gUtil; $g.FonteSensores = 'NVIDIA-SMI Hardware Telemetry';
                        };
                    };
                };
            };
        } catch {};
    };
    return $gpus;
};

function Get-HardwareInventory {
    param([switch]$SkipStorageBenchmark);

    Write-Host '  Processador, utilizacao e frequencia...' -ForegroundColor Gray;
    $cpuPerf = Get-CimInstance -ClassName Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'" -ErrorAction SilentlyContinue;
    $cpuLoadPct = if ($null -ne $cpuPerf) { [int]$cpuPerf.PercentProcessorTime; } else { $null; };

    $cpu = @(Get-CimInstance -ClassName Win32_Processor -Property Name, Manufacturer, NumberOfCores, NumberOfLogicalProcessors, CurrentClockSpeed, MaxClockSpeed, SocketDesignation, LoadPercentage |
        ForEach-Object {
            $load = if ($null -ne $_.LoadPercentage) { [int]$_.LoadPercentage; } else { $cpuLoadPct; };
            [PSCustomObject]@{
                Modelo = ConvertTo-SafeText -Value $_.Name; Fabricante = ConvertTo-SafeText -Value $_.Manufacturer;
                Nucleos = $_.NumberOfCores; ProcessadoresLogicos = $_.NumberOfLogicalProcessors;
                FrequenciaAtualMHz = $_.CurrentClockSpeed; FrequenciaMaximaMHz = $_.MaxClockSpeed;
                UtilizacaoPercentual = $load; Soquete = $_.SocketDesignation
            };
        });

    Write-Host '  Memoria RAM (modulos, frequencia nominal/configurada e erros)...' -ForegroundColor Gray;
    $memoryDiag = Get-MemoryDiagnosticsDetailed;

    Write-Host '  Placas de video (NVIDIA/AMD/Intel)...' -ForegroundColor Gray;
    $gpu = @(Get-GpuSensorTelemetry);

    Write-Host '  Discos fisicos, S.M.A.R.T. e Benchmark...' -ForegroundColor Gray;
    $disks = @(Get-CimInstance -ClassName Win32_DiskDrive -Property Model, Manufacturer, SerialNumber, InterfaceType, MediaType, Size, FirmwareRevision, Status, DeviceID |
        ForEach-Object {
            [PSCustomObject]@{
                Modelo = ConvertTo-SafeText -Value $_.Model; Fabricante = ConvertTo-SafeText -Value $_.Manufacturer;
                NumeroSerie = ConvertTo-SafeText -Value $_.SerialNumber; Interface = $_.InterfaceType;
                CapacidadeGB = ConvertTo-GB -Bytes $_.Size; Firmware = ConvertTo-SafeText -Value $_.FirmwareRevision; Status = $_.Status
            };
        });

    $volumes = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -Property DeviceID, VolumeName, FileSystem, Size, FreeSpace |
        ForEach-Object {
            $freePct = if ($_.Size -gt 0) { [math]::Round(($_.FreeSpace / $_.Size) * 100, 1); } else { $null; };
            $usedPct = if ($_.Size -gt 0) { [math]::Round((($_.Size - $_.FreeSpace) / $_.Size) * 100, 1); } else { $null; };
            [PSCustomObject]@{
                Unidade = $_.DeviceID; Nome = ConvertTo-SafeText -Value $_.VolumeName; SistemaArquivos = $_.FileSystem;
                CapacidadeGB = ConvertTo-GB -Bytes $_.Size; LivreGB = ConvertTo-GB -Bytes $_.FreeSpace;
                LivrePercentual = $freePct; OcupadoPercentual = $usedPct
            };
        });

    $diskHealth = @(Get-DiskSmartDiagnostics);
    $allSmartAttrs = @($diskHealth | ForEach-Object { $_.AtributosSMART } | Where-Object { $null -ne $_ });

    Write-Host '  Executando benchmark local de CPU e Armazenamento...' -ForegroundColor Gray;
    $benchmarks = Invoke-LocalBenchmarks -SkipStorage:$SkipStorageBenchmark;

    Write-Host '  Ventoinhas, sensores termicos e bateria...' -ForegroundColor Gray;
    $fans = @(Get-CimInstance -ClassName Win32_Fan -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            Nome = ConvertTo-SafeText -Value $_.Name; Status = $_.Status;
            Velocidade = if ($_.DesiredSpeed) { "$($_.DesiredSpeed) RPM"; } else { 'Controlado por BIOS/EC'; }
        };
    });

    $temperatures = @(Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction SilentlyContinue |
        ForEach-Object {
            [PSCustomObject]@{
                Sensor = ConvertTo-SafeText -Value $_.InstanceName;
                TemperaturaC = [math]::Round(($_.CurrentTemperature / 10) - 273.15, 1);
                Metodo = 'Zona termica ACPI'
            };
        });

    $battery = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            Nome = ConvertTo-SafeText -Value $_.Name; Status = $_.Status;
            CargaPercentual = $_.EstimatedChargeRemaining; TempoRestanteMinutos = $_.EstimatedRunTime
        };
    });

    $batteryDesign = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction SilentlyContinue | Select-Object -First 1);
    $batteryFull   = @(Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction SilentlyContinue | Select-Object -First 1);
    $batteryHealthPct = $null;
    if (($batteryDesign.Count -gt 0) -and ($batteryFull.Count -gt 0) -and ($batteryDesign[0].DesignedCapacity -gt 0)) {
        $batteryHealthPct = [math]::Round(($batteryFull[0].FullChargedCapacity / $batteryDesign[0].DesignedCapacity) * 100, 1);
    };

    [PSCustomObject]@{
        Processadores          = $cpu;
        DiagnosticoMemoria     = $memoryDiag;
        PlacasVideo            = $gpu;
        DiscosFisicos          = $disks;
        SaudeDiscos            = $diskHealth;
        AtributosSMARTGlobais  = $allSmartAttrs;
        Volumes                = $volumes;
        Benchmarks             = $benchmarks;
        Ventoinhas             = $fans;
        SensoresTermicos       = $temperatures;
        Baterias               = $battery;
        SaudeBateriaPercentual = $batteryHealthPct
    };
};

# ============================================================
# 4. SOFTWARE, SERVICOS, INICIALIZACAO, SEGURANCA E EVENTOS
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
                    Nome = ConvertTo-SafeText -Value $_.DisplayName; Versao = ConvertTo-SafeText -Value $_.DisplayVersion;
                    Fabricante = ConvertTo-SafeText -Value $_.Publisher; DataInstalacao = ConvertTo-SafeText -Value $_.InstallDate
                };
            };
    };
    return @($items | Sort-Object Nome, Versao -Unique);
};

function Get-WindowsEventsAndCrashes {
    $events = @();
    $cutoff = (Get-Date).AddDays(-14);
    try {
        $sysEvents = Get-WinEvent -FilterHashtable @{ LogName = 'System'; Level = 1, 2; StartTime = $cutoff } -MaxEvents 40 -ErrorAction SilentlyContinue;
        foreach ($ev in @($sysEvents)) {
            $tipo = switch ($ev.Id) {
                41   { 'Desligamento Inesperado / Queda Energia (Kernel-Power)'; break }
                1001 { 'Tela Azul / BSOD (BugCheck)'; break }
                6008 { 'Desligamento Inesperado Anterior'; break }
                7    { 'Erro de Bloco Defeituoso em Disco'; break }
                51   { 'Erro de Paginacao / I/O Disco'; break }
                default { "Erro de Sistema ($($ev.ProviderName))" }
            };
            $events += [PSCustomObject]@{
                DataHora = $ev.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss'); Log = 'System';
                Nivel = if ($ev.Level -eq 1) { 'Critico'; } else { 'Erro'; }; IdEvento = $ev.Id;
                Categoria = $tipo; Resumo = (ConvertTo-SafeText -Value ($ev.Message -split "`n")[0])
            };
        };
    } catch {};

    try {
        $appEvents = Get-WinEvent -FilterHashtable @{ LogName = 'Application'; Id = 1000, 1001, 1002; StartTime = $cutoff } -MaxEvents 25 -ErrorAction SilentlyContinue;
        foreach ($ev in @($appEvents)) {
            $events += [PSCustomObject]@{
                DataHora = $ev.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss'); Log = 'Application';
                Nivel = 'Erro'; IdEvento = $ev.Id;
                Categoria = if ($ev.Id -eq 1002) { 'Travamento de Aplicativo (Hang)'; } else { 'Falha de Aplicativo (Crash)'; };
                Resumo = (ConvertTo-SafeText -Value ($ev.Message -split "`n")[0])
            };
        };
    } catch {};

    return @($events | Sort-Object DataHora -Descending);
};

function Get-SoftwareInventory {
    Write-Host '  Programas, servicos e inicializacao...' -ForegroundColor Gray;
    $programs = @(Get-InstalledSoftware);
    $startupItems = @(Get-CimInstance -ClassName Win32_StartupCommand -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ Nome = ConvertTo-SafeText -Value $_.Name; Comando = ConvertTo-SafeText -Value $_.Command; Localizacao = ConvertTo-SafeText -Value $_.Location };
    });
    $services = @(Get-CimInstance -ClassName Win32_Service -Property Name, DisplayName, State, StartMode -ErrorAction SilentlyContinue |
        Where-Object { $_.StartMode -eq 'Auto' -or $_.State -eq 'Running' } | Select-Object -First 250 |
        ForEach-Object {
            [PSCustomObject]@{ Nome = $_.Name; Exibicao = ConvertTo-SafeText -Value $_.DisplayName; Estado = $_.State; Inicializacao = $_.StartMode };
        });

    Write-Host '  Seguranca (Antivirus, Firewall, UAC, BitLocker)...' -ForegroundColor Gray;
    $antivirus = @(Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntivirusProduct -ErrorAction SilentlyContinue |
        ForEach-Object { [PSCustomObject]@{ Nome = $_.displayName; Caminho = $_.pathToSignedProductExe }; });

    $firewall = @();
    if (Get-Command -Name Get-NetFirewallProfile -ErrorAction SilentlyContinue) {
        try {
            $firewall = @(Get-NetFirewallProfile -ErrorAction Stop | ForEach-Object {
                [PSCustomObject]@{ Perfil = $_.Name; Habilitado = $_.Enabled; AcaoEntrada = [string]$_.DefaultInboundAction };
            });
        } catch {};
    };

    $uacReg = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -ErrorAction SilentlyContinue;
    $uacEnabled = if ($null -ne $uacReg) { [bool]($uacReg.EnableLUA -eq 1); } else { $null; };

    $bitlockerStatus = 'Nao disponivel';
    if (Get-Command -Name Get-BitLockerVolume -ErrorAction SilentlyContinue) {
        try { $bl = Get-BitLockerVolume -MountPoint 'C:' -ErrorAction Stop; $bitlockerStatus = "$($bl.ProtectionStatus) ($($bl.VolumeStatus))"; }
        catch { $bitlockerStatus = 'Requer privilegios de Administrador'; };
    };

    $license = @(Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "PartialProductKey IS NOT NULL AND Name LIKE 'Windows%'" -Property Name, LicenseStatus -ErrorAction SilentlyContinue |
        ForEach-Object {
            $status = switch ([int]$_.LicenseStatus) { 0 { 'Nao licenciado' }; 1 { 'Licenciado' }; default { 'Carencia / Indeterminado' }; };
            [PSCustomObject]@{ Produto = $_.Name; EstadoAtivacao = $status };
        });

    $updates = @(Get-HotFix -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{ KB = $_.HotFixID; Descricao = $_.Description; DataInstalacao = Format-CimDate -DateValue $_.InstalledOn };
    });

    $eventsAndCrashes = @(Get-WindowsEventsAndCrashes);

    [PSCustomObject]@{
        ProgramasInstalados = $programs; InicializacaoWindows = $startupItems; Servicos = $services;
        Antivirus = $antivirus; Firewall = $firewall;
        SegurancaAdicional = [PSCustomObject]@{ UACHabilitado = $uacEnabled; BitLockerUnidadeC = $bitlockerStatus };
        LicenciamentoWindows = $license; AtualizacoesInstaladas = $updates; EventosEFalhas = $eventsAndCrashes
    };
};

# ============================================================
# 5. REDE: CABO, WI-FI, ROTAS, PROXY, VPN E SPEEDTEST NACIONAL
# ============================================================

function Get-WifiDetailedDiagnostics {
    $currentWifi = [PSCustomObject]@{
        Conectado = $false; SSID = 'N/D'; BSSID = 'N/D'; IntensidadeSinal = $null;
        Canal = $null; FrequenciaBanda = 'N/D'; TipoRadio = 'N/D'; TaxaRxMbps = $null; TaxaTxMbps = $null
    };
    $visibleNetworks = @();

    # 1. Leitura nativa via API WLAN do Windows (wlanapi.dll - independe de idioma ou netsh)
    $nativeWlan = Get-NativeWlanApiData;
    if ($null -ne $nativeWlan) {
        $currentWifi = $nativeWlan;
    };

    # 2. Fallback via NetAdapter / NetConnectionProfile se wlanapi nao retornou
    if (-not $currentWifi.Conectado -and (Get-Command -Name Get-NetAdapter -ErrorAction SilentlyContinue)) {
        try {
            $wifiAdp = Get-NetAdapter -ErrorAction SilentlyContinue |
                Where-Object { ($_.Status -eq 'Up') -and ($_.Name -match 'Wi-Fi|Wireless|WLAN' -or $_.InterfaceDescription -match 'Wi-Fi|Wireless|802\.11|WLAN' -or $_.PhysicalMediaType -match '802\.11') } |
                Select-Object -First 1;

            if ($null -ne $wifiAdp) {
                $currentWifi.Conectado = $true;
                if ($wifiAdp.ReceiveLinkSpeed -gt 0)  { $currentWifi.TaxaRxMbps = [math]::Round($wifiAdp.ReceiveLinkSpeed / 1000000, 1); };
                if ($wifiAdp.TransmitLinkSpeed -gt 0) { $currentWifi.TaxaTxMbps = [math]::Round($wifiAdp.TransmitLinkSpeed / 1000000, 1); };

                if (Get-Command -Name Get-NetConnectionProfile -ErrorAction SilentlyContinue) {
                    $prof = Get-NetConnectionProfile -InterfaceIndex $wifiAdp.ifIndex -ErrorAction SilentlyContinue | Select-Object -First 1;
                    if (($null -ne $prof) -and (-not [string]::IsNullOrWhiteSpace($prof.Name))) {
                        $currentWifi.SSID = ConvertTo-SafeText -Value $prof.Name;
                    };
                };
            };
        } catch {};
    };

    # 3. Complemento via netsh (preenche apenas campos que ainda estejam N/D)
    $wlanInterfaces = Invoke-NetshOemLines -Arguments 'wlan show interfaces';
    if ($wlanInterfaces.Count -gt 0) {
        foreach ($line in $wlanInterfaces) {
            if ($line -match '^\s*(?:Estado|State)\s*:\s*(.+)$') {
                $st = $Matches[1].Trim();
                if ($st -match 'conectado|connected' -and $st -notmatch 'desconectado|disconnected') {
                    $currentWifi.Conectado = $true;
                };
            };
            if (($currentWifi.SSID -eq 'N/D') -and ($line -match '^\s*SSID\s*:\s*(.+)$')) {
                $valSsid = $Matches[1].Trim();
                if (-not [string]::IsNullOrWhiteSpace($valSsid)) { $currentWifi.SSID = $valSsid; };
            };
            if (($currentWifi.BSSID -eq 'N/D') -and ($line -match 'BSSID[^:]*:\s*([0-9a-fA-F]{2}(?::[0-9a-fA-F]{2}){5})')) {
                $currentWifi.BSSID = $Matches[1].Trim().ToUpper();
            };
            if (($null -eq $currentWifi.IntensidadeSinal) -and ($line -match '(?:Sinal|Signal)[^:]*:\s*(\d+)%')) {
                $currentWifi.IntensidadeSinal = [int]$Matches[1];
            };
            if (($null -eq $currentWifi.Canal) -and ($line -match '(?:Canal|Channel)[^:]*:\s*(\d+)')) {
                $ch = [int]$Matches[1];
                $currentWifi.Canal = $ch;
                if ($currentWifi.FrequenciaBanda -eq 'N/D') {
                    $currentWifi.FrequenciaBanda = Get-WifiFrequencyFromChannel -Channel $ch;
                };
            };
            if (($currentWifi.FrequenciaBanda -eq 'N/D') -and ($line -match '(?:Banda|Band)[^:]*:\s*(.+)$')) {
                $currentWifi.FrequenciaBanda = $Matches[1].Trim();
            };
            if (($currentWifi.TipoRadio -eq 'N/D') -and ($line -match '(?:Tipo de r.dio|Radio type)[^:]*:\s*(.+)$')) {
                $currentWifi.TipoRadio = $Matches[1].Trim();
            };
            if (($null -eq $currentWifi.TaxaRxMbps) -and ($line -match '(?:Taxa de recep..o|Receive rate)[^:]*:\s*([\d\.,]+)')) {
                $currentWifi.TaxaRxMbps = [double]($Matches[1] -replace ',', '.');
            };
            if (($null -eq $currentWifi.TaxaTxMbps) -and ($line -match '(?:Taxa de transmiss.o|Transmit rate)[^:]*:\s*([\d\.,]+)')) {
                $currentWifi.TaxaTxMbps = [double]($Matches[1] -replace ',', '.');
            };
        };
    };

    # 4. Escaneamento de redes visiveis ao redor
    $wlanNetworks = Invoke-NetshOemLines -Arguments 'wlan show networks mode=bssid';
    if ($wlanNetworks.Count -gt 0) {
        $curSsid = ''; $curAuth = ''; $curSignal = $null; $curChannel = $null; $curRadio = ''; $curBand = '';
        foreach ($line in $wlanNetworks) {
            if ($line -match '^SSID\s+\d+\s*:\s*(.*)$') {
                if ($curSsid -ne '' -or $null -ne $curSignal) {
                    $bandFinal = if ($curBand) { $curBand; } elseif ($curChannel) { Get-WifiFrequencyFromChannel -Channel $curChannel; } else { 'N/D'; };
                    $visibleNetworks += [PSCustomObject]@{
                        SSID = if ($curSsid) { $curSsid; } else { '[Rede Oculta]'; }; Seguranca = $curAuth;
                        IntensidadeSinal = $curSignal; Canal = $curChannel;
                        Banda = $bandFinal; PadraoRadio = $curRadio
                    };
                };
                $curSsid = $Matches[1].Trim(); $curAuth = ''; $curSignal = $null; $curChannel = $null; $curRadio = ''; $curBand = '';
            }
            elseif ($line -match '(?:Autentica..o|Authentication)[^:]*:\s*(.+)$') { $curAuth = $Matches[1].Trim(); }
            elseif ($line -match '(?:Sinal|Signal)[^:]*:\s*(\d+)%' -and $null -eq $curSignal) { $curSignal = [int]$Matches[1]; }
            elseif ($line -match '(?:Canal|Channel)[^:]*:\s*(\d+)' -and $null -eq $curChannel) { $curChannel = [int]$Matches[1]; }
            elseif ($line -match '(?:Banda|Band)[^:]*:\s*(.+)$' -and $curBand -eq '') { $curBand = $Matches[1].Trim(); }
            elseif ($line -match '(?:Tipo de r.dio|Radio type)[^:]*:\s*(.+)$' -and $curRadio -eq '') { $curRadio = $Matches[1].Trim(); };
        };
        if ($curSsid -ne '' -or $null -ne $curSignal) {
            $bandFinal = if ($curBand) { $curBand; } elseif ($curChannel) { Get-WifiFrequencyFromChannel -Channel $curChannel; } else { 'N/D'; };
            $visibleNetworks += [PSCustomObject]@{
                SSID = if ($curSsid) { $curSsid; } else { '[Rede Oculta]'; }; Seguranca = $curAuth;
                IntensidadeSinal = $curSignal; Canal = $curChannel;
                Banda = $bandFinal; PadraoRadio = $curRadio
            };
        };
    };

    return [PSCustomObject]@{ ConexaoAtiva = $currentWifi; RedesVisiveis = @($visibleNetworks | Sort-Object IntensidadeSinal -Descending) };
};

function Get-ProxyAndVpnInfo {
    $inetSettings = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue;
    $proxyEnabled = if ($null -ne $inetSettings) { [bool]($inetSettings.ProxyEnable -eq 1); } else { $false; };
    $proxyServer  = if ($null -ne $inetSettings -and $inetSettings.ProxyServer) { [string]$inetSettings.ProxyServer; } else { 'Nenhum'; };
    $autoConfig   = if ($null -ne $inetSettings -and $inetSettings.AutoConfigURL) { [string]$inetSettings.AutoConfigURL; } else { 'Nenhum'; };

    $vpnAdapters = @(Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue |
        Where-Object { $_.Description -match 'VPN|TAP-Windows|WireGuard|OpenVPN|Fortinet|Cisco AnyConnect|GlobalProtect|Pulse Secure|WAN Miniport \(IKEv2|L2TP|PPTP|SSTP\)' } |
        ForEach-Object { [PSCustomObject]@{ Descricao = $_.Description; Ativo = [bool]$_.IPEnabled; IP = (@($_.IPAddress) -join ', ') }; });

    if (Get-Command -Name Get-VpnConnection -ErrorAction SilentlyContinue) {
        try {
            Get-VpnConnection -ErrorAction Stop | ForEach-Object {
                $vpnAdapters += [PSCustomObject]@{ Descricao = "Perfil VPN Windows: $($_.Name) ($($_.ServerAddress))"; Ativo = ($_.ConnectionStatus -eq 'Connected'); IP = $_.ConnectionStatus };
            };
        } catch {};
    };
    return [PSCustomObject]@{ ProxyHabilitado = $proxyEnabled; ServidorProxy = $proxyServer; ScriptPAC = $autoConfig; AdaptadoresVPN = $vpnAdapters };
};

function Get-NetworkSpeedClassification {
    param([int64]$BitsPerSecond, [string]$InterfaceType, [string]$Description, [string]$LinkDuplex);
    $isWifi = ($InterfaceType -match 'Wireless|802\.11|Wi-Fi') -or ($Description -match 'Wi-Fi|Wireless|802\.11|WLAN');
    $isGigabitHardware = ($Description -match 'Gigabit|GbE|1000|2\.5GbE|5GbE|10GbE|PCIe GBE');

    if ($BitsPerSecond -le 0) {
        return [PSCustomObject]@{
            TipoConexao = if ($isWifi) { 'Wi-Fi (Sem Fio)'; } else { 'Ethernet / Cabo'; };
            VelocidadeMbps = 0; LinkFormatado = 'Desconectado / N/D'; PadraoRede = 'Sem link ativo';
            GargaloDetectado = $false; DiagnosticoCabo = if ($isWifi) { 'Interface Wi-Fi desconectada.'; } else { 'Cabo desconectado ou porta sem link.'; }
        };
    };

    $mbps = [math]::Round($BitsPerSecond / 1000000, 0);
    $gbps = [math]::Round($BitsPerSecond / 1000000000, 2);
    $linkText = if ($mbps -ge 1000) { "$gbps Gbps ($mbps Mbps)"; } else { "$mbps Mbps"; };

    if ($isWifi) {
        return [PSCustomObject]@{ TipoConexao = 'Wi-Fi (Sem Fio)'; VelocidadeMbps = $mbps; LinkFormatado = $linkText; PadraoRede = "Wi-Fi ($linkText)"; GargaloDetectado = $false; DiagnosticoCabo = 'Conexao sem fio.'; };
    };

    $gargalo = $false; $diagCabo = '';
    if ($mbps -ge 1000) {
        $standard = if ($mbps -ge 2500) { "Multi-Gigabit ($linkText)"; } else { 'Gigabit Ethernet (1 Gbps)'; };
        $diagCabo = 'OK: Cabo Cat5e/Cat6 e porta negociando em Gigabit pleno.';
    } elseif ($mbps -ge 100) {
        $standard = 'Fast Ethernet (100 Mbps - Limitado)'; $gargalo = $true;
        $diagCabo = if ($isGigabitHardware) { 'GARGALO DE CABO/PORTA: Placa Gigabit negociou a 100 Mbps (cabo Cat5, fio partido ou porta 10/100).'; } else { 'LIMITACAO DE LINK (100 Mbps).'; };
    } else {
        $standard = 'Ethernet Legado (10 Mbps - Critico)'; $gargalo = $true;
        $diagCabo = 'DEGRADACAO SEVERA NO CABO (10 Mbps).';
    };

    return [PSCustomObject]@{ TipoConexao = 'Ethernet (Cabo)'; VelocidadeMbps = $mbps; LinkFormatado = $linkText; PadraoRede = $standard; GargaloDetectado = $gargalo; DiagnosticoCabo = $diagCabo };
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
        [int]$UploadBytes = 5000000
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

    $pings = @();
    for ($p = 1; $p -le 3; $p++) {
        $wcPing = $null;
        $sw = [System.Diagnostics.Stopwatch]::StartNew();
        try {
            $wcPing = New-ConfiguredWebClient -OriginUrl $OriginHeader;
            $sep = if ($PingUrl -match '\?') { '&' } else { '?' };
            $null = $wcPing.DownloadData("$PingUrl$($sep)t=$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())_$p");
            $sw.Stop();
            $pings += [double]$sw.Elapsed.TotalMilliseconds;
        }
        catch {
            $sw.Stop();
        }
        finally {
            if ($null -ne $wcPing) { try { $wcPing.Dispose(); } catch {}; };
        };
    };

    if ($pings.Count -eq 0) {
        $nodeResult.Observacao = 'Servidor nacional inacessivel ou bloqueado pelo firewall/proxy.';
        return $nodeResult;
    };

    $nodeResult.Disponivel = $true;
    $nodeResult.Status     = 'Concluido';
    $nodeResult.PingMs     = [math]::Round((($pings | Measure-Object -Average).Average), 0);

    if ($pings.Count -ge 2) {
        $diffs = @();
        for ($j = 1; $j -lt $pings.Count; $j++) {
            $diffs += [math]::Abs($pings[$j] - $pings[$j - 1]);
        };
        $nodeResult.JitterMs = [math]::Round((($diffs | Measure-Object -Average).Average), 1);
    } else {
        $nodeResult.JitterMs = 0;
    };

    $wcDown = $null;
    try {
        $wcDown = New-ConfiguredWebClient -OriginUrl $OriginHeader;
        $sepD = if ($DownloadUrl -match '\?') { '&' } else { '?' };
        $finalDownUrl = "$DownloadUrl$($sepD)nocache=$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())";

        $swDown = [System.Diagnostics.Stopwatch]::StartNew();
        $bytesDown = $wcDown.DownloadData($finalDownUrl);
        $swDown.Stop();

        if (($null -ne $bytesDown) -and ($bytesDown.Length -gt 0) -and ($swDown.Elapsed.TotalSeconds -gt 0)) {
            $nodeResult.DownloadMbps = [math]::Round((([double]$bytesDown.Length * 8.0) / $swDown.Elapsed.TotalSeconds) / 1000000.0, 2);
        };
    }
    catch {
        $nodeResult.Observacao = "Falha no download: $($_.Exception.Message)";
    }
    finally {
        if ($null -ne $wcDown) { try { $wcDown.Dispose(); } catch {}; };
    };

    if (-not [string]::IsNullOrWhiteSpace($UploadUrl)) {
        $wcUp = $null;
        try {
            $payload = New-Object byte[] $UploadBytes;
            (New-Object System.Random).NextBytes($payload);

            $wcUp = New-ConfiguredWebClient -OriginUrl $OriginHeader;
            $wcUp.Headers.Add('Content-Type', 'application/octet-stream');

            $sepU = if ($UploadUrl -match '\?') { '&' } else { '?' };
            $finalUpUrl = "$UploadUrl$($sepU)nocache=$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())";

            $swUp = [System.Diagnostics.Stopwatch]::StartNew();
            $null = $wcUp.UploadData($finalUpUrl, 'POST', $payload);
            $swUp.Stop();

            if ($swUp.Elapsed.TotalSeconds -gt 0) {
                $nodeResult.UploadMbps = [math]::Round((([double]$UploadBytes * 8.0) / $swUp.Elapsed.TotalSeconds) / 1000000.0, 2);
            };
        }
        catch {}
        finally {
            if ($null -ne $wcUp) { try { $wcUp.Dispose(); } catch {}; };
        };
    };

    if ([string]::IsNullOrWhiteSpace($nodeResult.Observacao)) {
        $nodeResult.Observacao = 'Afericao nacional concluida.';
    };

    return $nodeResult;
};

function Test-MultiServerSpeed {
    param(
        [bool]$HasActiveGateway,
        [switch]$SkipSpeedTest
    );

    $summary = [PSCustomObject]@{
        Online             = $false;
        StatusTexto        = 'Computador Offline';
        IPPublico          = 'N/D';
        ProvedorISP        = 'N/D';
        MelhorDownloadMbps = $null;
        MelhorUploadMbps   = $null;
        MenorPingMs        = $null;
        ServidoresTestados = @();
        Observacao         = 'Nenhuma conexao ativa com a internet detectada.'
    };

    if (-not $HasActiveGateway) {
        $summary.Observacao = 'Computador Offline: nenhum adaptador possui gateway padrao ativo.';
        return $summary;
    };

    try {
        $ipInfo = Invoke-RestMethod -Uri 'https://ipwho.is/' -Method Get -TimeoutSec 5 -ErrorAction Stop;
        if ($ipInfo.success -eq $true) {
            $summary.Online      = $true;
            $summary.StatusTexto = 'Online';
            $summary.IPPublico   = ConvertTo-SafeText -Value $ipInfo.ip;
            $summary.ProvedorISP = if ($ipInfo.connection -and $ipInfo.connection.isp) { ConvertTo-SafeText -Value $ipInfo.connection.isp; } else { 'Nao identificado'; };
        };
    }
    catch {
        try {
            $null = Invoke-WebRequest -Uri 'https://speed.cloudflare.com/__down?bytes=64' -Method Get -TimeoutSec 5 -UseBasicParsing -ErrorAction Stop;
            $summary.Online      = $true;
            $summary.StatusTexto = 'Online';
        }
        catch {
            $summary.Online      = $false;
            $summary.StatusTexto = 'Computador Offline';
            $summary.Observacao  = 'Computador Offline: sem acesso a internet.';
            return $summary;
        };
    };

    if ($SkipSpeedTest) {
        $summary.Observacao = 'Computador Online. Teste de velocidade desabilitado por parametro.';
        return $summary;
    };

    $testResults = @();

    # 1. nPerf Brasil (Equinix SP / IX.br - Download + Upload + Ping)
    Write-Host '    [1/3] Testando nPerf Brasil (Sao Paulo / IX.br)...' -ForegroundColor DarkGray;
    $testResults += Invoke-SingleNodeBenchmark `
        -PlatformName 'nPerf Brasil' `
        -ServerLabel 'Equinix SP / nPerf Edge Brasil' `
        -OriginHeader 'https://www.nperf.com' `
        -PingUrl 'https://sao-br.nperf.net/ping' `
        -DownloadUrl 'https://sao-br.nperf.net/download?size=15000000' `
        -UploadUrl 'https://sao-br.nperf.net/upload' `
        -UploadBytes 5000000;

    # 2. Cloudflare Speed Brasil (PoP Local Anycast GRU/CNF/GIG - Download + Upload + Ping)
    Write-Host '    [2/3] Testando Cloudflare Speed Brasil (Anycast Local)...' -ForegroundColor DarkGray;
    $testResults += Invoke-SingleNodeBenchmark `
        -PlatformName 'Cloudflare Brasil' `
        -ServerLabel 'speed.cloudflare.com (PoP Nacional)' `
        -OriginHeader 'https://speed.cloudflare.com' `
        -PingUrl 'https://speed.cloudflare.com/__down?bytes=64' `
        -DownloadUrl 'https://speed.cloudflare.com/__down?bytes=15000000' `
        -UploadUrl 'https://speed.cloudflare.com/__up' `
        -UploadBytes 5000000;

    # 3. Backbone Academico RNP / UFPR (Curitiba/SP IX.br - Download Nacional)
    Write-Host '    [3/3] Testando Backbone RNP / UFPR Brasil (IX.br)...' -ForegroundColor DarkGray;
    $testResults += Invoke-SingleNodeBenchmark `
        -PlatformName 'RNP / UFPR Brasil' `
        -ServerLabel 'mirror.ufpr.br (Backbone Nacional IX.br)' `
        -OriginHeader '' `
        -PingUrl 'https://mirror.ufpr.br/' `
        -DownloadUrl 'https://mirror.ufpr.br/archlinux/iso/latest/archlinux-bootstrap-x86_64.tar.zst' `
        -UploadUrl '';

    $summary.ServidoresTestados = $testResults;

    $validDown = @($testResults | Where-Object { $null -ne $_.DownloadMbps } | Select-Object -ExpandProperty DownloadMbps);
    $validUp   = @($testResults | Where-Object { $null -ne $_.UploadMbps }   | Select-Object -ExpandProperty UploadMbps);
    $validPing = @($testResults | Where-Object { $null -ne $_.PingMs }       | Select-Object -ExpandProperty PingMs);

    if ($validDown.Count -gt 0) { $summary.MelhorDownloadMbps = ($validDown | Measure-Object -Maximum).Maximum; };
    if ($validUp.Count -gt 0)   { $summary.MelhorUploadMbps   = ($validUp | Measure-Object -Maximum).Maximum; };
    if ($validPing.Count -gt 0) { $summary.MenorPingMs        = ($validPing | Measure-Object -Minimum).Minimum; };

    $summary.Observacao = 'Bateria nacional concluida em 3 servidores brasileiros (nPerf, Cloudflare BR e RNP/UFPR).';
    return $summary;
};

function Get-NetworkInventory {
    param([switch]$SkipSpeedTest);

    Write-Host '  Adaptadores Ethernet/Wi-Fi, rotas, proxy e VPN...' -ForegroundColor Gray;
    $netAdapterMap = @{};
    if (Get-Command -Name Get-NetAdapter -ErrorAction SilentlyContinue) {
        Get-NetAdapter -ErrorAction SilentlyContinue | ForEach-Object { $netAdapterMap[[int]$_.ifIndex] = $_; };
    };

    $wmiSpeedMap = @{};
    Get-CimInstance -ClassName Win32_NetworkAdapter -Property InterfaceIndex, Speed -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.InterfaceIndex) { $wmiSpeedMap[[int]$_.InterfaceIndex] = $_; };
    };

    $allAdapters = @(
        Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -ErrorAction SilentlyContinue |
        Where-Object { $_.MACAddress -and ($_.Description -notmatch 'WAN Miniport|Kernel Debug|Microsoft Wi-Fi Direct|Bluetooth|Hyper-V Virtual Switch') } |
        ForEach-Object {
            $idx = [int]$_.InterfaceIndex;
            $netAdp = if ($netAdapterMap.ContainsKey($idx)) { $netAdapterMap[$idx]; } else { $null; };
            $wmiAdp = if ($wmiSpeedMap.ContainsKey($idx))   { $wmiSpeedMap[$idx]; }   else { $null; };

            [int64]$rawSpeed = 0;
            if (($null -ne $netAdp) -and ($netAdp.TransmitLinkSpeed -gt 0)) { $rawSpeed = [int64]$netAdp.TransmitLinkSpeed; }
            elseif (($null -ne $wmiAdp) -and ($wmiAdp.Speed -gt 0))         { $rawSpeed = [int64]$wmiAdp.Speed; };

            $ifType = if ($null -ne $netAdp) { ([string]$netAdp.MediaType + ' ' + [string]$netAdp.PhysicalMediaType); } else { ''; };
            $duplex = if (($null -ne $netAdp) -and ($null -ne $netAdp.FullDuplex)) { if ($netAdp.FullDuplex) { 'Full-Duplex'; } else { 'Half-Duplex'; }; } else { 'Desconhecido'; };
            $speedInfo = Get-NetworkSpeedClassification -BitsPerSecond $rawSpeed -InterfaceType $ifType -Description $_.Description -LinkDuplex $duplex;
            $statusText = if ($null -ne $netAdp) { [string]$netAdp.Status; } elseif ($_.IPEnabled) { 'Up'; } else { 'Disconnected'; };

            [PSCustomObject]@{
                NomeInterface = if ($null -ne $netAdp) { $netAdp.Name; } else { "Interface $idx"; };
                Descricao = $_.Description; Status = $statusText; IPEnabled = [bool]$_.IPEnabled;
                TipoConexao = $speedInfo.TipoConexao; PadraoRede = $speedInfo.PadraoRede;
                VelocidadeLink = $speedInfo.LinkFormatado; VelocidadeMbps = $speedInfo.VelocidadeMbps;
                Duplex = $duplex; GargaloCabo = $speedInfo.GargaloDetectado; DiagnosticoCabo = $speedInfo.DiagnosticoCabo;
                MAC = $_.MACAddress; EnderecosIP = @($_.IPAddress); Gateway = @($_.DefaultIPGateway); DNS = @($_.DNSServerSearchOrder)
            };
        }
    );

    $wifiDetails = Get-WifiDetailedDiagnostics;
    $proxyAndVpn = Get-ProxyAndVpnInfo;

    $routes = @();
    if (Get-Command -Name Get-NetRoute -ErrorAction SilentlyContinue) {
        try {
            $routes = @(Get-NetRoute -AddressFamily IPv4 -ErrorAction Stop | Select-Object -First 60 | ForEach-Object {
                [PSCustomObject]@{ Interface = $_.InterfaceAlias; Destino = $_.DestinationPrefix; ProximoSalto = $_.NextHop; Metrica = $_.RouteMetric };
            });
        } catch {};
    };

    $hasGateway = [bool]($allAdapters | Where-Object { ($_.Status -eq 'Up' -or $_.IPEnabled) -and ($_.Gateway.Count -gt 0) });
    Write-Host '  Executando bateria nacional de velocidade (nPerf / Cloudflare / RNP)...' -ForegroundColor Gray;
    $internetTest = Test-MultiServerSpeed -HasActiveGateway $hasGateway -SkipSpeedTest:$SkipSpeedTest;

    $parecerGeralRede = if (-not $internetTest.Online) {
        'Computador Offline: sem conexao ativa com a internet.';
    } else {
        $caboGargalo = $allAdapters | Where-Object { ($_.Status -eq 'Up') -and ($_.GargaloCabo -eq $true) } | Select-Object -First 1;
        $maxDown = $internetTest.MelhorDownloadMbps;
        if ($null -ne $caboGargalo) {
            "ALERTA DE GARGALO FISICO: Internet online ($maxDown Mbps), porem '$($caboGargalo.NomeInterface)' esta limitada a $($caboGargalo.VelocidadeLink). $($caboGargalo.DiagnosticoCabo)";
        } else {
            "Conexao saudavel ($($internetTest.StatusTexto) - Pico Download: $maxDown Mbps | Upload: $($internetTest.MelhorUploadMbps) Mbps | Ping Minimo: $($internetTest.MenorPingMs) ms).";
        };
    };

    $processCache = @{ 0 = 'Sistema' };
    Get-Process -ErrorAction SilentlyContinue | ForEach-Object { $processCache[$_.Id] = $_.ProcessName; };

    $tcpListen = @(); $tcpEstablished = @();
    if (Get-Command -Name Get-NetTCPConnection -ErrorAction SilentlyContinue) {
        try {
            $allTcp = @(Get-NetTCPConnection -ErrorAction Stop);
            $tcpListen = @($allTcp | Where-Object { $_.State -eq 'Listen' } | Select-Object -First 300 | ForEach-Object {
                [PSCustomObject]@{ EnderecoLocal = $_.LocalAddress; Porta = $_.LocalPort; PID = $_.OwningProcess; Processo = if ($processCache.ContainsKey($_.OwningProcess)) { $processCache[$_.OwningProcess]; } else { 'N/D'; } };
            });
            $tcpEstablished = @($allTcp | Where-Object { $_.State -eq 'Established' } | Select-Object -First 200 | ForEach-Object {
                [PSCustomObject]@{ Local = "$($_.LocalAddress):$($_.LocalPort)"; Remoto = "$($_.RemoteAddress):$($_.RemotePort)"; PID = $_.OwningProcess; Processo = if ($processCache.ContainsKey($_.OwningProcess)) { $processCache[$_.OwningProcess]; } else { 'N/D'; } };
            });
        } catch {};
    };

    [PSCustomObject]@{
        StatusConectividade = $internetTest.StatusTexto; ParecerGeralRede = $parecerGeralRede;
        TesteVelocidadeInternet = $internetTest; WiFi = $wifiDetails; ProxyEVPN = $proxyAndVpn;
        RotasIPv4 = $routes; Adaptadores = $allAdapters; PortasTCPEmEscuta = $tcpListen; ConexoesTCPEstabelecidas = $tcpEstablished
    };
};

function Get-ComputerLocation {
    param([switch]$SkipExternalIpLookup, [bool]$IsOnline = $true);
    $result = [PSCustomObject]@{
        Disponivel = $false; Latitude = $null; Longitude = $null; Cidade = $null; Regiao = $null; Pais = $null; Metodo = 'NAO IDENTIFICADO'; Observacao = $null
    };
    if (-not $IsOnline) { $result.Observacao = 'Computador Offline.'; return $result; };
    if ($SkipExternalIpLookup) { $result.Observacao = 'Consulta desabilitada.'; return $result; };
    try {
        $response = Invoke-RestMethod -Uri 'https://ipwho.is/' -Method Get -TimeoutSec 6 -ErrorAction Stop;
        if (($response.success -eq $true) -and ($null -ne $response.latitude)) {
            $result.Disponivel = $true; $result.Latitude = [math]::Round([double]$response.latitude, 6); $result.Longitude = [math]::Round([double]$response.longitude, 6);
            $result.Metodo = 'Geolocalizacao por IP'; $result.Cidade = ConvertTo-SafeText -Value $response.city;
            $result.Regiao = ConvertTo-SafeText -Value $response.region; $result.Pais = ConvertTo-SafeText -Value $response.country;
            $result.Observacao = 'Localizacao obtida com sucesso.';
        };
    } catch { $result.Observacao = "Falha: $($_.Exception.Message)"; };
    return $result;
};

# ============================================================
# 6. MOTOR DE SAUDE GERAL (HEALTH SCORE 0-100) E RECOMENDACOES
# ============================================================

function Get-SystemHealthScore {
    param($Identificacao, $Hardware, $Software, $Rede);

    $score = 100; $criticos = 0; $atencoes = 0; $normais = 0;
    $recomendacoes = @(); $pilares = @();

    # Pilar 1: Saude S.M.A.R.T. dos Discos
    $discos = @($Hardware.SaudeDiscos);
    $discoCritico = $discos | Where-Object { $_.Diagnostico -eq 'Critico' } | Select-Object -First 1;
    $discoAtencao = $discos | Where-Object { $_.Diagnostico -eq 'Atencao' } | Select-Object -First 1;
    if ($null -ne $discoCritico) {
        $score -= 25; $criticos++;
        $recomendacoes += "[CRITICO] Realizar backup imediato e substituir a unidade '$($discoCritico.Nome)' ($($discoCritico.ParecerTecnico)).";
        $pilares += [PSCustomObject]@{ Componente = 'Saude S.M.A.R.T. Armazenamento'; Status = 'Critico'; Detalhe = $discoCritico.ParecerTecnico };
    } elseif ($null -ne $discoAtencao) {
        $score -= 8; $atencoes++;
        $recomendacoes += "[ATENCAO] Monitorar desgaste da unidade '$($discoAtencao.Nome)' ($($discoAtencao.ParecerTecnico)).";
        $pilares += [PSCustomObject]@{ Componente = 'Saude S.M.A.R.T. Armazenamento'; Status = 'Atencao'; Detalhe = $discoAtencao.ParecerTecnico };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Saude S.M.A.R.T. Armazenamento'; Status = 'Normal'; Detalhe = 'Todos os discos saudaveis.' };
    };

    # Pilar 2: Espaco Livre em Disco
    $volCheio = @($Hardware.Volumes) | Where-Object { $_.OcupadoPercentual -ge 92 } | Select-Object -First 1;
    $volAlerta = @($Hardware.Volumes) | Where-Object { $_.OcupadoPercentual -ge 80 -and $_.OcupadoPercentual -lt 92 } | Select-Object -First 1;
    if ($null -ne $volCheio) {
        $score -= 12; $criticos++;
        $recomendacoes += "[CRITICO] Liberar espaco na unidade $($volCheio.Unidade) ($($volCheio.OcupadoPercentual)% ocupada).";
        $pilares += [PSCustomObject]@{ Componente = 'Capacidade / Espaco Livre'; Status = 'Critico'; Detalhe = "Unidade $($volCheio.Unidade) com $($volCheio.OcupadoPercentual)% de uso." };
    } elseif ($null -ne $volAlerta) {
        $score -= 5; $atencoes++;
        $recomendacoes += "[ATENCAO] Executar limpeza na unidade $($volAlerta.Unidade) ($($volAlerta.OcupadoPercentual)% ocupada).";
        $pilares += [PSCustomObject]@{ Componente = 'Capacidade / Espaco Livre'; Status = 'Atencao'; Detalhe = "Unidade $($volAlerta.Unidade) com $($volAlerta.OcupadoPercentual)% de uso." };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Capacidade / Espaco Livre'; Status = 'Normal'; Detalhe = 'Espaco livre adequado.' };
    };

    # Pilar 3: Memoria RAM (Capacidade, XMP/Frequencia e Erros de Teste)
    $memDiag = $Hardware.DiagnosticoMemoria;
    $ramPct  = $memDiag.UsoPercentual;
    $ramGB   = $memDiag.CapacidadeTotalInstaladaGB;
    if ($memDiag.ErrosEncontrados.Count -gt 0) {
        $score -= 22; $criticos++;
        $recomendacoes += "[CRITICO] Erros de hardware/integridade detectados na Memoria RAM ($($memDiag.ResumoErros)). Testar modulos individualmente e substituir pente defeituoso.";
        $pilares += [PSCustomObject]@{ Componente = 'Memoria RAM & Integridade'; Status = 'Critico'; Detalhe = $memDiag.ResumoErros };
    } elseif (($null -ne $ramGB) -and ($ramGB -lt 8)) {
        $score -= 8; $atencoes++;
        $recomendacoes += "[ATENCAO] Memoria RAM de apenas $ramGB GB ($($memDiag.SlotsUtilizadosResumo)). Recomenda-se upgrade para 8 GB ou 16 GB.";
        $pilares += [PSCustomObject]@{ Componente = 'Memoria RAM & Integridade'; Status = 'Atencao'; Detalhe = "$ramGB GB instalados ($($memDiag.SlotsUtilizadosResumo))." };
    } elseif ($memDiag.AlertasFrequenciaXMP -gt 0) {
        $score -= 4; $atencoes++;
        $recomendacoes += "[ATENCAO] $($memDiag.AlertasFrequenciaXMP) modulo(s) de RAM operando abaixo da frequencia nominal. Habilitar perfil XMP/DOCP no BIOS para ganho de desempenho.";
        $pilares += [PSCustomObject]@{ Componente = 'Memoria RAM & Integridade'; Status = 'Atencao'; Detalhe = "Operando abaixo da frequencia nominal ($($memDiag.SlotsUtilizadosResumo))." };
    } elseif (($null -ne $ramPct) -and ($ramPct -ge 88)) {
        $score -= 5; $atencoes++;
        $recomendacoes += "[ATENCAO] Uso elevado de Memoria RAM ($ramPct% em uso).";
        $pilares += [PSCustomObject]@{ Componente = 'Memoria RAM & Integridade'; Status = 'Atencao'; Detalhe = "$ramPct% em uso ($ramGB GB totais)." };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Memoria RAM & Integridade'; Status = 'Normal'; Detalhe = "$ramGB GB ($($memDiag.SlotsUtilizadosResumo)) - Sem erros." };
    };

    # Pilar 4: Processador
    $cpuLoad = @($Hardware.Processadores)[0].UtilizacaoPercentual;
    if (($null -ne $cpuLoad) -and ($cpuLoad -ge 90)) {
        $score -= 6; $atencoes++;
        $recomendacoes += "[ATENCAO] Processador sob alta carga ($cpuLoad%).";
        $pilares += [PSCustomObject]@{ Componente = 'Processador (CPU)'; Status = 'Atencao'; Detalhe = "Carga atual em $cpuLoad%." };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Processador (CPU)'; Status = 'Normal'; Detalhe = "Operando normalmente (Carga: $cpuLoad%)." };
    };

    # Pilar 5: Temperatura
    $maxTemp = 0;
    @($Hardware.SensoresTermicos) | ForEach-Object { if ($_.TemperaturaC -gt $maxTemp) { $maxTemp = $_.TemperaturaC; }; };
    @($Hardware.SaudeDiscos) | ForEach-Object { if ($_.TemperaturaC -gt $maxTemp) { $maxTemp = $_.TemperaturaC; }; };
    if ($maxTemp -ge 85) {
        $score -= 12; $criticos++;
        $recomendacoes += "[CRITICO] Superaquecimento detectado ($maxTemp C). Realizar limpeza interna e troca de pasta termica.";
        $pilares += [PSCustomObject]@{ Componente = 'Termica & Refrigeracao'; Status = 'Critico'; Detalhe = "Temperatura maxima de $maxTemp C." };
    } elseif ($maxTemp -ge 70) {
        $score -= 4; $atencoes++;
        $recomendacoes += "[ATENCAO] Temperatura elevada ($maxTemp C). Verificar fluxo de ar.";
        $pilares += [PSCustomObject]@{ Componente = 'Termica & Refrigeracao'; Status = 'Atencao'; Detalhe = "Temperatura de $maxTemp C." };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Termica & Refrigeracao'; Status = 'Normal'; Detalhe = if ($maxTemp -gt 0) { "Temperatura controlada ($maxTemp C)." } else { "Sensores normais." }; };
    };

    # Pilar 6: Cabo de Rede / Wi-Fi
    $caboGargalo = @($Rede.Adaptadores) | Where-Object { ($_.Status -eq 'Up') -and ($_.GargaloCabo -eq $true) } | Select-Object -First 1;
    $wifiSinal = $Rede.WiFi.ConexaoAtiva.IntensidadeSinal;
    if ($null -ne $caboGargalo) {
        $score -= 6; $atencoes++;
        $recomendacoes += "[ATENCAO] Substituir cabo de rede ou revisar porta na interface '$($caboGargalo.NomeInterface)' (limitada a $($caboGargalo.VelocidadeLink)).";
        $pilares += [PSCustomObject]@{ Componente = 'Infraestrutura Fisica de Rede'; Status = 'Atencao'; Detalhe = "Link limitado a $($caboGargalo.VelocidadeLink)." };
    } elseif (($null -ne $wifiSinal) -and ($wifiSinal -lt 55)) {
        $score -= 5; $atencoes++;
        $recomendacoes += "[ATENCAO] Sinal Wi-Fi fraco ($wifiSinal%). Preferir banda 5 GHz ou cabo.";
        $pilares += [PSCustomObject]@{ Componente = 'Infraestrutura Fisica de Rede'; Status = 'Atencao'; Detalhe = "Sinal Wi-Fi em $wifiSinal%." };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Infraestrutura Fisica de Rede'; Status = 'Normal'; Detalhe = 'Link sem gargalos fisicos.' };
    };

    # Pilar 7: Conectividade Internet
    if (-not $Rede.TesteVelocidadeInternet.Online) {
        $score -= 10; $atencoes++;
        $recomendacoes += "[ATENCAO] Equipamento offline durante a auditoria.";
        $pilares += [PSCustomObject]@{ Componente = 'Conectividade Internet'; Status = 'Atencao'; Detalhe = 'Computador Offline.' };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Conectividade Internet'; Status = 'Normal'; Detalhe = "Online (Pico: $($Rede.TesteVelocidadeInternet.MelhorDownloadMbps) Mbps)." };
    };

    # Pilar 8: Seguranca
    $fwOff = @($Software.Firewall) | Where-Object { $_.Habilitado -eq $false };
    $winUnlicensed = @($Software.LicenciamentoWindows) | Where-Object { $_.EstadoAtivacao -ne 'Licenciado' };
    if (($Software.Antivirus.Count -eq 0) -or ($fwOff.Count -gt 0)) {
        $score -= 10; $criticos++;
        $recomendacoes += "[CRITICO] Ativar perfis do Firewall do Windows e validar protecao Antivirus.";
        $pilares += [PSCustomObject]@{ Componente = 'Seguranca & Protecao'; Status = 'Critico'; Detalhe = 'Firewall desativado ou Antivirus ausente.' };
    } elseif ($winUnlicensed.Count -gt 0) {
        $score -= 4; $atencoes++;
        $recomendacoes += "[ATENCAO] Regularizar ativacao do Windows.";
        $pilares += [PSCustomObject]@{ Componente = 'Seguranca & Protecao'; Status = 'Atencao'; Detalhe = 'Windows nao licenciado.' };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Seguranca & Protecao'; Status = 'Normal'; Detalhe = 'Antivirus, Firewall e Licenca ativos.' };
    };

    # Pilar 9: Estabilidade
    $bsodEvents = @($Software.EventosEFalhas) | Where-Object { $_.IdEvento -in @(41, 1001, 6008) };
    if ($bsodEvents.Count -ge 3) {
        $score -= 8; $atencoes++;
        $recomendacoes += "[ATENCAO] Detectados $($bsodEvents.Count) eventos de desligamento inesperado ou Tela Azul (BSOD) nos ultimos 14 dias.";
        $pilares += [PSCustomObject]@{ Componente = 'Estabilidade do Sistema (Eventos)'; Status = 'Atencao'; Detalhe = "$($bsodEvents.Count) falhas criticas recentes." };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Estabilidade do Sistema (Eventos)'; Status = 'Normal'; Detalhe = 'Sistema estavel.' };
    };

    # Pilar 10: Bateria
    if ($null -ne $Hardware.SaudeBateriaPercentual) {
        if ($Hardware.SaudeBateriaPercentual -lt 50) {
            $score -= 6; $atencoes++;
            $recomendacoes += "[ATENCAO] Bateria com desgaste severo ($($Hardware.SaudeBateriaPercentual)% da capacidade original).";
            $pilares += [PSCustomObject]@{ Componente = 'Saude da Bateria'; Status = 'Atencao'; Detalhe = "Capacidade em $($Hardware.SaudeBateriaPercentual)%." };
        } else {
            $normais++;
            $pilares += [PSCustomObject]@{ Componente = 'Saude da Bateria'; Status = 'Normal'; Detalhe = "Capacidade em $($Hardware.SaudeBateriaPercentual)%." };
        };
    } else {
        $normais++;
        $pilares += [PSCustomObject]@{ Componente = 'Alimentacao / Bateria'; Status = 'Normal'; Detalhe = 'Desktop / Alimentacao AC.' };
    };

    if ($recomendacoes.Count -eq 0) { $recomendacoes += '[OK] Nenhuma acao corretiva urgente necessaria.'; };
    $score = [math]::Max(0, [math]::Min(100, $score));
    $classificacaoGeral = if ($score -ge 85) { 'Excelente / Saudavel'; } elseif ($score -ge 65) { 'Bom / Requer Atencao Pontual'; } else { 'Critico / Intervencao Necessaria'; };

    return [PSCustomObject]@{
        IndiceGeralSaude = $score; ClassificacaoGeral = $classificacaoGeral;
        ProblemasCriticos = $criticos; PontosAtencao = $atencoes; ComponentesNormais = $normais;
        RecomendacoesTecnicas = $recomendacoes; AvaliacaoPorPilar = $pilares
    };
};

# ============================================================
# 7. SEGURANCA DO DIRETORIO E GERACAO DO RELATORIO HTML
# ============================================================

function Set-InventoryDirectorySecurity {
    param([Parameter(Mandatory = $true)][string]$Path);
    if (-not (Test-Path -LiteralPath $Path)) { New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop | Out-Null; };
    try {
        $acl = New-Object -TypeName System.Security.AccessControl.DirectorySecurity;
        $acl.SetAccessRuleProtection($true, $false);
        $inheritance = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit;
        $propagation = [System.Security.AccessControl.PropagationFlags]::None;
        $accessType  = [System.Security.AccessControl.AccessControlType]::Allow;
        $allowedSids = @('S-1-5-18', 'S-1-5-32-544', [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value);
        foreach ($sidValue in ($allowedSids | Select-Object -Unique)) {
            $sid  = New-Object -TypeName System.Security.Principal.SecurityIdentifier -ArgumentList $sidValue;
            $rule = New-Object -TypeName System.Security.AccessControl.FileSystemAccessRule -ArgumentList @($sid, [System.Security.AccessControl.FileSystemRights]::FullControl, $inheritance, $propagation, $accessType);
            $acl.AddAccessRule($rule);
        };
        Set-Acl -LiteralPath $Path -AclObject $acl -ErrorAction Stop;
    } catch {};
    $directory = Get-Item -LiteralPath $Path -Force -ErrorAction Stop;
    $directory.Attributes = $directory.Attributes -bor [System.IO.FileAttributes]::Hidden;
};

function New-InventoryHtml {
    param([Parameter(Mandatory = $true)] $Inventory, [Parameter(Mandatory = $true)] [string]$JsonContent, [Parameter(Mandatory = $true)] [string]$HtmlPath, [Parameter(Mandatory = $true)] [string]$DownloadFileName);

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
    body { font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); margin: 0; padding: 22px; line-height: 1.45; }
    .container { max-width: 1400px; margin: auto; }
    header { background: var(--primary); color: #fff; padding: 22px 26px; border-radius: 12px; margin-bottom: 18px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; }
    header h1 { margin: 0; font-size: 23px; letter-spacing: -0.3px; }
    header .sub { color: #94a3b8; font-size: 13px; margin-top: 4px; }
    .header-actions { display: flex; gap: 10px; align-items: center; }
    .btn { padding: 10px 16px; background: var(--accent); color: #fff; border: none; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; }
    .btn:hover { background: var(--accent-hover); }
    .btn-secondary { background: #334155; }
    .btn-secondary:hover { background: #475569; }

    .health-banner { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 20px; margin-bottom: 18px; box-shadow: 0 2px 6px rgba(0,0,0,.05); }
    .health-top { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 14px; margin-bottom: 16px; }
    .h-stat { padding: 14px 16px; border-radius: 10px; border: 1px solid var(--border); background: #f8fafc; }
    .h-stat.score { background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%); color: #fff; border: none; }
    .h-stat.crit { background: var(--err-bg); border-color: #fca5a5; color: var(--err-text); }
    .h-stat.warn { background: var(--warn-bg); border-color: #fde047; color: var(--warn-text); }
    .h-stat.ok   { background: var(--ok-bg); border-color: #86efac; color: var(--ok-text); }
    .h-stat .lbl { font-size: 11px; text-transform: uppercase; font-weight: 700; letter-spacing: 0.5px; opacity: 0.85; }
    .h-stat .num { font-size: 26px; font-weight: 800; margin-top: 2px; }
    .h-stat .sub { font-size: 12px; margin-top: 2px; opacity: 0.9; }
    .rec-box { background: #f8fafc; border-left: 4px solid var(--accent); padding: 12px 16px; border-radius: 6px; }
    .rec-box h3 { margin: 0 0 8px 0; font-size: 13px; text-transform: uppercase; color: var(--primary); }
    .rec-box ul { margin: 0; padding-left: 18px; font-size: 13px; }
    .rec-box li { margin-bottom: 4px; }

    .tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 18px; border-bottom: 2px solid var(--border); padding-bottom: 10px; }
    .tab-btn { background: var(--surface); border: 1px solid var(--border); color: var(--text); padding: 9px 15px; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; }
    .tab-btn:hover { background: #e2e8f0; }
    .tab-btn.active { background: var(--primary); color: #fff; border-color: var(--primary); }
    .tab-panel { display: none; }
    .tab-panel.active { display: block; }

    .card { background: var(--surface); padding: 20px; border-radius: 10px; border: 1px solid var(--border); margin-bottom: 18px; box-shadow: 0 1px 4px rgba(0,0,0,.04); }
    .card h2 { margin: 0 0 14px 0; font-size: 16px; color: var(--primary); border-bottom: 1px solid var(--border); padding-bottom: 8px; }
    .alert-box { padding: 14px 16px; border-radius: 8px; font-size: 13px; font-weight: 600; margin-bottom: 16px; border-left: 4px solid; }
    .alert-ok { background: var(--ok-bg); color: var(--ok-text); border-color: #16a34a; }
    .alert-warn { background: var(--warn-bg); color: var(--warn-text); border-color: #ca8a04; }
    .alert-err { background: var(--err-bg); color: var(--err-text); border-color: #dc2626; }

    .speed-laudo { background: linear-gradient(135deg, #0b1120 0%, #172554 100%); color: #f8fafc; border-radius: 12px; padding: 20px; margin-bottom: 16px; border: 1px solid #1e3a8a; }
    .speed-laudo-header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; border-bottom: 1px solid rgba(255,255,255,0.12); padding-bottom: 10px; margin-bottom: 16px; gap: 10px; }
    .speed-laudo-title { font-size: 15px; font-weight: 700; text-transform: uppercase; color: #38bdf8; }
    .speed-laudo-meta { font-size: 12px; color: #cbd5e1; }
    .speed-servers-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(290px, 1fr)); gap: 14px; }
    .srv-card { background: rgba(15, 23, 42, 0.85); border: 1px solid rgba(148, 163, 184, 0.25); border-radius: 10px; padding: 14px; }
    .srv-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }
    .srv-name { font-size: 15px; font-weight: 800; color: #fff; }
    .srv-sub { font-size: 11px; color: #94a3b8; margin-bottom: 12px; }
    .srv-metrics { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
    .metric-box { background: rgba(30, 41, 59, 0.9); padding: 8px; border-radius: 8px; text-align: center; }
    .metric-lbl { font-size: 10px; text-transform: uppercase; color: #94a3b8; font-weight: 700; }
    .metric-val { font-size: 18px; font-weight: 800; color: #38bdf8; margin-top: 2px; }
    .metric-val.up { color: #a78bfa; }
    .metric-val.ping { color: #34d399; font-size: 15px; }
    .metric-unit { font-size: 11px; font-weight: 600; color: #cbd5e1; }
    .srv-footer { margin-top: 10px; font-size: 11px; color: #94a3b8; border-top: 1px solid rgba(255,255,255,0.08); padding-top: 6px; display: flex; justify-content: space-between; gap: 8px; }

    .kv-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 10px; }
    .kv-item { background: #f8fafc; padding: 10px 12px; border-radius: 6px; border-left: 3px solid var(--accent); font-size: 13px; }
    .kv-item strong { display: block; font-size: 11px; color: var(--muted); text-transform: uppercase; margin-bottom: 2px; }

    .search-box { width: 100%; max-width: 380px; padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 13px; margin-bottom: 12px; }
    .table-wrap { overflow-x: auto; max-height: 480px; border: 1px solid var(--border); border-radius: 8px; }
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

    pre { white-space: pre-wrap; overflow-wrap: anywhere; font-size: 12px; line-height: 1.5; background: #0f172a; color: #e2e8f0; padding: 16px; border-radius: 8px; max-height: 600px; overflow-y: auto; margin: 0; }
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

    <div id="health-banner-container" class="health-banner"></div>

    <nav class="tabs" id="tab-bar">
        <button class="tab-btn active" data-tab="tab-saude">Resumo &amp; Auditoria</button>
        <button class="tab-btn" data-tab="tab-memoria">Memoria RAM (Modulos &amp; Erros)</button>
        <button class="tab-btn" data-tab="tab-hardware">CPU, GPU, Sensores &amp; Benchmarks</button>
        <button class="tab-btn" data-tab="tab-storage">Armazenamento &amp; S.M.A.R.T.</button>
        <button class="tab-btn" data-tab="tab-rede">Rede, Wi-Fi &amp; Speedtest</button>
        <button class="tab-btn" data-tab="tab-software">Software, Seguranca &amp; Servicos</button>
        <button class="tab-btn" data-tab="tab-eventos">Eventos &amp; Falhas Windows</button>
        <button class="tab-btn" data-tab="tab-json">JSON Bruto</button>
    </nav>

    <section id="tab-saude" class="tab-panel active"></section>
    <section id="tab-memoria" class="tab-panel"></section>
    <section id="tab-hardware" class="tab-panel"></section>
    <section id="tab-storage" class="tab-panel"></section>
    <section id="tab-rede" class="tab-panel"></section>
    <section id="tab-software" class="tab-panel"></section>
    <section id="tab-eventos" class="tab-panel"></section>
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

    var id  = data.Identificacao || {};
    var hw  = data.Hardware || {};
    var sw  = data.Software || {};
    var net = data.Rede || {};
    var loc = data.Localizacao || {};
    var hs  = data.SaudeGeral || {};
    var mem = hw.DiagnosticoMemoria || {};

    // Banner Executivo: Indice de Saude
    var recsHtml = arr(hs.RecomendacoesTecnicas).map(function(r) { return '<li>' + esc(r) + '</li>'; }).join('');
    document.getElementById('health-banner-container').innerHTML =
        '<div class="health-top">' +
            '<div class="h-stat score"><div class="lbl">Indice Geral de Saude</div><div class="num">' + esc(hs.IndiceGeralSaude) + '/100</div><div class="sub">' + esc(hs.ClassificacaoGeral) + '</div></div>' +
            '<div class="h-stat crit"><div class="lbl">Problemas Criticos</div><div class="num">' + esc(hs.ProblemasCriticos) + '</div><div class="sub">Acao imediata recomendada</div></div>' +
            '<div class="h-stat warn"><div class="lbl">Pontos de Atencao</div><div class="num">' + esc(hs.PontosAtencao) + '</div><div class="sub">Monitoramento / Preventiva</div></div>' +
            '<div class="h-stat ok"><div class="lbl">Componentes Normais</div><div class="num">' + esc(hs.ComponentesNormais) + '</div><div class="sub">Operando dentro do esperado</div></div>' +
        '</div>' +
        '<div class="rec-box"><h3>Recomendacoes Tecnicas (Acoes Sugeridas)</h3><ul>' + recsHtml + '</ul></div>';

    // ABA 1: Resumo & Identificacao
    document.getElementById('tab-saude').innerHTML =
        '<div class="card"><h2>Matriz de Diagnostico por Pilar</h2>' + makeTable(hs.AvaliacaoPorPilar, [
            { key: 'Componente', label: 'Pilar Avaliado' },
            { label: 'Status', render: function(r) {
                var cls = r.Status === 'Normal' ? 'badge-ok' : (r.Status === 'Atencao' ? 'badge-warn' : 'badge-err');
                return '<span class="badge ' + cls + '">' + esc(r.Status) + '</span>';
            }},
            { key: 'Detalhe', label: 'Diagnostico Tecnico' }
        ]) + '</div>' +
        '<div class="card"><h2>Identificacao do Equipamento, BIOS &amp; Sistema</h2>' + makeKvGrid(id, {
            NomeComputador: 'Hostname', UsuarioLogado: 'Usuario Logado', Fabricante: 'Fabricante',
            Modelo: 'Modelo', NumeroSerie: 'Numero de Serie', DellServiceTag: 'Dell Service Tag',
            DominioOuGrupo: 'Dominio / Grupo', Windows: 'Sistema Operacional',
            DisplayVersion: 'Release', BuildWindows: 'Build', Arquitetura: 'Arquitetura',
            TempoAtividadeUptime: 'Tempo Ligado (Uptime)', UltimoBoot: 'Ultimo Boot',
            PlacaMaeFabricante: 'Placa-Mae Fabricante', PlacaMaeModelo: 'Placa-Mae Modelo',
            VersaoBIOS: 'Versao BIOS', DataBIOS: 'Data BIOS'
        }) + '</div>' +
        '<div class="card"><h2>Geolocalizacao</h2>' + makeKvGrid(loc, {
            Disponivel: 'Obtida', Metodo: 'Metodo', Cidade: 'Cidade', Regiao: 'Estado', Pais: 'Pais', Latitude: 'Latitude', Longitude: 'Longitude', Observacao: 'Observacao'
        }) + '</div>';

    // ABA 2: Memoria RAM
    var memErrList = arr(mem.ErrosEncontrados);
    var memAlertCls = memErrList.length > 0 ? 'alert-err' : (mem.AlertasFrequenciaXMP > 0 ? 'alert-warn' : 'alert-ok');
    var memAlertMsg = memErrList.length > 0
        ? ('ALERTA CRITICO DE MEMORIA: ' + mem.ResumoErros + ' (' + memErrList.join(' | ') + ')')
        : ('Status Integridade RAM: ' + (mem.ResumoErros || 'Sem erros') + ' | Teste Ativo: ' + (mem.TesteAtivoIntegridade || 'OK'));

    document.getElementById('tab-memoria').innerHTML =
        '<div class="card"><h2>Resumo Geral da Memoria RAM</h2>' +
        '<div class="alert-box ' + memAlertCls + '">' + esc(memAlertMsg) + '</div>' +
        makeKvGrid(mem, {
            QuantidadeModulosInstalados: 'Quantidade de Modulos Instalados',
            SlotsUtilizadosResumo: 'Slots Utilizados / Totais',
            CapacidadeTotalInstaladaGB: 'Capacidade Total Instalada (GB)',
            CapacidadeMaximaPlacaGB: 'Capacidade Maxima Suportada Placa (GB)',
            TotalVisivelWindowsGB: 'Memoria Visivel pelo Windows (GB)',
            LivreGB: 'Memoria Livre Atual (GB)',
            UsoPercentual: 'Utilizacao Atual (%)',
            TesteAtivoIntegridade: 'Teste Ativo de Integridade',
            ResumoErros: 'Erros Encontrados nos Testes'
        }) + '</div>' +
        '<div class="card"><h2>Detalhamento Individual por Modulo Instalado (DDR3 / DDR4 / DDR5)</h2>' +
        makeTable(mem.Modulos, [
            { key: 'SlotUtilizado', label: 'Slot Utilizado' },
            { key: 'CapacidadeIndividualGB', label: 'Capacidade Individual (GB)' },
            { label: 'Tipo (DDR)', render: function(r) { return '<span class="badge badge-neutral">' + esc(r.Tipo) + '</span>'; } },
            { label: 'Frequencia Configurada', render: function(r) { return r.FrequenciaConfiguradaMHz ? esc(r.FrequenciaConfiguradaMHz) + ' MHz' : 'N/D'; } },
            { label: 'Frequencia Nominal', render: function(r) { return r.FrequenciaNominalMHz ? esc(r.FrequenciaNominalMHz) + ' MHz' : 'N/D'; } },
            { key: 'Fabricante', label: 'Fabricante' },
            { key: 'NumeroSerie', label: 'Numero de Serie' },
            { key: 'PartNumber', label: 'Part Number' },
            { label: 'Status Frequencia', render: function(r) {
                var ok = (r.StatusFrequencia || '').indexOf('Abaixo') === -1;
                return '<span class="badge ' + (ok ? 'badge-ok' : 'badge-warn') + '">' + esc(r.StatusFrequencia) + '</span>';
            }}
        ]) + '</div>' +
        '<div class="card"><h2>Historico de Testes de Memoria do Windows (mdsched / WHEA)</h2>' +
        makeTable(mem.HistoricoTestesWindows, [
            { key: 'DataHora', label: 'Data/Hora' },
            { key: 'Fonte', label: 'Ferramenta / Origem' },
            { label: 'Resultado', render: function(r) {
                var ok = r.Status === 'Sem erros';
                return '<span class="badge ' + (ok ? 'badge-ok' : 'badge-err') + '">' + esc(r.Status) + '</span>';
            }},
            { key: 'Detalhes', label: 'Detalhes do Teste' }
        ]) + '</div>';

    // ABA 3: CPU, GPU, Sensores & Benchmarks
    var bench = hw.Benchmarks || {};
    document.getElementById('tab-hardware').innerHTML =
        '<div class="card"><h2>Benchmarks de Desempenho (CPU &amp; Armazenamento)</h2>' + makeKvGrid(bench, {
            CPUScorePontos: 'Pontuacao CPU (Pontos)', CPUTempoSegundos: 'Tempo Calculo CPU (s)',
            DiscoLeituraSeqMBs: 'Leitura Sequencial Disco (MB/s)', DiscoEscritaSeqMBs: 'Escrita Sequencial Disco (MB/s)',
            ClassificacaoDisco: 'Classificacao I/O Armazenamento'
        }) + '</div>' +
        '<div class="card"><h2>Processador (Frequencia &amp; Utilizacao)</h2>' + makeTable(hw.Processadores, [
            { key: 'Modelo', label: 'Processador' }, { key: 'Nucleos', label: 'Nucleos' },
            { key: 'ProcessadoresLogicos', label: 'Threads' }, { key: 'FrequenciaAtualMHz', label: 'Clock Atual (MHz)' },
            { key: 'FrequenciaMaximaMHz', label: 'Clock Max (MHz)' }, { key: 'UtilizacaoPercentual', label: 'Utilizacao (%)' }
        ]) + '</div>' +
        '<div class="card"><h2>Placas de Video &amp; Sensores (NVIDIA, AMD e Intel)</h2>' + makeTable(hw.PlacasVideo, [
            { key: 'Nome', label: 'Placa de Video' }, { key: 'FabricanteChip', label: 'Chipset' },
            { key: 'DriverVersao', label: 'Driver' }, { key: 'Resolucao', label: 'Resolucao' },
            { key: 'MemoriaRelatadaGB', label: 'VRAM (GB)' },
            { label: 'Temperatura GPU', render: function(r) { return r.TemperaturaC !== null ? esc(r.TemperaturaC) + ' &deg;C' : '<span style="color:#94a3b8">N/D</span>'; } },
            { label: 'Uso GPU', render: function(r) { return r.UtilizacaoGPUPct !== null ? esc(r.UtilizacaoGPUPct) + '%' : '<span style="color:#94a3b8">N/D</span>'; } },
            { key: 'FonteSensores', label: 'Telemetria' }
        ]) + '</div>' +
        '<div class="card"><h2>Sensores Termicos, Ventoinhas &amp; Bateria</h2>' +
        makeTable(hw.Ventoinhas, [
            { key: 'Nome', label: 'Ventoinha / Cooler' }, { key: 'Status', label: 'Status' }, { key: 'Velocidade', label: 'Velocidade / Rotacao' }
        ]) + '<br>' +
        makeTable(hw.SensoresTermicos, [
            { key: 'Sensor', label: 'Zona Termica' }, { label: 'Temperatura', render: function(r) { return esc(r.TemperaturaC) + ' &deg;C'; } }, { key: 'Metodo', label: 'Fonte' }
        ]) + '<br>' +
        makeTable(hw.Baterias, [
            { key: 'Nome', label: 'Bateria' }, { key: 'Status', label: 'Status' },
            { key: 'CargaPercentual', label: 'Carga Atual (%)' },
            { label: 'Saude Real (Desgaste)', render: function() { return hw.SaudeBateriaPercentual !== null ? esc(hw.SaudeBateriaPercentual) + '% da capacidade original' : 'N/D'; } }
        ]) + '</div>';

    // ABA 4: Armazenamento & SMART
    document.getElementById('tab-storage').innerHTML =
        '<div class="card"><h2>Diagnostico Unidades SATA &amp; NVMe (S.M.A.R.T.)</h2>' + makeTable(hw.SaudeDiscos, [
            { key: 'Nome', label: 'Unidade' }, { key: 'Protocolo', label: 'Protocolo' },
            { label: 'Diagnostico', render: function(r) {
                var cls = r.Diagnostico === 'Saudavel' ? 'badge-ok' : (r.Diagnostico === 'Atencao' ? 'badge-warn' : 'badge-err');
                return '<span class="badge ' + cls + '">' + esc(r.Diagnostico) + ' (' + esc(r.SaudePercentual) + '%)</span>';
            }},
            { label: 'Desgaste SSD', render: function(r) { return r.DesgasteSSDPercentual !== null ? esc(r.DesgasteSSDPercentual) + '%' : 'N/D'; } },
            { label: 'Temp.', render: function(r) { return r.TemperaturaC !== null ? esc(r.TemperaturaC) + ' &deg;C' : 'N/D'; } },
            { key: 'HorasLigado', label: 'Horas Ligado' },
            { key: 'SetoresRealocados', label: 'Realocados' },
            { key: 'SetoresPendentes', label: 'Pendentes' },
            { label: 'Erros Leitura/Escrita', render: function(r) { return esc((r.ErrosLeituraNaoCorr || 0) + (r.ErrosEscritaNaoCorr || 0)); } },
            { key: 'ParecerTecnico', label: 'Parecer' }
        ]) + '</div>' +
        '<div class="card"><h2>Volumes Logicos</h2>' + makeTable(hw.Volumes, [
            { key: 'Unidade', label: 'Unidade' }, { key: 'Nome', label: 'Rotulo' },
            { key: 'SistemaArquivos', label: 'FS' }, { key: 'CapacidadeGB', label: 'Total (GB)' },
            { key: 'LivreGB', label: 'Livre (GB)' },
            { label: 'Ocupacao', render: function(r) {
                var pct = Number(r.OcupadoPercentual) || 0;
                var cls = pct >= 90 ? 'crit' : (pct >= 80 ? 'warn' : '');
                return pct + '%<div class="bar-bg"><div class="bar-fill ' + cls + '" style="width:' + pct + '%"></div></div>';
            }}
        ]) + '</div>' +
        '<div class="card"><h2>Tabela Completa de Atributos S.M.A.R.T.</h2>' + makeTable(hw.AtributosSMARTGlobais, [
            { key: 'Unidade', label: 'Disco' }, { key: 'IDHex', label: 'ID' },
            { key: 'Atributo', label: 'Atributo SMART' }, { key: 'Atual', label: 'Atual' },
            { key: 'Pior', label: 'Pior' }, { key: 'Bruto', label: 'Valor Bruto' }
        ], true) + '</div>';

    // ABA 5: Rede, Wi-Fi, Proxy, VPN, Rotas e Speedtest Nacional
    var inet = net.TesteVelocidadeInternet || {};
    var wifi = (net.WiFi && net.WiFi.ConexaoAtiva) ? net.WiFi.ConexaoAtiva : {};
    var pvpn = net.ProxyEVPN || {};
    var parecerTxt = net.ParecerGeralRede || '';
    var alertCls = !inet.Online ? 'alert-err' : (parecerTxt.indexOf('GARGALO') > -1 ? 'alert-warn' : 'alert-ok');

    var servers = arr(inet.ServidoresTestados);
    var laudoHtml = '<div class="speed-laudo"><div class="speed-laudo-header">' +
        '<div><div class="speed-laudo-title">Laudo Nacional de Velocidade (nPerf Brasil / Cloudflare BR / RNP)</div>' +
        '<div class="speed-laudo-meta">Provedor (ISP): <strong>' + esc(inet.ProvedorISP) + '</strong> &bull; IP Publico: <strong>' + esc(inet.IPPublico) + '</strong></div></div>' +
        '<div><span class="badge ' + (inet.Online ? 'badge-ok' : 'badge-err') + '">' + esc(inet.StatusTexto) + '</span></div></div>';

    if (!inet.Online) {
        laudoHtml += '<div style="text-align:center;padding:20px;color:#fca5a5;font-weight:700;">COMPUTADOR OFFLINE</div>';
    } else if (servers.length > 0) {
        laudoHtml += '<div class="speed-servers-grid">';
        servers.forEach(function(s) {
            var st = s.Disponivel ? '<span class="badge badge-ok">Aferido</span>' : '<span class="badge badge-err">Falha</span>';
            laudoHtml += '<div class="srv-card"><div class="srv-header"><span class="srv-name">' + esc(s.Plataforma) + '</span>' + st + '</div>' +
                '<div class="srv-sub">' + esc(s.Servidor) + '</div>' +
                '<div class="srv-metrics">' +
                    '<div class="metric-box"><div class="metric-lbl">Download</div><div class="metric-val">' + (s.DownloadMbps !== null ? s.DownloadMbps + ' <span class="metric-unit">Mbps</span>' : 'N/D') + '</div></div>' +
                    '<div class="metric-box"><div class="metric-lbl">Upload</div><div class="metric-val up">' + (s.UploadMbps !== null ? s.UploadMbps + ' <span class="metric-unit">Mbps</span>' : 'N/D') + '</div></div>' +
                    '<div class="metric-box"><div class="metric-lbl">Ping</div><div class="metric-val ping">' + (s.PingMs !== null ? s.PingMs + ' <span class="metric-unit">ms</span>' : 'N/D') + '</div></div>' +
                    '<div class="metric-box"><div class="metric-lbl">Jitter</div><div class="metric-val ping">' + (s.JitterMs !== null ? s.JitterMs + ' <span class="metric-unit">ms</span>' : 'N/D') + '</div></div>' +
                '</div><div class="srv-footer"><span>' + esc(s.DataHoraTeste) + '</span><span>' + esc(s.Observacao) + '</span></div></div>';
        });
        laudoHtml += '</div>';
    }
    laudoHtml += '</div>';

    document.getElementById('tab-rede').innerHTML =
        '<div class="card"><h2>Diagnostico de Conectividade &amp; Velocidade</h2><div class="alert-box ' + alertCls + '">' + esc(parecerTxt) + '</div>' + laudoHtml + '</div>' +
        '<div class="card"><h2>Diagnostico Wi-Fi (Intensidade do Sinal, Canal, Frequencia &amp; Redes Visiveis)</h2>' + makeKvGrid(wifi, {
            Conectado: 'Wi-Fi Conectado', SSID: 'Rede Conectada (SSID)', BSSID: 'BSSID (Ponto de Acesso)',
            IntensidadeSinal: 'Intensidade do Sinal (%)', Canal: 'Canal Wi-Fi', FrequenciaBanda: 'Banda / Frequencia',
            TipoRadio: 'Padrao Radio', TaxaRxMbps: 'Taxa Recepcao (Mbps)', TaxaTxMbps: 'Taxa Transmissao (Mbps)'
        }) + '<br>' + makeTable(net.WiFi ? net.WiFi.RedesVisiveis : [], [
            { key: 'SSID', label: 'Rede Wi-Fi (SSID)' }, { key: 'IntensidadeSinal', label: 'Sinal (%)' },
            { key: 'Canal', label: 'Canal' }, { key: 'Banda', label: 'Frequencia' },
            { key: 'PadraoRadio', label: 'Padrao' }, { key: 'Seguranca', label: 'Seguranca' }
        ]) + '</div>' +
        '<div class="card"><h2>Adaptadores Ethernet &amp; Wi-Fi (IP, Gateway, DNS &amp; Cabo)</h2>' + makeTable(net.Adaptadores, [
            { key: 'NomeInterface', label: 'Interface' }, { key: 'Descricao', label: 'Adaptador' },
            { key: 'Status', label: 'Status' }, { key: 'VelocidadeLink', label: 'Velocidade Link' },
            { key: 'DiagnosticoCabo', label: 'Diagnostico Cabo/Link' },
            { label: 'IP / Gateway / DNS', render: function(r) {
                return 'IP: ' + esc(arr(r.EnderecosIP).join(', ')) + '<br>GW: ' + esc(arr(r.Gateway).join(', ')) + '<br>DNS: ' + esc(arr(r.DNS).join(', '));
            }}
        ]) + '</div>' +
        '<div class="card"><h2>Configuracoes de Proxy, VPN &amp; Tabela de Rotas IPv4</h2>' + makeKvGrid(pvpn, {
            ProxyHabilitado: 'Proxy Ativo', ServidorProxy: 'Servidor Proxy', ScriptPAC: 'Script AutoConfig (PAC)'
        }) + '<br>' + makeTable(pvpn.AdaptadoresVPN, [
            { key: 'Descricao', label: 'Adaptador / Perfil VPN' }, { key: 'Ativo', label: 'Ativo' }, { key: 'IP', label: 'IP / Status' }
        ]) + '<br>' + makeTable(net.RotasIPv4, [
            { key: 'Interface', label: 'Interface' }, { key: 'Destino', label: 'Destino' },
            { key: 'ProximoSalto', label: 'Gateway / Next Hop' }, { key: 'Metrica', label: 'Metrica' }
        ], true) + '</div>' +
        '<div class="card"><h2>Portas Abertas (Listen) &amp; Conexoes TCP Ativas</h2>' + makeTable(net.PortasTCPEmEscuta, [
            { key: 'EnderecoLocal', label: 'Endereco' }, { key: 'Porta', label: 'Porta' }, { key: 'PID', label: 'PID' }, { key: 'Processo', label: 'Processo' }
        ], true) + '<br>' + makeTable(net.ConexoesTCPEstabelecidas, [
            { key: 'Local', label: 'Origem Local' }, { key: 'Remoto', label: 'Destino Remoto' }, { key: 'PID', label: 'PID' }, { key: 'Processo', label: 'Processo' }
        ], true) + '</div>';

    // ABA 6: Software, Seguranca, Servicos & Inicializacao
    document.getElementById('tab-software').innerHTML =
        '<div class="card"><h2>Seguranca (Antivirus, Firewall, UAC, BitLocker &amp; Licenca)</h2>' +
        makeKvGrid(sw.SegurancaAdicional, { UACHabilitado: 'Controle de Conta (UAC)', BitLockerUnidadeC: 'BitLocker (Unidade C:)' }) + '<br>' +
        makeTable(sw.Antivirus, [{ key: 'Nome', label: 'Antivirus' }, { key: 'Caminho', label: 'Executavel' }]) + '<br>' +
        makeTable(sw.Firewall, [{ key: 'Perfil', label: 'Perfil' }, { key: 'Habilitado', label: 'Ativo' }, { key: 'AcaoEntrada', label: 'Entrada' }]) + '<br>' +
        makeTable(sw.LicenciamentoWindows, [{ key: 'Produto', label: 'Windows' }, { key: 'EstadoAtivacao', label: 'Licenciamento' }]) + '</div>' +
        '<div class="card"><h2>Inicializacao do Windows (Startup)</h2>' + makeTable(sw.InicializacaoWindows, [
            { key: 'Nome', label: 'Item' }, { key: 'Comando', label: 'Comando' }, { key: 'Localizacao', label: 'Local' }
        ]) + '</div>' +
        '<div class="card"><h2>Servicos do Windows (' + arr(sw.Servicos).length + ')</h2>' + makeTable(sw.Servicos, [
            { key: 'Nome', label: 'Servico' }, { key: 'Exibicao', label: 'Nome Exibicao' }, { key: 'Estado', label: 'Estado' }, { key: 'Inicializacao', label: 'Tipo' }
        ], true) + '</div>' +
        '<div class="card"><h2>Programas Instalados (' + arr(sw.ProgramasInstalados).length + ') &amp; Atualizacoes</h2>' + makeTable(sw.ProgramasInstalados, [
            { key: 'Nome', label: 'Programa' }, { key: 'Versao', label: 'Versao' }, { key: 'Fabricante', label: 'Fabricante' }, { key: 'DataInstalacao', label: 'Data' }
        ], true) + '<br>' + makeTable(sw.AtualizacoesInstaladas, [
            { key: 'KB', label: 'KB' }, { key: 'Descricao', label: 'Tipo' }, { key: 'DataInstalacao', label: 'Data' }
        ], true) + '</div>';

    // ABA 7: Eventos & Falhas Windows
    document.getElementById('tab-eventos').innerHTML =
        '<div class="card"><h2>Analise de Eventos, Falhas, BSODs &amp; Travamentos (Ultimos 14 dias)</h2>' + makeTable(sw.EventosEFalhas, [
            { key: 'DataHora', label: 'Data/Hora' }, { key: 'Log', label: 'Log' },
            { label: 'Nivel', render: function(r) {
                var cls = r.Nivel === 'Critico' ? 'badge-err' : 'badge-warn';
                return '<span class="badge ' + cls + '">' + esc(r.Nivel) + '</span>';
            }},
            { key: 'IdEvento', label: 'ID' }, { key: 'Categoria', label: 'Diagnostico' }, { key: 'Resumo', label: 'Detalhes' }
        ], true) + '</div>';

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
        rows.forEach(function(tr) { tr.style.display = tr.textContent.toLowerCase().indexOf(term) > -1 ? '' : 'none'; });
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
    Write-Host '           SEATTLE INVENTORY V2.2.2' -ForegroundColor Cyan;
    Write-Host '                 LR TECNOLOGIA' -ForegroundColor Cyan;
    Write-Host '================================================' -ForegroundColor Cyan;
    Write-Host '';

    $start = Get-Date;

    Write-Host '[1/8] Preparando armazenamento protegido...' -ForegroundColor Green;
    Set-InventoryDirectorySecurity -Path $OutputDirectory;

    Write-Host '[2/8] Identificacao do computador e sistema...' -ForegroundColor Green;
    $computer = Get-ComputerInventory;

    Write-Host '[3/8] Hardware, Memoria RAM, sensores, SMART e Benchmarks...' -ForegroundColor Green;
    $hardware = Get-HardwareInventory -SkipStorageBenchmark:$DisableStorageBenchmark;

    Write-Host '[4/8] Software, servicos, seguranca e eventos Windows...' -ForegroundColor Green;
    $software = Get-SoftwareInventory;

    Write-Host '[5/8] Rede, Wi-Fi, rotas, proxy, VPN e Speedtest Nacional...' -ForegroundColor Green;
    $network = Get-NetworkInventory -SkipSpeedTest:$DisableInternetSpeedTest;

    Write-Host '[6/8] Geolocalizacao...' -ForegroundColor Green;
    $location = Get-ComputerLocation -SkipExternalIpLookup:$DisableExternalIpGeo -IsOnline:$network.TesteVelocidadeInternet.Online;

    Write-Host '[7/8] Calculando Indice Geral de Saude (0-100) e Recomendacoes...' -ForegroundColor Green;
    $healthScore = Get-SystemHealthScore -Identificacao $computer -Hardware $hardware -Software $software -Rede $network;

    Write-Host '[8/8] Gerando relatorios JSON e HTML...' -ForegroundColor Green;
    $finish = Get-Date;

    $inventory = [PSCustomObject]@{
        Produto       = 'Seattle Inventory';
        Versao        = '2.2.2';
        Desenvolvedor = 'LR Tecnologia';
        DataColeta    = $finish.ToString('yyyy-MM-dd HH:mm:ss');
        InicioColeta  = $start.ToString('yyyy-MM-dd HH:mm:ss');
        FimColeta     = $finish.ToString('yyyy-MM-dd HH:mm:ss');
        DuracaoSeg    = [math]::Round(($finish - $start).TotalSeconds, 2);
        Modo          = 'Somente leitura';
        SaudeGeral    = $healthScore;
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
    Write-Host "Auditoria concluida em $($inventory.DuracaoSeg)s! Indice de Saude: $($healthScore.IndiceGeralSaude)/100" -ForegroundColor Green;
    Write-Host "JSON: $jsonPath" -ForegroundColor White;
    Write-Host "HTML: $htmlPath" -ForegroundColor White;

    try { Start-Process -FilePath $htmlPath -ErrorAction Stop; } catch {};
}
catch {
    Write-Host '';
    Write-Host '================ ERRO DURANTE O INVENTARIO ================' -ForegroundColor Red;
    Write-Host $_.Exception.Message -ForegroundColor Red;
    exit 1;
};
