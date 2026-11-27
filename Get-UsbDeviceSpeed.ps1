<#
.SYNOPSIS
    Reports the negotiated speed and characteristics of connected USB devices
    by querying the USB hub driver directly (SetupAPI + DeviceIoControl via P/Invoke).

.DESCRIPTION
    Enumerates every USB hub (GUID_DEVINTERFACE_USB_HUB), opens it, and for each port issues:
      IOCTL_USB_GET_HUB_INFORMATION_EX              - hub type / port count
      IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX  - device descriptor, speed, status, pipes
      IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX_V2 - SuperSpeed / SuperSpeedPlus capability & operating flags
      IOCTL_USB_GET_PORT_CONNECTOR_PROPERTIES       - Type-C / user-connectable port
      IOCTL_USB_GET_DESCRIPTOR_FROM_NODE_CONNECTION - string + configuration descriptors
      IOCTL_USB_GET_NODE_CONNECTION_DRIVERKEY_NAME  - maps the port to its Device Manager name

    Flags devices that are running slower than they are capable of (e.g. a USB 3 drive in a USB 2 port/cable).

.PARAMETER Watch
    Wait for devices to be plugged in and report each new one as it arrives (Ctrl+C to stop).

.PARAMETER IncludeHubs
    Include hub devices in the output.

.PARAMETER IncludeEmptyPorts
    Also list empty ports (useful to see which ports support USB 3 / Type-C).

.PARAMETER Interface
    Only show devices exposing one of these interface classes, e.g. MassStorage, HID, Video, Audio.
    Spaces are optional and wildcards are allowed ('Mass*', '*UAS*'). Tab-completes.
    Specifying Hub automatically includes hubs.

.EXAMPLE
    .\Get-UsbDeviceSpeed.ps1
.EXAMPLE
    .\Get-UsbDeviceSpeed.ps1 -Watch
.EXAMPLE
    .\Get-UsbDeviceSpeed.ps1 -Interface MassStorage
.EXAMPLE
    .\Get-UsbDeviceSpeed.ps1 -Interface MassStorage, Video -Watch
.EXAMPLE
    .\Get-UsbDeviceSpeed.ps1 | Where-Object Note | Format-List *

.NOTES
    Modification History:
    
    2026/11/27  @guyrleech  Initial version with assistance from AI
#>
[CmdletBinding()]
param(
    [ArgumentCompleter({
        param($cmd, $param, $word)
        'MassStorage', 'HID', 'Audio', 'Video', 'Image', 'Printer', 'CDC', 'CDC-Data', 'Hub', 'SmartCard',
        'Billboard', 'Type-CBridge', 'WirelessController', 'Miscellaneous', 'VendorSpecific', 'ApplicationSpecific',
        'Diagnostic', 'Audio/Video', 'PersonalHealthcare', 'ContentSecurity', 'Physical' |
            Where-Object { $_ -like "$word*" }
    })]
    [string[]]$Interface,
    [switch]$Watch,
    [switch]$IncludeHubs,
    [switch]$IncludeEmptyPorts,
    [double]$IntervalSeconds = 1.5
)

if (-not ('UsbSpeedProbe' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

public class UsbPortInfo {
    public string Location { get; set; }
    public string Product { get; set; }
    public string Manufacturer { get; set; }
    public string SerialNumber { get; set; }
    public string DeviceName { get; set; }
    public string Speed { get; set; }
    public string DeviceCapability { get; set; }
    public string PortCapability { get; set; }
    public string Note { get; set; }
    public string UsbVersion { get; set; }
    public string VidPid { get; set; }
    public string DeviceRevision { get; set; }
    public string Interfaces { get; set; }
    public int MaxPower_mA { get; set; }
    public bool SelfPowered { get; set; }
    public bool RemoteWakeup { get; set; }
    public bool IsHub { get; set; }
    public bool PortIsTypeC { get; set; }
    public bool PortUserConnectable { get; set; }
    public int DeviceAddress { get; set; }
    public int OpenPipes { get; set; }
    public string ConnectionStatus { get; set; }
    public string HubName { get; set; }
    public string HubType { get; set; }
    public int Port { get; set; }
    public string DriverKey { get; set; }
    public string HubDevicePath { get; set; }
}

public static class UsbSpeedProbe {
    const int DIGCF_PRESENT = 0x2, DIGCF_ALLCLASSES = 0x4, DIGCF_DEVICEINTERFACE = 0x10;
    const uint GENERIC_WRITE = 0x40000000;
    const int FILE_SHARE_WRITE = 2, OPEN_EXISTING = 3;
    const int SPDRP_DEVICEDESC = 0, SPDRP_DRIVER = 9, SPDRP_FRIENDLYNAME = 12, SPDRP_LOCATION_INFORMATION = 13;

    // CTL_CODE(FILE_DEVICE_USB=0x22, fn, METHOD_BUFFERED, FILE_ANY_ACCESS)
    const int IOCTL_USB_GET_NODE_INFORMATION                 = 0x220408; // 258
    const int IOCTL_USB_GET_DESCRIPTOR_FROM_NODE_CONNECTION  = 0x220410; // 260
    const int IOCTL_USB_GET_NODE_CONNECTION_DRIVERKEY_NAME   = 0x220420; // 264
    const int IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX   = 0x220448; // 274
    const int IOCTL_USB_GET_HUB_INFORMATION_EX               = 0x220454; // 277
    const int IOCTL_USB_GET_PORT_CONNECTOR_PROPERTIES        = 0x220458; // 278
    const int IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX_V2 = 0x22045C; // 279

    static Guid GUID_DEVINTERFACE_USB_HUB = new Guid("f18a0e88-c30c-11d0-8815-00a0c906bed8");

    [StructLayout(LayoutKind.Sequential)]
    struct SP_DEVICE_INTERFACE_DATA { public int cbSize; public Guid InterfaceClassGuid; public int Flags; public IntPtr Reserved; }
    [StructLayout(LayoutKind.Sequential)]
    struct SP_DEVINFO_DATA { public int cbSize; public Guid ClassGuid; public int DevInst; public IntPtr Reserved; }

    [DllImport("setupapi.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "SetupDiGetClassDevsW")]
    static extern IntPtr SetupDiGetClassDevs(ref Guid classGuid, IntPtr enumerator, IntPtr hwnd, int flags);
    [DllImport("setupapi.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "SetupDiGetClassDevsW")]
    static extern IntPtr SetupDiGetClassDevsAll(IntPtr classGuid, string enumerator, IntPtr hwnd, int flags);
    [DllImport("setupapi.dll", SetLastError = true)]
    static extern bool SetupDiEnumDeviceInterfaces(IntPtr set, IntPtr devInfo, ref Guid g, int index, ref SP_DEVICE_INTERFACE_DATA data);
    [DllImport("setupapi.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "SetupDiGetDeviceInterfaceDetailW")]
    static extern bool SetupDiGetDeviceInterfaceDetail(IntPtr set, ref SP_DEVICE_INTERFACE_DATA data, IntPtr detail, int size, out int required, ref SP_DEVINFO_DATA devInfo);
    [DllImport("setupapi.dll", SetLastError = true)]
    static extern bool SetupDiEnumDeviceInfo(IntPtr set, int index, ref SP_DEVINFO_DATA devInfo);
    [DllImport("setupapi.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "SetupDiGetDeviceRegistryPropertyW")]
    static extern bool SetupDiGetDeviceRegistryProperty(IntPtr set, ref SP_DEVINFO_DATA devInfo, int prop, out int regType, byte[] buf, int size, out int required);
    [DllImport("setupapi.dll", SetLastError = true)]
    static extern bool SetupDiDestroyDeviceInfoList(IntPtr set);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFile(string name, uint access, int share, IntPtr sa, int disposition, int flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool DeviceIoControl(SafeFileHandle h, int code, byte[] inBuf, int inSize, byte[] outBuf, int outSize, out int returned, IntPtr overlapped);

    static bool Ioctl(SafeFileHandle h, int code, byte[] buf, int inSize, out int returned) {
        return DeviceIoControl(h, code, buf, inSize, buf, buf.Length, out returned, IntPtr.Zero);
    }

    static string GetRegString(IntPtr set, ref SP_DEVINFO_DATA d, int prop) {
        byte[] buf = new byte[2048]; int type, req;
        if (!SetupDiGetDeviceRegistryProperty(set, ref d, prop, out type, buf, buf.Length, out req)) return null;
        return Encoding.Unicode.GetString(buf, 0, req).TrimEnd('\0');
    }

    static Dictionary<string, string> BuildDriverKeyMap() {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        IntPtr set = SetupDiGetClassDevsAll(IntPtr.Zero, null, IntPtr.Zero, DIGCF_ALLCLASSES | DIGCF_PRESENT);
        if (set == new IntPtr(-1)) return map;
        try {
            for (int i = 0; ; i++) {
                var d = new SP_DEVINFO_DATA(); d.cbSize = Marshal.SizeOf(d);
                if (!SetupDiEnumDeviceInfo(set, i, ref d)) break;
                string key = GetRegString(set, ref d, SPDRP_DRIVER);
                if (string.IsNullOrEmpty(key)) continue;
                string name = GetRegString(set, ref d, SPDRP_FRIENDLYNAME) ?? GetRegString(set, ref d, SPDRP_DEVICEDESC);
                map[key] = name;
            }
        } finally { SetupDiDestroyDeviceInfoList(set); }
        return map;
    }

    public static List<UsbPortInfo> Enumerate(bool includeEmpty) {
        var results = new List<UsbPortInfo>();
        var map = BuildDriverKeyMap();
        Guid g = GUID_DEVINTERFACE_USB_HUB;
        IntPtr set = SetupDiGetClassDevs(ref g, IntPtr.Zero, IntPtr.Zero, DIGCF_PRESENT | DIGCF_DEVICEINTERFACE);
        if (set == new IntPtr(-1)) throw new System.ComponentModel.Win32Exception();
        try {
            for (int i = 0; ; i++) {
                var ifd = new SP_DEVICE_INTERFACE_DATA(); ifd.cbSize = Marshal.SizeOf(ifd);
                if (!SetupDiEnumDeviceInterfaces(set, IntPtr.Zero, ref g, i, ref ifd)) break;
                var did = new SP_DEVINFO_DATA(); did.cbSize = Marshal.SizeOf(did);
                int req;
                SetupDiGetDeviceInterfaceDetail(set, ref ifd, IntPtr.Zero, 0, out req, ref did);
                if (req <= 0) continue;
                IntPtr detail = Marshal.AllocHGlobal(req);
                string path = null;
                try {
                    Marshal.WriteInt32(detail, IntPtr.Size == 8 ? 8 : 6);
                    if (SetupDiGetDeviceInterfaceDetail(set, ref ifd, detail, req, out req, ref did))
                        path = Marshal.PtrToStringUni(IntPtr.Add(detail, 4));
                } finally { Marshal.FreeHGlobal(detail); }
                if (path == null) continue;
                string hubName = GetRegString(set, ref did, SPDRP_FRIENDLYNAME) ?? GetRegString(set, ref did, SPDRP_DEVICEDESC);
                string hubLoc = GetRegString(set, ref did, SPDRP_LOCATION_INFORMATION);
                if (!string.IsNullOrEmpty(hubLoc)) hubName = hubName + " [" + hubLoc + "]";
                ProbeHub(path, hubName, map, results, includeEmpty);
            }
        } finally { SetupDiDestroyDeviceInfoList(set); }
        return results;
    }

    static void ProbeHub(string path, string hubName, Dictionary<string, string> map, List<UsbPortInfo> results, bool includeEmpty) {
        using (SafeFileHandle h = CreateFile(path, GENERIC_WRITE, FILE_SHARE_WRITE, IntPtr.Zero, OPEN_EXISTING, 0, IntPtr.Zero)) {
            if (h.IsInvalid) return;
            int ret, ports = 0;
            string hubType = "Unknown";
            byte[] hx = new byte[256];
            if (Ioctl(h, IOCTL_USB_GET_HUB_INFORMATION_EX, hx, hx.Length, out ret) && ret >= 6) {
                int t = BitConverter.ToInt32(hx, 0);
                hubType = t == 1 ? "Root hub" : t == 2 ? "USB 2.0 hub" : t == 3 ? "USB 3.x hub" : "Unknown";
                ports = BitConverter.ToUInt16(hx, 4);
            }
            if (ports == 0) {
                byte[] ni = new byte[76];
                if (Ioctl(h, IOCTL_USB_GET_NODE_INFORMATION, ni, ni.Length, out ret)) ports = ni[6];
            }
            for (int p = 1; p <= ports; p++) {
                UsbPortInfo info = ProbePort(h, p, map, includeEmpty);
                if (info == null) continue;
                info.HubName = hubName; info.HubType = hubType; info.HubDevicePath = path; info.Port = p;
                info.Location = "Port " + p + " on " + hubName;
                results.Add(info);
            }
        }
    }

    static readonly string[] StatusNames = {
        "NoDeviceConnected", "DeviceConnected", "DeviceFailedEnumeration", "DeviceGeneralFailure",
        "DeviceCausedOvercurrent", "DeviceNotEnoughPower", "DeviceNotEnoughBandwidth",
        "DeviceHubNestedTooDeeply", "DeviceInLegacyHub", "DeviceEnumerating", "DeviceReset" };

    static UsbPortInfo ProbePort(SafeFileHandle h, int port, Dictionary<string, string> map, bool includeEmpty) {
        int ret;
        // USB_NODE_CONNECTION_INFORMATION_EX (pack 1): 35-byte header + USB_PIPE_INFO[] (11 bytes each)
        byte[] ci = new byte[35 + 32 * 11];
        BitConverter.GetBytes(port).CopyTo(ci, 0);
        if (!Ioctl(h, IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX, ci, ci.Length, out ret)) return null;
        int status = BitConverter.ToInt32(ci, 31);
        if (status == 0 && !includeEmpty) return null;

        var info = new UsbPortInfo();
        info.ConnectionStatus = status < StatusNames.Length ? StatusNames[status] : status.ToString();

        // Port connector properties (Type-C, user-visible)
        byte[] pc = new byte[256];
        BitConverter.GetBytes(port).CopyTo(pc, 0);
        if (Ioctl(h, IOCTL_USB_GET_PORT_CONNECTOR_PROPERTIES, pc, pc.Length, out ret) && ret >= 12) {
            int props = BitConverter.ToInt32(pc, 8);
            info.PortUserConnectable = (props & 1) != 0;
            info.PortIsTypeC = (props & 8) != 0;
        }

        // V2: protocols supported by the port + SuperSpeed flags for the device
        bool opSS = false, opSSP = false, capSS = false, capSSP = false;
        byte[] v2 = new byte[16];
        BitConverter.GetBytes(port).CopyTo(v2, 0);
        BitConverter.GetBytes(16).CopyTo(v2, 4);
        BitConverter.GetBytes(7).CopyTo(v2, 8);   // Usb110 | Usb200 | Usb300
        string portCap = null;
        if (Ioctl(h, IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX_V2, v2, v2.Length, out ret)) {
            int proto = BitConverter.ToInt32(v2, 8);
            int flags = BitConverter.ToInt32(v2, 12);
            opSS = (flags & 1) != 0; capSS = (flags & 2) != 0;
            opSSP = (flags & 4) != 0; capSSP = (flags & 8) != 0;
            var parts = new List<string>();
            if ((proto & 4) != 0) parts.Add("USB 3.x");
            if ((proto & 2) != 0) parts.Add("USB 2.0");
            if ((proto & 1) != 0) parts.Add("USB 1.1");
            portCap = string.Join(" / ", parts.ToArray());
        }
        if (info.PortIsTypeC) portCap = (portCap ?? "") + " (Type-C)";
        info.PortCapability = portCap;

        if (status != 1) return info;

        // USB_DEVICE_DESCRIPTOR at offset 4
        ushort bcdUSB = BitConverter.ToUInt16(ci, 6);
        byte devClass = ci[8];
        ushort vid = BitConverter.ToUInt16(ci, 12), pid = BitConverter.ToUInt16(ci, 14), bcdDev = BitConverter.ToUInt16(ci, 16);
        byte iMfr = ci[18], iProd = ci[19], iSerial = ci[20];
        byte speed = ci[23];
        info.IsHub = ci[24] != 0;
        info.DeviceAddress = BitConverter.ToUInt16(ci, 25);
        info.OpenPipes = BitConverter.ToInt32(ci, 27);
        info.UsbVersion = Bcd(bcdUSB);
        info.VidPid = vid.ToString("X4") + ":" + pid.ToString("X4");
        info.DeviceRevision = (bcdDev >> 8).ToString("X") + "." + (bcdDev & 0xFF).ToString("X2");

        if (opSSP)       info.Speed = "SuperSpeed+ (USB 3.2 Gen 2, 10 Gbps or more)";
        else if (opSS || speed == 3) { info.Speed = "SuperSpeed (USB 3.2 Gen 1, 5 Gbps)"; opSS = true; }
        else if (speed == 2) info.Speed = "High Speed (USB 2.0, 480 Mbps)";
        else if (speed == 1) info.Speed = "Full Speed (USB 1.1, 12 Mbps)";
        else if (speed == 0) info.Speed = "Low Speed (USB 1.0, 1.5 Mbps)";
        else info.Speed = "Unknown (" + speed + ")";

        if (capSSP) info.DeviceCapability = "SuperSpeed+ (10 Gbps+)";
        else if (capSS || bcdUSB >= 0x0300) { info.DeviceCapability = "SuperSpeed (5 Gbps)"; capSS = true; }
        else if (bcdUSB >= 0x0200) info.DeviceCapability = "High Speed (480 Mbps) or lower";
        else info.DeviceCapability = "Full/Low Speed";

        if (capSS && !opSS)
            info.Note = "SuperSpeed-capable device is running at USB 2.0 speed - check the port, cable or hub.";
        else if (capSSP && !opSSP)
            info.Note = "SuperSpeed+-capable device is limited to 5 Gbps - port, cable or hub is the bottleneck.";

        // Driver key -> Device Manager name
        byte[] dk = new byte[1024];
        BitConverter.GetBytes(port).CopyTo(dk, 0);
        if (Ioctl(h, IOCTL_USB_GET_NODE_CONNECTION_DRIVERKEY_NAME, dk, dk.Length, out ret) && ret > 8) {
            string key = Encoding.Unicode.GetString(dk, 8, ret - 8).TrimEnd('\0');
            info.DriverKey = key;
            string name;
            if (map.TryGetValue(key, out name)) info.DeviceName = name;
        }

        // String descriptors
        ushort lang = 0x0409;
        byte[] langs = GetDescriptor(h, port, 3, 0, 0, 255);
        if (langs != null && langs.Length >= 4) lang = BitConverter.ToUInt16(langs, 2);
        info.Manufacturer = GetString(h, port, iMfr, lang);
        info.Product = GetString(h, port, iProd, lang) ?? info.DeviceName;
        info.SerialNumber = GetString(h, port, iSerial, lang);

        // Configuration descriptor: power + interfaces
        byte[] cfg = GetDescriptor(h, port, 2, 0, 0, 9);
        if (cfg != null && cfg.Length >= 9) {
            int total = BitConverter.ToUInt16(cfg, 2);
            byte[] full = GetDescriptor(h, port, 2, 0, 0, Math.Min(total, 4096));
            if (full != null && full.Length >= 9) cfg = full;
            info.SelfPowered = (cfg[7] & 0x40) != 0;
            info.RemoteWakeup = (cfg[7] & 0x20) != 0;
            info.MaxPower_mA = cfg[8] * (opSS ? 8 : 2);
            var classes = new List<string>();
            int off = 0;
            while (off + 2 <= cfg.Length && cfg[off] > 0) {
                if (cfg[off + 1] == 4 && off + 8 <= cfg.Length) {
                    string c = ClassName(cfg[off + 5], cfg[off + 7]);
                    if (!classes.Contains(c)) classes.Add(c);
                }
                off += cfg[off];
            }
            info.Interfaces = string.Join(", ", classes.ToArray());
        }
        if (string.IsNullOrEmpty(info.Interfaces) && devClass != 0) info.Interfaces = ClassName(devClass, 0);
        return info;
    }

    static byte[] GetDescriptor(SafeFileHandle h, int port, int type, int index, int lang, int length) {
        // USB_DESCRIPTOR_REQUEST: ConnectionIndex(4) + SetupPacket(8) + Data[]
        byte[] buf = new byte[12 + length];
        BitConverter.GetBytes(port).CopyTo(buf, 0);
        buf[4] = 0x80;               // bmRequest: device-to-host, standard, device
        buf[5] = 6;                  // GET_DESCRIPTOR
        BitConverter.GetBytes((ushort)((type << 8) | index)).CopyTo(buf, 6);
        BitConverter.GetBytes((ushort)lang).CopyTo(buf, 8);
        BitConverter.GetBytes((ushort)length).CopyTo(buf, 10);
        int ret;
        if (!Ioctl(h, IOCTL_USB_GET_DESCRIPTOR_FROM_NODE_CONNECTION, buf, buf.Length, out ret) || ret <= 12) return null;
        byte[] d = new byte[ret - 12];
        Array.Copy(buf, 12, d, 0, d.Length);
        return d;
    }

    static string GetString(SafeFileHandle h, int port, byte index, ushort lang) {
        if (index == 0) return null;
        byte[] d = GetDescriptor(h, port, 3, index, lang, 255);
        if (d == null || d.Length < 2 || d[1] != 3) return null;
        int len = Math.Min(d[0], d.Length);
        if (len <= 2) return null;
        return Encoding.Unicode.GetString(d, 2, len - 2).Trim('\0', ' ');
    }

    static string Bcd(ushort v) {
        string s = (v >> 8).ToString("X") + "." + ((v >> 4) & 0xF).ToString("X");
        if ((v & 0xF) != 0) s += "." + (v & 0xF).ToString("X");
        return s;
    }

    static string ClassName(byte cls, byte protocol) {
        switch (cls) {
            case 0x01: return "Audio";
            case 0x02: return "CDC (Comms)";
            case 0x03: return "HID";
            case 0x05: return "Physical";
            case 0x06: return "Image";
            case 0x07: return "Printer";
            case 0x08: return protocol == 0x62 ? "Mass Storage (UAS)" : protocol == 0x50 ? "Mass Storage (BOT)" : "Mass Storage";
            case 0x09: return "Hub";
            case 0x0A: return "CDC-Data";
            case 0x0B: return "Smart Card";
            case 0x0D: return "Content Security";
            case 0x0E: return "Video";
            case 0x0F: return "Personal Healthcare";
            case 0x10: return "Audio/Video";
            case 0x11: return "Billboard";
            case 0x12: return "Type-C Bridge";
            case 0xDC: return "Diagnostic";
            case 0xE0: return "Wireless Controller";
            case 0xEF: return "Miscellaneous";
            case 0xFE: return "Application Specific";
            case 0xFF: return "Vendor Specific";
            default:   return "Class 0x" + cls.ToString("X2");
        }
    }
}
'@
}

Update-TypeData -TypeName UsbPortInfo -DefaultDisplayPropertySet `
    Product, Manufacturer, VidPid, Speed, DeviceCapability, PortCapability, UsbVersion, Interfaces, MaxPower_mA, Location, Note `
    -Force

# Normalise interface patterns: drop spaces so 'MassStorage' matches 'Mass Storage (UAS)'
$interfacePatterns = @($Interface | Where-Object { $_ } | ForEach-Object {
    $p = $_ -replace '\s', ''
    if ($p -notmatch '[\*\?]') { $p = "$p*" }
    $p
})
$showHubs = $IncludeHubs -or ($interfacePatterns | Where-Object { 'Hub' -like $_ })

function Test-UsbInterface($d) {
    if (-not $interfacePatterns) { return $true }
    if (-not $d.Interfaces) { return $false }
    foreach ($entry in ($d.Interfaces -split ',\s*')) {
        $e = $entry -replace '\s', ''
        foreach ($p in $interfacePatterns) { if ($e -like $p) { return $true } }
    }
    return $false
}

function Get-UsbPorts {
    [UsbSpeedProbe]::Enumerate([bool]$IncludeEmptyPorts) |
        Where-Object { ($showHubs -or -not $_.IsHub) -and (Test-UsbInterface $_) }
}

function Get-UsbKey($d) { "$($d.HubDevicePath)|$($d.Port)|$($d.VidPid)|$($d.SerialNumber)" }

if (-not $Watch) {
    Get-UsbPorts
    return
}

$known = @{}
Get-UsbPorts | Where-Object ConnectionStatus -eq 'DeviceConnected' | ForEach-Object { $known[(Get-UsbKey $_)] = $_ }
Write-Host "Watching for USB devices ($($known.Count) already connected). Plug one in; Ctrl+C to stop." -ForegroundColor Cyan

while ($true) {
    Start-Sleep -Milliseconds ([int]($IntervalSeconds * 1000))
    $current = @{}
    Get-UsbPorts | Where-Object ConnectionStatus -ne 'NoDeviceConnected' | ForEach-Object { $current[(Get-UsbKey $_)] = $_ }

    foreach ($k in @($current.Keys)) {
        $d = $current[$k]
        if ($known.ContainsKey($k)) { continue }
        if ($d.ConnectionStatus -eq 'DeviceEnumerating') { continue }   # wait until it settles
        if ($d.ConnectionStatus -ne 'DeviceConnected') {
            Write-Host "[$(Get-Date -f HH:mm:ss)] Problem on $($d.Location): $($d.ConnectionStatus)" -ForegroundColor Red
        } else {
            Write-Host "[$(Get-Date -f HH:mm:ss)] Connected:" -ForegroundColor Green
            if ($d.Note) { Write-Host "  WARNING: $($d.Note)" -ForegroundColor Yellow }
        }
        $d | Format-List * | Out-Host
        $known[$k] = $d
    }
    foreach ($k in @($known.Keys)) {
        if (-not $current.ContainsKey($k)) {
            $d = $known[$k]
            Write-Host "[$(Get-Date -f HH:mm:ss)] Removed: $($d.Product) ($($d.VidPid))" -ForegroundColor DarkGray
            $known.Remove($k)
        }
    }
}
