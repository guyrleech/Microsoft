<#
.SYNOPSIS
	Reports the negotiated speed and characteristics of connected USB, USB4, Thunderbolt 3/4/5,
	and PCIe-tunneled devices on Windows 11 (SetupAPI + DeviceIoControl via P/Invoke).

.DESCRIPTION
	Enumerates three layers of high-speed external connectivity on Windows 11:

	1. USB Hubs (GUID_DEVINTERFACE_USB_HUB):
		 IOCTL_USB_GET_HUB_INFORMATION_EX                          - hub type / port count
		 IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX              - device descriptor, speed, status, pipes
		 IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX_V2           - SuperSpeed / SuperSpeedPlus flags
		 IOCTL_USB_GET_NODE_CONNECTION_SUPERSPEEDPLUS_INFORMATION  - exact Gen 1x2 / Gen 2x1 / Gen 2x2 (20 Gbps) lane speed (Win11 24H2+)
		 IOCTL_USB_GET_PORT_CONNECTOR_PROPERTIES                   - Type-C / user-connectable port
		 IOCTL_USB_GET_DESCRIPTOR_FROM_NODE_CONNECTION             - string, configuration, and BOS SuperSpeedPlus descriptors
		 IOCTL_USB_GET_NODE_CONNECTION_DRIVERKEY_NAME              - maps the port to its Device Manager name

	2. USB4 / Thunderbolt 3 / 4 / 5 Routers (Windows 11 Connection Manager):
		 Enumerates Usb4HostRouter, USB4\DEVICE_ROUTER, USB4\TBT3_DEVICE_ROUTER, USB4\ROOT_DEVICE_ROUTER,
		 and USB4\USB4NET (P2P networking) via SetupDiGetDevicePropertyW. Reports inferred link generation
		 and capability (20 / 40 / 80 / 120 Gbps) where Windows PnP does not expose live USB4 link rate.

	3. PCIe Tunnels over USB4 / Thunderbolt:
		 Identifies tunneled PCI Express Root Ports using Windows 11 USB4 PCIe properties
		 (DEVPKEY_PciDevice_UsbHostRouterName, UsbComponentRelation, UsbDvsecPortType, PowerRelations,
		 and known USB4/Thunderbolt PCIe root port IDs), walks downstream PCIe switches and endpoints
		 (NVMe SSDs, eGPUs, 10GbE NICs, dock xHCI controllers), and reads DEVPKEY_PciDevice_CurrentLinkSpeed,
		 CurrentLinkWidth, MaxLinkSpeed, and MaxLinkWidth to calculate effective link throughput.

	Flags devices running slower than they are capable of (e.g. a USB 3 drive in a USB 2 port/cable,
	a 20 Gbps Gen 2x2 drive capped at 10 Gbps, or a tunneled PCIe device running below link capability).

.PARAMETER Interface
	Only show devices exposing one of these interface classes, e.g. MassStorage, HID, Video, Audio,
	USB4, Thunderbolt, Network, Display. Spaces are optional and wildcards are allowed ('Mass*', '*NVMe*').
	Tab-completes. Specifying Hub automatically includes hubs and PCIe switches.

.PARAMETER Transport
	Filter output by transport type: USB, USB4, Thunderbolt, or PCIeTunnel. Wildcards allowed.

.PARAMETER Watch
	Wait for devices to be plugged in and report each new one as it arrives (Ctrl+C to stop).

.PARAMETER IncludeHubs
	Include USB hubs, USB4/Thunderbolt routers, and tunneled PCIe switches/bridges in the output.

.PARAMETER IncludeEmptyPorts
	Also list empty USB ports and empty tunneled PCIe root ports.

.EXAMPLE
	.\Get-UsbDeviceSpeed.ps1
.EXAMPLE
	.\Get-UsbDeviceSpeed.ps1 -Transport USB4, Thunderbolt, PCIeTunnel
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

	2026/11/27  @guyrleech   Initial version with assistance from AI
	2026/12/28  @agressiv    Added Windows 11 20Gbps+ USB 3.2 Gen 2x2, USB4/Thunderbolt 3/4/5, and PCIe Tunnel detection
#>
[CmdletBinding()]
param(
	[ArgumentCompleter({
			param($cmd, $param, $word)
			'MassStorage', 'HID', 'Audio', 'Video', 'Image', 'Printer', 'CDC', 'CDC-Data', 'Hub', 'SmartCard',
			'Billboard', 'Type-CBridge', 'WirelessController', 'Miscellaneous', 'VendorSpecific', 'ApplicationSpecific',
			'Diagnostic', 'Audio/Video', 'PersonalHealthcare', 'ContentSecurity', 'Physical',
			'USB4', 'Thunderbolt', 'Network', 'Display', 'PCIe' |
			Where-Object { $_ -like "$word*" }
		})]
	[string[]]$Interface,
	[ArgumentCompleter({
			param($cmd, $param, $word)
			'USB', 'USB4', 'Thunderbolt', 'PCIeTunnel' |
			Where-Object { $_ -like "$word*" }
		})]
	[string[]]$Transport,
	[switch]$Watch,
	[switch]$IncludeHubs,
	[switch]$IncludeEmptyPorts,
	[double]$IntervalSeconds = 1.5
)

if (-not ('UsbSpeedProbe' -as [type])) {
	Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;

public class UsbPortInfo {
	public string Transport { get; set; }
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
	public string PcieLink { get; set; }
	public int? MaxPower_mA { get; set; }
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
	public string InstanceId { get; set; }
}

public static class UsbSpeedProbe {
	const int DIGCF_PRESENT = 0x2, DIGCF_ALLCLASSES = 0x4, DIGCF_DEVICEINTERFACE = 0x10;
	const uint GENERIC_WRITE = 0x40000000;
	const int FILE_SHARE_WRITE = 2, OPEN_EXISTING = 3;
	const int SPDRP_DEVICEDESC = 0, SPDRP_DRIVER = 9, SPDRP_FRIENDLYNAME = 12, SPDRP_LOCATION_INFORMATION = 13;
	const int ERROR_INSUFFICIENT_BUFFER = 122;

	const uint DEVPROP_TYPE_UINT32 = 0x00000007;
	const uint DEVPROP_TYPE_GUID = 0x0000000D;
	const uint DEVPROP_TYPE_BOOLEAN = 0x00000011;
	const uint DEVPROP_TYPE_STRING = 0x00000012;
	const uint DEVPROP_TYPE_STRING_LIST = 0x00002012;

	// CTL_CODE(FILE_DEVICE_USB=0x22, fn, METHOD_BUFFERED, FILE_ANY_ACCESS)
	const int IOCTL_USB_GET_NODE_INFORMATION                           = 0x220408; // 258
	const int IOCTL_USB_GET_DESCRIPTOR_FROM_NODE_CONNECTION            = 0x220410; // 260
	const int IOCTL_USB_GET_NODE_CONNECTION_DRIVERKEY_NAME             = 0x220420; // 264
	const int IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX             = 0x220448; // 274
	const int IOCTL_USB_GET_HUB_INFORMATION_EX                         = 0x220454; // 277
	const int IOCTL_USB_GET_PORT_CONNECTOR_PROPERTIES                  = 0x220458; // 278
	const int IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX_V2          = 0x22045C; // 279
	const int IOCTL_USB_GET_NODE_CONNECTION_SUPERSPEEDPLUS_INFORMATION = 0x220484; // 289 (Win11 24H2+)

	static readonly Guid GUID_DEVINTERFACE_USB_HUB = new Guid("f18a0e88-c30c-11d0-8815-00a0c906bed8");

	// Standard DEVPKEYs (devpkey.h)
	static readonly Guid FMTID_Device = new Guid("a45c254e-df1c-4efd-8020-67d146a850e0");
	static readonly Guid FMTID_DeviceRel = new Guid("4340a6c5-93fa-4706-972c-7b648008a5a7");
	static readonly Guid FMTID_DeviceInstance = new Guid("78c34fc8-104a-4aca-9ea4-524d52996e57");
	static readonly Guid FMTID_DeviceBusDesc = new Guid("540b947e-8b40-45bc-a8a2-6a0b894cbda2");
	static readonly Guid FMTID_DeviceContainer = new Guid("8c7ed206-3f8a-4827-b3ab-ae9e1faefc6c");
	static readonly Guid FMTID_PciDevice = new Guid("3ab22e31-8264-4b4e-9af5-a8d2d8e33e62");

	static readonly DEVPROPKEY DEVPKEY_Device_DeviceDesc = new DEVPROPKEY(FMTID_Device, 2);
	static readonly DEVPROPKEY DEVPKEY_Device_HardwareIds = new DEVPROPKEY(FMTID_Device, 3);
	static readonly DEVPROPKEY DEVPKEY_Device_CompatibleIds = new DEVPROPKEY(FMTID_Device, 4);
	static readonly DEVPROPKEY DEVPKEY_Device_Service = new DEVPROPKEY(FMTID_Device, 6);
	static readonly DEVPROPKEY DEVPKEY_Device_Driver = new DEVPROPKEY(FMTID_Device, 11);
	static readonly DEVPROPKEY DEVPKEY_Device_Manufacturer = new DEVPROPKEY(FMTID_Device, 13);
	static readonly DEVPROPKEY DEVPKEY_Device_FriendlyName = new DEVPROPKEY(FMTID_Device, 14);
	static readonly DEVPROPKEY DEVPKEY_Device_LocationInfo = new DEVPROPKEY(FMTID_Device, 15);
	static readonly DEVPROPKEY DEVPKEY_Device_LocationPaths = new DEVPROPKEY(FMTID_Device, 37);
	static readonly DEVPROPKEY DEVPKEY_Device_InstanceId = new DEVPROPKEY(FMTID_DeviceInstance, 256);
	static readonly DEVPROPKEY DEVPKEY_Device_ProblemCode = new DEVPROPKEY(FMTID_DeviceRel, 3);
	static readonly DEVPROPKEY DEVPKEY_Device_PowerRelations = new DEVPROPKEY(FMTID_DeviceRel, 6);
	static readonly DEVPROPKEY DEVPKEY_Device_Parent = new DEVPROPKEY(FMTID_DeviceRel, 8);
	static readonly DEVPROPKEY DEVPKEY_Device_Children = new DEVPROPKEY(FMTID_DeviceRel, 9);
	static readonly DEVPROPKEY DEVPKEY_Device_BusReportedDeviceDesc = new DEVPROPKEY(FMTID_DeviceBusDesc, 4);
	static readonly DEVPROPKEY DEVPKEY_Device_ContainerId = new DEVPROPKEY(FMTID_DeviceContainer, 2);

	// PCI Device DEVPKEYs (pciprop.h)
	static readonly DEVPROPKEY DEVPKEY_PciDevice_DeviceType = new DEVPROPKEY(FMTID_PciDevice, 1);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_BaseClass = new DEVPROPKEY(FMTID_PciDevice, 3);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_SubClass = new DEVPROPKEY(FMTID_PciDevice, 4);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_ProgIf = new DEVPROPKEY(FMTID_PciDevice, 5);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_CurrentLinkSpeed = new DEVPROPKEY(FMTID_PciDevice, 9);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_CurrentLinkWidth = new DEVPROPKEY(FMTID_PciDevice, 10);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_MaxLinkSpeed = new DEVPROPKEY(FMTID_PciDevice, 11);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_MaxLinkWidth = new DEVPROPKEY(FMTID_PciDevice, 12);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_UsbDvsecPortType = new DEVPROPKEY(FMTID_PciDevice, 41);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_UsbComponentRelation = new DEVPROPKEY(FMTID_PciDevice, 43);
	static readonly DEVPROPKEY DEVPKEY_PciDevice_UsbHostRouterName = new DEVPROPKEY(FMTID_PciDevice, 44);

	[StructLayout(LayoutKind.Sequential)]
	struct DEVPROPKEY {
		public Guid fmtid;
		public uint pid;
		public DEVPROPKEY(Guid g, uint p) { fmtid = g; pid = p; }
	}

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
	[DllImport("setupapi.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "SetupDiGetDevicePropertyW")]
	static extern bool SetupDiGetDeviceProperty(IntPtr set, ref SP_DEVINFO_DATA devInfo, ref DEVPROPKEY key, out uint propType, byte[] buf, int size, out int required, uint flags);
	[DllImport("setupapi.dll", SetLastError = true)]
	static extern bool SetupDiDestroyDeviceInfoList(IntPtr set);
	[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
	static extern SafeFileHandle CreateFile(string name, uint access, int share, IntPtr sa, int disposition, int flags, IntPtr template);
	[DllImport("kernel32.dll", SetLastError = true)]
	static extern bool DeviceIoControl(SafeFileHandle h, int code, byte[] inBuf, int inSize, byte[] outBuf, int outSize, out int returned, IntPtr overlapped);

	class PnpDeviceNode {
		public string InstanceId;
		public string DriverKey;
		public string Name;
		public string FriendlyName;
		public string BusReportedDesc;
		public string DeviceDesc;
		public string Manufacturer;
		public string Service;
		public string LocationInfo;
		public string[] LocationPaths;
		public string[] HardwareIds;
		public string[] CompatibleIds;
		public string Parent;
		public string[] Children;
		public string[] PowerRelations;
		public Guid ContainerId;
		public uint ProblemCode;

		// PCIe properties (populated for PCI\ devices)
		public bool IsPci;
		public uint PciDeviceType;
		public uint PciBaseClass;
		public uint PciSubClass;
		public uint PciProgIf;
		public uint PciCurrentLinkSpeed;
		public uint PciCurrentLinkWidth;
		public uint PciMaxLinkSpeed;
		public uint PciMaxLinkWidth;
		public uint PciUsbDvsecPortType;
		public bool PciUsbComponentRelation;
		public string PciUsbHostRouterName;
	}

	class PnpSnapshot {
		public Dictionary<string, PnpDeviceNode> ByDriverKey = new Dictionary<string, PnpDeviceNode>(StringComparer.OrdinalIgnoreCase);
		public Dictionary<string, PnpDeviceNode> ByInstanceId = new Dictionary<string, PnpDeviceNode>(StringComparer.OrdinalIgnoreCase);
		public List<PnpDeviceNode> AllNodes = new List<PnpDeviceNode>();
	}

	static bool Ioctl(SafeFileHandle h, int code, byte[] buf, int inSize, out int returned) {
		return DeviceIoControl(h, code, buf, inSize, buf, buf.Length, out returned, IntPtr.Zero);
	}

	static string GetRegString(IntPtr set, ref SP_DEVINFO_DATA d, int prop) {
		byte[] buf = new byte[2048]; int type, req;
		if (!SetupDiGetDeviceRegistryProperty(set, ref d, prop, out type, buf, buf.Length, out req)) return null;
		return Encoding.Unicode.GetString(buf, 0, req).TrimEnd('\0');
	}

	static byte[] GetDevPropRaw(IntPtr set, ref SP_DEVINFO_DATA d, DEVPROPKEY key, out uint propType, out int length) {
		byte[] buf = new byte[1024];
		int req;
		if (SetupDiGetDeviceProperty(set, ref d, ref key, out propType, buf, buf.Length, out req, 0)) {
			length = req;
			return buf;
		}
		if (Marshal.GetLastWin32Error() == ERROR_INSUFFICIENT_BUFFER && req > 0 && req <= 65536) {
			buf = new byte[req];
			if (SetupDiGetDeviceProperty(set, ref d, ref key, out propType, buf, buf.Length, out req, 0)) {
				length = req;
				return buf;
			}
		}
		propType = 0; length = 0;
		return null;
	}

	static string GetDevPropString(IntPtr set, ref SP_DEVINFO_DATA d, DEVPROPKEY key) {
		uint type; int len;
		byte[] buf = GetDevPropRaw(set, ref d, key, out type, out len);
		if (buf == null || len < 2 || type != DEVPROP_TYPE_STRING) return null;
		return Encoding.Unicode.GetString(buf, 0, len).TrimEnd('\0');
	}

	static string[] GetDevPropStringList(IntPtr set, ref SP_DEVINFO_DATA d, DEVPROPKEY key) {
		uint type; int len;
		byte[] buf = GetDevPropRaw(set, ref d, key, out type, out len);
		if (buf == null || len < 2 || type != DEVPROP_TYPE_STRING_LIST) return null;
		string raw = Encoding.Unicode.GetString(buf, 0, len);
		return raw.Split(new char[] { '\0' }, StringSplitOptions.RemoveEmptyEntries);
	}

	static uint GetDevPropUInt32(IntPtr set, ref SP_DEVINFO_DATA d, DEVPROPKEY key) {
		uint type; int len;
		byte[] buf = GetDevPropRaw(set, ref d, key, out type, out len);
		if (buf == null || len < 4 || type != DEVPROP_TYPE_UINT32) return 0;
		return BitConverter.ToUInt32(buf, 0);
	}

	static bool GetDevPropBool(IntPtr set, ref SP_DEVINFO_DATA d, DEVPROPKEY key) {
		uint type; int len;
		byte[] buf = GetDevPropRaw(set, ref d, key, out type, out len);
		if (buf == null || len < 1 || type != DEVPROP_TYPE_BOOLEAN) return false;
		return buf[0] != 0;
	}

	static Guid GetDevPropGuid(IntPtr set, ref SP_DEVINFO_DATA d, DEVPROPKEY key) {
		uint type; int len;
		byte[] buf = GetDevPropRaw(set, ref d, key, out type, out len);
		if (buf == null || len < 16 || type != DEVPROP_TYPE_GUID) return Guid.Empty;
		byte[] g = new byte[16];
		Array.Copy(buf, 0, g, 0, 16);
		return new Guid(g);
	}

	static PnpSnapshot BuildPnpSnapshot() {
		var snap = new PnpSnapshot();
		IntPtr set = SetupDiGetClassDevsAll(IntPtr.Zero, null, IntPtr.Zero, DIGCF_ALLCLASSES | DIGCF_PRESENT);
		if (set == new IntPtr(-1)) return snap;
		try {
			for (int i = 0; ; i++) {
				var d = new SP_DEVINFO_DATA(); d.cbSize = Marshal.SizeOf(d);
				if (!SetupDiEnumDeviceInfo(set, i, ref d)) break;
				string instId = GetDevPropString(set, ref d, DEVPKEY_Device_InstanceId);
				string drvKey = GetRegString(set, ref d, SPDRP_DRIVER);
				string friendly = GetRegString(set, ref d, SPDRP_FRIENDLYNAME);
				string desc = GetRegString(set, ref d, SPDRP_DEVICEDESC);
				string svc = GetDevPropString(set, ref d, DEVPKEY_Device_Service);

				var node = new PnpDeviceNode {
					InstanceId = instId,
					DriverKey = drvKey,
					FriendlyName = friendly,
					DeviceDesc = desc,
					Name = friendly ?? desc,
					Service = svc
				};

				bool isPci = instId != null && instId.StartsWith("PCI\\", StringComparison.OrdinalIgnoreCase);
				bool isUsb4 = (instId != null && (instId.StartsWith("USB4\\", StringComparison.OrdinalIgnoreCase) ||
												  instId.StartsWith("ACPI\\ACPI0015", StringComparison.OrdinalIgnoreCase))) ||
							  (svc != null && (svc.Equals("Usb4HostRouter", StringComparison.OrdinalIgnoreCase) ||
											   svc.Equals("Usb4DeviceRouter", StringComparison.OrdinalIgnoreCase) ||
											   svc.Equals("usb4p2pnetadapter", StringComparison.OrdinalIgnoreCase) ||
											   svc.Equals("nhi", StringComparison.OrdinalIgnoreCase) ||
											   svc.Equals("thunderbolt", StringComparison.OrdinalIgnoreCase)));
				bool isUsbHub = instId != null && instId.StartsWith("USB\\", StringComparison.OrdinalIgnoreCase);

				if (isPci || isUsb4 || isUsbHub) {
					node.Parent = GetDevPropString(set, ref d, DEVPKEY_Device_Parent);
				}

				if (isPci || isUsb4) {
					node.IsPci = isPci;
					node.BusReportedDesc = GetDevPropString(set, ref d, DEVPKEY_Device_BusReportedDeviceDesc);
					node.Manufacturer = GetDevPropString(set, ref d, DEVPKEY_Device_Manufacturer);
					node.LocationInfo = GetDevPropString(set, ref d, DEVPKEY_Device_LocationInfo);
					node.LocationPaths = GetDevPropStringList(set, ref d, DEVPKEY_Device_LocationPaths);
					node.HardwareIds = GetDevPropStringList(set, ref d, DEVPKEY_Device_HardwareIds);
					node.CompatibleIds = GetDevPropStringList(set, ref d, DEVPKEY_Device_CompatibleIds);
					node.Children = GetDevPropStringList(set, ref d, DEVPKEY_Device_Children);
					node.PowerRelations = GetDevPropStringList(set, ref d, DEVPKEY_Device_PowerRelations);
					node.ContainerId = GetDevPropGuid(set, ref d, DEVPKEY_Device_ContainerId);
					node.ProblemCode = GetDevPropUInt32(set, ref d, DEVPKEY_Device_ProblemCode);
				}

				if (isPci) {
					node.PciDeviceType = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_DeviceType);
					node.PciBaseClass = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_BaseClass);
					node.PciSubClass = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_SubClass);
					node.PciProgIf = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_ProgIf);
					node.PciCurrentLinkSpeed = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_CurrentLinkSpeed);
					node.PciCurrentLinkWidth = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_CurrentLinkWidth);
					node.PciMaxLinkSpeed = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_MaxLinkSpeed);
					node.PciMaxLinkWidth = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_MaxLinkWidth);
					node.PciUsbDvsecPortType = GetDevPropUInt32(set, ref d, DEVPKEY_PciDevice_UsbDvsecPortType);
					node.PciUsbComponentRelation = GetDevPropBool(set, ref d, DEVPKEY_PciDevice_UsbComponentRelation);
					node.PciUsbHostRouterName = GetDevPropString(set, ref d, DEVPKEY_PciDevice_UsbHostRouterName);
				}

				if (!string.IsNullOrEmpty(drvKey)) snap.ByDriverKey[drvKey] = node;
				if (!string.IsNullOrEmpty(instId)) snap.ByInstanceId[instId] = node;
				snap.AllNodes.Add(node);
			}
		} finally { SetupDiDestroyDeviceInfoList(set); }
		return snap;
	}

	public static List<UsbPortInfo> Enumerate(bool includeEmpty) {
		var results = new List<UsbPortInfo>();
		var snap = BuildPnpSnapshot();

		// Identify USB4 / Thunderbolt host routers and tunneled PCIe root ports up front
		// so USB hubs can also be annotated when sitting behind a tunneled xHCI controller.
		var hostRouters = FindUsb4HostRouters(snap);
		var rootPortHosts = new Dictionary<string, PnpDeviceNode>(StringComparer.OrdinalIgnoreCase);
		var tunneledRootPorts = FindTunneledPcieRootPorts(snap, hostRouters, rootPortHosts);
		var tunneledPciDescendants = BuildTunneledPciSet(snap, tunneledRootPorts);

		// 1. Standard USB hubs (including USB 3.2 Gen 2x2 20 Gbps and tunneled USB 3.x hubs)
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
				string hubInstId = GetDevPropString(set, ref did, DEVPKEY_Device_InstanceId);
				bool hubIsTunneled = IsUsbHubTunneled(snap, hubInstId, hostRouters, tunneledPciDescendants);
				if (!string.IsNullOrEmpty(hubLoc)) hubName = hubName + " [" + hubLoc + "]";
				ProbeHub(path, hubName, hubIsTunneled, snap, results, includeEmpty);
			}
		} finally { SetupDiDestroyDeviceInfoList(set); }

		// 2. USB4 / Thunderbolt 3 / 4 / 5 Host & Device Routers
		EnumerateUsb4Routers(snap, hostRouters, results);

		// 3. PCIe Tunnel Enumeration (NVMe, eGPU, 10GbE, dock controllers behind USB4/TB)
		EnumeratePcieTunnels(snap, hostRouters, rootPortHosts, tunneledRootPorts, results, includeEmpty);

		return results;
	}

	static bool IsUsbHubTunneled(PnpSnapshot snap, string hubInstId, Dictionary<string, PnpDeviceNode> hostRouters, HashSet<string> tunneledPciDescendants) {
		if (string.IsNullOrEmpty(hubInstId)) return false;
		string cur = hubInstId;
		for (int depth = 0; depth < 10 && !string.IsNullOrEmpty(cur); depth++) {
			PnpDeviceNode node;
			if (!snap.ByInstanceId.TryGetValue(cur, out node)) break;
			if (node.IsPci) {
				if (tunneledPciDescendants.Contains(node.InstanceId)) return true;
				if (!string.IsNullOrEmpty(node.PciUsbHostRouterName) || node.PciUsbComponentRelation || node.PciUsbDvsecPortType != 0) return true;
				if (HasUsb4PowerRelation(node, hostRouters)) return true;
			}
			cur = node.Parent;
		}
		return false;
	}

	static void ProbeHub(string path, string hubName, bool hubIsTunneled, PnpSnapshot snap, List<UsbPortInfo> results, bool includeEmpty) {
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
			if (hubIsTunneled) hubType = hubType + " (USB4/TB tunneled)";
			for (int p = 1; p <= ports; p++) {
				UsbPortInfo info = ProbePort(h, p, snap, includeEmpty);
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

	static double DecodeSspSublinkGbps(uint attr) {
		uint lse = (attr >> 4) & 0x3;
		uint lsm = (attr >> 16) & 0xFFFF;
		if (lse == 3) return lsm;
		if (lse == 2) return lsm / 1000.0;
		if (lse == 1) return lsm / 1000000.0;
		return 0.0;
	}

	static UsbPortInfo ProbePort(SafeFileHandle h, int port, PnpSnapshot snap, bool includeEmpty) {
		int ret;
		// USB_NODE_CONNECTION_INFORMATION_EX (pack 1): 35-byte header + USB_PIPE_INFO[] (11 bytes each)
		byte[] ci = new byte[35 + 32 * 11];
		BitConverter.GetBytes(port).CopyTo(ci, 0);
		if (!Ioctl(h, IOCTL_USB_GET_NODE_CONNECTION_INFORMATION_EX, ci, ci.Length, out ret)) return null;
		int status = BitConverter.ToInt32(ci, 31);
		if (status == 0 && !includeEmpty) return null;

		var info = new UsbPortInfo();
		info.Transport = "USB";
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

		// Win11 24H2+: exact SuperSpeedPlus operating speed & lane count (Gen 1x2 / Gen 2x1 / Gen 2x2 20 Gbps)
		double opRxGbps = 0, opTxGbps = 0;
		int opRxLanes = 0, opTxLanes = 0;
		if (opSSP || opSS || speed == 3) {
			byte[] ssp = new byte[24];
			BitConverter.GetBytes(port).CopyTo(ssp, 0);
			BitConverter.GetBytes(24).CopyTo(ssp, 4);
			if (Ioctl(h, IOCTL_USB_GET_NODE_CONNECTION_SUPERSPEEDPLUS_INFORMATION, ssp, ssp.Length, out ret) && ret >= 24) {
				uint rxAttr = BitConverter.ToUInt32(ssp, 8);
				int rxLanes = (int)BitConverter.ToUInt32(ssp, 12) + 1;
				uint txAttr = BitConverter.ToUInt32(ssp, 16);
				int txLanes = (int)BitConverter.ToUInt32(ssp, 20) + 1;
				double rxPerLane = DecodeSspSublinkGbps(rxAttr);
				double txPerLane = DecodeSspSublinkGbps(txAttr);
				if (rxPerLane > 0 && txPerLane > 0 && rxLanes >= 1 && rxLanes <= 4 && txLanes >= 1 && txLanes <= 4) {
					opRxGbps = rxPerLane * rxLanes;
					opTxGbps = txPerLane * txLanes;
					opRxLanes = rxLanes;
					opTxLanes = txLanes;
				}
			}
		}

		// BOS Descriptor: parse SuperSpeedPlus USB Device Capability (0x0A) for 10/20 Gbps capability
		bool bosCap20G = false, bosCap10G = false;
		if (bcdUSB >= 0x0201) {
			byte[] bosHdr = GetDescriptor(h, port, 0x0F, 0, 0, 5);
			if (bosHdr != null && bosHdr.Length >= 5 && bosHdr[1] == 0x0F) {
				int bosTotal = BitConverter.ToUInt16(bosHdr, 2);
				byte[] bos = GetDescriptor(h, port, 0x0F, 0, 0, Math.Min(bosTotal, 4096));
				if (bos != null && bos.Length >= 5) {
					int off = bos[0];
					while (off + 3 <= bos.Length && bos[off] >= 3) {
						int clen = bos[off];
						if (bos[off + 1] == 0x10 && bos[off + 2] == 0x0A && off + 12 <= bos.Length) {
							uint bmAttr = BitConverter.ToUInt32(bos, off + 4);
							int ssac = (int)(bmAttr & 0x1F) + 1;
							ushort wFunc = BitConverter.ToUInt16(bos, off + 8);
							int minRx = (wFunc >> 8) & 0xF;
							int minTx = (wFunc >> 12) & 0xF;
							double maxLaneGbps = 0;
							for (int k = 0; k < ssac; k++) {
								int aoff = off + 12 + k * 4;
								if (aoff + 4 > off + clen || aoff + 4 > bos.Length) break;
								double gbps = DecodeSspSublinkGbps(BitConverter.ToUInt32(bos, aoff));
								if (gbps > maxLaneGbps) maxLaneGbps = gbps;
							}
							if (maxLaneGbps >= 10) {
								bosCap10G = true;
								if (minRx >= 2 || minTx >= 2) bosCap20G = true;
							}
						}
						off += clen;
					}
				}
			}
		}

		if (opRxGbps >= 20 && opTxGbps >= 20) {
			info.Speed = string.Format(CultureInfo.InvariantCulture, "SuperSpeed+ (USB 3.2 Gen 2x2, {0:0} Gbps)", opRxGbps);
			opSSP = true; opSS = true;
		} else if (opRxGbps > 0 && Math.Abs(opRxGbps - opTxGbps) > 0.1) {
			info.Speed = string.Format(CultureInfo.InvariantCulture, "SuperSpeed+ (Rx {0:0} Gbps / Tx {1:0} Gbps)", opRxGbps, opTxGbps);
			opSSP = true; opSS = true;
		} else if (opRxGbps >= 10) {
			string gen = (opRxLanes >= 2) ? "USB 3.2 Gen 1x2" : "USB 3.2 Gen 2x1";
			info.Speed = string.Format(CultureInfo.InvariantCulture, "SuperSpeed+ ({0}, {1:0} Gbps)", gen, opRxGbps);
			opSSP = true; opSS = true;
		} else if (opSSP) {
			info.Speed = "SuperSpeed+ (USB 3.2 Gen 2, 10 Gbps or more)";
		} else if (opSS || speed == 3) {
			info.Speed = "SuperSpeed (USB 3.2 Gen 1, 5 Gbps)"; opSS = true;
		} else if (speed == 2) {
			info.Speed = "High Speed (USB 2.0, 480 Mbps)";
		} else if (speed == 1) {
			info.Speed = "Full Speed (USB 1.1, 12 Mbps)";
		} else if (speed == 0) {
			info.Speed = "Low Speed (USB 1.0, 1.5 Mbps)";
		} else {
			info.Speed = "Unknown (" + speed + ")";
		}

		bool cap20G = bosCap20G || opRxGbps >= 20 || opTxGbps >= 20;
		if (cap20G) {
			info.DeviceCapability = "SuperSpeed+ (USB 3.2 Gen 2x2, 20 Gbps)";
			capSSP = true; capSS = true;
		} else if (capSSP || bosCap10G) {
			info.DeviceCapability = bcdUSB >= 0x0320 ? "SuperSpeed+ (10 Gbps, or 20 Gbps if Gen 2x2)" : "SuperSpeed+ (10 Gbps)";
			capSSP = true; capSS = true;
		} else if (capSS || bcdUSB >= 0x0300) {
			info.DeviceCapability = "SuperSpeed (5 Gbps)"; capSS = true;
		} else if (bcdUSB >= 0x0200) {
			info.DeviceCapability = "High Speed (480 Mbps) or lower";
		} else {
			info.DeviceCapability = "Full/Low Speed";
		}

		if (capSS && !opSS)
			info.Note = "SuperSpeed-capable device is running at USB 2.0 speed - check the port, cable or hub.";
		else if (capSSP && !opSSP)
			info.Note = "SuperSpeed+-capable device is limited to 5 Gbps - port, cable or hub is the bottleneck.";
		else if (cap20G && opRxGbps > 0 && opRxGbps < 20)
			info.Note = "20 Gbps (USB 3.2 Gen 2x2)-capable device is limited to " + ((int)opRxGbps) + " Gbps - port, cable or hub is the bottleneck.";

		// Driver key -> Device Manager name & InstanceId
		byte[] dk = new byte[1024];
		BitConverter.GetBytes(port).CopyTo(dk, 0);
		if (Ioctl(h, IOCTL_USB_GET_NODE_CONNECTION_DRIVERKEY_NAME, dk, dk.Length, out ret) && ret > 8) {
			string key = Encoding.Unicode.GetString(dk, 8, ret - 8).TrimEnd('\0');
			info.DriverKey = key;
			PnpDeviceNode node;
			if (snap.ByDriverKey.TryGetValue(key, out node)) {
				info.DeviceName = node.Name;
				info.InstanceId = node.InstanceId;
			}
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

	// =========================================================================
	// USB4 / Thunderbolt 3 / 4 / 5 Host & Device Router Enumeration (Windows 11)
	// =========================================================================

	static bool HasIdMatch(string[] ids, string substring) {
		if (ids == null) return false;
		foreach (string id in ids) {
			if (id.IndexOf(substring, StringComparison.OrdinalIgnoreCase) >= 0) return true;
		}
		return false;
	}

	static bool HasUsb4PowerRelation(PnpDeviceNode node, Dictionary<string, PnpDeviceNode> hostRouters) {
		if (node.PowerRelations == null) return false;
		foreach (string rel in node.PowerRelations) {
			if (rel.StartsWith("USB4\\", StringComparison.OrdinalIgnoreCase)) return true;
			if (hostRouters.ContainsKey(rel)) return true;
		}
		return false;
	}

	static Dictionary<string, PnpDeviceNode> FindUsb4HostRouters(PnpSnapshot snap) {
		var hosts = new Dictionary<string, PnpDeviceNode>(StringComparer.OrdinalIgnoreCase);
		foreach (PnpDeviceNode node in snap.AllNodes) {
			if (string.IsNullOrEmpty(node.InstanceId)) continue;
			bool isHost = false;
			if (node.Service != null && (node.Service.Equals("Usb4HostRouter", StringComparison.OrdinalIgnoreCase) ||
										 node.Service.Equals("nhi", StringComparison.OrdinalIgnoreCase) ||
										 node.Service.Equals("thunderbolt", StringComparison.OrdinalIgnoreCase))) {
				isHost = true;
			} else if (HasIdMatch(node.HardwareIds, "PCI\\USB4_MS_CM") ||
					   HasIdMatch(node.CompatibleIds, "PCI\\USB4_MS_CM") ||
					   HasIdMatch(node.HardwareIds, "ACPI\\ACPI0015") ||
					   HasIdMatch(node.CompatibleIds, "PCI\\CC_0C0340")) {
				isHost = true;
			} else if (node.IsPci && node.PciBaseClass == 0x0C && node.PciSubClass == 0x03 && node.PciProgIf == 0x40) {
				isHost = true;
			}
			if (isHost) hosts[node.InstanceId] = node;
		}
		return hosts;
	}

	static string ExtractVidPid(string text, string[] hwIds) {
		string src = text ?? "";
		Match m = Regex.Match(src, @"(?:VID|VEN)_([0-9A-Fa-f]{4})&(?:PID|DEV)_([0-9A-Fa-f]{4})");
		if (!m.Success && hwIds != null) {
			foreach (string id in hwIds) {
				m = Regex.Match(id, @"(?:VID|VEN)_([0-9A-Fa-f]{4})&(?:PID|DEV)_([0-9A-Fa-f]{4})");
				if (m.Success) break;
			}
		}
		if (m.Success) return m.Groups[1].Value.ToUpperInvariant() + ":" + m.Groups[2].Value.ToUpperInvariant();
		return null;
	}

	static string ExtractRevision(string text, string[] hwIds) {
		string src = text ?? "";
		Match m = Regex.Match(src, @"REV_([0-9A-Fa-f]{2,4})");
		if (!m.Success && hwIds != null) {
			foreach (string id in hwIds) {
				m = Regex.Match(id, @"REV_([0-9A-Fa-f]{2,4})");
				if (m.Success) break;
			}
		}
		return m.Success ? m.Groups[1].Value.ToUpperInvariant() : null;
	}

	static void ClassifyHostRouter(PnpDeviceNode host, out string transport, out string version, out string capability) {
		string vidPid = ExtractVidPid(host.InstanceId, host.HardwareIds) ?? "";
		// Intel Barlow Ridge (Thunderbolt 5 / USB4 v2 - 80 Gbps / 120 Gbps asymmetric)
		if (vidPid == "8086:5780" || vidPid == "8086:5781" || vidPid == "8086:5782" || vidPid == "8086:5783" ||
			vidPid == "8086:5784" || vidPid == "8086:5785" || vidPid == "8086:5786" || vidPid == "8086:5787") {
			transport = "USB4";
			version = "USB4 v2 / TB5";
			capability = "USB4 v2 / Thunderbolt 5 (up to 80 Gbps; 120 Gbps Bandwidth Boost)";
			return;
		}
		// Intel Thunderbolt 3 controllers (Alpine Ridge / Titan Ridge / Ice Lake)
		if (vidPid == "8086:1575" || vidPid == "8086:1577" || vidPid == "8086:15BF" || vidPid == "8086:15D2" ||
			vidPid == "8086:15D9" || vidPid == "8086:15E8" || vidPid == "8086:15EB" || vidPid == "8086:8A0D" || vidPid == "8086:8A17") {
			transport = "Thunderbolt 3";
			version = "TB3";
			capability = "Thunderbolt 3 (up to 40 Gbps)";
			return;
		}
		// Intel Thunderbolt 4 / USB4 controllers (Tiger/Alder/Raptor/Meteor/Lunar/Arrow Lake, Maple/Goshen Ridge)
		if (vidPid == "8086:9A1B" || vidPid == "8086:9A1D" || vidPid == "8086:9A1F" || vidPid == "8086:9A21" ||
			vidPid == "8086:463E" || vidPid == "8086:466D" || vidPid == "8086:A73E" || vidPid == "8086:A76D" ||
			vidPid == "8086:7EC2" || vidPid == "8086:7EC3" || vidPid == "8086:A833" || vidPid == "8086:A834" ||
			vidPid == "8086:7733" || vidPid == "8086:7734" || vidPid == "8086:1134" || vidPid == "8086:1137" ||
			vidPid == "8086:0B26") {
			transport = "USB4";
			version = "USB4 / TB4";
			capability = "USB4 / Thunderbolt 4 (up to 40 Gbps)";
			return;
		}
		// AMD USB4 Host Routers (Rembrandt / Phoenix / Hawk Point / Strix Point)
		if (vidPid == "1022:162E" || vidPid == "1022:162F" || vidPid == "1022:1668" || vidPid == "1022:1669" ||
			vidPid == "1022:168E" || vidPid == "1022:168F") {
			transport = "USB4";
			version = "USB4";
			capability = "USB4 (up to 40 Gbps)";
			return;
		}
		// ASMedia ASM4242 USB4 Host Controller
		if (vidPid == "1B21:2425" || vidPid == "1B21:2426") {
			transport = "USB4";
			version = "USB4";
			capability = "USB4 (up to 40 Gbps)";
			return;
		}
		// Legacy Intel NHI driver fallback
		if (host.Service != null && (host.Service.Equals("nhi", StringComparison.OrdinalIgnoreCase) ||
									 host.Service.Equals("thunderbolt", StringComparison.OrdinalIgnoreCase))) {
			transport = "Thunderbolt 3";
			version = "TB3/TB4";
			capability = "Thunderbolt (up to 40 Gbps)";
			return;
		}
		transport = "USB4";
		version = "USB4";
		capability = "USB4 (up to 40 Gbps)";
	}

	static PnpDeviceNode FindAncestorHostRouter(PnpSnapshot snap, PnpDeviceNode node, Dictionary<string, PnpDeviceNode> hostRouters) {
		string cur = node.Parent;
		for (int depth = 0; depth < 10 && !string.IsNullOrEmpty(cur); depth++) {
			PnpDeviceNode h;
			if (hostRouters.TryGetValue(cur, out h)) return h;
			PnpDeviceNode p;
			if (!snap.ByInstanceId.TryGetValue(cur, out p)) break;
			cur = p.Parent;
		}
		return null;
	}

	static string FormatNodeLabel(PnpDeviceNode node) {
		string name = node.IsPci
			? (node.FriendlyName ?? node.DeviceDesc ?? node.BusReportedDesc ?? node.InstanceId)
			: (node.FriendlyName ?? node.BusReportedDesc ?? node.DeviceDesc ?? node.InstanceId);
		if (!string.IsNullOrEmpty(node.LocationInfo)) return name + " [" + node.LocationInfo + "]";
		return name;
	}

	static void EnumerateUsb4Routers(PnpSnapshot snap, Dictionary<string, PnpDeviceNode> hostRouters, List<UsbPortInfo> results) {
		// Emit Host Routers (IsHub = true so they appear with -IncludeHubs)
		foreach (PnpDeviceNode host in hostRouters.Values) {
			string transport, ver, cap;
			ClassifyHostRouter(host, out transport, out ver, out cap);
			var info = new UsbPortInfo {
				Transport = transport,
				Product = host.FriendlyName ?? host.BusReportedDesc ?? host.DeviceDesc ?? "USB4 Host Router",
				DeviceName = host.Name,
				Manufacturer = host.Manufacturer,
				VidPid = ExtractVidPid(host.InstanceId, host.HardwareIds),
				DeviceRevision = ExtractRevision(host.InstanceId, host.HardwareIds),
				Speed = cap,
				DeviceCapability = cap,
				PortCapability = cap + " (Type-C)",
				UsbVersion = ver,
				Interfaces = "Hub, USB4 Host Router",
				IsHub = true,
				PortIsTypeC = true,
				PortUserConnectable = true,
				ConnectionStatus = host.ProblemCode == 0 ? "DeviceConnected" : "DeviceProblem (" + host.ProblemCode + ")",
				HubName = FormatNodeLabel(host),
				HubType = "USB4 Host Router",
				Location = !string.IsNullOrEmpty(host.LocationInfo) ? host.LocationInfo : host.InstanceId,
				DriverKey = host.DriverKey,
				InstanceId = host.InstanceId
			};
			results.Add(info);
		}

		// Emit USB4 / Thunderbolt Device Routers and USB4 P2P Network Adapters
		foreach (PnpDeviceNode node in snap.AllNodes) {
			if (string.IsNullOrEmpty(node.InstanceId)) continue;
			if (hostRouters.ContainsKey(node.InstanceId)) continue;

			bool isUsb4Inst = node.InstanceId.StartsWith("USB4\\", StringComparison.OrdinalIgnoreCase);
			bool isUsb4Svc = node.Service != null && (node.Service.Equals("Usb4DeviceRouter", StringComparison.OrdinalIgnoreCase) ||
													  node.Service.Equals("usb4p2pnetadapter", StringComparison.OrdinalIgnoreCase));
			if (!isUsb4Inst && !isUsb4Svc) continue;
			if (node.InstanceId.IndexOf("VIRTUAL_POWER_PDO", StringComparison.OrdinalIgnoreCase) >= 0) continue;

			bool isRootRouter = HasIdMatch(node.HardwareIds, "USB4\\ROOT_DEVICE_ROUTER") ||
								node.InstanceId.IndexOf("ROOT_DEVICE_ROUTER", StringComparison.OrdinalIgnoreCase) >= 0;
			bool isTbt3 = HasIdMatch(node.HardwareIds, "USB4\\TBT3_DEVICE_ROUTER") ||
						  HasIdMatch(node.CompatibleIds, "USB4\\TBT3_DEVICE_ROUTER") ||
						  node.InstanceId.IndexOf("TBT3_DEVICE_ROUTER", StringComparison.OrdinalIgnoreCase) >= 0;
			bool isP2p = HasIdMatch(node.HardwareIds, "USB4\\USB4NET") ||
						 (node.Service != null && node.Service.Equals("usb4p2pnetadapter", StringComparison.OrdinalIgnoreCase));

			PnpDeviceNode host = FindAncestorHostRouter(snap, node, hostRouters);
			string hostTransport = "USB4", hostVer = "USB4", hostCap = "USB4 (up to 40 Gbps)";
			string hostLabel = "USB4 Host Router";
			if (host != null) {
				ClassifyHostRouter(host, out hostTransport, out hostVer, out hostCap);
				hostLabel = FormatNodeLabel(host);
			}

			string vidPid = ExtractVidPid(node.InstanceId, node.HardwareIds);
			string rev = ExtractRevision(node.InstanceId, node.HardwareIds);
			bool hostIsUsb4v2 = hostVer.IndexOf("v2", StringComparison.OrdinalIgnoreCase) >= 0;
			bool devIsTb5 = vidPid != null && vidPid.StartsWith("8086:578", StringComparison.OrdinalIgnoreCase);

			string transport, ver, speed, devCap, ifaces, note = null;
			bool isHub = !isP2p;

			if (isRootRouter) {
				transport = hostTransport;
				ver = hostVer;
				speed = hostCap;
				devCap = hostCap;
				ifaces = "Hub, USB4 Root Router";
			} else if (isP2p) {
				transport = "USB4";
				ver = hostVer;
				speed = hostIsUsb4v2 ? "USB4 P2P Network (up to 40-80 Gbps)" : "USB4 P2P Network (up to 20-40 Gbps)";
				devCap = speed;
				ifaces = "Network (USB4 P2P)";
				note = "USB4 host-to-host networking; Windows PnP does not expose live USB4 link rate.";
			} else if (isTbt3) {
				transport = "Thunderbolt 3";
				ver = "TB3";
				speed = "Thunderbolt 3 (up to 40 Gbps; 20 Gbps if single-lane)";
				devCap = "Thunderbolt 3 (up to 40 Gbps)";
				ifaces = "Hub, Thunderbolt 3 Router";
				note = "Windows PnP does not expose live USB4/TB link rate; check PCIe Tunnel entries for negotiated PCIe link speed.";
			} else {
				transport = "USB4";
				if (devIsTb5 && hostIsUsb4v2) {
					ver = "USB4 v2 / TB5";
					speed = "USB4 v2 / Thunderbolt 5 (up to 80 Gbps; 120 Gbps Bandwidth Boost)";
					devCap = speed;
				} else if (hostIsUsb4v2) {
					ver = "USB4 / TB4/5";
					speed = "USB4 / Thunderbolt 4/5 (up to 40-80 Gbps; 20 Gbps if single-lane)";
					devCap = "USB4 / Thunderbolt (20-80 Gbps)";
				} else {
					ver = "USB4 / TB4";
					speed = "USB4 / Thunderbolt 4 (up to 40 Gbps; 20 Gbps if single-lane)";
					devCap = "USB4 / Thunderbolt 4 (up to 40 Gbps)";
				}
				ifaces = "Hub, USB4 Router";
				note = "Windows PnP does not expose live USB4 link rate (20/40/80 Gbps); check PCIe Tunnel entries for negotiated PCIe link speed.";
			}

			string loc = !string.IsNullOrEmpty(node.LocationInfo)
				? node.LocationInfo + " on " + hostLabel
				: "USB4 Domain on " + hostLabel;

			var info = new UsbPortInfo {
				Transport = transport,
				Product = node.FriendlyName ?? node.BusReportedDesc ?? node.DeviceDesc ?? "USB4 Device Router",
				DeviceName = node.Name,
				Manufacturer = node.Manufacturer,
				VidPid = vidPid,
				DeviceRevision = rev,
				Speed = speed,
				DeviceCapability = devCap,
				PortCapability = hostCap + " (Type-C)",
				UsbVersion = ver,
				Interfaces = ifaces,
				Note = note,
				IsHub = isHub,
				PortIsTypeC = true,
				PortUserConnectable = true,
				ConnectionStatus = node.ProblemCode == 0 ? "DeviceConnected" : "DeviceProblem (" + node.ProblemCode + ")",
				HubName = hostLabel,
				HubType = isRootRouter ? "USB4 Root Router" : (isTbt3 ? "Thunderbolt 3 Domain" : "USB4 Domain"),
				Location = loc,
				DriverKey = node.DriverKey,
				InstanceId = node.InstanceId
			};
			results.Add(info);
		}
	}

	// =========================================================================
	// PCIe Tunnel Enumeration over USB4 / Thunderbolt (Windows 11)
	// =========================================================================

	static readonly HashSet<string> KnownTunneledPcieRootPortIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
		// Intel Tiger Lake TBT PCIe Root Ports
		"8086:9A23", "8086:9A25", "8086:9A27", "8086:9A29",
		// Intel Alder Lake TBT PCIe Root Ports
		"8086:461F", "8086:462F", "8086:463F", "8086:466E",
		// Intel Raptor Lake TBT PCIe Root Ports
		"8086:A71F", "8086:A72F", "8086:A73F", "8086:A76E",
		// Intel Meteor Lake TBT PCIe Root Ports
		"8086:7EC4", "8086:7EC5", "8086:7EC6", "8086:7EC7",
		// Intel Lunar Lake TBT PCIe Root Ports
		"8086:A821", "8086:A822", "8086:A823", "8086:A824",
		// Intel Arrow Lake TBT PCIe Root Ports
		"8086:7721", "8086:7722", "8086:7723", "8086:7724",
		// Intel Barlow Ridge (TB5) / Maple Ridge (TB4) / Titan & Alpine Ridge (TB3) PCIe Bridges
		"8086:5781", "8086:5785", "8086:1136", "8086:1576", "8086:1578",
		"8086:15C0", "8086:15D3", "8086:15DA", "8086:15EA", "8086:15EC",
		// AMD USB4 PCIe Tunnel Root Ports
		"1022:14CD", "1022:14CE", "1022:14EE", "1022:14EF"
	};

	static bool IsPciBridge(PnpDeviceNode node) {
		if (!node.IsPci) return false;
		if (node.PciDeviceType == 8 || node.PciDeviceType == 9 || node.PciDeviceType == 10) return true;
		return node.PciBaseClass == 0x06 && node.PciSubClass == 0x04;
	}

	static List<PnpDeviceNode> FindTunneledPcieRootPorts(PnpSnapshot snap, Dictionary<string, PnpDeviceNode> hostRouters, Dictionary<string, PnpDeviceNode> rootPortHosts) {
		var candidates = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		foreach (PnpDeviceNode node in snap.AllNodes) {
			if (!node.IsPci || string.IsNullOrEmpty(node.InstanceId)) continue;
			if (!IsPciBridge(node)) continue;

			bool isTunneled = !string.IsNullOrEmpty(node.PciUsbHostRouterName) ||
							  node.PciUsbComponentRelation ||
							  node.PciUsbDvsecPortType != 0 ||
							  HasUsb4PowerRelation(node, hostRouters);

			if (!isTunneled) {
				string vidPid = ExtractVidPid(node.InstanceId, node.HardwareIds);
				if (vidPid != null && KnownTunneledPcieRootPortIds.Contains(vidPid)) isTunneled = true;
			}

			if (isTunneled) candidates.Add(node.InstanceId);
		}

		// Discrete USB4 / Thunderbolt controllers (e.g. ASMedia ASM4242, Intel Alpine/Titan/Maple/Barlow Ridge)
		// expose a PCIe switch where one Downstream Switch Port hosts Usb4HostRouter and sibling Downstream Switch
		// Ports carry the PCIe tunnels (and typically do not set UsbHostRouterName or PowerRelations).
		foreach (PnpDeviceNode host in hostRouters.Values) {
			if (!host.IsPci || string.IsNullOrEmpty(host.Parent)) continue;
			PnpDeviceNode dsp, usp;
			if (!snap.ByInstanceId.TryGetValue(host.Parent, out dsp) || !dsp.IsPci || dsp.PciDeviceType != 10) continue;
			if (string.IsNullOrEmpty(dsp.Parent)) continue;
			if (!snap.ByInstanceId.TryGetValue(dsp.Parent, out usp) || !usp.IsPci || usp.PciDeviceType != 9) continue;
			if (usp.Children == null) continue;

			string uspVidPid = ExtractVidPid(usp.InstanceId, usp.HardwareIds);
			string uspVid = (uspVidPid != null && uspVidPid.Length >= 4) ? uspVidPid.Substring(0, 4) : null;

			foreach (string sibId in usp.Children) {
				if (sibId.Equals(dsp.InstanceId, StringComparison.OrdinalIgnoreCase)) continue;
				PnpDeviceNode sib;
				if (!snap.ByInstanceId.TryGetValue(sibId, out sib) || !sib.IsPci || !IsPciBridge(sib)) continue;

				// Skip a sibling port that only hosts the controller's own built-in xHCI USB controller
				bool isInternalUsbPort = false;
				if (sib.Children != null && sib.Children.Length > 0 && uspVid != null) {
					bool sawPciChild = false;
					isInternalUsbPort = true;
					foreach (string cid in sib.Children) {
						PnpDeviceNode c;
						if (!snap.ByInstanceId.TryGetValue(cid, out c) || !c.IsPci) continue;
						sawPciChild = true;
						string cVidPid = ExtractVidPid(c.InstanceId, c.HardwareIds);
						bool sameVendorUsb = c.PciBaseClass == 0x0C && c.PciSubClass == 0x03 &&
											 cVidPid != null && cVidPid.StartsWith(uspVid, StringComparison.OrdinalIgnoreCase);
						if (!sameVendorUsb) { isInternalUsbPort = false; break; }
					}
					if (!sawPciChild) isInternalUsbPort = false;
				}
				if (isInternalUsbPort) continue;

				candidates.Add(sib.InstanceId);
				if (!rootPortHosts.ContainsKey(sib.InstanceId)) rootPortHosts[sib.InstanceId] = host;
			}
		}

		// Keep only the topmost tunneled root ports (skip bridges whose ancestor is already a tunneled root port)
		var roots = new List<PnpDeviceNode>();
		foreach (string id in candidates) {
			PnpDeviceNode node = snap.ByInstanceId[id];
			bool hasTunneledAncestor = false;
			string p = node.Parent;
			for (int depth = 0; depth < 10 && !string.IsNullOrEmpty(p); depth++) {
				if (candidates.Contains(p)) { hasTunneledAncestor = true; break; }
				PnpDeviceNode pn;
				if (!snap.ByInstanceId.TryGetValue(p, out pn)) break;
				p = pn.Parent;
			}
			if (!hasTunneledAncestor) roots.Add(node);
		}
		return roots;
	}

	static HashSet<string> BuildTunneledPciSet(PnpSnapshot snap, List<PnpDeviceNode> tunneledRootPorts) {
		var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		var queue = new Queue<PnpDeviceNode>();
		foreach (PnpDeviceNode r in tunneledRootPorts) {
			if (set.Add(r.InstanceId)) queue.Enqueue(r);
		}
		while (queue.Count > 0) {
			PnpDeviceNode cur = queue.Dequeue();
			if (cur.Children == null) continue;
			foreach (string childId in cur.Children) {
				PnpDeviceNode child;
				if (snap.ByInstanceId.TryGetValue(childId, out child) && child.IsPci && set.Add(child.InstanceId)) {
					queue.Enqueue(child);
				}
			}
		}
		return set;
	}

	static double PciePerLaneEffectiveGbps(uint gen) {
		switch (gen) {
			case 1: return 2.0;	  // 2.5 GT/s, 8b/10b
			case 2: return 4.0;	  // 5.0 GT/s, 8b/10b
			case 3: return 7.877;	// 8.0 GT/s, 128b/130b
			case 4: return 15.754;   // 16.0 GT/s, 128b/130b
			case 5: return 31.508;   // 32.0 GT/s, 128b/130b
			case 6: return 60.5;	 // 64.0 GT/s, PAM4 FLIT
			default: return 0.0;
		}
	}

	static string FormatPcieLink(uint gen, uint width) {
		if (gen == 0 && width == 0) return null;
		string gStr = gen > 0 ? ("PCIe " + gen + ".0") : "PCIe";
		string wStr = width > 0 ? (" x" + width) : "";
		double gbps = (gen > 0 && width > 0) ? PciePerLaneEffectiveGbps(gen) * width : 0;
		if (gbps > 0) {
			return string.Format(CultureInfo.InvariantCulture, "{0}{1} (~{2:0.0} Gbps)", gStr, wStr, gbps);
		}
		return gStr + wStr;
	}

	static string PciClassName(uint baseClass, uint subClass, uint progIf) {
		switch (baseClass) {
			case 0x01:
				if (subClass == 0x08) return "Mass Storage (NVMe)";
				if (subClass == 0x06) return "Mass Storage (SATA)";
				if (subClass == 0x04) return "Mass Storage (RAID)";
				return "Mass Storage (PCIe)";
			case 0x02:
				if (subClass == 0x00) return "Network (Ethernet)";
				if (subClass == 0x80) return "Network (Wireless)";
				return "Network (PCIe)";
			case 0x03: return "Display (GPU)";
			case 0x04:
				if (subClass == 0x00) return "Video";
				if (subClass == 0x01 || subClass == 0x03) return "Audio";
				return "Multimedia";
			case 0x06:
				if (subClass == 0x04) return "Hub (PCIe Bridge)";
				return "Bridge";
			case 0x08:
				if (subClass == 0x05) return "SD Host Controller";
				return "System Peripheral";
			case 0x0C:
				if (subClass == 0x03 && progIf == 0x30) return "Hub (USB 3.x xHCI Controller)";
				if (subClass == 0x03 && progIf == 0x40) return "USB4 Host Router";
				if (subClass == 0x03) return "USB Host Controller";
				return "Serial Bus Controller";
			default:
				return string.Format(CultureInfo.InvariantCulture, "PCIe (Class 0x{0:X2}/0x{1:X2})", baseClass, subClass);
		}
	}

	static string ResolveTunnelHostLabel(PnpSnapshot snap, PnpDeviceNode rootPort, Dictionary<string, PnpDeviceNode> hostRouters, Dictionary<string, PnpDeviceNode> rootPortHosts) {
		PnpDeviceNode mappedHost;
		if (rootPortHosts != null && rootPortHosts.TryGetValue(rootPort.InstanceId, out mappedHost)) {
			return FormatNodeLabel(mappedHost);
		}
		if (!string.IsNullOrEmpty(rootPort.PciUsbHostRouterName)) return rootPort.PciUsbHostRouterName;
		if (rootPort.PowerRelations != null) {
			foreach (string rel in rootPort.PowerRelations) {
				PnpDeviceNode h;
				if (hostRouters.TryGetValue(rel, out h)) return FormatNodeLabel(h);
				if (snap.ByInstanceId.TryGetValue(rel, out h)) return FormatNodeLabel(h);
			}
		}
		return FormatNodeLabel(rootPort);
	}

	static void EnumeratePcieTunnels(PnpSnapshot snap, Dictionary<string, PnpDeviceNode> hostRouters, Dictionary<string, PnpDeviceNode> rootPortHosts, List<PnpDeviceNode> tunneledRootPorts, List<UsbPortInfo> results, bool includeEmpty) {
		var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

		foreach (PnpDeviceNode rootPort in tunneledRootPorts) {
			string hostLabel = ResolveTunnelHostLabel(snap, rootPort, hostRouters, rootPortHosts);
			string rootMaxStr = FormatPcieLink(rootPort.PciMaxLinkSpeed, rootPort.PciMaxLinkWidth);
			string portCap = rootMaxStr != null ? ("PCIe Tunnel (up to " + rootMaxStr + ")") : "PCIe Tunnel (Type-C)";

			// Gather direct PCI children under this tunneled root port
			var pciChildren = new List<PnpDeviceNode>();
			if (rootPort.Children != null) {
				foreach (string cid in rootPort.Children) {
					PnpDeviceNode child;
					if (snap.ByInstanceId.TryGetValue(cid, out child) && child.IsPci) pciChildren.Add(child);
				}
			}

			if (pciChildren.Count == 0) {
				if (includeEmpty) {
					results.Add(new UsbPortInfo {
						Transport = "PCIe Tunnel",
						ConnectionStatus = "NoDeviceConnected",
						PortCapability = portCap,
						PortIsTypeC = true,
						PortUserConnectable = true,
						HubName = hostLabel,
						HubType = "USB4/TB PCIe Tunnel",
						Location = "PCIe Tunnel Root Port [" + (rootPort.LocationInfo ?? rootPort.InstanceId) + "] via " + hostLabel,
						InstanceId = rootPort.InstanceId,
						DriverKey = rootPort.DriverKey
					});
				}
				continue;
			}

			foreach (PnpDeviceNode child in pciChildren) {
				WalkTunneledPciSubtree(snap, child, rootPort, hostLabel, portCap, visited, results);
			}
		}
	}

	static void WalkTunneledPciSubtree(
		PnpSnapshot snap,
		PnpDeviceNode node,
		PnpDeviceNode rootPort,
		string hostLabel,
		string portCap,
		HashSet<string> visited,
		List<UsbPortInfo> results) {

		if (!visited.Add(node.InstanceId)) return;

		bool isBridge = IsPciBridge(node);
		uint curSpeed = node.PciCurrentLinkSpeed;
		uint curWidth = node.PciCurrentLinkWidth;
		uint maxSpeed = node.PciMaxLinkSpeed;
		uint maxWidth = node.PciMaxLinkWidth;

		// If endpoint reports 0 (e.g. D3 runtime suspend or bridge quirk), check its immediate parent bridge
		if (curSpeed == 0 && !string.IsNullOrEmpty(node.Parent)) {
			PnpDeviceNode parent;
			if (snap.ByInstanceId.TryGetValue(node.Parent, out parent) && parent.IsPci && parent.PciCurrentLinkSpeed > 0) {
				curSpeed = parent.PciCurrentLinkSpeed;
				curWidth = parent.PciCurrentLinkWidth;
			}
		}

		string curStr = FormatPcieLink(curSpeed, curWidth);
		string maxStr = FormatPcieLink(maxSpeed, maxWidth);
		string pcieSummary = null;
		if (curStr != null && maxStr != null) pcieSummary = curStr + " (max " + maxStr + ")";
		else pcieSummary = curStr ?? maxStr;

		string note = null;
		if (!isBridge && curSpeed > 0 && maxSpeed > 0 && (curSpeed < maxSpeed || (maxWidth > 0 && curWidth > 0 && curWidth < maxWidth))) {
			uint effMaxSpeed = (rootPort.PciMaxLinkSpeed > 0) ? Math.Min(maxSpeed, rootPort.PciMaxLinkSpeed) : maxSpeed;
			uint effMaxWidth = (rootPort.PciMaxLinkWidth > 0) ? Math.Min(maxWidth, rootPort.PciMaxLinkWidth) : maxWidth;
			if (curSpeed < effMaxSpeed || (effMaxWidth > 0 && curWidth < effMaxWidth)) {
				note = "Tunneled PCIe link (" + curStr + ") is below both device max (" + maxStr + ") and tunnel capability - check cable, dock, or power state.";
			} else {
				note = "Tunneled PCIe link (" + curStr + ") is below device max (" + maxStr + ") - capped by USB4/Thunderbolt PCIe tunnel.";
			}
		}

		string loc = "PCIe Tunnel via " + hostLabel;
		if (!string.IsNullOrEmpty(node.LocationInfo)) loc += " (" + node.LocationInfo + ")";

		string product = ResolvePciProductName(snap, node, isBridge);
		string vidPid = ExtractVidPid(node.InstanceId, node.HardwareIds);
		string manufacturer = ResolvePciManufacturer(node.Manufacturer, vidPid);

		results.Add(new UsbPortInfo {
			Transport = "PCIe Tunnel",
			Product = product,
			DeviceName = node.Name,
			Manufacturer = manufacturer,
			VidPid = vidPid,
			DeviceRevision = ExtractRevision(node.InstanceId, node.HardwareIds),
			Speed = curStr ?? "PCIe Tunnel (link speed unavailable / suspended)",
			DeviceCapability = maxStr ?? "PCIe",
			PortCapability = portCap,
			PcieLink = pcieSummary,
			UsbVersion = curSpeed > 0 ? ("PCIe " + curSpeed + ".0") : "PCIe",
			Interfaces = PciClassName(node.PciBaseClass, node.PciSubClass, node.PciProgIf),
			Note = note,
			IsHub = isBridge,
			PortIsTypeC = true,
			PortUserConnectable = true,
			ConnectionStatus = node.ProblemCode == 0 ? "DeviceConnected" : "DeviceProblem (" + node.ProblemCode + ")",
			HubName = hostLabel,
			HubType = "USB4/TB PCIe Tunnel",
			Location = loc,
			DriverKey = node.DriverKey,
			InstanceId = node.InstanceId
		});

		if (node.Children != null) {
			foreach (string cid in node.Children) {
				PnpDeviceNode child;
				if (snap.ByInstanceId.TryGetValue(cid, out child) && child.IsPci) {
					WalkTunneledPciSubtree(snap, child, rootPort, hostLabel, portCap, visited, results);
				}
			}
		}
	}

	static readonly Dictionary<string, string> PciVendorNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
		{ "144D", "Samsung" },
		{ "1344", "Micron" },
		{ "C0A9", "Crucial / Micron" },
		{ "15B7", "SanDisk / Western Digital" },
		{ "1B96", "Western Digital" },
		{ "1C5C", "SK hynix" },
		{ "1E0F", "KIOXIA" },
		{ "1179", "Toshiba / KIOXIA" },
		{ "1987", "Phison" },
		{ "126F", "Silicon Motion" },
		{ "2646", "Kingston" },
		{ "1CC1", "ADATA" },
		{ "1D97", "Lexar" },
		{ "1E4B", "MAXIO" },
		{ "1E49", "YMTC" },
		{ "1028", "Dell" },
		{ "103C", "HP" },
		{ "17AA", "Lenovo" },
		{ "8086", "Intel" },
		{ "1022", "AMD" },
		{ "1002", "AMD" },
		{ "10DE", "NVIDIA" },
		{ "10EC", "Realtek" },
		{ "1D6A", "Marvell / Aquantia" },
		{ "1B4B", "Marvell" },
		{ "14E4", "Broadcom" },
		{ "15B3", "NVIDIA / Mellanox" },
		{ "1B21", "ASMedia" },
		{ "1106", "VIA" },
		{ "1912", "Renesas" },
		{ "1B73", "Fresco Logic" },
		{ "17A0", "Genesys Logic" },
		{ "104C", "Texas Instruments" },
		{ "1217", "O2 Micro" },
		{ "10B5", "PLX / Broadcom" }
	};

	static string ResolvePciManufacturer(string rawMfr, string vidPid) {
		bool isGeneric = string.IsNullOrEmpty(rawMfr) ||
			rawMfr.StartsWith("(", StringComparison.Ordinal) ||
			rawMfr.StartsWith("Standard ", StringComparison.OrdinalIgnoreCase) ||
			rawMfr.StartsWith("Generic ", StringComparison.OrdinalIgnoreCase);
		if (isGeneric && !string.IsNullOrEmpty(vidPid) && vidPid.Length >= 4) {
			string vendor;
			if (PciVendorNames.TryGetValue(vidPid.Substring(0, 4), out vendor)) return vendor;
		}
		return rawMfr;
	}

	static string ResolvePciProductName(PnpSnapshot snap, PnpDeviceNode node, bool isBridge) {
		if (!isBridge && node.Children != null &&
			(node.PciBaseClass == 0x01 || (node.PciBaseClass == 0x08 && node.PciSubClass == 0x05) || string.IsNullOrEmpty(node.FriendlyName))) {
			var names = new List<string>();
			foreach (string cid in node.Children) {
				PnpDeviceNode child;
				if (!snap.ByInstanceId.TryGetValue(cid, out child) || child.IsPci) continue;
				if (!string.IsNullOrEmpty(child.FriendlyName) && !names.Contains(child.FriendlyName)) {
					names.Add(child.FriendlyName);
				}
			}
			if (names.Count > 0) return string.Join(", ", names.ToArray());
		}
		return node.FriendlyName ?? node.DeviceDesc ?? node.BusReportedDesc ?? node.InstanceId;
	}

	static byte[] GetDescriptor(SafeFileHandle h, int port, int type, int index, int lang, int length) {
		// USB_DESCRIPTOR_REQUEST: ConnectionIndex(4) + SetupPacket(8) + Data[]
		byte[] buf = new byte[12 + length];
		BitConverter.GetBytes(port).CopyTo(buf, 0);
		buf[4] = 0x80;			   // bmRequest: device-to-host, standard, device
		buf[5] = 6;				  // GET_DESCRIPTOR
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
	Product, Manufacturer, VidPid, Transport, Speed, DeviceCapability, PortCapability, UsbVersion, Interfaces, MaxPower_mA, Location, Note `
	-Force

# Normalise interface patterns: drop spaces so 'MassStorage' matches 'Mass Storage (UAS)' and 'Mass Storage (NVMe)'
$interfacePatterns = @($Interface | Where-Object { $_ } | ForEach-Object {
		$p = $_ -replace '\s', ''
		if ($p -notmatch '[\*\?]') { $p = "$p*" }
		$p
	})
$transportPatterns = @($Transport | Where-Object { $_ } | ForEach-Object {
		$p = $_ -replace '\s', ''
		if ($p -eq 'Thunderbolt') { $p = 'Thunderbolt*' }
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

function Test-UsbTransport($d) {
	if (-not $transportPatterns) { return $true }
	if (-not $d.Transport) { return $false }
	$t = $d.Transport -replace '\s', ''
	foreach ($p in $transportPatterns) {
		if ($p -match '[\*\?]') {
			if ($t -like $p) { return $true }
		} else {
			if ($t -eq $p) { return $true }
		}
	}
	return $false
}

function Get-UsbPorts {
	[UsbSpeedProbe]::Enumerate([bool]$IncludeEmptyPorts) |
	Where-Object { ($showHubs -or -not $_.IsHub) -and (Test-UsbInterface $_) -and (Test-UsbTransport $_) }
}

function Get-UsbKey($d) { "$($d.Transport)|$($d.HubDevicePath)|$($d.Port)|$($d.InstanceId)|$($d.VidPid)|$($d.SerialNumber)" }

if (-not $Watch) {
	Get-UsbPorts
	return
}

$known = @{}
Get-UsbPorts | Where-Object ConnectionStatus -EQ 'DeviceConnected' | ForEach-Object { $known[(Get-UsbKey $_)] = $_ }
Write-Host "Watching for USB devices ($($known.Count) already connected). Plug one in; Ctrl+C to stop." -ForegroundColor Cyan

while ($true) {
	Start-Sleep -Milliseconds ([int]($IntervalSeconds * 1000))
	$current = @{}
	Get-UsbPorts | Where-Object ConnectionStatus -NE 'NoDeviceConnected' | ForEach-Object { $current[(Get-UsbKey $_)] = $_ }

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
