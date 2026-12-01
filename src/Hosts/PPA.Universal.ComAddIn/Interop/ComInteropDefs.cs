using System;
using System.Runtime.InteropServices;

// 手写 COM interop 定义，替代原 csproj 中经 GAC HintPath 引用的
// Extensibility.dll / office.dll（CI 机器无 Office，GAC 路径解析失败）。
// GUID、DispId、参数序列化与本机 Extensibility 7.0.3300 / Office 15.0.0.0
// PIA 反射导出逐一核对；属性集刻意与 PIA 保持一致（仅 ComImport+Guid，
// 不带 InterfaceTypeAttribute），保证 CCW/RCW 布局与原引用完全等价。

namespace Extensibility
{
	public enum ext_ConnectMode
	{
		ext_cm_AfterStartup = 0,
		ext_cm_Startup = 1,
		ext_cm_External = 2,
		ext_cm_CommandLine = 3,
		ext_cm_Solution = 4,
		ext_cm_UISetup = 5,
	}

	public enum ext_DisconnectMode
	{
		ext_dm_HostShutdown = 0,
		ext_dm_UserClosed = 1,
		ext_dm_UISetupComplete = 2,
		ext_dm_SolutionClosed = 3,
	}

	[ComImport]
	[Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
	public interface IDTExtensibility2
	{
		[DispId(1)]
		void OnConnection(
			[In][MarshalAs(UnmanagedType.IDispatch)] object application,
			[In] ext_ConnectMode connectMode,
			[In][MarshalAs(UnmanagedType.IDispatch)] object addInInst,
			[In][MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

		[DispId(2)]
		void OnDisconnection(
			[In] ext_DisconnectMode removeMode,
			[In][MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

		[DispId(3)]
		void OnAddInsUpdate([In][MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

		[DispId(4)]
		void OnStartupComplete([In][MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

		[DispId(5)]
		void OnBeginShutdown([In][MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
	}
}

namespace Microsoft.Office.Core
{
	[ComImport]
	[Guid("000C0395-0000-0000-C000-000000000046")]
	public interface IRibbonControl
	{
		[DispId(1)]
		string Id { get; }

		[DispId(2)]
		object Context { get; }

		[DispId(3)]
		string Tag { get; }
	}

	[ComImport]
	[Guid("000C0396-0000-0000-C000-000000000046")]
	public interface IRibbonExtensibility
	{
		[DispId(1)]
		string GetCustomUI([In][MarshalAs(UnmanagedType.BStr)] string ribbonId);
	}

	[ComImport]
	[Guid("000C03A7-0000-0000-C000-000000000046")]
	public interface IRibbonUI
	{
		[DispId(1)]
		void Invalidate();

		[DispId(2)]
		void InvalidateControl([In][MarshalAs(UnmanagedType.BStr)] string controlId);

		[DispId(3)]
		void InvalidateControlMso([In][MarshalAs(UnmanagedType.BStr)] string controlId);

		[DispId(4)]
		void ActivateTab([In][MarshalAs(UnmanagedType.BStr)] string controlId);

		[DispId(5)]
		void ActivateTabMso([In][MarshalAs(UnmanagedType.BStr)] string controlId);

		[DispId(6)]
		void ActivateTabQ(
			[In][MarshalAs(UnmanagedType.BStr)] string controlId,
			[In][MarshalAs(UnmanagedType.BStr)] string ns);
	}
}
