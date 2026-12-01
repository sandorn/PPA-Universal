using System;
using System.Runtime.InteropServices;
using PPA.Logging;

namespace PPA.Adapter.WPS
{
	/// <summary>
	/// WPS COM 互操作辅助类
	/// </summary>
	public static class WPSHelper
	{
		/// <summary>
		/// WPS 演示的 ProgID 列表（按优先级排序）
		/// </summary>
		public static readonly string[] WPSProgIDs = new[]
		{
			"KWPP.Application",      // WPS 演示 (Kingsoft)
			"Wpp.Application",       // WPS 演示 (另一种 ProgID)
			"WPS.Application",       // WPS 通用
			"KPresentation.Application" // WPS 国际版
		};

		/// <summary>
		/// 检测 WPS 是否已安装
		/// </summary>
		public static bool IsWPSInstalled()
		{
			foreach (var progId in WPSProgIDs)
			{
				var type = Type.GetTypeFromProgID(progId);
				if (type != null) return true;
			}
			return false;
		}

		/// <summary>
		/// 获取可用的 WPS ProgID
		/// </summary>
		public static string GetAvailableProgID()
		{
			foreach (var progId in WPSProgIDs)
			{
				var type = Type.GetTypeFromProgID(progId);
				if (type != null) return progId;
			}
			return null;
		}

		/// <summary>
		/// 创建 WPS 应用程序实例
		/// </summary>
		public static dynamic CreateWPSApplication()
		{
			var progId = GetAvailableProgID();
			if (progId == null)
			{
				throw new InvalidOperationException("WPS 演示未安装或无法访问");
			}

			var type = Type.GetTypeFromProgID(progId);
			return Activator.CreateInstance(type);
		}

		/// <summary>
		/// 获取正在运行的 WPS 应用程序实例
		/// </summary>
		public static dynamic GetRunningWPSApplication()
		{
			foreach (var progId in WPSProgIDs)
			{
				try
				{
					return Marshal.GetActiveObject(progId);
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "WPSHelper.GetRunningWPSApplication");
					// 继续尝试下一个 ProgID
				}
			}
			return null;
		}

		/// <summary>
		/// 安全释放 COM 对象
		/// </summary>
		public static void SafeRelease(object comObject)
		{
			if (comObject != null && Marshal.IsComObject(comObject))
			{
				try
				{
					Marshal.ReleaseComObject(comObject);
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "WPSHelper.SafeRelease");
					// 忽略释放错误
				}
			}
		}

		/// <summary>
		/// COM 对象跟踪清理器 — 收集 dynamic COM 对象并在 Dispose 时逆序释放。
		/// 用法：using var cleanup = new ComCleanup(); shape = cleanup.Track(slide.Shapes.AddShape(...));
		/// </summary>
		public sealed class ComCleanup : IDisposable
		{
			private readonly System.Collections.Generic.List<object> _tracked = new System.Collections.Generic.List<object>();

			public T Track<T>(T comObject)
			{
				if (comObject != null && Marshal.IsComObject(comObject))
					_tracked.Add(comObject);
				return comObject;
			}

			public void Dispose()
			{
				for (int i = _tracked.Count - 1; i >= 0; i--)
					SafeRelease(_tracked[i]);
				_tracked.Clear();
			}
		}

		/// <summary>
		/// 检测给定的应用程序对象是否为 WPS
		/// </summary>
		public static bool IsWPSApplication(dynamic app)
		{
			if (app == null) return false;

			try
			{
				string name = app.Name;
				return name != null &&
					(name.Contains("WPS") ||
					 name.Contains("Kingsoft") ||
					 name.Contains("金山"));
			}
			catch (Exception ex)
			{
				AdapterDiagnostics.Catch(ex, "WPSHelper.IsWPSApplication");
				return false;
			}
		}

		/// <summary>
		/// 常用 MsoShapeType 值（WPS dynamic 调用 AddShape 时使用）
		/// </summary>
		public static class ShapeTypeId
		{
			public const int Rectangle = 1;         // msoShapeRectangle
			public const int RoundedRectangle = 5;  // msoShapeRoundedRectangle
			public const int Group = 6;             // msoGroup
			public const int TextBox = 17;          // msoTextBox
		}

		/// <summary>
		/// 常用 RGB 颜色常量
		/// </summary>
		public static class RgbColor
		{
			public const int White = 16777215;   // 0xFFFFFF
			public const int Black = 0x000000;
		}

		/// <summary>
		/// 获取 MsoTriState 等价值（用于 WPS）
		/// </summary>
		public static class TriState
		{
			public const int True = -1;      // msoTrue
			public const int False = 0;       // msoFalse
			public const int Mixed = -2;      // msoTriStateMixed
			public const int Toggle = -3;     // msoTriStateToggle
		}

		/// <summary>
		/// 边框类型常量（与 PpBorderType 保持一致）
		/// ppBorderTop = 1, ppBorderLeft = 2, ppBorderBottom = 3, ppBorderRight = 4
		/// </summary>
		public static class BorderType
		{
			public const int Top = 1;       // ppBorderTop
			public const int Left = 2;      // ppBorderLeft
			public const int Bottom = 3;    // ppBorderBottom
			public const int Right = 4;     // ppBorderRight
			public const int DiagonalDown = 5;
			public const int DiagonalUp = 6;
		}

		/// <summary>
		/// 线条样式常量
		/// </summary>
		public static class LineStyle
		{
			public const int Solid = 1;
			public const int Dash = 4;
			public const int RoundDot = 3;
			public const int DashDot = 5;
			public const int DashDotDot = 6;
		}
	}
}
