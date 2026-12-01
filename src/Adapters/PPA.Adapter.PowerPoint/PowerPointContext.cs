using System;
using PPA.Core.Abstraction;
using PPA.Core.Configuration;
using NETOP = NetOffice.PowerPointApi;
using PPA.Logging;

namespace PPA.Adapter.PowerPoint
{
	/// <summary>
	/// PowerPoint 应用程序上下文实现。
	/// 实现 <see cref="IDisposable"/>：本包装器由 AdapterFactory 基于宿主原生
	/// Application 创建，容器释放（卸载/禁用/重连）时必须释放 NetOffice 包装，
	/// 否则旧事件代理与内部引用会跨越会话存活。
	/// ActivePresentation 等成员一律「活取」，不缓存文档级 COM 对象，
	/// 故关闭/新建演示文稿后不会出现悬挂 RCW。
	/// </summary>
	public class PowerPointContext : IApplicationContext, IDisposable
	{
		private readonly NETOP.Application _netApp;
		private readonly object _nativeApp;
		private readonly float _slideWidthFallback;
		private readonly float _slideHeightFallback;
		private bool _disposed;

		public PowerPointContext(NETOP.Application netApp, object nativeApp = null,
			float slideWidthFallback = PpaConfigTemplateFallbacks.SlideWidthFallback,
			float slideHeightFallback = PpaConfigTemplateFallbacks.SlideHeightFallback)
		{
			_netApp = netApp;
			_nativeApp = nativeApp;
			_slideWidthFallback = slideWidthFallback > 0 ? slideWidthFallback : PpaConfigTemplateFallbacks.SlideWidthFallback;
			_slideHeightFallback = slideHeightFallback > 0 ? slideHeightFallback : PpaConfigTemplateFallbacks.SlideHeightFallback;
		}

		public PlatformType Platform => PlatformType.PowerPoint;

		public IPresentationContext ActivePresentation
		{
			get
			{
				try
				{
					var pres = _netApp?.ActivePresentation;
					return pres != null ? new PowerPointPresentationContext(pres, _slideWidthFallback, _slideHeightFallback) : null;
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "PowerPointContext.ActivePresentation");
					return null;
				}
			}
		}

		public IWindowContext ActiveWindow
		{
			get
			{
				try
				{
					var window = _netApp?.ActiveWindow;
					return window != null ? new PowerPointWindowContext(window) : null;
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "PowerPointContext.ActiveWindow");
					return null;
				}
			}
		}

		public ISelectionContext Selection
		{
			get
			{
				try
				{
					var selection = _netApp?.ActiveWindow?.Selection;
					return selection != null ? new PowerPointSelectionContext(selection) : null;
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "PowerPointContext.Selection");
					return null;
				}
			}
		}

		public bool IsFeatureSupported(Feature feature)
		{
			// PowerPoint 支持所有功能
			switch (feature)
			{
				case Feature.TableBasic:
				case Feature.TableAdvancedBorder:
				case Feature.Chart:
				case Feature.ChartAdvanced:
				case Feature.ShapeAlignment:
				case Feature.ShapeBatch:
				case Feature.TextAdvanced:
				case Feature.UndoRedo:
					return true;
				default:
					return false;
			}
		}

		public object NativeApplication => _nativeApp ?? (object)_netApp;

		/// <summary>
		/// 获取 NetOffice Application 实例
		/// </summary>
		public NETOP.Application NetApplication => _netApp;

		/// <summary>
		/// 获取原生 COM Application 实例
		/// </summary>
		public object NativeApp => _nativeApp;

		public void Dispose()
		{
			if (_disposed) return;
			_disposed = true;

			// 仅释放 NetOffice 包装器（解除其对原生对象的引用与事件代理）；
			// 原生 Application 属宿主进程所有，绝不释放。
			try { _netApp?.Dispose(); }
			catch (Exception ex) { AdapterDiagnostics.Catch(ex, "PowerPointContext.Dispose"); }
		}
	}
}
