using System;
using PPA.Core.Abstraction;
using PPA.Core.Configuration;
using PPA.Logging;

namespace PPA.Adapter.WPS
{
	/// <summary>
	/// WPS 应用程序上下文实现。
	/// _app 为宿主 OnConnection 传入的原生 Application RCW（非本类创建），
	/// 属宿主所有，本类不得 Release；文档对象一律「活取」不缓存。
	/// 实现 IDisposable 仅为与容器释放流程对齐，当前无自有资源需要清理。
	/// </summary>
	public class WPSContext : IApplicationContext, IDisposable
	{
		private readonly dynamic _app;
		private readonly float _slideWidthFallback;
		private readonly float _slideHeightFallback;

		public WPSContext(dynamic app,
			float slideWidthFallback = PpaConfigTemplateFallbacks.SlideWidthFallback,
			float slideHeightFallback = PpaConfigTemplateFallbacks.SlideHeightFallback)
		{
			_app = app;
			_slideWidthFallback = slideWidthFallback > 0 ? slideWidthFallback : PpaConfigTemplateFallbacks.SlideWidthFallback;
			_slideHeightFallback = slideHeightFallback > 0 ? slideHeightFallback : PpaConfigTemplateFallbacks.SlideHeightFallback;
		}

		public PlatformType Platform => PlatformType.WPS;

		public IPresentationContext ActivePresentation
		{
			get
			{
				try
				{
					dynamic pres = _app?.ActivePresentation;
					return pres != null ? new WPSPresentationContext(pres, _slideWidthFallback, _slideHeightFallback) : null;
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "WPSContext.ActivePresentation");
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
					dynamic window = _app?.ActiveWindow;
					return window != null ? new WPSWindowContext(window) : null;
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "WPSContext.ActiveWindow");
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
					dynamic selection = _app?.ActiveWindow?.Selection;
					return selection != null ? new WPSSelectionContext(selection) : null;
				}
				catch (Exception ex)
				{
					AdapterDiagnostics.Catch(ex, "WPSContext.Selection");
					return null;
				}
			}
		}

		public bool IsFeatureSupported(Feature feature)
		{
			// WPS 支持大部分功能，但某些高级功能可能受限
			switch (feature)
			{
				case Feature.TableBasic:
				case Feature.ShapeAlignment:
				case Feature.ShapeBatch:
				case Feature.UndoRedo:
					return true;

				case Feature.TableAdvancedBorder:
				case Feature.Chart:
				case Feature.ChartAdvanced:
				case Feature.TextAdvanced:
					return true; // 基本支持，但可能有差异

				default:
					return false;
			}
		}

		public object NativeApplication => _app;

		/// <summary>
		/// 获取 WPS Application 动态对象
		/// </summary>
		public dynamic Application => _app;

		/// <summary>
		/// 获取应用程序名称
		/// </summary>
		public string ApplicationName
		{
			get
			{
				try { return _app?.Name; }
				catch (Exception ex) { AdapterDiagnostics.Catch(ex, "WPSContext.ApplicationName"); return "WPS 演示"; }
			}
		}

		/// <summary>
		/// 获取应用程序版本
		/// </summary>
		public string Version
		{
			get
			{
				try { return _app?.Version; }
				catch (Exception ex) { AdapterDiagnostics.Catch(ex, "WPSContext.Version"); return "Unknown"; }
			}
		}

		public void Dispose()
		{
			// _app 为宿主原生的 Application RCW，非本类创建，不能 Release/Dispose，
			// 否则会破坏宿主自身的引用计数。文档对象亦是活取无缓存，
			// 因此当前无自有非托管资源需要在此显式释放（保留 readonly 语义）。
		}
	}
}
