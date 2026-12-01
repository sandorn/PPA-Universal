using System;
using System.Collections.Generic;
using System.Linq;
using PPA.Core.Abstraction;
using PPA.Logging;

namespace PPA.Adapter.WPS
{
	/// <summary>
	/// WPS 形状操作实现
	/// </summary>
	public class WPSShapeOps : IShapeOperations
	{
		private readonly ILogger _logger;

		public WPSShapeOps(ILogger logger = null)
		{
			_logger = logger ?? NullLogger.Instance;
		}
		public ShapeRect GetBounds(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return new ShapeRect();

			try
			{
				return new ShapeRect(
					(float)(dynShape.Left ?? 0),
					(float)(dynShape.Top ?? 0),
					(float)(dynShape.Width ?? 0),
					(float)(dynShape.Height ?? 0)
				);
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return new ShapeRect();
			}
		}

		public void SetBounds(object shape, ShapeRect bounds)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return;

			try
			{
				dynShape.Left = bounds.Left;
				dynShape.Top = bounds.Top;
				dynShape.Width = bounds.Width;
				dynShape.Height = bounds.Height;
			}
			catch (Exception ex) { _logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}"); }
		}

		public float GetRotation(object shape)
		{
			dynamic dynShape = shape;
			try { return (float)(dynShape?.Rotation ?? 0); }
			catch (Exception ex) { AdapterDiagnostics.Catch(ex, "WPSShapeOps.GetRotation"); return 0; }
		}

		public void SetRotation(object shape, float angle)
		{
			dynamic dynShape = shape;
			try { if (dynShape != null) dynShape.Rotation = angle; }
			catch (Exception ex) { _logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}"); }
		}

		public bool IsTable(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return false;

			try
			{
				int hasTable = dynShape.HasTable ?? 0;
				return hasTable == WPSHelper.TriState.True;
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return false;
			}
		}

		public bool IsChart(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return false;

			try
			{
				int hasChart = dynShape.HasChart ?? 0;
				return hasChart == WPSHelper.TriState.True;
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return false;
			}
		}

		public bool IsTextBox(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return false;

			try
			{
				int type = dynShape.Type ?? 0;
				return type == WPSHelper.ShapeTypeId.TextBox; // msoTextBox
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return false;
			}
		}

		public bool IsGroup(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return false;

			try
			{
				int type = dynShape.Type ?? 0;
				return type == WPSHelper.ShapeTypeId.Group; // msoGroup
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return false;
			}
		}

		public object CopyShape(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return null;

			try
			{
				dynShape.Copy();
				dynamic slide = dynShape.Parent;
				slide?.Shapes.Paste();
				int count = slide?.Shapes.Count ?? 0;
				return count > 0 ? slide.Shapes[count] : null;
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return null;
			}
		}

		public void DeleteShape(object shape)
		{
			dynamic dynShape = shape;
			try { dynShape?.Delete(); }
			catch (Exception ex) { _logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}"); }
		}

		public bool GetVisible(object shape)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return true;

			try
			{
				int visible = dynShape.Visible ?? WPSHelper.TriState.True;
				return visible == WPSHelper.TriState.True;
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return true;
			}
		}

		public void SetVisible(object shape, bool visible)
		{
			dynamic dynShape = shape;
			if (dynShape == null) return;

			try
			{
				dynShape.Visible = visible ? WPSHelper.TriState.True : WPSHelper.TriState.False;
			}
			catch (Exception ex) { _logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}"); }
		}

		public object CreateRectangle(ISlideContext slide, ShapeRect bounds)
		{
			if (slide?.NativeSlide == null) return null;

			try
			{
				dynamic netSlide = slide.NativeSlide;
				if (netSlide?.Shapes == null) return null;

				// WPS 创建矩形
				dynamic shape = netSlide.Shapes.AddShape(
					1, // msoShapeRectangle
					bounds.Left,
					bounds.Top,
					bounds.Width,
					bounds.Height);

				// 设置无边框
				shape.Line.Visible = WPSHelper.TriState.False;

				return shape;
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return null;
			}
		}

		public IShapeContext WrapShape(object nativeShape)
		{
			if (nativeShape == null) return null;
			return new WPSShapeContext(nativeShape);
		}

		public IEnumerable<object> GetGroupChildShapes(object groupShape)
		{
			if (groupShape == null || !IsGroup(groupShape))
				return Enumerable.Empty<object>();

			try
			{
				dynamic g = groupShape;
				int n = g.GroupItems?.Count ?? 0;
				var list = new List<object>();
				for (int i = 1; i <= n; i++)
					list.Add(g.GroupItems[i]);
				return list;
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"WPSShapeOps 操作失败: {ex.Message}");
				return Enumerable.Empty<object>();
			}
		}
	}
}
