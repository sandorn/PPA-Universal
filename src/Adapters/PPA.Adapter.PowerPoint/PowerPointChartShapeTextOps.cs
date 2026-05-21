using System;
using PPA.Core.Abstraction;
using PPA.Logging;
using NETOP = NetOffice.PowerPointApi;
using OFFICE = NetOffice.OfficeApi.Enums;

namespace PPA.Adapter.PowerPoint
{
	/// <summary>
	/// PowerPoint 图表上字体设置（NetOffice + dynamic 兼容多类 Chart 字体对象）。
	/// </summary>
	public class PowerPointChartShapeTextOps : IChartShapeTextOperations
	{
		private readonly ILogger _logger;

		public PowerPointChartShapeTextOps(ILogger logger = null)
		{
			_logger = logger ?? NullLogger.Instance;
		}
		public void ApplyChartFonts(object nativeShape, FontStyle primaryFont, FontStyle legendFont)
		{
			var netShape = nativeShape as NETOP.Shape;
			if (netShape?.Chart == null) return;

			var chart = netShape.Chart;

			if (chart.HasTitle && chart.ChartTitle != null)
				ApplyFontToPowerPoint(chart.ChartTitle.Font, primaryFont);

			if (chart.HasLegend && chart.Legend != null)
				ApplyFontToPowerPoint(chart.Legend.Font, legendFont);

			try
			{
				var axes = chart.Axes();
				if (axes != null)
				{
					dynamic axesCollection = axes;
					if (axesCollection != null)
					{
						int count = axesCollection.Count ?? 0;
						for (int i = 1; i <= count; i++)
						{
							try
							{
								dynamic axis = axesCollection[i];
								if (axis?.TickLabels?.Font != null)
									ApplyFontToPowerPoint(axis.TickLabels.Font, primaryFont);
							}
							catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 轴处理失败: {ex.Message}"); }
						}
					}
				}
			}
			catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 坐标轴处理失败: {ex.Message}"); }

			try
			{
				var seriesCollection = chart.SeriesCollection();
				if (seriesCollection != null)
				{
					dynamic seriesColl = seriesCollection;
					if (seriesColl != null)
					{
						int count = seriesColl.Count ?? 0;
						for (int i = 1; i <= count; i++)
						{
							try
							{
								dynamic series = seriesColl[i];
								if (series?.DataLabels != null)
								{
									var labels = series.DataLabels;
									if (labels.Font != null)
										ApplyFontToPowerPoint(labels.Font, primaryFont);
								}
							}
							catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 系列处理失败: {ex.Message}"); }
						}
					}
				}
			}
			catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 数据标签处理失败: {ex.Message}"); }
		}

		private void ApplyFontToPowerPoint(object font, FontStyle fontStyle)
		{
			if (font == null || fontStyle == null) return;

			try
			{
				dynamic f = font;

				if (!string.IsNullOrEmpty(fontStyle.Name))
				{
					try { f.Name = fontStyle.Name; } catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 操作失败: {ex.Message}"); }
				}
				if (!string.IsNullOrEmpty(fontStyle.NameFarEast))
				{
					try { f.NameFarEast = fontStyle.NameFarEast; } catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 操作失败: {ex.Message}"); }
				}
				if (fontStyle.Size > 0)
				{
					try { f.Size = fontStyle.Size; } catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 操作失败: {ex.Message}"); }
				}

				try
				{
					f.Bold = fontStyle.Bold ? OFFICE.MsoTriState.msoTrue : OFFICE.MsoTriState.msoFalse;
				}
				catch (Exception ex1)
				{
					_logger.LogDebug($"PowerPointChartShapeTextOps Bold 操作失败(重试普通模式): {ex1.Message}");
					try { f.Bold = fontStyle.Bold; } catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 操作失败: {ex.Message}"); }
				}

				if (fontStyle.ColorRgb.HasValue)
				{
					try { f.Fill.ForeColor.RGB = fontStyle.ColorRgb.Value; }
					catch (Exception ex1) { _logger.LogDebug($"PowerPointChartShapeTextOps Fill.ForeColor 失败(重试 Color): {ex1.Message}"); try { f.Color.RGB = fontStyle.ColorRgb.Value; } catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 操作失败: {ex.Message}"); } }
				}
				if (fontStyle.ThemeColorIndex.HasValue)
				{
					try
					{
						f.Fill.ForeColor.ObjectThemeColor =
							(OFFICE.MsoThemeColorIndex)fontStyle.ThemeColorIndex.Value;
					}
					catch (Exception ex1) { _logger.LogDebug($"PowerPointChartShapeTextOps Fill.ForeColor.ObjectThemeColor 失败(重试 Color): {ex1.Message}"); try { f.Color.ObjectThemeColor = fontStyle.ThemeColorIndex.Value; } catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 操作失败: {ex.Message}"); } }
				}
			}
			catch (Exception ex) { _logger.LogDebug($"PowerPointChartShapeTextOps 单项字体设置失败: {ex.Message}"); }
		}
	}
}
