using PPA.Business.Abstractions;
using PPA.Core.Abstraction;
using PPA.Core.Configuration;
using PPA.Logging;
using System;

namespace PPA.Business.Services
{
	/// <summary>
	/// 表格格式化服务实现。
	/// 性能约定：行数/列数在方法入口一次性读取并缓存为局部变量，
	/// 循环界不得直接访问 COM 属性（每次访问跨进程往返一次）。
	/// 语义约定：TableFormatOptions 的 ApplyBorders / ApplyFont / AutoNumberFormat /
	/// DecimalPlaces / NegativeTextColor / FinalRowBottomBorder 均真实生效。
	/// </summary>
	public class TableFormatService : ITableFormatService
	{
		private readonly ILogger _logger;
		private readonly ITableOperations _tableOps;
		private readonly PPAConfig _config;

		public TableFormatService(ILogger logger, ITableOperations tableOps, PPAConfig config)
		{
			_logger = logger ?? NullLogger.Instance;
			_tableOps = tableOps;
			_config = config;
		}

		public void FormatTable(ITableContext table, TableFormatOptions options = null)
		{
			if (table == null)
			{
				_logger.LogWarning("表格对象为空，跳过格式化");
				return;
			}

			options ??= new TableFormatOptions();
			// 行列数入口缓存：整轮格式化只跨 COM 各读一次
			int rowCount = table.RowCount;
			int columnCount = table.ColumnCount;

			_logger.LogInformation($"开始格式化表格，行数: {rowCount}, 列数: {columnCount}");

			try
			{
				// 应用表格样式（PowerPoint 上可使用 No Style，WPS 暂不生效）
				if (options.ApplyTableStyle && !string.IsNullOrEmpty(options.TableStyleId))
				{
					table.ApplyStyle(options.TableStyleId);
				}

				// 设置表格选项
				if (options.Settings != null)
				{
					table.SetTableOptions(
						options.Settings.FirstRow,
						options.Settings.FirstCol,
						options.Settings.LastRow,
						options.Settings.LastCol,
						options.Settings.HorizBanding,
						options.Settings.VertBanding
					);
				}

				// 格式化表头（行号与列号为 1 基）
				if (options.FormatHeader && options.HeaderStyle != null && rowCount > 0)
				{
					ApplyRowStyle(table, 1, columnCount, options.HeaderStyle, options, isDataRow: false);
				}

				// 格式化数据行（含隔行交替样式）
				if (options.FormatDataRows && options.DataRowStyle != null)
				{
					for (int row = 2; row <= rowCount; row++)
					{
						var style = (options.AlternateRowStyle != null && row % 2 == 0)
							? options.AlternateRowStyle
							: options.DataRowStyle;
						ApplyRowStyle(table, row, columnCount, style, options, isDataRow: true);
					}
				}

				// 再次强化表头下边框，避免部分平台被数据行顶部边框覆盖（仅在启用边框时）
				if (options.ApplyBorders && options.FormatHeader && options.HeaderStyle != null && rowCount > 0)
				{
					SetHeaderBottomBorder(table, columnCount, options.HeaderStyle);
				}

				// 末行下边框：FinalRowBottomBorder 优先，缺省回退表头边框样式
				if (options.ApplyBorders && options.FormatHeader && rowCount > 1)
				{
					var finalBorder = options.FinalRowBottomBorder
						?? options.HeaderStyle?.BottomBorder
						?? options.HeaderStyle?.TopBorder;
					if (finalBorder.HasValue)
					{
						SetRowBottomBorder(table, rowCount, columnCount, finalBorder.Value);
					}
				}

				_logger.LogInformation("表格格式化完成");
			}
			catch (System.Exception ex)
			{
				_logger.LogError($"格式化表格时出错: {ex.Message}", ex);
				throw;
			}
		}

		public void FormatTableAsThreeLine(ITableContext table)
		{
			if (table == null)
			{
				_logger.LogWarning("表格对象为空，无法应用三线表格式");
				return;
			}

			var options = CreateThreeLineOptions();
			var hasTableConfig = _config?.Table != null;
			_logger.LogInformation($"开始应用三线表格式（来自配置），是否存在 Table 配置: {hasTableConfig}");
			_logger.LogDebug($"三线表生效配置: 边框={options.ApplyBorders}, 字体={options.ApplyFont}, " +
				$"数字格式化={options.AutoNumberFormat}(保留{options.DecimalPlaces}位, 负色RGB={options.NegativeTextColor})");

			// WPS 中不再套用任何表格样式，仅依靠 ClearMenu + 三线表逻辑；
			// PowerPoint 中仍然可以通过 StyleId 套用一个“无样式、无网格”的基础样式。
			if (IsWpsTable(table))
			{
				options.ApplyTableStyle = false;
				options.TableStyleId = null;
			}

			FormatTable(table, options);
		}

		public void SetRowStyle(ITableContext table, int rowIndex, RowStyle style)
		{
			if (table == null || style == null || rowIndex < 1 || rowIndex > table.RowCount)
				return;

			// 独立调用入口：保持原「全量应用」语义（边框/字体/对齐/背景一律生效，不做数字格式化）
			var allOn = new TableFormatOptions { ApplyBorders = true, ApplyFont = true, AutoNumberFormat = false };
			ApplyRowStyle(table, rowIndex, table.ColumnCount, style, allOn, isDataRow: false);
		}

		/// <summary>
		/// 应用一行单元格样式；列数由调用方缓存传入，避免每行跨 COM 读取。
		/// ApplyBorders / ApplyFont / AutoNumberFormat 按 options 兑现。
		/// </summary>
		private void ApplyRowStyle(ITableContext table, int rowIndex, int columnCount, RowStyle style, TableFormatOptions options, bool isDataRow)
		{
			if (table == null || style == null || rowIndex < 1) return;

			var fontStyle = style.ToFontStyle();
			bool hasFont = !string.IsNullOrEmpty(fontStyle.Name) || fontStyle.Size > 0;
			bool applyBorders = options.ApplyBorders;
			bool applyFont = options.ApplyFont;
			bool numberFormat = isDataRow && options.AutoNumberFormat;

			for (int col = 1; col <= columnCount; col++)
			{
				var cell = table.GetCell(rowIndex, col);
				if (cell == null) continue;

				// 1. 清空现有边框
				if (applyBorders)
					cell.SetBorder(BorderEdge.All, BorderStyle.None);

				// 2. 清理背景色：统一隐藏背景，不再根据行样式配置颜色
				cell.SetBackgroundVisible(false);

				// 3. 设置字体
				if (applyFont && hasFont)
				{
					cell.SetFont(fontStyle);
				}

				// 4. 设置对齐
				if (style.Alignment.HasValue)
				{
					cell.SetAlignment(style.Alignment.Value);
				}

				// 5. 设置边框
				if (applyBorders)
				{
					if (style.TopBorder.HasValue) cell.SetBorder(BorderEdge.Top, style.TopBorder.Value);
					if (style.BottomBorder.HasValue) cell.SetBorder(BorderEdge.Bottom, style.BottomBorder.Value);
					if (style.LeftBorder.HasValue) cell.SetBorder(BorderEdge.Left, style.LeftBorder.Value);
					if (style.RightBorder.HasValue) cell.SetBorder(BorderEdge.Right, style.RightBorder.Value);
				}

				// 6. 数字格式化（仅数据行且开启时；负数改色在 ApplyNumberFormat 内
				//    再受 ApplyFont 门控）
				if (numberFormat)
				{
					ApplyNumberFormat(cell, fontStyle, options);
				}
			}
		}

		/// <summary>
		/// 单元格数字格式化：仅当整段文本是纯数字且格式化结果有变化时改写；
		/// 负数按配置的 NegativeTextColor（RGB）覆盖行字体颜色。单格失败跳过，不中断整表。
		/// </summary>
		private void ApplyNumberFormat(ICellContext cell, FontStyle rowFont, TableFormatOptions options)
		{
			try
			{
				var text = cell.Text;
				if (!TableNumberFormatter.TryFormat(text, options.DecimalPlaces, out var formatted, out var value))
					return;

				cell.Text = formatted;

				if (value < 0 && options.ApplyFont && options.NegativeTextColor >= 0)
				{
					cell.SetFont(new FontStyle
					{
						Name = rowFont.Name,
						NameFarEast = rowFont.NameFarEast,
						Size = rowFont.Size,
						Bold = rowFont.Bold,
						Italic = rowFont.Italic,
						ColorRgb = options.NegativeTextColor,
						ThemeColorIndex = null
					});
				}
			}
			catch (Exception ex)
			{
				_logger.LogDebug($"单元格数字格式化跳过: {ex.Message}");
			}
		}

		private bool IsWpsTable(ITableContext table)
		{
			if (table == null) return false;

			try
			{
				var native = table.NativeTable;
				if (native == null) return false;

				var type = native.GetType();
				var typeName = type.FullName ?? type.Name ?? string.Empty;

				if (string.IsNullOrEmpty(typeName)) return false;

				return typeName.IndexOf("WPS", StringComparison.OrdinalIgnoreCase) >= 0
					   || typeName.IndexOf("WPP", StringComparison.OrdinalIgnoreCase) >= 0
					   || typeName.IndexOf("Kingsoft", StringComparison.OrdinalIgnoreCase) >= 0;
			}
			catch
			{
				// 类型探测失败按非 WPS 处理，保持原有降级语义
				return false;
			}
		}

		private void SetHeaderBottomBorder(ITableContext table, int columnCount, RowStyle headerStyle)
		{
			if (table == null || headerStyle == null) return;
			var borderStyle = headerStyle.BottomBorder ?? headerStyle.TopBorder;
			if (!borderStyle.HasValue) return;

			for (int col = 1; col <= columnCount; col++)
			{
				var cell = table.GetCell(1, col);
				cell?.SetBorder(BorderEdge.Bottom, borderStyle.Value);
			}
		}

		private void SetRowBottomBorder(ITableContext table, int rowIndex, int columnCount, BorderStyle borderStyle)
		{
			if (table == null || rowIndex < 1) return;

			for (int col = 1; col <= columnCount; col++)
			{
				var cell = table.GetCell(rowIndex, col);
				if (cell != null)
				{
					cell.SetBorder(BorderEdge.Bottom, borderStyle);
				}
			}
		}

		public void DistributeColumnWidths(ITableContext table)
		{
			if (table == null) return;

			int columnCount = table.ColumnCount;
			if (columnCount == 0) return;

			float totalWidth = 0;
			for (int col = 1; col <= columnCount; col++)
			{
				totalWidth += table.GetColumnWidth(col);
			}

			float avgWidth = totalWidth / columnCount;
			for (int col = 1; col <= columnCount; col++)
			{
				table.SetColumnWidth(col, avgWidth);
			}
			_logger.LogInformation($"列宽已均匀分布: {avgWidth}");
		}

		public void DistributeRowHeights(ITableContext table)
		{
			if (table == null) return;

			int rowCount = table.RowCount;
			if (rowCount == 0) return;

			float totalHeight = 0;
			for (int row = 1; row <= rowCount; row++)
			{
				totalHeight += table.GetRowHeight(row);
			}

			float avgHeight = totalHeight / rowCount;
			for (int row = 1; row <= rowCount; row++)
			{
				table.SetRowHeight(row, avgHeight);
			}
			_logger.LogInformation($"行高已均匀分布: {avgHeight}");
		}

		private TableFormatOptions CreateThreeLineOptions()
		{
			var tableConfig = _config?.Table;

			if (tableConfig == null)
			{
				// 正常情况下不应发生：PPAConfig.LoadOrCreate 已保证解析失败时重写默认配置
				_logger.LogError("CreateThreeLineOptions: Table 配置为空，已跳过三线表参数构建。请检查 PPAConfig.xml 是否被手动破坏。");
				return new TableFormatOptions();
			}

			// 从配置映射 TableFormatOptions
			var headerFont = tableConfig.HeaderRowFont;
			var dataFont = tableConfig.DataRowFont;

			// 表格设置（可为空，使用默认 false）
			var settingsConfig = tableConfig.TableSettings;
			var settings = settingsConfig == null
				? new TableSettings()
				: new TableSettings
				{
					FirstRow = settingsConfig.FirstRow,
					FirstCol = settingsConfig.FirstCol,
					LastRow = settingsConfig.LastRow,
					LastCol = settingsConfig.LastCol,
					HorizBanding = settingsConfig.HorizBanding,
					VertBanding = settingsConfig.VertBanding
				};

			// 主题色：优先用配置的 *ColorIndex，没有就留空让底层用默认
			BorderStyle? headerBorder = null;
			if (tableConfig.HeaderRowBorderColorIndex.HasValue)
			{
				headerBorder = BorderStyle.SolidTheme(
					tableConfig.HeaderRowBorderColorIndex.Value,
					tableConfig.HeaderRowBorderWidth);
			}

			BorderStyle? dataTopBorder = null;
			if (tableConfig.DataRowBorderColorIndex.HasValue)
			{
				dataTopBorder = BorderStyle.SolidTheme(
					tableConfig.DataRowBorderColorIndex.Value,
					tableConfig.DataRowBorderWidth);
			}

			BorderStyle? finalRowBorder = null;
			if (tableConfig.FinalRowBorderColorIndex.HasValue)
			{
				finalRowBorder = BorderStyle.SolidTheme(
					tableConfig.FinalRowBorderColorIndex.Value,
					tableConfig.FinalRowBorderWidth);
			}

			// 三线表目前不绘制竖向边框，只保留三条横线
			var headerStyle = new RowStyle
			{
				FontName = headerFont?.Name,
				FontNameFarEast = headerFont?.NameFarEast,
				FontSize = headerFont?.Size,
				Bold = headerFont?.Bold,
				ThemeColorIndex = headerFont?.ThemeColorIndex,
				Alignment = TextAlignment.Center,
				TopBorder = headerBorder,
				BottomBorder = headerBorder,
				LeftBorder = BorderStyle.None,
				RightBorder = BorderStyle.None
			};

			var dataRowStyle = new RowStyle
			{
				FontName = dataFont?.Name,
				FontNameFarEast = dataFont?.NameFarEast,
				FontSize = dataFont?.Size,
				Bold = dataFont?.Bold,
				ThemeColorIndex = dataFont?.ThemeColorIndex,
				Alignment = TextAlignment.Center,
				TopBorder = dataTopBorder,
				BottomBorder = null,
				LeftBorder = BorderStyle.None,
				RightBorder = BorderStyle.None
			};

			var options = new TableFormatOptions
			{
				FormatHeader = true,
				FormatDataRows = true,
				ApplyBorders = true,
				ApplyFont = true,
				// 默认根据配置中的 StyleId 决定是否套用表格样式；
				// 具体是否执行由调用方（如 WPS 分支）再做覆盖。
				ApplyTableStyle = !string.IsNullOrEmpty(tableConfig.StyleId),
				TableStyleId = tableConfig.StyleId,
				Settings = settings,
				HeaderStyle = headerStyle,
				DataRowStyle = dataRowStyle,
				AutoNumberFormat = tableConfig.AutoNumberFormat,
				DecimalPlaces = tableConfig.DecimalPlaces,
				NegativeTextColor = tableConfig.NegativeTextColor,
				FinalRowBottomBorder = finalRowBorder ?? headerBorder
			};
			return options;
		}

		public void FormatTableFont(ITableContext table, FontStyle fontStyle = null)
		{
			if (table == null)
			{
				_logger.LogWarning("表格对象为空，跳过字体格式化");
				return;
			}

			FontStyle headerCellStyle;
			FontStyle dataCellStyle;
			if (fontStyle != null)
			{
				headerCellStyle = dataCellStyle = fontStyle;
				_logger.LogInformation($"格式化表格字体(统一): {fontStyle.Name}, 大小: {fontStyle.Size}");
			}
			else
			{
				var tableConfig = _config?.Table;
				// 首行用表头字体（与三线表一致，通常 Bold=true），其余行用数据行字体
				headerCellStyle = tableConfig?.HeaderRowFont?.ToFontStyle()
					?? tableConfig?.DataRowFont?.ToFontStyle()
					?? new FontConfig().ToFontStyle();
				dataCellStyle = tableConfig?.DataRowFont?.ToFontStyle()
					?? tableConfig?.HeaderRowFont?.ToFontStyle()
					?? new FontConfig().ToFontStyle();
				_logger.LogInformation(
					$"格式化表格字体(表头/数据): 表头 Bold={headerCellStyle.Bold}, 数据行 Bold={dataCellStyle.Bold}");
			}

			try
			{
				int rowCount = table.RowCount;
				int columnCount = table.ColumnCount;

				for (int row = 1; row <= rowCount; row++)
				{
					// 每行取一次字体对象，行内单元格共用（SetFont 为只读消费，无跨格状态）
					var src = row == 1 ? headerCellStyle : dataCellStyle;
					for (int col = 1; col <= columnCount; col++)
					{
						var cell = table.GetCell(row, col);
						if (cell != null)
						{
							cell.SetFont(src);
						}
					}
				}

				_logger.LogInformation("表格字体格式化完成");
			}
			catch (Exception ex)
			{
				_logger.LogError($"格式化表格字体失败: {ex.Message}", ex);
				throw;
			}
		}
	}
}
