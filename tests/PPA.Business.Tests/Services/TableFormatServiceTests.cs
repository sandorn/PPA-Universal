using System;
using System.IO;
using System.Linq;
using PPA.Business.Abstractions;
using PPA.Business.Services;
using PPA.Business.Tests.Fakes;
using PPA.Core.Abstraction;
using PPA.Core.Configuration;
using Xunit;

namespace PPA.Business.Tests.Services
{
	public sealed class TableFormatServiceTests : IDisposable
	{
		private readonly string _tempDir;
		private readonly RecordingLogger _logger = new RecordingLogger();

		public TableFormatServiceTests()
		{
			_tempDir = Path.Combine(Path.GetTempPath(), "PPATfsTests_" + Guid.NewGuid().ToString("N"));
			Directory.CreateDirectory(_tempDir);
		}

		public void Dispose()
		{
			try { Directory.Delete(_tempDir, true); } catch { }
		}

		private TableFormatService CreateService(PPAConfig config = null) =>
			new TableFormatService(_logger, null, config);

		private PPAConfig LoadConfig(string tableAttrs, string fonts = "")
		{
			var path = Path.Combine(_tempDir, Guid.NewGuid().ToString("N") + ".xml");
			var xml = "<PPAConfig><Table " + tableAttrs + ">" + fonts + "</Table></PPAConfig>";
			File.WriteAllText(path, xml);
			return PPAConfig.LoadOrCreate(path);
		}

		[Fact]
		public void FormatTable_ReadsRowCountColumnCount_AtMostTwice_Each()
		{
			var table = new FakeTableContext(4, 3);
			table.RowCountValue = 4;
			table.ColumnCountValue = 3;

			var options = new TableFormatOptions
			{
				HeaderStyle = new RowStyle { FontSize = 15, Alignment = TextAlignment.Center },
				DataRowStyle = new RowStyle { FontSize = 12 },
				AutoNumberFormat = false
			};

			CreateService().FormatTable(table, options);

			// 旧实现：每个循环/判断都跨 COM 读属性；新实现入口缓存后不再反复读
			Assert.True(table.Calls.Count(c => c == "RowCount") <= 2,
				"RowCount reads: " + table.Calls.Count(c => c == "RowCount"));
			Assert.True(table.Calls.Count(c => c == "ColumnCount") <= 2,
				"ColumnCount reads: " + table.Calls.Count(c => c == "ColumnCount"));
		}

		[Fact]
		public void FormatTable_CoversAllCells_OncePerCell()
		{
			var table = new FakeTableContext(3, 2);
			table.RowCountValue = 3;
			table.ColumnCountValue = 2;
			var options = new TableFormatOptions
			{
				HeaderStyle = new RowStyle { FontSize = 15 },
				DataRowStyle = new RowStyle { FontSize = 12 },
				AutoNumberFormat = false
			};

			CreateService().FormatTable(table, options);

			// 每个单元格至少被样式化一次；表头底线/末行底线强化会重复取格，属预期
			for (int r = 1; r <= 3; r++)
				for (int c = 1; c <= 2; c++)
					Assert.True(table.Calls.Count(x => x == $"GetCell({r},{c})") >= 1,
						$"cell ({r},{c}) never styled");
		}

		[Fact]
		public void ApplyBorders_True_ClearsAllBorder_First()
		{
			var table = new FakeTableContext(2, 2);
			var style = new RowStyle { TopBorder = BorderStyle.SolidTheme(13, 1.75f) };
			var options = new TableFormatOptions
			{
				HeaderStyle = style,
				FormatDataRows = false,
				ApplyBorders = true,
				AutoNumberFormat = false
			};

			CreateService().FormatTable(table, options);

			var calls = table.Cell(1, 1).Calls;
			Assert.StartsWith("SetBorder(All,none)", calls[0]);
			Assert.Contains("SetBorder(Top,on)", calls);
		}

		[Fact]
		public void ApplyBorders_False_SkipsAllBorderCalls_KeepsBackground()
		{
			var table = new FakeTableContext(2, 2);
			var style = new RowStyle { TopBorder = BorderStyle.SolidTheme(13, 1.75f) };
			var options = new TableFormatOptions
			{
				HeaderStyle = style,
				FormatDataRows = false,
				ApplyBorders = false,
				AutoNumberFormat = false
			};

			CreateService().FormatTable(table, options);

			var calls = table.Cell(1, 1).Calls;
			Assert.DoesNotContain(calls, c => c.StartsWith("SetBorder"));
			Assert.Contains("SetBackgroundVisible(False)", calls);
		}

		[Fact]
		public void ApplyFont_False_SkipsFontCalls()
		{
			var table = new FakeTableContext(2, 2);
			var style = new RowStyle { FontName = "等线", FontSize = 15 };
			var options = new TableFormatOptions
			{
				HeaderStyle = style,
				FormatDataRows = false,
				ApplyFont = false,
				AutoNumberFormat = false
			};

			CreateService().FormatTable(table, options);

			Assert.DoesNotContain(table.Cell(1, 1).Calls, c => c.StartsWith("Font("));
		}

		[Fact]
		public void AutoNumberFormat_FormatsDataRows_ButNotHeader()
		{
			var table = new FakeTableContext(2, 1, (r, c) => "12.345");
			var options = new TableFormatOptions
			{
				HeaderStyle = new RowStyle { FontSize = 15 },
				DataRowStyle = new RowStyle { FontSize = 12 },
				AutoNumberFormat = true,
				DecimalPlaces = 2
			};

			CreateService().FormatTable(table, options);

			Assert.Equal("12.345", table.Cell(1, 1).Text);  // 表头不动
			Assert.Equal("12.35", table.Cell(2, 1).Text);   // 数据行格式化（四舍五入离零）
		}

		[Fact]
		public void AutoNumberFormat_NegativeValue_GetsRgbColorFont()
		{
			var table = new FakeTableContext(2, 1, (r, c) => r == 2 ? "-7.26" : "x");
			var options = new TableFormatOptions
			{
				HeaderStyle = new RowStyle { FontSize = 15 },
				DataRowStyle = new RowStyle { FontSize = 12, FontName = "等线" },
				AutoNumberFormat = true,
				DecimalPlaces = 1,
				NegativeTextColor = 255
			};

			CreateService().FormatTable(table, options);

			Assert.Equal("-7.3", table.Cell(2, 1).Text);
			Assert.Contains(table.Cell(2, 1).Calls, c => c.StartsWith("Font(") && c.Contains("rgb=255"));
		}

		[Fact]
		public void FinalRowBottomBorder_AppliedEvenWithoutHeaderBottom()
		{
			var table = new FakeTableContext(3, 2);
			var options = new TableFormatOptions
			{
				HeaderStyle = new RowStyle { FontSize = 15, TopBorder = BorderStyle.SolidTheme(13, 1.75f) },
				DataRowStyle = new RowStyle { FontSize = 12 },
				FinalRowBottomBorder = BorderStyle.SolidTheme(13, 1.75f),
				AutoNumberFormat = false
			};

			CreateService().FormatTable(table, options);

			// 旧实现末行线只会复用表头 BottomBorder（此处为 null → 末行无线）；
			// 新实现兑现 FinalRowBottomBorder 选项。
			Assert.Contains(table.Cell(3, 1).Calls, c => c == "SetBorder(Bottom,on)");
			Assert.DoesNotContain(table.Cell(2, 1).Calls, c => c == "SetBorder(Bottom,on)");
		}

		[Fact]
		public void FormatTableAsThreeLine_Respects_ConfigSwitches()
		{
			var config = LoadConfig("AutoNumberFormat=\"false\" DecimalPlaces=\"2\"");
			var table = new FakeTableContext(3, 1, (r, c) => "12.345");

			CreateService(config).FormatTableAsThreeLine(table);

			// 配置关闭数字格式化后，单元格文本不得被改写
			Assert.All(table.Cells.Values, cell => Assert.Equal("12.345", cell.Text));
		}

		[Fact]
		public void FormatTableAsThreeLine_Default_Config_Formats_Numbers()
		{
			var config = LoadConfig("DecimalPlaces=\"2\"");
			var table = new FakeTableContext(3, 1, (r, c) => "12.345");

			CreateService(config).FormatTableAsThreeLine(table);

			Assert.Equal("12.345", table.Cell(1, 1).Text); // 表头
			Assert.Equal("12.35", table.Cell(2, 1).Text);  // 数据行
			Assert.Equal("12.35", table.Cell(3, 1).Text);
		}

		[Fact]
		public void DistributeColumnWidths_Uses_CachedColumnCount()
		{
			var table = new FakeTableContext(2, 4);
			table.ColumnCountValue = 4;

			CreateService().DistributeColumnWidths(table);

			Assert.Equal(1, table.Calls.Count(c => c == "ColumnCount"));
			Assert.Equal(4, table.Calls.Count(c => c.StartsWith("SetColumnWidth")));
		}

		[Fact]
		public void NullTable_LogsWarningAndDoesNotThrow()
		{
			var svc = CreateService();
			svc.FormatTable(null);
			svc.FormatTableAsThreeLine(null);
			svc.DistributeColumnWidths(null);
			svc.DistributeRowHeights(null);
			svc.FormatTableFont(null);
			Assert.Contains(_logger.Entries, e => e.StartsWith("WARN:"));
		}
	}
}
