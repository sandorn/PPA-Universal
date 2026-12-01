using System;
using System.Collections.Generic;
using PPA.Core.Abstraction;

namespace PPA.Business.Tests.Fakes
{
	/// <summary>
	/// 内存表格上下文：记录全部跨 COM 调用，供行为断言与调用次数审计。
	/// </summary>
	public sealed class FakeTableContext : ITableContext
	{
		public List<string> Calls { get; } = new List<string>();
		public Dictionary<(int Row, int Col), FakeCellContext> Cells { get; } =
			new Dictionary<(int, int), FakeCellContext>();

		public FakeTableContext(int rows, int cols, Func<int, int, string> cellText = null)
		{
			for (int r = 1; r <= rows; r++)
				for (int c = 1; c <= cols; c++)
					Cells[(r, c)] = new FakeCellContext(r, c, cellText?.Invoke(r, c) ?? "");
		}

		public int RowCount { get { Calls.Add("RowCount"); return RowCountValue; } }
		public int ColumnCount { get { Calls.Add("ColumnCount"); return ColumnCountValue; } }
		public int RowCountValue { get; set; } = 3;
		public int ColumnCountValue { get; set; } = 3;

		public ICellContext GetCell(int row, int column)
		{
			Calls.Add($"GetCell({row},{column})");
			return Cells.TryGetValue((row, column), out var cell) ? cell : null;
		}

		public float GetRowHeight(int row) { Calls.Add($"GetRowHeight({row})"); return 20f; }
		public void SetRowHeight(int row, float height) { Calls.Add($"SetRowHeight({row},{height})"); }
		public float GetColumnWidth(int column) { Calls.Add($"GetColumnWidth({column})"); return 100f; }
		public void SetColumnWidth(int column, float width) { Calls.Add($"SetColumnWidth({column},{width})"); }
		public void ApplyStyle(string styleId) { Calls.Add($"ApplyStyle({styleId})"); }
		public void SetTableOptions(bool firstRow, bool firstCol, bool lastRow, bool lastCol, bool horizBanding, bool vertBanding)
			{ Calls.Add("SetTableOptions"); }
		public object NativeTable => "FakeNativeTable";

		public FakeCellContext Cell(int row, int col) => Cells[(row, col)];
	}
}
