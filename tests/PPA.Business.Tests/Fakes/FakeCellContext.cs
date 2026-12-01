using System.Collections.Generic;
using PPA.Core.Abstraction;

namespace PPA.Business.Tests.Fakes
{
	/// <summary>内存单元格上下文：记录边框/字体/对齐/背景/文本写入。</summary>
	public sealed class FakeCellContext : ICellContext
	{
		public List<string> Calls { get; } = new List<string>();

		public FakeCellContext(int row, int column, string text)
		{
			Row = row;
			Column = column;
			_text = text;
		}

		private string _text;

		public int Row { get; }
		public int Column { get; }

		public string Text
		{
			get => _text;
			set { _text = value; Calls.Add($"Text={value}"); }
		}

		public void SetBackgroundVisible(bool visible) => Calls.Add($"SetBackgroundVisible({visible})");
		public void SetBorder(BorderEdge edge, BorderStyle style) =>
			Calls.Add($"SetBorder({edge},{(style.Visible ? "on" : "none")})");
		public void SetFont(FontStyle style) =>
			Calls.Add($"Font(n={style.Name},size={style.Size},bold={style.Bold},rgb={style.ColorRgb?.ToString() ?? "-"},theme={style.ThemeColorIndex?.ToString() ?? "-"})");
		public void SetAlignment(TextAlignment alignment) => Calls.Add($"SetAlignment({alignment})");
		public object NativeCell => "FakeNativeCell";
	}
}
