namespace PPA.Core.Configuration
{
	/// <summary>
	/// 样式常量收口：字体名、字号、主题色索引等此前散落在业务层与配置模板中的魔法值。
	/// 新增代码应引用此处常量，不再内联字面量。
	/// </summary>
	public static class StyleConstants
	{
		/// <summary>主题字体（拉丁文）引用名。</summary>
		public const string ThemeFontLatin = "+mn-lt";

		/// <summary>主题字体（东亚文）引用名。</summary>
		public const string ThemeFontFarEast = "+mn-ea";

		/// <summary>表格默认字号（pt）。</summary>
		public const float DefaultTableFontSize = 15f;

		/// <summary>文本框默认字号（pt）。</summary>
		public const float DefaultTextFontSize = 16f;

		/// <summary>
		/// 默认主题色索引：13 = msoThemeColorText1（深色文字）。
		/// 与 <see cref="ThemeColorIndexHelper"/> 及默认配置模板保持一致。
		/// </summary>
		public const int DefaultThemeColorIndex = 13;

		/// <summary>三线表默认表格样式 GUID（No Style, No Grid）。</summary>
		public const string ThreeLineStyleId = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";

		/// <summary>负数文本默认颜色（RGB 整数，红色）。</summary>
		public const int DefaultNegativeTextColor = 255;
	}
}
