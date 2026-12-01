using PPA.Core.Abstraction;

namespace PPA.Core.Configuration
{
	public static class PpaConfigTemplateFallbacks
	{
		public const float SlideWidthFallback = 960f;
		public const float SlideHeightFallback = 540f;

		/// <summary>默认模板中 <c>Text/Font</c>（Ribbon「文本字体」在 Text 整节缺失时的兜底）。</summary>
		public static FontStyle TextBoxRibbonFontStyle()
		{
			return new FontConfig
			{
				Name = StyleConstants.ThemeFontLatin,
				NameFarEast = StyleConstants.ThemeFontFarEast,
				Size = 16,
				Bold = true,
				ThemeColorIndex = ThemeColorIndexHelper.TryParse("Accent2")
			}.ToFontStyle();
		}

		/// <summary>默认模板中 <c>Chart/TitleFont</c>。</summary>
		public static FontStyle ChartTitleFontStyle()
		{
			return new FontConfig
			{
				Name = StyleConstants.ThemeFontLatin,
				NameFarEast = StyleConstants.ThemeFontFarEast,
				Size = 11,
				Bold = true,
				ThemeColorIndex = ThemeColorIndexHelper.TryParse("Dark1")
			}.ToFontStyle();
		}

		/// <summary>默认模板中 <c>Chart/LegendFont</c>。</summary>
		public static FontStyle ChartLegendFontStyle()
		{
			return new FontConfig
			{
				Name = StyleConstants.ThemeFontLatin,
				NameFarEast = StyleConstants.ThemeFontFarEast,
				Size = 8,
				Bold = false,
				ThemeColorIndex = ThemeColorIndexHelper.TryParse("Dark1")
			}.ToFontStyle();
		}
	}
}
