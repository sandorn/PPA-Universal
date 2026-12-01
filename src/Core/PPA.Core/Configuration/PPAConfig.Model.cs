using System.Xml.Serialization;
using PPA.Core.Abstraction;

namespace PPA.Core.Configuration
{
	public class DefaultsConfig
	{
		[XmlAttribute]
		public float SlideWidthFallback { get; set; } = 960f;

		[XmlAttribute]
		public float SlideHeightFallback { get; set; } = 540f;
	}

	public class TableConfig
	{
		[XmlAttribute]
		public string StyleId { get; set; }

		[XmlAttribute]
		public float DataRowBorderWidth { get; set; } = 1.0f;

		[XmlAttribute]
		public float HeaderRowBorderWidth { get; set; } = 1.75f;

		[XmlAttribute]
		public float FinalRowBorderWidth { get; set; } = 1.75f;

		[XmlAttribute("DataRowBorderColorIndex")]
		public int? DataRowBorderColorIndex { get; set; }

		[XmlAttribute("HeaderRowBorderColorIndex")]
		public int? HeaderRowBorderColorIndex { get; set; }

		[XmlAttribute("FinalRowBorderColorIndex")]
		public int? FinalRowBorderColorIndex { get; set; }

		[XmlAttribute("DataRowBorderColor")]
		public string LegacyDataRowBorderColor
		{
			get => null;
			set
			{
				var parsed = ThemeColorIndexHelper.TryParse(value);
				if (parsed.HasValue && !DataRowBorderColorIndex.HasValue)
				{
					DataRowBorderColorIndex = parsed.Value;
				}
			}
		}

		[XmlAttribute("HeaderRowBorderColor")]
		public string LegacyHeaderRowBorderColor
		{
			get => null;
			set
			{
				var parsed = ThemeColorIndexHelper.TryParse(value);
				if (parsed.HasValue && !HeaderRowBorderColorIndex.HasValue)
				{
					HeaderRowBorderColorIndex = parsed.Value;
				}
			}
		}

		[XmlAttribute("FinalRowBorderColor")]
		public string LegacyFinalRowBorderColor
		{
			get => null;
			set
			{
				var parsed = ThemeColorIndexHelper.TryParse(value);
				if (parsed.HasValue && !FinalRowBorderColorIndex.HasValue)
				{
					FinalRowBorderColorIndex = parsed.Value;
				}
			}
		}

		[XmlAttribute]
		public bool AutoNumberFormat { get; set; } = true;

		[XmlAttribute]
		public int DecimalPlaces { get; set; } = 0;

		[XmlAttribute]
		public int NegativeTextColor { get; set; } = StyleConstants.DefaultNegativeTextColor;

		[XmlElement("DataRowFont")]
		public FontConfig DataRowFont { get; set; }

		[XmlElement("HeaderRowFont")]
		public FontConfig HeaderRowFont { get; set; }

		[XmlElement("TableSettings")]
		public TableSettingsConfig TableSettings { get; set; }
	}

	public class TextConfig
	{
		[XmlAttribute]
		public float LeftIndent { get; set; }

		[XmlElement("Margins")]
		public MarginsConfig Margins { get; set; }

		[XmlElement("Font")]
		public FontConfig Font { get; set; }

		[XmlElement("Paragraph")]
		public ParagraphConfig Paragraph { get; set; }

		[XmlElement("Bullet")]
		public BulletConfig Bullet { get; set; }
	}

	public class ChartConfig
	{
		[XmlElement("RegularFont")]
		public FontConfig RegularFont { get; set; }

		[XmlElement("TitleFont")]
		public FontConfig TitleFont { get; set; }

		[XmlElement("LegendFont")]
		public FontConfig LegendFont { get; set; }
	}

	public class GlassCardConfig
	{
		[XmlAttribute]
		public int BorderColorIndex { get; set; } = StyleConstants.DefaultThemeColorIndex;

		[XmlAttribute]
		public float BorderWidth { get; set; } = 1.5f;

		/// <summary>圆角半径，单位：厘米（解释由具体适配器决定）</summary>
		[XmlAttribute]
		public float CornerRadius { get; set; } = 0.3f;

		/// <summary>默认宽度占页面宽度比例（无选中形状时使用）</summary>
		[XmlAttribute]
		public float DefaultWidthRatio { get; set; } = 0.6f;

		/// <summary>默认高度占页面高度比例（无选中形状时使用）</summary>
		[XmlAttribute]
		public float DefaultHeightRatio { get; set; } = 0.25f;

		[XmlAttribute]
		public float PaddingTop { get; set; } = 0.5f;

		[XmlAttribute]
		public float PaddingBottom { get; set; } = 0.5f;

		[XmlAttribute]
		public float PaddingLeft { get; set; } = 0.5f;

		[XmlAttribute]
		public float PaddingRight { get; set; } = 0.5f;

		/// <summary>渐变方向角度，单位：度</summary>
		[XmlAttribute]
		public float GradientDirection { get; set; } = 45f;

		/// <summary>模糊半径，仅在 PowerPoint 下尝试使用</summary>
		[XmlAttribute]
		public float BlurRadius { get; set; } = 10f;

		[XmlArray("GradientStops")]
		[XmlArrayItem("Stop")]
		public GlassGradientStopConfig[] GradientStops { get; set; }

		[XmlElement("TextStyle")]
		public FontConfig TextStyle { get; set; }
	}

	public class GlassGradientStopConfig
	{
		/// <summary>位置（0-100）</summary>
		[XmlAttribute]
		public float Position { get; set; }

		/// <summary>不透明度（0-100）</summary>
		[XmlAttribute]
		public float Opacity { get; set; }
	}

	public class DuplicateConfig
	{
		[XmlAttribute]
		public int MatrixRows { get; set; } = 3;

		[XmlAttribute]
		public int MatrixColumns { get; set; } = 3;

		[XmlAttribute]
		public float MatrixRowSpacing { get; set; } = 20f;

		[XmlAttribute]
		public float MatrixColumnSpacing { get; set; } = 20f;

		[XmlAttribute]
		public int LinearCopyCount { get; set; } = 5;

		[XmlAttribute]
		public float LinearSpacing { get; set; } = 20f;

		/// <summary>Horizontal 或 Vertical（不区分大小写）</summary>
		[XmlAttribute]
		public string LinearDirection { get; set; } = "Horizontal";
	}

	public class LoggingConfig
	{
		/// <summary>
		/// 是否启用文件日志
		/// true：写入本地日志文件；false：仅使用默认控制台日志
		/// </summary>
		[XmlAttribute]
		public bool EnableFileLogging { get; set; }

		/// <summary>
		/// 最多保留的日志文件数量
		/// 超过该数量时会优先删除最早的日志文件
		/// </summary>
		[XmlAttribute]
		public int MaxLogFiles { get; set; }

		/// <summary>
		/// 日志文件最大保留天数
		/// 大于 0 时，会删除早于当前时间 N 天之前创建的日志文件
		/// 小于等于 0 时，不按时间限制，只按数量限制
		/// </summary>
		[XmlAttribute]
		public int MaxLogAgeDays { get; set; }

		/// <summary>
		/// 最小日志级别
		/// 取值为 Debug、Information、Warning、Error 等，对应 <see cref="LogLevel"/>
		/// 小于该级别的日志不会写入文件
		/// </summary>
		[XmlAttribute]
		public string MinimumLogLevel { get; set; }

		/// <summary>
		/// 单个日志文件的最大大小（单位：MB）
		/// 大于 0 时，以该值为滚动阈值；小于等于 0 时使用默认 50MB
		/// </summary>
		[XmlAttribute]
		public int RollingFileSizeMB { get; set; }
	}

	public class FontConfig
	{
		[XmlAttribute]
		public string Name { get; set; }

		[XmlAttribute]
		public string NameFarEast { get; set; }

		[XmlAttribute]
		public float Size { get; set; }

		[XmlAttribute]
		public bool Bold { get; set; }

		[XmlAttribute("ThemeColorIndex")]
		public int? ThemeColorIndex { get; set; }

		[XmlAttribute("ThemeColor")]
		public string LegacyThemeColor
		{
			get => null;
			set
			{
				var parsed = ThemeColorIndexHelper.TryParse(value);
				if (parsed.HasValue && !ThemeColorIndex.HasValue)
				{
					ThemeColorIndex = parsed.Value;
				}
			}
		}

		/// <summary>
		/// 映射为 <see cref="FontStyle"/>；空名称或字号≤0 时使用主题占位字体与 15pt（与默认模板中表格数据行字号一致）。
		/// </summary>
		public FontStyle ToFontStyle()
		{
			const float fallbackSize = StyleConstants.DefaultTableFontSize;
			const string fallbackLatin = StyleConstants.ThemeFontLatin;
			const string fallbackEastAsia = StyleConstants.ThemeFontFarEast;
			return new FontStyle
			{
				Name = string.IsNullOrWhiteSpace(Name) ? fallbackLatin : Name,
				NameFarEast = string.IsNullOrWhiteSpace(NameFarEast) ? fallbackEastAsia : NameFarEast,
				Size = Size > 0 ? Size : fallbackSize,
				Bold = Bold,
				ThemeColorIndex = ThemeColorIndex
			};
		}
	}

	public class TableSettingsConfig
	{
		[XmlAttribute]
		public bool FirstRow { get; set; }

		[XmlAttribute]
		public bool FirstCol { get; set; }

		[XmlAttribute]
		public bool LastRow { get; set; }

		[XmlAttribute]
		public bool LastCol { get; set; }

		[XmlAttribute]
		public bool HorizBanding { get; set; }

		[XmlAttribute]
		public bool VertBanding { get; set; }
	}

	public class MarginsConfig
	{
		[XmlAttribute]
		public float Top { get; set; }

		[XmlAttribute]
		public float Bottom { get; set; }

		[XmlAttribute]
		public float Left { get; set; }

		[XmlAttribute]
		public float Right { get; set; }
	}

	public class ParagraphConfig
	{
		[XmlAttribute]
		public string Alignment { get; set; }

		[XmlAttribute]
		public bool WordWrap { get; set; }

		[XmlAttribute]
		public float SpaceBefore { get; set; }

		[XmlAttribute]
		public float SpaceAfter { get; set; }

		[XmlAttribute]
		public float SpaceWithin { get; set; }

		[XmlAttribute]
		public bool FarEastLineBreakControl { get; set; }

		[XmlAttribute]
		public bool HangingPunctuation { get; set; }
	}

	public class BulletConfig
	{
		[XmlAttribute]
		public string Type { get; set; }

		[XmlAttribute]
		public int Character { get; set; }

		[XmlAttribute]
		public string FontName { get; set; }

		[XmlAttribute]
		public float RelativeSize { get; set; }

		[XmlAttribute("ThemeColorIndex")]
		public int? ThemeColorIndex { get; set; }

		[XmlAttribute("ThemeColor")]
		public string LegacyThemeColor
		{
			get => null;
			set
			{
				var parsed = ThemeColorIndexHelper.TryParse(value);
				if (parsed.HasValue && !ThemeColorIndex.HasValue)
				{
					ThemeColorIndex = parsed.Value;
				}
			}
		}
	}
}
