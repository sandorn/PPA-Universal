using System;
using System.Collections.Generic;

namespace PPA.Core.Configuration
{
	internal static class ThemeColorIndexHelper
	{
		/// <summary>
		/// 名称→索引映射，数值必须与 MsoThemeColorIndex 枚举一致——
		/// PowerPoint 适配器将配置值直接强转该枚举，WPS 适配器同样按此语义传参。
		/// （历史版本整体偏移 1：Dark1=0，导致按名称写配置时所有主题色错位一档，已修正。）
		/// </summary>
		private static readonly Dictionary<string, int> ThemeColorIndexMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
		{
			["Dark1"] = 1,
			["Light1"] = 2,
			["Dark2"] = 3,
			["Light2"] = 4,
			["Accent1"] = 5,
			["Accent2"] = 6,
			["Accent3"] = 7,
			["Accent4"] = 8,
			["Accent5"] = 9,
			["Accent6"] = 10,
			["Hyperlink"] = 11,
			["FollowedHyperlink"] = 12,
			["Text1"] = 13,
			["Background1"] = 14,
			["Text2"] = 15,
			["Background2"] = 16
		};

		public static int? TryParse(string value)
		{
			if (string.IsNullOrWhiteSpace(value))
				return null;

			if (ThemeColorIndexMap.TryGetValue(value.Trim(), out var index))
			{
				return index;
			}

			if (int.TryParse(value, out var numeric))
			{
				return numeric;
			}

			return null;
		}
	}
}
