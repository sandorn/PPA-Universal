using System;
using System.Collections.Generic;

namespace PPA.Core.Configuration
{
	internal static class ThemeColorIndexHelper
	{
		private static readonly Dictionary<string, int> ThemeColorIndexMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
		{
			["Dark1"] = 0,
			["Light1"] = 1,
			["Dark2"] = 2,
			["Light2"] = 3,
			["Accent1"] = 4,
			["Accent2"] = 5,
			["Accent3"] = 6,
			["Accent4"] = 7,
			["Accent5"] = 8,
			["Accent6"] = 9,
			["Hyperlink"] = 10,
			["FollowedHyperlink"] = 11,
			["Text1"] = 12,
			["Background1"] = 13,
			["Text2"] = 14,
			["Background2"] = 15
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
