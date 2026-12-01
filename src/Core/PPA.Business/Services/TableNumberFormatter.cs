using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace PPA.Business.Services
{
	/// <summary>
	/// 表格单元格数字文本的解析与格式化（三线表 AutoNumberFormat / DecimalPlaces / NegativeTextColor 的实现基础）。
	/// 仅处理「整段文本就是一个数字」的单元格：可选千分位、可选正负号、可选百分号后缀；
	/// 混合文本（如 "约 3.5 万元"）一律不动，避免破坏性改写。
	/// </summary>
	public static class TableNumberFormatter
	{
		// 可选符号 + 数字（允许千分位或小数）+ 可选 % 后缀
		private static readonly Regex NumberPattern = new Regex(
			@"^[+-]?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)%?$",
			RegexOptions.Compiled);

		/// <summary>
		/// 尝试将单元格文本按指定小数位重新格式化。
		/// </summary>
		/// <param name="text">原始单元格文本。</param>
		/// <param name="decimalPlaces">目标小数位数（&lt;0 视为 0）。</param>
		/// <param name="formatted">格式化结果（仅返回 true 时有效）。</param>
		/// <param name="value">解析出的数值（仅返回 true 时有效），供负数着色判断。</param>
		/// <returns>文本是纯数字且格式发生变化时返回 true；否则 false（调用方不应改写单元格）。</returns>
		public static bool TryFormat(string text, int decimalPlaces, out string formatted, out decimal value)
		{
			formatted = null;
			value = 0m;

			if (string.IsNullOrWhiteSpace(text))
				return false;

			var trimmed = text.Trim();
			if (!NumberPattern.IsMatch(trimmed))
				return false;

			var hasPercent = trimmed.EndsWith("%", StringComparison.Ordinal);
			var numberPart = hasPercent ? trimmed.Substring(0, trimmed.Length - 1) : trimmed;

			decimal parsed;
			try
			{
				parsed = decimal.Parse(numberPart,
					NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands,
					CultureInfo.InvariantCulture);
			}
			catch (Exception)
			{
				return false;
			}

			value = parsed;
			if (decimalPlaces < 0)
				decimalPlaces = 0;

			var result = parsed.ToString("F" + decimalPlaces, CultureInfo.InvariantCulture);
			if (hasPercent)
				result += "%";

			// 规范化负号（decimal.ToString 不会产生 "-0"，但 0 值统一去掉可能的 "+"/前导空白）
			if (string.Equals(result, trimmed, StringComparison.Ordinal))
				return false;

			formatted = result;
			return true;
		}
	}
}
