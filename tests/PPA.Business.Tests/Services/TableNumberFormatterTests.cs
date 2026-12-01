using PPA.Business.Services;
using Xunit;

namespace PPA.Business.Tests.Services
{
	public sealed class TableNumberFormatterTests
	{
		[Theory]
		[InlineData("12.344", 2, "12.34")]
		[InlineData("12.3", 2, "12.30")]
		[InlineData("-7.26", 1, "-7.3")]
		[InlineData("1,234.5", 2, "1234.50")]
		[InlineData("+3.14", 0, "3")]
		[InlineData("45.5%", 0, "46%")]
		public void TryFormat_ReformatsPureNumbers(string text, int places, string expected)
		{
			var ok = TableNumberFormatter.TryFormat(text, places, out var formatted, out var value);
			Assert.True(ok);
			Assert.Equal(expected, formatted);
		}

		[Theory]
		[InlineData("")]
		[InlineData("   ")]
		[InlineData("合计")]
		[InlineData("约 3.5 万元")]
		[InlineData("2024年")]
		[InlineData("12..5")]
		public void TryFormat_LeavesNonPureNumbersUntouched(string text)
		{
			Assert.False(TableNumberFormatter.TryFormat(text, 2, out _, out _));
		}

		[Fact]
		public void TryFormat_NoChangeWhenAlreadyNormalized()
		{
			Assert.False(TableNumberFormatter.TryFormat("12.34", 2, out _, out _));
		}

		[Fact]
		public void TryFormat_ReportsSignForNegative()
		{
			Assert.True(TableNumberFormatter.TryFormat("-5.67", 1, out var formatted, out var value));
			Assert.Equal("-5.7", formatted);
			Assert.True(value < 0);
		}
	}
}
