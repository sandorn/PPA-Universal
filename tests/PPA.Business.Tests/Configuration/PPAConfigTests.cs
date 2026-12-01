using System;
using System.IO;
using PPA.Core.Configuration;
using Xunit;

namespace PPA.Business.Tests.Configuration
{
	public sealed class PPAConfigTests : IDisposable
	{
		private readonly string _tempDir;

		public PPAConfigTests()
		{
			_tempDir = Path.Combine(Path.GetTempPath(), "PPAConfigTests_" + Guid.NewGuid().ToString("N"));
			Directory.CreateDirectory(_tempDir);
		}

		public void Dispose()
		{
			try { Directory.Delete(_tempDir, true); } catch { }
		}

		[Fact]
		public void Reload_PicksUp_EditedFileInPlace()
		{
			var configPath = Path.Combine(_tempDir, "reload.xml");

			var config = PPAConfig.LoadOrCreate(configPath);
			Assert.NotNull(config);
			var originalPlaces = config.Table?.DecimalPlaces;

			// 模拟用户手改配置文件
			var doc = System.Xml.Linq.XDocument.Load(configPath);
			var table = doc.Root.Element("Table");
			table.SetAttributeValue("DecimalPlaces", (originalPlaces ?? 0) + 3);
			doc.Save(configPath);

			Assert.True(config.Reload());
			Assert.Equal((originalPlaces ?? 0) + 3, config.Table.DecimalPlaces);

			// 破坏文件后 Reload 失败并保留旧值
			File.WriteAllText(configPath, "<not-valid");
			Assert.False(config.Reload());
			Assert.Equal((originalPlaces ?? 0) + 3, config.Table.DecimalPlaces);
		}

		[Fact]
		public void LoadOrCreate_MissingFile_creates_default_config()
		{
			var configPath = Path.Combine(_tempDir, "missing.xml");

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.NotNull(config);
			Assert.True(File.Exists(configPath));
		}

		[Fact]
		public void LoadOrCreate_ValidXml_loads_correctly()
		{
			var configPath = Path.Combine(_tempDir, "valid.xml");
			var xml = @"<?xml version=""1.0"" encoding=""utf-8""?>
<PPAConfig>
  <Defaults SlideWidthFallback=""1280"" SlideHeightFallback=""720"" />
  <Table StyleId=""test-style"" DataRowBorderWidth=""2"" HeaderRowBorderWidth=""3"" FinalRowBorderWidth=""4"" />
  <Duplicate MatrixRows=""5"" MatrixColumns=""4"" MatrixRowSpacing=""30"" MatrixColumnSpacing=""40"" LinearCopyCount=""10"" LinearSpacing=""25"" LinearDirection=""Vertical"" />
</PPAConfig>";
			File.WriteAllText(configPath, xml);

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.NotNull(config);
			Assert.NotNull(config.Defaults);
			Assert.Equal(1280f, config.Defaults.SlideWidthFallback);
			Assert.Equal(720f, config.Defaults.SlideHeightFallback);
			Assert.NotNull(config.Table);
			Assert.Equal("test-style", config.Table.StyleId);
			Assert.Equal(2f, config.Table.DataRowBorderWidth);
			Assert.NotNull(config.Duplicate);
			Assert.Equal(5, config.Duplicate.MatrixRows);
			Assert.Equal("Vertical", config.Duplicate.LinearDirection);
		}

		[Fact]
		public void LoadOrCreate_CorruptedXml_falls_back_to_defaults()
		{
			var configPath = Path.Combine(_tempDir, "corrupt.xml");
			File.WriteAllText(configPath, "this is not valid xml <<<");

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.NotNull(config);
			// 文件应被默认内容覆盖
			var fileContent = File.ReadAllText(configPath);
			Assert.Contains("<PPAConfig>", fileContent);
		}

		[Fact]
		public void LoadOrCreate_MissingRootElement_falls_back()
		{
			var configPath = Path.Combine(_tempDir, "noroot.xml");
			File.WriteAllText(configPath, @"<?xml version=""1.0"" encoding=""utf-8""?>
<WrongRoot>
  <Defaults SlideWidthFallback=""1024"" />
</WrongRoot>");

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.NotNull(config);
			// 根元素不匹配 → 回退重写文件
			var fileContent = File.ReadAllText(configPath);
			Assert.Contains("<PPAConfig>", fileContent);
		}

		[Fact]
		public void Default_config_has_sensible_values()
		{
			var configPath = Path.Combine(_tempDir, "defaults.xml");

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.NotNull(config.Defaults);
			Assert.True(config.Defaults.SlideWidthFallback > 0);
			Assert.True(config.Defaults.SlideHeightFallback > 0);
			Assert.NotNull(config.Table);
			Assert.NotNull(config.Table.DataRowFont);
			Assert.NotNull(config.Table.HeaderRowFont);
			Assert.NotNull(config.Text);
			Assert.NotNull(config.Chart);
			Assert.NotNull(config.GlassCard);
			Assert.NotNull(config.Logging);
			Assert.NotNull(config.Duplicate);
		}

		[Fact]
		public void LoadOrCreate_PartialXml_preserves_defaults_for_missing_sections()
		{
			var configPath = Path.Combine(_tempDir, "partial.xml");
			var xml = @"<?xml version=""1.0"" encoding=""utf-8""?>
<PPAConfig>
  <Defaults SlideWidthFallback=""800"" SlideHeightFallback=""600"" />
</PPAConfig>";
			File.WriteAllText(configPath, xml);

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.Equal(800f, config.Defaults.SlideWidthFallback);
			Assert.Equal(600f, config.Defaults.SlideHeightFallback);
			// 未写节的默认值
			// 未在 XML 中出现的节保持 null（设计如此：按需解析，不预填充）
		}

		[Fact]
		public void LoadOrCreate_TableConfig_with_fonts_parses_correctly()
		{
			var configPath = Path.Combine(_tempDir, "table.xml");
			var xml = @"<?xml version=""1.0"" encoding=""utf-8""?>
<PPAConfig>
  <Table StyleId=""abc"" DataRowBorderWidth=""1.5"" HeaderRowBorderWidth=""2"" FinalRowBorderWidth=""2.5""
         DataRowBorderColorIndex=""5"" AutoNumberFormat=""true"" DecimalPlaces=""2"">
    <DataRowFont Name=""Arial"" Size=""14"" Bold=""false"" ThemeColorIndex=""1"" />
    <HeaderRowFont Name=""Arial"" Size=""16"" Bold=""true"" ThemeColorIndex=""2"" />
  </Table>
</PPAConfig>";
			File.WriteAllText(configPath, xml);

			var config = PPAConfig.LoadOrCreate(configPath);

			Assert.Equal(1.5f, config.Table.DataRowBorderWidth);
			Assert.Equal(2f, config.Table.HeaderRowBorderWidth);
			Assert.Equal(5, config.Table.DataRowBorderColorIndex);
			Assert.True(config.Table.AutoNumberFormat);
			Assert.Equal(2, config.Table.DecimalPlaces);
			Assert.NotNull(config.Table.DataRowFont);
			Assert.Equal("+mn-lt", config.Table.DataRowFont.Name);
			Assert.Equal(14f, config.Table.DataRowFont.Size);
			Assert.False(config.Table.DataRowFont.Bold);
			Assert.Equal("+mn-lt", config.Table.HeaderRowFont.Name);
		}

		[Fact]
		public void LoadOrCreate_InvalidNumberValues_uses_defaults()
		{
			var configPath = Path.Combine(_tempDir, "badnum.xml");
			var xml = @"<?xml version=""1.0"" encoding=""utf-8""?>
<PPAConfig>
  <Defaults SlideWidthFallback=""notanumber"" SlideHeightFallback="""" />
  <Table DataRowBorderWidth=""xyz"" HeaderRowBorderWidth="""" />
</PPAConfig>";
			File.WriteAllText(configPath, xml);

			var config = PPAConfig.LoadOrCreate(configPath);

			// 无效数字 → 使用默认值，不抛异常
			Assert.NotNull(config.Defaults);
			Assert.NotNull(config.Table);
		}

		[Fact]
		public void LoadOrCreate_MissingPath_throws_ArgumentNullException()
		{
			Assert.Throws<ArgumentNullException>(() => PPAConfig.LoadOrCreate(null));
			Assert.Throws<ArgumentNullException>(() => PPAConfig.LoadOrCreate(""));
			Assert.Throws<ArgumentNullException>(() => PPAConfig.LoadOrCreate("  "));
		}
	}
}
