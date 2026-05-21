# PPA-Universal — AI 协作规则

面向 PowerPoint / WPS 的分层 COM 加载项。目标框架 .NET Framework 4.8，C#。

## 项目结构

```
src/
├── Directory.Build.props         # 公共构建属性（TFM、LangVersion 等）
├── PPA.Layered.sln              # 唯一解决方案文件
├── Core/
│   ├── PPA.Core/                 # 抽象接口、配置、日志、DI 基础
│   └── PPA.Business/             # 平台无关业务服务（不引用 NetOffice）
├── Adapters/
│   ├── PPA.Adapter.PowerPoint/   # PPT 实现（NetOffice 强类型）
│   └── PPA.Adapter.WPS/          # WPS 实现（dynamic COM）
└── Hosts/
    ├── PPA.Universal/            # 引擎层宿主库：平台检测、DI 装配
    └── PPA.Universal.ComAddIn/   # COM 入口、Ribbon XML、回调、图标
tests/
└── PPA.Business.Tests/           # xUnit (net48)
```

依赖方向：`Hosts → Adapters + Core`，`Adapters → Core`，`Business → Core`，`Core` 不依赖上层。

## 关键命令

```powershell
dotnet build src/PPA.Layered.sln -c Release
dotnet test src/PPA.Layered.sln -c Release
build\rebuild-register.bat          # 构建 + RegAsm 注册（需管理员）
dotnet format src/PPA.Layered.sln    # 代码格式（.editorconfig：C# 用 Tab）
```

## 分层红线

- **PPA.Business 禁止引用 NetOffice**。文本框/图表 COM 细节通过 `ITextShapeTextOperations`、`IChartShapeTextOperations` 在 Adapter 层实现。
- 新功能开发流程：`Business/Abstractions` 定义接口 → `Business/Services` 实现 → `BusinessServiceExtensions` 注册 DI → Adapter 层平台实现 → ComAddIn 接线 Ribbon。
- COM 对象注意释放；WPS 动态 COM 使用 `WPSHelper.ComCleanup` 跟踪释放。

## PPAConfig.xml

- 路径：`%LOCALAPPDATA%\PPA.Universal\PPAConfig.xml`
- 由 `UniversalBootstrapper.LoadOrCreate` 初始化，首次或损坏时用 `PPAConfig.GetDefaultXmlContent()` 模板。
- 节：`Defaults`、`Table`、`Text`、`Chart`、`GlassCard`、`Duplicate`、`Logging`。
- 代码兜底常量：`PpaConfigTemplateFallbacks`（含幻灯片尺寸、字体等回退值）。

## Ribbon / COM 要点

- 图标：`ico/*.png` → `EmbeddedResource`，LogicalName 格式 `PPA.Universal.ComAddIn.Resources.{文件名}.png`，XML 用 `image="文件名.png"` + 根级 `loadImage="LoadImage"`。
- WPS：`GetCustomUI` 会自动剥离 `imageMso` 属性；禁止同一控件同时写 `imageMso` 与 `image`。
- 所有修改操作必须用 `CreateUndoScope` 包裹（PPT 路径通过 `StartNewUndoEntry`；WPS 自动拆分撤销条目）。
- 改 Ribbon 或回调后，须在 PPT 和 WPS 双测（清单见 `docs/Ribbon-manual-regression.md`）。

## 代码约定

- 业务逻辑在 `PPA.Business`，通过接口 + DI；平台相关只在 Adapter。
- `.editorconfig` 为准（C# 使用 Tab）；提交前建议 `dotnet format`。
- CI：`.github/workflows/ci.yml`，对 `main` 的 push/PR 执行 build + test。

## 深入文档

| 文档 | 内容 |
|------|------|
| [docs/README.md](docs/README.md) | 开发者入口与文档索引 |
| [docs/仓库目录说明.md](docs/仓库目录说明.md) | 架构、技术栈、目录职责 |
| [docs/PPAConfig与Ribbon对应关系.md](docs/PPAConfig与Ribbon对应关系.md) | 配置节与 Ribbon 按钮映射 |
| [docs/Ribbon-manual-regression.md](docs/Ribbon-manual-regression.md) | PPT/WPS 双宿主手工回归清单 |
| [docs/功能扩展研究报告.md](docs/功能扩展研究报告.md) | 功能清单、架构设计、扩展建议 |
| [docs/三线表相关功能梳理.md](docs/三线表相关功能梳理.md) | 三线表实现改进清单 |
| [docs/PPT主题颜色参考.md](docs/PPT主题颜色参考.md) | MsoThemeColorIndex 参考 |
| [docs/Application变量命名规范.md](docs/Application变量命名规范.md) | Application 变量命名约定 |
