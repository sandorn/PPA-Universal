# PROJECT_STATE — P1–P13 工程优化批次（2026-12）

## 当前基线
- HEAD：P12 提交（`ci: P12 产物上传、版本门禁…`），工作区干净
- `dotnet build src/PPA.Layered.sln -c Release`：成功
- `dotnet test`：**55/55 通过**（优化前基线 28/28）
- `dotnet format --verify-no-changes`：仅存量 41 处 WHITESPACE（全部位于本批未触碰的 `WPSGlassCardRenderer.cs`）；ENDOFLINE 已清零，整体格式合规度优于 09e9a7b 基线

## 提交序列（自 09e9a7b 起，共 10 个）
| SHA | P 项 | 内容 |
| --- | --- | --- |
| 176a116 | P3+P4a | AdapterDiagnostics 分级诊断（96 处裸 catch 补日志）；重连释放旧 DI 容器 |
| a991807 | P10 | PPAConfig 拆分为 4 个单一职责文件 |
| 6c88ac5 | P11+P2+P1+P9 | 样式常量收口、伪选项兑现、COM 属性缓存、主题色索引偏移修复、Fake 测试层（+26 测试） |
| e30d58e | P6 | Ribbon 29 按钮 getEnabled 联动 + 命令后刷新 |
| d3be28b | P4b | 上下文 IDisposable；PowerPoint 仅释放 NetOffice 包装器，WPS native RCW 不动 |
| 18f448e | P5 | IUndoService.LastUndoMergeSucceeded；5 个批量命令撤销兜底确认 |
| 9d63ad6 | P7 | BatchProgress 置顶浮窗；批处理接口可选 IProgress/CancellationToken，关窗即中止 |
| d0845f6 | P6补+P8 | ComAddIn 补 OnGetEnabled 转发（否则 getEnabled 静默失效）；PPAConfig.Reload 非破坏热重载 + 「重载配置」按钮 + 回归测试 |
| e7bdea1 | P13 | WpsInvoke 晚绑定原语 + Members 常量；WPSTableOps 3 处示范迁移 |
| 6ac148f | P12 | CI 版本门禁/artifact 上传/concurrency；格式归一；回归清单同步 |

## P14
按约定不实施产品级功能扩展，维持现状。

## 待人工回归（无 Office 环境无法自动化）
1. 双宿主跑 `docs/Ribbon-manual-regression.md` 全表，重点新增项：
   - 按钮灰化/恢复（getEnabled）在两宿主的选中态联动
   - 批处理进度浮窗关窗中止、WPS 撤销合并确认弹窗
   - 「重载配置」正例（手改 XML 即生效）与反例（损坏文件报失败且行为不变）
2. PowerPoint 禁用/启用加载项一轮，确认 P4b 无 COM 崩溃。
3. ~~AssemblyInfo 与文档版本不一致~~ 已同步为 1.6.0（AssemblyVersion/FileVersion=1.6.0.0，InformationalVersion=1.6.0，产物实测核对），打 `v1.6.0` tag 即可通过 CI 版本门禁。

## 遗留可选深化（不阻塞）
- P1 适配器行级批量原语（ITableContext.SetRowBorders/SetRowFont）未下沉，服务层缓存已达成目标性能
- P13 存量 dynamic 按「触碰即迁移」渐进收敛到 WpsInvoke
- P9 其余核心服务（Text/Chart/Alignment/Undo）的 Fake 测试可继续补
