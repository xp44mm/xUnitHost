# PowerPointHost

[← 返回根目录 README](../README.md)　｜　相关文档：[powerpoint.md](powerpoint.md)、[powerpoint-tips.md](powerpoint-tips.md)。

**定位**：`netstandard2.0`。PowerPoint 取实例、身份、收尾和专属实现。

## 挂回入口

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| PowerPoint | `PowerPointHost.Host.GetApplication : int -> Result<Application,string>` | `POWERPNT` |

挂回统一规则见 [根目录 README](../README.md)；公共坑位见 [xUnitHost README](../xUnitHost/README.md)。

## PowerPoint（`PowerPointHost/Host.fs` + `PptIO.fs`）

```fsharp
PowerPointHost.Host.GetApplication : int -> Result<Application,string>  // 同步返回 Result
PowerPointHost.Host.exec / execQuery / CloseAllPresentations / QuitWithoutSaving
PowerPointHost.PptIO.openPpt / closePpt / savePptAs / normalize / slidePrint / hasVba / readPrint / detectMacro
PowerPointHost.PptUpgrade.pptUpgrade  // .ppt → .pptx（24）/ .pptm（25）
```
