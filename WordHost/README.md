# WordHost

[← 返回根目录 README](../README.md)　｜　相关文档：[word.md](word.md)、[word-tips.md](word-tips.md)、[word-execution-steps.md](word-execution-steps.md)。

**定位**：`netstandard2.0`。Word 取实例、身份、收尾和专属实现。

## 挂回入口

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Word | `WordHost.WordTask.GetApplicationAsync : int -> Task<Application>` | `WINWORD` |

挂回统一规则见 [根目录 README](../README.md)；公共坑位见 [xUnitHost README](../xUnitHost/README.md)。

## Word（`WordHost/WordTask.fs` + `DocIO.fs`）

```fsharp
WordTask.GetApplicationAsync   : int -> Task<Application>  // 按 PID 挂回
WordHost.Host.GetOrCreateApplication  : unit -> Application
WordHost.Host.TryGetRunningApplication: unit -> Application option
WordHost.Host.exec / execQuery / QuitWithoutSaving
WordHost.DocIO.openDoc / closeDoc / saveDocAs / normalize / bodyText / hasVba / readText / detectMacro
WordHost.DocUpgrade.convert   // .doc → .docx（默认，宏不保留；XUNITHOST_DOC_KEEP_MACRO=1 才走 .docm）
```
