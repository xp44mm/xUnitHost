# PowerPointHost

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`netstandard2.0`。PowerPoint 取实例、身份、收尾和专属实现。

> 本文档已从 `PowerPointHost/` 移入 `PowerPointTest/powerpointhost.md`；PowerPoint 的 Fact 清单见 [PowerPointTest/README.md](README.md)。

**目录**：[概览](#概览)｜[技巧与坑位](#技巧与坑位)｜[ppt-升级](#ppt-升级)｜[api](#api)

## 概览

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| PowerPoint | `PowerPointHost.Host.GetApplication : int -> Result<Application,string>` | `POWERPNT` |

- 挂回前置 PID 闸门 → 固定 STA → ROT 现成实例 → `Hwnd → PID` 核对；不新建、不 Quit。
- 返回**同步 `Result`**，不要照其他三家写 `let!`。
- 映像名 `PowerPointHost.Host.SelfImage = "POWERPNT"`；ROT 前缀 `!PowerPointVSTO.Instance.<pid>` 只作辅助。
- 只做方式一：`Host.exec` / `execQuery`；没有 Word/Excel 那套会话层 identity。
- 验证 `-method "*不合格*"`；跑过 PowerPoint 后另查 `POWERPNT.EXE` 现场。
- 挂回统一规则见[根目录 README](../README.md)；公共坑位见 [xUnitHost README](../docs/writing-facts.md)。

## 技巧与坑位

- 互操作程序集 `Interop.PowerPoint16.dll` 来自本机 `MSPPT.OLB`，在 `refs/interop16/`。
- 源码：`Host.fs`（挂回与 exec）、`PptIO.fs`（打开／保存／指纹）、`PptUpgrade.fs`（升级）、`Rot.fs`。
- Open／SaveAs 是**强类型按值**参数，不照 Word 的 `obj&` 或 Excel 的全 `object` 写法。
- `Presentation.Close()` 无参；`DisplayAlerts <- ppAlertsNone`。
- 打开时 `WithWindow=msoFalse` 可不弹文档窗口；`Application.Visible` 不许设 `msoFalse`。
- RCW 后续读写仍包固定 `STA.run`；默认不关（懒汉式关闭），确实需要时才关自己新起实例，用户已有 PowerPoint 不动。

## PPT 升级

- 无宏 `.ppt → .pptx`（24），有宏 → `.pptm`（25）；判不出宏就失败并保留原件，绝不猜没宏。
- 转完读回幻灯片文字指纹；`.pptm` 复核 `HasVBProject`，可另查 zip 内 VBA 部件。
- 已有同名目标先转临时文件，核对后才决定后续。
- `.ppt` **不接进 `Convert.all`**；在 `Host.execQuery` 里直接调 `pptUpgrade app path`，避免批量扫描和删原件范围被悄悄扩大。
- 原件保护、备份和逐份读回遵守公共规则；验证 `-method "*pptUpgrade*"`。

## API

```fsharp
PowerPointHost.Host.GetApplication : int -> Result<Application,string>  // 同步返回 Result
PowerPointHost.Host.exec / execQuery / CloseAllPresentations / QuitWithoutSaving
PowerPointHost.PptIO.openPpt / closePpt / savePptAs / normalize / slidePrint / hasVba / readPrint / detectMacro
PowerPointHost.PptUpgrade.pptUpgrade  // .ppt → .pptx（24）/ .pptm（25）
```

- Fact 与代码规范见 [xUnitHost README](../docs/writing-facts.md)。
