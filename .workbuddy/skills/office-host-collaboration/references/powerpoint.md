# PowerPoint 技巧

公共闭环见 [../SKILL.md](../SKILL.md)。只有 PowerPoint 任务读本文件；公共问题再查 [api.md](api.md) / [gotchas.md](gotchas.md)。

## 入口与身份

```fsharp
PowerPointHost.Host.GetApplication : int -> Result<Application,string>
PowerPointHost.Host.exec / execQuery
PowerPointHost.Host.CloseAllPresentations
PowerPointHost.Host.QuitWithoutSaving
PowerPointHost.Host.SelfImage = "POWERPNT"
PowerPointHost.Rot.Prefix = "!PowerPointVSTO.Instance."
```

- 挂回前置 PID 闸门 → 固定 STA → ROT 现成实例 → `Hwnd → PID` 核对；不新建、不 Quit。
- 返回同步 `Result`，不要照其他三家写 `let!`。
- 只做方式一，没有 Word/Excel 会话层 identity。
- 验证 `-method "*不合格*"`；结束后另查 `POWERPNT.EXE`。
- 互操作程序集 `Interop.PowerPoint16.dll` 来自本机 `MSPPT.OLB`，在 `refs/interop16/`。

## COM 差异

- Open／SaveAs 是**强类型按值**参数，不照 Word 的 `obj&` 或 Excel 的全 `object` 写法。
- `Presentation.Close()` 无参。
- `DisplayAlerts <- ppAlertsNone`。
- 打开时 `WithWindow=msoFalse` 可不弹文档窗口；`Application.Visible` 不许设 `msoFalse`。
- RCW 后续读写仍包固定 `STA.run`；只收尾自己新起实例，用户已有 PowerPoint 不动。

## PPT 升级

实现：`PowerPointHost/PptIO.fs` + `PptUpgrade.fs`（host 库末尾）。

```fsharp
PowerPointHost.PptIO.openPpt / closePpt / savePptAs / normalize / slidePrint / hasVba
PowerPointHost.PptIO.stageFor / cleanupStage
PowerPointHost.PptIO.readPrint   : Application -> string -> string
PowerPointHost.PptIO.detectMacro : Application -> string -> Result<bool,string>

PowerPointHost.PptToPptx.format / targetOf / convert // 24 = ppSaveAsOpenXMLPresentation
PowerPointHost.PptToPptm.format / targetOf / convert // 25 = ppSaveAsOpenXMLPresentationMacroEnabled
PowerPointHost.PptUpgrade.Route = Pptx | Pptm
PowerPointHost.PptUpgrade.route : bool -> Route
PowerPointHost.PptUpgrade.pptUpgrade : Application -> string -> string * string * string
PowerPointHost.PptUpgrade.convert = pptUpgrade
```

- 无宏 `.ppt → .pptx`，有宏 → `.pptm`；判不出宏失败并保留原件，绝不猜没宏。
- 转完读回幻灯片文字指纹；`.pptm` 复核 `HasVBProject`，可另查 zip 内 VBA 部件。
- 已有同名目标先转临时文件，核对后才决定后续。
- `.ppt` **不接进 `Convert.all`**；在 `Host.execQuery` 里直接调 `pptUpgrade app path`，避免批量扫描和删原件范围被悄悄扩大。
- 原件保护、备份和逐份读回遵守公共规则。

## 验证

```bash
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*pptUpgrade*" -noColor -showLiveOutput
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*不合格*" -noColor -showLiveOutput
```
