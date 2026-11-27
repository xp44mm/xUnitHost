# PowerPoint 长期笔记

只处理 PowerPoint 时读本文件；公共规则见 [MEMORY.md](../.workbuddy/memory/MEMORY.md)，动手前读 [PowerPoint 技巧](../.workbuddy/skills/office-host-collaboration/references/powerpoint.md)。

## 挂回与运行方式

- 挂回：`PowerPointHost.Host.GetApplication pid`，同步返回 `Result<Application,string>`；用 `Hwnd → PID` 核对，不新建、不 Quit。
- 映像名 `PowerPointHost.Host.SelfImage = "POWERPNT"`；ROT 前缀 `!PowerPointVSTO.Instance.<pid>` 只作辅助。
- 只做方式一：`Host.exec`／`execQuery`；没有 Word/Excel 那套会话层 identity。
- 挂回闸门验证 `-method "*不合格*"`；跑过 PowerPoint 后另查 `POWERPNT.EXE` 现场。

## COM 与转换

- PowerPoint 的 Open／SaveAs 是强类型按值参数，不照 Word 的 `obj&` 写法。
- `Presentation.Close()` 无参；`DisplayAlerts <- ppAlertsNone`。
- `WithWindow=msoFalse` 可不弹文档窗口；`Application.Visible` 不许设 `msoFalse`。
- `PowerPointHost/PptIO.fs` + `PptUpgrade.fs`：无宏 `.ppt → .pptx`（24），有宏 → `.pptm`（25）；判不出宏失败并保留原件，转后读回幻灯片文字并复核 VBA。
- `.ppt` 没接进 `Convert.all`；用 `Host.execQuery` 直接调 `PptUpgrade.pptUpgrade app path`，避免扩大批量扫描和删原件范围。
- 验证：`-method "*pptUpgrade*"`。
