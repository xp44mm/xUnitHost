# xUnitHost 长期笔记

## 按需读取

公共规则只看本文件；处理某个软件时，再读对应一份记忆和技巧，不预读其他软件。

| 任务 | 项目记忆 | 真机／代码技巧 |
|---|---|---|
| Word | [word.md](word.md) | [word.md](../skills/office-host-collaboration/references/word.md) |
| Excel | [excel.md](excel.md) | [excel.md](../skills/office-host-collaboration/references/excel.md) |
| PowerPoint | [powerpoint.md](powerpoint.md) | [powerpoint.md](../skills/office-host-collaboration/references/powerpoint.md) |
| AutoCAD / DWG / LISP / accoreconsole | [acad.md](acad.md) | [acad.md](../skills/office-host-collaboration/references/acad.md) |

- 跨软件任务只读取实际涉及的软件文档。
- 真机操作前先读 `.workbuddy/skills/office-host-collaboration/SKILL.md`，再按上表读目标软件技巧。
- `2026-11-*.md` 是只追加的日期日志；有复用价值的结论归入对应软件长期笔记，不在 `MEMORY.md` 堆积细节。

## 公共铁律

- 一律 `task {}` + `let!`／`do!`，禁 `let _ =`（fire-and-forget）；Fact 写 `member this.``中文``() : Task = task { … }`。
- 流程：写 Fact → `dotnet build xUnitHost.slnx -v q`（0 警告 0 错误）→ `xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*键*" -noColor -showLiveOutput` → 动真机 → 汇报四段（做了什么／output／代码与 Fact 名／现场进程）。代码留项目当记录。
- `-m` 已废弃：报 unknown option 却可能退出 0。只单跑相关 Fact，不默认 `-a`；从零起实例用 `requireClean`，不干净就 Skip，绝不关用户实例。
- 别启动任务用不到的软件；一段通道一个 Fact。
- 改用户真文件：备份到项目外 → 逐处核对 → 只改点名处 → Save → 读回 → 必要时用 zip+XML 核磁盘。
- Word、Excel 内容任务不自行生成 PDF 做视觉检查，不做未要求的格式修饰；以内容正确、实用为目标。

## 项目与公共层

- 7 个项目：`OsHost`（STA/Process/TextFile/Rot/Identity）、四家 host、`AcadMgdHost`、`xUnitHost`。全部 Fact 同一个 exe，xunit v3 不能 `dotnet test`。
- `FSharp.AutoLisp` 是本机另一只仓库：不登记进 `xUnitHost.slnx`，只由 `xUnitHost/xUnitHost.fsproj` 用 `ProjectReference` 正常引用。
- 不许私自新建项目。零链接：`<Compile>` 只指本项目文件，不用 `Link`／`..\`。已删：`GeneralAppInfo`／`ProcHost`／`Ready`／`AcadMgdHostXUnit`。
- 挂回只认 PID，ROT 名只作佐证；各软件入口见各自笔记。
- Word/Excel 合作会话：`openSession` → `execByAddress` → `close`；每步用新地址，只有 `Owned=true` 才真关。PowerPoint、AutoCAD 不进这套会话层。
- `OsHost.STA` 全大写（`STA.run`／`STA.runAsync`／`STA.here`）；`STA.fsi` 必须顶层 module + 列 0 的 val。RCW 每一步都要包 `STA.run`。
- 读来路不明文本一律 `TextFile.decodeAllLinesAsync`；递归扫跳过 `.` 开头／`.idx_cache`／`~$`。源文件 UTF-8 BOM + CRLF。

## 报告与验证

- 报告 `Report.title` → `line`／`line2` → `conclusion`，一行一个真实值；断言 `Should.equal 期望 实际`。
- `output` 就是交付报告，必须带 `-showLiveOutput`；测试串行，不并行抢实例。
