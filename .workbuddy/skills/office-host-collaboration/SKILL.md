---
name: office-host-collaboration
description: 在 xUnitHost 工作区驱动 Word、Excel、PowerPoint 或 AutoCAD 时使用。入口只载公共的项目边界、Fact 闭环、STA、会话、真文件保护与汇报规则；执行前按任务读取 references/word.md、excel.md、powerpoint.md 或 acad.md，不预读无关软件。
agent_created: true
---

# 在 xUnitHost 里驱动 Office / AutoCAD

## 项目边界

解决方案七个项目：`OsHost`、四家 host（`WordHost` / `ExcelHost` / `PowerPointHost` / `AutoCADHost`）、accoreconsole 插件 `AcadMgdHost`、测试程序 `xUnitHost`。

- 不许私自新建项目；往现有项目加文件可以，要开新项目先问用户。
- xunit v3 直接跑 exe，不能 `dotnet test`；测试串行，不并行抢实例。
- 所有 Fact 走 `GuardedFact` 闸门（`xUnitHost/GuardedFact.fs`）：默认 Skip，必须带环境变量 `XUNITHOST_RUN_FACTS=1` 才执行。这是防误跑有副作用 Fact 的全局保险，运行时若还 Skip，看是不是该 Fact 自己的 PID／commit 闸门。


## Fact 与 output

- Fact 直接返回 `Task`：`member this.``中文一句话``() : Task = task { … }`。
- 类型用 class，构造函数注入 `ITestOutputHelper`；不要模块级 `let` Fact。
- 访问代码优先 `*Async` 入口，用 `let!`／`do!` 串接；禁 `let _ = xxxAsync`。
- 同步入口排进固定 STA：`let! x = STA.runAsync(fun () -> …).Unwrap()`。
- RCW 的每一步读写仍包 `OsHost.STA.run`／`STA.runAsync`。
- 不在 STA 内用阻塞等待；不用 `.GetAwaiter().GetResult()` 给异步 Fact 收尾。
- Word 的 `Task` 类型冲突及各家互操作差异见对应软件技巧。

`output` 是交付报告，不是调试打印：

- `Report.title` 标题 → `Report.line`／`line2` 真实事实 → `Report.conclusion`。
- 一行一个真实值：PID、全名、地址、改前值、读回值、保存时间、报错原文。
- 断言 `Should.equal 期望 实际` 放在报告行之间；失败时现场已留下。
- 公共报告工具在 `xUnitHost/Common.fs`，时间用 `Report.clock`，别各写一套。
- `-showLiveOutput` 不能省，否则 xunit 收走 output，只剩 Summary。

## 最佳实践

harness要利用xunithost去完成一项复杂的、多轮的任务，最少思考、最少出错、最少轮次的最简做法：

```text
启动/挂回 → 开相关文件（遇到的所有文件打开随时准备读写）  →  读写（可多轮，对象一直在内存）  →  存盘/放弃 + 关闭所有文件 + 还原用户配置 + 最后退进程
   建场          干活                    收摊
```

- **两端是标准函数，中间是自定义 Fact**：启动/挂回、关闭/收摊是固定套路，封成标准函数直接调；中间的访问函数随任务变化，要不断写新的 Fact。以 Excel 为例：
  - 标准函数：`ExcelTask.BeginBatchAsync (StartOwn | BorrowRunning pid? | AlreadyOpen pid | Resume(pid, startedMs, owned))` 负责起/挂并交回 `BatchSession`（PID、启动毫秒、归属）；`ExcelTask.FinishBatchAsync` 按归属 Quit/kill 并还原配置；开/关文件用 `OpenBatchBookAsync` / `FindOpenBatchBookAsync` / `CloseBatchBookAsync`，存盘用 `SaveBatchBookAsync`。两端只管开关与归属，不夹带业务。
  - 自定义 Fact：中间的读写没有万能入口。比如「情况2 操作」只做 D7 读回、H2 写 `批量情况2`，就新建一条 Fact，里面调 `ReadCellsAsync` / `WriteCellsAsync`，传自己的表、地址、值；`批量情况3` 再写一条。表、地址、值变了，Fact 就换，标准函数不动。
  - 标准函数负责进程/文件的生命周期，自定义 Fact 只使用内存里的 `BatchBook`；前者不替你读写，后者不碰开关。
- **启动和操作不放在同一个 Fact**：落单的进程/文件才好追踪；操作 Fact 只读写，崩了不牵连开关，重跑安全。
- **开关动作成对**：谁起谁收。启动 Fact 交回 PID + 启动时间 + 文件全名，收摊 Fact 凭它回来；借用的实例/文件一个字不动。
- **交接要能落盘**：状态写成 `%TEMP%` 里的小状态文件（PID、启动毫秒、归属、路径），跨进程也能接；回来时核 PID 与启动时间，对不上就拒接，不猜、不新建。
- **读写段不碰进程、不开关文件**；只在内存里反复读写。需要省内存时，优化也只发生在这一段：已完成的文件关掉、暂不用的推迟打开，开/关仍成对留痕。
- **四家同口径**：Word、Excel、PowerPoint、AutoCAD 都遵守这个规律。
- 报告写明本 Fact 是哪一段、交接给下一步什么，并提示下一步的 `-method` 关键字。

### 最佳实践进阶

- 确定不再使用的文件可以提前关闭。
- 暂时不需要的文件，可以直到需要时候再打开。

## 其他快捷模式

单一任务可以放在一个Fact中，注意完整性
- 完整成对的启动/收摊一个进程，如自己启动Excel，开一个文件，读写，存盘，关掉文件，退出Excel。
- 已经存在的进程，完整开关文件。如开一个文件，读写，存盘，关掉文件，不退出Excel。


## 铁律：先写代码，编译、测试，再执行

1. 把任务写成或改成一个 F# Fact，留在 `xUnitHost/*Test.fs`。
2. `dotnet build xUnitHost.slnx -v q`，必须 0 警告 0 错误。
3. 只跑相关 Fact：`XUNITHOST_RUN_FACTS=1 xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*关键字*" -noColor -showLiveOutput`。不要默认全量；少了 `XUNITHOST_RUN_FACTS=1` 全是 Skip。
4. 真机执行后，代码留在项目里作为可重跑记录；不写一次性 COM 脚本。
5. 汇报四段：做了什么、Fact output、代码与 Fact 名、现场进程。

禁止跳过编译、在 PowerShell 里手搓 COM、改完不跑就报完成。`-m` 已废弃，报 unknown option 时退出码也可能是 0，不能当通过。

## 公共代码位置

| 内容 | 位置 |
|---|---|
| 报告、认人、忙重试 | `xUnitHost/Common.fs`：`Report` / `Doc` / `Busy` |
| Word/Excel 会话 | `xUnitHost/Session.fs` |
| 批量转换分派 | `xUnitHost/ConvertCore.fs` + `Convert.fs`；具体实现归各 host |
| STA、进程、窗口、COM、ROT、身份 | `OsHost` 对应源文件 |
| 未知编码文本 | `OsHost/TextFile.fs`，一律 `TextFile.decodeAllLinesAsync` |
| 软件专属实现与 Fact | 见对应软件技巧，不堆进公共入口 |

## 命令

```bash
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*关键字*" -noColor -showLiveOutput
bash .workbuddy/skills/office-host-collaboration/scripts/run-facts.sh -m "*关键字*"
```

脚本参数 `-m` 是脚本自己的过滤参数，会转成 exe 的 `-method`；不要把 exe 的已废弃 `-m` 重新写进命令。脚本 `-a` 全量、`-n` 跳过编译，仅在确实需要时使用。

## 汇报

1. **做了什么**：一句话说清最终目的。
2. **结果**：贴相关 Fact 的 output，去掉 `[OUTPUT]` 和测试类名，不只说成功。
3. **留下的代码**：文件与 Fact 名，说明可重跑。
4. **现场干净**：只列本次相关进程；确认没有自己造成的残留，用户原有进程不算残留。

## 按需读取

先读本入口，再只读目标软件一份技巧。跨软件任务只读实际涉及的几份。

| 任务 | 必读技巧 |
|---|---|
| Word / DOC / DOCX / DOCM | [references/word.md](references/word.md) |
| Excel / XLS / XLSX / XLSM / XLL | [references/excel.md](references/excel.md) |
| PowerPoint / PPT / PPTX / PPTM | [references/powerpoint.md](references/powerpoint.md) |
| AutoCAD / DWG / LISP / accoreconsole | [references/acad.md](references/acad.md) |

- [references/api.md](references/api.md)：只有涉及公共会话、`OsHost`、地址指纹或文本读取时才读。
- [references/gotchas.md](references/gotchas.md)：只有排查跨软件测试、COM/STA、F# 或测试卫生问题时才读。
- 项目记忆同样按需：`.workbuddy/memory/MEMORY.md` 是索引，细节在同目录 `word.md` / `excel.md` / `powerpoint.md` / `acad.md`。

