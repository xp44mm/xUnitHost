---
name: host-collaboration
description: 在 xUnitHost 工作区驱动 Word、Excel、PowerPoint 或 AutoCAD 时使用。入口只载任务编排、执行流程、软件操作经验与汇报规则；代码规范、API、编译运行见项目根 README.md。执行前按任务读取目标项目下的 word-tips.md、excel-tips.md、powerpoint-tips.md 或 acad-tips.md。
agent_created: true
---

# 在 xUnitHost 里驱动 Word / Excel / PowerPoint / AutoCAD

> 代码规范、API、编译运行见 [README.md](../../../README.md)。本入口只留指挥层：任务编排与执行流程。

## 最佳实践

「饿汉式打开、懒汉式关闭」执行任务挂回已经打开的实例/文件，避免频繁开关。

 1. 饿汉式打开：感觉可能用到就立刻打开，比如你感觉要用excel，立刻挂回/打开excel，在获得相关excel文件名后，立刻挂回/打开这个文件。
 2. 读写（可多轮，对象一直在内存），不负责打开或关闭，你不要在代码中有处理文件没有打开的异常捕获，直接抛出异常给大模型，让大模型去重新回到第1步。
 3. 懒汉式关闭：默认不关，只有确实需要时才关（如人类明确指示、打开文件太多、内存紧张等）；类似 GC 的延迟回收，不到确实需要不动手，触发者是编排层（人类/人工智能判断），不是运行时自动。

解读：

- **两端是标准函数，中间是自定义 Fact**：启动/挂回、打开、存盘是固定套路，封成标准函数直接调（具体 API 见 README.md）；关闭不设默认收尾，只有确实需要时才调收摊函数。中间的访问函数随任务变化，要不断写新的 Fact。
- **启动和操作不放在同一个 Fact**：落单的进程/文件才好追踪；操作 Fact 只读写，崩了不牵连开关，重跑安全。
- **交接活现场，默认不收摊**：启动 Fact 交回 PID + 启动时间 + 文件全名，下一步凭它回来续接；借用的实例/文件一个字不动，自己起的也默认留着交差，只有确实需要时才关。
- **交接要能落盘**：状态写成 `%TEMP%` 里的小状态文件（PID、启动毫秒、归属、路径），跨进程也能接；回来时核 PID 与启动时间，对不上就拒接，不猜、不新建。
- **读写段不碰进程、不开关文件**；只在内存里反复读写。省资源靠收窄操作范围、用副本隔离，不靠关掉已完成的本；已开的留着，只有确实需要时才关。
- **四家同口径**：Word、Excel、PowerPoint、AutoCAD 都遵守这个规律。
- 报告写明本 Fact 是哪一段、交接给下一步什么，并提示下一步的 `-method` 关键字。

## 汇报

1. **做了什么**：一句话说清最终目的。
2. **结果**：贴相关 Fact 的 output，去掉 `[OUTPUT]` 和测试类名，不只说成功。
3. **留下的代码**：文件与 Fact 名，说明可重跑。
4. **现场干净**：只列本次相关进程；自己起的实例默认留着交差、如实列出，用户原有进程不算残留，确认没有意外泄漏的进程。

## 按需读取

先读本入口，再只读目标软件一份技巧。跨软件任务只读实际涉及的几份。

| 任务 | 必读技巧 |
|---|---|
| Word / DOC / DOCX / DOCM | [WordHost/word-tips.md](../../../WordHost/word-tips.md) |
| Excel / XLS / XLSX / XLSM / XLL | [ExcelHost/excel-tips.md](../../../ExcelHost/excel-tips.md) |
| PowerPoint / PPT / PPTX / PPTM | [PowerPointHost/powerpoint-tips.md](../../../PowerPointHost/powerpoint-tips.md) |
| AutoCAD / DWG / LISP / accoreconsole | [AcadHost/acad-tips.md](../../../AcadHost/acad-tips.md) |

- 公共会话、`OsHost`、地址指纹、文本读取、COM/STA、F# 坑位等代码细节见项目根 [README.md](../../../README.md)。
- 项目记忆同样按需：[.workbuddy/memory/MEMORY.md](../../../.workbuddy/memory/MEMORY.md) 是索引；细节已归各项目：[WordHost/word.md](../../../WordHost/word.md) / [ExcelHost/excel.md](../../../ExcelHost/excel.md) / [PowerPointHost/powerpoint.md](../../../PowerPointHost/powerpoint.md) / [AcadHost/acad.md](../../../AcadHost/acad.md)，执行步骤见同项目 `*-execution-steps.md`，通用流程见 [xUnitHost/xunit-execution-steps.md](../../../xUnitHost/xunit-execution-steps.md)。
