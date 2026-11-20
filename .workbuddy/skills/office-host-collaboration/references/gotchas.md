# 公共踩坑记录

本文件只留跨软件问题。专属坑按需读取：[Word](word.md) / [Excel](excel.md) / [PowerPoint](powerpoint.md) / [AutoCAD](acad.md)。

## 测试框架

- xunit v3 不能 `dotnet test`，直接跑 `xUnitHost/bin/Debug/net10.0/xUnitHost.exe`。
- 并行必须靠 `xUnitHost/xunit.runner.json` 的 `parallelizeTestCollections: false` 并复制到输出目录；仅程序集特性可能无效。
- xunit v3 对 string 的 `Assert.NotEqual(a,b)` 可能有 `'T` vs `'T seq` 二义性，用 `Assert.True(a <> b)`。
- `-m` 已废弃且可能报错后退出 0；过滤必须 `-method`，实时报告必须 `-showLiveOutput`。

## COM 与 STA

- 所有 COM 调用排在同一个固定 STA；临时 STA 退出后没人给长期 RCW 泵消息。
- RCW 按 IUnknown 身份缓存；同一指针可能返回同一 RCW。随手 `FinalReleaseComObject` 可能把会话地址簿持有的对象一起拆掉。
- netstandard2.0 没有部分 `Marshal.GetActiveObject` / `Type.GetTypeFromProgID` API，项目用 ole32／oleaut32 P/Invoke。
- ROT 的 `Register` 是服务端能力；客户端不要拿别人的代理登记。Office 已登记时只取现成对象。
- 多实例时枚举 ROT 或 `GetActiveObject` 容易认错；挂回必须核 PID，对不上拒绝。
- `GetApplicationAsync` 只负责取对象；之后每一步 RCW 读写仍包 `STA.run` / `STA.runAsync`。
- 只碰自己起的进程：起实例前后扫同名进程，差集才是本次所有；用户原有实例不动。
- 各软件窗口类、ROT 名、关闭方法和参数类型见对应软件文档。

## 地址与指纹

- 每步用新地址；保存后保存毫秒和路径指纹可能变，旧地址被拒是正常保护。
- 被拒时用错误信息给出的新地址，不自拼、不硬塞旧地址。
- 按地址回来只接现成实例；用 `GetOrCreateApplication` 会在没人接时静默新建，身份就错了。
- 多实例时身份核不清就报错，不退回「随便接一只」。
- 文档级路径、保存时间和 PID 都要写进报告，便于失败后交接。

## F# / 互操作公共坑

- byref 参数不能在 lambda 里临时取地址（FS0421）：先 `let mutable x: obj = box v`，再 `f(&x)`。
- 不要假设三家 Office 参数一致；Word `obj&`、Excel 按值 object、PowerPoint 强类型按值的细节已拆到各文档。
- F# 不允许 `try/with/finally` 写在一起：先 `let outcome = try body() with ex -> …`，再单独 finally 收尾。
- 子进程中文输出：子进程 `Console.OutputEncoding <- Encoding.UTF8`，父进程 `StandardOutputEncoding` 也设 UTF-8。
- 项目源文件统一 UTF-8 BOM + CRLF，特殊脚本例外必须在对应软件文档明确记录。

## `task {}` 与异步 Fact

- Fact 直接 `member this.``中文一句话``() : Task = task { … }`，不要同步阻塞收尾。
- `let!` / `do!` 不许省；`let _ = xxxAsync` 是 fire-and-forget。
- `Report.await` 等阻塞方式不能在 STA 内用，会自等死锁；串下一段用 `STA.runAsync(...).Unwrap()`。
- 库里同步 Host 入口不会自动切线程；排进固定 STA 或优先用成品 `*Async`。
- RCW 取回后不等于可跨线程任意使用，await 后每步仍包 STA。
- Word 的 `Task` 命名冲突见 [word.md](word.md)。

## 转换与真文件

- 转完立刻读回比对，一致才成功；不一致保留原件，绝不先删后转。
- 判不出宏就失败并保留原件，绝不猜「没宏」；具体默认格式按软件不同。
- 删之前先清只读属性；压缩包／邮件来的文件可能带 ReadOnly。
- 删原件只认核对通过清单，逐份打印；清单若按首列匹配，注意 BOM 可能让第一行匹配失败。
- 改用户真文件先备份到项目外，认人、只改点名处、保存、读回；不要为视觉检查额外生成未要求的文件。

## 文本读取

- 一律 `OsHost.TextFile.decodeAllLinesAsync`；它同时处理 BOM／ASCII／UTF-8／GBK 与三种换行。
- `File.ReadAllLines` 默认 UTF-8，GBK LISP／老日志／插件结果可能乱码或抛 `DecoderFallbackException`。
- 手切行常只认 `\r\n`，或 split 后多一个末尾空行，后续行号和计数全偏。
- 无 BOM 且 UTF-8／GBK 都合法时报 `utf-8|gbk` 是设计行为；接受歧义或用已知内容锚定，不硬断言某一种。
- 读取宽松不改变写入约定：项目文本仍 UTF-8 BOM + CRLF。

## 测试卫生

- 依赖「起初没有进程」就在 Fact 开头 `requireClean`；环境不干净 `Assert.Skip`，不报红、不关用户程序。
- 一段通道一个 Fact，别顺手拉起用不到的软件；只跑相关 `-method`，不默认全量。
- 中途失败用 `try/finally` 收自己起的 host，否则残留会影响后续测试。
- 临时文件放 `%TEMP%` 独立目录，finally 清理；用户文件和备份不在临时清理范围。
- 报告写进构造函数注入的 `ITestOutputHelper`；模块级 `let` Fact 拿不到。
- 「第二个进程」用 `Report.selfExe()`；子进程回话写文件，不从混有 runner 输出的 stdout 挑数据。
- stdout / stderr 要并行抽，避免管道写满僵住。
- 黑板展示文本解析只留测试项目；不要把插件排版变成 `OsHost` 隐含契约。
- 身份认不出就拒绝，不以「没有反证」为通过。
