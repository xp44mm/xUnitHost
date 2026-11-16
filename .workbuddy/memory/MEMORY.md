# xUnitHost 项目长期笔记

## 铁律
- 真机 Word/Excel/PPT/AutoCAD 干活前，先读 `.workbuddy/skills/office-host-collaboration/SKILL.md`（含 `references/api.md`、`gotchas.md`）。
- AutoCAD 驱动只用 `AutoCADHost.AutoCADTask` 现成函数（命令等 EndCommand、LISP 等 EndLisp、按 PID 挂回），不手拼 `SendCommand`／自订阅事件。
- 访问代码先找 `*Async` 入口，用 `task {}` 串 `let!`／`do!`（不许 `let _ =`）；Fact 写 `member this.``中文``() : Task = task { … }`，别用 `GetAwaiter().GetResult()` 收尾。
- 顺序：**写 Fact → `dotnet build xUnitHost.slnx -v q`（0 警告 0 错误）→ 单跑 `-m "*关键字*" -showLiveOutput` → 才动真机 → 汇报四段**（做了什么／output／代码与 Fact 名／现场进程是否干净）。代码留项目当记录。
- 用户平时开着 Office/AutoCAD：只跑 `-m` 不跑 `-a`；从零起实例的 Fact 用 `requireClean`，不干净就 Skip，**绝不为跑通去关用户实例**。

## 项目与命令
`OsHost`（OS 层／STA／Process／TextFile／Rot／Identity）、`WordHost`、`ExcelHost`、`PowerPointHost`、`AutoCADHost`、`AcadMgdHost`（accoreconsole NETLOAD 插件）、`xUnitHost`（Word/Excel/PPT/COM 与 accoreconsole 那条线**同一个 exe**，**直接跑 exe，不能 `dotnet test`**）。**不许私自新建项目**（这次是用户点名）。
```
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*关键字*" -noColor -showLiveOutput   # 通配符只许首尾
AcadMgdHostXUnit/bin/Debug/net10.0/AcadMgdHostXUnit.exe -method "*关键字*" -noColor -showLiveOutput  # accoreconsole 那条线
```
已删除别再找：`Address.fs`／`ProcHost.fs`（通用起停）及其 Fact（11-13），起停只剩 `Session.fs`；`GeneralAppInfo` 整份（verify／attachWith／defaultAcquire／GeneralDocInfo 及其 Test）；`Ready.fs` 废弃（IsQuiescent 挡不住 RPC_E_CALL_REJECTED）。`Identity.fs` 保留（`type Stamp = Identity`）；黑板文本解析在 `xUnitHost/BlackboardText.fs`。

## 挂回入口（只认这些）
| 程序 | 入口 | 闸门 |
|---|---|---|
| Word | `WordTask.GetApplicationAsync pid`（唯一） | `Host.checkPid` 纯查进程表、同步 faulted；`pidOf` 要 `ActiveWindow` 上溯 `OpusApp`，零文档退到 ROT 名后缀 `!WordVSTO.Instance.<pid>`，都对不上就拒。Fact `-m "*不合格*"`，真机 `XUNITHOST_WORD_PID` |
| Excel | `ExcelTask.GetApplicationAsync pid`（挂回唯一）、`getOrCreateOnSta()`（须已在固定 STA）／`GetOrCreateApplicationAsync()` | `Application.Hwnd`→PID；`ExcelAttachTest.fs`，`XUNITHOST_EXCEL_PID` |
| PPT | `PowerPointHost.Host.GetApplication pid`（`: Result<_,_>`） | 只做方式一 |
| AutoCAD | `AutoCADTask.fs`：`GetApplicationAsync pid`／`commandAsync`／`sendCommandAsync`／`modalAsync`／`openDrawingAsync`／`sendLispAsync`(不等)／`sendLispAndWaitAsync`·`runLispAsync`·`runLispFileAsync`(等 EndLisp) | 参数收 `IAcadApplication`／`IAcadDocument` 接口；`EventPair` 不认 COM |

- ROT 名 ↔ pid 两层：通用 `OsHost.Rot.parse`／`build` 只认「<前缀><pid>」；前缀固化在 `WordHost.Rot`／`PowerPointHost.Rot` 的 `Prefix`；Excel／AutoCAD 只按 `Hwnd→pid`。别手写 `LastIndexOf '.'`。Fact `-m "*ROT 前缀*"`（离线）。
- 独立 `Host.exec*`（要求本机无同类进程）vs 合作 `openSession`→`execByAddress`→`close`；每步用新地址，只有 `Owned=true` 才真关。
- 改用户已打开的真表／真文档：备份到项目目录外 → 逐行核对 → 只改点名处 → `Save()` → 读回 → 另用 zip+XML 核磁盘字节。

## 测试风格
一个类 + `ITestOutputHelper`，Fact `member this.``中文``() : Task = task { … }`，纯函数放模块且类之前。报告 `Report.title` → `line`／`line2` → `conclusion`，一行一真实值；断言 `Should.equal 期望 实际`；必须 `-showLiveOutput`。
- `task {}` 里能 await 就别套 `Report.await`（阻塞，`STA.run` 里会自等死锁）；模块级同步辅助函数里的 `GetAwaiter().GetResult()`／`Report.await` 保留。
- **Word interop 里裸 `Task` 是 Word 的任务对象**：`: Task` 报 FS0193，加 cast 没用，写全限定 `: System.Threading.Tasks.Task`。其它 host 无此冲突，直接 `: Task`。全仓 0 处 `Task<unit>`；`xxxAsync` 一律返非泛型 Task。`Task<'T>` 只取副作用用 `let! _ =`。
- `do! (match …)`／`do! (try …)` 括号独立语句报 FS0792，去掉括号让 `|` 与 `match` 对齐；`}` 缩进 4 结尾后接 `:> Task` 会被当成员结束。
- `let _ = xxxAsync` 是 fire-and-forget（「直线没画上」根因），一律 `let!`／`do!`。

## accoreconsole 插件与 DWG 探针
- `AcadMgdHost`（netstandard2.0／F#）只引 `accoremgd.dll` + `acdbmgd.dll`（`<Private>false</Private>`），**绝不引 acmgd.dll／UI 程序集**，不引 OsHost；不用 NuGet AutoCAD.NET（本机 2020 无 `acmgdcore.dll`），直接 HintPath。输出 `Console.WriteLine` + `ACADMGDHOST_LOG` 日志文件，不用 `Editor`。
- **命名空间坑**：`Autodesk.AutoCAD.ApplicationServices.Application` 在 **AcMgd.dll**；accoremgd 里只有 `...ApplicationServices.Core.Application`（有 `get_DocumentManager`）。取当前库优先 `HostApplicationServices.WorkingDatabase`。
- 守卫：改引用前用 **xUnitHost.exe** 跑 `-m "*AcadMgdGuardTest*"`（3 条：产物 AssemblyRef／fsproj／源码／输出目录、真机 NETLOAD、负向自检）。`readConfig` 只查 `<Reference>`，**`ProjectReference` 到 OsHost 不会被抓**（盲区）。
- `.scr`：`(setvar "secureload" 0)`／`(setvar "filedia" 0)`／`(command "_.netload" "<正斜杠路径>")`／命令名／`_.quit _y`；`/i` 必给种子 DWG。日志证实 CLR 4.0.30319.42000。
- **「不引 OsHost」是架构／部署约定，不是技术禁区**（11-15 实证）：9 个依赖 DLL 齐全时 NETLOAD 跑得通（Process.ids／TextFile／STA.run 都正常）；缺 `OsHost.dll` 时插件加载与命令注册都成功，**一调用命令 JIT 才解析 → accoreconsole exit=1 静默死亡**；只带主 DLL 则明确报 `FileNotFoundException: FSharp.Core`。代价：输出 2→9 个 DLL、带 11 个 P/Invoke（user32／ole32／oleaut32）、CodePages 包进 .NET Framework AppDomain。
- **依赖取舍定论**：插件侧既不引整个程序集也不「重写进程功能」——`OsHost.Process` 是主机侧「谁起的谁关」的进程账本（ids／startedMs／exePath／waitGone／kill／shutdown），插件在 accoreconsole 内没对象可驱动；插件里只有一行 `GetCurrentProcess().ProcessName` 与一行 ASCII 解码，不构成重复。主机侧 `xUnitHost` 已 ProjectReference OsHost，`DwgProbeHost` 用它不受约束。真要共享纯函数走**源码级链接编译**（`<Compile Include="..\...\X.fs" Link="..."/>`）；注意 `TextFile.fs` 编译期需 `System.Text.Encoding.CodePages` 包，`Process.fs` 依赖 `Clock.fs` 不能单文件链接。
- `xUnitHost/DwgProbeHost.fs`（`module XUnitHost.DwgProbe`）是**主机侧**「另起 accoreconsole」的代码，物理与编译都归 `xUnitHost`，插件 fsproj 完全不登记它。一键 `xUnitHost\dwg-probe.cmd "任意.dwg"`，`XUNITHOST_DWG`／`XUNITHOST_ACCORECONSOLE` 可覆盖；产物 `%TEMP%\xUnitHost-dwgprobe\`，原件只读。`.lsp`／`.scr` 纯 ASCII+CRLF 无 BOM、LISP 路径用正斜杠、report.txt 是 GBK、stdout 是 UTF-16LE 无 BOM、读 stdout 前先 Dispose `File.Create`。断言只验自洽，换图可复用。Fact `-m "*DwgProbeTest*"`。

- **零链接原则**（用户 11-15 定）：`<Compile>` 一律指向本项目目录内的源文件，全仓 0 处 `Link`／`..\`；文件物理放在哪个项目就只由哪个项目编译，搬不动（依赖编不过）的就别搬。accoreconsole 那几条 Fact 的 `Report` 用 `xUnitHost/Common.fs` 那份（四个函数逐字相同，曾为它单开一份精简副本，11-15 合并时删掉）；五角星（`Star.fs`／`StarGeometry.fs`）整份住在 `xUnitHost/`——实验代码不该占着插件，插件里已没有它，所以不存在两份副本。
- **合并判据**（11-15）：跨软件传数据（Excel 参数 → 画 DWG）要同一个 exe 里一个 `task {}` 顺序调用，所以 `AcadMgdHostXUnit` 合回 `xUnitHost`。合并不冲突的硬证据：目标框架／x64／三个 NuGet 包／`xunit.runner.json` 两边逐字相同；`AcadMgdHostXUnit` 全程不引任何 AutoCAD DLL（只起外部 accoreconsole 进程），与本进程的 AutoCAD COM Interop 互不相干；守卫 `root()` 上溯四层在 `xUnitHost/bin/Debug/net10.0/` 下仍是仓库根，一行没改。
- **xUnitHost 为什么引 acdbmgd**（11-15）：`Star.fs` 搬进 `xUnitHost/` 后要 `acdbmgd`／`accoremgd` 的元数据，两个 `<Reference>` 保留、`Private=false`（输出目录不复制这两个 DLL）。`ProjectReference ..\AcadMgdHost` 回到 `ReferenceOutputAssembly="false"`（只排构建顺序），插件产物不再复制到 `xUnitHost/bin`。`Star.fs` 在测试进程里**不可调用**（`new Database` 必崩，accoreconsole 又 NETLOAD 不了 net10.0 exe），只是留档。
- **踩过的坑：跨程序集碰 AutoCAD 类型**（11-15，结构已回退但结论仍成立）：若让 `xUnitHost` 真引用 `AcadMgdHost.dll`，`typeof<AcadMgdHost.Entry>` 取 Type 就要解析 `IExtensionApplication` → 当场 `FileNotFoundException: Acdbmgd`；拿程序集只能 `Assembly.Load "AcadMgdHost"`，`Commands`／`Star`／`Probe` 一个都不能碰。护栏 Fact `-m "*纯几何的公开签名*"` 现在扫的是本程序集里的 `XUnitHost.StarGeometry`：公开签名出现 AutoCAD 类型或解析失败即红。

## AutoCAD／LISP 坑
- `.lsp` 必须 GBK+CRLF（UTF-8 BOM 的 `(load ...)` 直接失败）；生成前检查 GBK 字节不含 `"` `\` `(` `)`。`(getvar "PID")` 在 R23.1 返回 nil，证明跑在哪用 `DWGNAME`／`AutoCADVER`；写文件用 `(vl-princ-to-string …)`，别用 `itoa`（nil／实数报错 → 0 字节文件 + 文件锁）。
- LISP 有 `BeginLisp`／`EndLisp`／`LispCancelled`；`(progn …)` 内嵌 command 的 Begin/EndCommand 先走完、最后才 EndLisp → 等跑完只等 EndLisp；EndLisp ≠ 成功，要数据让代码自己写结果文件。多行裸发会被拆成每行一次求值，整段包 `(progn …)` 或走 `(load "...lsp")`。`BeginLisp` 的 FirstLine 能认出是谁的（`AcadBeginEnd.lispMatching`）；acad 自启脚本是 `s::startup`／`s::startup-load`／`(setq Acet:…)`。`sendLispAndWaitAsync` 自带 STA 排队 + per-HWND 串行门，别再套 `STA.run`。

## Excel／XLL 坑
- `Range.Formula` 给自定义函数补 `@`，`Formula2` 不补 → 批量写公式一律 `Formula2`；spill 锚点写前 `ClearContents`。XLL 名公式栏不带前缀、磁盘 XML 才存 `_xll.`；数组函数 = 单锚点 + `<f t="array" ref="...">`。
- `#NAME?`／`-2146826259` 多半是那个 Excel 进程没加载插件，先 `Evaluate` 探测；`0x800A03EC`／静默 `#NAME?` 常是以 `=` 开头的说明文本，写完逐格扫 `Range(addr).Text` 有无 `#`。
- 起 Excel 用 `ExcelTask.getOrCreateOnSta()`（在 `STA.run` 里）或 `GetOrCreateApplicationAsync()`，别自己 Com.create；拿到 app 先 Evaluate 探 `空气体积成分`／`gasMoleEnthalpy`。
- 同会话起不出两本同名工作簿（Open 静默返回 null）→ 先 `File.Copy` 成带来源标记的副本。`Workbooks.Add()` 偶发 `0x800AC472` 局部重试；加表先 Add 再 `Move(Missing, 目标表)`，Move 包 try。

## 约定与坑
- COM 差异：Word Open/SaveAs 是 `obj&`，Excel 是 `object`，**PPT 强类型按值**；`Presentation.Close()` 无参；`DisplayAlerts <- ppAlertsNone`。
- 源文件 UTF-8 BOM + CRLF；子进程中文输出先 `Console.OutputEncoding <- UTF8`；例外 `AcadMgdHost/test/run.cmd` 纯 ASCII 无 BOM。
- `OsHost.STA` 全大写（`STA.run`／`STA.runAsync`／`STA.here`），改 `Sta` 会炸 8 个调用点；`STA.fsi` 是唯一签名文件，必须顶层 `module OsHost.STA` + 列 0 的 `val`（否则 FS0240），对外只有 run／runAsync／here／shutdown。
- 读来路不明文本一律 `TextFile.decodeAllLinesAsync`，别 `File.ReadAllLines`。递归扫跳过 `.` 开头／`.idx_cache`／`~$`；项目根已 git init。

## 转换规则（默认不问）
Word 宏一律不保留，统一 `.docx`（用户 11-11 定）；`DocToDocm` 留着，`XUNITHOST_DOC_KEEP_MACRO=1` 才走。`.xls`→`.xlsx`／`.xlsm`；`.ppt`→`.pptx`／`.pptm`。转一份读回比一份；只删 `canDelete`，删前备份。常驻 Excel 挂回式通道（`.xls` 只走这条）：只用 `ExcelTask.GetApplicationAsync pid`，不新建不 Quit 不 kill，只关自己那本；打开老 `.xls` 会改写原件 → 失败前从备份还原；卡住就重启 Excel。

## P&ID 管线规整（11-16 新增，`PidPipe` / `PidApply` / `PidPipeTest`）
- **规则与执行分离**：`PidPipe.fs` 纯函数（几何 → 施工单纯文本 `LAYER|/DEL|/RUN|/MOVEBLK|/SETLAYER|`，可 diff 可手改）；`PidApply.fs` 起 accoreconsole 执行，工作目录 `%TEMP%\xUnitHost-pidpipe`，**原件只读**，改完 `File.Copy` 到目标。三条 Fact：`*真图清点*`（只读）、`*真图执行*`（另存+读回核对）、`*规则自检*`（离线）。环境变量 `XUNITHOST_PID_DWG`／`_SPEC`／`_OUT`／`_ACCORECONSOLE`。
- **三个容差是被真图逼出来的**：`tolerance=0.35`（轴线聚类，原图最大歪斜 0.25、平行管间距约 2.4）、`joinGap=0.6`（端点吸到块端子，原图最大间隙约 0.5）、`mergeGap=0.06`（同轴合并允许缝）。
- **幂等是硬指标**：二次规整必须「挪块 0」。第一版报「挪块 13」，根因是泵 rot=3π/2 时 `sin` 残留 1e-6 → 坐标带 `-1.2e-6` → 判定要挪。解法：`trig` 里 `cos`/`sin` < 1e-3 归零 + 移动阈值 1e-3。
- **施工单与解析必须一一对应**：`xh-pl` 按 `;` 切点串却拿到 `x1,y1|x2,y2` 整串 → 只画出 1 个点。补 `xh-p1` 单点解析。别用「通用切分」偷懒。
- **中文图层的施工单必须 GBK(936) 写**，否则 LISP 侧图层名乱码、图层建不出。
- **断言按图层过滤**，别对全图几何下判断（原图箭头块 `2A8` 不在参数表，被误报成斜段）。
- `entget` 组码 50 是**弧度**；`entmod` 改 INSERT 组码 10 **必须三维点**（`(list x y (caddr old))`），二维报 `DXF 组不正确: (10)`；`entmake` LWPOLYLINE 必须有 `(100 . "AcDbEntity")(8 . layer)(100 . "AcDbPolyline")(90 n)(70 0)`。
- LISP 遍历 `entnext` 一律 `(and ee ...)` + 计数上限：`(entget nil)` 不报错只空转，曾写出 216MB 文件。
- **`-m` 已废弃**（11-16 实测）：本机 `xUnit.net v3 In-Process Runner v4.0.3`，`-m "*键*"` 报 `error: unknown option: -m` 且**退出码仍为 0**（极易误判为通过）。过滤一律用 `-method "*关键字*"`（另有 `-class`／`-displayName`，带 `-` 后缀为排除），实时输出 `-showLiveOutput`。
- **规整前后的句柄不通用**：旧线 `DEL` + 新线 `RUN` 后句柄全变，原参数表只能对原件用一次。`真图清点` 已加分支：`spec.Assign` 全缺 **且** 图上已有标准图层实体 → 判「已规整」并 Skip；全缺且无标准层仍是「参数表过期」要红。
- **容差必须按图配**（11-16 第二张图）：`Spec.Tol` + 参数表 `TOL|` / `JOIN|` / `MERGE|` 三行，默认 0.35/0.6/0.06。定 `MERGE` 前先量同轴相邻线段的缝分布——缝会聚成几档，每档对应一种符号占位（例：1.0=废断口、2.0=扩张节、4.0=阀门±2、6.0=风机±3），取值要落在「最小那档之上、次小那档之下」。跨图套用 0.06 等于完全不合并。
- **执行机构与阀门同点**：`Piston Actuator Topology` / `Diaphragm Topology` 的插入点与阀门完全重合（d=0.00），必须给和阀门一样的 ±2 + `Holds=true`，否则气动头会被挪到管轴上。
- `Offpage CONNECTOR` 的「断头」是块内自带引线（本图 6 个全是 28.75），不是缺陷；`Fan Topology` 块自带 ±3 断口且两台风机的画法不一样，别当统一占位处理。

## ISO 线型图（11-16 新增，`LtypeSheet` / `LtypeSheetTest`）
- 任务形态：模板新建 DWG → 加载整份 .lin → 逐条画样本线 → 另存。`-method "*ISO 模板*"`，`XUNITHOST_LTYPE_TEMPLATE`／`_LIN`／`_OUT` 可覆盖。
- **加载全部线型用原生命令** `(command "_.-LINETYPE" "_L" "*" xh-lin "")`，别自己解析图案。种子只有 Continuous，加载后 60 条（acadiso.lin 59 条 + Continuous）。
- 模板在 `%LocalAppData%\Autodesk\AutoCAD 2020\R23.1\chs\Template\acadiso.dwt`（**不在** Program Files），.lin 在 `%AppData%\...\chs\Support\`；两处路径都带空格，必须先复制进 `%TEMP%` 纯 ASCII 目录再交给 LISP。
- **复杂 LISP 一律写成独立源文件**（11-16 用户明确要求）：`xUnitHost/lisp/ltype-sheet.lsp` 纯 ASCII + CRLF，fsproj 里 `CopyToOutputDirectory`；F# 只负责读文件 + 替换 `XH_OUT` / `XH_LIN` / `XH_SAVE` 三个占位符（`XUNITHOST_LTYPE_LISP` 可覆盖源文件）。**不许嵌在 F# 里拼**——`@""` 逐行拼和三引号原样字符串都不行：一个多余的右括号只换来 accoreconsole 一句「错误: 输入的列表有缺陷」，不给行号，报告文件根本不会生成。脚本每个 `defun` 单独闭合、每行自平衡、`(cons k v)` 代替点对引号，改完单独跑括号平衡检查。
- `(command "_.SAVEAS" "" path)` 空回复 = 默认 2018（成品头 AC1032）。画在纯 ASCII 临时路径、再由本进程 `File.Copy` 到中文目标。

### P&ID 轴线聚类的三条硬规矩（11-16 第三张图逼出来的，别再犯）
- **`cluster` 必须单链**（跟组内最大值/相邻值比）。`v - lower <= tol` 是直径聚类，分组会随组内成员增减而变，**规整过的图再规整一次就多出一档 0.3 的错位**（不幂等）。
- **簇代表值按「该位置最长单段」定，块端子权重 0**。按段数选会被一串短碎引线拽走，按总长选也会（碎段多时总和反而更大）。主管连续→单段长；引线碎→每段短。端子只负责"这块所在轴必须存在"，不参与定轴。
- **看见 1.0 的缝先查中点有没有块**：正对 `sensing tap` 就是取压口占位，绝不能合并（`MERGE` 必须 < 1.0）；没有块才是废断口。反过来，`sensing tap` 这种"插入点天生不在管轴上"（偏 0.5~1.0）的块**不要登记进 portTable**，否则它的 priority 3 会把整条主管平移过去。
- **画成线的设备图案不能当管道重建**：闭合多段线、点≥3 且总长<4 的锯齿、U 型小件、平行双线——按句柄列排除清单，不进参数表。SGH 图上有两片（顶部声波吹灰器、右侧箱体），盲重建会毁掉设备符号。
- **写回前按句柄集合核对**：`现在图实体 - spec 句柄 = 应保留`，与结果图比对必须丢失 0 个。图可能在操作期间被外部重存/改过（SGH 就发生了：106821→86828 字节、252→220 段），只看段数会误判。
