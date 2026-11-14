# AutoCAD 自动化笔记：早绑定 R23 的坑与实测结论

全部在本机实测（AutoCAD 2020 / `23.1s (LMS Tech)`，.NET 10，早绑定 `Autodesk.AutoCAD.Interop` 23.1.0.0）。

## 1. 互操作程序集：没有强名称、不在 GAC

```
Autodesk.AutoCAD.Interop,        Version=23.1.0.0, PublicKeyToken=null
Autodesk.AutoCAD.Interop.Common, Version=23.1.0.0, PublicKeyToken=null
```

- 就在安装目录（`C:\Program Files\Autodesk\AutoCAD 2020\`），**GAC 里没有** → 必须 copy local。
- `EmbedInteropTypes=false`：设 true 会把 `[ComImport]` 类型内嵌，运行期抛 `TypeLoadException` / `MissingMethodException`。
- .NET Framework 时代的程序集被 `net481` 与 `net10.0-windows` 引用都**加载成功**：互操作程序集只是 IDispatch 元数据，
  RCW 由运行时提供。两条 TFM 下实测五条命令全通（对照见 §5.6）。
- 类型库原件：`C:\Program Files\Common Files\Autodesk Shared\acax23enu.tlb`（AutoCAD 专有）+ `axdb23enu.tlb`（ObjectDBX 共享）。

## 2. 早绑定比晚绑定多出来的东西

| | 早绑定 | 晚绑定 |
|---|---|---|
| 成员名写错 | 编译失败 | 运行时 `DISP_E_UNKNOWNNAME (0x80020006)` |
| 参数类型错 | 编译失败 | 运行时 `DISP_E_TYPEMISMATCH` |
| 枚举 | `AcWindowState.acMin` | 得写 `2` |
| 集合元素 | `blocks.Item(i)` 直接得 `AcadBlock` | 得自己 `get/item` 再转 |
| 点参数 | 仍是 `object`（SAFEARRAY），要 `:?> float[]` | 一样是 `object` |

结论：早绑定把「最常见的错」提前到编译期，但**点/数组参数仍是 object**，那部分该炸还是运行时炸。

## 3. 这个类型库里和想象不一样的几处

- **`AcadDocument.Saved` 是只读属性**。VBA 里能 `ThisDrawing.Saved = True`，.NET 互操作里写不了
  （F# 直接 FS0810「无法设置属性 Saved」）。所以退出前想让图「不脏」，只能用
  `doc.Close(box false, Type.Missing)` 关掉且不保存。
- **`Documents.Open(Name, ReadOnly, Password)`**：`Password` 传 `Type.Missing`，`ReadOnly` 传 `bool`。
- **`Documents.Add(TemplatePath)`**：模板传完整 `.dwt` 路径，`Documents.Add(box path)`。参数省略就走默认模板。
- **`Document.SaveAs(FileName, FileType, SecurityParams)`**：`FileType` 用 `box AcSaveAsType.ac2018_dwg`
  （或 `ac2018_Template` / `ac2018_dxf`）；`SecurityParams` 传 `Type.Missing`。**本版本用它成功保存过 dwg 和 dwt**，
  没有出现旧笔记里说的「偶发挂死」（那多半是命令式 SAVEAS 的问题）。
- **点坐标一律 `object`**：`AddLine(object, object)`，传 `box [|0.0;0.0;0.0|]`；
  读回来 `line.StartPoint :?> float[]`。
- **集合是 1 基**：`doc.Layers.Item(1)`。空集合取 `Item(1)` 抛异常，先看 `Count`。
  删除时**从后往前**遍历，删除会让后面的索引前移。
- **`AcadDocument.FullName` 在 SaveAs 之后变成新路径** —— 可以当「确实换文件了」的信号。
- **`GetVariable` 遇到不存在的变量会抛**，跨版本读变量一律 `try … with`。
- **`Application.Version`** 返回 `23.1s (LMS Tech)`：主版本取前导数字，`(LMS Tech)` 是许可类型后缀。

## 4. 不用 `SendCommand` 的理由（这一版已整条移除）

1. **它是投递，不是执行**。返回 ≠ 跑完，必须等 `GetAcadState().IsQuiescent`。
2. **命令串必须以 `\n` 结尾**，少了就停在命令行不提交，看起来「什么都没发生」也不报错。
3. **连续空行 = 连续回车 = 重复上一条命令**，很容易变成死循环。
4. 结果依赖 `FILEDIA`/`CMDDIA`/`EXPERT`/界面语言/图元锁状态 —— 换个图、换台机器就不一样。
5. 失败静默：被吞掉的命令既没有返回值也没有异常，只能从文件大小变化去猜。

替代方案：全部用 ActiveX API（`Documents.Open/Add`、`SaveAs`、`Close`、`AddLine`、集合 `Delete()`）。
拿不到的能力（`AUDIT` 修错之类）回插件做，不要回头加 `SendCommand`；`PURGE` 已用纯 ActiveX 实现，`PLOT` 走 `Document.Plot`。

## 5. `RPC_E_CALL_REJECTED` 是常态，必须重试（本版最重要的一条）

```
0x80010001 RPC_E_CALL_REJECTED          "被呼叫方拒绝接收呼叫"
0x8001010A RPC_E_SERVERCALL_RETRYLATER
```

AutoCAD 在加载图形、重生成、刷界面时，会把进程外的调用直接打回。实测频率：

- 一次 9 个 `SetVariable` 的循环里，**前 4 个成功、后 5 个被拒**；
- 连着读几个 `GetVariable`，中间会抽一两个被拒；
- `Documents.Add` / `Open` 之后紧接着的第一个调用容易被拒。

**危险之处**：如果这几处写成 `try … with _ -> ()`（为了「删不掉的跳过」这类逻辑），
被拒就等于**静默失败**，看起来一切正常但设置只写进去一半。`template` 命令最初就掉进这个坑：
报「写入 9 个」，实际生成的 dwt 里一个都没有。

处理：`Host.retryBusy 超时 (fun () -> 调用)`，忙就等 200 ms→1 s 退避重试，超时才把真实异常抛出。
要包住的地方：`Add`/`Open`/`SaveAs`/`Close`/`Quit`/每次 `SetVariable`/整段属性读取/每次 `Delete()`。

### 5.1 `IMessageFilter`：官方解法，本项目已启用（配对照错的那一版）

社区和 Autodesk 官方给的解法就一个：给**调用方线程**注册 COM 消息过滤器，让 COM 运行时替你重投。

原始出处（Kean Walmsley / Autodesk，2010-02）：
<https://keanw.com/2010/02/handling-com-calls-rejected-by-autocad-from-an-external-net-application.html>
要点：AutoCAD 2010 Update 1 起，WPF 做布局时会 `Dispatcher.DisableProcessing()`，
此时收到入站 COM 调用宁可**拒绝**也不冒崩溃风险 —— 所以是「回来再问一次」而不是错误。
VB6 运行时会自动重试（`CreateObject` 时代没人见过这错），.NET 不会，得自己实现：

| 方法 | 返回值 | 含义 |
|---|---|---|
| `HandleInComingCall` | `0` | `SERVERCALL_ISHANDLED`，照收 |
| `RetryRejectedCall` | `1000` | ≥100 即「等这么多 ms 再重试」，这里 1 秒一次，直到成功 |
| `MessagePending` | `1` | `PENDINGMSG_WAITNOPROCESS`，原地等，不派发消息（避免重入） |

**F# 版的坑（踩过，崩了半小时）**：`CoRegisterMessageFilter` 要的是 `IMessageFilter` 的**接口指针**，
不是 `IUnknown` 指针。写成 `extern int CoRegisterMessageFilter(obj, nativeint)` 时，
`obj` 按 VARIANT/`IUnknown` 封送，ole32 拿到后用错的虚表槽去调 `HandleInComingCall`，
跳到野地址 → 随机 `0xC0000005`，崩点还漂移（`AddLine`、`IsQuiescent`、`CoRegisterMessageFilter` 本身都出现过）。
一度误判成「IMessageFilter 在 .NET 下不可用」，实际是绑定写错了。正确写法：

```fsharp
[<ComImport; InterfaceType(ComInterfaceType.InterfaceIsIUnknown); Guid("00000016-0000-0000-C000-000000000046")>]
type IComMessageFilter =
    [<PreserveSig>] abstract HandleInComingCall : int * nativeint * int * nativeint -> int
    [<PreserveSig>] abstract RetryRejectedCall : nativeint * int * int -> int
    [<PreserveSig>] abstract MessagePending : nativeint * int * int -> int

[<DllImport("ole32.dll")>]
extern int CoRegisterMessageFilter (nativeint, nativeint)   // 两个都是接口指针，不是 obj/byref<obj>

let install (filter: IComMessageFilter) =
    let p = Marshal.GetComInterfaceForObject(filter, typeof<IComMessageFilter>)  // 关键：按 IID 做 QI
    CoRegisterMessageFilter(p, 0n) |> ignore
```

三条纪律：
1. **每个发起 COM 调用的 STA 线程各注册一次**（过滤器是线程亲和的，不是进程级的）；
2. **留住托管引用**（`let mutable registered = ...`），被 GC 掉 COM 手里就是野指针；
3. 必须 `[<PreserveSig>]`，否则失败的 HRESULT 会被翻译成异常，重试逻辑直接失效。

现在 `Host.fs` 里是**两层叠加**：过滤器负责日常（透明重投，业务代码看不见）；
`retryBusy` 负责兜底与**上界**（过滤器会一直等，AutoCAD 真卡死时它不会自己放弃；
`retryBusy` 带超时，超时把真实 HRESULT 抛出来）。

实测（AutoCAD 2020 / 23.1s / .NET 10）：`info`（2 图 21.8 s）、`demo`（按模板建图+画线）、
`purge`（5 项清理）三条命令全部 exit 0，`acad.exe` 残留 0，多次重复无 `0xC0000005`。

## 5.2 COM 集合的索引基址不统一（静默少一项的元凶）

`AcadBlocks` 实测 **0 起**：`Count = 10` 时 `Item(10)` 报
`DISP_E_BADINDEX`（`Value does not fall within the expected range.`），`Item(0)` 能取到块。
而 `AcadLayers` / `AcadLineTypes` 等多数集合是 1 起。

后果比报错更坏：按 1 起遍历 `AcadBlocks`，循环最后一次取值抛错；那行若被 `try/with` 兜住，
就变成**静默少处理最后一个块**。`Purger` 的删除结果看起来没变（因为漏掉的恰好是
`*Model_Space` 这类删不动的布局块），但索引错位本身就是随时会咬人的隐患。

处理：`Host.eachItem` 先探 `Item(0)` 定基址，再按基址遍历。**不要**在任何地方假设 1 起。

另外两条同源的事实：
- `AcadModelSpace` 不是 `AcadBlock`，要统一遍历空间就从 `doc.Layouts.Item(i).Block` 拿（Layouts 含 Model）；
- `AcadBlocks` 没有 `Has`，判断块在不在只能 `Item(name)` 试探。

## 5.3 ActiveX 相对 ObjectARX 的能力缺口（实测确认）

| 能力 | ObjectARX（进程内） | ActiveX（进程外 COM） |
|---|---|---|
| 读扩展字典 / `ACAD_ENHANCEDBLOCK` 求值图 | ✅ | ❌ 无字典接口 |
| 按原生类名判 `AcDbDynBlock*` | ✅ `GetRXClass().Name` | ❌ 只有 `ObjectName` 且拿不到非实体对象 |
| 动态块转静态块 | ✅ 删求值图 | ❌ `ConvertToStaticBlock` 未在本类型库暴露 |
| 动态块**参数**读写（可见性/距离/角度…） | ✅ | ✅ `GetDynamicBlockProperties` + `Value` |
| 块预览位图 | ✅ `Internal.Utils.GetBlockImage` | ❌ |
| 给已有块参照追加属性参照 | ✅ `AttributeCollection.AppendAttribute` | ❌ |
| 事务内批量改写 + 一步 UNDO | ✅ | ❌（改用 `Close(false)` 丢弃） |
| 块定义改名 / 单位 / 缩放 / 说明 | ✅ | ✅ `Name`、`Units`、`BlockScaling`、`Comments` |
| 块参照属性读写 | ✅ | ✅ `GetAttributes()` + `TextString` |

所以「整文件批处理」里，凡是要动**非实体数据库对象**（字典、求值图、参数/动作对象）的，
COM 这条路走不通，只能留在进程内插件里。

**据此定的分工（2026-11-01 落地）**：主机里**不放**这些能力，连「扫一下报告一下」的空壳也不放 ——
空壳最容易让后来的人（包括大模型）误以为主机能办，然后一路踩到底。四条全部回插件：

| 能力 | 插件命令 |
|---|---|
| 动态块转静态 | `StripDynamicBlocks` / `动态块转普通块`（诊断：`CheckStripDynamicBlocks` / `检查动态块`） |
| 块预览位图 | `ExportBlockThumbnails` / `导出块缩略图`（每块一张 PNG）；sqlite 的块清单由主机 `blocks export` 出，不建位图列 |
| 给已有块参照补属性参照 | `CopyBlockAttributes` / `复制块属性` |
| `AUDIT` 修错 | `AuditDrawing` / `体检` |

判据一句话：**能在 ActiveX 里干净做完的才留主机；做不干净的一律回插件。**

### 5.3.1 但「不能转静态」≠「不能动动态块」（实测，2026-11-01）

这张表最容易被误读成「动态块一概碰不了」。实际不是：**块的参数完全能读能写**，缺的只有求值图本身。

编译期两句话就能验：

```fsharp
let f (b: AcadBlock) = b.ConvertToStaticBlock "X"        // error FS0039：类型里没有这个成员
let g (br: AcadBlockReference) = br.GetDynamicBlockProperties()   // 编过
let h (p: AcadDynamicBlockReferenceProperty) = p.Value            // 编过，且有 set_Value（可写）
```

（字符串里搜得到 `ConvertToStaticBlock` 不代表能用 —— 它在类型库里，但没暴露成 `AcadBlock` 的成员。）

用 AutoCAD 自带样例 `Sample/zh-cn/Dynamic Blocks/Mechanical - Metric.dwg` 实测（`blocks dynprops`）：

```
动态块参照 6 个
  六角螺母 - 公制 [句柄 103] 用户参数 4 个（另隐 3 个 Origin 内部参数）
      尺寸             = M10  可选：M3|M4|M5|M6|M8|M10|M12|M14
      内径             = 4.25  可选：1.275|1.65|2.1|2.55|3.4|4.25|5.125|6
  六角圆柱头立柱 (侧视图) - 公制 [句柄 157] 用户参数 14 个（另隐 12 个 Origin 内部参数）
      d1             = 14  可选：3|4|5|6|8|10|12|14|16|20|24|27|30|36
      可见性            = M14  可选：M3|M4|M5|M6|M8|M10|M12|M14
```

三个实现细节，踩过才知道：

- `GetDynamicBlockProperties()` 返回的是 **`obj`（VARIANT）**，不是强类型集合，也不能按 `Count/Item` 猜索引基址
  → 转 `System.Collections.IEnumerable` 遍历最稳；
- 动态块参照的 `Name` 是匿名名（`*U6`），要显示给用户必须用 **`EffectiveName`**；
- 每个参数都自带一个 `Origin`（夹点原点，值是 `double[]`），不是用户参数 → 输出里隐掉、只报个数。
  另外 `Value` 可能是 `double[]` / `obj[]` / 数字 / 字符串，打印前要分类型格式化。

顺带：`Wblock`、`Export`、`Import`、`PlotToFile`、`AuditInfo` 都在类型库里（字符串可查），
即「块导出成独立 dwg」「批量打印/出图」这条 COM 路是通的；**只有块预览位图 `GetBitmap` 完全没有**。

注意 `AuditInfo` 是个**收报告的口袋**（`NumErrors` / `NumFixes` / `ErrorsFound`），不是「执行审计」的入口：
`Database` 上只有 `AuditXData(AuditInfo)`，只管扩展数据；整库审计在原生 `AcDbDatabase::audit`，托管层没导出。
所以插件里的 `体检` 也只能借 `SendStringToExecute("_.AUDIT
_Y
")` 去跑 AutoCAD 自己的命令
（排队到本命令结束后执行，不嵌套命令、不受 FILEDIA/CMDDIA 影响）—— 这是托管 API 的真实边界，不是偷懒。


## 5.4 那能不能把 `acdbmgd`/`accoremgd`/`acmgd` 引进主机进程？（实测：不能）

直觉上最省事的做法是「主机已经用 COM 起了 AutoCAD，那顺手把三个托管库也引上，
需要底层能力时就地调一把」。**这条路是死的**，三步实测（`net10.0-windows` 直接
`<Reference>` 三个 dll，AutoCAD 2020 / 23.1.47）：

| 阶段 | 结果 | 说明 |
|---|---|---|
| 编译 | ✅ 0 警告 0 错误 | net481 的程序集被 net10 引用居然不报错，**别被这一步骗了** |
| 加载 | ❌ `FileNotFoundException … 找不到指定的模块 (126)` | 这三个 dll 的导入表里有 `acdb23.dll`/`acge23.dll`/`accore.dll`/`ac1st23.dll`/`acpal.dll`，AutoCAD 安装目录不在 PATH 就加载不了 |
| 加载（把安装目录塞进 PATH 后） | ✅ 能 Load | 但也只是能 Load |
| 用 | ❌ 见下 | |

加载成功后逐项试：

| 调用 | 结果 |
|---|---|
| `Application.Version` | 返回 `23.1.0.0` —— 这只是**被加载程序集**的版本，没有任何意义 |
| `Application.DocumentManager` | `null`（进程里没有文档管理器） |
| `new Database()` | **`AccessViolationException` @ `AcDbDatabase..ctor`**，进程直接死 |

两条原因，缺一条都够判死刑：

1. **进程隔离**。托管 API 是**进程内对象模型**——它只看得见「当前进程」里那份数据库。
   COM 走的是 RPC 代理，所以能跨进程操作另一台 acad；ObjectARX 没有代理层，
   你 COM 起的那台 acad 里的 100 个图，它一个都看不见。
2. **没有宿主**。acdb 引擎要 `acad.exe` 把 `HostApplicationServices`、文档管理器、事务管理器
   全初始化好才有得用；进程外没人做这件事，`new Database()` 直接踩空内存。
   Autodesk 为「进程外使用 acdb」单独卖的是 **RealDWG**——没买它就没有合法路径，
   不是配置问题，是授权与架构问题。

顺带一条推论：**给主机项目加这三个引用是纯负担**——多 9 MB 输出、多一条 PATH 依赖、
多一个 `AccessViolationException` 的可能，换不到任何能力。能力缺口（§5.3）只能靠「进程内」补，
补法有三条：NETLOAD 插件（本机 `CuislCad` 就是）、`accoreconsole`（本机挂死，已弃）、
桥接插件 + 命名管道（见 §5.5）。

### 5.4.1 官方口径（原文 + 出处）

实测之外，Autodesk 文档把这件事写得很直白，四句话各自锁死一个方向：

1. **「ObjectARX applications always require AutoCAD as their host application. RealDWG does not
   require the presence of AutoCAD software. RealDWG is used to create host applications, but
   ObjectARX is not.」**
   ← RealDWG FAQ，Autodesk 官方（现由 Tech Soft 3D 代理）。这句就是对「能不能在外部 exe 里用这三个 dll」的正面回答。
   <https://www.autodesk.com/developer-network/platform-technologies/realdwg>

2. **托管应用只有「载入 AutoCAD 进程」这一条加载途径**：官方给的加载方式穷举下来是
   `NETLOAD`（*"在 AutoCAD 中加载托管应用程序 要加载托管应用程序，请在 AutoCAD 命令提示下输入 NETLOAD…
   只有 AutoCAD 退出后，才能卸载托管应用程序"*）、Autoloader 注册表、`acad.rx`、
   打包成 `.bundle` 放进 `ApplicationPlugins`、`/ld` 启动开关——**没有一条是「外部程序引用 dll 直接调」**。
   <https://help.autodesk.com/view/MAP/2018/CHS/?caas=caas/documentation/BLDSYS/2013/CHS/filesACD/GUID-3A5E2EE7-9A06-4965-A614-AD97A49B849A-htm.html>

3. **托管 .NET 兼容表把 TFM 钉死在 4.7**：*「AutoCAD 2020 23.1 → 支持的 .NET SDK `AutoCAD 2020、AutoCAD 2019` → .NET 4.7」*
   （2024 及更早一律 4.8；2025 起才 8.0；2026.1.2 起 10.0）。
   推论很硬：**net10 的主机代码永远不可能被 NETLOAD 进 2020**，想进程内就只能另建 `net47x/net481` 项目。
   <https://help.autodesk.com/cloudhelp/2026/ENU/AutoCAD-Customization/files/GUID-A6C680F2-DE2E-418A-A182-E4884073338A.htm>

4. **Core Console 官方文档反向印证「两条通道互斥」**：它支持 .NET 程序集与 ObjectARX，
   但明确写着 *"The AutoCAD ActiveX API isn't available for use with AutoLISP or any other programming
   language that supports ActiveX/COM"*，且禁止引用 `AcMgd.dll`。
   即：**COM 那条路只在完整 acad.exe 里成立，ObjectARX 那条路在无界面控制台里成立，两者不重叠**。
   <https://help.autodesk.com/view/OARX/2025/ENU/?guid=AUTOCAD_CORE_CONSOLE>

补一条对 §5.5 有利的官方依据：**Autoloader 注册表**是官方认可的正常加载手段，不是野路子。
`…\AutoCAD\R<ver>\ACAD-<nnnn>:<lcid>\Applications\<App>` 下设 `LOADER`（全路径）、`MANAGED`=`1`、
`LOADCTRLS`=`DWORD`，加载位含义：`0x01` 检测到代理对象时、`0x02` 随 AutoCAD 启动、`0x04` 调用命令时、
`0x08` 由用户/其他程序请求时、`0x10` 从不加载、`0x20` 透明加载。
<https://help.autodesk.com/view/OARX/2023/ENU?guid=GUID-E555B0F4-50AE-4EC1-9CD0-3FA7BC97C3CB>

**官方没写、我们实测补上的部分**：net10 编译能过、塞 PATH 能加载、`new Database()` 崩、缺 PATH 报 126。
官方不提这些，因为官方立场是「你不该这么干」——文档只描述被支持的用法。

## 5.5 真要补底层能力时：进程内桥接插件（未实现，备忘）

思路：插件跑在 `acad.exe` **里面**（net481 + x64，AutoCAD 2020 不认 net10），
对内开一个命名管道服务端；外面那个 net10 主机用同一套「起实例 → 等就绪 → 收发 → 退干净」
的壳子，把请求走管道递进去。**全程不需要任何命令**，因此不违反 §6 的约束。

四个必须踩准的点：

1. **插件项目 TFM 只能是 `net481`**（+`PlatformTarget=x64`、`Private=false` 引用三个 dll，
   与 `CuislCad` 一致）。主机那套 net10 代码搬不进去，只有纯逻辑（命名规则、sqlite 写法）
   可以抽成 `netstandard2.0` 共享；库操作部分两边各写一份（API 根本不同）。
2. **自动加载靠注册表 Autoloader**，不用 `NETLOAD`：
   `HKCU\Software\Autodesk\AutoCAD\R23.1\ACAD-xxxx:804\Applications\<任意键>`
   下设 `LOADER`（dll 全路径）、`MANAGED`=`1`、`LOADCTRLS`=`2`（随 AutoCAD 启动加载）。
   于是 `IExtensionApplication.Initialize` 在启动时就跑，管道可以当场起来。
3. **管道回调不在文档线程**。要动数据库必须 `Document.LockDocument()`，
   或者丢回 `Application.DocumentManager.ExecuteInCommandContextAsync` 里执行；
   直接在回调线程里 `StartTransaction` 会撞上锁或崩。
4. **启动竞态**。主机 `Documents.Add` 之后要等插件 ready（管道连上 + 回一次 handshake），
   别用 `Thread.Sleep` 猜。

代价：多一个项目、多一段注册表设置、多一条进程内崩溃会带崩 acad 的风险。
收益：§5.3 表里所有 ❌ 全变 ✅（动态块转静态、字典、块预览、`ATTSYNC`、一步 UNDO）。
取舍原则：**默认走 ActiveX；只有某个具体操作真的做不了，才为它开这条管道**。

## 5.6 主机目标框架定为 `net481`（`net10` → `net481` 实测对照）

结论：**改两行 fsproj 就能换，代码零改动，行为完全一致**。

| 项 | `net10.0-windows` | `net481` |
|---|---|---|
| 编译同一份代码 | 0 警告 0 错误 | **0 警告 0 错误** |
| `info` 两张图 | 版本/布局/图层/块/实体数全对 | 逐字相同 |
| `demo`（模板变量读回） | 14 s 上下 | 14.0 s |
| `blocks list` / `export` | 10 块 / 8 块 114 成员 | 逐字相同 |
| `purge 脏图` | 图层 −2、块 −1、文字样式 −1、标注样式 −1 | 逐字相同 |
| 纯启动（`status`，3 次均值） | ~136 ms | **~118 ms** |
| 配置文件 | 无（`runtimeconfig.json` 替代） | 自动生成 `supportedRuntime v4.0 sku=.NETFramework,Version=v4.8.1`，**不需要手写 binding redirect**（SQLitePCLRaw 那几个包也没冲突） |
| `acad.exe` 残留 | 0 | 0（`Process.Kill()` 是异步的，退出后约 0.5 s 内从 `tasklist` 消失 —— 属正常，不是泄漏） |

实际只改两处：`<TargetFramework>net10.0-windows</TargetFramework>` → `net481`，
并加 `<PlatformTarget>x64</PlatformTarget>`（AutoCAD 2020 只有 64 位，32 位进程连 COM 都连不上）。

**为什么最后选 `net481` 而不是 `net10`：**

1. 官方兼容表下 2020 整代都在 .NET 4.x（§5.4.1 第 3 条）；`net10` 在本项目里**一处都没被用到**——0 错误就是证据，纯属多余。
2. §5.5 的桥接插件只能是 `net47x`/`net481`。同 TFM 后，「纯逻辑」（命名规则、sqlite 表结构、块分类）
   可以直接编进两个项目，不必再为共享代码抽一个 `netstandard2.0` 中间层。
3. 反过来若要上 AutoCAD 2025+，互操作程序集和 TFM 都得动，成本与现在改这两行差不多。

**代价（可接受）**：失去 .NET 10 的新 BCL API。本仓库一处都没用；将来某条新命令想用 `Span`、
`Path.Join`、`String.Contains(string, StringComparison)` 这类，先在 `net481` 下编，编不过换写法即可。

**回退方式**：把 `net481` 改回 `net10.0-windows`、删掉 `PlatformTarget` 那行即可（本项目不是 git 仓库，
改动前两个 fsproj 已备份到 `%TEMP%\AutoCADHost*.fsproj.bak`）。

## 6. 模板（`.dwt`）：能带走什么、带不走什么

`template` 命令新建空图 → 设 9 个变量 → 打指纹 `USERR1 = 2020` → `SaveAs(..., ac2018_Template)`。
之后 `Documents.Add(模板)` 建图，实测读回：

| 变量 | 期望 | 读回 | 结论 |
|---|---|---|---|
| `CMDDIA` | 0 | 0 | 随模板走 |
| `ATTDIA` | 0 | 0 | 随模板走 |
| `ATTREQ` | 0 | 0 | 随模板走 |
| `BACKGROUNDPLOT` | 0 | 0 | 随模板走 |
| `PROXYNOTICE` | 0 | 0 | 随模板走 |
| `SDI` | 0 | 0 | 随模板走 |
| `FILEDIA` | 0 | **1** | 注册表级，模板带不走 |
| `EXPERT` | 5 | **0** | 不随图保存 |
| `CMDECHO` | 0 | **1** | 不随图保存 |
| `USERR1`（指纹） | 2020 | **2020** | 证明图确实来自模板 |

两个实操结论：

1. **指纹是必要的**。没有指纹时，「模板没生效」和「变量本来就不随图保存」看起来一模一样。
2. **生成模板时要还原注册表级变量**。`FILEDIA` 这类存在用户配置里，为了生成模板把它改成 0
   就等于永久关掉用户自己的文件对话框。`Template.create` 会先记原值，写完模板再还回去。

### 6.1 右下角那排辅助开关（栅格/捕捉/正交/对象捕捉/动态输入…）

这些全是「给人手动画图用」的，自动化里只会添乱（捕捉把点吸到别人端点上、追踪改光标行为）。
分两条路关：能随图的烘进模板，注册表级的会话开头写一次、退出前还原。

| 变量 | 关成 | 走哪条路 | 备注 |
|---|---|---|---|
| `GRIDMODE` / `SNAPMODE` / `ORTHOMODE` / `LWDISPLAY` | 0 | 模板（`Host.drawingAids`） | 读回 0；这四个默认本来就是 0，烘进模板是防用户改过 `acadiso.dwt` |
| `OSMODE` / `UCSDETECT` | 0 | 模板 + 会话（`Host.registryAids`） | 写进模板后读回仍是 12287 / 1，说明带不走；两边都写才稳 |
| `DYNMODE` / `AUTOSNAP` / `SELECTIONCYCLING` | 0 | 会话 | 模板带不走；退出必须还原，否则用户自己的动态输入就永久没了 |

三个实测到的坑：

- **`DYNMODE`、`SELECTIONCYCLING` 只认 Int16**：`box 0`（int32）会被 AutoCAD 拒掉，静默失败；
  写 `box 0s` 才成功。会拒的变量一律报一声 stderr，不然「以为关了其实没关」最难查。
- **`TRANSPARENCY` 读不到**（`GetVariable` 直接报「获取系统变量时出错」），这条路走不通，放弃。
- **`OTRACK` 读不到**：对象捕捉追踪没有独立的开关键，它由 `AUTOSNAP` 的对应位管，`AUTOSNAP=0` 一并关掉。

验证办法：`AUTOCADHOST_QUIET=0` 跳过会话级写入，再读回来 —— 读到的值就是「模板里真存了什么」，
不跳过的话分不清是模板带的还是会话里现设的。

## 7. 退出与进程兜底

- `Close(false)` 每张图 → `Quit()`。`Quit` 前先等 `IsQuiescent`，否则报
  `AutoCAD unable to service automation request`。
- `Quit` 之后 `ReleaseComObject` + `GC.Collect` ×2，再等 20 s（卸载 ARX 慢）。
- 等不到就 `Kill`，但**只杀创建时记下的 pid**，永不按进程名批量杀（会误伤用户实例）。
- 实测：五条命令跑完，`acad.exe` 残留数均为 0。

## 8. 界面：明确可见

`Visible <- false` 设得进去，但 AutoCAD 内部任何一次屏幕刷新都可能把窗口叫回来，版本间行为还不一致。
本宿主改成 `Visible <- true`：行为确定，用户也看得见进度。要真无界面走 `accoreconsole.exe`。

附带一个坑：**从模板 `Add` 出新图后要等一等再动它**。加载模板会触发一轮初始化，
这期间拿到的 `ModelSpace` 还指向未就绪的图，直接 `AddLine` 会崩在原生层。
`newDocument` 里 `Add` 之后补一次 `waitQuiescent` + 300 ms 缓冲。

## 9. 冷启动是分钟级

- 实测：首次 43 s（含许可检查），缓存热了之后 13~21 s。
- 就绪判据不是「对象创建成功」，而是 `GetAcadState().IsQuiescent = true`；
  刚创建时这个调用本身可能抛异常，抛了就继续轮询。
- 结论：**一个实例跑完一批文件**。

## 10. 用 API 做「清理」能做到什么程度

`-PURGE` 的本质就是「删掉没人引用的符号表项，删不动的下一轮再来」。API 版做法：

- 遍历 `Blocks` / `Layers` / `Linetypes` / `TextStyles` / `DimStyles`，逐项 `Delete()`；
- 删不掉 = 还在被引用（AutoCAD 抛异常），跳过；
- 跑 3~4 轮，把「刚变成没人引用」的嵌套项收干净；
- 保护名单：`0`、`Defpoints`、`ByLayer`、`ByBlock`、`Continuous`、`Standard`、当前图层、
  `*` 开头的布局块、`|` 外参依赖符号、`IsXRef` 的外参块。

实测（自造的脏图：3 图层 / 4 块 / 1 实体）：删掉 图层 −2、块 −1、文字样式 −1、标注样式 −1，
图层 3→1、块 4→3，源图字节与时间戳未变。

拿不到的：`AUDIT` 修错、零长度几何清理、孤立数据清理（这些是命令/数据库内部逻辑，ActiveX 没有对应 API）。

## 11. 中文与编码

- 命令行传中文路径：整体加引号即可，代码里 `Path.GetFullPath` 正常。
- 控制台输出：`Console.OutputEncoding <- Encoding.UTF8`，否则 GBK 字节被按 UTF-8 解码就是乱码
  （管道喂给脚本 / 大模型时必踩）。

## 12. 改写业务代码时会遇到的编译错

| 编译错 | 说明 | 改法 |
|---|---|---|
| FS0074 类型定义在未被引用的程序集中 | 业务项目缺 Interop 引用 | 给 Actions 也加两份 `Reference` |
| FS0810 无法设置属性 `Saved` | 只读属性 | 改 `Close(box false, Type.Missing)` |
| FS0039 未定义类型 `AcadDocument` | 少了 `open Autodesk.AutoCAD.Interop` | 补 open（`Common` 里没有文档类型） |
| 集合成员找不到 | 早绑定集合用 `Item(i)`，没有索引器语法 | 写 `coll.Item(i)` |
| FS0010 意外的符号“:” 在外部声明中 | `extern` 声明里不能写参数名 / `byref<T>` | 用位置参数，出参能省就传 `nativeint 0n` |
