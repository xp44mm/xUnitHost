# AutoCAD 主机怎么配：早绑定（R23 / AutoCAD 2020）+ 环境要求 + 必改项

面向「在 AutoCAD 外面写一个 exe，让它把图纸批量处理掉」这个场景。
本仓库的 `AutoCADHost` 就是结论的落地代码：**早绑定，直接钉在 AutoCAD 2020 的类型库上**。

---

## 1. 先选路：四条路，只有一条适合批处理

| 方案 | 怎么调 AutoCAD | 跨版本 | 适用 | 本仓库 |
|---|---|---|---|---|
| **COM 早绑定**（PIA / Interop） | 引用 `Autodesk.AutoCAD.Interop.dll` + `.Interop.Common.dll` | ❌ 每个主版本重编 | 钉死单版本、要强类型与智能提示 | **选它（R23 = 2020）** |
| COM 晚绑定 | `Type.GetTypeFromProgID` + IDispatch 反射 | ✅ 2013~2025 一份二进制 | 要多版本共存、可牺牲类型检查 | 备选，见 §3 |
| ObjectARX 托管 API（`acdbmgd`/`acmgd`） | `NETLOAD` 载入 AutoCAD **进程内** | ❌ 版本绑定 | 图形数据库级性能、事件、编辑器命令 | **不能**做外部批处理 |
| `accoreconsole.exe` | 命令行 + `.scr`/LISP，无 COM | ✅ | 纯批处理（打印、清理、转格式） | 需要真无界面时的备选（本机实测卡住，未启用，见 §10） |

判据：**外部进程只能走 COM**。AutoCAD 的 .NET API 是 ObjectARX 的托管包皮，靠进程内指针访问对象，
跨进程用不了（Autodesk 博客 <https://keanw.com?p=6928/>、论坛 §33568 反复说明）。

选早绑定的理由（本机情形）：

- 本机只装 AutoCAD 2020（R23.1），没有「多版本共存」的需求，跨版本能力换不到任何东西；
- 早绑定把 `AcadApplication` / `AcadDocument` / `AcadLine`、枚举 `AcWindowState.acMin` 全变成编译期符号，
  成员名写错**编不过**；晚绑定的同类错误要等到运行时才以 `DISP_E_UNKNOWNNAME` 出现；
- 代价（换版本重编）在本机为零，真要换也只是改两行 `HintPath` + 一个 ProgID（见 §2.5）。

---

## 2. 早绑定怎么配（本仓库的实际做法）

### 2.1 程序集在哪

```
C:\Program Files\Autodesk\AutoCAD 2020\Autodesk.AutoCAD.Interop.dll          # 23.1.0.0，AutoCAD 专有类型
C:\Program Files\Autodesk\AutoCAD 2020\Autodesk.AutoCAD.Interop.Common.dll   # 23.1.0.0，ObjectDBX 共享类型
```

本机核实过的三件事，决定了下面的写法：

1. **没有强名称**（`PublicKeyToken=null`）、**不在 GAC**（`GAC_MSIL\Autodesk.AutoCAD.Interop` 不存在）；
2. 所以必须 `HintPath` 指到安装目录 + `Private=true` 复制到输出目录，否则运行期 `FileNotFoundException`；
3. 类型库原件仍在 `C:\Program Files\Common Files\Autodesk Shared\acax23enu.tlb`、`axdb23enu.tlb`，可随时自己重新生成一份。

### 2.2 项目里怎么引

两个项目都要写（容器 + Actions 各一份）：容器要它编译 `Host.fs`；Actions 里业务代码直接用 `AcadDocument`，
编译器要求它自己也有直接引用（缺了 F# 报 FS0074「类型定义在未被引用的程序集中」）。

```xml
<ItemGroup>
  <Reference Include="Autodesk.AutoCAD.Interop">
    <HintPath>C:\Program Files\Autodesk\AutoCAD 2020\Autodesk.AutoCAD.Interop.dll</HintPath>
    <EmbedInteropTypes>false</EmbedInteropTypes>
    <Private>true</Private>
  </Reference>
  <Reference Include="Autodesk.AutoCAD.Interop.Common">
    <HintPath>C:\Program Files\Autodesk\AutoCAD 2020\Autodesk.AutoCAD.Interop.Common.dll</HintPath>
    <EmbedInteropTypes>false</EmbedInteropTypes>
    <Private>true</Private>
  </Reference>
</ItemGroup>
```

- `EmbedInteropTypes` **必须 false**。设 true 会把类型内嵌进程序集，`AcadApplication` 这类
  `[ComImport]` 类型在运行期找不到定义（`TypeLoadException` / `MissingMethodException`）。
- `Private` **必须 true**。不在 GAC 的东西，不复制过去就没得加载。
- 互操作程序集是 .NET Framework 时代的产物，`net481` 与 `net10.0-windows` 都能引用：**实测都可用**
  （互操作程序集只是 IDispatch 元数据，真正干活的 RCW 由运行时提供）。ExcelHost 引 Office PIA 同理。
  本项目最终选 `net481`，理由见 `references/autocad-com-notes.md` §5.6。

### 2.3 备选：自己用 tlbimp 生成

不想依赖安装目录里的 dll（例如要打包发给别人）：

```powershell
tlbimp "$env:ProgramFiles\Common Files\Autodesk Shared\acax23enu.tlb" `
       /out:Autodesk.AutoCAD.Interop.dll /namespace:Autodesk.AutoCAD.Interop
tlbimp "$env:ProgramFiles\Common Files\Autodesk Shared\axdb23enu.tlb" `
       /out:Autodesk.AutoCAD.Interop.Common.dll /namespace:Autodesk.AutoCAD.Interop.Common
```

或装 ObjectARX SDK，`inc\` 里就是同一对 dll。两条路产出的类型名一致，代码不用改。
（`tlbimp` 在 VS 开发者命令行 / Windows SDK 里；PowerShell 7 下要用 x64 那个。）

### 2.4 ProgID 要带版本

```fsharp
let t = Type.GetTypeFromProgID "AutoCAD.Application.23"   // R23 = 2020
```

- 本机注册了 `AutoCAD.Application` / `.23` / `.23.1` 三个（`HKCR` 实测）。
- 用不带版本的 `AutoCAD.Application` 会跟「本机最后装 / 最后跑的那一版」走 —— 类型库是 23.1 的，
  跑在 24 上就是拿 23 的接口调 24 的对象，出问题的位置很难猜。
- 容器启动后读 `Application.Version` 做一次主版本自检（`ensureVersion`），不一致就在 stderr 警告。

### 2.5 升级 AutoCAD 时要改什么

1. 两处 `HintPath`（容器 + Actions）→ 新安装目录；
2. `Host.fs` 的 `ProgId`（2025 是 R25 → `AutoCAD.Application.25`）；
3. `Host.fs` 的 `ExpectedMajorVersion`（23 → 25）；
4. 重编，跑一遍 `demo`。类型库升级后个别成员签名会变，编译器会在改到的地方直接报错 —— 这正是早绑定的好处。

### 2.6 别加 `acdbmgd`/`accoremgd`/`acmgd` 这三个引用

它们是 **ObjectARX 托管 API，进程内专用**。看着都是「AutoCAD 2020 的 .NET 库」，性质完全不同：

- `Autodesk.AutoCAD.Interop*.dll` → COM 类型库的托管壳，**外部进程可用**（本仓库用的就是它）；
- `acdbmgd.dll` / `accoremgd.dll` / `acmgd.dll` → 直接拿进程内指针访问图形数据库，**跨进程不可用**。

实测（net10 项目直接 `<Reference>` 三个 dll）：编译通过、把安装目录塞进 PATH 后也能加载，
但 `Application.DocumentManager` 是 `null`，`new Database()` 直接 `AccessViolationException` 进程崩溃。
原因是它们只看得见「当前进程」的库，且必须由 `acad.exe` 先初始化好宿主服务；
Autodesk 为此卖的独立产品叫 RealDWG。详细实测记录见 `references/autocad-com-notes.md` §5.4。

结论：**主机项目保持只引两个 Interop 汇编**，多引那三个只会多 9 MB 输出和一条 PATH 依赖。

官方的正面答复只有一句：*"ObjectARX applications always require AutoCAD as their host application.
RealDWG does not require the presence of AutoCAD software."* —— RealDWG FAQ
<https://www.autodesk.com/developer-network/platform-technologies/realdwg>。
也就是说「进程外 + 原生 DWG 库」这条需求，Autodesk 只认 RealDWG（另购授权），不认这三个 dll。

---

## 3. 备选：晚绑定（要一份二进制跑多版本时）

```fsharp
let t = Type.GetTypeFromProgID "AutoCAD.Application"
let app = Activator.CreateInstance t
let doc = app.GetType().InvokeMember("ActiveDocument", BindingFlags.GetProperty, null, app, [||])
```

- 优点：不引用任何 Autodesk 程序集，2013~2025 同一个 exe；
- 代价：无智能提示、枚举写整数（`acMin`=2、`acRed`=1）、成员不存在只在运行时炸；
- 迁移方式：把 `Host.*` 形参类型从 `AcadApplication` 换成 `obj`，业务里的强类型调用改成
  `get/call/invoke` 小函数；容器逻辑（静默变量、命令同步、退出兜底）一行都不用改。

本仓库上一版就是这么写的，换掉的原因只有一个：本机只有 2020，跨版本能力用不上，强类型收益更实在。

---

## 4. 起实例：为什么必须先请用户退出

`CreateInstance("AutoCAD.Application.23")` 不是「再开一个」，它会命中 COM 已注册的那个实例。
拿别人的实例做批处理，等于在用户正在画的图上动手 —— 这类事故没有第二次机会。

容器固定这个顺序：

1. 扫 `acad.exe` 进程；有就弹模态框请用户保存并完全退出（退干净自动继续，点取消则放弃）
2. 拍一次进程快照 → `Activator.CreateInstance` → 再拍一次，**差集就是自己的进程号**
3. 之后所有操作只认这份引用和这组 pid，退出时也只杀这组（绝不误伤用户实例）

补充：`Marshal.GetActiveObject` 在 .NET 5+ 已被移除（`PlatformNotSupportedException`）。
要「附着运行中的实例」得自己 P/Invoke `ole32.CLSIDFromProgIDEx` + `oleaut32.GetActiveObject`；
本宿主不需要这个能力，也就不引这套 P/Invoke。

---

## 5. 静默：AutoCAD 没有 `DisplayAlerts`，把这些值烘进一份 `.dwt` 模板

Excel 一条 `DisplayAlerts=false` 就没人打扰；AutoCAD 的等效物是一组系统变量。
少设哪条，就会卡在哪条命令上（对话框在无人值守时等于死锁）。

| 变量 | 值 | 管什么 |
|---|---|---|
| `FILEDIA` | 0 | 文件对话框（OPEN/SAVEAS/INSERT/XATTACH） |
| `CMDDIA` | 0 | 命令对话框（PLOT/DIMEDIT/XATTACH…） |
| `ATTDIA` | 0 | 属性输入对话框 |
| `ATTREQ` | 0 | 属性输入本身 |
| `EXPERT` | 5 | 「确实要吗」类确认 |
| `CMDECHO` | 0 | 命令行回显 |
| `BACKGROUNDPLOT` | 0 | 后台打印 |
| `PROXYNOTICE` | 0 | 代理对象（垂直产品对象）提示框 |
| `SDI` | 0 | 单文档模式 |

**不要每开一张图就逐条 `SetVariable`** —— 慢，而且实测会被 AutoCAD 的忙拒绝打回一半
（详见 §6），失败还静默。正确做法是**烘进一份模板**：

```powershell
AutoCADHost.Actions.exe template      # 生成 templates\AutoCADHost.dwt
```

`Template.fs` 会新建一张空图 → 设这 9 个变量 → 打个指纹 `USERR1 = 2020` → `SaveAs(..., ac2018_Template)`。
之后所有新建图纸都 `Documents.Add(模板路径)`，容器里一行 `SetVariable` 都不用跑。

**实测：9 个里只有 6 个真的跟着模板走**（`CMDDIA`/`ATTDIA`/`ATTREQ`/`BACKGROUNDPLOT`/
`PROXYNOTICE`/`SDI`），`FILEDIA`/`EXPERT`/`CMDECHO` 读回还是默认值 —— 这三个不随图保存，
模板带不走。指纹 `USERR1` 读回 2020，证明「图确实来自模板」，不是 AutoCAD 悄悄用了默认模板。

结论：**模板管得住的那 6 个由模板负责；剩下 3 个在本宿主里无所谓**，因为本宿主不跑命令行
（`SendCommand` 已移除），文件对话框、确认提示、回显都不会被触发。

另：模板路径按「环境变量 `AUTOCADHOST_TEMPLATE` → 从 exe 向上找 `templates\AutoCADHost.dwt`」定位，
开发期直接跑 `bin\Debug\net481` 里的 exe 也能命中仓库里那份。

---

## 6. 不用 `SendCommand`：改用 ActiveX API，并处理「对方忙」

`SendCommand` 是**投递**不是执行：字符串塞进命令行就返回，要轮询 `GetAcadState().IsQuiescent`
才知道跑没跑完；还受界面语言、`FILEDIA`/`CMDDIA`、图元状态影响，失败时静默吞掉。
本宿主已经把它整条移除，全部改用同步、强类型、出错就抛的 API：

| 想做的事 | 现在怎么写 |
|---|---|
| 打开图 | `app.Documents.Open(路径, 只读, Type.Missing)` |
| 新建图 | `app.Documents.Add(模板路径)` |
| 画线 | `doc.ModelSpace.AddLine(box [|x;y;z|], box [|x;y;z|])` |
| 存盘 | `doc.SaveAs(路径, box AcSaveAsType.ac2018_dwg, Type.Missing)` |
| 关图不保存 | `doc.Close(box false, Type.Missing)` |
| 清无用项 | 遍历 `doc.Layers/Blocks/Linetypes/TextStyles/DimStyles`，逐项 `Delete()`（删不掉的抛异常 = 还在用） |

代价：`AUDIT` 修错这类**只有命令行才有**的能力，COM 拿不到（`PLOT` 有 `Document.Plot`，`PURGE` 已用纯 ActiveX 重写）。
AUDIT 不回主机、也不开 `accoreconsole`（本机实测挂死），**放在进程内插件**：`CuislCad` 的 `AuditDrawing` / `体检`。
同类「主机不做」的还有动态块转静态、块预览位图、补属性参照，清单见根 `README.md`「四件事主机不做」。

### 6.1 必须处理的 `RPC_E_CALL_REJECTED`

AutoCAD 是另一个 STA 进程。它加载图形、重生成、刷界面时，进程外调用会被**立刻回绝**：

```
0x80010001 RPC_E_CALL_REJECTED
0x8001010A RPC_E_SERVERCALL_RETRYLATER
```

实测频率比想象中高：一次 `SetVariable` 循环里前 4 个成功、后 5 个被拒；连读几个 `GetVariable`
也会抽一两个。**被拒的调用若被 `try/with` 吞掉，就会静默变成「跳过」** —— 最坑的一类假失败。

处理方式：`Host.retryBusy 超时 (fun () -> ...)`，把要多次调 COM 的整段包起来重跑。
本仓库用在：`Documents.Add/Open`、`SaveAs`、`Close`、`Quit`、每次 `SetVariable`、整段 `summarize`、
每次 `Delete()`。

COM 官方解法是给**调用方线程**注册 `IMessageFilter`，让 COM 层自动重投
（Kean Walmsley 2010-02 的经典解法，`RetryRejectedCall` 返回 1000 = 等 1 秒再试）。
本仓库已启用，见 `Host.fs` 的 `ComFilter` 模块。

唯一需要注意的：`CoRegisterMessageFilter` 的入参必须是 `IMessageFilter` 的**接口指针**。
用 `Marshal.GetComInterfaceForObject(filter, typeof<IComMessageFilter>)` 明取，别传 `obj`
（会按 VARIANT/IUnknown 封送，ole32 走错虚表槽 → 随机 `0xC0000005`）。
过滤器与 `retryBusy` 是叠加关系：前者透明重投，后者给超时上界。详见 `autocad-com-notes.md` §5.1。

---

## 7. 退出：不处理脏图就一定会卡

`Application.Quit()` 的文档写明：图纸未保存时会弹「是否保存」
（<https://help.autodesk.com/view/OARX/2018/DEU/?guid=GUID-E9E18EC6-6FE9-4ED9-9BAF-87FA62D42ECB>）。
无人值守时这个框没人点，进程永远不退。

两个办法，本仓库用第二个：

| 办法 | 写法 | 结果 |
|---|---|---|
| 标记为已保存 | `doc.Saved <- true` | **本类型库里 `Saved` 是只读属性，编不过**（FS0810） |
| 关掉且不保存 | `doc.Close(box false, Type.Missing)` | 丢弃改动、不弹框，实测有效 |

所以容器顺序是：等 `IsQuiescent` → 倒序 `Close(false)` 每张图 → 再等一次安静 → `Quit()`
→ `ReleaseComObject` → `GC.Collect` ×2 → 等 20 秒（AutoCAD 卸载 ARX 慢）→ 仍在的直接 `Kill`（只杀自己的 pid）→ 再等 1 秒。

---

## 8. 界面：明确可见，别指望「隐身」

`Visible <- false` 设得进去，但 AutoCAD 是重量级图形应用，内部任何一次刷新都可能把窗口叫回来；
不同版本行为还不一致（论坛 §28581 的共识）。结果是「有时隐有时不隐」——比一直可见更难排查。

本宿主的选择：**`Visible <- true`**，不做隐藏也不做最小化。

- 行为确定：有窗口就是有窗口，不会出现「这次隐了、下次没隐」的漂移；
- 用户看得见进度，批处理跑在别人机器上时尤其重要；
- 想少受打扰，就把批处理放到另一台机器/虚拟桌面上，而不是跟 `Visible` 较劲。

真要无界面，用 `accoreconsole.exe`（见 §10），不要用 COM 硬扛。

---

## 9. 故障排查

| 症状 | 原因 | 处理 |
|---|---|---|
| `本机没有注册 AutoCAD.Application.23` | 没装 2020 / 从未成功启动 / 装的是 LT | 手动开一次走完初始化；LT 无 COM 自动化 |
| 起实例后 240 s 仍不就绪 | 许可服务没起、首次向导在等人、跑在服务/无桌面会话 | 查 `AdskLicensingService`；换交互式桌面 |
| `FileNotFoundException: Autodesk.AutoCAD.Interop` | 没复制到输出目录 | 确认 `Private=true`、HintPath 正确 |
| `MissingMethodException` / `TypeLoadException` | `EmbedInteropTypes=true`，类型被内嵌 | 改 false，重编 |
| `InvalidCastException` 出现在 `:?> AcadApplication` | 装的是别的版本，接口对不上 | ProgID / HintPath 改到实际版本，重编 |
| `RPC_E_CALL_REJECTED (0x80010001)` | AutoCAD 正忙（加载/重生成/刷界面） | 用 `Host.retryBusy` 包住调用，别 `try/with` 吞掉（§6.1） |
| 变量写了一半就「跳过」 | 被忙拒绝后没重试，异常被吞成失败 | 同上；`template` 命令会报「跳过：…」清单 |
| 进程在原生层 `0xC0000005` 崩 | `CoRegisterMessageFilter` 传了 `obj`（按 IUnknown 封送，虚表错位） | 改传 `Marshal.GetComInterfaceForObject(f, typeof<IComMessageFilter>)`，见 §6.1 |
| `SaveAs` 没产物 | 目标目录不存在 / 路径不合法 | 代码已自动建目录并校验落盘 |
| 模板里的变量没生效 | 那几条不随图保存（`FILEDIA`/`EXPERT`/`CMDECHO`） | 属预期；用 `var` 命令实测，见 §5 |
| 打开图整片代理对象 | 垂直产品（Architecture/MEP）对象 | 容器已补 `PROXYNOTICE=0` |
| 退出后 `acad.exe` 还在 | 有图没关掉，Quit 失败后被 kill 兜底 | 看 stderr 的 pid；确认 action 没提前 `Close` 出错 |
| 中文路径处理异常 | 命令行传参没加引号 | 传参整体加引号；代码里 `Path.GetFullPath` 正常 |
| 输出中文乱码 | 控制台码页是 GBK，管道按 UTF-8 解码 | 程序里 `Console.OutputEncoding <- Encoding.UTF8` |

---

## 10. 与 accoreconsole 的分界

| | COM（本宿主） | accoreconsole.exe |
|---|---|---|
| 界面 | 主窗口可见 | 真无窗口 |
| 启动耗时 | 20~60 s | 2~5 s |
| 能做什么 | ActiveX 全量：对象级读写、选择集、事件、打印 | 命令行 + LISP，命令级；无 ActiveX 对象模型 |
| 适合 | 需要读/改对象属性、要结果回传 | 纯命令批处理（清理、打印、格式转换） |

需要「快 + 真无界面 + 只要命令效果」时用 accoreconsole，别用 COM 硬扛；
需要「读回数据、按对象改属性」时用本宿主，accoreconsole 给不了这些。

一条实测记录：本机（AutoCAD 2020）试过 `accoreconsole.exe /i 图 /s 脚本.scr`，
进程起来后 9 分钟无输出、目标文件不变，判定为卡在许可/初始化环节，因此 v1 没有启用这条通道。
要用的话先单独验证 `accoreconsole` 能在本机跑通，再谈接入。
