# Host API 与容器行为（早绑定 R23）

源码（容器，全部在 `AutoCADHost/` 项目里）：

| 文件 | 管什么 |
|---|---|
| `Host.fs` | 实例生死：`exec` / `execQuery` / 接管 / 退出兜底 / 忙等重试 / 打开另存 |
| `Template.fs` | 静默模板生产端（9 个系统变量 → `.dwt`），与 `Host.newDocument` 的消费端成对 |

容器只有 `exec` / `execQuery` 一种形态：一次进程、一个实例、一段活。没有批次、没有常驻服务、没有步骤间传值。

业务项目 `AutoCADHost.Actions` 通过 `ProjectReference` 引用；
容器本身可打包为 NuGet `AutoCADHost`（打包时注意把两个 Interop dll 一起带上）。

## 公开签名

```fsharp
// 容器
Host.exec      : (AcadApplication -> unit) -> int                 // 失败 = 退出码 1 + stderr
Host.execQuery : (AcadApplication -> 'T) -> Result<'T, string>    // 失败 = Error 原因
Host.explainException : exn -> string
Host.release   : obj -> unit

// 动作层脚手架
Host.waitQuiescent : AcadApplication -> int -> bool                     // 等 IsQuiescent
Host.retryBusy     : int -> (unit -> 'T) -> 'T                          // 等「对方忙」过去再重试
Host.templatePath  : string option                                      // 找到的 .dwt（没找到 = None）
Host.newDocument   : AcadApplication -> AcadDocument                    // 按模板建新图
Host.openDrawing   : AcadApplication -> string -> bool -> AcadDocument  // app → 路径 → 只读?
Host.closeDrawing  : AcadDocument -> unit                               // 关掉且不保存
Host.saveAs        : AcadApplication -> AcadDocument -> string -> unit  // 按扩展名选格式，校验落盘
```

类型全部来自 `Autodesk.AutoCAD.Interop`（`AcadApplication` / `AcadDocument`）与
`.Interop.Common`（几何与数据库类型）。枚举是真枚举，如 `AcWindowState.acMin`、
`AcSaveAsType.ac2018_Template` / `ac2018_dwg` / `ac2018_dxf`。

**没有 `sendCommand`。** 这是刻意的：详见 `../README.md` §1 与 `autocad-com-notes.md`。

## action 能拿到什么

`AcadApplication` 是强类型接口，成员直接点：`app.Version`、`app.Documents`、`app.ActiveDocument`、
`app.GetAcadState().IsQuiescent`、`app.Quit()`。
图对象 `AcadDocument`：`doc.ModelSpace`、`doc.PaperSpace`、`doc.Layers`、`doc.Blocks`、`doc.Layouts`、
`doc.GetVariable("ACADVER")`、`doc.SetVariable(name, value)`、`doc.SaveAs(...)`、`doc.FullName`、
`doc.Saved`（**只读**，别想赋值）。

## exec 与 execQuery 的差异

| | `exec` | `execQuery` |
|---|---|---|
| action 类型 | `AcadApplication -> unit` | `AcadApplication -> 'T` |
| 失败表达 | 退出码 1 + stderr | `Error message` |
| 退出不干净时 | **退出码拉成 1** | 只在 stderr 提示，仍返回 `Ok` |
| 用途 | 有产物落盘（`purge`） | 要读值出来（`info` / `var` / `demo` / `template`） |

## 容器内部按顺序做了什么

`openAcad`（私有）：

0. **先试接管**：`acad.exe` 在跑且 ROT 里拿得到 `AcadApplication`，并且它**零文档**（`Documents.Count = 0`，
   AutoCAD 起始页）→ 接管，省掉冷启动。接管后**自己另建一张工作图**；
   判定不过（打开了任何图纸 / 拿不到对象）直接落到第 1 步，提示「不接管，请自行保存并关闭」。
1. 扫 `acad.exe`；有就弹模态框请用户保存并完全退出（退干净自动关框继续；点取消则抛异常）
2. 拍进程快照 → `Activator.CreateInstance(Type.GetTypeFromProgID "AutoCAD.Application.23") :?> AcadApplication`
3. `Visible <- true` —— 明确可见，理由见 `../README.md` §3
4. 轮询 `GetAcadState().IsQuiescent` 直到就绪，最长 240 s（冷启动分钟级）
5. `ensureVersion`：读 `Application.Version`，主版本不是 23 就在 stderr 警告
6. 取 `ActiveDocument`；一张图都没有就 `newDocument`（按模板建）
7. 只补写一条 `PROXYNOTICE=0`：它是注册表级、模板带不走，且为 1 时打开带代理对象的图会弹模态框，
   进程外调用方没人点，`Documents.Open` 就永远不返回
8. `Pids`：自建实例取「新出现的进程 − 基线」；接管的实例由它自己的 `HWND` +
   `GetWindowThreadProcessId` 反查（**只认这一个 pid，绝不拿「所有 acad 进程」当自己的**，否则兜底会误杀用户的另一个实例）

接管判据就是**零文档**：`Documents.Count = 0`（起始页）。有文档（哪怕是空的白纸）一律不接管 ——
用户开着它就有意图，让他自己保存并退出。
注意 AutoCAD 关掉最后一张图会**自动再建一张 `Drawing1`**，所以零文档基本只在「刚启动、停在起始页」时出现。

`quit`（私有）：接管来的和自建的实例**走同一条路**（留一个空 AutoCAD 没价值，反而让人不敢关）：

1. 等一轮 `IsQuiescent`（操作没跑完时 Close/Quit 会报 "unable to service automation request"）
2. 倒序 `doc.Close(box false, Type.Missing)` —— 丢弃改动、不弹保存框（`Saved` 只读，改不了）
3. `Quit()` → `ReleaseComObject` → `GC.Collect` ×2
4. 等 20 s → 仍在的 `Kill`（只杀自己的 pid）→ 再等 1 s → 返回顽固 pid

`runInSta`：当前线程不是 STA 时，把整段活儿丢给新的 STA 线程。`main` 带 `[<STAThread>]` 通常不触发。

## retryBusy：为什么必须有

AutoCAD 是另一个 STA 进程。它正在加载图形、重生成、刷新界面时，进程外调用会被**立刻回绝**：

```
0x80010001 RPC_E_CALL_REJECTED
0x8001010A RPC_E_SERVERCALL_RETRYLATER
```

这不是我们写错了，是对方明说「现在忙」。实测中它随时会来：`SetVariable` 循环里前 4 个成功、
后 5 个被拒；`GetVariable` 连读几个变量时也会抽一两个。

**被拒的调用如果不重试，就会被 `try/with` 吞成「失败」或「跳过」** —— 这类假失败最难查。
所以凡是要多次调用 COM 的地方，都过 `retryBusy`：

```fsharp
Host.retryBusy 60000 (fun () -> doc.SetVariable("EXPERT", box 5))
Host.retryBusy 120000 (fun () -> summarizeCore doc)      // 整段重跑，避免半截假数据
```

COM 官方的解法是给调用方线程注册 `IMessageFilter`，让 COM 层自动重投 —— 本仓库已经启用
（`Host.fs` 的 `ComFilter`，`runInSta` 里自动注册，业务代码无感）。它与 `retryBusy` 叠加：
过滤器负责透明重试，`retryBusy` 负责超时上界。绑定细节见 `autocad-com-notes.md` §5.1。

## 块级批量（`Blocks.fs`）

从 `CuislCad`（netload 插件）搬过来的块操作，全部重写成 ActiveX。
**除注明「留在插件」的外，这些原命令已从插件源码删除**——同一件事只有一处实现，避免两边行为漂移：

| 函数 | 对应的原命令 | 备注 |
|---|---|---|
| `listBlocks` | — | 诊断用：布局块/外参/动态/成员数/说明 |
| `scale` | `ScaleBlocks` | `Units <- acInsertUnitsMillimeters`、`BlockScaling <- acUniform` |
| `setComments` | `SetBlockComments` | TSV 第二行起，前两列 |
| `rename` | `RenameBlocksByTsv` | 先临时名再目标名，链式/循环换名安全 |
| `attachAttributes` | `CopyComponentToHost` | 插入点重合聚类（1e-6），`component` → `host` |
| `attrSync` | `CopyBlockAttributes` | 只有一半：复制属性定义，**不补块参照**（补参照在插件里） |
| `dynamicProps` | — | ActiveX 独有：`GetDynamicBlockProperties` 读参数（插件没做这个只读清单） |
| `collectBlockInfo` + `writeSqlite` | `ExportBlockInfo` | **没有 `Bitmap` 列**（位图只有插件能取）；插件原文件已删 |

| 原命令 | 现在放哪儿 |
|---|---|
| `StripDynamicBlocks` | **留在插件**（主机不实现，见下） |
| `ExportBlockInfo` 的位图部分 | **留在插件**，且只剩这一半：`ExportBlockThumbnails` / `导出块缩略图`（导 PNG，不写 sqlite） |
| `AUDIT` | **留在插件**（`体检`） |

### 三个必须知道的 ActiveX 事实

1. **COM 集合的基址不统一。** `AcadBlocks` 实测是 **0 起**：`Count = 10` 时 `Item(10)` 直接报
   `DISP_E_BADINDEX`（`Value does not fall within the expected range.`）。
   按 1 起遍历会**静默少一个块**（旧 `Purger` 就吃了这个亏：最后一类项永远被跳过）。
   所以统一走 `Host.eachItem`，它先探 `Item(0)` 判定基址。
2. **`AcadModelSpace` 不是 `AcadBlock`。** 想统一遍历「模型空间 + 各布局 + 各块定义」，
   必须从 `doc.Layouts.Item(i).Block` 拿（`Layouts` 里包含 Model）。
3. **`AcadBlocks` 没有 `Has`。** 判断块是否存在只能 `Item(name)` 试探（`blockExists`）。

### 能力缺口（明确不做，不假装能做）

| 想做 | ActiveX 现状 | 现在谁做 |
|---|---|---|
| 动态块转静态块 | 无扩展字典；`ConvertToStaticBlock` 未在 23.1 类型库暴露 | 插件 `StripDynamicBlocks` |
| 动态块**参数**读写 | 求值图/参数-动作对象 | 主机 ✅ `GetDynamicBlockProperties` + `Value`（`dynprops` 只读） |
| 取块预览位图 | 无 `Utils.GetBlockImage`、无 `PreviewIcon` | 插件 `ExportBlockThumbnails` / `导出块缩略图` |
| 给已有块参照补属性参照 | 无对应接口 | 插件 `CopyBlockAttributes`（主机只报个数） |
| AUDIT 修错 | `Database` 只有 `AuditXData` | 插件 `AuditDrawing` |

原则：**能在 ActiveX 里干净做完的才留在主机；做不干净的一律回插件，主机不留空壳。**

## 调用约定

- **一个实例跑完一批文件**。AutoCAD 冷启动 20~60 s；失败隔离靠循环里的 `try`，不靠重启进程。
- **action 内不要 `Quit` / 不要管进程**：实例生死只有容器管。
- **不许 Save 回源路径**：改完 `saveAs` 到新路径。容器退出时一律丢弃。
- **不要 `Close` 正在用的图**：用 `Host.closeDrawing` 关自己的那张；其余由容器统一关。
- **不要 `ReleaseComObject`**：容器在 `quit` 统一做。
- **不要自己设静默变量**：模板已经烘好了；唯一例外是 `PROXYNOTICE`，容器在开会话时补一次。
- **不要在 action 里拼命令字符串**：需要只有命令行才有的能力（`AUDIT` 之类），回插件做，
  别回头用 `SendCommand`。`PURGE` 已经用纯 ActiveX 实现（`Purger.fs`），`PLOT` 走 `Document.Plot`。
