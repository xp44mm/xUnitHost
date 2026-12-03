# AccoreConsole（accoreconsole 的 NETLOAD 插件）

[← 返回根目录 README](../README.md)　｜　测试：[AccoreConsoleTest](README.md)　｜　通用执行规范：[docs/xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`netstandard2.0 Library / x64`，产物 `AccoreConsole.dll`。唯一职责：被 `accoreconsole.exe` 用 `NETLOAD` 加载，在**那个进程里**读写 DWG。

> 本文档插件源码在解决方案根 `AccoreConsole/`。

- 没有测试、没有 Exe、没有 Fact —— 测试全在 [AccoreConsoleTest](README.md)。
- 引用面只有两个 mgd：`acdbmgd.dll` + `accoremgd.dll`，都 `Private=false`（运行时由 accoreconsole 提供）。
- 不引 `acmgd` / AcCui / AdUIMgd 等 UI DLL，不引 Interop，不引 `OsHost`；源码里零 `Editor` / `Window` / 顶层 `ApplicationServices.Application`。
- 只能用 `Console.WriteLine` 报信：`Editor.WriteMessage` 在 accoreconsole 里不存在。

**目录**：[引用与产物](#引用与产物)｜[源码分工](#源码分工)｜[命令与开关](#命令与开关)｜[NETLOAD 口径](#netload-口径)｜[坑位](#坑位)

## 引用与产物

```text
C:\Program Files\Autodesk\AutoCAD 2020\acdbmgd.dll      Private=false
C:\Program Files\Autodesk\AutoCAD 2020\accoremgd.dll    Private=false
```

- NETLOAD **必须**加载本项目自己的输出：`AccoreConsole/bin/Debug/netstandard2.0/AccoreConsole.dll`。别从 `AccoreConsoleTest/bin/...` 加载 —— 那里没有 `System.Memory` / `System.Buffers` 等 netstandard2.0 依赖，加载会静默失败（只回 `nil`、无插件日志、后续命令「未知命令」）。
- `AssemblyInfo.fs` 编译顺序最后，负责注册 `ExtensionApplication` / `CommandClass`。
- 交付前先跑 `AccoreConsoleTest -method "*合规守卫*"`：它读 fsproj、编译清单、PE 元数据三条一起验，比人看代码可靠。

## 源码分工

| 文件 | 内容 |
|---|---|
| `Probe.fs` | 加载横幅（程序集 / 目标框架 / 宿主进程 / CLR）与模型空间实体数；日志同时写 `ACADMGDHOST_LOG` |
| `Commands.fs` | `Entry`（`IExtensionApplication.Initialize`）、`XH_HELLO` / `XH_DB`、以及各 `CommandClass`…… |
| `XhXdata.fs` | 块定义 Xdata 读写、迁移、路由（连接线），dump/verify 成对 |
| `XhBlockReplace.fs` | 块参照替换（`XH_BLK_REPLACE`） |
| `XhBlockAttr.fs` | 块属性读写与参照属性（`XH_ATTR_*` / `XH_ATTRREF_*`） |
| `XhTableRow.fs` | 表行块定义 + 独立重开核验（`XH_TBLROW` / `XH_TBLROW_VERIFY`） |
| `XhElementRow.fs` | 元素行块（`XH_ELROW_*`） |
| `XhRowArrange.fs` | 表行按句柄清单集中重排（`XH_ROW_ARRANGE`） |
| `AssemblyInfo.fs` | 程序集级属性，编译顺序最后 |

## 命令与开关

- `XH_HELLO`（横幅）、`XH_DB`（数据库可用性）是冒烟判据；其余 `XH_*` 都是具体业务小步。
- `XH_ROW_ARRANGE`：按 `XH_ARRANGE_ORDER` 清单的句柄顺序，把 `XH_ARRANGE_BLOCK`（默认 `PID_ELEMENT_ROW`）连同属性平移成一列，`XH_ARRANGE_OUT` 另存并独立重开核验；落点 `XH_ARRANGE_BASE_X/BASE_Y/STEP_Y` 默认 8100/2800/4。
- `CommandMethod` 在 accoreconsole 里**不注册**：无头执行靠环境变量让 `Initialize` 直接调 define + verify。
  - `ACADMGDHOST_AUTORUN=1` → 横幅 + 数据库自检。
  - `XH_TBLROW_AUTORUN=1`（配 `XH_TBLROW_OUT`）→ 表行块定义 + 核验。
  - 其它模块的开关名各自在 `*_AUTORUN` / `*_OUT` 里，见 `Xh*.fs` 顶部。
- `ACADMGDHOST_LOG=<路径>` → 把 `Probe.line` 的每一行同时追加进文件（**UTF-8 + BOM**，首行前补一次 BOM）。不设就只往 stdout 写，而 stdout 被 accoreconsole 重定向到 `%TEMP%\accc*.tmp`，外层读不到。

## NETLOAD 口径

```text
(setvar "secureload" 0)
(setvar "filedia" 0)
(command "_.netload" "<插件绝对路径，正斜杠>")
XH_HELLO
XH_DB
_.quit _y
```

- `.scr` 必须**纯 ASCII + CRLF、无 BOM**；`/s` 只认绝对路径，`/i` 必给。
- accoreconsole 里 `_.quit _y` 是**放弃**修改（与完整版 `acad.exe` 相反），所以读图脚本不会改脏副本。
- 现成跑法：`AccoreConsoleTest\run.cmd`（复制种子 DWG → 生成 `.scr` → `/i` + `/s` → 打印日志）。

## 坑位

- stdout 是 UTF-16LE，且 `Console.Out` 被重定向到 `accc*.tmp`：想拿数据只能写日志文件或让 LISP 写报告。
- 日志文件约定是 **UTF-8 + BOM**，`new UTF8Encoding(true))`，守卫 Fact 另外断言首三字节 `EF BB BF`。
- **入参**（`.scr` / `.lsp` / `XH_ARRANGE_ORDER` 清单）编码 ANSI/ASCII —— AutoCAD 2020 按本地 ANSI 读，插件读清单也用 `Encoding.Default`。
- 跨程序集碰 AutoCAD 类型可能拖到 JIT 时才 `FileNotFoundException`：`Probe.banner()` 先打一行 `assembly` 证明真加载了。
- 「命令未知」十有八九是 NETLOAD 路径指错（指到测试项目的 bin）或 DLL 缺依赖，不是命令名写错。
