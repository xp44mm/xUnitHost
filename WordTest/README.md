# WordTest（Word 会话层与协作 Fact 项目）

[← 返回根目录 README](../README.md)　｜　Word 业务链路：[wordhost.md](wordhost.md)　｜　HTML 专题：[docx-to-html.md](../HtmlTest/docx-to-html.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。装 Word 一条线的会话与协作 Fact，外加 Word 自己的挂回闸门与 ROT 前缀的离线验证。

- `Session.fs` 是 Word/Excel 会话层（本机唯一一份）：开一次 host、连着用几步、凭地址回来、按原状态收尾。
- `RotPrefixTest.fs` 从 `OsTest` 搬来：`WordHost.Rot` 的前缀固化与端到端登记 —— 验的是 host 的行为，就住在 host 的测试项目里。
- `HtmlToolTest.fs` 验 `WordHost.Html`（TOC 域删除 / 原位冻结 reference.docx 模板 / HTML 直出 docx）；模板原位引用不依赖 pandoc，直出与 Word→HTML 仍需 pandoc。
- 两个入口：`Host.openSession`（首次进入，本机没有才起）与 `Host.resolve`（按地址回来，只接现成实例）—— 不能混用。
- 转换类 Fact 在 [ConvertTest](../ConvertTest/README.md)；Excel 在 [ExcelTest](../ExcelTest/README.md)；PowerPoint 的闸门与前缀在 [PowerPointTest](../PowerPointTest/README.md)。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[地址与收尾](#地址与收尾)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

# 离线：只验闸门，不起任何 Office
XUNITHOST_RUN_FACTS=1 WordTest/bin/Debug/net10.0/WordTest.exe -method "*PID 闸门*" -noColor -showLiveOutput

# 真机：从零起 Word 做一条命令（要求本机没有 WINWORD 在跑）
XUNITHOST_RUN_FACTS=1 WordTest/bin/Debug/net10.0/WordTest.exe -method "*方式一*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- 要求「起初没有 Word」的 Fact 会先 `requireClean "WINWORD"`，不干净就 Skip，不去关用户的窗口。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `AttachGateTest.Word 挂回 PID 闸门 不合格就地拒绝` | PID ≤ 0、不是本进程映像 → 同步交回已完成 faulted，连 STA 队列都不排 | 离线 |
| `RotPrefixTest.ROT 前缀：只认 Word 自己的前缀` | `WordHost.Rot` 只认 `!WordVSTO.Instance.<pid>`，别家的登记名不认 | 离线 |
| `RotPrefixTest.ROT 前缀：按 Word 前缀登记一次，枚举回来能认出 pid` | 自己登记进 ROT 再枚举，靠前缀认回本进程 pid | 离线（只碰 ROT） |
| `HtmlToolTest.无格式HTML工具：目录域整段删掉只留占位段` | `WordHost.Toc.strip` 按段落 + 域深度删 TOC，原位只剩 `〔目录〕`，域字符无残留 | 离线 |
| `HtmlToolTest.HTML转docx：reference.docx 原位引用冻结中文模板` | 无条件使用 `PandocZhDocxTemplate/output/reference-zh.docx`；16 个 part 与 50 个 styleId 全在，宋体 12pt / 首行 2 字符 / 段后 6pt、黑体标题 18·16·14、A4 + 2 cm、表头 `F2F2F2`、theme 正文字体宋体 | 离线 |
| `HtmlToolTest.HTML转docx：不经过 Word 直出` | `HtmlToDocx.convert`：pandoc 直出 docx、`<title>` 不变成 Title 段、表宽 `pct 5000` 且网格拉满正文宽、表头逐格 `F2F2F2`、图嵌入、校验清单全过 | 需本机 pandoc |
| `CollaborationTest.方式一 一条命令` | 开 → 做 → 关，host 不留（`execOnceQuery`） | 无 WINWORD 在跑 |
| `CollaborationTest.方式二 合作完成` | 开一次、连着用三步、最后按第一步之前的状态收尾 | 无 WINWORD 在跑 |
| `CollaborationTest.方式二 跨进程` | 再起一份本程序（`SecondProcessTest`），只拿地址回来接同一份文档 | 无 WINWORD 在跑 |
| `CollaborationTest.按地址回来只打招呼` | 没实例时报错，绝不新建 | 离线 |
| `CollaborationTest.指纹` | 保存过之后老地址作废，严格拒、宽松给新地址 | 无 WINWORD 在跑 |
| `SecondProcessTest.第二个进程` | 被父进程通过环境变量唤醒，凭地址接回、说一句、写回文件 | 只在被唤醒时执行 |

## 地址与收尾

```text
<种类>:<pid>:<进程启动毫秒>:<最后保存毫秒>:<路径指纹>:<归属>
word:9232:1793863068197:1793863070426:790cb57f:w
```

- 每步执行后重拍快照、用返回的新地址；保存后旧地址被拒是正常保护。
- `Owned=w` 才允许收尾关掉；用户原有实例（`u`）一个字不动。
- 默认不收摊：没有「关本文档 / Quit / kill」的收尾 Fact，跑完活现场留着交差。

## 坑位

- `Kind` 只有 `Word` / `Excel`；PowerPoint 与 AutoCAD 不走这个会话层，别找 `execAcad`。
- 第二个进程就是**本程序自己**再起一份（`Report.selfExe()`），不是另编一个程序；回话走文件，不从混着 runner 输出的 stdout 挑数据。
- 会话层里同步入口不会自动切线程，排进固定 STA 或用 `STA.runAsync(...).Unwrap()`；在 STA 里阻塞等待会自等死锁。
- 地址对不上（PID 复用、文档被换、别人另存过）默认拒绝，不要退回「随便接一只」。
