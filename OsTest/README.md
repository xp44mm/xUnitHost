# OsTest（平台层 Fact 项目）

[← 返回根目录 README](../README.md)　｜　平台 API：[oshost.md](oshost.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。只装平台层（`OsHost`）的离线 Fact：STA 单例语义、ROT 前缀的通用切/拼、未知编码文本、无格式 HTML 的 id 注入与良构校验。

- 全部离线：不起 Office、不碰 COM、不读客户文件，临时产物只写 `%TEMP%`。
- 只引 `OsHost`，不引任何 host。各家的 ROT 前缀（`WordHost.Rot` / `PowerPointHost.Rot`）与端到端登记在 [WordTest/RotPrefixTest.fs](../WordTest/RotPrefixTest.fs)：验的是 host 的行为，就住在 host 的测试项目里。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

XUNITHOST_RUN_FACTS=1 OsTest/bin/Debug/net10.0/OsTest.exe -method "*STA*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- `STA 关停` 默认还会再跳一次：它会把进程的 STA 毒掉，要验就单开一个进程、只跑它（`XUNITHOST_STA_SHUTDOWN=1`）。

## Fact 清单

| Fact | 干什么 |
|---|---|
| `StaThreadTest.STA 单例` | `run` / `runAsync` / `here` 都排在同一条固定 STA 线程上 |
| `StaThreadTest.STA 自等` | 在 `run` 的活儿里再 `run` → 当场报错，不挂死 |
| `StaThreadTest.STA 关停` | `shutdown` 之后 `run` / `runAsync` 一律拒绝，`here` 仍可用 |
| `RotTest.ROT 前缀` | 通用层只按 `<前缀><pid>` 的形状切/拼，不合法一律 None；不认任何一家 |
| `TextFileTest.文本读取` | 先认 BOM，再判 UTF-8 / GBK / ASCII，歧义写进编码名 |
| `PlainHtmlIdsTest.无格式HTML当XML` | 续号补 id、head 工具引用、幂等、`InjectTools=false`、非 polyglot 拒绝 |

报告一律「标题 → 事实行 → 结论」。

## 坑位

- 平台层的改动牵动四家 host：改 `OsHost` 后至少跑一遍本项目的 STA / 文本 / HTML 三条。
- ROT 前缀的实现与断言都在 host 侧（`WordHost.Rot` / `PowerPointHost.Rot`，测试见 WordTest）；本项目只验「通用层只切/拼」。
- 临时文件用 `Environment.ProcessId` 隔离，避免并行或残留互相覆盖。
