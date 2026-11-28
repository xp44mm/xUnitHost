# ConvertTest（批量转换 Fact 项目）

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。装 `Convert*` 一组 Fact：`.doc`/`.xls`/`.ppt` 转新格式、批量分派、原件保护、三家安全开关。

- `ConvertCore.fs` 是测试侧底座：`Item` / `Outcome` / 路径规则，**不含任何 Office 调用**。
- `Convert.fs` 只做分派与事后核对；真正的转换在 host 库末尾（`WordHost.DocUpgrade` / `ExcelHost.XlsUpgrade` / `PowerPointHost.PptUpgrade`）。
- 两条硬规矩：**转完立刻核对内容**（正文 / 格子值 / 幻灯片文字），对不上就当失败、原件保留；**只删核对通过的**。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[原件保护](#原件保护)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

# 纯逻辑：格式码与 KIND 分轮，不起 Office
XUNITHOST_RUN_FACTS=1 ConvertTest/bin/Debug/net10.0/ConvertTest.exe -method "*四条路*" -method "*KIND*" -noColor -showLiveOutput

# 真机转换：要求本机没有 WINWORD / EXCEL 在跑（Fact 自己起、自己核）
XUNITHOST_RUN_FACTS=1 ConvertTest/bin/Debug/net10.0/ConvertTest.exe -method "*doc 转 .docx*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- 转换要自己从零起实例，机器上已有同名进程就 `requireClean` → Skip，绝不去碰用户手上的文档。
- 轮次戳可用 `XUNITHOST_CONVERT_STAMP` 指定，便于同一批续跑。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `ConvertTest.转换：四条路各管各的后缀和格式码` | 纯逻辑：判宏 → 选路的映射 | 离线 |
| `ConvertTest.转换：.doc 转 .docx、.xls 转 .xlsx` | 临时造两份老格式，转完逐字/逐格核对，原件不动 | 无 WINWORD / EXCEL |
| `ConvertBatchTest.转换：.ppt 也走批量分派` | 幻灯片文字一字不差 | 无 POWERPNT |
| `ConvertBatchTest.转换：备份、重名让位、送回收站` | 批量目录里全跑一遍 | 三家干净 |
| `ConvertFolderTest.真目录：先清点` | 只读清点要转哪些，一个文件都不动 | 目录路径 |
| `ConvertFolderTest.真目录：转完核对才送回收站` | 逐份核对通过才处理原件 | 三家干净 |
| `ConvertSafetyTest.安全开关：*` | 三家各起一次实例，读回 `DisplayAlerts` / 宏设置真实值；KIND 与 LIMIT 是纯逻辑 | 对应软件 |

## 原件保护

- 写用户真文件前先完整备份，逐份比大小。
- 重名让位用本轮固定戳；同一轮重跑不会互相覆盖。
- 原件只送**回收站**，不 `File.Delete`；只处理核对通过的清单，失败的原件原样保留。
- 批量取件按 `OrdinalIgnoreCase` 稳定排序，不依赖区域设置。

## 坑位

- 判不出宏就失败并保留原件，绝不猜「没宏」。
- 删之前先清只读属性：压缩包、邮件带来的文件常带 `ReadOnly`。
- 清单按首列匹配时注意 BOM 可能让第一行匹配失败。
- 转换 Fact 自己起实例：跑之前确认三家都没在用，否则会 Skip（不是失败）。
