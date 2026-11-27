# AcadMgdHost

[← 返回根目录 README](../README.md)

**定位**：`netstandard2.0 / x64`，accoreconsole 插件。xunit Fact 不在此项目，统一在 [xUnitHost](../xUnitHost/README.md)。

> 源码留档：已并入 [`AcadHost`](../AcadHost/README.md)，本项目已从解决方案移除，不再参与编译；守卫已迁到 `AcadHost.dll`。

## 源码与相关测试

- 源码：`AssemblyInfo.fs`、`Commands.fs`、`Probe.fs`、`XhBlockAttr.fs`、`XhBlockReplace.fs`、`XhElementRow.fs`、`XhTableRow.fs`、`XhXdata.fs`。
- 相关 Fact：`../xUnitHost/` 下的 `Xh*Test.fs`、`AcadMgdGuardTest.fs`、`DwgProbeTest.fs` 等。

## LISP 存放约定

- `FSharp.AutoLisp` 是本机另一只仓库，用来初步验证大模型编写的autolisp代码的语法错误。
- 如果编写`.lsp`代码，写好并通过`FSharp.AutoLisp`验证后，统一存放在"C:\Application Data\GitHub\xp44mm\FSharp.AutoLisp\samples"中。

四家挂回规则见 [根目录 README](../README.md)。
