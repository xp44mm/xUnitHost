/// 全局 Fact 闸门：所有测试默认 Skip，防止批量命令或大模型误跑有副作用的真机 Fact。
/// 显式执行：XUNITHOST_RUN_FACTS=1 AccoreConsole.exe -method "..." -noColor -showLiveOutput
/// 只是把 Skip 决定权从每个 Fact 体内提到特性层；测试体一行不改。
namespace AccoreConsoleTest

open System
open Xunit

/// 继承 FactAttribute，按环境变量决定 Skip 文本。
/// 未设 XUNITHOST_RUN_FACTS：Skip 非空，xUnit 只登记不执行。
/// 设为 1 / true（大小写不敏感）：Skip 为空，正常执行。
[<AttributeUsage(AttributeTargets.Method, AllowMultiple = false, Inherited = true)>]
type GuardedFactAttribute() =
    inherit FactAttribute()

    do
        let armed =
            match Environment.GetEnvironmentVariable("XUNITHOST_RUN_FACTS") with
            | null -> false
            | v -> v = "1" || String.Equals(v, "true", StringComparison.OrdinalIgnoreCase)

        if not armed then
            base.Skip <- "默认跳过：设 XUNITHOST_RUN_FACTS=1 才执行（Fact 可能有副作用）"
