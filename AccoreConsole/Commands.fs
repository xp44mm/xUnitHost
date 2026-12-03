namespace AccoreConsole

open System
open System.Reflection
open System.Runtime.Versioning
open Autodesk.AutoCAD.Runtime
open Autodesk.AutoCAD.DatabaseServices

/// 加载即执行兜底。
/// batchplot-plugin 的实测：控制台里 netload 能跑 Initialize，但 CommandMethod 可能不注册。
/// 所以 Initialize 先无条件报一行「确实加载了」，再按环境变量决定是否直接干活。
type Entry() =
    interface IExtensionApplication with
        member _.Initialize() =
            Probe.line "loaded" "IExtensionApplication.Initialize 被调用"

            if Environment.GetEnvironmentVariable "ACADMGDHOST_AUTORUN" = "1" then
                Probe.line "autorun" "Initialize 直接跑（不经过命令注册）"
                Probe.banner()
                Probe.database()

            // 表行块：CommandMethod 在无头控制台不注册，走 Initialize 自动执行。
            if Environment.GetEnvironmentVariable "XH_TBLROW_AUTORUN" = "1" then
                Probe.line "autorun" "表行块定义 + 独立重开核验"
                XhTableRow.define ()
                XhTableRow.verify ()

            // 行块替换：只读清点 / 替换并核验
            if Environment.GetEnvironmentVariable "XH_SWAP_DUMP" = "1" then
                Probe.line "autorun" "行块替换：只读清点"
                XhRowSwap.dump ()

            if Environment.GetEnvironmentVariable "XH_SWAP_RUN" = "1" then
                Probe.line "autorun" "行块替换：替换 + 核验"
                XhRowSwap.swap ()
                XhRowSwap.verifyOutput ()

            if Environment.GetEnvironmentVariable "XH_SWAP_VERIFY" = "1" then
                Probe.line "autorun" "行块替换：只重开核验"
                XhRowSwap.verifyOutput ()

        member _.Terminate() = ()

/// 两个自定义命令：脚本按名字调用，能不能调起来就是「命令注册」这件事的判据。
type Commands() =

    [<CommandMethod("XH_HELLO")>]
    member _.Hello() =
        Probe.banner()

    [<CommandMethod("XH_DB")>]
    member _.Db() =
        Probe.database()

/// 块定义 Xdata 读写的命令入口。单独一个 CommandClass，AssemblyInfo 里显式声明。
type XdataCommands() =

    [<CommandMethod("XH_XD_DUMP")>]
    member _.Dump() =
        XhXdata.dumpBlocks ()

    [<CommandMethod("XH_XD_WRITE")>]
    member _.Write() =
        XhXdata.writeXdata ()

    [<CommandMethod("XH_XD_VERIFY")>]
    member _.Verify() =
        XhXdata.verifyXdata ()

    [<CommandMethod("XH_XD_SHOW")>]
    member _.Show() =
        XhXdata.showXdata ()

    /// 新版连接线示例 Xdata：写入 + 读回核对；recipe 走 XH_XD_ROUTE_RECIPE。
    [<CommandMethod("XH_XD_ROUTE")>]
    member _.Route() =
        XhXdata.routeWriteXdata ()

    /// 新版连接线示例 Xdata：独立进程重开读回核对。
    [<CommandMethod("XH_XD_ROUTE_VERIFY")>]
    member _.RouteVerify() =
        XhXdata.routeVerifyXdata ()

    /// 批量迁移 Xdata：删系统段/旧应用、旧业务应用改名 PID_CONNECTION、按 recipe 补回点向式数据。
    [<CommandMethod("XH_XD_MIGRATE")>]
    member _.Migrate() =
        XhXdata.migrateWriteXdata ()

    /// 独立进程复核迁移结果：扫描所有块定义，确认待删应用无残留。
    [<CommandMethod("XH_XD_MIGRATE_VERIFY")>]
    member _.MigrateVerify() =
        XhXdata.migrateVerifyXdata ()

    /// 紧凑导出接入点：一行一个块 `X|块名|KIND|px,py|dx,dy|…`（管线规整用）
    [<CommandMethod("XH_XD_LIST")>]
    member _.List() =
        XhXdata.listXdata ()

    [<CommandMethod("XH_XD_DBG")>]
    member _.Dbg() =
        XhXdata.dbgTypes ()

    [<CommandMethod("XH_XD_STRIP")>]
    member _.Strip() =
        XhXdata.stripXdata ()

    [<CommandMethod("XH_XD_CLR")>]
    member _.Clr() =
        XhXdata.dbgClear ()

    /// 按句柄（XH_XD_HANDLE）只读打印 INSERT 引用的块定义 XData
    [<CommandMethod("XH_XD_HANDLE")>]
    member _.ByHandle() =
        XhXdata.showByHandle ()

/// 从库图把块定义实体 + PID_CONNECTION Xdata 替换进当前图纸。
type BlockReplaceCommands() =

    [<CommandMethod("XH_BLK_REPLACE")>]
    member _.Replace() =
        XhBlockReplace.replaceBlocks ()

/// 表行块定义：新图里建 TABLE_ROW，另存后独立重开核验。
type TableRowCommands() =

    [<CommandMethod("XH_TBLROW")>]
    member _.Define() =
        XhTableRow.define ()

    [<CommandMethod("XH_TBLROW_VERIFY")>]
    member _.Verify() =
        XhTableRow.verify ()

/// P&ID 表行块：先只读探查 PID_DATAROW，再按同风格定义 PID_ELEMENT_ROW。
type ElementRowCommands() =

    [<CommandMethod("XH_ELROW_DUMP")>]
    member _.Dump() =
        XhElementRow.dump ()

/// P&ID 数据行块：按用户给定 9 列定义 PNID_DATA_ROW，另存后独立重开核验。
type PnidDataRowCommands() =

    [<CommandMethod("XH_PNIDROW_DEFINE")>]
    member _.Define() =
        XhPnidDataRow.define ()

    [<CommandMethod("XH_PNIDROW_VERIFY")>]
    member _.Verify() =
        XhPnidDataRow.verify ()

/// P&ID 表行集中重排：按句柄清单（系统流程顺序）平移块参照与属性，另存并核验。
type RowArrangeCommands() =

    [<CommandMethod("XH_ROW_ARRANGE")>]
    member _.Arrange() =
        XhRowArrange.arrange ()

/// 块定义内属性定义（AttributeDefinition）的清点与删除。
type BlockAttrCommands() =

    [<CommandMethod("XH_ATTR_DUMP")>]
    member _.Dump() =
        XhBlockAttr.dumpAttrs ()

    [<CommandMethod("XH_ATTR_DEL")>]
    member _.Delete() =
        XhBlockAttr.deleteAttrs ()

    [<CommandMethod("XH_ATTRREF_DUMP")>]
    member _.RefDump() =
        XhBlockAttr.dumpRefAttrs ()

    [<CommandMethod("XH_ATTRREF_DEL")>]
    member _.RefDelete() =
        XhBlockAttr.deleteRefAttrs ()

/// 按图层把块参照换成库图行块，并迁移属性。
type RowSwapCommands() =

    [<CommandMethod("XH_ROW_SWAP_DUMP")>]
    member _.Dump() =
        XhRowSwap.dump ()

    [<CommandMethod("XH_ROW_SWAP")>]
    member _.Swap() =
        XhRowSwap.swap ()
        XhRowSwap.verifyOutput ()

    [<CommandMethod("XH_ROW_SWAP_VERIFY")>]
    member _.Verify() =
        XhRowSwap.verifyOutput ()
