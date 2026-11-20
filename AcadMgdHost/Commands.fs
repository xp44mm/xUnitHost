namespace AcadMgdHost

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

/// 从库图把块定义实体 + PID_PORTS Xdata 替换进当前图纸。
type BlockReplaceCommands() =

    [<CommandMethod("XH_BLK_REPLACE")>]
    member _.Replace() =
        XhBlockReplace.replaceBlocks ()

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
