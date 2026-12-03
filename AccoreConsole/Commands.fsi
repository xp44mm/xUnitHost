/// 用途：accoreconsole 命令入口（XH_*）：加载自检、Xdata、块替换、表行、元素行、块属性。
/// 调用：NETLOAD 后在脚本里直接输命令名，如 XH_HELLO / XH_DB / XH_XD_LIST。

namespace AccoreConsole
    
    type Entry =
        interface Autodesk.AutoCAD.Runtime.IExtensionApplication
        
        new: unit -> Entry
    
    type Commands =
        
        new: unit -> Commands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_DB")>]
        member Db: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_HELLO")>]
        member Hello: unit -> unit
    
    type XdataCommands =
        
        new: unit -> XdataCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_HANDLE")>]
        member ByHandle: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_CLR")>]
        member Clr: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_DBG")>]
        member Dbg: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_DUMP")>]
        member Dump: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_LIST")>]
        member List: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_MIGRATE")>]
        member Migrate: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_MIGRATE_VERIFY")>]
        member MigrateVerify: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_ROUTE")>]
        member Route: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_ROUTE_VERIFY")>]
        member RouteVerify: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_SHOW")>]
        member Show: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_STRIP")>]
        member Strip: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_VERIFY")>]
        member Verify: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_XD_WRITE")>]
        member Write: unit -> unit
    
    type BlockReplaceCommands =
        
        new: unit -> BlockReplaceCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_BLK_REPLACE")>]
        member Replace: unit -> unit
    
    type TableRowCommands =
        
        new: unit -> TableRowCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_TBLROW")>]
        member Define: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_TBLROW_VERIFY")>]
        member Verify: unit -> unit
    
    type ElementRowCommands =
        
        new: unit -> ElementRowCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ELROW_DUMP")>]
        member Dump: unit -> unit
    
    type PnidDataRowCommands =

        new: unit -> PnidDataRowCommands

        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_PNIDROW_DEFINE")>]
        member Define: unit -> unit

        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_PNIDROW_VERIFY")>]
        member Verify: unit -> unit

    type RowArrangeCommands =
        
        new: unit -> RowArrangeCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ROW_ARRANGE")>]
        member Arrange: unit -> unit
    
    type BlockAttrCommands =        
        new: unit -> BlockAttrCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ATTR_DEL")>]
        member Delete: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ATTR_DUMP")>]
        member Dump: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ATTRREF_DEL")>]
        member RefDelete: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ATTRREF_DUMP")>]
        member RefDump: unit -> unit

    type RowSwapCommands =
        
        new: unit -> RowSwapCommands
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ROW_SWAP")>]
        member Swap: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ROW_SWAP_DUMP")>]
        member Dump: unit -> unit
        
        [<Autodesk.AutoCAD.Runtime.CommandMethod ("XH_ROW_SWAP_VERIFY")>]
        member Verify: unit -> unit
