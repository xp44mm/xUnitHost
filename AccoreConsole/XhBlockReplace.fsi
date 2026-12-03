/// 用途：按配方替换块定义并保留 Xdata。
/// 调用：parseRecipe path 得 Mapping[]；命令里走 replaceBlocks。

module AccoreConsole.XhBlockReplace

type Mapping =
    {
      Target: string
      SourcePath: string
      SourceBlock: string
      
      Rename: string
    }

val parseRecipe: path: string -> Mapping array

val replaceBlocks: unit -> unit
