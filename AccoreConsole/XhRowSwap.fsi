/// 用途：按图层把块参照换成库图行块，并迁移属性。
/// 调用：环境变量 XH_SWAP_* 驱动；命令 XH_ROW_SWAP_DUMP / XH_ROW_SWAP。

module AccoreConsole.XhRowSwap

/// 只读清点：图内指定图层的块参照 + 库图行块属性定义。
val dump: unit -> unit

/// 替换并迁移属性，另存 XH_SWAP_OUT，再独立重开核验。
val swap: unit -> unit

/// 独立重开 XH_SWAP_OUT 核验（命令 XH_ROW_SWAP_VERIFY）。
val verifyOutput: unit -> unit
