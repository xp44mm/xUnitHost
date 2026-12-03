/// 用途：未知编码文本统一解码（BOM 优先 + UTF-8/GBK 判定）。
/// 调用：一律用 decodeAllLinesAsync path 得（编码名, 行数组）；字节版 decodeAllLines bytes。

namespace OsHost
    
    [<RequireQualifiedAccess>]
    module TextFile =
        
        val decodeAllText: bytes: byte array -> string * string
        
        val decodeAllLines: bytes: byte array -> string * string array
        
        val decodeAllTextAsync:
          path: string -> System.Threading.Tasks.Task<string * string>
        
        val decodeAllLinesAsync:
          path: string -> System.Threading.Tasks.Task<string * string array>
