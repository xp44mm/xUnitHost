/// 用途：会话身份指纹（PID、启动毫秒、文档路径、保存时间、脏标记），供挂回认人。
/// 调用：构造 Identity 记录；按字段与现场快照比对。

namespace OsHost
    
    type Identity =
        {
          
          Pid: int
          
          StartedMs: int64
          
          DocPath: string option
          
          SavedMs: int64
          
          Dirty: bool
        }
