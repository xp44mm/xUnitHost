/// 用途：把“开始/结束”事件配成可等待的 Task，含超时与退订。
/// 调用：ofEvents beginEvt endEvt 得事件对；runTaskWith options pair start；用 defaults 配超时。

namespace InterOp

    module internal ComBusy =
        
        val test: ex: exn -> bool
    
    [<Interface>]
    type ISubscription =
        inherit System.IDisposable
    
    type EventPairSource<'Begin,'End> =
        {
          
          SubscribeBegin: (('Begin -> unit) -> System.IDisposable)
          
          SubscribeEnd: (('End -> unit) -> System.IDisposable)
        }
    
    [<RequireQualifiedAccess>]
    module EventPair =
        
        type Options =
            {
              
              RequireBegin: bool
              
              Timeout: System.TimeSpan option
              
              Cancellation: System.Threading.CancellationToken
              
              Unsubscribe: (System.IDisposable -> unit)
            }
        
        val defaults: Options
        
        val ofEvents:
          beginEvent: IEvent<'Begin> ->
            endEvent: IEvent<'End> -> EventPairSource<'Begin,'End>
        
        val runTaskWith:
          options: Options ->
            source: EventPairSource<'Begin,'End> ->
            start: (unit -> unit) -> System.Threading.Tasks.Task<'End>
        
        val runTask:
          source: EventPairSource<'Begin,'End> ->
            start: (unit -> unit) -> System.Threading.Tasks.Task<'End>
