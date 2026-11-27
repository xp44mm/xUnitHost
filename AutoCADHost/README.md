# AutoCADHost

[← 返回根目录 README](../README.md)

**定位**：`netstandard2.0`。AutoCAD 取实例、身份、收尾和专属实现。

> 源码留档：已并入 [`AcadHost`](../AcadHost/README.md)，本项目已从解决方案移除，不再参与编译。

## 挂回入口

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| AutoCAD | `AutoCADHost.AutoCADTask.GetApplicationAsync : int -> Task<IAcadApplication>` | `acad` |

挂回统一规则见 [根目录 README](../README.md)；公共坑位与完成信号模式见 [xUnitHost README](../xUnitHost/README.md)。

## AutoCAD（`AutoCADHost/AutoCADTask.fs`）

```fsharp
GetApplicationAsync : int -> Task<IAcadApplication>   // 按 PID 挂回
findOpenDoc      : IAcadApplication -> string -> IAcadDocument  // 只找已开，绝不打开；找不到抛异常
sendCommandAsync : EventPair.Options -> IAcadDocument -> string -> Task<string>     // EndCommand
commandAsync     : EventPair.Options -> IAcadApplication -> (unit->unit) -> Task<string>
openDrawingAsync / openDrawingFileAsync : EventPair.Options -> ...                  // EndOpen
modalAsync       : EventPair.Options -> IAcadApplication -> Task<unit>              // EndModal
runLispAsync / sendLispAndWaitAsync / runLispFileAsync                              // EndLisp
sendLispAsync / loadLispAsync                                                       // 只交出去，不等
addDrawingAsync / closeDrawingAsync                                                 // Documents.Add / Close
```

- `EventPair.defaults`：认 Begin、30 秒、不取消；改超时用 record update。
- `SendCommand` 返回只代表交出去；内置命令等 `EndCommand`，整段 LISP 等 `EndLisp`；`EndLisp` 只代表求值结束，不代表成功。
