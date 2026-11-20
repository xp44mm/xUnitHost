/// 高安屯四图合并件的块替换清单（纯数据 + 纯规则）。
/// 目标块名保持不变；源块从 5 份标准库 DWG 取，Xdata 按 PidPorts 规则核对。
/// 执行机构 4 个块在目标图里去掉了 Topology 后缀，源块名按 PidPorts.actuators 原名。
namespace XUnitHost

open System.IO

module internal PidBlockSwap =

    type Mapping =
        { Target: string
          File: string
          Source: string
          /// 空＝不改名；非空＝替换后把目标块定义改名
          Rename: string }

    let private pipe =
        [ "Valve"
          "Check Valve"
          "Y-TYPE STRAINER"
          "Expansion Joint"
          "Flow Element"
          "Regulator"
          "Spring Angle Safety Valve"
          "Strainer"
          "Butterfly Valve"
          "Steam Trap"
          "Swing Check Valve" ]

    let private instruments =
        [ "Instrument Local Panel"
          "DCS Control Room"
          "Instrument Control Room"
          "local gauge" ]

    let private symbols =
        [ "Pump"
          "Electric Motor"
          "Offpage CONNECTOR"
          "Fan"
          "sensing tap"
          "Reducer"
          "Stack" ]

    let private nonEng =
        [ "Flow Arrow"
          "Insulated Pipe"
          "Funnel"
          "FLANGED ENDCODE"
          "Hose"
          "Pipe Crossover" ]

    /// 目标块名 →（库图文件, 源块名）；库内已去掉 Topology 后缀
    let mappings =
        [ for n in pipe -> { Target = n; File = "Cuishengli pipe component.dwg"; Source = n; Rename = "" } ]
        @ [ for n in instruments -> { Target = n; File = "Cuishengli Instruments.dwg"; Source = n; Rename = "" } ]
        @ [ for n in symbols -> { Target = n; File = "Cuishengli PnID Symbol Library.dwg"; Source = n; Rename = "" } ]
        @ [ for n in nonEng -> { Target = n; File = "Non Engineering Items.dwg"; Source = n; Rename = "" } ]
        @ ([ "Piston Actuator", "Piston Actuator"
             "Motor Actuator", "Motor Actuator"
             "Diaphragm Actuator", "Diaphragm Actuator"
             "Solenoid Actuator", "Solenoid Actuator" ]
           |> List.map (fun (t, s) ->
               { Target = t
                 File = "Cuishengli Actuators.dwg"
                 Source = s
                 Rename = "" }))

    /// 一次性：把 PID 中与库同源的 4 个执行机构块同步为库定义；
    /// 其中 Diaphragm 在库内叫 Diaphragm Actuator，顺带改名（参照自动跟随）。
    let actuatorSync =
        [ { Target = "Piston Actuator"
            File = "Cuishengli Actuators.dwg"
            Source = "Piston Actuator"
            Rename = "" }
          { Target = "Motor Actuator"
            File = "Cuishengli Actuators.dwg"
            Source = "Motor Actuator"
            Rename = "" }
          { Target = "Solenoid Actuator"
            File = "Cuishengli Actuators.dwg"
            Source = "Solenoid Actuator"
            Rename = "" }
          { Target = "Diaphragm"
            File = "Cuishengli Actuators.dwg"
            Source = "Diaphragm Actuator"
            Rename = "Diaphragm Actuator" } ]

    /// 替换后目标块最终名字
    let effectiveName (m: Mapping) =
        if m.Rename = "" then m.Target else m.Rename

    let private posix (path: string) = path.Replace('\\', '/')

    /// 传给 XH_BLK_REPLACE：`目标块|源图全路径|源块[|新块名]`
    let private recipesOf (dir: string) (ms: Mapping list) =
        ms
        |> List.map (fun m ->
            let p = Path.Combine(dir, m.File) |> posix

            if m.Rename = "" then
                sprintf "%s|%s|%s" m.Target p m.Source
            else
                sprintf "%s|%s|%s|%s" m.Target p m.Source m.Rename)
        |> String.concat "\r\n"
        |> fun s -> s + "\r\n"

    let replaceRecipe (dir: string) = recipesOf dir mappings

    let actuatorSyncRecipe (dir: string) = recipesOf dir actuatorSync

    let private ruleOf (m: Mapping) =
        match PidPorts.all |> Map.tryFind m.File with
        | None -> failwithf "PidPorts 没有这张图：%s" m.File
        | Some table ->
            match table |> Map.tryFind m.Source with
            | None -> failwithf "PidPorts 没有这个源块：%s｜%s" m.File m.Source
            | Some rule -> rule

    /// 替换后目标图应读回的 Xdata（块名换成目标名，其余按源块规则）
    let expectedXdataOf (ms: Mapping list) =
        ms
        |> List.map (fun m -> PidPorts.recipeLine (effectiveName m) (ruleOf m))
        |> String.concat "\r\n"
        |> fun s -> s + "\r\n"

    let expectedXdata () = expectedXdataOf mappings

    let expectedActuatorSyncXdata () = expectedXdataOf actuatorSync

    /// 逐份源图的 Xdata 预检 recipe（用源块名）
    let sourceXdataByFile () =
        mappings
        |> List.groupBy (fun m -> m.File)
        |> List.map (fun (file, ms) ->
            let rows =
                ms
                |> List.map (fun m -> PidPorts.recipeLine m.Source (ruleOf m))
                |> String.concat "\r\n"
            file, rows + "\r\n")

    /// 解析 XH_XD_DUMP 的实体行；归一成 `类型|细节`，去掉块名前缀
    let dumpRows (lines: string array) =
        let marker = "[AcadMgdHost] E "

        lines
        |> Array.choose (fun line ->
            let at = line.IndexOf(marker, System.StringComparison.Ordinal)

            if at < 0 then
                None
            else
                let p = line.Substring(at + marker.Length).Split([| '|' |])

                if p.Length < 3 then
                    None
                else
                    Some(p.[0], p.[1] + "|" + String.concat "|" (p.[2 ..])))
        |> Array.groupBy fst
        |> Array.map (fun (block, rows) -> block, rows |> Array.map snd)

    let dumpBlockNames (lines: string array) =
        let marker = "[AcadMgdHost] BLOCK "

        lines
        |> Array.choose (fun line ->
            let at = line.IndexOf(marker, System.StringComparison.Ordinal)

            if at < 0 then
                None
            else
                let rest = line.Substring(at + marker.Length)
                let cut = rest.IndexOf('|')
                Some(if cut < 0 then rest else rest.Substring(0, cut)))
        |> Array.sort
