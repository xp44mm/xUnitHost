/// P&ID 块端子规则表（**纯数据 + 纯函数，不碰 AutoCAD**）。
///
/// 数据源：pipa-all.dwg 的 PIP/ISA 标准符号目录 + ANSI/ISA-5.1 P&ID 约定 + 专业经验，
/// 接入点坐标由 XH_XD_DUMP 从各块定义内部几何实测校准（见 2026-11-17 工作日志）。
/// 写入载体：块定义 BLOCK_RECORD 的 Xdata，注册应用名 PID_PORTS。
///
/// Xdata 结构（用户 2026-11-17 定稿）：
///   1001 PID_PORTS / 1000 KIND / 1070 N /
///   每个接入点：1000 ATTACHMENTPOINTi + 1010/1020/1030 位置 + 1010/1020/1030 方向
///   方向矢量指向块内部；介质流向由 AP1→AP2 顺序隐含，不再单独存 FLOW。
///   Z 恒为 0（二维图）。
///
/// 规则类型：
///   TwoWay(a,b) 二通水平：AP1=(a,0) 朝+X，AP2=(b,0) 朝-X
///   Check(a,b)  止回/安全阀：同二通，单向语义由 AP 顺序（进→出）体现
///   Angle       角阀：AP1=(-2,0) 朝+X，AP2=(0,-2) 朝+Y
///   ThreeWay    三通：AP1=(-2,0)、AP2=(2,0)、AP3=(0,-2) 三个接入点
///   FourWay(h)  四向（仪表/泵/风机）：图形四极 (±h,0)/(0,±h)，方向垂直边界指向块内。
///               使用时不一定四个都接；AP1→AP2 为默认主流向（左进右出）。
///   Vert(a,b)   竖直二通：AP1=(0,a) 朝+Y，AP2=(0,b) 朝-Y
///   Head(xEnd)  从原点向 +X 展开（喷嘴/异径/混合器/离页）
///   Overlay     叠加符号（执行机构/箭头/保温）：两口都在原点
///   Signal(h)   信号线水平进出 ±h
namespace XUnitHost

open System
open System.Globalization

module PidPorts =

    let AppName = "PID_PORTS"

    type Point = { X: float; Y: float }
    let pt x y = { X = x; Y = y }

    /// 一个接入点：名称 + 位置 + 方向（指向块内部）
    type Attachment = { Name: string; Pos: Point; Dir: Point }

    /// 一个块的端子定义
    type Ports =
        { Kind: string
          Atts: Attachment list
          Holds: bool }    // true=占住管线；false=叠加符号

    type Rule =
        | TwoWay of a: float * b: float
        | Check of a: float * b: float
        | Angle
        | ThreeWay
        | FourWay of half: float
        | Vert of a: float * b: float
        | Head of xEnd: float
        | Overlay
        | Signal of half: float

    let private ap i p d = { Name = sprintf "ATTACHMENTPOINT%d" i; Pos = p; Dir = d }

    /// 块类型标识（Xdata 的 1000 KIND 字符串）。按规则 + 块名语义推断。
    let kindOf (blockName: string) (rule: Rule) : string =
        match rule with
        | Angle -> "ANGLE_VALVE"
        | ThreeWay -> "THREE_WAY_VALVE"
        | Check _ -> "CHECK_VALVE"
        | FourWay _ ->
            let n = blockName
            if n.Contains "Pump" || n.Contains "Fan" || n.Contains "Blower" then "PUMP"
            elif n.Contains "sensing" || n.Contains "gauge" then "SENSOR"
            else "INSTRUMENT"
        | _ ->
            let n = blockName
            if n.Contains "Actuator" || n.Contains "Diaphragm" || n.Contains "Spring" then "ACTUATOR"
            elif n.Contains "Instrument" || n.Contains "DCS" || n.Contains "Computer" || n.Contains "gauge" then "INSTRUMENT"
            elif n.Contains "Pump" then "PUMP"
            elif n.Contains "Valve" || n.Contains "Regulator" then "VALVE"
            elif n.Contains "Flow" || n.Contains "Meter" || n.Contains "Venturi" || n.Contains "Orifice" then "FLOWMETER"
            elif n.Contains "Filter" || n.Contains "Strainer" then "FILTER"
            elif n.Contains "Nozzle" || n.Contains "Reducer" || n.Contains "Mixer" || n.Contains "Joint"
                 || n.Contains "Coupling" || n.Contains "Connection" || n.Contains "Blind" || n.Contains "Blank"
                 || n.Contains "Plate" || n.Contains "Disk" || n.Contains "Flange" then "FITTING"
            elif n.Contains "Arrow" || n.Contains "Hose" || n.Contains "Crossover" || n.Contains "Insulat"
                 || n.Contains "Vent" || n.Contains "Funnel" || n.Contains "Stack" || n.Contains "sensing" then "SYMBOL"
            else "PIPE_COMPONENT"

    /// 规则 → 端子定义（接入点数量可变）
    let resolve (blockName: string) (rule: Rule) : Ports =
        let kind = kindOf blockName rule
        match rule with
        | TwoWay(a, b) ->
            { Kind = kind
              Atts = [ ap 1 (pt a 0.0) (pt 1.0 0.0)
                       ap 2 (pt b 0.0) (pt -1.0 0.0) ]
              Holds = true }
        | Check(a, b) ->
            { Kind = kind
              Atts = [ ap 1 (pt a 0.0) (pt 1.0 0.0)
                       ap 2 (pt b 0.0) (pt -1.0 0.0) ]
              Holds = true }
        | Angle ->
            { Kind = kind
              Atts = [ ap 1 (pt -2.0 0.0) (pt 1.0 0.0)
                       ap 2 (pt 0.0 -2.0) (pt 0.0 1.0) ]
              Holds = true }
        | ThreeWay ->
            { Kind = kind
              Atts = [ ap 1 (pt -2.0 0.0) (pt 1.0 0.0)
                       ap 2 (pt 2.0 0.0) (pt -1.0 0.0)
                       ap 3 (pt 0.0 -2.0) (pt 0.0 1.0) ]
              Holds = true }
        | FourWay h ->
            // 四极位置，方向垂直图形边界指向块内；左→右为默认主流向。
            { Kind = kind
              Atts = [ ap 1 (pt -h 0.0) (pt 1.0 0.0)     // 左，朝 +X
                       ap 2 (pt h 0.0) (pt -1.0 0.0)     // 右，朝 -X
                       ap 3 (pt 0.0 h) (pt 0.0 -1.0)     // 上，朝 -Y
                       ap 4 (pt 0.0 -h) (pt 0.0 1.0) ]   // 下，朝 +Y
              Holds = true }
        | Vert(a, b) ->
            { Kind = kind
              Atts = [ ap 1 (pt 0.0 a) (pt 0.0 1.0)
                       ap 2 (pt 0.0 b) (pt 0.0 -1.0) ]
              Holds = true }
        | Head xEnd ->
            { Kind = kind
              Atts = [ ap 1 (pt 0.0 0.0) (pt 1.0 0.0)
                       ap 2 (pt xEnd 0.0) (pt -1.0 0.0) ]
              Holds = true }
        | Overlay ->
            { Kind = kind
              Atts = [ ap 1 (pt 0.0 0.0) (pt 1.0 0.0)
                       ap 2 (pt 0.0 0.0) (pt -1.0 0.0) ]
              Holds = false }
        | Signal h ->
            { Kind = kind
              Atts = [ ap 1 (pt -h 0.0) (pt 1.0 0.0)
                       ap 2 (pt h 0.0) (pt -1.0 0.0) ]
              Holds = false }

    // ── 各 DWG 的块规则表（块名 → Rule）。块名与图纸 BLOCK 表完全一致。 ──

    /// Cuishengli pipe component.dwg
    let pipeComponent =
        [ "Angle Ball Valve", Angle
          "Angle Globe Valve", Angle
          "Angle Safety Valve", Angle
          "Angle Valve", Angle
          "Spring Angle Safety Valve", Angle
          "Three Way Ball Valve", ThreeWay
          "Three Way Globe Valve", ThreeWay
          "Three Way Valve", ThreeWay
          "Check Valve", Check(-2.0, 2.0)
          "Swing Check Valve", Check(-2.0, 2.0)
          "Lift Check Valve", Check(-2.0, 2.0)
          "Safety Valve", Check(-2.0, 2.0)
          "Rupture Disk", Check(-2.0, 2.0)
          "Steam Trap", Check(-2.0, 2.0)
          "Ball Valve", TwoWay(-2.0, 2.0)
          "Blank", TwoWay(-0.5, 0.5)
          "Blind Disk", TwoWay(-0.5, 0.5)
          "Breather Valve", TwoWay(-2.0, 2.0)
          "Butterfly Valve", TwoWay(-2.0, 2.0)
          "Control Valve", TwoWay(-2.0, 2.0)
          "Coupling", TwoWay(-0.7, 0.7)
          "Electromagnetic Flow Meter", TwoWay(-4.0, 4.0)
          "Expansion Joint", TwoWay(-1.0, 1.0)
          "Flame Arrestor", TwoWay(-2.0, 2.0)
          "Flanged Connection", TwoWay(-0.5, 0.5)
          "Flow Element", TwoWay(-4.0, 4.0)
          "Flow Rate", TwoWay(-2.0, 2.0)
          "Gate Valve", TwoWay(-2.0, 2.0)
          "Globe Valve", TwoWay(-2.0, 2.0)
          "Nozzle Flow Meter", TwoWay(-4.0, 4.0)
          "Orifice Flow Meter", TwoWay(-4.0, 4.0)
          "Orifice Plate", TwoWay(-0.5, 0.5)
          "Regulator", TwoWay(-1.5, 1.5)
          "Regulator1", TwoWay(-1.5, 1.5)
          "Regulator2", TwoWay(-1.5, 1.5)
          "Rotary Valve Feeder", TwoWay(-2.0, 2.0)
          "Sight Glass", TwoWay(-2.0, 2.0)
          "Spectacle Blind", TwoWay(-0.5, 0.5)
          "Strainer", TwoWay(-1.0, 1.0)
          "Turbine Flow Meter", TwoWay(-4.0, 4.0)
          "Valve", TwoWay(-2.0, 2.0)
          "Variable Area Meter", TwoWay(-4.0, 4.0)
          "Venturi Tube", TwoWay(-4.0, 4.0)
          "Volume Flow Meter", TwoWay(-4.0, 4.0)
          "Volume Meter", TwoWay(-4.0, 4.0)
          "Y-TYPE STRAINER", TwoWay(-2.0, 2.0) ]
        |> Map.ofList

    /// Cuishengli Actuators.dwg（执行机构：骑在阀杆上的叠加符号，不占工艺管线）
    /// 2026-11-18 库内已去掉 Topology 后缀，Diaphragm Topology → Diaphragm Actuator
    let actuators =
        [ "Solenoid Actuator"
          "Piston Actuator"
          "Motor Actuator"
          "Diaphragm Actuator"
          "Pressure Balanced Diaphragm Actuator"
          "Spring Actuator" ]
        |> List.map (fun n -> n, Overlay)
        |> Map.ofList

    /// Cuishengli Instruments.dwg（仪表气泡 / 信号功能块）
    /// 仪表在上下左右四向都有连接点，垂直边界指向块内；使用时不一定全接。
    /// h = 图形外接半径（气泡圆或功能块边界，几何实测）。
    let instruments =
        [ "Instrument Control Room", FourWay 5.0
          "Instrument Local Panel", FourWay 5.0
          "DCS Control Room", FourWay 5.0
          "DCS Local Panel", FourWay 5.0
          "Computer Function Control Room", FourWay 5.0
          "Computer Function Local Panel", FourWay 5.0
          "Instrument Field", FourWay 5.0
          "DCS Field", FourWay 5.0
          "Computer Function Field", FourWay 5.0
          "local gauge", FourWay 3.5 ]
        |> Map.ofList

    /// Cuishengli PnID Symbol Library.dwg（泵/风机/喷嘴/异径/混合器/烟囱/离页）
    /// 泵与风机四向都有连接点，垂直边界指向块内（h=外接圆半径 3）。
    let symbolLibrary =
        [ "Pump", FourWay 3.0
          "Gear Pump", FourWay 3.0
          "Fan", FourWay 3.0
          "Blower", FourWay 3.0
          "Silencer", TwoWay(-3.0, 3.0)
          "Filter", Vert(-10.0, 0.0)
          "Liquid Filter", Vert(-10.0, 0.0)
          "Nozzle", Head 2.0
          "Flanged Nozzle", Head 3.0
          "Double Line Nozzle", Head 3.0
          "Reducer", Head 4.0
          "Static Mixer", Head 10.0
          "Heating Cooling", Head 6.0
          "Stack", Head 6.0
          "Offpage CONNECTOR", Head 20.0
          "sensing tap", FourWay 0.5
          "Combustion Engine", Overlay
          "Electric Motor", Overlay
          "Drive", Overlay ]
        |> Map.ofList

    /// Non Engineering Items.dwg（保温/箭头/漏斗/放空/端码）
    let nonEng =
        [ "Insulated Pipe", TwoWay(-6.0, 6.0)
          "Heated or Cooled and Insulated Pipe", TwoWay(-6.0, 6.0)
          "Insulation1", Head 4.0
          "FLANGED ENDCODE", TwoWay(-1.0, 0.0)
          "Funnel", TwoWay(-1.0, 1.0)
          "Vent", TwoWay(-1.0, 1.0)
          "ISO Flow Arrow", Overlay
          "Flow Arrow", Overlay
          "Hose", Overlay
          "Pipe Crossover", Overlay ]
        |> Map.ofList

    /// 全部规则表（按文件键）
    let all =
        [ "Cuishengli pipe component.dwg", pipeComponent
          "Cuishengli Actuators.dwg", actuators
          "Cuishengli Instruments.dwg", instruments
          "Cuishengli PnID Symbol Library.dwg", symbolLibrary
          "Non Engineering Items.dwg", nonEng ]
        |> Map.ofList

    // ── recipe 生成 ──

    let private num (v: float) = v.ToString("0.########", CultureInfo.InvariantCulture)
    let private xy (p: Point) = num p.X + "," + num p.Y

    /// 一个块 → recipe 行（字段与 XhXdata.parseRecipeLine 对齐）
    let recipeLine (blockName: string) (rule: Rule) : string =
        let p = resolve blockName rule
        [ yield blockName
          yield AppName
          yield p.Kind
          for a in p.Atts do
            yield xy a.Pos
            yield xy a.Dir ]
        |> String.concat "|"

    /// 一个文件的完整 recipe（表内全部块）
    let recipeFor (fileName: string) : string =
        match Map.tryFind fileName all with
        | None -> ""
        | Some table ->
            table
            |> Map.toList
            |> List.sortBy fst
            |> List.map (fun (n, r) -> recipeLine n r)
            |> String.concat "\r\n"

    /// 表内块数
    let countFor (fileName: string) =
        all |> Map.tryFind fileName |> Option.map Map.count |> Option.defaultValue 0
