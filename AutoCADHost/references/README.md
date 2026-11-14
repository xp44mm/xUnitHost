# references —— 旧 AutoCADHost 的存档

本目录内容来自旧独立仓库 `C:\Application Data\GitHub\xp44mm\AutoCADHost`（2026-11-14 归档后删除）。
它们是**档案**，不参与编译。

| 文件 | 来源 | 说明 |
|---|---|---|
| `autocad-com-notes.md` | `AutoCADHost/references/` | COM 接口踩坑笔记 |
| `autocad-host-setup.md` | `AutoCADHost/references/` | 宿主环境搭建记录 |
| `host-api.md` | `AutoCADHost/references/` | 旧 Host API 对照表（`Host.fs` 形态，已被现在的 `Application` / `AutoCADTask` / `AcadBeginEnd` / `EventPair` 取代） |
| `Template.fs.txt` | `AutoCADHost/AutoCADHost/Template.fs` | 生成静默模板 `AutoCADHost.dwt` 的 168 行逻辑。`.txt` 后缀是刻意的——不接入 `AutoCADHost.fsproj`，需要时改名回 `.fs` 再评估 |

模板实体在 `AutoCADHost/templates/AutoCADHost.dwt`（全盘唯一一份，9 个静默系统变量已烘进去）。
新项目的 `AutoCADTask` 目前不自动套用该模板；要让新建图纸默认静默，先把
`Documents.Add` 的 Template 参数指向这份 dwt。
