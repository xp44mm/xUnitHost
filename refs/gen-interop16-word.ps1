# 从本机 Office 16 类型库生成互操作程序集（Word + Office）。
#
# 为什么不用 nuget 的 Microsoft.Office.Interop.Word：那份是 Microsoft 用自家 office 16 生成的，
# 引用 office, Version=16.0.0.0，而这台机器上根本没有这个程序集（Office 2016+ 不再装 PIA），
# 运行时必崩。本机类型库自己生成的两份 identity 自洽，不需要任何绑定兜底。
#
# 与 Excel 的差别：Excel 的类型库在 EXCEL.EXE 里，Word 的单独放在 MSWORD.OLB 里。
#
# 适用：只面向 Word 2024 / Microsoft 365。换机器或 Office 大版本变了，重跑本脚本即可。

[CmdletBinding()]
param(
    [string]$OfficeRoot = 'C:\Program Files\Microsoft Office\Root',
    [string]$OutDir = (Join-Path $PSScriptRoot '..\refs\interop16')
)

$ErrorActionPreference = 'Stop'

$tlbimp = Get-ChildItem 'C:\Program Files (x86)\Microsoft SDKs\Windows\*\bin\NETFX *\TlbImp.exe' |
    Sort-Object FullName -Descending |
    Select-Object -First 1 -ExpandProperty FullName
if (-not $tlbimp) { throw '找不到 TlbImp.exe（需要 Windows SDK，随 VS 安装）' }

$wordOlb = Join-Path $OfficeRoot 'Office16\MSWORD.OLB'
$msoDll = Join-Path $OfficeRoot 'VFS\ProgramFilesCommonX64\Microsoft Shared\OFFICE16\MSO.DLL'
if (-not (Test-Path $msoDll)) {
    $msoDll = Join-Path $OfficeRoot 'VFS\ProgramFilesCommonX86\Microsoft Shared\OFFICE16\MSO.DLL'
}
foreach ($p in @($tlbimp, $wordOlb, $msoDll)) {
    if (-not (Test-Path $p)) { throw "缺少文件：$p" }
}

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path $OutDir).Path
$officeOut = Join-Path $OutDir 'Interop.Office16.dll'
$wordOut = Join-Path $OutDir 'Interop.Word16.dll'

Write-Host "TlbImp : $tlbimp"
Write-Host "Word   : $wordOlb"
Write-Host "Office : $msoDll"

# 先导 Office：Word 类型库引用了 Office 16 才有的类型（MsoAutomationSecurity 等），
# 不带 /reference 时 TlbImp 会去拿已注册的 Office 15 PIA，直接报 TI1033。
& $tlbimp $msoDll /out:$officeOut /namespace:Microsoft.Office.Core /asmversion:16.0.0.0 /silent
if ($LASTEXITCODE -ne 0) { throw "导出 Office 类型库失败（exit $LASTEXITCODE）" }

& $tlbimp $wordOlb /out:$wordOut /namespace:Microsoft.Office.Interop.Word /asmversion:16.0.0.0 /reference:$officeOut /silent
if ($LASTEXITCODE -ne 0) { throw "导出 Word 类型库失败（exit $LASTEXITCODE）" }

Get-ChildItem $OutDir -Filter *.dll |
    Select-Object Name, @{n = 'SizeKB'; e = { [math]::Round($_.Length / 1KB) } }, LastWriteTime |
    Format-Table -AutoSize
